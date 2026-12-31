from __future__ import annotations

import csv
import base64
import hashlib
import io
import json
import random
import re
import sqlite3
import shutil
import time
import uuid
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
import audio_engine


ROOT = Path(__file__).parent
DATA = ROOT / "data"
WORDS_DIR = DATA / "words"
MISTAKES_DIR = DATA / "mistakes"
BACKUPS = ROOT / "backups"
DB = DATA / "spelling_history.db"
PREFS = DATA / "preferences.json"
for folder in (DATA, WORDS_DIR, MISTAKES_DIR, BACKUPS):
    folder.mkdir(parents=True, exist_ok=True)

DEFAULTS = {
    "accent": "en_US", "voice": audio_engine.DEFAULT_VOICE, "rate": 0.85, "volume": 1.0,
    "auto_play": True, "repeat_word_twice": False, "delay": 0.7, "default_size": 20,
    "order": "Random", "mastery_sessions": 3, "theme": "Light", "font_size": 18,
}


def connect():
    con = sqlite3.connect(DB, timeout=30)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys=ON")
    con.execute("PRAGMA journal_mode=WAL")
    return con


def init_db():
    with connect() as con:
        con.executescript("""
        CREATE TABLE IF NOT EXISTS collections(id INTEGER PRIMARY KEY, name TEXT NOT NULL UNIQUE, source TEXT, created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS words(id INTEGER PRIMARY KEY, collection_id INTEGER NOT NULL REFERENCES collections(id) ON DELETE CASCADE,
          spelling TEXT NOT NULL, normalized TEXT NOT NULL, created_at TEXT NOT NULL, UNIQUE(collection_id, normalized));
        CREATE INDEX IF NOT EXISTS idx_words_collection ON words(collection_id, normalized);
        CREATE TABLE IF NOT EXISTS sessions(id TEXT PRIMARY KEY, collection_id INTEGER NOT NULL REFERENCES collections(id), mode TEXT NOT NULL,
          status TEXT NOT NULL DEFAULT 'active', started_at TEXT NOT NULL, ended_at TEXT, duration_seconds REAL DEFAULT 0,
          total INTEGER NOT NULL, current_index INTEGER NOT NULL DEFAULT 0);
        CREATE TABLE IF NOT EXISTS session_words(session_id TEXT NOT NULL REFERENCES sessions(id) ON DELETE CASCADE, position INTEGER NOT NULL,
          word_id INTEGER NOT NULL REFERENCES words(id), state TEXT NOT NULL DEFAULT 'pending', answer TEXT, correct INTEGER,
          answered_at TEXT, PRIMARY KEY(session_id, position), UNIQUE(session_id, word_id));
        CREATE TABLE IF NOT EXISTS attempts(id INTEGER PRIMARY KEY, session_id TEXT NOT NULL REFERENCES sessions(id), word_id INTEGER NOT NULL REFERENCES words(id),
          answer TEXT NOT NULL, correct INTEGER NOT NULL, created_at TEXT NOT NULL);
        CREATE INDEX IF NOT EXISTS idx_attempts_word ON attempts(word_id, correct);
        CREATE TABLE IF NOT EXISTS mastery(word_id INTEGER PRIMARY KEY REFERENCES words(id) ON DELETE CASCADE, correct_sessions INTEGER NOT NULL DEFAULT 0,
          mastered INTEGER NOT NULL DEFAULT 0, updated_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS preferences(key TEXT PRIMARY KEY, value TEXT NOT NULL);
        """)
        for key, value in load_preferences().items():
            con.execute("INSERT OR IGNORE INTO preferences(key,value) VALUES (?,?)", (key, json.dumps(value)))


def load_preferences():
    if PREFS.exists():
        try:
            prefs = {**DEFAULTS, **json.loads(PREFS.read_text(encoding="utf-8"))}
            prefs["voice"] = prefs.get("voice") if prefs.get("voice") in audio_engine.VOICE_CATALOGUE else audio_engine.DEFAULT_VOICE
            prefs["accent"] = "en_US"
            prefs["rate"] = min(1.2, max(0.7, float(prefs.get("rate", 0.85))))
            prefs.setdefault("repeat_word_twice", False)
            return prefs
        except (OSError, json.JSONDecodeError):
            pass
    return DEFAULTS.copy()


def save_preferences(prefs):
    PREFS.write_text(json.dumps(prefs, indent=2), encoding="utf-8")
    with connect() as con:
        for key, value in prefs.items():
            con.execute("INSERT INTO preferences(key,value) VALUES (?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, json.dumps(value)))


def snapshot_backup():
    if DB.exists():
        target = BACKUPS / f"spelling_history_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex}.db"
        with connect() as con, sqlite3.connect(target) as out:
            con.backup(out)


WORD_RE = re.compile(r"[A-Za-z]+(?:['’][A-Za-z]+)?(?:-[A-Za-z]+(?:['’][A-Za-z]+)?)*")
WORD_HEADERS = {"word", "words", "spelling", "vocabulary", "term", "english word"}
CSV_METADATA_HEADERS = {"meaning", "definition", "example", "example sentence", "category"}
SUSPICIOUS_WORDS = {
    "n", "v", "adj", "adv", "prep", "conj", "pron", "interj", "noun", "verb", "adjective", "adverb",
    "pronoun", "preposition", "conjunction", "interjection", "plural", "singular", "past", "present",
    "transitive", "intransitive", "definition", "meaning", "example", "category", "vocabulary", "spelling",
}


def words_from_text(text):
    """Return individual English word tokens, preserving useful apostrophes/hyphens."""
    return WORD_RE.findall(text or "")


def parse_words(filename, payload):
    """Extract unique spelling tokens in source order from a supported file."""
    suffix = Path(filename).suffix.casefold()
    if suffix == ".txt":
        try:
            text = payload.decode("utf-8-sig")
        except UnicodeDecodeError as exc:
            raise ValueError("TXT files must use UTF-8 encoding.") from exc
        candidates = words_from_text(text)
    elif suffix == ".csv":
        try:
            text = payload.decode("utf-8-sig")
        except UnicodeDecodeError as exc:
            raise ValueError("CSV files must use UTF-8 encoding.") from exc
        try:
            rows = list(csv.reader(io.StringIO(text)))
        except csv.Error as exc:
            raise ValueError(f"Could not parse CSV: {exc}") from exc
        if not rows:
            raise ValueError("The CSV file contains no rows.")
        header = [re.sub(r"\s+", " ", cell.strip().casefold()) for cell in rows[0]]
        word_columns = [i for i, cell in enumerate(header) if cell in WORD_HEADERS]
        recognized_columns = [cell in WORD_HEADERS | CSV_METADATA_HEADERS for cell in header]
        if not word_columns:
            if any(recognized_columns):
                raise ValueError("The CSV has headings but no recognized word column. Add a column named 'word'.")
            raise ValueError("CSV imports require a header row with a 'word' column.")
        candidates = []
        for row in rows[1:]:
            for index in word_columns:
                if index < len(row):
                    candidates.extend(words_from_text(row[index]))
    elif suffix == ".docx":
        try:
            document = Document(io.BytesIO(payload))
        except Exception as exc:
            raise ValueError("This DOCX file could not be opened. Please choose a valid Microsoft Word document.") from exc
        text_parts = [paragraph.text for paragraph in document.paragraphs]
        for table in document.tables:
            for row in table.rows:
                for cell in row.cells:
                    text_parts.append(cell.text)
        candidates = words_from_text("\n".join(text_parts))
    else:
        raise ValueError("Unsupported file format. Please upload a TXT, CSV, or DOCX file.")

    # Keep the first spelling and source position. Original uploaded bytes are stored separately.
    unique = {}
    for candidate in candidates:
        word = candidate.strip("-'’").strip()
        if word:
            unique.setdefault(word.casefold(), word)
    result = list(unique.values())
    if not result:
        raise ValueError("No extractable words were found in this file.")
    return result


def inspect_word_import(filename, payload):
    """Return an import preview with duplicate and likely-label diagnostics."""
    suffix = Path(filename).suffix.casefold()
    if suffix == ".txt":
        try:
            text = payload.decode("utf-8-sig")
        except UnicodeDecodeError as exc:
            raise ValueError("TXT files must use UTF-8 encoding.") from exc
        candidates = words_from_text(text)
    elif suffix == ".csv":
        try:
            text = payload.decode("utf-8-sig")
        except UnicodeDecodeError as exc:
            raise ValueError("CSV files must use UTF-8 encoding.") from exc
        try:
            rows = list(csv.reader(io.StringIO(text)))
        except csv.Error as exc:
            raise ValueError(f"Could not parse CSV: {exc}") from exc
        if not rows:
            raise ValueError("The CSV file contains no rows.")
        header = [re.sub(r"\s+", " ", cell.strip().casefold()) for cell in rows[0]]
        word_columns = [i for i, cell in enumerate(header) if cell in WORD_HEADERS]
        recognized_columns = [cell in WORD_HEADERS | CSV_METADATA_HEADERS for cell in header]
        if not word_columns:
            reason = "The CSV has headings but no recognized word column. Add a column named 'word'." if any(recognized_columns) else "CSV imports require a header row with a 'word' column."
            raise ValueError(reason)
        candidates = []
        for row in rows[1:]:
            for index in word_columns:
                if index < len(row):
                    candidates.extend(words_from_text(row[index]))
    elif suffix == ".docx":
        try:
            document = Document(io.BytesIO(payload))
        except Exception as exc:
            raise ValueError("This DOCX file could not be opened. Please choose a valid Microsoft Word document.") from exc
        parts = [paragraph.text for paragraph in document.paragraphs]
        parts.extend(cell.text for table in document.tables for row in table.rows for cell in row.cells)
        candidates = words_from_text("\n".join(parts))
    else:
        raise ValueError("Unsupported file format. Please upload a TXT, CSV, or DOCX file.")

    first_spelling = {}
    occurrences = {}
    entries = []
    for candidate in candidates:
        word = candidate.strip("-'’").strip()
        if word:
            key = word.casefold()
            suspicious = word.casefold().strip(".") in SUSPICIOUS_WORDS or len(word) == 1
            entries.append({"Word": word, "Duplicate": key in first_spelling, "Review": "Check label/text" if suspicious else ""})
            first_spelling.setdefault(key, word)
            occurrences[key] = occurrences.get(key, 0) + 1
    words = list(first_spelling.values())
    if not words:
        raise ValueError("No extractable words were found in this file.")
    duplicates = {first_spelling[key]: count - 1 for key, count in occurrences.items() if count > 1}
    suspicious = list(dict.fromkeys(word for word in words if word.casefold().strip(".") in SUSPICIOUS_WORDS or len(word) == 1))
    return {
        "words": words,
        "entries": entries,
        "total_extracted": len(candidates),
        "unique_count": len(words),
        "duplicate_count": sum(duplicates.values()),
        "duplicates": duplicates,
        "suspicious": suspicious,
    }


def add_collection(name, words, source="manual"):
    name = Path(name).stem.strip() or "Word Collection"
    stamp = datetime.now().isoformat(timespec="seconds")
    with connect() as con:
        existing = con.execute("SELECT id FROM collections WHERE name=?", (name,)).fetchone()
        if existing:
            suffix = 2
            base = name
            while con.execute("SELECT 1 FROM collections WHERE name=?", (f"{base} ({suffix})",)).fetchone():
                suffix += 1
            name = f"{base} ({suffix})"
        cur = con.execute("INSERT INTO collections(name,source,created_at) VALUES (?,?,?)", (name, source, stamp))
        cid = cur.lastrowid
        unique = {}
        for word in words:
            word = str(word).strip()
            if word:
                unique.setdefault(word.casefold(), word)
        con.executemany("INSERT OR IGNORE INTO words(collection_id,spelling,normalized,created_at) VALUES (?,?,?,?)",
                        [(cid, word, key, stamp) for key, word in unique.items()])
    return cid, len(unique), name


def managed_word_file(source):
    """Resolve a stored import reference only when it stays inside data/words."""
    if not isinstance(source, (str, Path)) or not source:
        return None
    root = WORDS_DIR.resolve()
    raw = Path(source)
    candidate = (DATA / raw).resolve() if raw.parts and raw.parts[0] == "words" else (WORDS_DIR / raw.name).resolve()
    try:
        candidate.relative_to(root)
    except ValueError:
        return None
    return candidate if candidate.is_file() else None


def delete_collection(collection_id):
    """Remove one collection and all dependent practice records transactionally."""
    with connect() as con:
        row = con.execute("SELECT source FROM collections WHERE id=?", (collection_id,)).fetchone()
        if row is None:
            return None
        source_path = managed_word_file(row["source"])
        if source_path:
            others = con.execute("SELECT source FROM collections WHERE id<>?", (collection_id,)).fetchall()
            if any(managed_word_file(other["source"]) == source_path for other in others):
                source_path = None
        session_ids = [r[0] for r in con.execute("SELECT id FROM sessions WHERE collection_id=?", (collection_id,))]
        if session_ids:
            placeholders = ",".join("?" for _ in session_ids)
            con.execute(f"DELETE FROM attempts WHERE session_id IN ({placeholders})", session_ids)
            con.execute(f"DELETE FROM sessions WHERE id IN ({placeholders})", session_ids)
        con.execute("DELETE FROM words WHERE collection_id=?", (collection_id,))
        con.execute("DELETE FROM collections WHERE id=?", (collection_id,))
    if source_path:
        source_path.unlink(missing_ok=True)
    latest = db_df("SELECT id FROM sessions WHERE status='completed' ORDER BY ended_at DESC LIMIT 1")
    if latest.empty:
        MISTAKES_DIR.joinpath("last_session_mistakes.txt").write_text("", encoding="utf-8")
        sync_mistake_exports()
    else:
        sync_mistake_exports(latest.iloc[0, 0])
    return source_path


def delete_collection_source_file(collection_id):
    """Delete only the managed imported TXT source, retaining every DB record."""
    with connect() as con:
        row = con.execute("SELECT source FROM collections WHERE id=?", (collection_id,)).fetchone()
        if row is None:
            raise ValueError("Collection not found.")
        source_path = managed_word_file(row["source"])
        if source_path is None or source_path.suffix.casefold() != ".txt":
            raise ValueError("This collection has no managed imported TXT file to delete.")
        others = con.execute("SELECT source FROM collections WHERE id<>?", (collection_id,)).fetchall()
        if any(managed_word_file(other["source"]) == source_path for other in others):
            raise ValueError("This TXT file is referenced by another collection and was kept to protect its source file.")
        source_path.unlink()
        con.execute("UPDATE collections SET source=NULL WHERE id=?", (collection_id,))
        return source_path


def collections():
    with connect() as con:
        return pd.read_sql_query("SELECT c.*,COUNT(w.id) AS word_count FROM collections c LEFT JOIN words w ON w.collection_id=c.id GROUP BY c.id ORDER BY c.name", con)


def session_stats(sid):
    with connect() as con:
        row = con.execute("SELECT COUNT(*) total,SUM(correct=1) correct,SUM(correct=0) incorrect FROM session_words WHERE session_id=? AND state='done'", (sid,)).fetchone()
    return int(row["total"] or 0), int(row["correct"] or 0), int(row["incorrect"] or 0)


def candidates(cid, mode, letters=None, latest_sid=None, mistake_scope="All historical mistakes"):
    with connect() as con:
        base = "SELECT w.id,w.spelling,w.normalized FROM words w WHERE w.collection_id=?"
        args = [cid]
        if mode in ("Unpractised Words", "Alphabetical: Unpractised"):
            base += " AND NOT EXISTS (SELECT 1 FROM attempts a WHERE a.word_id=w.id)"
        elif mode in ("Previous Mistakes", "Alphabetical: Previous mistakes"):
            if latest_sid:
                base += " AND EXISTS (SELECT 1 FROM attempts a WHERE a.word_id=w.id AND a.correct=0 AND a.session_id=?)"
                args.append(latest_sid)
            else:
                base += " AND EXISTS (SELECT 1 FROM attempts a WHERE a.word_id=w.id AND a.correct=0)"
        if letters is not None:
            letter_list = list(letters)
            if not letter_list:
                return []
            base += " AND UPPER(substr(w.spelling,1,1)) IN (" + ",".join("?" for _ in letter_list) + ")"
            args.extend(letter_list)
        base += " ORDER BY w.normalized"
        return [dict(row) for row in con.execute(base, args).fetchall()]


def create_session(cid, mode, word_rows):
    sid = str(uuid.uuid4())
    now = datetime.now().isoformat(timespec="seconds")
    with connect() as con:
        con.execute("INSERT INTO sessions(id,collection_id,mode,started_at,total) VALUES (?,?,?,?,?)", (sid, cid, mode, now, len(word_rows)))
        con.executemany("INSERT INTO session_words(session_id,position,word_id) VALUES (?,?,?)", [(sid, n, row["id"]) for n, row in enumerate(word_rows)])
    return sid


def active_session():
    with connect() as con:
        row = con.execute("SELECT s.*,c.name collection_name FROM sessions s JOIN collections c ON c.id=s.collection_id WHERE s.status='active' ORDER BY s.started_at DESC LIMIT 1").fetchone()
        return dict(row) if row else None


def current_question(sid):
    with connect() as con:
        row = con.execute("SELECT sw.*,w.spelling FROM session_words sw JOIN words w ON w.id=sw.word_id WHERE sw.session_id=? AND sw.state='pending' ORDER BY sw.position LIMIT 1", (sid,)).fetchone()
        return dict(row) if row else None


def record_answer(sid, position, word_id, answer, is_correct):
    now = datetime.now().isoformat(timespec="seconds")
    with connect() as con:
        con.execute("UPDATE session_words SET state='done',answer=?,correct=?,answered_at=? WHERE session_id=? AND position=? AND state='pending'", (answer, int(is_correct), now, sid, position))
        con.execute("INSERT INTO attempts(session_id,word_id,answer,correct,created_at) VALUES (?,?,?,?,?)", (sid, word_id, answer, int(is_correct), now))
        if is_correct:
            # Count only distinct sessions that contain a correct answer.
            sessions = con.execute("SELECT COUNT(DISTINCT session_id) FROM attempts WHERE word_id=? AND correct=1", (word_id,)).fetchone()[0]
            required = max(2, int(load_preferences().get("mastery_sessions", 3)))
            con.execute("INSERT INTO mastery(word_id,correct_sessions,mastered,updated_at) VALUES (?,?,?,?) ON CONFLICT(word_id) DO UPDATE SET correct_sessions=excluded.correct_sessions,mastered=excluded.mastered,updated_at=excluded.updated_at",
                        (word_id, sessions, int(sessions >= required), now))
        done = con.execute("SELECT COUNT(*) FROM session_words WHERE session_id=? AND state='done'", (sid,)).fetchone()[0]
        con.execute("UPDATE sessions SET current_index=? WHERE id=?", (done, sid))


def finish_session(sid):
    now = datetime.now().isoformat(timespec="seconds")
    with connect() as con:
        row = con.execute("SELECT started_at FROM sessions WHERE id=?", (sid,)).fetchone()
        if row:
            start = datetime.fromisoformat(row["started_at"])
            con.execute("UPDATE sessions SET status='completed',ended_at=?,duration_seconds=? WHERE id=?", (now, max(0, (datetime.now()-start).total_seconds()), sid))
    sync_mistake_exports(sid)


def sync_mistake_exports(last_sid=None):
    with connect() as con:
        rows = con.execute("""SELECT w.spelling AS correct_spelling,a.answer AS incorrect_spelling,COUNT(*) AS attempts,MAX(a.created_at) AS last_incorrect,
          CASE WHEN COALESCE(m.mastered,0)=1 THEN 'Yes' ELSE 'No' END AS mastered FROM attempts a JOIN words w ON w.id=a.word_id LEFT JOIN mastery m ON m.word_id=w.id
          WHERE a.correct=0 GROUP BY w.id,a.answer ORDER BY last_incorrect DESC""").fetchall()
        MISTAKES_DIR.joinpath("mistakes.csv").write_text("", encoding="utf-8")
        with MISTAKES_DIR.joinpath("mistakes.csv").open("w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(["correct_spelling", "incorrect_spelling", "incorrect_attempts", "last_incorrect_attempt", "mastered"])
            writer.writerows([tuple(row) for row in rows])
        bad = con.execute("SELECT DISTINCT w.spelling FROM attempts a JOIN words w ON w.id=a.word_id LEFT JOIN mastery m ON m.word_id=w.id WHERE a.correct=0 AND COALESCE(m.mastered,0)=0 ORDER BY w.normalized").fetchall()
        MISTAKES_DIR.joinpath("mistakes.txt").write_text("\n".join(r[0] for r in bad) + ("\n" if bad else ""), encoding="utf-8")
        if last_sid:
            latest = con.execute("SELECT DISTINCT w.spelling FROM attempts a JOIN words w ON w.id=a.word_id WHERE a.correct=0 AND a.session_id=? ORDER BY w.normalized", (last_sid,)).fetchall()
            MISTAKES_DIR.joinpath("last_session_mistakes.txt").write_text("\n".join(r[0] for r in latest) + ("\n" if latest else ""), encoding="utf-8")


def db_df(query, params=()):
    with connect() as con:
        return pd.read_sql_query(query, con, params=params)


def app_css(theme, font):
    stylesheet = (ROOT / "assets" / "style.css").read_text(encoding="utf-8")
    stylesheet = stylesheet.replace("{{FONT_SIZE}}", str(int(font)))
    if theme == "Dark":
        for light, dark in {
            "--app-bg: #F7F8FC;": "--app-bg: #101820;",
            "--card-bg: #FFFFFF;": "--card-bg: #1C2733;",
            "--sidebar-bg: #253858;": "--sidebar-bg: #17263F;",
            "--text: #252B3B;": "--text: #F4F7FB;",
            "--muted: #667085;": "--muted: #B8C2D0;",
            "--border: #E2E8F0;": "--border: #344252;",
            "--soft-row: #F8FAFC;": "--soft-row: #202D3A;",
            "--shadow: 0 2px 8px rgba(37, 56, 88, .05);": "--shadow: 0 2px 8px rgba(0,0,0,.16);",
        }.items():
            stylesheet = stylesheet.replace(light, dark)
        stylesheet = stylesheet.replace("background: #FFFFFF", "background: var(--card-bg)")
        stylesheet = stylesheet.replace("background:#FFFFFF", "background:var(--card-bg)")
    st.markdown(f"<style>{stylesheet}</style>", unsafe_allow_html=True)


@st.fragment(run_every="0.8s")
def piper_audio_panel(word, voice_id, speed, volume, auto_play, repeat_twice, delay, key, button_label="Generate / Play word"):
    """Non-blocking Piper synthesis with browser controls for local WAV playback."""
    cache = audio_engine.cached_audio(word, voice_id, speed, volume)
    job_slot = f"piper_job_{key}"
    ready_slot = f"piper_ready_{key}"
    error_slot = f"piper_error_{key}"
    error_message_slot = f"piper_error_message_{key}"
    if auto_play and cache is None and st.session_state.get(f"piper_auto_requested_{key}") != True:
        st.session_state[f"piper_auto_requested_{key}"] = True
        job_key, _ = audio_engine.request_audio(word, voice_id, speed, volume)
        st.session_state[job_slot] = job_key
    if st.button(button_label, key=f"piper_play_{key}", type="primary" if cache is None else "secondary"):
        job_key, _ = audio_engine.request_audio(word, voice_id, speed, volume)
        st.session_state[job_slot] = job_key
        st.session_state[ready_slot] = False
        st.session_state.pop(error_slot, None)
        st.session_state.pop(error_message_slot, None)

    cache = audio_engine.cached_audio(word, voice_id, speed, volume)
    job_key = st.session_state.get(job_slot)
    if cache is None and job_key:
        future = audio_engine.cached_job(job_key)
        if future is not None and future.done():
            try:
                cache = future.result()
                st.session_state[ready_slot] = True
                st.rerun(scope="app")
            except Exception as exc:
                st.session_state[ready_slot] = False
                if st.session_state.get(error_slot) != job_key:
                    st.session_state[error_slot] = job_key
                    st.session_state[error_message_slot] = str(exc)
                st.error(f"Piper audio generation failed: {st.session_state.get(error_message_slot, 'unknown error')}")
                st.info("Open Settings → Text-to-Speech and use Check voice to verify the selected model.")
        elif future is not None:
            st.info("Generating this word locally with Piper…")
    if cache:
        st.session_state[ready_slot] = True
        data = base64.b64encode(cache.read_bytes()).decode("ascii")
        autoplay_action = "playTwice();" if repeat_twice else "playOnce();"
        autoplay_js = f"setTimeout(()=>{{{autoplay_action}}},{int(float(delay) * 1000)});" if auto_play else ""
        player_html = f"""<div style="font-family:system-ui;display:flex;gap:8px;flex-wrap:wrap;align-items:center;padding:4px 0">
        <button onclick="playOnce()" style="padding:10px 14px;border:1px solid #CBD5E1;border-radius:8px;background:#fff;color:#1f2937;font-weight:600">▶ Play / Replay</button>
        <button onclick="playTwice()" style="padding:10px 14px;border:1px solid #CBD5E1;border-radius:8px;background:#fff;color:#1f2937;font-weight:600">↻ Repeat twice</button>
        <button onclick="stopAudio()" style="padding:10px 14px;border:1px solid #CBD5E1;border-radius:8px;background:#fff;color:#1f2937;font-weight:600">■ Stop</button>
        <audio id="piperAudio" preload="auto" src="data:audio/wav;base64,{data}"></audio></div>
        <script>const a=document.getElementById('piperAudio');let twice=false;
        function playOnce(){{twice=false;a.onended=null;a.pause();a.currentTime=0;a.play().catch(()=>{{}})}}
        function playTwice(){{twice=true;a.pause();a.currentTime=0;a.onended=()=>{{if(twice){{twice=false;setTimeout(()=>{{a.currentTime=0;a.play().catch(()=>{{}})}},350)}}}};a.play().catch(()=>{{}})}}
        function stopAudio(){{twice=false;a.onended=null;a.pause();a.currentTime=0}}
        {autoplay_js}</script>"""
        components.html(player_html, height=66, scrolling=False)
    elif not auto_play and not job_key:
        st.caption("Audio is generated locally the first time you play a word, then reused from the cache.")


@st.fragment(run_every="1s")
def voice_model_panel():
    st.markdown("### Voice comparison and model status")
    for voice_id, metadata in audio_engine.VOICE_CATALOGUE.items():
        status = audio_engine.voice_status(voice_id)
        label_col, status_col, action_col = st.columns([4, 3, 2])
        label_col.write(metadata["label"])
        status_col.caption(status["message"])
        if not status["installed"]:
            if action_col.button("Download", key=f"download_voice_{voice_id}"):
                job_key, _ = audio_engine.request_voice_download(voice_id)
                st.session_state.voice_model_job = job_key
        else:
            if action_col.button("Check voice", key=f"check_voice_{voice_id}"):
                job_key, _ = audio_engine.request_voice_check(voice_id)
                st.session_state.voice_model_job = job_key
    job_key = st.session_state.get("voice_model_job")
    future = audio_engine.cached_job(job_key) if job_key else None
    if future and future.done() and st.session_state.get("voice_model_job_done") != job_key:
        try:
            message = future.result()
            st.session_state.voice_model_job_message = message
            st.session_state.voice_model_job_done = job_key
            if job_key.startswith("download:"):
                st.rerun(scope="app")
        except Exception as exc:
            st.session_state.voice_model_job_message = f"Voice check/download failed: {exc}"
            st.session_state.voice_model_job_done = job_key
    elif future and not future.done():
        st.info("Checking or downloading the voice model in the background…")
    if st.session_state.get("voice_model_job_message"):
        st.caption(st.session_state.voice_model_job_message)


init_db()
prefs = load_preferences()
if prefs.get("voice") not in audio_engine.VOICE_CATALOGUE:
    prefs["voice"] = audio_engine.DEFAULT_VOICE
prefs["accent"] = "en_US"
prefs["rate"] = min(1.2, max(0.7, float(prefs.get("rate", 0.85))))
app_css(prefs["theme"], prefs["font_size"])
st.title("Spelling Trainer")
pages = ["Dashboard", "Word Library", "Start Practice", "Mistakes", "Progress and History", "Settings"]
# Apply navigation requests before creating the keyed sidebar widget. Streamlit
# does not allow changing a widget's session-state key after that widget exists
# in the current run.
pending_page = st.session_state.pop("_pending_page", None)
if pending_page in pages:
    st.session_state["page"] = pending_page
page = st.sidebar.radio("Navigation", pages, key="page")
st.sidebar.caption("Your library and progress stay on this Mac.")


def collection_picker(label="Collection", key="collection"):
    frame = collections()
    if frame.empty:
        st.info("Import a word collection in Word Library to get started.")
        return None
    labels = {int(row.id): f"{row['name']} · {int(row.word_count):,} words" for _, row in frame.iterrows()}
    return st.selectbox(label, list(labels), format_func=lambda x: labels[x], key=key)


def show_stats(cid=None):
    filt = " WHERE w.collection_id=?" if cid else ""
    params = (cid,) if cid else ()
    total = int(db_df(f"SELECT COUNT(*) n FROM words w{filt}", params).iloc[0, 0])
    attempted = int(db_df(f"SELECT COUNT(DISTINCT a.word_id) n FROM attempts a JOIN words w ON w.id=a.word_id{filt}", params).iloc[0, 0])
    mastered = int(db_df(f"SELECT COUNT(*) n FROM mastery m JOIN words w ON w.id=m.word_id WHERE m.mastered=1" + (" AND w.collection_id=?" if cid else ""), params).iloc[0, 0])
    ans = db_df(f"SELECT SUM(a.correct=1) c,COUNT(*) n FROM attempts a JOIN words w ON w.id=a.word_id{filt}", params).iloc[0]
    return total, attempted, total-attempted, mastered, int(ans.c or 0), int(ans.n or 0)


if page == "Dashboard":
    st.markdown('<div class="hero"><h2>Your next spelling session starts here</h2><p>Listen, type, and build a lasting record of your progress.</p></div>', unsafe_allow_html=True)
    frame = collections()
    total, attempted, remaining, mastered, correct, answers = show_stats()
    cols = st.columns(4)
    for col, label, value in zip(cols, ["Library words", "Practised", "Unpractised", "Mastered"], [total, attempted, remaining, mastered]):
        col.metric(label, f"{value:,}")
    st.metric("Overall accuracy", f"{correct/answers:.1%}" if answers else "—", help=f"{correct:,} correct from {answers:,} submitted answers")
    active = active_session()
    if active:
        st.warning(f"An unfinished session is saved: **{active['collection_name']}** ({active['mode']}).")
        if st.button("Resume previous session", type="primary"):
            st.session_state.practice_sid = active["id"]
            st.session_state["_pending_page"] = "Start Practice"
            st.rerun()
    if not frame.empty:
        st.subheader("Collection progress")
        stats = []
        for _, row in frame.iterrows():
            t, a, u, m, _, _ = show_stats(int(row.id))
            stats.append({"Collection": row["name"], "Total": t, "Practised": a, "Unpractised": u, "Mastered": m})
        st.dataframe(pd.DataFrame(stats), hide_index=True, use_container_width=True)
        st.bar_chart(pd.DataFrame(stats).set_index("Collection")[["Practised", "Mastered"]])
    mistakes = db_df("SELECT w.spelling,COUNT(*) AS incorrect_attempts FROM attempts a JOIN words w ON w.id=a.word_id WHERE a.correct=0 GROUP BY w.id ORDER BY incorrect_attempts DESC,w.normalized")
    st.subheader("Most frequently misspelled words")
    st.dataframe(mistakes, hide_index=True, use_container_width=True) if not mistakes.empty else st.caption("Mistakes will appear here after practice.")
    history = db_df("SELECT s.started_at,c.name collection,s.mode,s.status,s.total,COALESCE(SUM(sw.correct=1),0) correct,COALESCE(SUM(sw.correct=0),0) incorrect FROM sessions s JOIN collections c ON c.id=s.collection_id LEFT JOIN session_words sw ON sw.session_id=s.id AND sw.state='done' GROUP BY s.id ORDER BY s.started_at DESC")
    st.subheader("Practice history")
    st.dataframe(history, hide_index=True, use_container_width=True) if not history.empty else st.caption("Your practice sessions will be listed here.")

elif page == "Word Library":
    st.header("Word Library")
    st.caption("Preferred format: UTF-8 TXT with one word per line. Spaces and commas also separate words. CSV imports use the column named 'word'; meaning, example, and category columns are ignored.")
    uploaded = st.file_uploader("Choose TXT, CSV, or DOCX files", type=["txt", "csv", "docx"], accept_multiple_files=True)
    st.caption("The app has no word-count or selected-file-count cap. Streamlit limits each upload to 200 MB by default (configurable); files over the active platform limit are blocked before import.")
    prepared = []
    for file_index, f in enumerate(uploaded or []):
        payload = f.getvalue()
        digest = hashlib.sha256(payload).hexdigest()[:12]
        try:
            report = inspect_word_import(f.name, payload)
        except ValueError as exc:
            st.error(f"{f.name}: {exc}")
            continue
        with st.expander(f"Preview: {f.name}", expanded=True):
            m1, m2, m3 = st.columns(3)
            m1.metric("Words extracted", f"{report['total_extracted']:,}")
            m2.metric("Unique words", f"{report['unique_count']:,}")
            m3.metric("Duplicates detected", f"{report['duplicate_count']:,}")
            st.dataframe(pd.DataFrame(report["entries"]), hide_index=True, use_container_width=True)
            suspicious = report["suspicious"]
            excluded = []
            if suspicious:
                st.warning("Some entries look like grammatical labels or document text. Review them below; they are not removed automatically.")
                st.caption("Common labels detected: noun, verb, adjective, adverb, abbreviations such as n./v./adj., and single-letter entries.")
                excluded = st.multiselect(
                    "Exclude suspicious entries from this import if appropriate",
                    options=suspicious,
                    default=[],
                    key=f"exclude_suspicious_{digest}",
                )
            include_file = st.checkbox(f"Include {f.name}", value=True, key=f"include_import_{digest}_{file_index}")
            prepared.append({"name": f.name, "payload": payload, "report": report, "excluded": set(excluded), "include": include_file})
    if uploaded:
        selected_files = [item for item in prepared if item["include"] and any(w.casefold() not in {e.casefold() for e in item["excluded"]} for w in item["report"]["words"])]
        if st.button("Confirm and import selected files", type="primary", disabled=not selected_files):
            for item in selected_files:
                try:
                    excluded_keys = {word.casefold() for word in item["excluded"]}
                    parsed_words = [word for word in item["report"]["words"] if word.casefold() not in excluded_keys]
                    if not parsed_words:
                        st.error(f"{item['name']}: no words remain after review; file was not imported.")
                        continue
                    cid, count, safe_name = add_collection(item["name"], parsed_words, item["name"])
                    filename = Path(item["name"]).name
                    if not filename or filename in {".", ".."}:
                        raise ValueError("The uploaded filename is invalid.")
                    target = WORDS_DIR / filename
                    if target.exists():
                        suffix = Path(filename).suffix
                        target = WORDS_DIR / f"{Path(filename).stem}_{uuid.uuid4().hex[:8]}{suffix}"
                    target.write_bytes(item["payload"])
                    with connect() as con:
                        con.execute("UPDATE collections SET source=? WHERE id=?", (str(Path("words") / target.name), cid))
                    duplicate_count = item["report"]["total_extracted"] - item["report"]["unique_count"]
                    excluded_count = item["report"]["unique_count"] - len(parsed_words)
                    st.success(
                        f"Import complete: {count:,} words saved to **{safe_name}**; "
                        f"{duplicate_count:,} duplicate entries skipped and {excluded_count:,} reviewed entries excluded. "
                        "The full collection is available below and for practice. Original file preserved in data/words/."
                    )
                except Exception as exc:
                    st.error(f"Could not import {item['name']}: {exc}")
            st.rerun()
    with st.expander("Add a collection manually"):
        name = st.text_input("Collection name", key="manual_name")
        words_text = st.text_area("Enter one word per line", height=140, key="manual_words")
        if st.button("Add collection"):
            if not name.strip() or not words_text.strip():
                st.error("Enter a collection name and at least one word.")
            else:
                _, count, safe_name = add_collection(name, words_text.splitlines())
                st.success(f"Added {count:,} unique words to {safe_name}.")
                st.rerun()
    frame = collections()
    if frame.empty:
        st.info("No collections yet. Import a TXT or CSV file above.")
    else:
        st.subheader("Collections")
        st.caption("Deleting a collection permanently removes its words and all associated practice history. The linked imported file is also removed if it is stored inside data/words/.")
        for _, collection_row in frame.iterrows():
            row_id = int(collection_row["id"])
            name_col, count_col, source_col, delete_col = st.columns([4, 1, 3, 1])
            name_col.markdown(f"**{collection_row['name']}**")
            count_col.write(f"{int(collection_row['word_count']):,} words")
            source_path = managed_word_file(collection_row["source"])
            source_col.caption(f"Imported file: {source_path.name if source_path else 'not available'}")
            if delete_col.button("Delete", key=f"delete_collection_{row_id}", type="secondary"):
                st.session_state.pending_delete_collection = row_id
                st.rerun()
            if source_path and source_path.suffix.casefold() == ".txt":
                with source_col:
                    if st.button("Delete TXT file only", key=f"delete_source_{row_id}"):
                        st.session_state.pending_delete_source = row_id
                        st.rerun()

        pending_id = st.session_state.get("pending_delete_collection")
        if pending_id:
            pending_row = frame[frame.id == pending_id]
            if not pending_row.empty:
                pending_name = pending_row.iloc[0]["name"]
                st.error(f"Confirm deletion of **{pending_name}**? This permanently deletes its words, active sessions, answers, mistakes, mastery records, and practice history.")
                yes, no = st.columns(2)
                if yes.button("Permanently delete collection", type="primary", key="confirm_delete_collection"):
                    active = active_session()
                    if active and active["collection_id"] == pending_id:
                        for key in ("practice_sid", "feedback", "auto_token"):
                            st.session_state.pop(key, None)
                    delete_collection(pending_id)
                    st.session_state.pop("pending_delete_collection", None)
                    st.success(f"Deleted {pending_name} and its associated practice history.")
                    st.rerun()
                if no.button("Cancel", key="cancel_delete_collection"):
                    st.session_state.pop("pending_delete_collection", None)
                    st.rerun()

        pending_source_id = st.session_state.get("pending_delete_source")
        if pending_source_id:
            pending_row = frame[frame.id == pending_source_id]
            if not pending_row.empty:
                pending_name = pending_row.iloc[0]["name"]
                st.warning(f"Delete only the imported TXT file for **{pending_name}**? The SQLite collection, words, and all practice history will remain available.")
                yes, no = st.columns(2)
                if yes.button("Delete TXT file only", type="primary", key="confirm_delete_source"):
                    try:
                        delete_collection_source_file(pending_source_id)
                        st.success("Imported TXT file deleted. Collection and practice history were retained.")
                    except ValueError as exc:
                        st.error(str(exc))
                    st.session_state.pop("pending_delete_source", None)
                    st.rerun()
                if no.button("Cancel", key="cancel_delete_source"):
                    st.session_state.pop("pending_delete_source", None)
                    st.rerun()

        cid = collection_picker()
        if cid:
            with connect() as con:
                q = st.text_input("Search words", key="library_search").strip()
                if q:
                    words_df = pd.read_sql_query("SELECT id,spelling FROM words WHERE collection_id=? AND spelling LIKE ? ORDER BY normalized", con, params=(cid, f"%{q}%"))
                else:
                    words_df = pd.read_sql_query("SELECT id,spelling FROM words WHERE collection_id=? ORDER BY normalized", con, params=(cid,))
            st.caption(f"Showing all {len(words_df):,} matching words alphabetically.")
            st.dataframe(words_df.rename(columns={"spelling":"Word"}), hide_index=True, use_container_width=True)
            with st.expander("Add or edit a word"):
                old = st.selectbox("Existing word to edit (or choose Add new)", ["Add new"] + words_df["spelling"].tolist(), key="edit_choice")
                new_word = st.text_input("Word spelling", value="" if old == "Add new" else old, key="edit_word")
                if st.button("Save word"):
                    if new_word.strip():
                        with connect() as con:
                            if old == "Add new":
                                con.execute("INSERT OR IGNORE INTO words(collection_id,spelling,normalized,created_at) VALUES (?,?,?,?)", (cid,new_word.strip(),new_word.strip().casefold(),datetime.now().isoformat(timespec="seconds")))
                            else:
                                con.execute("UPDATE words SET spelling=?,normalized=? WHERE collection_id=? AND spelling=?", (new_word.strip(),new_word.strip().casefold(),cid,old))
                        st.success("Word saved."); st.rerun()
            with st.expander("Delete a word"):
                selected = st.selectbox("Word to delete", words_df["spelling"].tolist(), key="delete_word")
                if st.button("Delete selected word"):
                    with connect() as con:
                        con.execute("DELETE FROM words WHERE collection_id=? AND spelling=?", (cid, selected))
                    st.success("Word deleted from this collection."); st.rerun()

elif page == "Start Practice":
    st.header("Start Practice")
    active = active_session()
    if active and st.session_state.get("practice_sid") != active["id"]:
        st.info(f"Saved session ready to resume: {active['collection_name']} · {active['mode']} · {active['current_index']}/{active['total']} completed.")
        if st.button("Resume saved session", type="primary"):
            st.session_state.practice_sid = active["id"]; st.rerun()
    if "practice_sid" not in st.session_state or (active and st.session_state.practice_sid != active["id"]):
        cid = collection_picker()
        if cid:
            mode = st.radio("Practice mode", ["All Words", "Unpractised Words", "Previous Mistakes", "Alphabetical Practice", "Custom Practice"], horizontal=True)
            latest_sid = None
            letters = None
            scope = "All historical mistakes"
            inner_mode = mode
            if mode == "Previous Mistakes":
                scope = st.radio("Mistake set", ["Most recent practice session", "All historical mistakes"], horizontal=True)
                if scope == "Most recent practice session":
                    row = db_df("SELECT id FROM sessions WHERE status='completed' ORDER BY ended_at DESC LIMIT 1")
                    latest_sid = row.iloc[0,0] if not row.empty else "none"
            if mode == "Alphabetical Practice":
                alpha_choice = st.radio("Letters", ["Entire alphabet A–Z", "Individual letter", "Multiple letters", "Letter range"], horizontal=True)
                if alpha_choice == "Entire alphabet A–Z": letters = list("ABCDEFGHIJKLMNOPQRSTUVWXYZ")
                elif alpha_choice == "Individual letter": letters = [st.selectbox("Choose a letter", list("ABCDEFGHIJKLMNOPQRSTUVWXYZ"))]
                elif alpha_choice == "Multiple letters":
                    letters = st.multiselect("Choose letters", list("ABCDEFGHIJKLMNOPQRSTUVWXYZ"), default=["A","B","C"])
                else:
                    start = st.selectbox("From", list("ABCDEFGHIJKLMNOPQRSTUVWXYZ"), index=0)
                    end = st.selectbox("To", list("ABCDEFGHIJKLMNOPQRSTUVWXYZ"), index=5)
                    letters = list("ABCDEFGHIJKLMNOPQRSTUVWXYZ")[min(ord(start),ord(end))-65:max(ord(start),ord(end))-64]
                alpha_filter = st.radio("Filter", ["All matching words", "Only unpractised matching words", "Only previously incorrect matching words"], horizontal=True)
                inner_mode = {"All matching words":"All Words", "Only unpractised matching words":"Unpractised Words", "Only previously incorrect matching words":"Previous Mistakes"}[alpha_filter]
                if alpha_filter == "Only previously incorrect matching words":
                    mistake_scope = st.radio("Incorrect words", ["Most recent practice session", "All historical mistakes"], horizontal=True)
                    latest_row = db_df("SELECT id FROM sessions WHERE status='completed' ORDER BY ended_at DESC LIMIT 1")
                    latest_sid = None if mistake_scope == "All historical mistakes" else (latest_row.iloc[0,0] if not latest_row.empty else "none")
            pool = candidates(cid, inner_mode, letters, latest_sid)
            st.caption(f"Available words: {len(pool):,}")
            requested = st.number_input(
                "Words in this session", min_value=1, max_value=max(1, len(pool)),
                value=min(max(1, int(prefs["default_size"])), max(1, len(pool))),
                help="Choose any number up to the words available in this practice set. No words are duplicated to fill a session.",
            )
            if st.button("Begin practice", type="primary", disabled=not pool):
                if mode == "All Words": pool = candidates(cid,"All Words")
                if mode == "Previous Mistakes": pool = candidates(cid,"Previous Mistakes",latest_sid=latest_sid)
                if prefs["order"] == "Random": random.shuffle(pool)
                selected = pool[:min(int(requested),len(pool))]
                sid = create_session(cid, mode + (f" ({scope})" if mode == "Previous Mistakes" else ""), selected)
                st.session_state.practice_sid = sid
                st.session_state.feedback = None
                st.rerun()
    sid = st.session_state.get("practice_sid")
    if sid:
        with connect() as con:
            ss = con.execute("SELECT s.*,c.name collection_name FROM sessions s JOIN collections c ON c.id=s.collection_id WHERE s.id=?", (sid,)).fetchone()
            ss = dict(ss) if ss else None
        if not ss or ss["status"] != "active":
            st.session_state.pop("practice_sid", None)
            st.rerun()
        q = current_question(sid)
        if not q:
            finish_session(sid)
            st.session_state.pop("practice_sid", None)
            st.success("Session complete. Your answers have been saved.")
            _, correct, incorrect = session_stats(sid)
            st.metric("Session accuracy", f"{correct/(correct+incorrect):.1%}" if correct+incorrect else "—")
            if st.button("Start another session"):
                st.rerun()
        else:
            done, correct, incorrect = session_stats(sid)
            st.progress(done / ss["total"] if ss["total"] else 1.0)
            a,b,c = st.columns(3); a.metric("Question", f"{done+1} / {ss['total']}"); b.metric("Correct", correct); c.metric("Accuracy", f"{correct/(done+incorrect):.0%}" if done+incorrect else "—")
            st.caption(f"{ss['collection_name']} · {ss['mode']}")
            st.markdown("### Listen, then type the spelling")
            settings = load_preferences()
            voice_id = settings.get("voice", audio_engine.DEFAULT_VOICE)
            speed = min(1.2, max(0.7, float(settings.get("rate", 0.85))))
            volume = float(settings.get("volume", 1.0))
            widget_key = f"{sid}_{q['position']}_{voice_id}_{speed:.2f}_{volume:.2f}"
            st.caption(f"Piper TTS · {audio_engine.VOICE_CATALOGUE.get(voice_id, {}).get('label', voice_id)} · {speed:.2f}× speed")
            piper_audio_panel(q["spelling"], voice_id, speed, volume, bool(settings.get("auto_play", True)), bool(settings.get("repeat_word_twice", False)), float(settings.get("delay", 0.7)), widget_key)
            cached = audio_engine.cached_audio(q["spelling"], voice_id, speed, volume)
            audio_ready = bool(cached) or bool(st.session_state.get(f"piper_ready_{widget_key}"))
            submitted = skipped = False
            answer = ""
            if audio_ready:
                with st.form(f"answer_{sid}_{q['position']}", clear_on_submit=True):
                    answer = st.text_input("Your spelling", label_visibility="collapsed", placeholder="Type the word you heard", key=f"answer_text_{sid}_{q['position']}")
                    submit, skip = st.columns(2)
                    submitted = submit.form_submit_button("Submit · Enter", type="primary", use_container_width=True)
                    skipped = skip.form_submit_button("Skip", use_container_width=True)
            else:
                st.warning("This question stays open until Piper generates its audio. Try the play button above or check the voice model in Settings.")
            if submitted or skipped:
                if submitted and not answer.strip():
                    st.error("Type an answer, or choose Skip.")
                else:
                    final_answer = answer.strip() if submitted else "[skipped]"
                    is_correct = bool(submitted and final_answer.casefold() == q["spelling"].strip().casefold())
                    record_answer(sid,q["position"],q["word_id"],final_answer,is_correct)
                    st.session_state.feedback = {"correct":is_correct,"answer":final_answer,"word":q["spelling"],"skipped":not submitted}
                    sync_mistake_exports(sid)
                    st.rerun()
            fb = st.session_state.get("feedback")
            if fb:
                if fb["skipped"]: st.warning(f"Skipped. Correct spelling: **{fb['word']}**")
                elif fb["correct"]: st.success("Correct!")
                else: st.error(f"Incorrect. You entered **{fb['answer']}**. Correct spelling: **{fb['word']}**")
                if st.button("Next word", type="primary"):
                    st.session_state.feedback = None; st.session_state.auto_token = None; st.rerun()
            if st.button("End and save session"):
                with connect() as con:
                    con.execute("UPDATE sessions SET status='interrupted' WHERE id=?", (sid,))
                st.session_state.pop("practice_sid", None); st.rerun()

elif page == "Mistakes":
    st.header("Mistakes")
    sync_mistake_exports()
    frame = db_df("SELECT w.spelling AS correct_spelling,a.answer AS incorrect_spelling,COUNT(*) AS incorrect_attempts,MAX(a.created_at) AS last_incorrect_attempt,CASE WHEN COALESCE(m.mastered,0)=1 THEN 'Yes' ELSE 'No' END AS mastered,w.collection_id FROM attempts a JOIN words w ON w.id=a.word_id LEFT JOIN mastery m ON m.word_id=w.id WHERE a.correct=0 GROUP BY w.id,a.answer ORDER BY incorrect_attempts DESC,last_incorrect_attempt DESC")
    if frame.empty: st.info("No mistakes recorded yet.")
    else:
        query = st.text_input("Search mistakes")
        if query: frame = frame[frame.apply(lambda r: query.casefold() in str(r).casefold(), axis=1)]
        st.dataframe(frame.drop(columns=["collection_id"]), hide_index=True, use_container_width=True)
        st.download_button("Export mistakes CSV", frame.drop(columns=["collection_id"]).to_csv(index=False).encode(), "mistakes.csv", "text/csv")
        st.download_button("Export incorrect words TXT", ("\n".join(frame.correct_spelling.drop_duplicates())+"\n").encode(), "mistakes.txt", "text/plain")
        if st.button("Refresh mistake files"):
            sync_mistake_exports(); st.success(f"Updated files in {MISTAKES_DIR}")
        st.caption("Mastered words leave the active revision list automatically; their historical attempts remain available above.")

elif page == "Progress and History":
    st.header("Progress and History")
    frame = db_df("SELECT s.id,s.started_at,c.name AS collection,s.mode,s.status,s.total,COALESCE(SUM(sw.correct=1),0) AS correct,COALESCE(SUM(sw.correct=0),0) AS incorrect,ROUND(100.0*COALESCE(SUM(sw.correct=1),0)/NULLIF(SUM(sw.state='done'),0),1) AS accuracy,s.duration_seconds FROM sessions s JOIN collections c ON c.id=s.collection_id LEFT JOIN session_words sw ON sw.session_id=s.id GROUP BY s.id ORDER BY s.started_at DESC")
    if frame.empty: st.info("No practice sessions yet.")
    else:
        display = frame.drop(columns=["id"]).copy(); display["duration_seconds"] = display.duration_seconds.fillna(0).round().astype(int)
        st.dataframe(display.rename(columns={"started_at":"Date", "collection":"Collection", "mode":"Mode", "status":"Status", "total":"Words", "correct":"Correct", "incorrect":"Incorrect", "accuracy":"Accuracy %", "duration_seconds":"Duration (sec)"}), hide_index=True, use_container_width=True)
        sid = st.selectbox("Review a session", frame.id.tolist(), format_func=lambda x: f"{frame.loc[frame.id==x,'started_at'].iloc[0]} · {frame.loc[frame.id==x,'collection'].iloc[0]} · {frame.loc[frame.id==x,'mode'].iloc[0]}")
        review = db_df("SELECT w.spelling,a.answer,a.correct,a.created_at FROM attempts a JOIN words w ON w.id=a.word_id WHERE a.session_id=? ORDER BY a.id", (sid,))
        if not review.empty: st.dataframe(review.rename(columns={"spelling":"Correct spelling", "answer":"Submitted answer", "correct":"Correct", "created_at":"Date"}), hide_index=True, use_container_width=True)
        else: st.caption("No answers were submitted in this session.")
    col = collection_picker("Progress by collection", "history_collection")
    if col:
        t,a,u,m,c,n=show_stats(col)
        x=st.columns(4); x[0].metric("Total",t);x[1].metric("Practised",a);x[2].metric("Unpractised",u);x[3].metric("Mastered",m)

else:
    st.header("Settings")
    st.subheader("Text-to-Speech")
    st.caption("Speech engine: Piper TTS · Accent: American English (en_US) · Synthesis runs locally; there is no browser SpeechSynthesis fallback.")
    voice_model_panel()
    installed_voices = [voice_id for voice_id in audio_engine.VOICE_CATALOGUE if audio_engine.voice_status(voice_id)["installed"]]
    if not installed_voices:
        st.error("No Piper voice model is installed. Download a voice above, then save a selection here.")
    with st.form("settings"):
        voice_options = installed_voices or [audio_engine.DEFAULT_VOICE]
        saved_voice = prefs["voice"] if prefs["voice"] in voice_options else voice_options[0]
        voice = st.selectbox("Preferred Piper voice", voice_options, index=voice_options.index(saved_voice), format_func=lambda v: audio_engine.VOICE_CATALOGUE[v]["label"], disabled=not installed_voices)
        rate = st.slider("Speaking speed", 0.7, 1.2, float(prefs["rate"]), 0.05)
        volume = st.slider("Audio volume", 0.0, 1.0, float(prefs["volume"]), 0.05)
        auto_play = st.checkbox("Automatically play each new word", bool(prefs["auto_play"]))
        repeat_word_twice = st.checkbox("Repeat each word twice with a short pause", bool(prefs.get("repeat_word_twice", False)))
        delay = st.slider("Delay before automatic playback (seconds)", 0.0, 3.0, float(prefs["delay"]), 0.1)
        st.markdown("**Default accent:** American English (en_US)")
        default_size = st.number_input("Default practice size", min_value=1, value=max(1, int(prefs["default_size"])), help="Any positive number is allowed; a session uses no more than the words available in its selected practice set.")
        order = st.selectbox("Question order", ["Random","Sequential"], index=["Random","Sequential"].index(prefs["order"]))
        mastery_sessions = st.number_input("Correct answers in separate sessions to master a word", min_value=2, value=int(prefs["mastery_sessions"]))
        theme = st.selectbox("Theme", ["Light","Dark"], index=["Light","Dark"].index(prefs["theme"]))
        font_size = st.slider("Font size", 14, 24, int(prefs["font_size"]))
        if st.form_submit_button("Save settings", type="primary"):
            save_preferences({"accent":"en_US","voice":voice,"rate":rate,"volume":volume,"auto_play":auto_play,"repeat_word_twice":repeat_word_twice,"delay":delay,"default_size":int(default_size),"order":order,"mastery_sessions":int(mastery_sessions),"theme":theme,"font_size":font_size})
            st.success("Settings saved."); st.rerun()
    st.markdown("#### Voice comparison samples")
    st.caption("Use the same sample word and speed for each installed voice, then click Play / Replay to compare them in your browser.")
    if installed_voices:
        sample_word = st.selectbox("Sample pronunciation", ["accommodate", "acknowledgement", "entrepreneur", "particularly", "pronunciation", "comfortable", "miscellaneous", "February", "Worcestershire", "responsibility"], key="voice_sample_word")
        sample_voice = st.selectbox("Voice to audition", installed_voices, index=installed_voices.index(prefs["voice"] if prefs["voice"] in installed_voices else installed_voices[0]), format_func=lambda v: audio_engine.VOICE_CATALOGUE[v]["label"], key="voice_sample_model")
        piper_audio_panel(sample_word, sample_voice, float(prefs["rate"]), float(prefs["volume"]), False, False, 0.0, f"sample_{sample_voice}_{sample_word}_{prefs['rate']:.2f}_{prefs['volume']:.2f}", button_label="Test voice")
    st.markdown("#### Audio cache")
    cache_files = list(audio_engine.AUDIO_DIR.rglob("*.wav")) if audio_engine.AUDIO_DIR.exists() else []
    st.caption(f"{len(cache_files):,} cached WAV files · {sum(p.stat().st_size for p in cache_files) / (1024 * 1024):.1f} MB")
    if st.button("Clear audio cache"):
        removed = audio_engine.clear_audio_cache()
        st.success(f"Cleared {removed:,} cached audio files. Voice models and spelling data were kept.")
    st.divider(); st.subheader("Backup and restore")
    if st.button("Create database backup"):
        snapshot_backup(); st.success("Backup created in the backups folder.")
    backup_files = sorted(BACKUPS.glob("spelling_history_*.db"), key=lambda p:p.stat().st_mtime, reverse=True)
    if backup_files:
        chosen = st.selectbox("Restore a local backup", backup_files, format_func=lambda p:p.name)
        if st.button("Restore selected backup"):
            snapshot_backup()
            with sqlite3.connect(chosen) as src, connect() as dst:
                src.backup(dst)
            st.success("Database restored. Reloading…"); st.rerun()
    restore_file = st.file_uploader("Or restore from a SQLite backup file", type=["db","sqlite","sqlite3"])
    if restore_file and st.button("Restore uploaded backup"):
        temp = BACKUPS / "uploaded_restore.db"
        temp.write_bytes(restore_file.getvalue())
        snapshot_backup()
        with sqlite3.connect(temp) as src, connect() as dst: src.backup(dst)
        temp.unlink(missing_ok=True); st.success("Uploaded database restored."); st.rerun()
    st.caption("Automatic database snapshots are created before each practice answer and before restoring a backup. All snapshots are retained; available disk space is the only storage limit.")

