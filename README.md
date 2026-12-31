# Spelling Trainer

A local, single-user spelling practice app built with Python, Streamlit, SQLite, and Pandas. Spelling audio uses locally installed Piper TTS models; no cloud service or paid API is needed.

## Install on macOS

1. This project currently has an existing Python 3.9.6 environment at `.venv`. In Terminal, go to this project folder:

   ```sh
   cd "/Users/sanjayyadav/Desktop/untitled folder 6"
   ```

2. Create a dedicated Piper environment and install the packages. This leaves the existing `.venv` unchanged:

   ```sh
   .venv/bin/python -m venv .venv-tts
   source .venv-tts/bin/activate
   python -m pip install --upgrade pip
   pip install -r requirements.txt
   ```

   Piper 1.9.3 and ONNX Runtime install as arm64 macOS wheels in this isolated Python 3.9 environment. Piper's current Python API is `from piper_tts import PiperVoice, SynthesisConfig`.

## Launch and stop

Launch with the project launcher, which always uses `.venv-tts`:

```sh
./launch.command
```

Open <http://localhost:8501> in your browser. To stop the local server, focus the Terminal window and press **Control+C**. You can also double-click `launch.command` in Finder. The app can be started again with the same launcher; saved data is retained.

## Use

- Import one or more `.txt`, `.csv`, or `.docx` files in **Word Library**. TXT files are read as UTF-8 and accept one word per line or words separated by spaces and commas. CSV imports require a `word` column (also accepts recognized spelling/vocabulary synonyms) and ignore optional meaning, example, and category columns. DOCX imports extract paragraph and table-cell text with `python-docx`. Before import, the app previews extracted tokens, unique count, duplicates, and likely labels or unwanted entries; you can exclude suspicious tokens. The app imports every valid unique word with no fixed word-count cap and reports the number saved, duplicates skipped, and reviewed entries excluded. Source bytes are copied under `data/words/` without changing their content or order. Unsupported, invalid, or text-free files show an error and are not added.
- There is no app-level word count or upload count cap. Streamlit enforces a 200 MB maximum per uploaded file by default (configurable with `server.maxUploadSize`); a file above the active platform limit is blocked before the app receives it.
- **Word Library** offers two separate delete actions. Deleting a collection removes its words, sessions, answers, mistakes, and mastery records, along with its managed imported file when that file is inside `data/words/`. Deleting only an imported TXT file keeps the SQLite collection and all practice history. Both actions require confirmation; the TXT-only action refuses files referenced by another collection.
- Practice from **Start Practice**. All Words, Unpractised Words, Previous Mistakes, Alphabetical Practice, and Custom Practice create sessions without duplicate questions. Alphabetical filters can be combined with the all, unpractised, and incorrect filters.
- Answers are compared after trimming surrounding whitespace and ignoring case. Skips are recorded as completed questions but do not count as correct or incorrect attempts.
- A session that is left open is available to resume. Use **End and save session** to leave it resumable. Completed sessions appear under **Progress and History**.
- Three correct answers in separate sessions is the default mastery rule. Mastered words leave the active `mistakes.txt` revision list; historical mistake records remain in the database and CSV.

## Local data and backups

- `data/spelling_history.db` is the source of truth for collections, words, sessions, answers, mistakes, and mastery.
- `data/preferences.json` stores the interface and speech preferences.
- `data/mistakes/mistakes.txt`, `mistakes.csv`, and `last_session_mistakes.txt` are generated exports.
- `backups/` stores automatic SQLite snapshots created before each answer and before a restore. All snapshots are retained until manually removed; available disk space is the storage limit.

For a manual backup, use **Settings → Create database backup**. You can also copy the whole project folder while the app is stopped. To restore, use **Settings → Restore a local backup** or upload a SQLite backup file there. A current snapshot is created before restoration. Restore replaces the database contents with the selected backup. Include `data/voices/` in a backup if you want to preserve offline speech; the WAV cache can be regenerated.

## Local Piper speech

Piper is the only spelling-practice speech engine; there is no browser SpeechSynthesis fallback. Model files stay under `data/voices/`; generated WAV files stay under `data/audio/<voice>/`. After initial setup, speech synthesis works offline. Settings shows each model's status, can download or check voices in the background, provides same-word voice comparisons, and can clear the WAV cache without removing models.

The default is `en_US-lessac-medium`. This setup includes `en_US-hfc_female-medium` and `en_US-hfc_male-medium` for comparison. The official catalogue also includes models such as Amy and Ryan. These three medium voices are about 63 MB each. Read the model cards before use beyond personal practice because voice training datasets can carry their own terms. Model auditioning is available in Settings: choose the same sample word and speed for each model and play it in the browser.

Practice audio cache keys include the word, model, speed, and volume. The browser WAV player offers Play / Replay, Repeat twice, and Stop. Speed defaults to 0.85× and is adjustable from 0.7× to 1.2×. The spelling answer remains unavailable until Piper successfully generates audio for the current question.

## Current scope

The application stores all user data locally and is designed for one person on one Mac. Collections are independent, and imported files are not overwritten. The Word Library displays every word in the selected collection alphabetically; search filters the full collection. Practice size is chosen as any positive number up to the words available in that practice set.
# spelling
# spelling
