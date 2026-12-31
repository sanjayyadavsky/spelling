"""Offline Piper synthesis and disk cache for Spelling Trainer."""

from __future__ import annotations

import hashlib
import importlib.util
import json
import shutil
import subprocess
import sys
import threading
import uuid
import wave
from concurrent.futures import Future, ThreadPoolExecutor
from pathlib import Path


ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
VOICES_DIR = DATA_DIR / "voices"
AUDIO_DIR = DATA_DIR / "audio"
DEFAULT_VOICE = "en_US-lessac-medium"


def _ensure_piper_import_path() -> None:
    """Expose the isolated Piper packages if Streamlit was started elsewhere.

    The main app and .venv-tts currently use the same Python minor version. Do
    not add a different Python version's native packages to this process.
    """
    try:
        if importlib.util.find_spec("piper_tts") is not None:
            return
    except (ImportError, ValueError):
        pass
    site_packages = ROOT / ".venv-tts" / "lib" / f"python{sys.version_info.major}.{sys.version_info.minor}" / "site-packages"
    package_dir = site_packages / "piper_tts"
    if package_dir.is_dir():
        sys.path.insert(0, str(site_packages))

VOICE_CATALOGUE = {
    "en_US-lessac-medium": {"label": "Lessac · American English · medium · 1 speaker", "group": "Default"},
    "en_US-hfc_female-medium": {"label": "HFC Female · American English · medium · 1 speaker", "group": "Female voice"},
    "en_US-hfc_male-medium": {"label": "HFC Male · American English · medium · 1 speaker", "group": "Male voice"},
    "en_US-amy-medium": {"label": "Amy · American English · medium · 1 speaker", "group": "Additional voice"},
    "en_US-ryan-medium": {"label": "Ryan · American English · medium · 1 speaker", "group": "Additional voice"},
}

_executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="piper-audio")
_lock = threading.RLock()
_loaded_voices = {}
_futures: dict[str, Future] = {}
_cache_epoch = 0


def _safe_voice_id(voice_id: str) -> str:
    if voice_id not in VOICE_CATALOGUE:
        raise ValueError(f"Unsupported Piper voice: {voice_id}")
    return voice_id


def model_path(voice_id: str) -> Path:
    voice_id = _safe_voice_id(voice_id)
    direct = VOICES_DIR / voice_id / f"{voice_id}.onnx"
    if direct.is_file():
        return direct
    # Piper's download CLI versions may place files directly in --data-dir.
    flat = VOICES_DIR / f"{voice_id}.onnx"
    if flat.is_file():
        return flat
    return direct


def voice_status(voice_id: str) -> dict:
    try:
        path = model_path(voice_id)
    except ValueError as exc:
        return {"installed": False, "ready": False, "message": str(exc)}
    config = Path(f"{path}.json")
    try:
        _ensure_piper_import_path()
        from piper_tts import PiperVoice  # noqa: F401
    except Exception as exc:
        return {"installed": path.is_file() and config.is_file(), "ready": False,
                "message": f"Piper package is unavailable in this Python environment: {exc}"}
    if not path.is_file() or not config.is_file():
        return {"installed": False, "ready": False, "message": "Voice model and matching .onnx.json config are not installed."}
    return {"installed": True, "ready": True, "message": f"Ready · {path.stat().st_size / 1_000_000:.1f} MB model"}


def _load_voice(voice_id: str):
    voice_id = _safe_voice_id(voice_id)
    path = model_path(voice_id)
    if not path.is_file() or not Path(f"{path}.json").is_file():
        raise RuntimeError(f"Piper voice '{voice_id}' is not installed. Install its .onnx model and matching .onnx.json file first.")
    stamp = (str(path), path.stat().st_mtime_ns, path.stat().st_size)
    with _lock:
        loaded = _loaded_voices.get(voice_id)
        if loaded and loaded[0] == stamp:
            return loaded[1]
        try:
            _ensure_piper_import_path()
            from piper_tts import PiperVoice
        except Exception as exc:
            raise RuntimeError("Piper TTS is missing. Install the app's isolated .venv-tts requirements.") from exc
        voice = PiperVoice.load(str(path))
        _loaded_voices[voice_id] = (stamp, voice)
        return voice


def cache_path(word: str, voice_id: str, speed: float, volume: float) -> Path:
    voice_id = _safe_voice_id(voice_id)
    path = model_path(voice_id)
    model_stamp = f"{path.stat().st_size}:{path.stat().st_mtime_ns}" if path.exists() else "missing"
    identity = json.dumps({"word": word.strip(), "voice": voice_id, "model": model_stamp,
                           "speed": round(float(speed), 3), "volume": round(float(volume), 3)}, sort_keys=True)
    digest = hashlib.sha256(identity.encode("utf-8")).hexdigest()
    folder = AUDIO_DIR / voice_id
    folder.mkdir(parents=True, exist_ok=True)
    return folder / f"{digest}.wav"


def cached_audio(word: str, voice_id: str, speed: float, volume: float) -> Path | None:
    path = cache_path(word, voice_id, speed, volume)
    return path if path.is_file() and path.stat().st_size > 44 else None


def _generate(word: str, voice_id: str, speed: float, volume: float, key: str, epoch: int) -> Path:
    word = word.strip()
    if not word:
        raise ValueError("Cannot synthesize an empty word.")
    path = cache_path(word, voice_id, speed, volume)
    if path.is_file() and path.stat().st_size > 44:
        return path
    voice = _load_voice(voice_id)
    try:
        _ensure_piper_import_path()
        from piper_tts import SynthesisConfig
        config = SynthesisConfig(length_scale=1.0 / float(speed), volume=float(volume), sentence_silence=0.0)
        temporary = path.with_suffix(f".{threading.get_ident()}.tmp.wav")
        with wave.open(str(temporary), "wb") as wav_file:
            voice.synthesize_wav(word, wav_file, syn_config=config)
        if temporary.stat().st_size <= 44:
            temporary.unlink(missing_ok=True)
            raise RuntimeError("Piper produced an empty audio file.")
        with _lock:
            if epoch == _cache_epoch:
                temporary.replace(path)
            else:
                temporary.unlink(missing_ok=True)
        return path
    except Exception as exc:
        if "temporary" in locals():
            temporary.unlink(missing_ok=True)
        if isinstance(exc, RuntimeError):
            raise
        raise RuntimeError(f"Piper could not generate audio for this word: {exc}") from exc


def request_audio(word: str, voice_id: str, speed: float = 0.85, volume: float = 1.0) -> tuple[str, Future]:
    """Return a shared async job; identical requests share synthesis and cache output."""
    if not 0.7 <= float(speed) <= 1.2:
        raise ValueError("Speaking speed must be between 0.7x and 1.2x.")
    if not 0.0 <= float(volume) <= 1.0:
        raise ValueError("Volume must be between 0 and 1.")
    key_path = cache_path(word, voice_id, speed, volume)
    key = str(key_path)
    completed = Future()
    if key_path.is_file() and key_path.stat().st_size > 44:
        completed.set_result(key_path)
        return key, completed
    with _lock:
        current = _futures.get(key)
        if current and not current.done():
            return key, current
        epoch = _cache_epoch
        future = _executor.submit(_generate, word, voice_id, speed, volume, key, epoch)
        _futures[key] = future
        return key, future


def generate_audio(word: str, voice_id: str, speed: float = 0.85, volume: float = 1.0) -> Path:
    """Synchronously generate or return a cached WAV; UI callers should use request_audio."""
    if not 0.7 <= float(speed) <= 1.2:
        raise ValueError("Speaking speed must be between 0.7x and 1.2x.")
    if not 0.0 <= float(volume) <= 1.0:
        raise ValueError("Volume must be between 0 and 1.")
    path = cache_path(word, voice_id, speed, volume)
    if path.is_file() and path.stat().st_size > 44:
        return path
    with _lock:
        epoch = _cache_epoch
    return _generate(word, voice_id, speed, volume, str(path), epoch)


def cached_job(key: str) -> Future | None:
    with _lock:
        return _futures.get(key)


def download_voice(voice_id: str) -> str:
    """Download one official Piper model using Piper's own downloader CLI."""
    voice_id = _safe_voice_id(voice_id)
    folder = VOICES_DIR / voice_id
    folder.mkdir(parents=True, exist_ok=True)
    command = [sys.executable, "-m", "piper_tts.download_voices", voice_id, "--data-dir", str(folder)]
    result = subprocess.run(command, capture_output=True, text=True, timeout=600)
    if result.returncode:
        detail = (result.stderr or result.stdout).strip()
        raise RuntimeError(f"Piper voice download failed: {detail or 'download command returned an error'}")
    path = model_path(voice_id)
    if not path.is_file() or not Path(f"{path}.json").is_file():
        raise RuntimeError("Piper reported a successful download but the expected model/config files are missing.")
    return f"Installed {voice_id}."


def request_voice_download(voice_id: str) -> tuple[str, Future]:
    key = f"download:{_safe_voice_id(voice_id)}"
    with _lock:
        current = _futures.get(key)
        if current and not current.done():
            return key, current
        future = _executor.submit(download_voice, voice_id)
        _futures[key] = future
        return key, future


def request_voice_check(voice_id: str) -> tuple[str, Future]:
    voice_id = _safe_voice_id(voice_id)
    key = f"check:{voice_id}"
    with _lock:
        current = _futures.get(key)
        if current and not current.done():
            return key, current
        future = _executor.submit(check_voice, voice_id)
        _futures[key] = future
        return key, future


def check_voice(voice_id: str) -> str:
    voice = _load_voice(voice_id)
    try:
        _ensure_piper_import_path()
        from piper_tts import SynthesisConfig
    except Exception as exc:
        raise RuntimeError(f"Piper SynthesisConfig import failed: {exc}") from exc
    folder = AUDIO_DIR / _safe_voice_id(voice_id)
    folder.mkdir(parents=True, exist_ok=True)
    test_path = folder / f".voice-check-{uuid.uuid4().hex}.wav"
    try:
        config = SynthesisConfig(length_scale=1.0 / 0.85, volume=0.7)
        with wave.open(str(test_path), "wb") as wav_file:
            voice.synthesize_wav("pronunciation", wav_file, syn_config=config)
        with wave.open(str(test_path), "rb") as wav_file:
            valid = wav_file.getnframes() > 0 and wav_file.getframerate() > 0 and wav_file.getnchannels() > 0
        if not valid or test_path.stat().st_size <= 44:
            raise RuntimeError("Piper loaded the model but did not produce a valid WAV file.")
    except Exception as exc:
        if isinstance(exc, RuntimeError):
            raise
        raise RuntimeError(f"Piper model loaded but test audio generation failed: {exc}") from exc
    finally:
        test_path.unlink(missing_ok=True)
    return f"{voice_id} passed package import, model load, and WAV synthesis checks (22.05 kHz PCM)."


def clear_audio_cache() -> int:
    global _cache_epoch
    root = DATA_DIR.resolve()
    target = AUDIO_DIR.resolve()
    target.relative_to(root)
    with _lock:
        _cache_epoch += 1
        for future in _futures.values():
            future.cancel()
        _futures.clear()
        _loaded_voices.clear()
    removed = 0
    if target.is_dir():
        removed = sum(1 for _ in target.rglob("*.wav"))
        shutil.rmtree(target)
    AUDIO_DIR.mkdir(parents=True, exist_ok=True)
    return removed
