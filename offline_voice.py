"""Voices that run on this PC (sherpa-onnx, CPU): used when the online voice can't be reached,
or all the time after "use the George voice".

George = Kokoro 82M (Apache 2.0), the most natural; Alan = Piper, faster and plainer. Models
live in %LOCALAPPDATA%\\JARVIS\\voices, downloaded once by install() and checked against a
known SHA-256. sherpa-onnx is pinned to 1.13.8: 2.x dropped the text-to-phoneme step these
models need.
"""
import hashlib
import json
import os
import shutil
import tarfile
import tempfile
import threading
import wave

from logging_config import log
from paths import data, write_atomic

_BASE = "https://github.com/k2-fsa/sherpa-onnx/releases/download/tts-models/"
VOICES = {
    "george": {"pack": "kokoro-en-v0_19", "mb": 305, "speaker": 9,
               "sha256": "912804855a04745fa77a30be545b3f9a5d15c4d66db00b88cbcd4921df605ac7"},
    "alan": {"pack": "vits-piper-en_GB-alan-medium", "mb": 64, "speaker": 0,
             "sha256": "a48d4017da0f77668b27bed63fe6e04dd64c6397e1fadad4f460efb0ef7c9012"},
}
_DIR = data("voices")
_CHOICE = data("voice.json")
_engines: dict = {}
_lock = threading.Lock()


def choice() -> str:
    """"online" (default), "george" or "alan"."""
    try:
        with open(_CHOICE, encoding="utf-8") as f:
            v = json.load(f).get("voice")
        return v if v in VOICES else "online"
    except (OSError, ValueError, AttributeError):
        return "online"


def choose(name: str) -> None:
    write_atomic(_CHOICE, json.dumps({"voice": name}))


def package_ok() -> bool:
    import importlib.util
    return importlib.util.find_spec("sherpa_onnx") is not None


def installed(name: str) -> bool:
    return os.path.isfile(os.path.join(_DIR, VOICES[name]["pack"], "tokens.txt"))


def ready(name: str) -> bool:
    return installed(name) and package_ok()


def best() -> str | None:
    """The voice to fall back on when the online one is down."""
    picked = choice()
    return next((v for v in ([picked] if picked in VOICES else []) + list(VOICES) if ready(v)), None)


def unpack(archive: str, name: str) -> None:
    """Check the download and put it in place in one step (never a half-unpacked voice)."""
    v = VOICES[name]
    h = hashlib.sha256()
    with open(archive, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    if h.hexdigest() != v["sha256"]:
        raise ValueError("download doesn't match its checksum")
    os.makedirs(_DIR, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix=".new-", dir=_DIR)
    try:
        with tarfile.open(archive) as t:
            for m in t.getmembers():
                parts = m.name.split("/")
                if ".." in parts or m.name.startswith("/") or ":" in m.name or not (m.isfile() or m.isdir()):
                    raise ValueError(f"unexpected entry in the archive: {m.name}")
                m.name = "/".join(parts[1:])
                if m.name:
                    t.extract(m, tmp)
        final = os.path.join(_DIR, v["pack"])
        shutil.rmtree(final, ignore_errors=True)
        os.replace(tmp, final)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def install(name: str) -> None:
    """Download a voice (once). Raises if it can't."""
    import requests
    if installed(name):
        return
    fd, path = tempfile.mkstemp(suffix=".tar.bz2")
    try:
        with os.fdopen(fd, "wb") as f, requests.get(f"{_BASE}{VOICES[name]['pack']}.tar.bz2", stream=True, timeout=30) as r:
            r.raise_for_status()
            for block in r.iter_content(1 << 20):
                f.write(block)
        unpack(path, name)
        log.info(f"  ✓ offline voice installed: {name}")
    finally:
        os.remove(path)


def _engine(name: str):
    with _lock:
        if name not in _engines:
            try:
                import onnxruntime  # noqa: F401 — first, always: both ship an onnxruntime.dll, and this
            except ImportError:     # is the order that's tested with faster-whisper in the same process
                pass
            import sherpa_onnx as so
            d = os.path.join(_DIR, VOICES[name]["pack"])
            m = so.OfflineTtsModelConfig(num_threads=4, provider="cpu")
            common = {"tokens": f"{d}/tokens.txt", "data_dir": f"{d}/espeak-ng-data"}
            if name == "george":
                m.kokoro = so.OfflineTtsKokoroModelConfig(model=f"{d}/model.onnx", voices=f"{d}/voices.bin", **common)
            else:
                m.vits = so.OfflineTtsVitsModelConfig(model=f"{d}/en_GB-alan-medium.onnx", **common)
            _engines[name] = so.OfflineTts(so.OfflineTtsConfig(model=m))
        return _engines[name]


def make(text: str, name: str) -> str:
    """Speak `text` into a temporary WAV; returns its path (the caller deletes it)."""
    import numpy as np
    audio = _engine(name).generate(text, sid=VOICES[name]["speaker"], speed=1.05)
    if len(audio.samples) == 0:
        raise RuntimeError("the offline voice made no sound")
    pcm = (np.clip(np.asarray(audio.samples), -1, 1) * 32767).astype("<i2")
    fd, path = tempfile.mkstemp(suffix=".wav")
    with os.fdopen(fd, "wb") as f, wave.open(f, "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(audio.sample_rate)
        w.writeframes(pcm.tobytes())
    return path
