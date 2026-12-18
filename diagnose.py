#!/usr/bin/env python3
"""Standalone JARVIS diagnostics — for when JARVIS crashes or won't start.

    py -3.10 diagnose.py            report only
    py -3.10 diagnose.py --repair   also apply safe fixes (start Ollama, unmute, …)
    py -3.10 diagnose.py --no-open  don't open the report in Notepad

Or just double-click DIAGNOSE_JARVIS.bat. Inside a running JARVIS, say
"run diagnostics" instead — that adds live checks (threads, stuck flags, errors).
"""
import os
import sys
import time
import traceback
import importlib

# Windows consoles default to cp1252, which can't print ✓/✗ — never crash on output.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

HERE = os.path.dirname(os.path.abspath(__file__))
os.chdir(HERE)
sys.path.insert(0, HERE)

# Import order mirrors the dependency chain in CLAUDE.md, so the first failure
# points at the module that's actually broken, not one that merely imports it.
_MODULES = ["logging_config", "config", "state", "hud_bridge", "tts", "intent_parser",
            "command_catalog", "handlers", "voice_listener", "tray", "presence"]


def _say(msg=""):
    print(msg, flush=True)


def main() -> int:
    repair = "--repair" in sys.argv
    _say("JARVIS diagnostics — checking that every module loads...\n")
    broken = []
    for name in _MODULES:
        t0 = time.perf_counter()
        try:
            importlib.import_module(name)
            _say(f"  ✓  {name:<16} {int((time.perf_counter() - t0) * 1000)} ms")
        except BaseException as e:          # SystemExit from a dep check counts too
            broken.append((name, traceback.format_exc()))
            _say(f"  ✗  {name:<16} {type(e).__name__}: {e}")
            if name in ("logging_config", "config", "handlers"):
                break                       # nothing below can load without these

    if broken:
        _say("\nJARVIS can't start — a module fails to import:\n")
        for name, tb in broken:
            _say(f"── {name} " + "─" * 50)
            _say(tb)
        if "handlers" not in sys.modules:
            from paths import data
            os.makedirs(data("diagnostics"), exist_ok=True)
            path = os.path.join(data("diagnostics"), f"diag_{time.strftime('%Y%m%d_%H%M%S')}_import.txt")
            with open(path, "w", encoding="utf-8") as f:
                f.write("JARVIS — IMPORT FAILURE\n\n")
                for name, tb in broken:
                    f.write(f"── {name} ──\n{tb}\n")
            _say(f"Report saved: {path}")
            return 2

    _say("\nRunning system checks (about 20 seconds)...\n")
    from handlers.diagnostics import run_diagnostics, save_report
    rep = run_diagnostics(live=False, repair=repair,
                          progress=lambda step: _say(f"  … {step}"))
    if broken:
        rep.section("Module imports")
        for name, tb in broken:
            rep.add("FAIL", f"import {name}", tb.strip().splitlines()[-1],
                    "JARVIS will crash at startup until this is fixed")
    path = save_report(rep)
    _say("\n" + rep.text())
    _say(f"Report saved: {path}")
    if "--no-open" not in sys.argv:
        try:
            os.startfile(path)
        except OSError:
            pass
    return 1 if rep.count("FAIL") else 0


if __name__ == "__main__":
    try:
        code = main()
    except Exception:
        traceback.print_exc()
        code = 3
    os._exit(code)      # tts/pygame threads are daemons, but don't wait on them
