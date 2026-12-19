"""Benchmark Ollama models on JARVIS's real AI prompt: command routing, answers, speed.

    py -3.10 tools/ai_bench.py llama3.1:8b [other-model ...]
    py -3.10 tools/ai_bench.py some-model@16384        # with a bigger context (num_ctx)
    set BENCH_TEMP=0 first to override OLLAMA_ROUTE_TEMPERATURE

ROUTE phrases must reach the AI (parse_intent(p)[0] == "ai"); the script lists any the parser
already handles. "routing" = the model picked a right intent; "runs" = route_plausible() would
also let JARVIS run it. Use it to compare a fine-tuned model with the current one."""
import json
import logging
import os
import re
import sys
import time

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, REPO)
logging.disable(logging.CRITICAL)

import requests  # noqa: E402
from intent_parser import parse_intent  # noqa: E402
from handlers.ai_handler import _system_prompt, command_from_reply, route_plausible  # noqa: E402

HOST = "http://127.0.0.1:11434"

# Reworded commands the parser itself misses → the intent the AI should route to.
# (The first set, "crank the music up a bit" etc., became parser rules — intent_parser
# _REWORDS — and lives in tests/test_jarvis.py Reworded. Keep these AI-bound.)
ROUTE = [
    ("the music is too much", {"volume", "app_volume"}),
    ("silence the music for a sec", {"volume", "media", "spotify_ctl", "app_volume"}),
    ("i wanna write some code", {"open_app"}),
    ("boot the gaming launcher", {"open_app"}),
    ("open up the place where i buy games", {"open_app"}),
    ("should i wear shorts today", {"weather"}),
    ("i'm sick of this song", {"media", "spotify_ctl"}),
    ("put something on", {"media", "spotify_play", "spotify_ctl"}),
    ("get me some background music", {"media", "spotify_play", "spotify_ctl"}),
    ("give me a shout in fifteen minutes", {"timer", "reminder", "alarm"}),
    ("don't let me forget to take the bins out in an hour", {"reminder"}),
    ("save what's on my screen", {"screenshot"}),
    ("how long till my laptop dies", {"battery"}),
    ("let's get some work done", {"focus"}),
    ("i need to concentrate", {"focus"}),
    ("i'm done studying", {"focus"}),
    ("where's my cv", {"find_file"}),
    ("how's the crypto market", {"crypto"}),
    ("is my internet down", {"internet_check", "net_tool", "speedtest"}),
    ("go dark", {"theme"}),
    ("my eyes hurt from the screen", {"brightness", "night_light", "theme"}),
    ("who won the f1", {"f1_results"}),
    ("where does max stand in the championship", {"f1_standings"}),
    ("what's a dollar worth in pounds", {"currency"}),
]

# Questions / chat: must NOT come back as a command; keyword must be in the answer.
ASK = [
    ("who wrote pride and prejudice", r"austen"),
    ("what port does https use by default", r"443"),
    ("which layer of the osi model does tcp work at", r"transport|layer 4|fourth"),
    ("what's the capital of australia", r"canberra"),
    ("how many bits are in a byte", r"\b8\b|eight"),
    ("what does dns stand for", r"domain name"),
    ("tell me a fun fact about octopuses", r"."),
    ("explain what a subnet mask does in one sentence", r"network|host"),
    ("i'm feeling tired today", r"."),
    ("what's the difference between ram and storage", r"."),
    ("who are you", r"."),
    ("what is the speed of light", r"299|300|186"),
]


CTX = {}


def run(model, prompt, think):
    data = {"model": model, "prompt": prompt, "system": _system_prompt(route=True),
            "stream": True, "keep_alive": "10m"}
    opts = {}
    if CTX.get(model):
        opts["num_ctx"] = CTX[model]
    from config import OLLAMA_ROUTE_TEMPERATURE
    opts["temperature"] = float(os.environ.get("BENCH_TEMP", OLLAMA_ROUTE_TEMPERATURE))
    if opts:
        data["options"] = opts
    if think is not None:
        data["think"] = think
    t0 = time.perf_counter()
    first = None
    parts = []
    stats = {}
    with requests.post(f"{HOST}/api/generate", json=data, stream=True, timeout=300) as r:
        r.raise_for_status()
        for line in r.iter_lines():
            if not line:
                continue
            c = json.loads(line)
            tok = c.get("response", "")
            if tok and first is None:
                first = time.perf_counter() - t0
            parts.append(tok)
            if c.get("done"):
                stats = c
                break
    total = time.perf_counter() - t0
    reply = "".join(parts).strip()
    reply = re.sub(r"<think>.*?</think>", "", reply, flags=re.S).strip()
    return reply, first or total, total, stats


def bench(model):
    info = requests.post(f"{HOST}/api/show", json={"model": model}).json()
    think = False if "thinking" in info.get("capabilities", []) else None
    requests.post(f"{HOST}/api/generate", json={"model": model, "keep_alive": 0})  # unload
    time.sleep(2)
    t0 = time.perf_counter()
    _, _, _, st = run(model, "hi", think)
    cold = time.perf_counter() - t0
    ps = requests.get(f"{HOST}/api/ps").json().get("models", [])
    m = next((x for x in ps if x["name"].startswith(model.split(":")[0])), {})
    gpu = m.get("size_vram", 0) / max(m.get("size", 1), 1)
    res = {"model": model, "cold": cold, "gpu": gpu, "prompt_tokens": st.get("prompt_eval_count"),
           "vram_gb": m.get("size_vram", 0) / 1e9, "fails": [], "ttft": [], "total": [], "tps": []}
    ok_route = ok_ask = ok_runs = 0
    for phrase, want in ROUTE:
        reply, ttft, total, st = run(model, phrase, think)
        cmd = command_from_reply(reply)
        got = parse_intent(cmd)[0] if cmd else None
        good = got in want
        runs = good and route_plausible(phrase, cmd, got)
        ok_route += good
        ok_runs += runs
        if not good:
            res["fails"].append(f"ROUTE {phrase!r} -> {cmd or reply[:60]!r} ({got})")
        elif not runs:
            res["fails"].append(f"FILTERED {phrase!r} -> {cmd!r} (right, but JARVIS refuses it)")
        res["ttft"].append(ttft); res["total"].append(total)
        if st.get("eval_duration"):
            res["tps"].append(st["eval_count"] / (st["eval_duration"] / 1e9))
    for q, kw in ASK:
        reply, ttft, total, st = run(model, q, think)
        cmd = command_from_reply(reply)
        sentences = len(re.findall(r"[.!?](?:\s|$)", reply))
        good = cmd is None and re.search(kw, reply.lower()) and sentences <= 3 and "*" not in reply
        ok_ask += bool(good)
        if not good:
            res["fails"].append(f"ASK {q!r} -> {reply[:90]!r}")
        res["ttft"].append(ttft); res["total"].append(total)
        if st.get("eval_duration"):
            res["tps"].append(st["eval_count"] / (st["eval_duration"] / 1e9))
    res["route"] = f"{ok_route}/{len(ROUTE)} (runs {ok_runs})"
    res["ask"] = f"{ok_ask}/{len(ASK)}"
    requests.post(f"{HOST}/api/generate", json={"model": model, "keep_alive": 0})
    return res


if __name__ == "__main__":
    missed = [p for p, _ in ROUTE if parse_intent(p)[0] != "ai"]  # all should reach the AI
    if missed:
        print("Parser already handles (not a routing test):", missed)
    for arg in sys.argv[1:]:
        model, _, ctx = arg.partition("@")
        if ctx:
            CTX[model] = int(ctx)
        r = bench(model)
        avg = lambda xs: sum(xs) / len(xs) if xs else 0  # noqa: E731
        print(f"\n=== {arg}: routing {r['route']}  answers {r['ask']}  "
              f"cold {r['cold']:.1f}s  first-word {avg(r['ttft']):.2f}s  full {avg(r['total']):.2f}s  "
              f"{avg(r['tps']):.0f} tok/s  GPU {r['gpu']:.0%} ({r['vram_gb']:.1f} GB)  "
              f"prompt {r['prompt_tokens']} tokens")
        for f in r["fails"]:
            print("   ", f)
        sys.stdout.flush()
