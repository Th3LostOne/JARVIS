"""Network tools: trace route, DNS lookup, port check, LAN scan, "tell me when the internet's back".

Everything runs from this PC (tracert, ping, arp, sockets). The only download is the IEEE
manufacturer list (standards-oui.ieee.org) for the LAN scan, fetched once and cached.
"""
import concurrent.futures as _cf
import csv
import ipaddress
import os
import re
import socket
import subprocess
import threading
import time

import requests

from logging_config import log, _NO_WINDOW
from paths import data
from tts import speak, show_or_say

_OUI_FILE = data("oui.csv")
_OUI_URL = "https://standards-oui.ieee.org/oui/oui.csv"
_oui: dict | None = None

_WORD_PORTS = {"ssh": 22, "http": 80, "https": 443, "ftp": 21, "telnet": 23, "dns": 53,
               "smtp": 25, "rdp": 3389, "remote desktop": 3389, "smb": 445, "mysql": 3306}


def spoken_host(text: str) -> str:
    """'google dot com' → 'google.com'; '192 dot 168 dot 1 dot 1' → '192.168.1.1'."""
    t = text.lower().strip().strip("'\"")
    t = re.sub(r"\s*\bdot\b\s*", ".", t)
    t = re.sub(r"^(?:https?://)?(?:the\s+)?", "", t).rstrip("/")
    t = re.sub(r"\s+(?:website|site|server)$", "", t)
    return t.replace(" ", "")


def _is_ip(h: str) -> bool:
    try:
        ipaddress.ip_address(h)
        return True
    except ValueError:
        return False


# ── Trace route ───────────────────────────────────────────────────────────────
def _tracert(host: str) -> list:
    """[(hop, ms or None, address)] — -d skips reverse lookups (3× faster)."""
    out = subprocess.run(["tracert", "-d", "-h", "20", "-w", "600", host], capture_output=True,
                         text=True, timeout=120, creationflags=_NO_WINDOW).stdout
    hops = []
    for line in out.splitlines():
        m = re.match(r"\s*(\d+)\s+(.+?)\s+([\d.:a-f]+|Request timed out\.)\s*$", line, re.I)
        if not m:
            continue
        times = [int(x) for x in re.findall(r"<?(\d+)\s*ms", m.group(2))]
        addr = "" if m.group(3).lower().startswith("request") else m.group(3)
        hops.append((int(m.group(1)), max(times) if times else None, addr))
    return hops


def handle_traceroute(target: str) -> None:
    host = spoken_host(target)
    speak(f"Tracing the route to {target}. This takes a few seconds.")
    try:
        hops = _tracert(host)
    except (OSError, subprocess.TimeoutExpired) as e:
        log.error(f"tracert failed: {e}")
        speak("The trace didn't finish.")
        return
    if not hops:
        speak(f"I couldn't reach {target}. Check the name.")
        return
    answered = [h for h in hops if h[2]]
    last = hops[-1]
    reached = bool(last[2]) and (last[2] == host or not answered or last == answered[-1])
    if reached and last[1] is not None:
        msg = f"{len(hops)} hops to {target}, {last[1]} milliseconds at the end."
    else:
        msg = f"The route stops answering after hop {answered[-1][0] if answered else 0}."
    silent = sum(1 for h in hops if not h[2])
    if silent and reached:
        msg += f" {silent} hop{'s' * (silent != 1)} didn't reply, which is normal for routers that ignore pings."
    rows = [[str(h), f"{ms} ms" if ms is not None else "*", addr or "no reply"] for h, ms, addr in hops]
    show_or_say(msg, {"title": "TRACE ROUTE", "subtitle": host.upper(), "rows": rows,
                      "cols": [[0, "w"], [0.12, "w"], [0.35, "w"]], "text": msg,
                      "row_colors": [None if r[2] != "no reply" else "dim" for r in rows]})
    log.info(f"tracert {host}: {hops}")


# ── DNS lookup ────────────────────────────────────────────────────────────────
def handle_dns_lookup(target: str) -> None:
    host = spoken_host(target)
    if _is_ip(host):
        try:
            name = socket.gethostbyaddr(host)[0]
            speak(f"{host} is {name}.")
        except OSError:
            speak(f"{host} has no reverse DNS name.")
        return
    try:
        infos = socket.getaddrinfo(host, None)
    except socket.gaierror:
        speak(f"{host} doesn't resolve. No DNS record, or a typo.")
        return
    v4 = list(dict.fromkeys(i[4][0] for i in infos if i[0] == socket.AF_INET))
    v6 = list(dict.fromkeys(i[4][0] for i in infos if i[0] == socket.AF_INET6))
    first = v4[0] if v4 else v6[0]
    msg = f"{host} is at {first}" + (f", plus {len(v4) + len(v6) - 1} more addresses." if len(v4) + len(v6) > 1 else ".")
    rows = [["IPv4", a] for a in v4] + [["IPv6", a] for a in v6]
    show_or_say(msg, {"title": "DNS LOOKUP", "subtitle": host.upper(), "rows": rows,
                      "cols": [[0, "w"], [0.15, "w"]], "text": msg})
    log.info(f"DNS {host}: {v4} {v6}")


# ── Port check ────────────────────────────────────────────────────────────────
def port_number(word: str) -> int | None:
    word = word.strip().lower()
    if word.isdigit() and 0 < int(word) < 65536:
        return int(word)
    return _WORD_PORTS.get(word)


def handle_port_check(port: str, target: str) -> None:
    host = spoken_host(target or "localhost")
    num = port_number(str(port))
    if num is None:
        speak("Which port number?")
        return
    t0 = time.perf_counter()
    try:
        with socket.create_connection((host, num), timeout=3):
            ms = int((time.perf_counter() - t0) * 1000)
        speak(f"Port {num} on {target or 'this PC'} is open, answered in {ms} milliseconds.")
    except socket.timeout:
        speak(f"Port {num} on {target or 'this PC'} didn't answer. It's filtered or the host is down.")
    except ConnectionRefusedError:
        speak(f"Port {num} on {target or 'this PC'} is closed. The host is up but nothing is listening.")
    except socket.gaierror:
        speak(f"I can't find {target}.")
    except OSError as e:
        speak(f"Couldn't check that port: {e.strerror or e}.")


# ── "What ports do I have open" — listening sockets on this PC ────────────────
_LOOPBACK = ("127.", "::1")


def listening_ports() -> list:
    """[(port, proto, process, exposed)] for every listening socket on this PC, one per
    port+proto. exposed = reachable from other devices (not only 127.0.0.1 / ::1)."""
    import psutil
    found: dict = {}
    for c in psutil.net_connections(kind="inet"):
        if not c.laddr:
            continue
        tcp = c.type == socket.SOCK_STREAM
        if tcp and c.status != psutil.CONN_LISTEN:
            continue
        if not tcp and c.raddr:                 # UDP: only unconnected (bound) sockets
            continue
        key = (c.laddr.port, "TCP" if tcp else "UDP")
        exposed = not c.laddr.ip.startswith(_LOOPBACK)
        name = found.get(key, (None, False))[0]
        if name is None:
            try:
                name = psutil.Process(c.pid).name().removesuffix(".exe") if c.pid else "System"
            except (psutil.Error, OSError):
                name = "System" if c.pid in (0, 4) else f"pid {c.pid}"
        found[key] = (name, exposed or found.get(key, (None, False))[1])
    return sorted((p, proto, n, e) for (p, proto), (n, e) in found.items())


def handle_open_ports() -> None:
    try:
        ports = listening_ports()
    except Exception as e:
        log.error(f"Listing open ports failed: {e}", exc_info=True)
        speak("I couldn't list the open ports.")
        return
    tcp = [p for p in ports if p[1] == "TCP"]
    exposed = [p for p in tcp if p[3]]
    if not tcp:
        speak("Nothing is listening for TCP connections on this PC.")
        return
    msg = (f"{len(tcp)} TCP port{'s' * (len(tcp) != 1)} listening, "
           f"{len(exposed)} reachable from other devices")
    named = []
    for port, _, name, _ in exposed:
        if name not in named:
            named.append(name)
    if named:
        msg += ": " + ", ".join(f"{p} {n}" for p, _, n, _ in exposed[:5])
        if len(exposed) > 5:
            msg += f", and {len(exposed) - 5} more"
    msg += "."
    rows = [[f"{p}/{proto}", name, "network" if exp else "this PC only"]
            for p, proto, name, exp in sorted(ports, key=lambda x: (not x[3], x[1], x[0]))]
    show_or_say(msg, {"title": "OPEN PORTS", "subtitle": "THIS PC",
                      "caption": "Listening sockets · network = reachable from other devices",
                      "rows": rows, "cols": [[0, "w"], [0.3, "w"], [1.0, "e"]],
                      "rows_title": "PORT · PROGRAM · REACHABLE FROM", "text": msg})
    log.info(f"Open ports: {len(tcp)} TCP listening, {len(exposed)} exposed, {len(ports) - len(tcp)} UDP")


# ── LAN scan ──────────────────────────────────────────────────────────────────
def _local_network() -> tuple:
    """(my IP, IPv4Network) of the interface that has the default route."""
    import psutil
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("1.1.1.1", 80))             # no packet sent — just picks the route
        me = s.getsockname()[0]
    finally:
        s.close()
    for addrs in psutil.net_if_addrs().values():
        for a in addrs:
            if a.family == socket.AF_INET and a.address == me and a.netmask:
                net = ipaddress.IPv4Network(f"{me}/{a.netmask}", strict=False)
                if net.num_addresses > 1024:   # huge corporate/campus subnet → just my /24
                    net = ipaddress.IPv4Network(f"{me}/24", strict=False)
                return me, net
    return me, ipaddress.IPv4Network(f"{me}/24", strict=False)


def _ping(ip: str) -> bool:
    r = subprocess.run(["ping", "-n", "1", "-w", "500", ip], capture_output=True, text=True,
                       creationflags=_NO_WINDOW)
    return "TTL=" in r.stdout.upper()


def _arp_table() -> dict:
    out = subprocess.run(["arp", "-a"], capture_output=True, text=True, creationflags=_NO_WINDOW).stdout
    table = {}
    for ip, mac, kind in re.findall(r"(\d+\.\d+\.\d+\.\d+)\s+([0-9a-f]{2}(?:-[0-9a-f]{2}){5})\s+(\w+)", out, re.I):
        if kind.lower() == "dynamic":
            table[ip] = mac.upper().replace("-", ":")
    return table


def _load_oui() -> dict:
    global _oui
    if _oui is not None:
        return _oui
    fresh = os.path.exists(_OUI_FILE) and time.time() - os.path.getmtime(_OUI_FILE) < 90 * 86400
    if not fresh:
        try:
            r = requests.get(_OUI_URL, timeout=30, headers={"User-Agent": "JARVIS/2.0"})
            r.raise_for_status()
            with open(_OUI_FILE, "wb") as f:
                f.write(r.content)
            log.info("Downloaded the IEEE manufacturer list.")
        except Exception as e:
            log.warning(f"Manufacturer list download failed: {e}")
    _oui = {}
    try:
        with open(_OUI_FILE, encoding="utf-8", errors="replace", newline="") as f:
            for row in csv.reader(f):
                if len(row) >= 3 and len(row[1]) == 6:
                    _oui[row[1].upper()] = row[2].strip()
    except OSError:
        pass
    return _oui


def vendor(mac: str) -> str:
    """Manufacturer from the MAC prefix. Phones/laptops with Wi-Fi privacy on use a random
    ("locally administered") MAC, which has no manufacturer."""
    if int(mac[1], 16) & 0x2:
        return "private address"
    name = _load_oui().get(mac.replace(":", "")[:6], "")
    if name.startswith("IEEE Registration"):      # a block sold on to small makers — no name here
        name = ""
    while True:                                   # "BrosTrend Technology LLC" → "BrosTrend"
        short = re.sub(r"[,\s]+(?:inc|ltd|llc|co|corp|corporation|limited|gmbh|sas|sa|ag|bv|plc|"
                       r"technologies|technology|electronics|international|communications)\.?$",
                       "", name, flags=re.I).strip(" ,.")
        if short == name:
            break
        name = short
    return name or "unknown maker"


def _name(ip: str) -> str:
    try:
        return socket.gethostbyaddr(ip)[0].split(".")[0]
    except OSError:
        return ""


def scan_network() -> tuple:
    """(my IP, gateway-ish first host, [(ip, mac, name, maker)]) sorted by address."""
    me, net = _local_network()
    hosts = [str(h) for h in net.hosts()]
    with _cf.ThreadPoolExecutor(max_workers=64) as ex:
        alive = {ip for ip, up in zip(hosts, ex.map(_ping, hosts)) if up}
    arp = _arp_table()                       # pings also fill the ARP cache for hosts that drop ICMP
    ips = sorted((alive | {ip for ip in arp if ipaddress.IPv4Address(ip) in net}) - {me},
                 key=lambda x: ipaddress.IPv4Address(x))
    with _cf.ThreadPoolExecutor(max_workers=32) as ex:
        names = dict(zip(ips, ex.map(_name, ips)))
    devices = [(ip, arp.get(ip, ""), names.get(ip, ""), vendor(arp[ip]) if ip in arp else "")
               for ip in ips]
    return me, str(net), devices


def handle_network_scan() -> None:
    speak("Scanning your network. About ten seconds.")
    try:
        me, net, devices = scan_network()
    except Exception as e:
        log.error(f"LAN scan failed: {e}", exc_info=True)
        speak("The network scan failed.")
        return
    makers = [d[3] for d in devices if d[3] and d[3] not in ("unknown maker", "private address")]
    private = sum(1 for d in devices if d[3] == "private address")
    msg = f"{len(devices)} other device{'s' * (len(devices) != 1)} on your network"
    if makers:
        common = sorted(set(makers), key=makers.count, reverse=True)[:3]
        msg += ", including " + ", ".join(common[:-1]) + (" and " if len(common) > 1 else "") + common[-1]
    msg += "."
    if private:
        msg += f" {private} use{'s' * (private == 1)} a private address, usually a phone or laptop."
    rows = [[ip, name or "—", maker or "—", mac or "—"] for ip, mac, name, maker in devices]
    show_or_say(msg, {"title": "NETWORK SCAN", "subtitle": net, "caption": f"This PC: {me}",
                      "rows": rows, "cols": [[0, "w"], [0.2, "w"], [0.45, "w"], [1.0, "e"]],
                      "rows_title": "DEVICES", "text": msg})
    log.info(f"LAN scan {net}: {len(devices)} devices")


# ── "Tell me when the internet's back" ────────────────────────────────────────
_watching = threading.Event()


def online() -> bool:
    for host, port in (("1.1.1.1", 53), ("9.9.9.9", 53)):
        try:
            socket.create_connection((host, port), timeout=3).close()
            return True
        except OSError:
            continue
    return False


def _watch_loop(limit_s: float) -> None:
    start = time.time()
    try:
        while time.time() - start < limit_s:
            time.sleep(5)
            if online():
                down = int((time.time() - start) / 60)
                log.info(f"Internet back after ~{down} min.")
                speak("The internet's back.")
                return
        speak("The internet still isn't back after two hours. I've stopped checking.")
    finally:
        _watching.clear()


def handle_internet_watch() -> None:
    if online():
        speak("You're online right now.")
        return
    if _watching.is_set():
        speak("I'm already watching. I'll tell you when it's back.")
        return
    _watching.set()
    threading.Thread(target=_watch_loop, args=(2 * 3600,), daemon=True, name="internet-watch").start()
    speak("You're offline. I'll tell you when it's back.")
