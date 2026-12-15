"""Hardware temperatures — no project imports, so the Command Center (hud_app.py,
a separate process) can use it as well as handlers/sensors.py.

GPU: the Windows display-driver query Task Manager uses (D3DKMT ADAPTERPERFDATA):
any brand, no admin, no extra software.
CPU: Windows has no standard CPU-temperature API. Read, in order:
  1. LibreHardwareMonitor's local web server (Options → Remote Web Server, bound to
     127.0.0.1:8085) — LHM 0.9.6+ no longer publishes WMI. Needs LHM running as
     admin with its PawnIO driver.
  2. LibreHardwareMonitor / OpenHardwareMonitor WMI (older versions).
  3. The ACPI thermal zone (most boards don't expose it without admin).
None when none of them works.
"""
import ctypes
import json
import re
import urllib.request
from ctypes import wintypes as W

LHM_URL = "http://127.0.0.1:8085/data.json"
# Best CPU sensor first: AMD Ryzen's Tctl/Tdie, then Intel's package temperature.
_CPU_SENSORS = ("core (tctl/tdie)", "cpu package", "package", "tctl", "tdie", "core max", "core average")

_KMTQAITYPE_ADAPTERREGISTRYINFO = 8
_KMTQAITYPE_ADAPTERPERFDATA = 62


class _LUID(ctypes.Structure):
    _fields_ = [("LowPart", W.DWORD), ("HighPart", W.LONG)]


class _ADAPTERINFO(ctypes.Structure):
    _fields_ = [("hAdapter", W.UINT), ("AdapterLuid", _LUID), ("NumOfSources", W.ULONG),
                ("bPrecisePresentRegionsPreferred", W.BOOL)]


class _ENUMADAPTERS2(ctypes.Structure):
    _fields_ = [("NumAdapters", W.ULONG), ("pAdapters", ctypes.POINTER(_ADAPTERINFO))]


class _PERFDATA(ctypes.Structure):
    _fields_ = [("PhysicalAdapterIndex", W.UINT), ("MemoryFrequency", ctypes.c_ulonglong),
                ("MaxMemoryFrequency", ctypes.c_ulonglong), ("MaxMemoryFrequencyOC", ctypes.c_ulonglong),
                ("MemoryBandwidth", ctypes.c_ulonglong), ("PCIEBandwidth", ctypes.c_ulonglong),
                ("FanRPM", W.ULONG), ("Power", W.ULONG), ("Temperature", W.ULONG),
                ("PowerStateOverride", ctypes.c_ubyte)]


class _REGINFO(ctypes.Structure):
    _fields_ = [("AdapterString", W.WCHAR * 260), ("BiosString", W.WCHAR * 260),
                ("DacType", W.WCHAR * 260), ("ChipType", W.WCHAR * 260)]


class _QUERYINFO(ctypes.Structure):
    _fields_ = [("hAdapter", W.UINT), ("Type", ctypes.c_int),
                ("pPrivateDriverData", ctypes.c_void_p), ("PrivateDriverDataSize", W.UINT)]


class _CLOSEADAPTER(ctypes.Structure):
    _fields_ = [("hAdapter", W.UINT)]


def _query(gdi, h: int, kind: int, struct) -> bool:
    q = _QUERYINFO(h, kind, ctypes.cast(ctypes.byref(struct), ctypes.c_void_p), ctypes.sizeof(struct))
    return gdi.D3DKMTQueryAdapterInfo(ctypes.byref(q)) == 0


def gpu_temps() -> list:
    """[{'name', 'temp', 'fan', 'integrated'}] for every GPU that reports a temperature."""
    gdi = ctypes.WinDLL("gdi32")
    e = _ENUMADAPTERS2(0, None)
    if gdi.D3DKMTEnumAdapters2(ctypes.byref(e)) != 0 or not e.NumAdapters:
        return []
    arr = (_ADAPTERINFO * e.NumAdapters)()
    e.pAdapters = arr
    if gdi.D3DKMTEnumAdapters2(ctypes.byref(e)) != 0:
        return []
    out, seen = [], set()
    try:
        for a in arr[:e.NumAdapters]:
            perf, reg = _PERFDATA(), _REGINFO()
            if not _query(gdi, a.hAdapter, _KMTQAITYPE_ADAPTERPERFDATA, perf) or not perf.Temperature:
                continue
            _query(gdi, a.hAdapter, _KMTQAITYPE_ADAPTERREGISTRYINFO, reg)
            name = reg.AdapterString.strip() or "GPU"
            key = (a.AdapterLuid.LowPart, a.AdapterLuid.HighPart)
            if key in seen:
                continue
            seen.add(key)
            integrated = bool(perf.FanRPM == 0 and (
                "(TM) Graphics" in name or "UHD" in name or "Iris" in name or name.endswith(" Graphics")))
            out.append({"name": name, "temp": perf.Temperature / 10, "fan": perf.FanRPM,
                        "integrated": integrated})
    finally:
        for a in arr[:e.NumAdapters]:
            if a.hAdapter:
                gdi.D3DKMTCloseAdapter(ctypes.byref(_CLOSEADAPTER(a.hAdapter)))
    return out


def main_gpu() -> dict | None:
    """The dedicated card if there is one, else the hottest GPU."""
    gpus = gpu_temps()
    dedicated = [g for g in gpus if not g["integrated"]]
    pool = dedicated or gpus
    return max(pool, key=lambda g: g["temp"]) if pool else None


def short_gpu_name(name: str) -> str:
    """'AMD Radeon RX 9070' → 'RX 9070'; 'NVIDIA GeForce RTX 4070' → 'RTX 4070'."""
    for pre in ("NVIDIA GeForce ", "NVIDIA ", "AMD Radeon ", "Intel(R) ", "Intel "):
        if name.startswith(pre) and len(name) > len(pre):
            return name[len(pre):]
    return name


def _lhm_web() -> tuple | None:
    """(cpu temp, cpu name) from LibreHardwareMonitor's web server, or None."""
    try:
        with urllib.request.urlopen(LHM_URL, timeout=1.0) as r:
            tree = json.load(r)
    except Exception:
        return None
    found = []                                     # (sensor text, value, cpu name)

    def walk(node, cpu_name):
        sid = str(node.get("SensorId", "")).lower()
        if re.match(r"/(?:amd|intel)cpu/\d+/temperature/", sid):
            m = re.search(r"-?\d+(?:[.,]\d+)?", str(node.get("Value", "")))
            if m:
                found.append((str(node.get("Text", "")).lower(), float(m.group(0).replace(",", ".")), cpu_name))
        name = node.get("Text", "")
        if re.search(r"ryzen|core\s*\(?tm\)?|intel|threadripper|xeon|epyc|athlon", str(name), re.I) \
                and not node.get("SensorId"):
            cpu_name = name
        for child in node.get("Children", []):
            walk(child, cpu_name)

    walk(tree, "")
    if not found:
        return None
    for want in _CPU_SENSORS:
        for text, val, name in found:
            if text == want or (want in text and want != "package"):
                return val, name
    text, val, name = max(found, key=lambda f: f[1])
    return val, name


def cpu_info() -> tuple:
    """(temp °C or None, cpu name or "")."""
    web = _lhm_web()
    if web:
        return web
    return _cpu_temp_wmi(), ""


def cpu_temp() -> float | None:
    return cpu_info()[0]


def _cpu_temp_wmi() -> float | None:
    try:
        import pythoncom
        import wmi
        pythoncom.CoInitialize()          # handlers run on worker threads; WMI needs COM per thread
    except ImportError:
        return None
    for ns in ("root/LibreHardwareMonitor", "root/OpenHardwareMonitor"):
        try:
            sensors = wmi.WMI(namespace=ns).Sensor(SensorType="Temperature")
        except Exception:
            continue
        cpu = [s for s in sensors if "cpu" in str(s.Identifier).lower()]
        for want in ("Package", "Tctl", "Tdie", "Core (Tctl/Tdie)", "CPU"):
            hit = [s for s in cpu if want.lower() in str(s.Name).lower()]
            if hit:
                return float(hit[0].Value)
        if cpu:
            return max(float(s.Value) for s in cpu)
    try:
        zones = wmi.WMI(namespace="root/wmi").MSAcpi_ThermalZoneTemperature()
        temps = [z.CurrentTemperature / 10 - 273.15 for z in zones if z.CurrentTemperature]
        if temps:
            return max(temps)
    except Exception:
        pass
    return None
