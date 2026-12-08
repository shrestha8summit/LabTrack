"""
LabTrack - Day 2: Hardware scanner (Windows only)

Collects: computer info, OS, CPU, RAM (size/type/speed/modules), storage
(NVMe/SSD/HDD), GPU, motherboard, BIOS, network (IP/MAC).

Usage:
    python scanner.py              print report + save results\\HOSTNAME.json
    python scanner.py --json       print raw JSON only (nothing saved)
    python scanner.py --out DIR    save the JSON file in DIR instead
    python scanner.py --no-save    print report only
    python scanner.py --send       also send the report to the LabTrack server
                                   (address + token come from config.ini)
    python scanner.py --quiet      no report on screen (used by the scheduled task)
    python scanner.py --heartbeat  tiny "I'm alive" message; does a full scan + send
                                   only when the server asks for one (used every 5 min)

Normally you don't run this directly: run run_scan.bat, which makes sure
Python is installed first.
"""

import argparse
import configparser
import json
import os
import platform
import shutil
import socket
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse

SCANNER_VERSION = "0.5"

RAM_TYPES = {
    18: "DDR", 20: "DDR",
    19: "DDR2", 21: "DDR2",
    24: "DDR3",
    26: "DDR4",
    27: "LPDDR", 28: "LPDDR2", 29: "LPDDR3", 30: "LPDDR4", 35: "LPDDR5",
    34: "DDR5",
}

BAD_SERIALS = {
    "", "none", "default string", "system serial number",
    "to be filled by o.e.m.", "to be filled by o.e.m", "0", "123456789",
    "not applicable", "n/a", "unknown", "base board serial number",
}

MEDIA_TYPES = {0: "Unspecified", 3: "HDD", 4: "SSD", 5: "SCM"}
BUS_TYPES = {
    1: "SCSI", 2: "ATAPI", 3: "ATA", 4: "1394", 5: "SSA", 6: "Fibre Channel",
    7: "USB", 8: "RAID", 9: "iSCSI", 10: "SAS", 11: "SATA", 12: "SD",
    13: "MMC", 14: "Virtual", 15: "File-backed Virtual", 16: "Storage Spaces",
    17: "NVMe",
}

VIRTUAL_ADAPTER_WORDS = (
    "virtual", "vmware", "vbox", "hyper-v", "bluetooth", "loopback",
    "tunnel", "pseudo", "miniport", "wan ", "vpn", "tap-", "npcap",
)


_PS_EXE = None


def find_powershell():
    """Full path to powershell.exe - works even when PATH on the PC is broken."""
    root = os.environ.get("SystemRoot") or os.environ.get("windir") or r"C:\Windows"
    for sub in ("System32", "Sysnative", "SysWOW64"):
        exe = Path(root) / sub / "WindowsPowerShell" / "v1.0" / "powershell.exe"
        if exe.exists():
            return str(exe)
    return shutil.which("powershell") or shutil.which("pwsh") or ""


def ps_exe():
    global _PS_EXE
    if _PS_EXE is None:
        _PS_EXE = find_powershell()
        if not _PS_EXE:
            print("[ERROR] PowerShell was not found on this PC, so hardware cannot be read.",
                  file=sys.stderr)
    return _PS_EXE


def run_ps(command):
    """Run a PowerShell command that outputs objects, return them as a list of dicts."""
    exe = ps_exe()
    if not exe:
        return []
    full = (
        "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; "
        f"{command} | ConvertTo-Json -Compress -Depth 3"
    )
    try:
        result = subprocess.run(
            [exe, "-NoProfile", "-NonInteractive", "-Command", full],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=90,
        )
    except (OSError, subprocess.TimeoutExpired) as e:
        print(f"[warn] PowerShell failed: {e}", file=sys.stderr)
        return []

    out = (result.stdout or "").strip()
    if result.returncode != 0 or not out:
        err = (result.stderr or "").strip()
        if err:
            print(f"[warn] {err[:200]}", file=sys.stderr)
        return []

    try:
        data = json.loads(out)
    except json.JSONDecodeError:
        print("[warn] could not read PowerShell output", file=sys.stderr)
        return []
    return data if isinstance(data, list) else [data]


def first(items):
    return items[0] if items else {}


def text(value):
    return str(value).strip() if value is not None else ""


def as_list(value):
    if value is None:
        return []
    return value if isinstance(value, list) else [value]


def bytes_to_gib(value):
    """Binary GB - how Windows counts RAM (8 GB stick = 8 GiB)."""
    return round(int(value) / (1024 ** 3)) if value else 0


def size_label(size_bytes):
    """Decimal size as printed on the drive box: 512 GB, 1 TB."""
    if not size_bytes:
        return "?"
    gb = int(size_bytes) / 1e9
    if gb >= 950:
        tb = gb / 1000
        return f"{tb:.1f} TB".replace(".0 TB", " TB")
    # round to a familiar number (120, 240, 256, 480, 500, 512...)
    return f"{round(gb)} GB"


def fetch_sticks():
    return run_ps(
        "Get-CimInstance Win32_PhysicalMemory | "
        "Select-Object Capacity, SMBIOSMemoryType, Speed, ConfiguredClockSpeed, "
        "Manufacturer, PartNumber, BankLabel, DeviceLocator")


def build_memory(sticks, system):
    modules = []
    for s in sticks:
        code = s.get("SMBIOSMemoryType") or 0
        modules.append({
            "slot": text(s.get("DeviceLocator")) or text(s.get("BankLabel")),
            "size_gb": bytes_to_gib(s.get("Capacity")),
            "type": RAM_TYPES.get(code, f"Unknown (code {code})"),
            "speed_mhz": s.get("ConfiguredClockSpeed") or s.get("Speed") or 0,
            "manufacturer": text(s.get("Manufacturer")),
            "part_number": text(s.get("PartNumber")),
        })

    total = sum(m["size_gb"] for m in modules) or bytes_to_gib(
        system.get("TotalPhysicalMemory"))
    types = sorted({m["type"] for m in modules})
    return {
        "total_gb": total,
        "type": ", ".join(types) if types else "Unknown",
        "module_count": len(modules),
        "modules": modules,
    }


def _name_or_number(value, table):
    """Value may be 'NVMe' or 17 (or '17'); return a readable name."""
    v = text(value)
    if v.isdigit():
        return table.get(int(v), f"Unknown ({v})")
    return v


def classify_disk(media, bus, model):
    """Turn media/bus/model into NVMe SSD / SATA SSD / SSD / HDD / Unknown."""
    m = model.lower()
    if bus == "NVMe" or "nvme" in m:
        return "NVMe SSD"
    if media == "SSD" or " ssd" in f" {m}" or "solid state" in m:
        return "SATA SSD" if bus in ("SATA", "ATA") else "SSD"
    if media == "HDD":
        return "HDD"
    return "Unknown"


def collect_storage():
    disks = run_ps(
        "Get-PhysicalDisk | Select-Object FriendlyName, Model, "
        "@{n='MediaType';e={[string]$_.MediaType}}, "
        "@{n='BusType';e={[string]$_.BusType}}, "
        "@{n='Health';e={[string]$_.HealthStatus}}, "
        "Size, SerialNumber, FirmwareVersion")

    result = []
    for d in disks:
        bus = _name_or_number(d.get("BusType"), BUS_TYPES)
        if bus == "USB":          # skip USB sticks / external drives
            continue
        media = _name_or_number(d.get("MediaType"), MEDIA_TYPES)
        model = text(d.get("Model")) or text(d.get("FriendlyName"))
        result.append({
            "model": model,
            "type": classify_disk(media, bus, model),
            "interface": bus,
            "size_bytes": d.get("Size") or 0,
            "size": size_label(d.get("Size")),
            "health": text(d.get("Health")),
            "serial_number": text(d.get("SerialNumber")),
            "firmware": text(d.get("FirmwareVersion")),
        })

    if result:
        return result

    # Fallback for older Windows / virtual machines where Get-PhysicalDisk is empty
    for d in run_ps(
            "Get-CimInstance Win32_DiskDrive | "
            "Select-Object Model, Size, InterfaceType, SerialNumber"):
        if text(d.get("InterfaceType")).upper() == "USB":
            continue
        model = text(d.get("Model"))
        result.append({
            "model": model,
            "type": classify_disk("", text(d.get("InterfaceType")), model),
            "interface": text(d.get("InterfaceType")),
            "size_bytes": d.get("Size") or 0,
            "size": size_label(d.get("Size")),
            "health": "",
            "serial_number": text(d.get("SerialNumber")),
            "firmware": "",
        })
    return result


def collect_gpu():
    gpus = run_ps(
        "Get-CimInstance Win32_VideoController | "
        "Select-Object Name, DriverVersion, VideoProcessor")
    return [{
        "name": text(g.get("Name")),
        "driver_version": text(g.get("DriverVersion")),
    } for g in gpus if text(g.get("Name"))]


def collect_motherboard():
    board = first(run_ps(
        "Get-CimInstance Win32_BaseBoard | "
        "Select-Object Manufacturer, Product, SerialNumber"))
    serial = text(board.get("SerialNumber"))
    return {
        "manufacturer": text(board.get("Manufacturer")),
        "model": text(board.get("Product")),
        "serial_number": "" if serial.lower() in BAD_SERIALS else serial,
    }


def collect_bios():
    bios = first(run_ps(
        "Get-CimInstance Win32_BIOS | Select-Object SerialNumber, "
        "SMBIOSBIOSVersion, Manufacturer, "
        "@{n='ReleaseDate';e={ if ($_.ReleaseDate) "
        "{ $_.ReleaseDate.ToString('yyyy-MM-dd') } else { '' } }}"))
    serial = text(bios.get("SerialNumber"))
    return {
        "serial_raw": serial,
        "serial_valid": serial.lower() not in BAD_SERIALS,
        "version": text(bios.get("SMBIOSBIOSVersion")),
        "vendor": text(bios.get("Manufacturer")),
        "date": text(bios.get("ReleaseDate")),
    }


def collect_network():
    rows = run_ps(
        "Get-CimInstance Win32_NetworkAdapterConfiguration -Filter 'IPEnabled=true' | "
        "Select-Object Description, MACAddress, IPAddress, DefaultIPGateway, DHCPEnabled")

    adapters = []
    for r in rows:
        ipv4 = [ip for ip in as_list(r.get("IPAddress")) if ip and ":" not in ip]
        desc = text(r.get("Description"))
        adapters.append({
            "name": desc,
            "mac": text(r.get("MACAddress")),
            "ipv4": ipv4,
            "gateway": [g for g in as_list(r.get("DefaultIPGateway")) if g and ":" not in g],
            "dhcp": bool(r.get("DHCPEnabled")),
            "virtual": any(w in desc.lower() for w in VIRTUAL_ADAPTER_WORDS),
        })

    # Primary = real adapter that has a gateway (i.e. is actually on the LAN)
    def score(a):
        return (not a["virtual"], bool(a["gateway"]), bool(a["ipv4"]))
    primary = max(adapters, key=score) if adapters else {}

    return {
        "primary_ip": (primary.get("ipv4") or [""])[0],
        "primary_mac": primary.get("mac", ""),
        "adapters": adapters,
    }


FIRMWARE_PS = (
    r"$fw = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control' -ErrorAction SilentlyContinue).PEFirmwareType; "
    r"$sb = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\SecureBoot\State' -ErrorAction SilentlyContinue).UEFISecureBootEnabled; "
    r"$tpm = Get-CimInstance -Namespace root/cimv2/Security/MicrosoftTpm -ClassName Win32_Tpm -ErrorAction SilentlyContinue; "
    r"[pscustomobject]@{ Firmware = $fw; SecureBoot = $sb; TpmPresent = [bool]$tpm; "
    r"TpmEnabled = $tpm.IsEnabled_InitialValue; TpmVersion = [string]$tpm.SpecVersion }"
)


def is_admin():
    try:
        import ctypes
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def collect_firmware():
    """Boot mode (BIOS/UEFI), Secure Boot and TPM - used for the Windows 11 check."""
    row = first(run_ps(FIRMWARE_PS))
    admin = is_admin()                 # reading the TPM needs administrator rights
    fw = row.get("Firmware")
    sb = row.get("SecureBoot")
    tpm_present = bool(row.get("TpmPresent")) if admin else None
    version = text(row.get("TpmVersion")).split(",")[0].strip()
    return {
        "type": {1: "BIOS", 2: "UEFI"}.get(fw, ""),
        "secure_boot": bool(sb) if sb in (0, 1) else None,
        "tpm_present": tpm_present,
        "tpm_enabled": row.get("TpmEnabled") if tpm_present else None,
        "tpm_version": version if tpm_present else "",
        "is_admin": admin,
    }


def safe(fn, default):
    try:
        return fn()
    except Exception as e:                       # one failing query must not stop the scan
        print(f"[warn] {getattr(fn, '__name__', 'query')} failed: {e}", file=sys.stderr)
        return default


def scan_has_data(d):
    """False when PowerShell failed and the scan came back empty."""
    return bool((d.get("cpu") or {}).get("name")) or bool((d.get("memory") or {}).get("total_gb"))


def collect():
    ps_exe()                      # look for PowerShell once, before the parallel queries
    # The queries are independent, so run several PowerShell processes at once.
    jobs = {
        "system": lambda: first(run_ps(
            "Get-CimInstance Win32_ComputerSystem | "
            "Select-Object Name, Manufacturer, Model, TotalPhysicalMemory, Domain, PartOfDomain")),
        "os": lambda: first(run_ps(
            "Get-CimInstance Win32_OperatingSystem | Select-Object Caption, Version, "
            "BuildNumber, OSArchitecture, "
            "@{n='InstallDate';e={ if ($_.InstallDate) "
            "{ $_.InstallDate.ToString('yyyy-MM-dd') } else { '' } }}")),
        "cpu": lambda: first(run_ps(
            "Get-CimInstance Win32_Processor | "
            "Select-Object Name, NumberOfCores, NumberOfLogicalProcessors, MaxClockSpeed")),
        "product": lambda: first(run_ps(
            "Get-CimInstance Win32_ComputerSystemProduct | Select-Object UUID")),
        "sticks": fetch_sticks,
        "bios": collect_bios,
        "board": collect_motherboard,
        "storage": collect_storage,
        "gpu": collect_gpu,
        "network": collect_network,
        "firmware": collect_firmware,
    }
    defaults = {"sticks": [], "storage": [], "gpu": [], "firmware": {},
                "network": {"primary_ip": "", "primary_mac": "", "adapters": []},
                "bios": {"serial_raw": "", "serial_valid": False, "version": "", "vendor": "", "date": ""},
                "board": {"manufacturer": "", "model": "", "serial_number": ""}}
    with ThreadPoolExecutor(max_workers=4) as pool:
        futures = {k: pool.submit(safe, fn, defaults.get(k, {})) for k, fn in jobs.items()}
        r = {k: f.result() for k, f in futures.items()}
    system, os_info, cpu, product = r["system"], r["os"], r["cpu"], r["product"]
    bios, board = r["bios"], r["board"]

    return {
        "scanner_version": SCANNER_VERSION,
        "scanned_at": datetime.now().isoformat(timespec="seconds"),
        "hostname": text(system.get("Name")) or platform.node(),
        "manufacturer": text(system.get("Manufacturer")),
        "model": text(system.get("Model")),
        "serial_number": bios["serial_raw"] if bios["serial_valid"] else "",
        "serial_valid": bios["serial_valid"],
        "system_uuid": text(product.get("UUID")),
        "workgroup_or_domain": text(system.get("Domain")),
        "os": {
            "name": text(os_info.get("Caption")),
            "version": text(os_info.get("Version")),
            "build": text(os_info.get("BuildNumber")),
            "architecture": text(os_info.get("OSArchitecture")),
            "install_date": text(os_info.get("InstallDate")),
        },
        "cpu": {
            "name": text(cpu.get("Name")),
            "cores": cpu.get("NumberOfCores"),
            "threads": cpu.get("NumberOfLogicalProcessors"),
            "max_mhz": cpu.get("MaxClockSpeed"),
        },
        "memory": build_memory(r["sticks"], system),
        "storage": r["storage"],
        "gpu": r["gpu"],
        "motherboard": board,
        "bios": {k: bios.get(k, "") for k in ("version", "vendor", "date")},
        "network": r["network"],
        "firmware": r["firmware"],
    }


def print_report(d):
    line = "=" * 60
    print(line)
    print(f" LABTRACK SCAN - {d['hostname']}")
    print(f" {d['scanned_at']}   (scanner v{d['scanner_version']})")
    print(line)
    print(f"Computer : {d['manufacturer']} {d['model']}".rstrip())
    serial = d["serial_number"] if d["serial_valid"] else "(not set by manufacturer)"
    print(f"Serial   : {serial}")
    print(f"UUID     : {d['system_uuid']}")
    o = d["os"]
    print(f"OS       : {o['name']} (build {o['build']}, {o['architecture']})")

    b, mb = d["bios"], d["motherboard"]
    print(f"Board    : {mb['manufacturer']} {mb['model']}".rstrip())
    print(f"BIOS     : {b['version']} ({b['date']})")
    print()

    c = d["cpu"]
    print(f"CPU      : {c['name']}")
    print(f"           {c['cores']} cores / {c['threads']} threads, up to {c['max_mhz']} MHz")
    print()

    m = d["memory"]
    print(f"RAM      : {m['total_gb']} GB {m['type']}  ({m['module_count']} stick(s))")
    for i, mod in enumerate(m["modules"], 1):
        print(f"  Stick {i}: {mod['size_gb']} GB, {mod['type']}, {mod['speed_mhz']} MHz, "
              f"{mod['manufacturer']} {mod['part_number']}".rstrip())
    print()

    if d["storage"]:
        print("Storage  :")
        for i, s in enumerate(d["storage"], 1):
            health = f", health: {s['health']}" if s["health"] else ""
            print(f"  Disk {i}: {s['size']} {s['type']} - {s['model']} "
                  f"({s['interface']}{health})")
    else:
        print("Storage  : (none detected)")
    print()

    if d["gpu"]:
        for i, g in enumerate(d["gpu"], 1):
            label = "GPU      :" if i == 1 else "          "
            print(f"{label} {g['name']} (driver {g['driver_version']})")
    else:
        print("GPU      : (none detected)")
    print()

    n = d["network"]
    print(f"Network  : {n['primary_ip']}   MAC {n['primary_mac']}")
    fw = d.get("firmware") or {}
    if fw:
        tpm = ("not found" if fw.get("tpm_present") is False else
               f"v{fw.get('tpm_version') or '?'}" if fw.get("tpm_present") else "unknown (run as administrator)")
        sb = {True: "on", False: "off"}.get(fw.get("secure_boot"), "n/a")
        print(f"Firmware : {fw.get('type') or '?'} boot, Secure Boot {sb}, TPM {tpm}")
    print(line)


def save_json(data, out_dir):
    out_dir = Path(out_dir)
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        path = out_dir / f"{data['hostname']}.json"
        path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    except OSError as e:
        # e.g. read-only USB stick or network share: fall back to a temp folder
        fallback = Path(tempfile.gettempdir()) / "labtrack-results"
        fallback.mkdir(parents=True, exist_ok=True)
        path = fallback / f"{data['hostname']}.json"
        path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"[warn] could not write to {out_dir} ({e}); saved to temp folder instead")
    return path


def load_config():
    """Read server address and token from config.ini (same folder as this file)."""
    cfg = configparser.ConfigParser()
    cfg.read(Path(__file__).resolve().parent / "config.ini", encoding="utf-8")
    return (cfg.get("labtrack", "server", fallback="").strip(),
            cfg.get("labtrack", "token", fallback="").strip())


def post_json(server, token, path, payload):
    """POST JSON to the LabTrack server. Returns (ok, message, reply_dict)."""
    url = server.rstrip("/") + path
    body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(
        url, data=body, method="POST",
        headers={"Content-Type": "application/json; charset=utf-8", "X-Token": token})
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    try:
        with opener.open(req, timeout=20) as resp:
            try:
                reply = json.loads(resp.read().decode("utf-8"))
            except ValueError:
                reply = {}
            return True, f"sent to {server} (HTTP {resp.status})", reply
    except urllib.error.HTTPError as e:
        hint = " - token does not match the server's config.ini" if e.code == 401 else ""
        return False, f"Server rejected the request (HTTP {e.code}){hint}", {}
    except (urllib.error.URLError, OSError) as e:
        return False, f"Cannot reach the server at {server} ({e})", {}


def send_report(data, server, token):
    ok, message, _ = post_json(server, token, "/api/inventory", data)
    return ok, ("Report " + message) if ok else message


IDENTITY_FILE = Path(__file__).resolve().parent / "identity.json"


def save_identity(data):
    """Remember who this PC is, so a heartbeat needs no PowerShell at all."""
    ident = {
        "hostname": data.get("hostname", ""),
        "system_uuid": data.get("system_uuid", ""),
        "network": {"primary_mac": (data.get("network") or {}).get("primary_mac", ""),
                    "primary_ip": (data.get("network") or {}).get("primary_ip", "")},
    }
    try:
        IDENTITY_FILE.write_text(json.dumps(ident), encoding="utf-8")
    except OSError:
        pass


def load_identity():
    try:
        ident = json.loads(IDENTITY_FILE.read_text(encoding="utf-8"))
        return ident if ident.get("system_uuid") or ident.get("hostname") else None
    except (OSError, ValueError):
        return None


def ip_towards(server):
    """The local IP address this PC uses to reach the server."""
    try:
        parsed = urlparse(server)
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
            sock.connect((parsed.hostname, parsed.port or 80))   # UDP: nothing is sent
            return sock.getsockname()[0]
    except (OSError, ValueError, TypeError):
        return ""


def run_heartbeat(server, token):
    """Returns True if a full scan is needed (unknown PC, renamed, or daily refresh)."""
    ident = load_identity()
    if not ident:
        return True
    # hostname comes from the saved identity: a rename is picked up by the daily full scan
    ip = ip_towards(server)
    if ip:
        ident["network"]["primary_ip"] = ip
    ok, message, reply = post_json(server, token, "/api/heartbeat", ident)
    if not ok:
        print("[FAILED] " + message)
        sys.exit(2)
    if reply.get("send_inventory"):
        return True
    print("[OK] heartbeat " + message)
    return False


def main():
    parser = argparse.ArgumentParser(description="LabTrack hardware scanner")
    parser.add_argument("--json", action="store_true", help="print raw JSON only")
    parser.add_argument("--out", default=str(Path(__file__).resolve().parent / "results"),
                        help="folder for the saved JSON file")
    parser.add_argument("--no-save", action="store_true", help="do not save a JSON file")
    parser.add_argument("--send", action="store_true", help="send the report to the server")
    parser.add_argument("--heartbeat", action="store_true",
                        help="send a tiny alive message; full scan only if the server asks")
    parser.add_argument("--quiet", action="store_true", help="do not print the report")
    parser.add_argument("--server", default="", help="server URL (overrides config.ini)")
    parser.add_argument("--token", default="", help="token (overrides config.ini)")
    args = parser.parse_args()

    if platform.system() != "Windows":
        sys.exit("This scanner only works on Windows.")

    # avoid crashes on consoles that can't display some characters
    try:
        sys.stdout.reconfigure(errors="replace")
    except AttributeError:
        pass

    cfg_server, cfg_token = load_config()
    server = args.server or cfg_server
    token = args.token or cfg_token
    if (args.send or args.heartbeat) and not server:
        sys.exit("No server address. Set 'server' in config.ini or use --server.")

    if args.heartbeat:
        if not run_heartbeat(server, token):
            return
        args.send = True            # server wants a full report now

    data = collect()
    if not scan_has_data(data):
        print("[ERROR] The scan returned no hardware data (PowerShell could not be run or "
              "was blocked). Nothing was saved or sent.")
        sys.exit(3)
    save_identity(data)

    if args.json and not args.send:
        print(json.dumps(data, indent=2, ensure_ascii=False))
        return

    if not args.quiet:
        print_report(data)
    if not args.no_save:
        path = save_json(data, args.out)
        if not args.quiet:
            print(f"Saved: {path}")

    if args.send:
        ok, message = send_report(data, server, token)
        print(("[OK] " if ok else "[FAILED] ") + message)
        if not ok:
            sys.exit(2)


if __name__ == "__main__":
    main()
