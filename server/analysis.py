import re

LOW_RAM_GB = 8

WIN11_LABELS = {
    "already": "On Windows 11",
    "ready": "Ready for Windows 11",
    "needs_settings": "Ready after BIOS changes",
    "not_ready": "Not ready",
    "unknown": "Check manually",
}

def cpu_support(name):
    """Return (status, note). status: yes / no / check / unknown."""
    n = name or ""

    m = re.search(r"\bi([3579])-(\d{3,5})([A-Za-z]*)", n)
    if m:
        digits = m.group(2)
        if len(digits) == 5:
            gen = int(digits[:2])
        elif len(digits) == 4:
            gen = 10 + int(digits[1]) if digits[0] == "1" else int(digits[0])
        else:
            gen = 1
        if gen >= 8:
            return "yes", f"Intel {gen}th gen"
        return "no", f"Intel {gen}th gen (Windows 11 needs 8th gen or newer)"

    if re.search(r"Core\(TM\)\s*Ultra", n, re.I):
        return "yes", "Intel Core Ultra"
    if re.search(r"Core\(TM\)\s*2|Core2|Pentium\(R\)\s*D\b|Celeron\(R\)\s*CPU\s+[EG]\d{3}\b", n, re.I):
        return "no", "very old Intel CPU"

    g = re.search(r"\bG(\d{4})\b", n)
    if g and re.search(r"Pentium|Celeron", n, re.I):
        return ("yes", "Pentium/Celeron 8th gen+") if int(g.group(1)) >= 4900 else \
               ("no", "Pentium/Celeron older than 8th gen")

    m = re.search(r"Ryzen\s+(?:Threadripper\s+)?(?:\d\s+)?(?:PRO\s+)?(\d{4,5})([A-Za-z]*)", n, re.I)
    if m:
        series = int(m.group(1)[0])
        suffix = m.group(2).upper()
        if series >= 3:
            return "yes", f"Ryzen {series}000-series or newer"
        if series == 2:
            if suffix.startswith(("U", "H", "G")):
                return "no", "Ryzen 2000 mobile/APU (older core design)"
            return "yes", "Ryzen 2000-series"
        return "no", "Ryzen 1000-series"
    if re.search(r"Ryzen\s+AI", n, re.I):
        return "yes", "Ryzen AI"
    if re.search(r"\bAthlon\b", n, re.I):
        return "check", "Athlon - check the exact model"
    if re.search(r"\bAMD\s+(A\d|FX)\b|\bFX-", n, re.I):
        return "no", "old AMD CPU"
    if re.search(r"Xeon", n, re.I):
        return "check", "Xeon - check the exact model"
    return "unknown", "CPU model not recognised"


def _int(v, default=0):
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def win11_status(d):
    """Estimate Windows 11 readiness from a scan report."""
    os_info = d.get("os") or {}
    build = _int(re.sub(r"\D", "", str(os_info.get("build") or "")))
    if "Windows 11" in str(os_info.get("name") or "") or build >= 22000:
        return {"status": "already", "label": WIN11_LABELS["already"], "reasons": []}

    blockers, warnings = [], []
    unknown = False

    ram = _int((d.get("memory") or {}).get("total_gb"))
    if 0 < ram < 4:
        blockers.append(f"RAM {ram} GB (needs 4 GB)")

    sizes = [_int(x.get("size_bytes")) for x in (d.get("storage") or []) if isinstance(x, dict)]
    if sizes and max(sizes) < 64 * 10 ** 9:
        blockers.append("no disk of 64 GB or more")

    cpu_status, cpu_note = cpu_support((d.get("cpu") or {}).get("name"))
    if cpu_status == "no":
        blockers.append(f"CPU not supported ({cpu_note})")
    elif cpu_status == "check":
        warnings.append(cpu_note)
        unknown = True
    elif cpu_status == "unknown":
        unknown = True

    fw = d.get("firmware")
    if isinstance(fw, dict):
        if fw.get("type") == "BIOS":
            warnings.append("BIOS is in legacy mode (needs UEFI)")
        elif fw.get("type") == "UEFI" and fw.get("secure_boot") is False:
            warnings.append("Secure Boot is off")
        if fw.get("tpm_present") is False:
            blockers.append("TPM not found (may be switched off in BIOS)")
        elif fw.get("tpm_present"):
            ver = str(fw.get("tpm_version") or "")
            if ver.startswith("1."):
                blockers.append(f"TPM {ver} (needs 2.0)")
            elif fw.get("tpm_enabled") is False:
                warnings.append("TPM is turned off")
        elif fw.get("tpm_present") is None:
            unknown = True          # agent was not run as administrator
    else:
        unknown = True              # report from an older agent

    if blockers:
        status = "not_ready"
    elif warnings:
        status = "needs_settings"
    elif unknown:
        status = "unknown"
    else:
        status = "ready"
    return {"status": status, "label": WIN11_LABELS[status], "reasons": blockers + warnings}

def plan(d):
    mem = d.get("memory") or {}
    ram = _int(mem.get("total_gb"))
    ram_types = {t.strip() for t in str(mem.get("type") or "").split(",") if t.strip()}
    disks = [x for x in (d.get("storage") or []) if isinstance(x, dict)]
    only_hdd = bool(disks) and all(x.get("type") == "HDD" for x in disks)
    os_name = str((d.get("os") or {}).get("name") or "")
    w = win11_status(d)
    cpu_old = cpu_support((d.get("cpu") or {}).get("name"))[0] == "no"
    old_ram = bool(ram_types & {"DDR", "DDR2", "DDR3"})

    issues = []
    if 0 < ram < LOW_RAM_GB:
        issues.append(f"Only {ram} GB RAM")
    if only_hdd:
        issues.append("Only a hard disk (HDD)")
    if old_ram:
        issues.append(f"Old memory ({', '.join(sorted(ram_types))})")
    if w["status"] != "already" and re.search(r"Windows\s*(10|8|7|Vista|XP)", os_name):
        issues.append("Windows 10 or older (Windows 10 support ended Oct 2025)")
    if w["status"] in ("not_ready", "needs_settings"):
        issues += [f"Windows 11: {r}" for r in w["reasons"]]

    parts = []
    if 0 < ram < LOW_RAM_GB:
        parts.append("Upgrade RAM")
    if only_hdd:
        parts.append("Add SSD")

    if cpu_old or old_ram:
        action, severity = "Replace PC (old platform)", 3
    elif parts:
        action, severity = " + ".join(parts), 2
    elif w["status"] == "needs_settings":
        action, severity = "Change BIOS settings (TPM / Secure Boot / UEFI), then upgrade to Windows 11", 1
    elif w["status"] == "ready":
        action, severity = "Upgrade to Windows 11", 1
    elif w["status"] == "not_ready":
        action, severity = "Check TPM/BIOS - may need replacement", 2
    elif w["status"] == "unknown":
        action, severity = "Verify Windows 11 support with PC Health Check", 1
    else:
        action, severity = "OK", 0

    return {"issues": issues, "action": action, "severity": severity, "win11": w,
            "needs_ram": 0 < ram < LOW_RAM_GB, "needs_ssd": only_hdd,
            "replace": action.startswith("Replace")}


_SOFT_GPU = ("remote display", "mirror", "virtual", "basic render", "indirect display")


def _fingerprint(d):
    mem = d.get("memory") or {}
    mods = sorted(
        " ".join(str(x) for x in (f"{m.get('size_gb', '?')} GB", m.get("type", ""),
                                   f"{m.get('speed_mhz', '')}MHz" if m.get("speed_mhz") else "") if x)
        for m in (mem.get("modules") or []) if isinstance(m, dict))
    disks = sorted(
        " ".join(str(x) for x in (x.get("size", "?"), x.get("type", ""), x.get("model", "")) if x)
        for x in (d.get("storage") or []) if isinstance(x, dict))
    gpus = sorted(
        str(x.get("name", "")).strip() for x in (d.get("gpu") or [])
        if isinstance(x, dict) and not any(w in str(x.get("name", "")).lower() for w in _SOFT_GPU))
    mb = d.get("motherboard") or {}
    return {
        "Computer name": str(d.get("hostname") or ""),
        "Processor": str((d.get("cpu") or {}).get("name") or ""),
        "RAM total": f"{mem.get('total_gb', '')} GB" if mem.get("total_gb") else "",
        "RAM sticks": " + ".join(mods),
        "Storage": " + ".join(disks),
        "Graphics": " + ".join(g for g in gpus if g),
        "Motherboard": f"{mb.get('manufacturer', '')} {mb.get('model', '')}".strip(),
        "Operating system": str((d.get("os") or {}).get("name") or ""),
    }


def diff_reports(old, new):
    """List of (field, before, after) for hardware that changed between two reports."""
    a, b = _fingerprint(old), _fingerprint(new)
    return [(k, a.get(k, ""), b[k]) for k in b if a.get(k, "") != b[k] and (a.get(k) or b[k])]