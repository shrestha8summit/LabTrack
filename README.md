# LabTrack

A lightweight, **zero-dependency** Windows computer lab hardware inventory, monitoring, Windows 11 readiness, and network discovery system built using only the Python standard library.

---

## Key Features

- **Automated Windows Hardware Scanner (`agent/scanner.py`)**
  - Collects Computer Model, System UUID, Serial, OS & Build, CPU, per-slot RAM sticks (size, type, speed, part number), Storage (NVMe/SATA SSD/HDD, health, serial), GPU, Motherboard, BIOS, Network adapters, and UEFI / Secure Boot / TPM status.
  - Auto-installs Python 3.12 on lab PCs if missing (offline installer, `python.org`, or `winget`).
  - Runs quietly via Windows Task Scheduler: lightweight **5-minute heartbeats** (`identity.json`) and **full scans** at startup or every 24 hours.
- **Central Web Dashboard (`server/server.py`)**
  - Searchable, filterable, sortable inventory table with live online/offline indicators.
  - **Windows 11 Readiness & Upgrade Planner** (`server/analysis.py`): evaluates CPU generation, RAM, disk size, UEFI, Secure Boot, and TPM 2.0 to prioritize RAM/SSD/OS/PC upgrades.
  - **Hardware Change Log**: detects and records component changes (e.g., RAM or disk swaps) across scans.
  - **User Assignments**: assign multiple students/users per PC via web UI or bulk CSV/Excel paste.
  - **LAN / Subnet Scanner (`/network`)**: maps `LabTrack PCs`, `Windows PCs without agent` (port 445 check), `Other devices`, and `Free IPs` using ping + ARP.
  - **Exports**: styled multi-sheet Excel (`.xlsx` via `server/xlsx_min.py`), formula-safe `.csv`, and printable/PDF summary report.
- **Security**: shared `X-Token` authentication for agents, salted PBKDF2-SHA256 dashboard password (`auth.json`), HTTP-only session cookies, CSRF tokens, and login rate-limiting.

---

## System Architecture

```mermaid
flowchart LR
    subgraph LabPCs["Lab PCs (Windows)"]
        BAT["install_agent.bat\n(Task Scheduler)"]
        SCN["scanner.py\n(PowerShell CIM / WMI)"]
        ID["identity.json\n+ config.ini"]
        BAT -->|"Startup: full scan\nEvery 5m: heartbeat"| SCN
        SCN <--> ID
    end

    subgraph ServerPC["LabTrack Server"]
        HTTP["server.py\n(ThreadingHTTPServer :8000)"]
        ANA["analysis.py\n(Win11 + Diff Engine)"]
        XLSX["xlsx_min.py\n(Stdlib .xlsx Builder)"]
        DB[("labtrack.db\n(SQLite)")]
        AUTH["auth.json\n(PBKDF2 Hash)"]

        HTTP <--> ANA
        HTTP --> XLSX
        HTTP <--> DB
        HTTP --- AUTH
    end

    subgraph Admin["Admin & LAN"]
        WEB["Web Browser\n(Dashboard / Reports)"]
        LAN["LAN Subnet\n(Ping + ARP + Port 445)"]
    end

    SCN -->|"POST /api/heartbeat\nPOST /api/inventory\n(Header: X-Token)"| HTTP
    WEB <-->|"HTTP + Cookie Session"| HTTP
    HTTP <-->|"Network Discovery"| LAN
```

---

## Heartbeat & Inventory Sync Flow

```mermaid
sequenceDiagram
    participant Task as Windows Task Scheduler
    participant Agent as agent/scanner.py
    participant Server as server/server.py
    participant DB as SQLite (labtrack.db)

    Note over Task,Agent: Every 5 minutes
    Task->>Agent: agent_run.bat heartbeat
    Agent->>Agent: Load identity.json (no PowerShell)
    Agent->>Server: POST /api/heartbeat (UUID, MAC, hostname, IP)
    Server->>DB: Update last_seen & IP

    alt Unknown PC OR Renamed OR >24h since last_inventory
        Server-->>Agent: {"send_inventory": true}
        Agent->>Agent: Run parallel PowerShell CIM queries
        Agent->>Server: POST /api/inventory (full hardware JSON)
        Server->>DB: Upsert PC & log diff_reports() to changes
        Server-->>Agent: {"ok": true}
    else Up to date
        Server-->>Agent: {"send_inventory": false}
    end
```

---

## Project Structure

```text
labtrack/
├── agent/
│   ├── scanner.py           # Windows hardware collector & HTTP client
│   ├── install_agent.bat    # Installs to %ProgramData%\LabTrack & schedules tasks
│   ├── uninstall_agent.bat  # Removes scheduled tasks & agent folder
│   ├── run_scan.bat         # Ensures Python >= 3.8 is present, then runs scanner.py
│   ├── agent_run.bat        # Wrapper invoked by Task Scheduler (heartbeat / full)
│   └── config.example.ini   # Template for server URL and shared X-Token
├── server/
│   ├── server.py            # HTTP server, SQLite storage, auth, web UI, LAN scan
│   ├── analysis.py          # Windows 11 readiness, upgrade planner, hardware diff
│   ├── xlsx_min.py          # Pure-Python .xlsx spreadsheet generator
│   ├── start_server.bat     # Adds Windows Firewall rule (port 8000) & starts server
│   └── config.example.ini   # Template for shared X-Token and optional subnet
├── .gitignore
└── README.md
```

---

## Setup & Usage

### 1. Server Setup
1. Copy `server/config.example.ini` to `server/config.ini` and set a strong secret `token`:
   ```ini
   [labtrack]
   server = http://192.168.1.10:8000
   token = REPLACE_WITH_A_RANDOM_SECRET
   ```
2. Run `server/start_server.bat` (**Run as administrator** once to allow TCP port `8000` through Windows Firewall).
3. On first launch, choose a dashboard password (stored as a salted PBKDF2 hash in `server/auth.json`).
4. Open the URL printed in the console (e.g., `http://192.168.1.10:8000/`).

### 2. Lab PC Agent Setup
1. Copy `agent/config.example.ini` to `agent/config.ini` with the server URL and the **exact same `token`**.
2. *(Optional for offline labs)* Place a Python 3.12 installer named `python-installer.exe` inside `agent/`.
3. On each Windows lab PC, right-click `agent/install_agent.bat` → **Run as administrator**.
   - Installs to `C:\ProgramData\LabTrack`
   - Sends the initial full hardware scan immediately
   - Registers scheduled tasks: **LabTrack Heartbeat** (every 5 min) and **LabTrack Agent (startup)** (2 min after boot)

### 3. Manual CLI Usage (Agent)
```bat
python agent/scanner.py                :: Print report and save JSON locally
python agent/scanner.py --json         :: Print raw JSON only
python agent/scanner.py --send         :: Scan and send to server
python agent/scanner.py --heartbeat    :: Send heartbeat; full scan only if requested
```
