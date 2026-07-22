# phython-tool

Database & operations utilities (PostgreSQL / Aurora). Copy this repo to any laptop and run.

> **No passwords are stored in this repo.** Every tool asks for the database password at runtime.
> Set your own connection details when you run each tool.

## Contents
| Folder | Tool | What it does |
|---|---|---|
| `DataMigrator/` | **DataMigrator** (Python/Tkinter) | Cross-DB migration: whole-DB copy, single table/schema, incremental (create only missing objects), resume, compare. |
| `PgClusterCompare/` | **Compare Missing Object** (PowerShell) | Two-cluster object diff (DEV vs UAT), apply missing objects, plus **Backup** (all pg_dump formats) and **Restore** (schema / whole-DB / cluster). |
| `BackupRestore/` | **PgBackupRestore** (Python/Tkinter) | GUI front-end for pg_dump / pg_dumpall / pg_restore / psql. |
| `tracking/` | monitoring tools | Server-side DB login monitor, DNS-usage report, LAN presence, and **Tracking Pro** (transparent, consent-based workforce-activity dashboard). |

## Requirements
- **Python 3.10+** with Tkinter (Windows installer includes it; Linux: `sudo apt install python3-tk`)
- **PostgreSQL client tools** (`pg_dump`, `pg_restore`, `psql`) — auto-detected, any version
- Python packages: `pip install -r DataMigrator/DataMigrator_requirements.txt`
  (TrackingPro server also needs `flask`)

## Run on a new laptop
1. Install Python + PostgreSQL client tools.
2. `git clone https://github.com/hamdmajid20/phython-tool.git`
3. DataMigrator: `python DataMigrator/DataMigrator.py`
4. Compare tool: right-click `PgClusterCompare/PgClusterCompare.ps1` → Run with PowerShell
   (or rebuild the .exe with ps2exe).
5. Enter your host/port/user/**password** in each tool when it opens.

## Security notes
- Real passwords, tokens, `.exe` builds, and local databases are **excluded** (see `.gitignore`).
- The Compare tool's connection boxes ship **blank** — type the password each time.
- For **Tracking Pro**, deploy it only on company-owned devices with staff informed per your
  monitoring policy. Config files with the agent token are not committed — create them from the
  `*.example.json` templates on the server.
