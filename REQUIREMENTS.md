# DataMigrator — Requirements & Setup

**Utility:** DataMigrator — cross‑platform (Windows + Linux) database / file migration tool
**Location:** `Migration tool pythan\` (keep all files together in one folder)

---

## 1. System requirements

| Item | Minimum | Notes |
|---|---|---|
| Operating system | Windows 10/11 **or** Linux (Ubuntu/Debian etc.) | The GUI runs on both. |
| RAM | 4 GB (8 GB+ recommended) | Large migrations stream data; more RAM helps. |
| Disk | Space for a temporary dump file | A whole‑DB copy writes a temp `.dump` (roughly the size of the source DB). |
| Display | Any | It is a desktop GUI (Tkinter). |

---

## 2. Required software (must have)

### 2.1 Python 3 (with Tkinter)
- **Version:** 3.10 – 3.13
- **Windows:** install from <https://python.org> and tick **“Add Python to PATH”**. Tkinter is included in the standard installer.
- **Linux:** `sudo apt install python3 python3-pip python3-tk`

### 2.2 Python packages
Install everything the tool needs with one command (run inside this folder):
```
python -m pip install -r DataMigrator_requirements.txt
```
This installs:

| Package | Used for | Required? |
|---|---|---|
| **sqlalchemy** | database engine / reflection | **Yes (core)** |
| **pandas** | reading/writing table data, CSV/Excel | **Yes (core)** |
| **psycopg2-binary** | PostgreSQL driver | **Yes (for PostgreSQL)** |
| pymysql | MySQL driver | only if using MySQL |
| oracledb | Oracle driver (thin mode, no Oracle client) | only if using Oracle |
| openpyxl | Excel (`.xlsx`) files | only if using Excel |
| pyodbc | SQL Server driver | only if using SQL Server (also needs the OS ODBC driver — see 4) |

### 2.3 PostgreSQL client tools
`pg_dump`, `pg_restore`, `psql` — **required** for:
- **Database → Migrate all object with data** (whole‑DB copy)
- **Resume Migration**
- **Check Errors / Resolve Errors**
- **Compare**

Install PostgreSQL (any version). **The tool auto‑detects the installed version** — no path editing needed.
- **Windows:** the installer places them in `C:\Program Files\PostgreSQL\<version>\bin`.
- **Linux:** `sudo apt install postgresql-client`

### 2.4 Network access to your databases
The laptop running the tool must be able to **reach the source and target servers**:
- Private **AWS Aurora / RDS** → connect through an **SSM tunnel or VPN** (then use host `127.0.0.1` / `localhost` and the tunnel’s local port).
- Otherwise → the DB host/port must be reachable and the DB must be running.

---

## 3. Optional (only if you use those engines)

| You want to use… | Extra requirement |
|---|---|
| **MySQL** (source/target) | `pymysql` (already in requirements) |
| **Oracle** (source/target) | `oracledb` (already in requirements) — no Oracle client needed |
| **SQL Server** (source/target) | `pyodbc` **+** the OS driver **“ODBC Driver 17/18 for SQL Server”** |
| **Excel** files | `openpyxl` (already in requirements) |
| **Oracle `.dmp`** import | Oracle `impdp` tool installed (Oracle client / Oracle XE) |

---

## 4. Files that must stay in the folder

| File | Purpose |
|---|---|
| `DataMigrator.py` | the application |
| `DataMigrator.vbs` | Windows launcher (no console window; auto‑detects Python) |
| `DataMigrator.bat` | alternate Windows launcher |
| `DataMigrator_requirements.txt` | the Python package list |
| `hmh.ico`, `hmh.png` | window icon / logo |
| `SETUP.txt`, `REQUIREMENTS.md` | this documentation |
| `_last_conn.json` | remembers last connection details (created on use; **no passwords**) |
| `_resume_state.json` | records an interrupted migration so it can be resumed (created on use) |

---

## 5. How to run

- **Windows:** double‑click **`DataMigrator.vbs`** (opens the GUI, no console), or run `python DataMigrator.py`.
- **Linux:** `python3 DataMigrator.py`

---

## 6. Verify a new machine is ready

Run these — if all succeed, you’re good to launch:
```
python --version
python -c "import tkinter, sqlalchemy, pandas, psycopg2; print('deps OK')"
pg_dump --version
psql --version
```

---

## 7. Security / data notes

- **No credentials are stored in the program.** You type each system’s connection into the SOURCE / TARGET panels.
- Only the last‑used **host / port / database / user / engine** are remembered (in `_last_conn.json`) — **never the password**.
- Migration temp dump files are written to the OS temp folder and deleted after use.

---

## 8. Quick troubleshooting

| Symptom | Fix |
|---|---|
| “can’t connect” | Fill all connection fields incl. **Password**; if it’s a private Aurora/RDS use the **tunnel** (host `127.0.0.1`). Failure popups now state the exact reason. |
| `pg_dump` / `pg_restore` “not found” | Install PostgreSQL client tools (section 2.3). The tool auto‑detects any version. |
| GUI won’t start on Linux | Install Tk: `sudo apt install python3-tk`. |
| `pyodbc` errors (SQL Server) | Install the OS “ODBC Driver 17/18 for SQL Server”. |
| Error after laptop sleep/resume | Handled — it logs a note and keeps running; just click **Connect** / retry. |

---

*Minimum for a PostgreSQL‑only setup = sections 2.1, 2.2, 2.3, 2.4. The MySQL / Oracle / SQL Server extras are optional.*
