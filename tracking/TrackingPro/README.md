# Tracking Pro

Transparent, consent-based **workforce-activity monitoring** for **company-owned** computers, where
employees are **informed per your organisation's policy**. Same category as ActivTrak / Teramind —
built for your team of 13.

## What it records (and what it never touches)
**Records:** foreground application name, window title, idle time, online/offline status, working vs
idle time, app-usage duration, and database *connection events* (from your own DB logs).

**Never captures:** keystrokes, screenshots, clipboard, files, browser page content, or passwords.
Database sessions come from `pg_stat_activity` / your DB logs — **not** from intercepting traffic.

> Before deploying: have a **written monitoring policy**, **inform all 13 staff in writing**, and
> keep dashboard access restricted. Company device + disclosure = legitimate. Covert = not.

## Architecture
```
 Employee PC 1 ── agent.py ─┐
 Employee PC 2 ── agent.py ─┤  HTTPS/HTTP   ┌──────────────────────┐
 Employee PC N ── agent.py ─┴──────────────▶│  Tracking Server      │
                                            │  Flask + SQLAlchemy   │
 DB logs ── dbsession_feeder.py ───────────▶│  PostgreSQL / SQLite  │
                                            └──────────┬───────────┘
                                                       ▼
                                              Admin Web Dashboard (browser)
```

## Components
| Folder / file | What it is |
|---|---|
| `server/app.py` | API + admin web dashboard (login, KPIs, live table, employee detail, reports) |
| `server/templates/` | `login.html`, `dashboard.html` (self-contained, no external libraries) |
| `agent/agent.py` | the per-PC agent (Windows; standard library only) |
| `agent/agent_config.example.json` | agent settings (server URL + token) |
| `dbsession_feeder.py` | optional: forwards DB login events to the dashboard (no interception) |
| `run_server.bat`, `agent/run_agent.bat` | launchers |
| `requirements.txt` | server dependencies |

## Setup — server (one machine, e.g. 192.168.0.213)
```
python -m pip install -r requirements.txt
run_server.bat                # first run creates config.json and prints the agent token
```
- Open **http://<server-ip>:8090** → login **admin / admin123** → **change it** in `server/config.json`.
- `config.json` also holds the **agent_token** (agents must send the same one) and thresholds
  (`idle_threshold_seconds` = 300, `offline_after_seconds` = 90, `agent_interval_seconds` = 30).
- **Use PostgreSQL** (recommended) by editing `database_url` in `config.json`:
  `postgresql+psycopg2://postgres:PWD@localhost:5431/tracking_pro`
  (create the `tracking_pro` database first). Default is a zero-setup SQLite file.

## Setup — agent (each employee PC)
```
copy agent\agent_config.example.json  agent\agent_config.json
REM edit: server_url = http://<server-ip>:8090 , agent_token = (from server config.json)
agent\run_agent.bat
```
The agent prints a clear on-screen notice that monitoring is active. Deploy it to auto-start
(Task Scheduler / an Inno Setup installer) once you've told the team.

## Optional — database sessions
Edit the `DATABASES` list + `AGENT_TOKEN` at the top of `dbsession_feeder.py`, set DB passwords via
env vars (`setx PGMON_DEV ...`), then `python dbsession_feeder.py`. It reads live sessions from
`pg_stat_activity` and posts login events to the dashboard.

## Dashboard
- **KPIs:** Online / Offline / Active / Idle.
- **Live table:** name, computer, IP, status (🟢 active / 🟡 idle / 🔴 offline), current app, duration.
- **Search** employees; **click a row** → Employee Details: working/idle time, activity timeline,
  application-usage bars, database sessions (🔵).
- **Reports tab:** daily working/idle hours + apps per employee, **Export CSV**.
- Auto-refreshes every 15s.

## Roadmap (not in v1)
Alerts (offline / idle>30m / agent disconnected), Settings & Logs tabs, PDF export, and an optional
native PySide6 desktop shell. The API is already structured to add these.

## Security notes
- Put the server behind HTTPS (a reverse proxy) before using it beyond the LAN.
- The agent token authenticates agents; rotate it in `config.json` if leaked.
- Keep the database and dashboard access limited to authorised admins only.
