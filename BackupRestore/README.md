# PgBackupRestore

A GUI front-end for **PostgreSQL backup & restore** — a point-and-click wrapper around
`pg_dump`, `pg_dumpall`, `pg_restore` and `psql`. It implements every workflow from the
"PostgreSQL Backup & Restore" guide.

## What it does

### Backup tab
- **Single database** (`pg_dump`) in all four formats:
  - **Custom** (`-Fc`) — compressed, selective/parallel restore (recommended)
  - **Plain SQL** (`-Fp`) — readable `.sql` script
  - **Directory** (`-Fd`) — supports parallel dump/restore (`-j`)
  - **Tar** (`-Ft`)
- Options: **schema-only**, **data-only**, **--clean --if-exists** (add DROPs), **single schema** (`-n`)
- **Whole cluster + roles** (`pg_dumpall`) — plain SQL
- **Globals / roles only** (`pg_dumpall --globals-only`) — the roles you restore *before* a database

### Restore tab
- Auto-detects the dump format and picks the right tool:
  - **custom / tar / directory** → `pg_restore`
  - **plain `.sql`** → `psql`
- Options: **--no-owner**, **--clean --if-exists**, **--create**, **--role**, **parallel `-j`**
- **Prepare target** helpers:
  - **Create database…** (`CREATE DATABASE … OWNER …` on the `postgres` DB)
  - **Restore globals (roles)** from a `globals.sql`

## The recommended cross-instance workflow
1. **Backup tab** → *Single database* → *Custom* → Start Backup → `iepfa_full.dump`
2. **Backup tab** → *Globals / roles only* → Start Backup → `globals.sql`
3. On the target: **Restore tab** → *Restore globals* (creates the roles first)
4. **Restore tab** → *Create database…* (owner = the role)
5. **Restore tab** → pick `iepfa_full.dump` → tick **--no-owner**, set **-j 4** → Start Restore

## Requirements
- **Python 3** with Tkinter (bundled with the standard Windows installer; `sudo apt install python3-tk` on Linux)
- **PostgreSQL client tools** (`pg_dump`, `pg_restore`, `psql`, `pg_dumpall`) — the app **auto-detects any installed version**
- No extra Python packages needed (standard library only)

## Run it
- **Windows:** double-click **`PgBackupRestore.vbs`** (no console window), or `python PgBackupRestore.py`
- **Linux:** `python3 PgBackupRestore.py`

## Notes
- **No credentials are stored.** Type the connection into the Connection panel each time; the password
  is passed to the tools via `PGPASSWORD` for the run only.
- `pg_dumpall` (cluster/globals) normally needs a **superuser** (e.g. `postgres`).
- **Version rule:** the restore target must be the **same or a newer** major PostgreSQL version.
- **Directory format** needs an **empty** folder as the destination.
- Use **Show command** to see the exact `pg_dump`/`pg_restore` line before running it.
