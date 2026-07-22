#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tracking Pro - database-session feeder (OPTIONAL).

Feeds the "Database Sessions" panel WITHOUT intercepting any traffic or capturing passwords. It
reads your OWN database's live sessions (pg_stat_activity) - i.e. the connection events the server
already records - and posts login/disconnect events to Tracking Pro.

This reuses the same approach as ../../db_login_monitor.py but forwards events to the dashboard.

USAGE
  edit the DATABASES list below (or reuse ../../watchlist.json), set passwords via env vars,
  then:  python dbsession_feeder.py
"""
import os, sys, time, json, datetime
import urllib.request

try:
    import psycopg2
except Exception:
    print("needs psycopg2:  python -m pip install psycopg2-binary"); sys.exit(1)

HERE = os.path.dirname(os.path.abspath(__file__))

# ---- edit these ----
SERVER_URL = "http://127.0.0.1:8090"
AGENT_TOKEN = "PASTE-THE-SERVER-AGENT-TOKEN-HERE"
POLL_SECONDS = 30
DATABASES = [
    # label/environment, connection, password from an env var (never hard-code)
    {"environment": "DEV", "host": "localhost", "port": 5432, "db": "iepfa",
     "user": "iepfaadmin", "password_env": "PGMON_DEV"},
    {"environment": "UAT", "host": "localhost", "port": 5433, "db": "iepfa",
     "user": "iepfaadmin", "password_env": "PGMON_UAT"},
]


def pwd(entry):
    env = entry.get("password_env")
    if env and os.environ.get(env):
        return os.environ[env]
    import getpass
    return getpass.getpass(f"Password for {entry['environment']} ({entry['user']}): ")


def sessions(entry):
    host = "127.0.0.1" if str(entry["host"]).lower() == "localhost" else entry["host"]
    conn = psycopg2.connect(host=host, port=entry["port"], dbname=entry.get("db", "postgres"),
                            user=entry["user"], password=pwd(entry), connect_timeout=15,
                            application_name="trackingpro_feeder")
    conn.autocommit = True
    try:
        with conn.cursor() as cur:
            cur.execute("""SELECT pid, usename, datname, backend_start
                           FROM pg_stat_activity
                           WHERE backend_type='client backend' AND pid<>pg_backend_pid()""")
            return {(r[0], str(r[3])): {"username": r[1], "database": r[2],
                                        "login_time": str(r[3])[:19]} for r in cur.fetchall()}
    finally:
        conn.close()


def post_event(payload):
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(SERVER_URL.rstrip("/") + "/api/agent/dbsession", data=data,
                                 method="POST",
                                 headers={"Content-Type": "application/json", "X-Agent-Token": AGENT_TOKEN})
    try:
        urllib.request.urlopen(req, timeout=15).read()
    except Exception as ex:
        print(f"post failed: {str(ex)[:90]}")


def main():
    prev = {}
    print(f"dbsession_feeder -> {SERVER_URL}. Watching {len(DATABASES)} database(s). Ctrl+C to stop.")
    while True:
        for entry in DATABASES:
            envn = entry["environment"]
            try:
                cur = sessions(entry)
            except Exception as ex:
                print(f"[{datetime.datetime.now():%H:%M:%S}] {envn}: {str(ex).strip()[:100]}"); continue
            for key, s in cur.items():
                if key not in prev.get(envn, {}):
                    post_event({"username": s["username"], "database": s["database"],
                                "environment": envn, "login_time": s["login_time"]})
                    print(f"[{datetime.datetime.now():%H:%M:%S}] {envn} LOGIN {s['username']} -> {s['database']}")
            prev[envn] = cur
        time.sleep(POLL_SECONDS)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nstopped.")
