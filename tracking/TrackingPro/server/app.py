#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tracking Pro - server (API + admin web dashboard).

Transparent employee-activity monitoring for COMPANY-OWNED devices where staff are informed per
policy. Agents on each PC POST a heartbeat (foreground app, window title, idle time, status). This
server stores it in a database and serves an admin dashboard.

It does NOT receive keystrokes, screenshots, or passwords - only the active application name, the
window title, and how long the machine has been idle. Database sessions come from your own DB logs
or approved tools (posted to /api/agent/dbsession), never from intercepting traffic.

Run:
    python -m pip install -r ../requirements.txt
    python app.py
Then open http://<server-ip>:8090  (default login admin / admin123 - CHANGE IT in config.json).
"""
import os, json, secrets, datetime
from functools import wraps

from flask import (Flask, request, jsonify, session, redirect, url_for,
                   render_template, abort)
from werkzeug.security import generate_password_hash, check_password_hash
from sqlalchemy import (create_engine, Column, Integer, String, DateTime, Text,
                        ForeignKey, func)
from sqlalchemy.orm import declarative_base, sessionmaker, relationship

HERE = os.path.dirname(os.path.abspath(__file__))
CFG_PATH = os.path.join(HERE, "config.json")

# ---------------- configuration ----------------
def load_config():
    if not os.path.exists(CFG_PATH):
        cfg = {
            "database_url": "sqlite:///tracking_pro.db",
            "host": "0.0.0.0",
            "port": 8090,
            "secret_key": secrets.token_hex(16),
            "agent_token": "CHANGE-ME-" + secrets.token_hex(8),
            "agent_interval_seconds": 30,
            "idle_threshold_seconds": 300,
            "offline_after_seconds": 90,
            "admin_users": {"admin": generate_password_hash("admin123")}
        }
        with open(CFG_PATH, "w", encoding="utf-8") as fh:
            json.dump(cfg, fh, indent=2)
        print(f"Created default config: {CFG_PATH}\n  admin login: admin / admin123  (CHANGE THIS)\n"
              f"  agent token: {cfg['agent_token']}")
    with open(CFG_PATH, encoding="utf-8-sig") as fh:
        return json.load(fh)

CFG = load_config()

# ---------------- database ----------------
Base = declarative_base()
engine = create_engine(CFG["database_url"], future=True,
                       connect_args={"check_same_thread": False} if CFG["database_url"].startswith("sqlite") else {})
Session = sessionmaker(bind=engine, future=True)


class Device(Base):
    __tablename__ = "devices"
    id = Column(Integer, primary_key=True)
    hostname = Column(String(120), unique=True, index=True)
    name = Column(String(120))            # friendly / employee name
    department = Column(String(80))
    ip = Column(String(64))
    username = Column(String(120))        # OS user reported by the agent
    first_seen = Column(DateTime)
    last_seen = Column(DateTime)
    heartbeats = relationship("Heartbeat", back_populates="device")


class Heartbeat(Base):
    __tablename__ = "heartbeats"
    id = Column(Integer, primary_key=True)
    device_id = Column(Integer, ForeignKey("devices.id"), index=True)
    ts = Column(DateTime, index=True)
    app_name = Column(String(200))
    window_title = Column(Text)
    idle_seconds = Column(Integer)
    device = relationship("Device", back_populates="heartbeats")


class DbSession(Base):
    __tablename__ = "db_sessions"
    id = Column(Integer, primary_key=True)
    device_id = Column(Integer, ForeignKey("devices.id"), index=True, nullable=True)
    username = Column(String(120))
    database = Column(String(120))
    environment = Column(String(60))      # DEV / UAT / PROD
    login_time = Column(DateTime)
    disconnect_time = Column(DateTime, nullable=True)


Base.metadata.create_all(engine)

app = Flask(__name__)
app.secret_key = CFG["secret_key"]

# ---------------- helpers ----------------
def now():
    return datetime.datetime.now()


def status_of(device, idle_seconds=None):
    """online/offline from last_seen; if online, active/idle from idle_seconds."""
    if not device.last_seen:
        return "offline"
    age = (now() - device.last_seen).total_seconds()
    if age > CFG["offline_after_seconds"]:
        return "offline"
    if idle_seconds is None:
        # use the most recent heartbeat's idle value
        with Session() as s:
            hb = (s.query(Heartbeat).filter_by(device_id=device.id)
                  .order_by(Heartbeat.ts.desc()).first())
            idle_seconds = hb.idle_seconds if hb else 0
    return "idle" if (idle_seconds or 0) >= CFG["idle_threshold_seconds"] else "active"


def require_login(f):
    @wraps(f)
    def wrap(*a, **k):
        if not session.get("user"):
            if request.path.startswith("/api/"):
                return jsonify({"error": "auth required"}), 401
            return redirect(url_for("login"))
        return f(*a, **k)
    return wrap


def require_agent_token(f):
    @wraps(f)
    def wrap(*a, **k):
        if request.headers.get("X-Agent-Token") != CFG["agent_token"]:
            return jsonify({"error": "bad agent token"}), 403
        return f(*a, **k)
    return wrap


# ---------------- agent ingest ----------------
@app.route("/api/agent/heartbeat", methods=["POST"])
@require_agent_token
def agent_heartbeat():
    d = request.get_json(force=True, silent=True) or {}
    host = (d.get("hostname") or "").strip()
    if not host:
        return jsonify({"error": "hostname required"}), 400
    with Session() as s:
        dev = s.query(Device).filter_by(hostname=host).first()
        if not dev:
            dev = Device(hostname=host, name=d.get("name") or host, first_seen=now())
            s.add(dev)
        dev.ip = d.get("ip") or dev.ip
        dev.username = d.get("username") or dev.username
        if d.get("name"):
            dev.name = d["name"]
        if d.get("department"):
            dev.department = d["department"]
        dev.last_seen = now()
        s.flush()
        s.add(Heartbeat(device_id=dev.id, ts=now(),
                        app_name=(d.get("app_name") or "")[:200],
                        window_title=(d.get("window_title") or "")[:1000],
                        idle_seconds=int(d.get("idle_seconds") or 0)))
        s.commit()
    return jsonify({"ok": True, "interval": CFG["agent_interval_seconds"]})


@app.route("/api/agent/dbsession", methods=["POST"])
@require_agent_token
def agent_dbsession():
    """Record a DB connection EVENT (from your DB logs / approved tools). No traffic interception."""
    d = request.get_json(force=True, silent=True) or {}
    with Session() as s:
        s.add(DbSession(username=d.get("username"), database=d.get("database"),
                        environment=d.get("environment"),
                        login_time=_parse_dt(d.get("login_time")) or now(),
                        disconnect_time=_parse_dt(d.get("disconnect_time"))))
        s.commit()
    return jsonify({"ok": True})


def _parse_dt(v):
    if not v:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            return datetime.datetime.strptime(v, fmt)
        except Exception:
            pass
    return None


# ---------------- auth / pages ----------------
@app.route("/login", methods=["GET", "POST"])
def login():
    err = None
    if request.method == "POST":
        u = request.form.get("username", ""); p = request.form.get("password", "")
        h = CFG["admin_users"].get(u)
        if h and check_password_hash(h, p):
            session["user"] = u
            return redirect(url_for("dashboard"))
        err = "Invalid username or password."
    return render_template("login.html", error=err)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/")
@require_login
def dashboard():
    return render_template("dashboard.html", user=session["user"])


# ---------------- dashboard API ----------------
@app.route("/api/summary")
@require_login
def api_summary():
    with Session() as s:
        devs = s.query(Device).all()
        online = active = idle = 0
        for dv in devs:
            st = status_of(dv)
            if st == "offline":
                continue
            online += 1
            if st == "active":
                active += 1
            elif st == "idle":
                idle += 1
        return jsonify({"online": online, "offline": len(devs) - online,
                        "active": active, "idle": idle, "total": len(devs)})


@app.route("/api/employees")
@require_login
def api_employees():
    q = (request.args.get("q") or "").lower()
    out = []
    with Session() as s:
        for dv in s.query(Device).order_by(Device.name).all():
            hb = (s.query(Heartbeat).filter_by(device_id=dv.id)
                  .order_by(Heartbeat.ts.desc()).first())
            st = status_of(dv, hb.idle_seconds if hb else None)
            cur_app = hb.app_name if hb else ""
            row = {"id": dv.id, "name": dv.name or dv.hostname, "hostname": dv.hostname,
                   "ip": dv.ip or "", "department": dv.department or "", "status": st,
                   "current_app": cur_app,
                   "duration": _current_app_duration(s, dv.id, cur_app),
                   "last_seen": dv.last_seen.strftime("%Y-%m-%d %H:%M:%S") if dv.last_seen else ""}
            if q and q not in (row["name"] + row["hostname"] + row["ip"] + row["department"]).lower():
                continue
            out.append(row)
    return jsonify(out)


def _today_start():
    return now().replace(hour=0, minute=0, second=0, microsecond=0)


def _current_app_duration(s, device_id, app_name):
    """How long the current foreground app has been continuously in front (hh mm)."""
    if not app_name:
        return ""
    hbs = (s.query(Heartbeat).filter(Heartbeat.device_id == device_id,
                                     Heartbeat.ts >= _today_start())
           .order_by(Heartbeat.ts.desc()).all())
    interval = CFG["agent_interval_seconds"]
    secs = 0
    for hb in hbs:
        if hb.app_name == app_name:
            secs += interval
        else:
            break
    return _hm(secs)


def _hm(secs):
    secs = int(secs); h = secs // 3600; m = (secs % 3600) // 60
    return (f"{h}h {m}m" if h else f"{m}m")


@app.route("/api/employee/<int:did>")
@require_login
def api_employee(did):
    with Session() as s:
        dv = s.get(Device, did)
        if not dv:
            abort(404)
        hbs = (s.query(Heartbeat).filter(Heartbeat.device_id == did,
                                         Heartbeat.ts >= _today_start())
               .order_by(Heartbeat.ts).all())
        interval = CFG["idle_threshold_seconds"] and CFG["agent_interval_seconds"]
        working = idle = 0
        usage = {}
        timeline = []
        last_app = None
        for hb in hbs:
            if (hb.idle_seconds or 0) >= CFG["idle_threshold_seconds"]:
                idle += CFG["agent_interval_seconds"]
            else:
                working += CFG["agent_interval_seconds"]
                usage[hb.app_name] = usage.get(hb.app_name, 0) + CFG["agent_interval_seconds"]
            if hb.app_name != last_app and hb.app_name:
                timeline.append({"time": hb.ts.strftime("%H:%M"), "app": hb.app_name})
                last_app = hb.app_name
        app_usage = [{"app": a, "time": _hm(t), "seconds": t}
                     for a, t in sorted(usage.items(), key=lambda x: -x[1])]
        dbs = (s.query(DbSession).filter(DbSession.login_time >= _today_start())
               .order_by(DbSession.login_time.desc()).all())
        db_sessions = [{"database": x.database, "environment": x.environment,
                        "login": x.login_time.strftime("%H:%M") if x.login_time else "",
                        "disconnect": x.disconnect_time.strftime("%H:%M") if x.disconnect_time else "",
                        "duration": _hm((x.disconnect_time - x.login_time).total_seconds())
                                    if x.disconnect_time and x.login_time else "active"}
                       for x in dbs]
        return jsonify({
            "name": dv.name or dv.hostname, "hostname": dv.hostname, "ip": dv.ip or "",
            "department": dv.department or "", "status": status_of(dv),
            "working_time": _hm(working), "idle_time": _hm(idle),
            "app_usage": app_usage, "timeline": timeline, "db_sessions": db_sessions})


@app.route("/api/employee/<int:did>/history")
@require_login
def api_history(did):
    """Full activity history for a day: every app/window-title segment with start, end, duration."""
    date_str = request.args.get("date")
    try:
        day = datetime.datetime.strptime(date_str, "%Y-%m-%d") if date_str else now()
    except Exception:
        day = now()
    start = day.replace(hour=0, minute=0, second=0, microsecond=0)
    end = start + datetime.timedelta(days=1)
    interval = CFG["agent_interval_seconds"]
    segs = []
    with Session() as s:
        dv = s.get(Device, did)
        if not dv:
            abort(404)
        hbs = (s.query(Heartbeat).filter(Heartbeat.device_id == did,
                                         Heartbeat.ts >= start, Heartbeat.ts < end)
               .order_by(Heartbeat.ts).all())
        for hb in hbs:
            state = "idle" if (hb.idle_seconds or 0) >= CFG["idle_threshold_seconds"] else "active"
            key = (hb.app_name, hb.window_title, state)
            if segs and segs[-1]["_k"] == key:
                segs[-1]["end"] = hb.ts
            else:
                segs.append({"_k": key, "start": hb.ts, "end": hb.ts,
                             "app": hb.app_name or "(none)", "title": hb.window_title or "",
                             "state": state})
    rows = []
    for sg in segs:
        dur = (sg["end"] - sg["start"]).total_seconds() + interval
        rows.append({"start": sg["start"].strftime("%H:%M:%S"),
                     "end": (sg["end"] + datetime.timedelta(seconds=interval)).strftime("%H:%M:%S"),
                     "app": sg["app"], "title": sg["title"], "state": sg["state"],
                     "duration": _hm(dur)})
    return jsonify({"name": dv.name or dv.hostname, "date": start.strftime("%Y-%m-%d"),
                    "count": len(rows), "history": rows})


@app.route("/api/reports/daily")
@require_login
def api_reports_daily():
    rows = []
    with Session() as s:
        for dv in s.query(Device).order_by(Device.name).all():
            hbs = (s.query(Heartbeat).filter(Heartbeat.device_id == dv.id,
                                             Heartbeat.ts >= _today_start()).all())
            working = sum(CFG["agent_interval_seconds"] for hb in hbs
                          if (hb.idle_seconds or 0) < CFG["idle_threshold_seconds"])
            idle = sum(CFG["agent_interval_seconds"] for hb in hbs
                       if (hb.idle_seconds or 0) >= CFG["idle_threshold_seconds"])
            apps = sorted({hb.app_name for hb in hbs if hb.app_name})
            rows.append({"employee": dv.name or dv.hostname, "working": _hm(working),
                         "idle": _hm(idle), "apps": ", ".join(apps[:8]),
                         "last_login": dv.last_seen.strftime("%Y-%m-%d %H:%M") if dv.last_seen else ""})
    return jsonify(rows)


if __name__ == "__main__":
    print(f"Tracking Pro server -> http://{CFG['host']}:{CFG['port']}  (DB: {CFG['database_url']})")
    app.run(host=CFG["host"], port=CFG["port"], threaded=True)
