#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tracking Pro - AGENT (runs on each COMPANY-OWNED employee PC, with staff informed per policy).

Every interval it reports to the server:  hostname, LAN IP, OS user, the FOREGROUND application
name, its window title, and how many seconds the machine has been idle.

It deliberately does NOT capture: keystrokes, screenshots, clipboard, files, browser page content,
or passwords. It only reads the active-window title and the idle timer - the same signals every
mainstream, disclosed workforce-monitoring product uses.

Transparency: on start it prints a clear notice (and shows a Windows notification if available).

Setup (on each PC):
    copy agent_config.example.json  ->  agent_config.json     (set server_url + agent_token)
    python agent.py
"""
import os, sys, json, time, socket, getpass, platform, datetime
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
CFG_PATH = os.path.join(HERE, "agent_config.json")
IS_WIN = platform.system().lower().startswith("win")


def load_cfg():
    if not os.path.exists(CFG_PATH):
        print("No agent_config.json. Copy agent_config.example.json -> agent_config.json and set "
              "server_url + agent_token.")
        sys.exit(1)
    with open(CFG_PATH, encoding="utf-8-sig") as fh:
        return json.load(fh)


def lan_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        try:
            return socket.gethostbyname(socket.gethostname())
        except Exception:
            return ""


# ---------- Windows: foreground app + idle time via ctypes (no extra packages) ----------
if IS_WIN:
    import ctypes
    from ctypes import wintypes
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32

    class LASTINPUTINFO(ctypes.Structure):
        _fields_ = [("cbSize", wintypes.UINT), ("dwTime", wintypes.DWORD)]

    def idle_seconds():
        lii = LASTINPUTINFO(); lii.cbSize = ctypes.sizeof(LASTINPUTINFO)
        if not user32.GetLastInputInfo(ctypes.byref(lii)):
            return 0
        millis = kernel32.GetTickCount() - lii.dwTime
        return max(0, millis // 1000)

    def foreground():
        hwnd = user32.GetForegroundWindow()
        if not hwnd:
            return "", ""
        n = user32.GetWindowTextLengthW(hwnd)
        buf = ctypes.create_unicode_buffer(n + 1)
        user32.GetWindowTextW(hwnd, buf, n + 1)
        title = buf.value
        pid = wintypes.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        app = process_name(pid.value)
        return app, title

    def process_name(pid):
        PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
        h = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
        if not h:
            return ""
        try:
            size = wintypes.DWORD(260)
            buf = ctypes.create_unicode_buffer(size.value)
            if kernel32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size)):
                return os.path.basename(buf.value)
        finally:
            kernel32.CloseHandle(h)
        return ""
else:
    # best-effort on Linux/mac (agent is intended for Windows)
    def idle_seconds():
        return 0

    def foreground():
        return "", ""


def notify(msg):
    print(msg)
    if IS_WIN:
        try:
            ctypes.windll.user32.MessageBeep(0)
        except Exception:
            pass


def post(url, token, payload):
    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(url, data=data, method="POST",
                                 headers={"Content-Type": "application/json", "X-Agent-Token": token})
    with urllib.request.urlopen(req, timeout=15) as r:
        return json.loads(r.read().decode("utf-8"))


def main():
    cfg = load_cfg()
    server = cfg["server_url"].rstrip("/")
    token = cfg["agent_token"]
    interval = int(cfg.get("interval_seconds", 30))
    name = cfg.get("employee_name") or ""
    dept = cfg.get("department") or ""
    host = socket.gethostname()

    print("=" * 66)
    print("  TRACKING PRO - activity monitoring is ACTIVE on this computer.")
    print("  Reports: active app, window title, idle time. NOT keystrokes,")
    print("  screenshots, or passwords. Per company policy you have been informed.")
    print(f"  Server: {server}   Interval: {interval}s   Host: {host}")
    print("=" * 66)
    notify("Tracking Pro monitoring is active on this PC (per company policy).")

    ip = lan_ip()
    while True:
        try:
            app, title = foreground()
            payload = {"hostname": host, "name": name or host, "department": dept,
                       "ip": ip, "username": getpass.getuser(),
                       "app_name": app, "window_title": title,
                       "idle_seconds": idle_seconds(),
                       "ts": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
            resp = post(server + "/api/agent/heartbeat", token, payload)
            if isinstance(resp, dict) and resp.get("interval"):
                interval = int(resp["interval"])
        except Exception as ex:
            print(f"[{datetime.datetime.now():%H:%M:%S}] could not reach server: {str(ex)[:90]}")
        time.sleep(interval)


if __name__ == "__main__":
    main()
