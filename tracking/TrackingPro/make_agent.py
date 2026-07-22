#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tracking Pro - agent package generator.

Creates a ready-to-deploy agent folder for an employee (name + optional department). Each package
has the agent, a preset config (server URL + token baked in), a run script, and an auto-start
installer. The employee's IP is auto-detected on their own laptop, so you only pass the name.

USAGE
  # one person:
  python make_agent.py --name "Aarif Khan" --dept DBA
  # whole team from a list (JSON: [{"name":"..","dept":".."}, ...] or ["Name1","Name2",...]):
  python make_agent.py --list team.json
  # override the server address the agents point at (default: this machine's LAN IP):
  python make_agent.py --name "Neha" --server 192.168.0.213 --port 8090

Output: deploy/<Name>/  containing agent.py, agent_config.json, run_agent.bat, install_autostart.bat
"""
import os, sys, json, socket, shutil, argparse, re

HERE = os.path.dirname(os.path.abspath(__file__))
AGENT_SRC = os.path.join(HERE, "agent", "agent.py")
SERVER_CFG = os.path.join(HERE, "server", "config.json")
DEPLOY = os.path.join(HERE, "deploy")


def lan_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80)); ip = s.getsockname()[0]; s.close()
        return ip
    except Exception:
        return "127.0.0.1"


def load_token():
    if not os.path.exists(SERVER_CFG):
        print("Server config.json not found - run the server once first (it creates the agent token).")
        sys.exit(1)
    with open(SERVER_CFG, encoding="utf-8-sig") as fh:
        return json.load(fh)["agent_token"]


def safe(name):
    return re.sub(r"[^A-Za-z0-9]+", "", name) or "Employee"


def make_one(name, dept, server, port, token, interval):
    folder = os.path.join(DEPLOY, safe(name))
    os.makedirs(folder, exist_ok=True)
    shutil.copyfile(AGENT_SRC, os.path.join(folder, "agent.py"))

    cfg = {"server_url": f"http://{server}:{port}", "agent_token": token,
           "interval_seconds": interval, "employee_name": name, "department": dept or ""}
    with open(os.path.join(folder, "agent_config.json"), "w", encoding="utf-8") as fh:
        json.dump(cfg, fh, indent=2)

    with open(os.path.join(folder, "run_agent.bat"), "w", encoding="ascii") as fh:
        fh.write("@echo off\r\n"
                 f"REM Tracking Pro agent - {name} (company-owned device, staff informed per policy)\r\n"
                 'cd /d "%~dp0"\r\npython agent.py\r\npause\r\n')

    # auto-start at logon via a Scheduled Task (run once on the employee's PC, as Administrator)
    task = f"TrackingProAgent_{safe(name)}"
    with open(os.path.join(folder, "install_autostart.bat"), "w", encoding="ascii") as fh:
        fh.write(
            "@echo off\r\n"
            "REM Installs the agent to auto-start at every logon. Run as Administrator, ONCE, on this PC.\r\n"
            'set DEST=%ProgramData%\\TrackingPro\\agent\r\n'
            'echo Installing Tracking Pro agent to "%DEST%" ...\r\n'
            'mkdir "%DEST%" 2>nul\r\n'
            'copy /Y "%~dp0agent.py" "%DEST%\\" >nul\r\n'
            'copy /Y "%~dp0agent_config.json" "%DEST%\\" >nul\r\n'
            'for /f "delims=" %%P in (\'where pythonw\') do set PYW=%%P\r\n'
            'if "%PYW%"=="" (echo pythonw not found - install Python first & pause & exit /b 1)\r\n'
            f'schtasks /Create /F /SC ONLOGON /RL HIGHEST /TN "{task}" '
            '/TR "\\"%PYW%\\" \\"%DEST%\\agent.py\\"" \r\n'
            f'schtasks /Run /TN "{task}"\r\n'
            'echo Done. The agent will start at every logon and is running now.\r\n'
            'pause\r\n')
    return folder


def main():
    ap = argparse.ArgumentParser(description="Generate a Tracking Pro agent package per employee.")
    ap.add_argument("--name", help="employee name")
    ap.add_argument("--dept", default="", help="department (optional)")
    ap.add_argument("--list", help="JSON file: [{'name','dept'}] or ['Name', ...]")
    ap.add_argument("--server", default=lan_ip(), help="server IP the agents report to (default: this machine)")
    ap.add_argument("--port", type=int, default=8090)
    ap.add_argument("--interval", type=int, default=30)
    args = ap.parse_args()

    token = load_token()
    people = []
    if args.list:
        with open(args.list, encoding="utf-8-sig") as fh:
            for item in json.load(fh):
                if isinstance(item, str):
                    people.append((item, ""))
                else:
                    people.append((item.get("name", ""), item.get("dept", "")))
    elif args.name:
        people.append((args.name, args.dept))
    else:
        ap.error("give --name or --list")

    print(f"server = http://{args.server}:{args.port}   token = {token[:14]}...\n")
    for name, dept in people:
        if not name.strip():
            continue
        folder = make_one(name.strip(), dept, args.server, args.port, token, args.interval)
        print(f"  built  {name:<20} -> {folder}")
    print(f"\nDone. Copy each deploy\\<Name> folder to that person's laptop and run:")
    print("   run_agent.bat            (test / visible), or")
    print("   install_autostart.bat    (as Administrator - installs + auto-starts at logon)")


if __name__ == "__main__":
    main()
