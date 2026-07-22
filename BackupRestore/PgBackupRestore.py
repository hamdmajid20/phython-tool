#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PgBackupRestore - a friendly GUI front-end for PostgreSQL backup & restore.

Implements every workflow from the "PostgreSQL Backup & Restore" guide:
  * Logical backup of a single database        -> pg_dump   (plain / custom / directory / tar)
  * Whole-cluster & globals (roles) backup      -> pg_dumpall
  * Schema-only / data-only / clean variants    -> pg_dump flags
  * Restore to another instance                 -> pg_restore (custom/dir/tar) or psql (plain .sql)
  * Roles-first, --no-owner, --role, parallel -j, create database

Portable: it AUTO-DETECTS the installed PostgreSQL client tools (pg_dump/pg_restore/psql/pg_dumpall)
on any machine and any version, and runs on Windows or Linux. No credentials are stored.
"""
import os, sys, glob, shutil, subprocess, threading, queue, datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

APP_TITLE = "PgBackupRestore  -  PostgreSQL Backup & Restore"

# ---------- theme ----------
BG      = "#1E1E2A"
PANEL   = "#262636"
FIELD   = "#12121A"
FG      = "#E6E6EC"
MUTED   = "#9A9AB0"
ACCENT  = "#4C8DFF"
GREEN   = "#2E9E5B"
GREEN_D = "#1F7A44"
AMBER   = "#E0932F"
RED     = "#C0453B"
LOGBG   = "#0C0C12"
LOGFG   = "#C8E6C9"

# ---------- locate PostgreSQL client tools (auto-detect any installed version) ----------
_PGTOOL_CACHE = {}
def pgtool(name):
    if name in _PGTOOL_CACHE:
        return _PGTOOL_CACHE[name]
    cands = []
    for base in (r"C:\Program Files\PostgreSQL", r"C:\Program Files (x86)\PostgreSQL"):
        cands += sorted(glob.glob(base + rf"\*\bin\{name}.exe"), key=lambda p: p.lower(), reverse=True)
    cands += sorted(glob.glob(f"/usr/lib/postgresql/*/bin/{name}"), reverse=True)
    cands += [f"/usr/bin/{name}", f"/usr/local/bin/{name}"]
    for p in cands:
        if os.path.exists(p):
            _PGTOOL_CACHE[name] = p
            return p
    onpath = shutil.which(name) or shutil.which(name + ".exe")
    _PGTOOL_CACHE[name] = onpath or name
    return _PGTOOL_CACHE[name]

def norm_host(h):
    # localhost -> 127.0.0.1 so local servers / SSM tunnels bound to IPv4 always connect on Windows
    return "127.0.0.1" if (h and str(h).strip().lower() == "localhost") else h

def detect_format(path):
    """Return 'custom' | 'tar' | 'directory' | 'plain' | 'missing' for a dump path."""
    if not path:
        return "missing"
    if os.path.isdir(path):
        # a directory-format dump has a toc.dat inside
        return "directory" if os.path.exists(os.path.join(path, "toc.dat")) else "directory"
    if not os.path.exists(path):
        return "missing"
    try:
        with open(path, "rb") as fh:
            head = fh.read(512)
    except Exception:
        return "missing"
    if head[:5] == b"PGDMP":
        return "custom"
    # tar dumps from pg_dump start with the tar header; a real pg_dump tar contains 'toc.dat'
    if head[257:262] == b"ustar" or path.lower().endswith(".tar"):
        return "tar"
    return "plain"


class BackupRestoreApp:
    def __init__(self, root):
        self.root = root
        root.title(APP_TITLE)
        root.configure(bg=BG)
        root.geometry("1020x820")
        root.minsize(900, 720)
        try:
            ico = os.path.join(os.path.dirname(os.path.abspath(__file__)), "hmh.ico")
            if os.path.exists(ico):
                root.iconbitmap(ico)
        except Exception:
            pass

        self._proc = None                 # currently running subprocess
        self._q = queue.Queue()           # log lines from worker thread
        self.running = False

        self._style()
        self._build_header()
        self._build_conn()
        self._build_tabs()
        self._build_log()
        self._build_footer()

        self.root.after(80, self._drain)

    # ---------------- styling ----------------
    def _style(self):
        st = ttk.Style()
        try:
            st.theme_use("clam")
        except Exception:
            pass
        st.configure("TNotebook", background=BG, borderwidth=0)
        st.configure("TNotebook.Tab", background=PANEL, foreground=MUTED,
                     padding=(22, 9), font=("Segoe UI", 10, "bold"))
        st.map("TNotebook.Tab", background=[("selected", ACCENT)], foreground=[("selected", "white")])
        st.configure("TCombobox", fieldbackground=FIELD, background=FIELD, foreground=FG)
        st.configure("Horizontal.TProgressbar", background=ACCENT, troughcolor=FIELD)

    # ---------------- header ----------------
    def _build_header(self):
        h = tk.Frame(self.root, bg=BG)
        h.pack(fill="x", padx=16, pady=(12, 4))
        tk.Label(h, text="PostgreSQL Backup & Restore", bg=BG, fg=FG,
                 font=("Segoe UI", 16, "bold")).pack(side="left")
        ver = self._pg_client_version()
        tk.Label(h, text=f"client tools: {ver}", bg=BG, fg=MUTED,
                 font=("Segoe UI", 9)).pack(side="right", pady=(8, 0))

    def _pg_client_version(self):
        try:
            out = subprocess.run([pgtool("pg_dump"), "--version"], capture_output=True, text=True).stdout.strip()
            return out or "not found - install PostgreSQL client tools"
        except Exception:
            return "not found - install PostgreSQL client tools"

    # ---------------- connection panel ----------------
    def _lbl(self, parent, txt):
        return tk.Label(parent, text=txt, bg=PANEL, fg=MUTED, font=("Segoe UI", 9))

    def _entry(self, parent, w=16, show=None):
        e = tk.Entry(parent, width=w, bg=FIELD, fg=FG, insertbackground=FG,
                     relief="flat", font=("Consolas", 10), show=show)
        e.configure(highlightthickness=1, highlightbackground="#33334A", highlightcolor=ACCENT)
        return e

    def _build_conn(self):
        p = tk.Frame(self.root, bg=PANEL)
        p.pack(fill="x", padx=16, pady=6)
        tk.Label(p, text="Connection", bg=PANEL, fg=FG,
                 font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", padx=10, pady=(8, 2), columnspan=6)

        self.e_host = self._entry(p, 18); self.e_port = self._entry(p, 7)
        self.e_user = self._entry(p, 16); self.e_db = self._entry(p, 18)
        self.e_pwd = self._entry(p, 18, show="*")

        self.e_host.insert(0, "localhost"); self.e_port.insert(0, "5432")
        self.e_user.insert(0, "postgres"); self.e_db.insert(0, "postgres")

        cells = [("Host", self.e_host), ("Port", self.e_port), ("User", self.e_user),
                 ("Database", self.e_db), ("Password", self.e_pwd)]
        for i, (lab, ent) in enumerate(cells):
            self._lbl(p, lab).grid(row=1, column=i, sticky="w", padx=(10, 2), pady=(0, 2))
            ent.grid(row=2, column=i, sticky="w", padx=(10, 2), pady=(0, 10))

        tk.Button(p, text="Test Connection", command=self.on_test,
                  bg="#33334A", fg=FG, activebackground="#43435A", activeforeground="white",
                  relief="flat", font=("Segoe UI", 9, "bold"), padx=12, pady=4
                  ).grid(row=2, column=5, sticky="w", padx=10, pady=(0, 10))

    def cfg(self):
        return {
            "host": self.e_host.get().strip() or "localhost",
            "port": self.e_port.get().strip() or "5432",
            "user": self.e_user.get().strip() or "postgres",
            "db":   self.e_db.get().strip() or "postgres",
            "pwd":  self.e_pwd.get(),
        }

    def env(self):
        e = os.environ.copy()
        e["PGPASSWORD"] = self.cfg()["pwd"]
        e["PGCONNECT_TIMEOUT"] = "20"
        return e

    # ---------------- tabs ----------------
    def _build_tabs(self):
        nb = ttk.Notebook(self.root)
        nb.pack(fill="x", padx=16, pady=(2, 6))
        self.tab_backup = tk.Frame(nb, bg=BG)
        self.tab_restore = tk.Frame(nb, bg=BG)
        nb.add(self.tab_backup, text="  Backup  ")
        nb.add(self.tab_restore, text="  Restore  ")
        self._build_backup_tab()
        self._build_restore_tab()

    # ----- BACKUP TAB -----
    def _build_backup_tab(self):
        t = self.tab_backup

        # scope
        row = tk.Frame(t, bg=BG); row.pack(fill="x", padx=6, pady=(10, 2))
        tk.Label(row, text="What to back up:", bg=BG, fg=FG, font=("Segoe UI", 10, "bold")).pack(side="left")
        self.bk_scope = tk.StringVar(value="single")
        for val, txt in [("single", "Single database (pg_dump)"),
                         ("cluster", "Whole cluster + roles (pg_dumpall)"),
                         ("globals", "Globals / roles only (pg_dumpall)")]:
            tk.Radiobutton(row, text=txt, variable=self.bk_scope, value=val, command=self._backup_scope_changed,
                           bg=BG, fg=FG, selectcolor=FIELD, activebackground=BG, activeforeground=FG,
                           font=("Segoe UI", 9)).pack(side="left", padx=(14, 0))

        # format
        row2 = tk.Frame(t, bg=BG); row2.pack(fill="x", padx=6, pady=(8, 2))
        tk.Label(row2, text="Format:", bg=BG, fg=FG, font=("Segoe UI", 10, "bold")).pack(side="left")
        self.bk_format = tk.StringVar(value="custom")
        self.fmt_buttons = []
        for val, txt in [("custom", "Custom  (-Fc)  recommended"),
                         ("plain", "Plain SQL  (-Fp)"),
                         ("directory", "Directory  (-Fd)"),
                         ("tar", "Tar  (-Ft)")]:
            rb = tk.Radiobutton(row2, text=txt, variable=self.bk_format, value=val, command=self._sync_ext,
                                bg=BG, fg=FG, selectcolor=FIELD, activebackground=BG, activeforeground=FG,
                                font=("Segoe UI", 9))
            rb.pack(side="left", padx=(14, 0)); self.fmt_buttons.append(rb)

        # options
        row3 = tk.Frame(t, bg=BG); row3.pack(fill="x", padx=6, pady=(8, 2))
        self.opt_schema_only = tk.BooleanVar(value=False)
        self.opt_data_only   = tk.BooleanVar(value=False)
        self.opt_clean       = tk.BooleanVar(value=False)
        self.opt_blobs       = tk.BooleanVar(value=True)
        for var, txt in [(self.opt_schema_only, "Schema only (no rows)"),
                         (self.opt_data_only, "Data only (no structure)"),
                         (self.opt_clean, "Add DROP (--clean --if-exists)")]:
            tk.Checkbutton(row3, text=txt, variable=var, command=self._excl_schema_data,
                           bg=BG, fg=FG, selectcolor=FIELD, activebackground=BG, activeforeground=FG,
                           font=("Segoe UI", 9)).pack(side="left", padx=(0, 16))

        # single-schema filter + parallel jobs
        row4 = tk.Frame(t, bg=BG); row4.pack(fill="x", padx=6, pady=(4, 2))
        tk.Label(row4, text="Only this schema (-n, optional):", bg=BG, fg=MUTED, font=("Segoe UI", 9)).pack(side="left")
        self.bk_schema = self._entry(row4, 20); self.bk_schema.pack(side="left", padx=(6, 20))
        tk.Label(row4, text="Parallel jobs (-j, dir format):", bg=BG, fg=MUTED, font=("Segoe UI", 9)).pack(side="left")
        self.bk_jobs = self._entry(row4, 5); self.bk_jobs.insert(0, "1"); self.bk_jobs.pack(side="left", padx=(6, 0))

        # output file
        row5 = tk.Frame(t, bg=BG); row5.pack(fill="x", padx=6, pady=(10, 4))
        tk.Label(row5, text="Save to:", bg=BG, fg=FG, font=("Segoe UI", 10, "bold")).pack(side="left")
        self.bk_out = self._entry(row5, 62); self.bk_out.pack(side="left", padx=(8, 6), fill="x", expand=True)
        tk.Button(row5, text="Browse...", command=self.on_browse_backup_out,
                  bg="#33334A", fg=FG, relief="flat", font=("Segoe UI", 9), padx=10, pady=3).pack(side="left")

        # preview + run
        row6 = tk.Frame(t, bg=BG); row6.pack(fill="x", padx=6, pady=(8, 10))
        self.btn_backup = tk.Button(row6, text="  Start Backup  ", command=self.on_backup,
                                    bg=GREEN, fg="white", activebackground=GREEN_D, activeforeground="white",
                                    relief="flat", font=("Segoe UI", 11, "bold"), padx=18, pady=7)
        self.btn_backup.pack(side="left")
        tk.Button(row6, text="Show command", command=lambda: self._show_cmd(self._build_backup_cmd()),
                  bg="#33334A", fg=FG, relief="flat", font=("Segoe UI", 9), padx=12, pady=7).pack(side="left", padx=(10, 0))

        self._default_out_name()

    def _backup_scope_changed(self):
        scope = self.bk_scope.get()
        cluster = scope in ("cluster", "globals")
        # pg_dumpall is plain SQL only
        for rb in self.fmt_buttons:
            rb.config(state="disabled" if cluster else "normal")
        if cluster:
            self.bk_format.set("plain")
        self._default_out_name()
        self._sync_ext()

    def _excl_schema_data(self):
        # schema-only and data-only are mutually exclusive
        if self.opt_schema_only.get() and self.opt_data_only.get():
            self.opt_data_only.set(False)

    def _default_out_name(self):
        scope = self.bk_scope.get()
        base = {"single": self.cfg()["db"] or "database",
                "cluster": "cluster_all", "globals": "globals"}[scope]
        folder = os.path.join(os.path.expanduser("~"), "Downloads")
        if not os.path.isdir(folder):
            folder = os.path.expanduser("~")
        self.bk_out.delete(0, "end")
        self.bk_out.insert(0, os.path.join(folder, base))
        self._sync_ext()

    def _sync_ext(self):
        """Give the output path the right extension for the chosen format."""
        path = self.bk_out.get().strip()
        if not path:
            return
        stem, _ = os.path.splitext(path)
        # directory format has no extension (it's a folder)
        fmt = self.bk_format.get()
        ext = {"custom": ".dump", "plain": ".sql", "tar": ".tar", "directory": ""}[fmt]
        # avoid stripping a folder path that legitimately has dots
        newp = stem + ext
        self.bk_out.delete(0, "end")
        self.bk_out.insert(0, newp)

    def on_browse_backup_out(self):
        fmt = self.bk_format.get()
        if fmt == "directory":
            d = filedialog.askdirectory(title="Choose an EMPTY folder for the directory-format dump")
            if d:
                self.bk_out.delete(0, "end"); self.bk_out.insert(0, d)
            return
        exts = {"custom": [("Custom dump", "*.dump")], "plain": [("SQL script", "*.sql")],
                "tar": [("Tar archive", "*.tar")]}[fmt]
        f = filedialog.asksaveasfilename(title="Save backup as", defaultextension=exts[0][1].replace("*", ""),
                                         filetypes=exts + [("All files", "*.*")])
        if f:
            self.bk_out.delete(0, "end"); self.bk_out.insert(0, f)

    def _build_backup_cmd(self):
        c = self.cfg()
        scope = self.bk_scope.get()
        out = self.bk_out.get().strip()
        if scope == "single":
            cmd = [pgtool("pg_dump"), "-h", norm_host(c["host"]), "-p", c["port"], "-U", c["user"], "-d", c["db"]]
            fmt = self.bk_format.get()
            cmd += ["-F", {"custom": "c", "plain": "p", "directory": "d", "tar": "t"}[fmt]]
            if self.opt_schema_only.get(): cmd.append("--schema-only")
            if self.opt_data_only.get():   cmd.append("--data-only")
            if self.opt_clean.get():       cmd += ["--clean", "--if-exists"]
            sch = self.bk_schema.get().strip()
            if sch: cmd += ["-n", sch]
            if fmt == "directory":
                try: j = max(1, int(self.bk_jobs.get().strip() or "1"))
                except Exception: j = 1
                if j > 1: cmd += ["-j", str(j)]
            cmd += ["-v", "-f", out]
        else:
            cmd = [pgtool("pg_dumpall"), "-h", norm_host(c["host"]), "-p", c["port"], "-U", c["user"]]
            if scope == "globals":
                cmd.append("--globals-only")
            if self.opt_clean.get():
                cmd += ["--clean", "--if-exists"]
            cmd += ["-f", out]
        return cmd

    # ----- RESTORE TAB -----
    def _build_restore_tab(self):
        t = self.tab_restore

        row = tk.Frame(t, bg=BG); row.pack(fill="x", padx=6, pady=(12, 4))
        tk.Label(row, text="Backup file / folder:", bg=BG, fg=FG, font=("Segoe UI", 10, "bold")).pack(side="left")
        self.rs_in = self._entry(row, 58); self.rs_in.pack(side="left", padx=(8, 6), fill="x", expand=True)
        tk.Button(row, text="Browse...", command=self.on_browse_restore_in,
                  bg="#33334A", fg=FG, relief="flat", font=("Segoe UI", 9), padx=10, pady=3).pack(side="left")

        self.rs_kind = tk.Label(t, text="Detected format: -", bg=BG, fg=MUTED, font=("Segoe UI", 9))
        self.rs_kind.pack(anchor="w", padx=12, pady=(2, 6))

        note = tk.Label(t, text="Restore uses the Connection panel above as the TARGET. "
                               "Custom/tar/dir dumps restore with pg_restore; plain .sql runs with psql.",
                        bg=BG, fg=MUTED, font=("Segoe UI", 8), justify="left")
        note.pack(anchor="w", padx=12, pady=(0, 6))

        # options
        row2 = tk.Frame(t, bg=BG); row2.pack(fill="x", padx=6, pady=(4, 2))
        self.rs_no_owner = tk.BooleanVar(value=True)
        self.rs_clean    = tk.BooleanVar(value=False)
        self.rs_create   = tk.BooleanVar(value=False)
        for var, txt in [(self.rs_no_owner, "--no-owner (ignore original ownership)"),
                         (self.rs_clean, "--clean --if-exists (drop before create)"),
                         (self.rs_create, "--create (create the DB from the dump)")]:
            tk.Checkbutton(row2, text=txt, variable=var,
                           bg=BG, fg=FG, selectcolor=FIELD, activebackground=BG, activeforeground=FG,
                           font=("Segoe UI", 9)).pack(side="left", padx=(0, 14))

        row3 = tk.Frame(t, bg=BG); row3.pack(fill="x", padx=6, pady=(6, 2))
        tk.Label(row3, text="Set role (--role, optional):", bg=BG, fg=MUTED, font=("Segoe UI", 9)).pack(side="left")
        self.rs_role = self._entry(row3, 18); self.rs_role.pack(side="left", padx=(6, 20))
        tk.Label(row3, text="Parallel jobs (-j):", bg=BG, fg=MUTED, font=("Segoe UI", 9)).pack(side="left")
        self.rs_jobs = self._entry(row3, 5); self.rs_jobs.insert(0, "4"); self.rs_jobs.pack(side="left", padx=(6, 0))

        # helpers: create database / restore globals
        row4 = tk.Frame(t, bg=BG); row4.pack(fill="x", padx=6, pady=(12, 2))
        tk.Label(row4, text="Prepare target:", bg=BG, fg=FG, font=("Segoe UI", 10, "bold")).pack(side="left")
        tk.Button(row4, text="Create database...", command=self.on_create_db,
                  bg="#33334A", fg=FG, relief="flat", font=("Segoe UI", 9), padx=10, pady=4).pack(side="left", padx=(10, 6))
        tk.Button(row4, text="Restore globals (roles) from .sql...", command=self.on_restore_globals,
                  bg="#33334A", fg=FG, relief="flat", font=("Segoe UI", 9), padx=10, pady=4).pack(side="left", padx=(0, 6))

        row5 = tk.Frame(t, bg=BG); row5.pack(fill="x", padx=6, pady=(10, 12))
        self.btn_restore = tk.Button(row5, text="  Start Restore  ", command=self.on_restore,
                                     bg=GREEN, fg="white", activebackground=GREEN_D, activeforeground="white",
                                     relief="flat", font=("Segoe UI", 11, "bold"), padx=18, pady=7)
        self.btn_restore.pack(side="left")
        tk.Button(row5, text="Show command", command=lambda: self._show_cmd(self._build_restore_cmd()),
                  bg="#33334A", fg=FG, relief="flat", font=("Segoe UI", 9), padx=12, pady=7).pack(side="left", padx=(10, 0))

        self.rs_in.bind("<KeyRelease>", lambda e: self._update_detected())

    def on_browse_restore_in(self):
        f = filedialog.askopenfilename(title="Choose a backup file",
                                       filetypes=[("PostgreSQL dumps", "*.dump *.sql *.tar *.backup"),
                                                  ("All files", "*.*")])
        if not f:
            # maybe a directory-format dump
            d = filedialog.askdirectory(title="...or choose a directory-format dump folder")
            f = d
        if f:
            self.rs_in.delete(0, "end"); self.rs_in.insert(0, f)
            self._update_detected()

    def _update_detected(self):
        k = detect_format(self.rs_in.get().strip())
        nice = {"custom": "custom (-Fc)  ->  pg_restore",
                "tar": "tar (-Ft)  ->  pg_restore",
                "directory": "directory (-Fd)  ->  pg_restore",
                "plain": "plain SQL  ->  psql",
                "missing": "-"}[k]
        self.rs_kind.config(text=f"Detected format: {nice}",
                            fg=(MUTED if k == "missing" else LOGFG))
        return k

    def _build_restore_cmd(self):
        c = self.cfg()
        path = self.rs_in.get().strip()
        k = detect_format(path)
        if k == "plain":
            cmd = [pgtool("psql"), "-h", norm_host(c["host"]), "-p", c["port"], "-U", c["user"],
                   "-d", c["db"], "-v", "ON_ERROR_STOP=0", "-f", path]
            return cmd
        # pg_restore for custom/tar/directory
        cmd = [pgtool("pg_restore"), "-h", norm_host(c["host"]), "-p", c["port"], "-U", c["user"], "-d", c["db"]]
        if self.rs_no_owner.get(): cmd.append("--no-owner")
        if self.rs_clean.get():    cmd += ["--clean", "--if-exists"]
        if self.rs_create.get():   cmd.append("--create")
        role = self.rs_role.get().strip()
        if role: cmd += ["--role", role]
        try: j = max(1, int(self.rs_jobs.get().strip() or "1"))
        except Exception: j = 1
        # -j not allowed together with --single-transaction; fine here. Not valid for plain.
        if j > 1: cmd += ["-j", str(j)]
        cmd += ["-v", path]
        return cmd

    # ---------------- log ----------------
    def _build_log(self):
        f = tk.Frame(self.root, bg=BG)
        f.pack(fill="both", expand=True, padx=16, pady=(4, 4))
        bar = tk.Frame(f, bg=BG); bar.pack(fill="x")
        tk.Label(bar, text="Activity log", bg=BG, fg=FG, font=("Segoe UI", 10, "bold")).pack(side="left")
        tk.Button(bar, text="Clear", command=lambda: self._set_log(""),
                  bg="#33334A", fg=FG, relief="flat", font=("Segoe UI", 8), padx=8).pack(side="right")
        tk.Button(bar, text="Save log...", command=self.on_save_log,
                  bg="#33334A", fg=FG, relief="flat", font=("Segoe UI", 8), padx=8).pack(side="right", padx=(0, 6))
        self.log = tk.Text(f, bg=LOGBG, fg=LOGFG, insertbackground=LOGFG, relief="flat",
                           font=("Consolas", 9), wrap="word", height=16)
        self.log.pack(fill="both", expand=True, pady=(4, 0))
        self.log.configure(state="disabled")

    def _set_log(self, txt):
        self.log.configure(state="normal"); self.log.delete("1.0", "end")
        if txt: self.log.insert("end", txt)
        self.log.configure(state="disabled")

    def logln(self, msg=""):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def on_save_log(self):
        f = filedialog.asksaveasfilename(title="Save log", defaultextension=".txt",
                                         filetypes=[("Text", "*.txt"), ("All", "*.*")])
        if f:
            with open(f, "w", encoding="utf-8") as fh:
                fh.write(self.log.get("1.0", "end"))
            self.logln(f"log saved -> {f}")

    # ---------------- footer / status ----------------
    def _build_footer(self):
        f = tk.Frame(self.root, bg=PANEL)
        f.pack(fill="x", side="bottom")
        self.status = tk.Label(f, text="Ready.", bg=PANEL, fg=MUTED, anchor="w", font=("Segoe UI", 9))
        self.status.pack(side="left", padx=12, pady=6)
        self.pbar = ttk.Progressbar(f, mode="indeterminate", length=180)
        self.btn_cancel = tk.Button(f, text="Cancel", command=self.on_cancel,
                                    bg=RED, fg="white", relief="flat", font=("Segoe UI", 9, "bold"), padx=14, pady=3)

    def _busy(self, on, msg=""):
        self.running = on
        for b in (self.btn_backup, self.btn_restore):
            b.config(state="disabled" if on else "normal")
        if on:
            self.status.config(text=msg or "Working...")
            self.pbar.pack(side="right", padx=(6, 12), pady=6); self.pbar.start(12)
            self.btn_cancel.pack(side="right", pady=6)
        else:
            self.pbar.stop(); self.pbar.pack_forget(); self.btn_cancel.pack_forget()
            self.status.config(text=msg or "Ready.")

    # ---------------- run engine ----------------
    def _validate_conn(self):
        c = self.cfg()
        if not c["pwd"]:
            if not messagebox.askyesno("No password",
                    "The Password field is empty. Continue anyway?\n"
                    "(Only works if the server allows passwordless / .pgpass auth.)"):
                return False
        return True

    def _run(self, cmd, title, done_msg):
        if self.running:
            messagebox.showinfo("Busy", "A task is already running. Wait for it to finish or Cancel it.")
            return
        if not self._validate_conn():
            return
        tool = cmd[0]
        if not (os.path.exists(tool) or shutil.which(os.path.basename(tool))):
            messagebox.showerror("Tool not found",
                f"Could not find '{os.path.basename(tool)}'.\n\nInstall the PostgreSQL client tools and try again.")
            return
        self.logln("")
        self.logln("=" * 70)
        self.logln(f"{title}   [{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}]")
        self.logln("$ " + self._quote(cmd))
        self.logln("-" * 70)
        self._busy(True, title + " ...")
        env = self.env()

        def worker():
            rc = -1
            try:
                self._proc = subprocess.Popen(cmd, env=env, stdout=subprocess.PIPE,
                                              stderr=subprocess.STDOUT, text=True, bufsize=1)
                for line in self._proc.stdout:
                    self._q.put(("log", line.rstrip()))
                rc = self._proc.wait()
            except Exception as ex:
                self._q.put(("log", f"ERROR: could not run: {ex}"))
            finally:
                self._proc = None
                self._q.put(("done", (rc, done_msg)))

        threading.Thread(target=worker, daemon=True).start()

    def _drain(self):
        try:
            while True:
                kind, payload = self._q.get_nowait()
                if kind == "log":
                    self.logln(payload)
                elif kind == "done":
                    rc, done_msg = payload
                    if rc == 0:
                        self.logln("-" * 70)
                        self.logln(f"DONE - {done_msg}  (exit 0)")
                        self._busy(False, f"Done - {done_msg}")
                    else:
                        self.logln("-" * 70)
                        self.logln(f"FINISHED WITH ERRORS (exit {rc}) - see the messages above.")
                        self._busy(False, f"Finished with errors (exit {rc}).")
        except queue.Empty:
            pass
        self.root.after(80, self._drain)

    def _quote(self, cmd):
        out = []
        for a in cmd:
            out.append(f'"{a}"' if (" " in a or "\\" in a) else a)
        return " ".join(out)

    def _show_cmd(self, cmd):
        self.logln("")
        self.logln("Command that will run:")
        self.logln("$ " + self._quote(cmd))

    def on_cancel(self):
        p = self._proc
        if p:
            try:
                p.terminate()
                self.logln("** cancel requested - terminating **")
            except Exception:
                pass

    # ---------------- actions ----------------
    def on_test(self):
        c = self.cfg()
        cmd = [pgtool("psql"), "-h", norm_host(c["host"]), "-p", c["port"], "-U", c["user"],
               "-d", c["db"], "-c", "SELECT version();"]
        self._run(cmd, "Test connection", "connection OK")

    def on_backup(self):
        out = self.bk_out.get().strip()
        if not out:
            messagebox.showerror("Missing output", "Choose where to save the backup."); return
        scope = self.bk_scope.get()
        if scope == "single" and not self.cfg()["db"]:
            messagebox.showerror("Missing database", "Enter the Database name to back up."); return
        if scope in ("cluster", "globals") and self.cfg()["user"] not in ("postgres",):
            if not messagebox.askyesno("Superuser needed",
                    "pg_dumpall (cluster / globals) normally needs a SUPERUSER like 'postgres'.\n"
                    f"You are connected as '{self.cfg()['user']}'. Continue?"):
                return
        fmt = self.bk_format.get()
        if fmt == "directory" and os.path.isdir(out) and os.listdir(out):
            if not messagebox.askyesno("Folder not empty",
                    "A directory-format dump needs an EMPTY folder.\nThe chosen folder is not empty. Continue anyway?"):
                return
        if fmt != "directory" and os.path.exists(out):
            if not messagebox.askyesno("Overwrite?", f"'{out}' already exists. Overwrite it?"):
                return
        cmd = self._build_backup_cmd()
        self._run(cmd, f"Backup ({scope}, {fmt})", f"backup written to {out}")

    def on_restore(self):
        path = self.rs_in.get().strip()
        k = detect_format(path)
        if k == "missing":
            messagebox.showerror("No file", "Choose an existing backup file or directory."); return
        if not self.cfg()["db"] and not self.rs_create.get():
            messagebox.showerror("Missing database",
                "Enter the target Database name (or tick --create to build it from the dump)."); return
        warn = "This will write into the TARGET connection above"
        if self.rs_clean.get():
            warn += " and DROP existing objects first (--clean)"
        if not messagebox.askyesno("Confirm restore", warn + ".\n\nProceed?"):
            return
        cmd = self._build_restore_cmd()
        self._run(cmd, f"Restore ({k})", f"restored into {self.cfg()['db']}")

    def on_create_db(self):
        c = self.cfg()
        win = tk.Toplevel(self.root); win.title("Create database"); win.configure(bg=PANEL)
        win.transient(self.root); win.resizable(False, False)
        tk.Label(win, text="New database name:", bg=PANEL, fg=FG, font=("Segoe UI", 9)).grid(row=0, column=0, padx=10, pady=(12, 4), sticky="w")
        e_name = self._entry(win, 26); e_name.grid(row=0, column=1, padx=10, pady=(12, 4)); e_name.insert(0, c["db"])
        tk.Label(win, text="Owner role:", bg=PANEL, fg=FG, font=("Segoe UI", 9)).grid(row=1, column=0, padx=10, pady=4, sticky="w")
        e_owner = self._entry(win, 26); e_owner.grid(row=1, column=1, padx=10, pady=4); e_owner.insert(0, c["user"])
        tk.Label(win, text="Connects to the 'postgres' maintenance DB to run CREATE DATABASE.",
                 bg=PANEL, fg=MUTED, font=("Segoe UI", 8)).grid(row=2, column=0, columnspan=2, padx=10, pady=(2, 6))

        def go():
            name = e_name.get().strip(); owner = e_owner.get().strip()
            if not name:
                return
            sql = f'CREATE DATABASE "{name}"' + (f' OWNER "{owner}"' if owner else "") + ";"
            cmd = [pgtool("psql"), "-h", norm_host(c["host"]), "-p", c["port"], "-U", c["user"],
                   "-d", "postgres", "-c", sql]
            win.destroy()
            self._run(cmd, f"Create database {name}", f"database {name} created")

        tk.Button(win, text="Create", command=go, bg=GREEN, fg="white", relief="flat",
                  font=("Segoe UI", 9, "bold"), padx=16, pady=4).grid(row=3, column=0, columnspan=2, pady=(6, 12))
        win.grab_set()

    def on_restore_globals(self):
        c = self.cfg()
        f = filedialog.askopenfilename(title="Choose globals.sql (from pg_dumpall --globals-only)",
                                       filetypes=[("SQL", "*.sql"), ("All", "*.*")])
        if not f:
            return
        cmd = [pgtool("psql"), "-h", norm_host(c["host"]), "-p", c["port"], "-U", c["user"],
               "-d", "postgres", "-f", f]
        self._run(cmd, "Restore globals (roles)", "roles/globals restored")


def main():
    root = tk.Tk()
    BackupRestoreApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
