#!/usr/bin/env python3
"""
DataMigrator - cross-platform (Windows + Linux) database migration utility.

Sources/Targets: PostgreSQL, MySQL, SQL Server, Oracle, CSV file, Excel file, Dump file (source).
Modes:  OBJECTS (schema DB->DB)  and  DATA (any source -> any target).
Select an object to see its ROW COUNT and a DATA PREVIEW (first 100 rows).

Run:  python DataMigrator.py   /   python3 DataMigrator.py
Self test: python DataMigrator.py --selftest
"""
import sys, os, re, threading, queue, subprocess, traceback
# Under pythonw.exe (no console) sys.stdout/stderr are None; any print/warning would then crash.
# Redirect them to a null sink so the GUI runs cleanly with no console window.
try:
    if sys.stdout is None: sys.stdout = open(os.devnull, 'w')
    if sys.stderr is None: sys.stderr = open(os.devnull, 'w')
except Exception: pass
from urllib.parse import quote_plus

import tkinter as tk
from tkinter import ttk, filedialog, simpledialog, messagebox

DB_ENGINES   = ['PostgreSQL', 'MySQL', 'SQL Server', 'Oracle']
FILE_ENGINES = ['CSV File', 'Excel File', 'SQL File', 'Dump File']
ALL_ENGINES  = DB_ENGINES + FILE_ENGINES
PREVIEW_ROWS = 100
MAX_SHOW     = 10000   # display cap for "Count & Show ALL data"

_PGTOOL_CACHE={}
def _pgtool(name):
    """Locate a PostgreSQL client tool (pg_dump/pg_restore/psql) - AUTO-DETECTS the installed version,
    so it works on any laptop regardless of which PostgreSQL version is installed."""
    if name in _PGTOOL_CACHE: return _PGTOOL_CACHE[name]
    import glob, shutil
    cands=[]
    # Windows: newest installed version first (…\PostgreSQL\<ver>\bin)
    for base in (r"C:\Program Files\PostgreSQL", r"C:\Program Files (x86)\PostgreSQL"):
        cands += sorted(glob.glob(base+rf"\*\bin\{name}.exe"),
                        key=lambda p: p.lower(), reverse=True)
    # Linux: any installed version, then the usual spots
    cands += sorted(glob.glob(f"/usr/lib/postgresql/*/bin/{name}"), reverse=True)
    cands += [f"/usr/bin/{name}", f"/usr/local/bin/{name}"]
    for p in cands:
        if os.path.exists(p): _PGTOOL_CACHE[name]=p; return p
    onpath=shutil.which(name) or shutil.which(name+'.exe')   # anything on PATH
    _PGTOOL_CACHE[name]=onpath or name
    return _PGTOOL_CACHE[name]
def _pgrestore(): return _pgtool('pg_restore')

def is_oracle_sql(path):
    """True if a .sql file looks like ORACLE DDL (cannot run on PostgreSQL via psql)."""
    try:
        with open(path, encoding='utf-8', errors='ignore') as fh: txt=fh.read(300000)
    except Exception: return False
    score=0
    for pat in [r'\bVARCHAR2\b', r'\bNUMBER\s*\(', r'CREATE\s+OR\s+REPLACE\s+(EDITIONABLE\s+)?TRIGGER',
                r'\bEDITIONABLE\b', r'(?m)^\s*/\s*$', r'\bNVARCHAR2\b', r'\bPRAGMA\b', r'\bROWID\b',
                r'\bMINEXTENTS\b', r'\bSEGMENT\s+CREATION\b', r'\bPCTFREE\b', r'\bSTORAGE\s*\(']:
        if re.search(pat, txt, re.I): score+=1
    return score>=2

def restore_dump(dump_file, tgt, section, log):
    """Restore a pg_dump archive (pg_restore) or plain .sql (psql) into a PostgreSQL target."""
    if tgt['engine'] != 'PostgreSQL':
        log("Dump restore requires a PostgreSQL TARGET (pg_restore/psql only load into Postgres)."); return
    if not dump_file or not os.path.exists(dump_file):
        log("Dump file not found."); return
    env=os.environ.copy(); env['PGPASSWORD']=tgt['pwd']
    base=['-h',_norm_host(tgt['host']),'-p',str(tgt['port']),'-U',tgt['user'],'-d',tgt['db']]
    try:
        with open(dump_file,'rb') as fh: head=fh.read(512)
    except Exception as ex: log(f"cannot read dump: {ex}"); return
    if head[:5]==b'PGDMP':
        cmd=[_pgtool('pg_restore')]+base+['--no-owner','--no-privileges']
        if section=='objects': cmd.append('--schema-only')
        elif section=='data':  cmd.append('--data-only')
        cmd.append(dump_file)
        log(f"pg_dump archive detected -> pg_restore ({section}). Whole dump section is loaded; per-table selection is ignored.")
    elif b'\x00' in head:
        log("This is a BINARY dump (e.g. Oracle Data Pump .dmp). NOT supported - only pg_dump archives or plain .sql text dumps can be restored. For Oracle .dmp use Oracle impdp."); return
    else:
        if is_oracle_sql(dump_file):
            log("STOP: this .sql is ORACLE DDL (VARCHAR2 / NUMBER / '/' terminators / triggers / storage clauses).")
            log("Oracle SQL CANNOT run on PostgreSQL via psql (Oracle SQL != PostgreSQL SQL) - every statement would fail.")
            log("To migrate this Oracle schema to PostgreSQL:")
            log("  1) Database -> 'Import Oracle .dmp (impdp)' to load the .dmp INTO Oracle, then set SOURCE engine = Oracle")
            log("     and use Migrate OBJECTS / Migrate DATA (the tool reflects Oracle types and builds PostgreSQL-compatible tables);")
            log("  2) OR use ora2pg to translate the Oracle DDL to PostgreSQL.")
            return
        cmd=[_pgtool('psql')]+base+['-v','ON_ERROR_STOP=0','-f',dump_file]
        log("Plain .sql dump detected -> psql -f (runs the whole file; section/selection ignored).")
    log("running "+os.path.basename(cmd[0])+" ... "+os.path.basename(dump_file)+" (this can take a while)")
    try:
        p=subprocess.run(cmd, env=env, capture_output=True, text=True)
        out=(p.stderr or '')+"\n"+(p.stdout or '')
        errs=out.count('ERROR:')
        for ln in out.strip().splitlines()[-10:]: log("  "+ln)
        if errs: log(f"restore completed with {errs} ERROR(s) - the dump is likely incompatible with PostgreSQL (exit {p.returncode}). NOTHING usable was loaded.")
        else:    log(f"restore finished OK (exit {p.returncode}).")
    except Exception as ex: log(f"restore error: {ex}")

def pg_dump_restore(src_cfg, tgt_cfg, target_db, log, cancel=None, with_data=True, schemas=None, proc_holder=None, tables=None):
    """COMPLETE PostgreSQL -> PostgreSQL copy via pg_dump | pg_restore.
    Captures EVERYTHING: tables (incl. PARTITIONED tables + all partitions), data, sequences,
    functions/procedures, triggers, custom types, indexes, constraints, defaults.
    schemas=[...] limits to those schemas (pg_dump -n). tables=['schema.table',...] limits to those
    tables with FULL fidelity (all indexes/constraints/defaults). Returns True on success."""
    import subprocess, tempfile
    pgdump=_pgtool('pg_dump'); pgrestore=_pgtool('pg_restore')
    if not create_database(tgt_cfg, target_db, log): return False
    dumpfile=os.path.join(tempfile.gettempdir(), f"_migr_{src_cfg.get('db','db')}.dump")
    senv=os.environ.copy(); senv['PGPASSWORD']=src_cfg.get('pwd',''); senv['PGCONNECT_TIMEOUT']='20'
    tenv=os.environ.copy(); tenv['PGPASSWORD']=tgt_cfg.get('pwd',''); tenv['PGCONNECT_TIMEOUT']='20'
    dcmd=[pgdump,'-h',_norm_host(src_cfg['host']),'-p',str(src_cfg['port']),'-U',src_cfg['user'],'-d',src_cfg['db'],
          '-Fc','--no-owner','--no-privileges','-f',dumpfile]
    if not with_data: dcmd.append('--schema-only')
    for s in (schemas or []): dcmd += ['-n', s]      # limit to specific schema(s)
    for t in (tables or []):  dcmd += ['-t', t]      # limit to specific table(s) - full DDL incl. indexes
    scope = ("table(s) "+", ".join(tables)) if tables else (("schema(s) "+", ".join(schemas)) if schemas else "whole database")
    log(f"pg_dump '{src_cfg['db']}' [{scope}]  ({'ALL objects + data' if with_data else 'ALL objects, no data'}: incl. indexes, constraints, defaults, sequences)...")
    try:
        p=subprocess.run(dcmd, env=senv, capture_output=True, text=True)
    except Exception as ex: log(f"pg_dump could not run: {ex}"); return False
    if p.returncode!=0:
        err=(p.stderr or '').strip(); log("pg_dump ERROR: "+err[:600])
        low=err.lower()
        if 'out of shared memory' in low or 'max_locks_per_transaction' in low:
            log("HINT: the SOURCE database has too many tables/partitions to lock in one pg_dump transaction.")
            log("      FIX on the SOURCE server, then RESTART PostgreSQL:")
            log("        ALTER SYSTEM SET max_locks_per_transaction = 512;   (or higher for very partitioned DBs)")
            log("      Tip: if the TARGET already has the objects, use 'Resume Migration' instead - it copies")
            log("      table-by-table via COPY and does NOT take the big pg_dump lock, so it avoids this error.")
        return False
    if cancel and cancel():
        try: os.remove(dumpfile)
        except Exception: pass
        return False
    sz=os.path.getsize(dumpfile) if os.path.exists(dumpfile) else 0
    log(f"dump ready ({round(sz/1e6,1)} MB). Restoring into '{target_db}' ...")
    rcmd=[pgrestore,'-h',_norm_host(tgt_cfg['host']),'-p',str(tgt_cfg['port']),'-U',tgt_cfg['user'],'-d',target_db,
          '--no-owner','--no-privileges','-v',dumpfile]
    errs=0; already=0; fkskip=0; rc=1; err_msgs=[]; fk_parents=set()
    cur_err=None; cur_ctx=[]
    def _classify():
        nonlocal errs, already, fkskip, cur_err, cur_ctx
        if cur_err is None: return
        low=cur_err.lower(); ctx=" ".join(cur_ctx).lower()
        is_fk = ('foreign key' in ctx) or ('add constraint' in ctx and 'references' in ctx)
        # benign "the object is effectively already there" cases -> count as already-existed, not a failure
        if ('already exists' in low) or ('multiple primary keys' in low) or ('already has a primary key' in low):
            already+=1
            if already<=50 or already%1000==0:
                m=re.search(r'"([^"]+)" (?:already exists|are not allowed)', cur_err) or re.search(r'table "([^"]+)"', cur_err)
                log(f"  already present (skipped): {m.group(1) if m else 'object'}")
        elif ('does not exist' in low) and is_fk:
            # benign for a single-table migration: the FK's PARENT table just isn't on the target
            fkskip+=1
            m=re.search(r'"([^"]+)" does not exist', cur_err); par=m.group(1) if m else 'a table'
            fk_parents.add(par)
            log(f"  FK not added: references {par} (not on target). The table + its indexes DID migrate.")
        else:
            errs+=1; err_msgs.append(cur_err); log("  "+cur_err[:160])
        cur_err=None; cur_ctx=[]
    try:
        pr=subprocess.Popen(rcmd, env=tenv, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, bufsize=1)
        if proc_holder is not None: proc_holder['p']=pr        # let a Stop button kill it instantly
        for line in pr.stdout:
            line=line.rstrip()
            if not line: continue
            low=line.lower()
            if low.startswith('pg_restore: error') or low.startswith('error:'):
                _classify(); cur_err=line                      # start a new error (classified once its context is read)
            elif line.startswith('pg_restore:'):
                _classify()                                    # previous error's context ended
                if 'creating ' in low:
                    obj=line.split('creating',1)[-1].strip().replace('"',''); log(f"creating: {obj[:110]}")
            elif cur_err is not None:
                cur_ctx.append(line)                           # 'Command was: ... FOREIGN KEY ...' context of the error
            if cancel and cancel():
                try: pr.terminate()
                except Exception: pass
                log("** stopped during restore **"); break
        _classify()
        rc=pr.wait()
    except Exception as ex:
        log(f"pg_restore could not run: {ex}"); return False
    finally:
        if proc_holder is not None: proc_holder.pop('p', None)
        try: os.remove(dumpfile)
        except Exception: pass
    if already: log(f"{already} object(s) already existed on the target and were skipped.")
    if fkskip:
        log(f"{fkskip} foreign key(s) were NOT created because their parent table(s) [{', '.join(sorted(fk_parents))}] are not on the target.")
        log("     -> The table(s) + indexes migrated fine. Migrate the parent table (or the whole schema) if you need the FK enforced.")
    log(f"pg_restore finished (exit {rc}, {errs} real error(s)" + (f", {already} already-existed" if already else "") + (f", {fkskip} FK skipped" if fkskip else "") + ").")
    # non-FK dependency hints (function/type)
    blob=" ".join(err_msgs).lower()
    if errs:
        if 'function' in blob and 'does not exist' in blob:
            log("WHY: a TRIGGER on this table calls a FUNCTION that isn't on the target. Migrate the function (or whole schema) first.")
        elif 'type' in blob and 'does not exist' in blob:
            log("WHY: this table uses a custom TYPE/enum not on the target. Migrate that type (or whole schema) first.")
    return (errs==0)   # already-exists and FK-to-missing-parent are benign skips, not failures

def _target_existing_objects(tgt_cfg, schemas, log):
    """Query the TARGET catalog for every object that ALREADY exists, so incremental migration can
    skip them entirely (never attempt to re-create or alter them). Returns a dict of name-sets."""
    from sqlalchemy import text
    sets={'rel':set(),'idx':set(),'con':set(),'trg':set(),'fn':set(),'typ':set()}
    if schemas: whr="n.nspname = ANY(:sc)"; params={'sc':list(schemas)}
    else:       whr="n.nspname NOT IN ('pg_catalog','information_schema','pg_toast') AND n.nspname NOT LIKE 'pg_temp%%' AND n.nspname NOT LIKE 'pg_toast%%'"; params={}
    q={
      'rel':f"SELECT n.nspname,c.relname FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace WHERE c.relkind IN ('r','p','v','m','S','f') AND {whr}",
      'idx':f"SELECT n.nspname,c.relname FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace WHERE c.relkind IN ('i','I') AND {whr}",
      'con':f"SELECT n.nspname,con.conname FROM pg_constraint con JOIN pg_namespace n ON n.oid=con.connamespace WHERE {whr}",
      'trg':f"SELECT n.nspname,t.tgname FROM pg_trigger t JOIN pg_class c ON c.oid=t.tgrelid JOIN pg_namespace n ON n.oid=c.relnamespace WHERE NOT t.tgisinternal AND {whr}",
      'fn' :f"SELECT n.nspname,p.proname FROM pg_proc p JOIN pg_namespace n ON n.oid=p.pronamespace WHERE {whr}",
      'typ':f"SELECT n.nspname,t.typname FROM pg_type t JOIN pg_namespace n ON n.oid=t.typnamespace WHERE t.typtype IN ('c','e','d','r') AND {whr}",
    }
    e=make_engine(tgt_cfg)
    try:
        with e.connect() as c:
            for k,sql in q.items():
                try:
                    for row in c.execute(text(sql), params): sets[k].add((row[0], row[1]))
                except Exception as ex: log(f"  (catalog read {k} skipped: {str(ex)[:80]})")
    finally: e.dispose()
    return sets

def pg_incremental(src_cfg, tgt_cfg, target_db, schemas, log, cancel=None, proc_holder=None):
    """INCREMENTAL, non-destructive object migration.
    1) dump the source structure (schema-only) and read its table-of-contents,
    2) ask the TARGET what already exists,
    3) restore ONLY the objects that are MISSING on the target (pg_restore -L list) - existing
       objects are commented out of the list, so they are NEVER re-created or altered.
    Returns True if there were no real errors."""
    import subprocess, tempfile
    pgdump=_pgtool('pg_dump'); pgrestore=_pgtool('pg_restore')
    if not create_database(tgt_cfg, target_db, log): return False
    dumpfile=os.path.join(tempfile.gettempdir(), f"_incr_{src_cfg.get('db','db')}.dump")
    listfile=os.path.join(tempfile.gettempdir(), f"_incr_{src_cfg.get('db','db')}.list")
    senv=os.environ.copy(); senv['PGPASSWORD']=src_cfg.get('pwd',''); senv['PGCONNECT_TIMEOUT']='20'
    tenv=os.environ.copy(); tenv['PGPASSWORD']=tgt_cfg.get('pwd',''); tenv['PGCONNECT_TIMEOUT']='20'
    dcmd=[pgdump,'-h',_norm_host(src_cfg['host']),'-p',str(src_cfg['port']),'-U',src_cfg['user'],'-d',src_cfg['db'],
          '-Fc','--schema-only','--no-owner','--no-privileges','-f',dumpfile]
    for s in (schemas or []): dcmd += ['-n', s]
    scope=("schema(s) "+", ".join(schemas)) if schemas else "whole database"
    log(f"pg_dump structure of '{src_cfg['db']}' [{scope}] (schema only) ...")
    try:
        p=subprocess.run(dcmd, env=senv, capture_output=True, text=True)
    except Exception as ex: log(f"pg_dump could not run: {ex}"); return False
    if p.returncode!=0:
        err=(p.stderr or '').strip(); log("pg_dump ERROR: "+err[:600]); low=err.lower()
        if 'out of shared memory' in low or 'max_locks_per_transaction' in low:
            log("HINT: source has too many partitions to lock at once -> raise max_locks_per_transaction on the SOURCE and restart, or pick a single schema.")
        return False
    if cancel and cancel():
        for f in (dumpfile,):
            try: os.remove(f)
            except Exception: pass
        return False
    # 2) read the dump's table-of-contents
    try:
        toc=subprocess.run([pgrestore,'-l',dumpfile], capture_output=True, text=True).stdout.splitlines()
    except Exception as ex: log(f"could not read dump contents: {ex}"); return False
    # 3) what already exists on the target
    log("comparing with the target (finding what is already there) ...")
    exist=_target_existing_objects(tgt_cfg, schemas, log)
    relS,idxS,conS,trgS,fnS,typS=exist['rel'],exist['idx'],exist['con'],exist['trg'],exist['fn'],exist['typ']
    def _present(desc, rem):
        """rem = the part of the TOC line AFTER the DESC (schema tag... owner). True if it already exists."""
        toks=rem.split()
        if not toks: return False
        sch=toks[0]
        one=toks[1] if len(toks)>1 else None      # first identifier after schema (table / index / type / seq)
        two=toks[2] if len(toks)>2 else None       # second identifier (constraint / trigger name)
        if desc in ('TABLE','VIEW','MATERIALIZED VIEW','SEQUENCE','FOREIGN TABLE'): return one is not None and (sch,one) in relS
        if desc in ('TYPE','DOMAIN'):                                              return one is not None and (sch,one) in typS
        if desc=='INDEX' or desc=='INDEX ATTACH':                                  return one is not None and (sch,one) in idxS
        if desc in ('CONSTRAINT','FK CONSTRAINT','CHECK CONSTRAINT'):              return two is not None and (sch,two) in conS
        if desc=='TRIGGER':                                                         return two is not None and (sch,two) in trgS
        if desc in ('FUNCTION','PROCEDURE','AGGREGATE'):
            nm=rem[len(sch):].strip().split('(',1)[0].strip()                      # function name up to '('
            return bool(nm) and (sch,nm) in fnS
        if desc in ('DEFAULT','SEQUENCE OWNED BY'):                                 return one is not None and (sch,one) in relS
        return False   # SCHEMA / EXTENSION / COMMENT / ACL / unknown -> keep (attempt; collisions are benign)
    DESCS=['MATERIALIZED VIEW','FK CONSTRAINT','CHECK CONSTRAINT','INDEX ATTACH','SEQUENCE OWNED BY',
           'SEQUENCE SET','TABLE DATA','FOREIGN TABLE','DEFAULT ACL','PUBLICATION TABLE','USER MAPPING',
           'CONSTRAINT','TRIGGER','SEQUENCE','FUNCTION','PROCEDURE','AGGREGATE','OPERATOR','INDEX',
           'TABLE','VIEW','TYPE','DOMAIN','SCHEMA','EXTENSION','COMMENT','ACL','DEFAULT','CAST','POLICY']
    kept=0; skipped=0; out_lines=[]
    line_re=re.compile(r'^(\d+;\s+\d+\s+\d+\s+)(.+)$')
    for ln in toc:
        m=line_re.match(ln)
        if not m:                                  # comment / header line -> pass through unchanged
            out_lines.append(ln); continue
        body=m.group(2)
        desc=next((d for d in DESCS if body.startswith(d+' ') or body==d), None)
        if desc is None: out_lines.append(ln); kept+=1; continue
        rem=body[len(desc):].strip()
        if _present(desc, rem):
            out_lines.append(';'+ln); skipped+=1        # already on target -> comment out (do NOT touch it)
        else:
            out_lines.append(ln); kept+=1
    if kept==0:
        log(f"Nothing to do - every object already exists on the target ({skipped} present). No changes made.")
        for f in (dumpfile,):
            try: os.remove(f)
            except Exception: pass
        return True
    try:
        with open(listfile,'w',encoding='utf-8') as fh: fh.write("\n".join(out_lines)+"\n")
    except Exception as ex: log(f"could not write restore list: {ex}"); return False
    log(f"MISSING objects to create: {kept}   |   already on target (left untouched): {skipped}")
    # 4) restore ONLY the missing objects
    rcmd=[pgrestore,'-h',_norm_host(tgt_cfg['host']),'-p',str(tgt_cfg['port']),'-U',tgt_cfg['user'],'-d',target_db,
          '--no-owner','--no-privileges','-L',listfile,'-v',dumpfile]
    errs=0; already=0; fkskip=0; rc=1; err_msgs=[]; fk_parents=set(); cur_err=None; cur_ctx=[]
    def _classify():
        nonlocal errs, already, fkskip, cur_err, cur_ctx
        if cur_err is None: return
        low=cur_err.lower(); ctx=" ".join(cur_ctx).lower()
        is_fk=('foreign key' in ctx) or ('add constraint' in ctx and 'references' in ctx)
        if ('already exists' in low) or ('multiple primary keys' in low) or ('already has a primary key' in low) or ('is already a partition' in low) or ('already attached' in low):
            already+=1
        elif ('does not exist' in low) and is_fk:
            fkskip+=1; mm=re.search(r'"([^"]+)" does not exist', cur_err); fk_parents.add(mm.group(1) if mm else 'a table')
        else:
            errs+=1; err_msgs.append(cur_err); log("  "+cur_err[:160])
        cur_err=None; cur_ctx=[]
    try:
        pr=subprocess.Popen(rcmd, env=tenv, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, bufsize=1)
        if proc_holder is not None: proc_holder['p']=pr
        for line in pr.stdout:
            line=line.rstrip()
            if not line: continue
            low=line.lower()
            if low.startswith('pg_restore: error') or low.startswith('error:'):
                _classify(); cur_err=line
            elif line.startswith('pg_restore:'):
                _classify()
                if 'creating ' in low:
                    obj=line.split('creating',1)[-1].strip().replace('"',''); log(f"creating: {obj[:110]}")
            elif cur_err is not None:
                cur_ctx.append(line)
            if cancel and cancel():
                try: pr.terminate()
                except Exception: pass
                log("** stopped during restore **"); break
        _classify(); rc=pr.wait()
    except Exception as ex:
        log(f"pg_restore could not run: {ex}"); return False
    finally:
        if proc_holder is not None: proc_holder.pop('p', None)
        for f in (dumpfile, listfile):
            try: os.remove(f)
            except Exception: pass
    log(f"Created {kept-errs-fkskip} of {kept} missing object(s).   ({skipped} already existed - untouched"
        + (f", {already} race-skipped" if already else "") + (f", {fkskip} FK to missing parent" if fkskip else "")
        + (f", {errs} real error(s)" if errs else "") + ")")
    if fkskip:
        log(f"{fkskip} foreign key(s) not added - parent table(s) [{', '.join(sorted(fk_parents))}] are in another schema not migrated. Migrate that schema (or 'all schemas') too.")
    if errs:
        blob=" ".join(err_msgs).lower()
        if 'function' in blob and 'does not exist' in blob:
            log("WHY: a trigger references a FUNCTION in a schema you didn't migrate. Run incremental for 'all schemas' (or that schema too).")
        elif 'type' in blob and 'does not exist' in blob:
            log("WHY: a table uses a custom TYPE from another schema. Migrate that schema too.")
    return (errs==0)

# ---------------- backend ----------------
def _norm_host(h):
    # 'localhost' resolves to IPv6 ::1 first on Windows; if nothing listens there the connect times out.
    # Force IPv4 so local DBs / SSM tunnels (which bind 127.0.0.1) always connect.
    return '127.0.0.1' if (h and str(h).strip().lower()=='localhost') else h

def build_url(cfg):
    eng=cfg['engine']; host=_norm_host(cfg['host']); port=cfg['port']; db=cfg['db']; user=cfg['user']; pwd=quote_plus(cfg['pwd'])
    if eng=='PostgreSQL': return f"postgresql+psycopg2://{user}:{pwd}@{host}:{port}/{db}"
    if eng=='MySQL':      return f"mysql+pymysql://{user}:{pwd}@{host}:{port}/{db}"
    if eng=='SQL Server': return f"mssql+pyodbc://{user}:{pwd}@{host}:{port}/{db}?driver=ODBC+Driver+17+for+SQL+Server"
    if eng=='Oracle':     return f"oracle+oracledb://{user}:{pwd}@{host}:{port}/?service_name={db}"
    return None

def make_engine(cfg):
    from sqlalchemy import create_engine
    from sqlalchemy.pool import NullPool
    url=build_url(cfg)
    if not url: raise ValueError(f"{cfg['engine']} is a file type, not a database engine")
    fam=_engine_family(cfg['engine'])
    ca={}
    # TCP keepalives keep idle connections alive and detect drops fast (e.g. after the laptop sleeps / the tunnel blips)
    if fam=='postgres': ca={'connect_timeout':20,'keepalives':1,'keepalives_idle':30,'keepalives_interval':10,'keepalives_count':5}
    elif fam=='mysql':  ca={'connect_timeout':20}
    # NullPool = every connection is closed as soon as it's returned -> no pooled connections pile up
    # (prevents the local server hitting its connection limit and timing out new connects).
    try:
        return create_engine(url, connect_args=ca, poolclass=NullPool) if ca else create_engine(url, poolclass=NullPool)
    except Exception:
        return create_engine(url, poolclass=NullPool)

def is_file_engine(eng): return eng in FILE_ENGINES
def split_obj(name):
    if '.' in name: s,t=name.split('.',1); return s,t
    return None, name
def _full(name):
    s,t=split_obj(name); return f"{s}.{t}" if s else t

def dump_kind(path):
    """pgdmp = pg_dump archive; sql = plain text SQL dump; binary = Oracle datapump/other (unreadable); missing."""
    if not path or not os.path.exists(path): return 'missing'
    try:
        with open(path,'rb') as fh: head=fh.read(512)
    except Exception: return 'missing'
    if head[:5]==b'PGDMP': return 'pgdmp'
    if b'\x00' in head:    return 'binary'
    return 'sql'

def _readable_dump(path):
    """A binary Oracle Data Pump .dmp cannot be parsed directly. If a sibling extracted-DDL .sql exists
    (e.g. master_ddl.sql next to master.dmp), use it so the dump's STRUCTURE is readable here."""
    if not path or dump_kind(path)!='binary': return path
    import glob
    d=os.path.dirname(path) or '.'; stem=os.path.splitext(os.path.basename(path))[0]
    cands=[os.path.join(d, stem+'_ddl.sql'), os.path.join(d, stem+'.sql')]
    cands+=sorted(glob.glob(os.path.join(d,'*_ddl.sql'))) + sorted(glob.glob(os.path.join(d,'*.sql')))
    for c in cands:
        if os.path.exists(c) and dump_kind(c)=='sql': return c
    return path

def list_dump_tables(path):
    path=_readable_dump(path)        # binary Oracle dump -> its companion DDL .sql if present
    k=dump_kind(path); objs=[]
    if k=='pgdmp':   # parse ALL object types from pg_restore -l
        try:
            out=subprocess.run([_pgtool('pg_restore'),'-l',path],capture_output=True,text=True).stdout
            for line in out.splitlines():
                m=re.match(r'^\d+;\s+\d+\s+\d+\s+([A-Z][A-Z ]+?)\s+(.+)$', line)
                if not m: continue
                desc=m.group(1).strip(); rest=m.group(2).strip()
                if desc.endswith('DATA') or desc in ('ACL','DEFAULT','COMMENT','SEQUENCE SET','SEQUENCE OWNED BY','EXTENSION'): continue
                objs.append(f"{desc}: {rest}")
        except Exception: pass
    elif k=='sql':   # parse CREATE statements from text dump
        try:
            txt=open(path, encoding='utf-8', errors='ignore').read()
            pats=[(r'CREATE TABLE\s+(?:IF NOT EXISTS\s+)?([\w\."]+)','TABLE'),
                  (r'CREATE(?:\s+OR\s+REPLACE)?\s+VIEW\s+([\w\."]+)','VIEW'),
                  (r'CREATE(?:\s+OR\s+REPLACE)?\s+FUNCTION\s+([\w\."]+)','FUNCTION'),
                  (r'CREATE(?:\s+OR\s+REPLACE)?\s+PROCEDURE\s+([\w\."]+)','PROCEDURE'),
                  (r'CREATE\s+SEQUENCE\s+(?:IF NOT EXISTS\s+)?([\w\."]+)','SEQUENCE'),
                  (r'CREATE\s+(?:UNIQUE\s+)?INDEX\s+([\w\."]+)','INDEX')]
            for pat,lbl in pats:
                for m in re.finditer(pat, txt, re.I): objs.append(f"{lbl}: "+m.group(1).replace('"',''))
        except Exception: pass
    seen=set(); res=[]
    for o in objs:
        if o not in seen: seen.add(o); res.append(o)
    return res

def list_source_objects(cfg):
    eng=cfg['engine']
    if eng=='CSV File':
        return [os.path.splitext(os.path.basename(cfg['file']))[0]] if cfg.get('file') else []
    if eng=='Excel File':
        import pandas as pd
        return list(pd.ExcelFile(cfg['file']).sheet_names) if cfg.get('file') else []
    if eng=='Dump File':
        return list_dump_tables(cfg['file']) if cfg.get('file') else []
    from sqlalchemy import inspect
    e=make_engine(cfg); insp=inspect(e); out=[]
    try: schemas=insp.get_schema_names()
    except Exception: schemas=[None]
    skip={'pg_catalog','information_schema','pg_toast','sys','mysql','performance_schema'}
    for s in schemas:
        if s and s.lower() in skip: continue
        try:
            for t in insp.get_table_names(schema=s): out.append(f"{s}.{t}" if s else t)
        except Exception: pass
        try:
            for vw in insp.get_view_names(schema=s): out.append(f"{s}.{vw}" if s else vw)
        except Exception: pass
    e.dispose(); return sorted(set(out))

def list_schema_objects(cfg, schema):
    """Tables + views in ONE schema only -> ['schema.table', ...]"""
    from sqlalchemy import inspect
    e=make_engine(cfg); insp=inspect(e); out=[]
    try:
        for t in insp.get_table_names(schema=schema): out.append(f"{schema}.{t}")
        try:
            for vw in insp.get_view_names(schema=schema): out.append(f"{schema}.{vw}")
        except Exception: pass
    finally: e.dispose()
    return sorted(set(out))

def _engine_family(engine):
    e=(engine or '').lower()
    if 'postgre' in e: return 'postgres'
    if 'mysql' in e: return 'mysql'
    if 'sql server' in e or 'mssql' in e: return 'sqlserver'
    if 'oracle' in e: return 'oracle'
    return e

def _dialect_for(engine):
    from sqlalchemy.dialects import postgresql, mysql, mssql, oracle
    fam=_engine_family(engine)
    return {'postgres':postgresql.dialect(),'mysql':mysql.dialect(),
            'sqlserver':mssql.dialect(),'oracle':oracle.dialect()}.get(fam, postgresql.dialect())

def get_code_objects(cfg, schemas=None):
    """Functions / procedures / triggers / packages in the SOURCE db -> [(kind, schema.name), ...]."""
    from sqlalchemy import text
    fam=_engine_family(cfg['engine']); e=make_engine(cfg); out=[]
    try:
        with e.connect() as con:
            if fam in ('postgres','mysql','sqlserver'):
                for r in con.execute(text("SELECT routine_type, routine_schema, routine_name FROM information_schema.routines")):
                    if schemas and r[1] not in schemas: continue
                    out.append((str(r[0] or 'ROUTINE').upper(), f"{r[1]}.{r[2]}"))
                try:
                    for r in con.execute(text("SELECT trigger_schema, trigger_name FROM information_schema.triggers")):
                        if schemas and r[0] not in schemas: continue
                        out.append(('TRIGGER', f"{r[0]}.{r[1]}"))
                except Exception: pass
            elif fam=='oracle':
                q=("SELECT object_type, owner, object_name FROM all_objects "
                   "WHERE object_type IN ('FUNCTION','PROCEDURE','PACKAGE','TRIGGER')")
                for r in con.execute(text(q)):
                    if schemas and r[1] not in schemas: continue
                    out.append((str(r[0]), f"{r[1]}.{r[2]}"))
    except Exception: pass
    finally: e.dispose()
    return sorted(set(out))

def get_columns_any(cfg, name):
    """[{'name','type'(SQLAlchemy type)}, ...] for a DB table/view OR a CSV/Excel file (types inferred from a sample)."""
    if is_file_engine(cfg['engine']):
        from sqlalchemy import types as T
        df=get_preview(cfg, name, 1000); cols=[]
        for c in df.columns:
            dt=str(df[c].dtype)
            if 'int' in dt: t=T.BigInteger()
            elif 'float' in dt: t=T.Float()
            elif 'bool' in dt: t=T.Boolean()
            elif 'datetime' in dt: t=T.DateTime()
            else:
                try: ml=int(df[c].astype(str).str.len().max() or 50)
                except Exception: ml=255
                t=T.String(length=max(ml,1))
            cols.append({'name':str(c),'type':t})
        return cols
    from sqlalchemy import inspect
    schema,tbl=split_obj(name); e=make_engine(cfg)
    try: return inspect(e).get_columns(tbl, schema=schema)
    finally: e.dispose()

def get_object_ddl(cfg, name):
    """Columns + types of a table/view/file as readable text."""
    try: cols=get_columns_any(cfg, name)
    except Exception as ex: return f"-- error reading {name}: {ex}"
    if not cols: return f"-- {name}: no columns found"
    src=cfg['engine']+(' (types inferred from file)' if is_file_engine(cfg['engine']) else '')
    lines=[f"-- {src}:  {name}", "("]
    for c in cols: lines.append(f"    {c['name']:<30} {str(c['type'])}")
    lines.append(");")
    return "\n".join(lines)

def object_typemap_text(src_cfg, name, tgt_engine):
    """Each source column type -> compiled target-engine type, with OK / MANUAL support flag."""
    from sqlalchemy import inspect
    schema,tbl=split_obj(name); tdial=_dialect_for(tgt_engine); e=make_engine(src_cfg)
    try:
        cols=inspect(e).get_columns(tbl, schema=schema)
        if not cols: return f"-- {name}: no columns"
        lines=[f"-- {name}  data types as supported on {tgt_engine}:", "",
               f"{'COLUMN':<26}{'SOURCE TYPE':<22}{'TARGET TYPE':<24}SUPPORT", "-"*88]
        for c in cols:
            st=c['type']
            try: tt=str(st.compile(dialect=tdial)); status='OK (supported)'
            except Exception: tt='(no direct mapping)'; status='MANUAL'
            lines.append(f"{c['name']:<26}{str(st):<22}{tt:<24}{status}")
        return "\n".join(lines)
    except Exception as ex: return f"-- error: {ex}"
    finally: e.dispose()

def validate_types_on_target(src_cfg, name, tgt_cfg, log=None):
    """For each SOURCE column, check whether its type is actually supported on the CONNECTED target DB.
    Postgres targets are verified live (CREATE TEMP TABLE ... then rollback); others use dialect compilation.
    Returns [(col, src_type, tgt_type, status, message), ...]."""
    from sqlalchemy import text
    cols=get_columns_any(src_cfg, name)   # DB table OR file (types inferred)
    tdial=_dialect_for(tgt_cfg['engine']); fam=_engine_family(tgt_cfg['engine'])
    te=make_engine(tgt_cfg); results=[]
    try:
        con=te.connect()
        try:
            for c in cols:
                st=c['type']; src_t=str(st)
                try: tgt_t=str(st.compile(dialect=tdial))
                except Exception:
                    results.append((c['name'],src_t,'(no mapping)','NOT SUPPORTED',
                        f"data type '{src_t}' is NOT supported on {tgt_cfg['engine']}")); continue
                status='SUPPORTED'; msg='ok'
                if fam=='postgres':                      # live verification against the connected DB
                    tr=con.begin()
                    try:
                        con.execute(text(f'CREATE TEMP TABLE _typechk_ (col {tgt_t})')); tr.rollback()
                    except Exception as ex:
                        try: tr.rollback()
                        except Exception: pass
                        status='NOT SUPPORTED'; msg=str(ex).splitlines()[0]
                results.append((c['name'],src_t,tgt_t,status,msg))
        finally: con.close()
    finally: te.dispose()
    return results

def format_typecheck(name, tgt_engine, results):
    lines=[f"-- {name}  data-type support on {tgt_engine}  (live-checked against the connected DB):","",
           f"{'COLUMN':<24}{'SOURCE TYPE':<20}{'TARGET TYPE':<20}STATUS","-"*80]
    bad=[]
    for col,src_t,tgt_t,status,msg in results:
        lines.append(f"{col:<24}{src_t:<20}{tgt_t:<20}{status}")
        if status!='SUPPORTED': bad.append((col,src_t,msg))
    lines.append("")
    if bad:
        lines.append(f">>> {len(bad)} data type(s) NOT supported on {tgt_engine}:")
        for col,src_t,msg in bad: lines.append(f"    - {col}  ({src_t})  :  {msg}")
    else:
        lines.append(f">>> All {len(results)} data type(s) are supported on {tgt_engine}.")
    return "\n".join(lines), bad

def get_code_source(cfg, name):
    """Source code/body of a view / function / procedure."""
    from sqlalchemy import inspect, text
    if is_file_engine(cfg['engine']): return f"-- {name}: file source (no code)"
    schema,obj=split_obj(name); fam=_engine_family(cfg['engine']); e=make_engine(cfg)
    try:
        try:
            if obj in set(inspect(e).get_view_names(schema=schema)):
                vd=inspect(e).get_view_definition(obj, schema=schema)
                if vd: return f"-- VIEW  {cfg['engine']}:  {name}\n\n{vd}"
        except Exception: pass
        with e.connect() as con:
            if fam=='postgres':
                r=con.execute(text("SELECT pg_get_viewdef(c.oid,true) FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace WHERE n.nspname=:s AND c.relname=:o AND c.relkind IN ('v','m')"),{'s':schema or 'public','o':obj}).fetchone()
                if r and r[0]: return f"-- VIEW/MATVIEW  {cfg['engine']}:  {name}\n\n{r[0]}"
                r=con.execute(text("SELECT pg_get_functiondef(p.oid) FROM pg_proc p JOIN pg_namespace n ON n.oid=p.pronamespace WHERE n.nspname=:s AND p.proname=:o LIMIT 1"),{'s':schema or 'public','o':obj}).fetchone()
                if r and r[0]: return f"-- {cfg['engine']}:  {name}\n\n{r[0]}"
            elif fam in ('mysql','sqlserver'):
                r=con.execute(text("SELECT routine_definition FROM information_schema.routines WHERE routine_schema=:s AND routine_name=:o"),{'s':schema,'o':obj}).fetchone()
                if r and r[0]: return f"-- {cfg['engine']}:  {name}\n\n{r[0]}"
            elif fam=='oracle':
                rows=con.execute(text("SELECT text FROM all_source WHERE owner=:s AND name=:o ORDER BY line"),{'s':schema,'o':obj}).fetchall()
                if rows: return f"-- {cfg['engine']}:  {name}\n\n"+"".join(str(x[0]) for x in rows)
        return f"-- {name}: no code body found on {cfg['engine']}.\n-- (It may be a plain TABLE, or that routine/view does not exist here.)"
    except Exception as ex: return f"-- error reading code for {name}: {ex}"
    finally: e.dispose()

def compare_code(src_cfg, tgt_cfg, names, log):
    """Cross-engine compatibility report: can each source column TYPE be expressed on the target,
    and is the source CODE (views/procedures) portable? Returns (DataFrame, summary)."""
    import pandas as pd
    from sqlalchemy import inspect
    same = _engine_family(src_cfg['engine'])==_engine_family(tgt_cfg['engine'])
    tdial=_dialect_for(tgt_cfg['engine'])
    se=make_engine(src_cfg); insp=inspect(se)
    out=[]; ok=0; manual=0
    try:
        for name in names:
            schema,tbl=split_obj(name)
            try: views=set(insp.get_view_names(schema=schema))
            except Exception: views=set()
            is_view = tbl in views
            try: cols=insp.get_columns(tbl, schema=schema)
            except Exception as ex:
                out.append((name,'(reflect failed)',str(ex)[:60],'','ERROR')); continue
            for c in cols:
                st=c['type']; src_t=str(st)
                try:
                    tgt_t=str(st.compile(dialect=tdial)); status='OK'; ok+=1
                except Exception:
                    tgt_t='-- no direct mapping --'; status='MANUAL'; manual+=1
                out.append((name, c['name'], src_t, tgt_t, status))
            if is_view:
                if same: out.append((name,'<VIEW body>','SQL','compatible (same engine)','OK')); ok+=1
                else: out.append((name,'<VIEW body>','SQL (source dialect)','needs manual rewrite','MANUAL')); manual+=1
    finally: se.dispose()
    # ---- CODE objects: functions / procedures / triggers / packages ----
    schemas_involved={split_obj(n)[0] for n in names if split_obj(n)[0]}
    try: code=get_code_objects(src_cfg, schemas_involved or None)
    except Exception as ex: code=[]; log(f"(code object scan: {ex})")
    for kind,nm in code:
        if same: out.append((nm,f'<{kind}>',kind,'compatible (same engine)','OK')); ok+=1
        else: out.append((nm,f'<{kind}>',f'{kind} (source code)','MANUAL rewrite needed','MANUAL')); manual+=1
    df=pd.DataFrame(out, columns=['Object','Column','Source Type','-> Target Type','Status'])
    if same:
        summary=f"COMPARE CODE: SAME engine family ({src_cfg['engine']}). All {ok} types + {len(code)} code object(s) are fully compatible."
    else:
        summary=(f"COMPARE CODE ({src_cfg['engine']} -> {tgt_cfg['engine']}): {ok} item(s) map cleanly, "
                 f"{manual} need MANUAL conversion. Found {len(code)} code object(s) (procedures/functions/triggers/packages) "
                 f"- procedural CODE in PL/SQL / T-SQL / PL-pgSQL is engine-specific and is NOT auto-translated; "
                 f"use ora2pg / pgloader or rewrite by hand.")
    return df, summary

def get_target_columns(cfg, name):
    if is_file_engine(cfg['engine']): return []
    from sqlalchemy import inspect
    schema,tbl=split_obj(name); e=make_engine(cfg)
    try:
        insp=inspect(e)
        if insp.has_table(tbl, schema=schema):
            return [c['name'] for c in insp.get_columns(tbl, schema=schema)]
        return []
    except Exception:
        return []
    finally:
        e.dispose()

def _dump_objname(entry):
    """Strip the 'KIND: ' label and return a 'schema.table' name.
    Plain .sql:  'TABLE: master.tbl_x'          -> 'master.tbl_x'
    PGDMP -l  :  'TABLE: master tbl_x postgres'  -> 'master.tbl_x'  (space-separated: schema name owner)."""
    rest = entry.split(': ',1)[1].strip() if ': ' in entry else entry.strip()
    if '.' in rest and ' ' not in rest: return rest          # already schema.table (plain sql)
    toks = rest.split()
    if len(toks) >= 2 and toks[0] != '-': return f"{toks[0]}.{toks[1]}"   # pgdmp: schema name owner
    if len(toks) == 1: return toks[0]
    return rest

_DUMP_DDL_CACHE={}
def _dump_ddl_text(path, tbl=None):
    """DDL text for a dump. PGDMP archive -> pg_restore --schema-only (per-table if given); else read the .sql."""
    k=dump_kind(path)
    if k=='pgdmp':
        key=(path, tbl)
        if key in _DUMP_DDL_CACHE: return _DUMP_DDL_CACHE[key]
        # pg_restore must write with -f <file>; piping to stdout yields nothing on Windows.
        import tempfile
        fd,tmp=tempfile.mkstemp(suffix='.sql'); os.close(fd)
        cmd=[_pgtool('pg_restore'),'--schema-only']
        if tbl: cmd += ['-t', tbl]
        cmd += ['-f', tmp, path]
        txt=''
        try:
            subprocess.run(cmd, capture_output=True, text=True, errors='ignore')
            txt=open(tmp, encoding='utf-8', errors='ignore').read()
        except Exception: txt=''
        finally:
            try: os.remove(tmp)
            except Exception: pass
        _DUMP_DDL_CACHE[key]=txt; return txt
    p2=_readable_dump(path)          # binary Oracle dump -> companion DDL .sql
    try: return open(p2, encoding='utf-8', errors='ignore').read()
    except Exception: return ''

def dump_table_columns(path, qualified):
    """Parse the column names of a table from a dump (plain .sql text OR a PGDMP archive via pg_restore)."""
    if '.' in qualified: sch,tbl=qualified.split('.',1)
    else: sch,tbl=None,qualified
    txt=_dump_ddl_text(path, tbl)
    if not txt: return []
    namepat=''
    if sch: namepat += r'(?:"%s"|%s)\s*\.\s*' % (re.escape(sch), re.escape(sch))
    namepat += r'(?:"%s"|%s)' % (re.escape(tbl), re.escape(tbl))
    m=re.search(r'CREATE\s+TABLE\s+'+namepat, txt, re.I)
    if not m: return []
    i=txt.find('(', m.end())
    if i<0: return []
    depth=0; end=i
    for j in range(i, len(txt)):
        if txt[j]=='(': depth+=1
        elif txt[j]==')':
            depth-=1
            if depth==0: end=j; break
    block=txt[i+1:end]
    # split top-level commas
    parts=[]; depth=0; cur=''
    for ch in block:
        if ch=='(': depth+=1; cur+=ch
        elif ch==')': depth-=1; cur+=ch
        elif ch==',' and depth==0: parts.append(cur); cur=''
        else: cur+=ch
    if cur.strip(): parts.append(cur)
    names=[]
    for p in parts:
        s=p.strip()
        if not s: continue
        if s.upper().startswith(('CONSTRAINT','PRIMARY','UNIQUE','FOREIGN','CHECK','SUPPLEMENTAL')): continue
        mm=re.match(r'"([^"]+)"', s) or re.match(r'([A-Za-z0-9_$#]+)', s)
        if mm: names.append(mm.group(1))
    return names

def get_db_schemas(cfg):
    if is_file_engine(cfg['engine']): return []
    from sqlalchemy import inspect
    e=make_engine(cfg)
    try:
        skip={'pg_catalog','information_schema','pg_toast','sys','mysql','performance_schema'}
        return sorted([s for s in inspect(e).get_schema_names() if s and s.lower() not in skip])
    except Exception: return []
    finally: e.dispose()

def list_databases(cfg):
    """All databases on the server (connects to the maintenance DB)."""
    if is_file_engine(cfg['engine']): return []
    fam=_engine_family(cfg['engine']); from sqlalchemy import text
    if fam=='oracle': return [cfg.get('db','')]   # Oracle: one db per instance
    maint=dict(cfg)
    maint['db']={'postgres':'postgres','sqlserver':'master','mysql':'information_schema'}.get(fam, cfg.get('db'))
    out=[]
    try:
        e=make_engine(maint)
        with e.connect() as c:
            if fam=='postgres':
                out=[r[0] for r in c.execute(text("SELECT datname FROM pg_database WHERE datistemplate=false ORDER BY datname"))]
            elif fam=='mysql':
                out=[r[0] for r in c.execute(text("SHOW DATABASES"))]
            elif fam=='sqlserver':
                out=[r[0] for r in c.execute(text("SELECT name FROM sys.databases ORDER BY name"))]
        e.dispose()
    except Exception: pass
    return out

def get_count(cfg, name):
    eng=cfg['engine']
    import pandas as pd
    if eng=='CSV File':   return len(pd.read_csv(cfg['file']))
    if eng=='Excel File': return len(pd.read_excel(cfg['file'], sheet_name=name))
    if eng=='Dump File':  return None
    from sqlalchemy import text
    e=make_engine(cfg)
    try:
        with e.connect() as c: return c.execute(text(f"SELECT count(*) FROM {_full(name)}")).scalar()
    finally: e.dispose()

def get_preview(cfg, name, n=PREVIEW_ROWS):
    import pandas as pd
    eng=cfg['engine']
    if eng=='CSV File':   return pd.read_csv(cfg['file'], nrows=n)
    if eng=='Excel File': return pd.read_excel(cfg['file'], sheet_name=name, nrows=n)
    if eng=='Dump File':  return None
    full=_full(name)
    if eng in ('PostgreSQL','MySQL'): q=f"SELECT * FROM {full} LIMIT {n}"
    elif eng=='SQL Server':           q=f"SELECT TOP {n} * FROM {full}"
    elif eng=='Oracle':               q=f"SELECT * FROM {full} FETCH FIRST {n} ROWS ONLY"
    else:                             q=f"SELECT * FROM {full}"
    e=make_engine(cfg)
    try: return pd.read_sql(q, e)
    finally: e.dispose()

def read_source_table(cfg, name):
    import pandas as pd
    eng=cfg['engine']
    if eng=='CSV File':   return pd.read_csv(cfg['file'])
    if eng=='Excel File': return pd.read_excel(cfg['file'], sheet_name=name)
    if eng=='Dump File':  raise ValueError("Dump File cannot be read directly for DATA migration - restore it to a DB first.")
    e=make_engine(cfg)
    try: return pd.read_sql(f"SELECT * FROM {_full(name)}", e)
    finally: e.dispose()

def write_target_table(cfg, name, df, mode, log):
    eng=cfg['engine']
    if eng=='CSV File':
        out=cfg['file'] if cfg['file'].lower().endswith('.csv') else os.path.join(cfg['file'], f"{name}.csv")
        df.to_csv(out, index=False); log(f"  wrote {len(df)} rows -> {out}"); return
    if eng=='Excel File':
        out=cfg['file'] if cfg['file'].lower().endswith(('.xlsx','.xls')) else os.path.join(cfg['file'], f"{name}.xlsx")
        df.to_excel(out, index=False, sheet_name=str(name)[:31]); log(f"  wrote {len(df)} rows -> {out}"); return
    if eng=='Dump File': raise ValueError("Dump File is a source only - pick a DB or CSV/Excel as target.")
    schema,tbl=split_obj(name); e=make_engine(cfg)
    try:
        df.to_sql(tbl, e, schema=schema, if_exists=mode, index=False, chunksize=1000, method='multi')
        log(f"  wrote {len(df)} rows -> {name}")
    finally: e.dispose()

def _recreate_view(se, te, src_cfg, tgt_cfg, schema, view, tgt_schema, log):
    """Best-effort: read a view's definition from source and (re)create it on target. Same-engine only."""
    from sqlalchemy import text, inspect
    sf=_engine_family(src_cfg['engine']); tf=_engine_family(tgt_cfg['engine'])
    body=None
    try:
        if sf=='postgres':
            with se.connect() as c:
                r=c.execute(text("SELECT pg_get_viewdef((:s || '.' || :v)::regclass, true)"),{'s':schema,'v':view}).fetchone()
                if r: body=r[0]
        else:
            body=inspect(se).get_view_definition(view, schema=schema)
    except Exception as ex:
        log(f"  view {schema}.{view}: cannot read definition ({ex})"); return False
    if not body:
        log(f"  view {schema}.{view}: no definition found - create it manually."); return False
    if sf!=tf:
        log(f"  view {schema}.{view}: NOT created (cross-engine {src_cfg['engine']}->{tgt_cfg['engine']} view SQL needs manual rewrite)."); return False
    qn=f'"{tgt_schema}"."{view}"' if tgt_schema else f'"{view}"'
    try:
        with te.begin() as c: c.execute(text(f'CREATE OR REPLACE VIEW {qn} AS {body}'))
        log(f"  created/ensured view {(tgt_schema+'.' if tgt_schema else '')}{view}"); return True
    except Exception as ex:
        log(f"  ERROR creating view {view}: {ex}"); return False

def migrate_objects(src_cfg, tgt_cfg, names, target_schema, log, cancel=None):
    names=list(dict.fromkeys(names))     # dedupe - never process the same object twice
    if src_cfg['engine']=='Dump File':
        restore_dump(src_cfg['file'], tgt_cfg, 'objects', log); return
    from sqlalchemy import MetaData, text
    # CSV / Excel source -> create table STRUCTURE on the DB target (columns inferred from the file)
    if is_file_engine(src_cfg['engine']):
        if is_file_engine(tgt_cfg['engine']): log("Both source and target are files - nothing to create."); return
        te=make_engine(tgt_cfg)
        try:
            if target_schema:
                with te.begin() as c: c.execute(text(f'CREATE SCHEMA IF NOT EXISTS "{target_schema}"'))
            for n in names:
                try:
                    df=get_preview(src_cfg, n, 1000)            # sample to infer column types
                    df.head(0).to_sql(n, te, schema=target_schema, if_exists='replace', index=False)
                    log(f"  created table {(target_schema+'.' if target_schema else '')}{n} ({len(df.columns)} columns, structure only)")
                except Exception as ex: log(f"  ERROR creating {n}: {ex}")
            log("OBJECT (structure) migration from file done. Use Migrate DATA to load the rows.")
        finally: te.dispose()
        return
    if is_file_engine(tgt_cfg['engine']):
        log("OBJECT migration needs a DB target (file targets only receive DATA)."); return
    se=make_engine(src_cfg); te=make_engine(tgt_cfg)
    try:
        from sqlalchemy import inspect as _inspect, Table
        sinsp=_inspect(se)
        by={}
        for n in names: s,t=split_obj(n); by.setdefault(s,[]).append(t)
        def tgt_schema_of(s): return target_schema or s
        # which objects are views (per source schema)?
        views_by={}
        for s in by:
            try: views_by[s]=set(sinsp.get_view_names(schema=s))
            except Exception: views_by[s]=set()
        # create ALL needed target schemas first
        for sc_ in ({target_schema} if target_schema else {s for s in by if s}):
            if not sc_: continue
            try:
                with te.begin() as c: c.execute(text(f'CREATE SCHEMA IF NOT EXISTS "{sc_}"'))
            except Exception as ex: log(f"  (schema {sc_}: {ex})")
        # ---- BATCH reflect: one reflect() per schema (fast) instead of one round-trip per table ----
        md=MetaData(); reflected=[]
        for s,objs in by.items():
            tabs=[x for x in objs if x not in views_by.get(s,set())]
            if not tabs: continue
            before=set(md.tables.keys())
            try:
                md.reflect(bind=se, schema=s, only=tabs)
                for k in (set(md.tables.keys())-before):
                    tb=md.tables[k]; reflected.append((tb.schema, tb.name))
            except Exception as ex:
                log(f"  batch reflect {s or 'default'} -> per-table ({str(ex).splitlines()[0]})")
                for t in tabs:
                    try: Table(t, md, autoload_with=se, schema=s); reflected.append((s,t))
                    except Exception as ex2: log(f"  skip table {s}.{t}: {str(ex2).splitlines()[0]}")
        # remap schema if requested
        if target_schema:
            cmd=MetaData()
            for tbl in list(md.tables.values()): tbl.to_metadata(cmd, schema=target_schema)
        else:
            cmd=md
        made_tbl=0; made_vw=0; skip_exist=0
        # ---- BATCH existing-check: one get_table_names per TARGET schema (not per table) ----
        tgt_schemas={tgt_schema_of(s) for (s,t) in reflected}
        tinsp=_inspect(te); have={}
        for ts in tgt_schemas:
            try: have[ts]=set(tinsp.get_table_names(schema=ts))|set(tinsp.get_view_names(schema=ts))
            except Exception: have[ts]=set()
        existing_target=set((tbl.schema, tbl.name) for tbl in cmd.tables.values() if tbl.name in have.get(tbl.schema,set()))
        for (esc,en) in sorted(existing_target):
            log(f"  object name already exists: {esc}.{en} (table - skipped)")
        # ---- create ONLY the NEW tables, dependency-ordered, no per-table checkfirst query ----
        try: order=list(cmd.sorted_tables)
        except Exception: order=list(cmd.tables.values())
        for tbl in order:
            if cancel and cancel(): log("** migration cancelled by user **"); break
            if (tbl.schema, tbl.name) in existing_target: continue
            qn=f"{tbl.schema+'.' if tbl.schema else ''}{tbl.name}"
            log(f"creating: {qn}")
            try: tbl.create(bind=te, checkfirst=False)
            except Exception as ex2: log(f"  ERROR creating {qn}: {str(ex2).splitlines()[0]}")
        # ---- BATCH verify: one get_table_names per target schema (fresh inspector) ----
        tinsp2=_inspect(te); now={}
        for ts in tgt_schemas:
            try: now[ts]=set(tinsp2.get_table_names(schema=ts))
            except Exception: now[ts]=set()
        for tbl in order:
            if (tbl.schema, tbl.name) in existing_target: skip_exist+=1; continue
            if tbl.name in now.get(tbl.schema,set()): made_tbl+=1; log(f"  created table {tbl.schema}.{tbl.name}")
            else: log(f"  NOT created: {tbl.schema}.{tbl.name} (see errors above)")
        # views: skip if present, else recreate from source definition (same-engine)
        for s,objs in by.items():
            if cancel and cancel(): break
            ts=tgt_schema_of(s)
            try: tviews=set(_inspect(te).get_view_names(schema=ts))
            except Exception: tviews=set()
            for v in [x for x in objs if x in views_by.get(s,set())]:
                if v in tviews:
                    log(f"  object name already exists: {ts}.{v} (view - skipped)"); skip_exist+=1; continue
                if _recreate_view(se, te, src_cfg, tgt_cfg, s, v, ts, log): made_vw+=1
        msg=f"OBJECT migration done: {made_tbl} table(s) created, {made_vw} view(s) created"
        if skip_exist: msg+=f", {skip_exist} object(s) ALREADY EXISTED (skipped)"
        msg+=". (functions/procedures/triggers are engine-specific - not auto-translated.)"
        log(msg)
    finally: se.dispose(); te.dispose()

def _pg_table_columns(cfg, qualified):
    """[(name, full_type, notnull(bool), default_expr_or_None), ...] for a PostgreSQL table 'schema.table'."""
    from sqlalchemy import text
    sch,tbl=split_obj(qualified); sch=sch or 'public'
    e=make_engine(cfg); out=[]
    try:
        with e.connect() as c:
            q=text("SELECT a.attname, format_type(a.atttypid,a.atttypmod), a.attnotnull, "
                   "pg_get_expr(d.adbin,d.adrelid) "
                   "FROM pg_attribute a JOIN pg_class c ON c.oid=a.attrelid "
                   "JOIN pg_namespace n ON n.oid=c.relnamespace "
                   "LEFT JOIN pg_attrdef d ON d.adrelid=a.attrelid AND d.adnum=a.attnum "
                   "WHERE n.nspname=:s AND c.relname=:t AND a.attnum>0 AND NOT a.attisdropped "
                   "ORDER BY a.attnum")
            for r in c.execute(q, {'s':sch,'t':tbl}):
                out.append((r[0], r[1], bool(r[2]), r[3]))
    finally: e.dispose()
    return out

def create_database(tgt_cfg, dbname, log):
    """CREATE a database named dbname on the target server (via its maintenance DB). Returns True if present/created."""
    fam=_engine_family(tgt_cfg['engine'])
    from sqlalchemy import text
    if fam=='oracle':
        log("Oracle: a 'database' is the whole instance - create a USER/SCHEMA instead (use Map Schema). Skipping CREATE DATABASE."); return True
    maint=dict(tgt_cfg)
    maint['db']={'postgres':'postgres','sqlserver':'master','mysql':'information_schema'}.get(fam, tgt_cfg.get('db'))
    try: e=make_engine(maint)
    except Exception as ex: log(f"connect to target server: {ex}"); return False
    try:
        with e.connect() as c0:
            c=c0.execution_options(isolation_level='AUTOCOMMIT')
            if fam=='postgres':
                if c.execute(text("SELECT 1 FROM pg_database WHERE datname=:n"),{'n':dbname}).fetchone():
                    log(f"database '{dbname}' already exists on target - using it."); return True
                c.execute(text(f'CREATE DATABASE "{dbname}"')); log(f"created database '{dbname}' on target.")
            elif fam=='mysql':
                c.execute(text(f'CREATE DATABASE IF NOT EXISTS `{dbname}`')); log(f"ensured database '{dbname}' on target.")
            elif fam=='sqlserver':
                if c.execute(text("SELECT 1 FROM sys.databases WHERE name=:n"),{'n':dbname}).fetchone():
                    log(f"database '{dbname}' already exists - using it.")
                else: c.execute(text(f'CREATE DATABASE [{dbname}]')); log(f"created database '{dbname}' on target.")
            return True
    except Exception as ex:
        log(f"create database '{dbname}': {ex}"); return False
    finally: e.dispose()

def _pg_count(cfg, table):
    from sqlalchemy import text
    e=make_engine(cfg)
    try:
        with e.connect() as c: return c.execute(text(f"SELECT count(*) FROM {table}")).scalar()
    except Exception: return None
    finally: e.dispose()

def _data_units(cfg):
    """Tables to copy as data units: base tables + partitioned PARENTS (partition children get their
    rows through the parent COPY, so we skip them; views excluded)."""
    from sqlalchemy import text
    e=make_engine(cfg); out=[]
    try:
        with e.connect() as c:
            for r in c.execute(text("SELECT n.nspname||'.'||c.relname FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace WHERE c.relkind IN ('r','p') AND NOT c.relispartition AND n.nspname NOT IN ('pg_catalog','information_schema','pg_toast') AND n.nspname NOT LIKE 'pg_temp%' AND n.nspname NOT LIKE 'pg_toast%' ORDER BY 1")):
                out.append(r[0])
    finally: e.dispose()
    return out

def _copy_one_table_fkoff(src_cfg, tgt_cfg, table, log):
    """COPY one table src->tgt in a SINGLE transaction with FK/triggers disabled. If the machine dies
    mid-COPY the transaction is never committed -> the target table stays EMPTY (so resume is safe)."""
    import psycopg2
    sconn=psycopg2.connect(host=_norm_host(src_cfg['host']),port=int(src_cfg['port']),user=src_cfg['user'],
                           password=src_cfg.get('pwd',''),dbname=src_cfg['db'],connect_timeout=30)
    tconn=psycopg2.connect(host=_norm_host(tgt_cfg['host']),port=int(tgt_cfg['port']),user=tgt_cfg['user'],
                           password=tgt_cfg.get('pwd',''),dbname=tgt_cfg['db'],connect_timeout=30)
    try:
        tcur=tconn.cursor()
        try: tcur.execute("SET session_replication_role = replica")   # disable FK/triggers during bulk load
        except Exception: pass
        rfd,wfd=os.pipe(); rf=os.fdopen(rfd,'rb',buffering=1<<20); wf=os.fdopen(wfd,'wb',buffering=1<<20); err={}
        def _rd():
            # 'COPY (SELECT * FROM t)' works for PARTITIONED parents too ('COPY t TO STDOUT' does NOT)
            try: sconn.cursor().copy_expert(f'COPY (SELECT * FROM {table}) TO STDOUT', wf)
            except Exception as e: err['e']=e
            finally:
                try: wf.close()
                except Exception: pass
        th=threading.Thread(target=_rd, daemon=True); th.start()
        tcur.copy_expert(f'COPY {table} FROM STDIN', rf); th.join()
        try: rf.close()
        except Exception: pass
        if err.get('e'): raise err['e']
        tconn.commit()
    finally:
        try: sconn.close()
        except Exception: pass
        try: tconn.close()
        except Exception: pass

def _all_obj_count(cfg):
    """Count ALL migratable objects (tables + partitioned parents + views + sequences + functions/procedures),
    so 'missing objects' after a resume includes non-table objects too. Returns -1 on error."""
    from sqlalchemy import text
    e=make_engine(cfg)
    try:
        with e.connect() as c:
            rel=c.execute(text("SELECT count(*) FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace WHERE c.relkind IN ('r','p','v','S') AND NOT c.relispartition AND n.nspname NOT IN ('pg_catalog','information_schema','pg_toast') AND n.nspname NOT LIKE 'pg_temp%' AND n.nspname NOT LIKE 'pg_toast%'")).scalar() or 0
            fn=c.execute(text("SELECT count(*) FROM pg_proc p JOIN pg_namespace n ON n.oid=p.pronamespace WHERE n.nspname NOT IN ('pg_catalog','information_schema') AND n.nspname NOT LIKE 'pg_temp%'")).scalar() or 0
            return int(rel)+int(fn)
    except Exception: return -1
    finally: e.dispose()

def migrate_database_resume(src_cfg, tgt_cfg, target_db, with_data, log, cancel=None, progress=None, proc_holder=None):
    """Resume-safe PostgreSQL->PostgreSQL migration. Creates any missing objects (tables, views, sequences,
    functions...), then COPIES only the tables that are still EMPTY on the target (already-loaded tables are
    skipped), so an interrupted migration can continue from where it stopped instead of starting over."""
    if _engine_family(src_cfg['engine'])!='postgres' or _engine_family(tgt_cfg['engine'])!='postgres':
        log("Resume supports PostgreSQL -> PostgreSQL migrations."); return False
    nsrc=dict(src_cfg); ntgt=dict(tgt_cfg); ntgt['db']=target_db
    if not create_database(tgt_cfg, target_db, log): return False
    try: src_units=_data_units(nsrc)
    except Exception as ex: log(f"cannot read source tables: {ex}"); return False
    # 1) SCHEMA: (re)create any MISSING object - counts ALL object types (views/sequences/functions), not just
    #    tables - so 'Start Migration' after a resume finishes off any non-table objects that were missing.
    src_objs=_all_obj_count(nsrc); tgt_objs=_all_obj_count(ntgt)
    need_schema = (src_objs<0 or tgt_objs<0 or tgt_objs < src_objs
                   or len(set(_data_units(ntgt))) < len(src_units))
    if need_schema:
        log(f"Target has {tgt_objs}/{src_objs} object(s) (tables+views+sequences+functions) - restoring MISSING objects (already-existing are skipped) ...")
        pg_dump_restore(nsrc, ntgt, target_db, log, cancel=cancel, with_data=False, proc_holder=proc_holder)
        log("Object (schema) pass complete.")
    else:
        log(f"All {tgt_objs} objects already present on target - skipping object creation.")
    if not with_data:
        log("=== objects-only migration finished ==="); return True
    # 2) DATA: copy only the tables that are still empty on the target
    total=len(src_units); copied=0; skipped=0; empty=0; failed=0
    log(f"Resuming DATA copy - {total} table(s) to check ...")
    for i,t in enumerate(src_units, 1):
        if cancel and cancel(): log("=== resume CANCELLED ==="); return False
        if progress: progress(i, total, t)
        try:
            if (_pg_count(ntgt, t) or 0) > 0:
                skipped+=1; continue                       # already loaded (committed earlier) -> skip
            src_n=_pg_count(nsrc, t) or 0
            if src_n==0: empty+=1; continue                # nothing to copy
            log(f"  copying {t} ({src_n} rows) ...")
            _copy_one_table_fkoff(nsrc, ntgt, t, log); copied+=1
        except Exception as ex:
            failed+=1
            log(f"  ERROR on {t}: {str(ex).splitlines()[0]}")
    if failed:
        log(f"=== RESUME INCOMPLETE: {failed} table(s) FAILED to copy "
            f"({copied} copied now, {skipped} already had data, {empty} empty in source). "
            f"Click 'Start Migration' to retry the failed table(s). ===")
        return False        # keep the resume record so the user can retry
    if copied==0:
        log(f"=== NOTHING LEFT TO MIGRATE - the migration is already COMPLETE. ===")
        log(f"    All {len(src_units)} table(s) accounted for: {skipped} already have data on target, "
            f"{empty} are empty in the SOURCE (so there is no data to copy). All objects are present.")
    else:
        log(f"=== MIGRATED the missing data: {copied} table(s) copied now. "
            f"({skipped} already had data, {empty} empty in source.) Migration is now complete. ===")
    return True

def migrate_database(src_cfg, tgt_cfg, with_data, log, cancel=None, target_db=None,
                     schemas=None, objects=None, dst_schema=None, proc_holder=None):
    """Create the destination database on the target (if missing), then migrate objects (and optionally data).
    The SOURCE may be a database OR a file (CSV / Excel / Dump).
    schemas: limit to these source schemas (None = all). objects: exact ['schema.name', ...] to migrate
    (None = whole schema/db). dst_schema: create objects under this schema on the target (None = same as source)."""
    if is_file_engine(tgt_cfg['engine']):
        log("The TARGET must be a database."); return False
    src_is_file=is_file_engine(src_cfg['engine'])
    # dumps that CANNOT be replayed on PostgreSQL -> abort clearly (don't pretend success)
    if src_cfg['engine']=='Dump File':
        f=src_cfg.get('file',''); k=dump_kind(f)
        if k=='binary':
            log("This is a BINARY Oracle Data Pump .dmp - it CANNOT be migrated directly to PostgreSQL (only Oracle impdp reads it).")
            log("-> Use  Database -> 'Import Oracle .dmp (impdp)'  to load it INTO Oracle, then set SOURCE engine = Oracle and migrate.")
            log("=== DATABASE migration ABORTED (binary dump not loadable into PostgreSQL) ==="); return False
        if k=='sql' and is_oracle_sql(f):
            log("This .sql is ORACLE DDL - it cannot be replayed on PostgreSQL (Oracle SQL != PostgreSQL SQL).")
            log("-> Import the .dmp into Oracle (Database -> Import Oracle .dmp), then SOURCE engine = Oracle and migrate; or use ora2pg.")
            log("=== DATABASE migration ABORTED (Oracle DDL) ==="); return False
    tdb=target_db or src_cfg.get('db') or 'migrated_db'
    if not tdb: log("No destination database name."); return False
    scoped=bool(objects) or bool(dst_schema)         # single object OR schema-rename can't use whole-DB pg_dump
    # ---- PostgreSQL -> PostgreSQL: use pg_dump/pg_restore for a COMPLETE copy (EVERY object type + data) ----
    if (not src_is_file) and _engine_family(src_cfg['engine'])=='postgres' and _engine_family(tgt_cfg['engine'])=='postgres' and not scoped:
        scope_txt=(f"schema '{schemas[0]}'" if schemas else "FULL DATABASE")
        log(f"=== {scope_txt} COPY (pg_dump/pg_restore): '{src_cfg['db']}' -> '{tdb}'  (data={'yes' if with_data else 'no'}) ===")
        ok=pg_dump_restore(src_cfg, tgt_cfg, tdb, log, cancel=cancel, with_data=with_data, schemas=schemas, proc_holder=proc_holder)
        log("=== DATABASE migration finished ===" if ok else "=== DATABASE migration had errors (see log) ===")
        return ok
    srclabel=(os.path.basename(src_cfg.get('file','')) or 'file') if src_is_file else src_cfg.get('db')
    log(f"=== DATABASE migration: '{srclabel}' -> '{tdb}'   {src_cfg['engine']} -> {tgt_cfg['engine']}  (data={'yes' if with_data else 'no'}) ===")
    if not create_database(tgt_cfg, tdb, log):
        log("Aborting: could not create/find the destination database."); return False
    ntgt=dict(tgt_cfg); ntgt['db']=tdb               # point target at the destination database
    if objects:
        objs=list(objects)
    else:
        objs=list_source_objects(src_cfg)
        if schemas:
            keep=set(schemas)
            objs=[o for o in objs if (split_obj(o)[0] in keep) or (not src_is_file and '.' not in o)]
    log(f"{len(objs)} object(s) from source. Creating objects on target '{tdb}'{(' schema '+dst_schema) if dst_schema else ''}...")
    migrate_objects(src_cfg, ntgt, objs, dst_schema, log, cancel=cancel)
    if cancel and cancel(): log("=== DATABASE migration CANCELLED ==="); return False
    if with_data:
        if src_is_file:
            tables=objs
        else:
            from sqlalchemy import inspect
            se=make_engine(src_cfg)
            try:
                insp=inspect(se); vbys={}
                for o in objs:
                    s,_=split_obj(o)
                    if s not in vbys:
                        try: vbys[s]=set(insp.get_view_names(schema=s))
                        except Exception: vbys[s]=set()
                tables=[o for o in objs if split_obj(o)[1] not in vbys.get(split_obj(o)[0], set())]
            finally: se.dispose()
        log(f"Migrating DATA for {len(tables)} table(s){'' if src_is_file else ' (views skipped)'}"
            f"{(' -> schema '+dst_schema) if dst_schema else ''}...")
        if dst_schema and not src_is_file:
            for t in tables:                       # read from source name, write to dst_schema.<name>
                if cancel and cancel(): break
                tgt_name=f"{dst_schema}.{split_obj(t)[1]}"
                migrate_one_mapped(src_cfg, ntgt, t, tgt_name, 'append', None, log)
        else:
            migrate_data(src_cfg, ntgt, tables, 'append', log, cancel=cancel)
    if cancel and cancel(): log("=== DATABASE migration CANCELLED ==="); return False
    log("=== DATABASE migration finished ===")
    return True

def oracle_impdp(dmp_file, ora, log, cancel=None, mode='full'):
    """Drive Oracle impdp to load a BINARY Oracle Data Pump .dmp into Oracle (the only way to read it).
    ora = dict(host,port,db=service,user,pwd). mode: 'full' (import data+objects) or 'sqlfile' (extract DDL only)."""
    import shutil, subprocess
    from shutil import which
    impdp = which('impdp')
    if not impdp:
        for c in [r"C:\app\user\product\21c\dbhomeXE\bin\impdp.exe"]:
            if os.path.exists(c): impdp=c; break
    if not impdp or not os.path.exists(impdp):
        log("impdp.exe not found - install the Oracle client / Oracle XE."); return False
    if not dmp_file or not os.path.exists(dmp_file):
        log("Dump file not found."); return False
    host=ora.get('host') or 'localhost'; port=str(ora.get('port') or '1521')
    svc=ora.get('db') or 'XEPDB1'; user=ora.get('user') or 'system'; pwd=ora.get('pwd') or ''
    try:
        import oracledb
        con=oracledb.connect(user=user, password=pwd, dsn=f"{host}:{port}/{svc}")
        cur=con.cursor(); cur.execute("SELECT directory_path FROM all_directories WHERE directory_name='DATA_PUMP_DIR'")
        row=cur.fetchone(); con.close()
        dpdir=(row[0] if row else '').replace('/','\\').rstrip('\\')
    except Exception as ex:
        log(f"connect Oracle {user}@{host}:{port}/{svc}: {str(ex)[:200]}"); return False
    if not dpdir: log("DATA_PUMP_DIR not found in Oracle."); return False
    base=os.path.basename(dmp_file); dest=os.path.join(dpdir, base)
    try:
        if (not os.path.exists(dest)) or (os.path.getsize(dest)!=os.path.getsize(dmp_file)):
            log(f"copying {base} into Oracle DATA_PUMP_DIR ({dpdir}) ... ({round(os.path.getsize(dmp_file)/1e9,2)} GB - may take a while)")
            shutil.copy2(dmp_file, dest)
        else:
            log("dump already present in DATA_PUMP_DIR (skip copy).")
    except Exception as ex:
        log(f"could not copy dump into {dpdir}: {ex}"); return False
    stem=os.path.splitext(base)[0]; conn=f"{user}/{pwd}@{host}:{port}/{svc}"
    if mode=='sqlfile':
        cmd=[impdp, conn, "directory=DATA_PUMP_DIR", f"dumpfile={base}", f"sqlfile={stem}_ddl.sql", "full=Y"]
        log("Extracting DDL only (sqlfile) - no data, validates the dump...")
    else:
        cmd=[impdp, conn, "directory=DATA_PUMP_DIR", f"dumpfile={base}", f"logfile={stem}_impdp.log", "full=Y"]
        log("Importing FULL dump (objects + data) into Oracle...")
    log("impdp "+" ".join([f"{user}/***@{host}:{port}/{svc}"]+cmd[2:]))
    try:
        p=subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, bufsize=1)
        for line in p.stdout:
            log(line.rstrip())
            if cancel and cancel():
                try: p.terminate()
                except Exception: pass
                log("** impdp cancelled **"); return False
        rc=p.wait(); log(f"impdp finished (exit code {rc}).")
        if rc!=0:
            log("If you saw ORA-39405 (TSTZ version): the dump needs a newer Oracle timezone file than this Oracle has. "
                "Fix: use Oracle 23ai Free (newer TZ files), apply the DSTv40 patch, or re-run with EXCLUDE for the timestamp-with-timezone tables.")
        return rc==0
    except Exception as ex:
        log(f"impdp run error: {ex}"); return False

def _pg_copy_table(src_cfg, tgt_cfg, name, mode, log):
    """FAST PostgreSQL->PostgreSQL data copy: server COPY streamed through an OS pipe (constant memory,
    no pandas). Text COPY format is lossless (NULLs via \\N) as long as the target table structure matches."""
    import psycopg2, threading
    s,t=split_obj(name); qn=(f'"{s}".' if s else '')+f'"{t}"'
    def _conn(c): return psycopg2.connect(host=_norm_host(c['host']),port=c['port'],dbname=c['db'],user=c['user'],password=c['pwd'])
    sconn=_conn(src_cfg); tconn=_conn(tgt_cfg)
    try:
        tcur=tconn.cursor()
        if mode=='replace':
            try: tcur.execute(f'TRUNCATE TABLE {qn}'); tconn.commit()
            except Exception: tconn.rollback()
        rfd,wfd=os.pipe()
        rf=os.fdopen(rfd,'rb',buffering=1<<20); wf=os.fdopen(wfd,'wb',buffering=1<<20)
        err={}
        def _reader():
            # subquery form so PARTITIONED parent tables can be read ('COPY t TO STDOUT' fails on them)
            try: sconn.cursor().copy_expert(f'COPY (SELECT * FROM {qn}) TO STDOUT', wf)
            except Exception as e: err['e']=e
            finally:
                try: wf.close()
                except Exception: pass
        th=threading.Thread(target=_reader, daemon=True); th.start()
        tcur.copy_expert(f'COPY {qn} FROM STDIN', rf)
        th.join()
        try: rf.close()
        except Exception: pass
        if err.get('e'): raise err['e']
        tconn.commit()
        tcur.execute(f'SELECT count(*) FROM {qn}'); n=tcur.fetchone()[0]
        log(f"  wrote (fast COPY) -> {name}  ({n} rows on target)")
    finally:
        try: sconn.close()
        except Exception: pass
        try: tconn.close()
        except Exception: pass

def _pg_pk_cols(cfg, name):
    """Primary-key column names of a PostgreSQL table (empty list if none)."""
    from sqlalchemy import inspect
    sch,tbl=split_obj(name); e=make_engine(cfg)
    try:
        pk=inspect(e).get_pk_constraint(tbl, schema=sch)
        return pk.get('constrained_columns') or []
    except Exception: return []
    finally: e.dispose()

def _dump_extract_copy(dump_path, sschema, stbl, log):
    """Run pg_restore --data-only for ONE table and return (col_list_text, [data_lines]).
    col_list_text is like '(a, b, c)'. Returns (None, []) if no data."""
    env=os.environ.copy(); env['PGCONNECT_TIMEOUT']='20'
    import tempfile
    fd,tmp=tempfile.mkstemp(suffix='.sql'); os.close(fd)
    cmd=[_pgtool('pg_restore'),'--data-only','--no-owner']
    if sschema: cmd += ['-n', sschema]
    cmd += ['-t', stbl, '-f', tmp, dump_path]
    try:
        p=subprocess.run(cmd, env=env, capture_output=True, text=True)
        if p.returncode not in (0,None):
            for l in [x for x in (p.stderr or '').splitlines() if x.strip()][-3:]: log("   "+l[:160])
        txt=open(tmp, encoding='utf-8', errors='ignore').read()
    except Exception as ex:
        log(f"   pg_restore extract failed: {ex}"); return None,[]
    finally:
        try: os.remove(tmp)
        except Exception: pass
    lines=txt.splitlines()
    start=None
    for i,l in enumerate(lines):
        if l.startswith('COPY ') and l.rstrip().endswith('FROM stdin;'): start=i; break
    if start is None: return None,[]
    cl=lines[start]
    cols=cl[cl.index('('):cl.index(')')+1] if '(' in cl and ')' in cl else None
    data=[]
    for l in lines[start+1:]:
        if l=='\\.': break
        data.append(l)
    return cols, data

def dump_data_to_pg(dump_path, tgt_cfg, src_entry, tgt_name, mapping, mode, log):
    """Load ONE table's ROWS from a pg_dump ARCHIVE into a PostgreSQL target.
    append = MERGE: keep existing rows, INSERT only rows whose primary key is missing, and report both.
    replace = TRUNCATE then load all.  Column/table RENAMES from a dump are not supported per-table."""
    if _engine_family(tgt_cfg['engine'])!='postgres':
        log(f"  {tgt_name}: loading data FROM a dump needs a PostgreSQL target."); return
    qual=_dump_objname(src_entry)                          # 'schema.table'
    sschema,stbl=split_obj(qual)
    renamed = (bool(mapping) and any(s!=t for s,t in mapping.items() if t)) or (qual!=tgt_name)
    if renamed:
        log(f"  {qual} -> {tgt_name}: renamed/mapped data load from a dump isn't supported per-table.\n"
            f"    Load it same-name, or restore the whole DB (Database -> Migrate all object with data)."); return
    if dump_kind(dump_path)!='pgdmp':
        log(f"  {qual}: a plain .sql dump is loaded as a whole file - use 'Migrate all object with data'."); return
    env=os.environ.copy(); env['PGPASSWORD']=tgt_cfg.get('pwd',''); env['PGCONNECT_TIMEOUT']='20'

    # ---- REPLACE: truncate the target, then load everything straight in ----
    if mode=='replace':
        try:
            from sqlalchemy import text
            e=make_engine(tgt_cfg)
            with e.begin() as c: c.execute(text(f'TRUNCATE TABLE {tgt_name}'))
            e.dispose(); log(f"  truncated {tgt_name}")
        except Exception as ex: log(f"  (truncate skipped: {str(ex).splitlines()[0]})")
        cmd=[_pgtool('pg_restore'),'-h',_norm_host(tgt_cfg['host']),'-p',str(tgt_cfg['port']),'-U',tgt_cfg['user'],
             '-d',tgt_cfg['db'],'--data-only','--no-owner']
        if sschema: cmd += ['-n', sschema]
        cmd += ['-t', stbl, dump_path]
        log(f"  pg_restore data-only {qual} -> {tgt_name} ...")
        try:
            p=subprocess.run(cmd, env=env, capture_output=True, text=True)
            errs=(p.stderr or '').count('ERROR')
            for l in [x for x in (p.stderr or '').splitlines() if x.strip()][-3:]: log("   "+l[:160])
            try: n=get_count(tgt_cfg, tgt_name)
            except Exception: n=None
            log(f"  loaded {tgt_name} (exit {p.returncode}, {errs} error line(s)"+(f", {n} rows on target" if n is not None else "")+").")
        except Exception as ex: log(f"  ERROR loading {tgt_name}: {ex}")
        return

    # ---- APPEND / MERGE: insert only the rows that are NOT already in the target (by primary key) ----
    from sqlalchemy import text
    pk=_pg_pk_cols(tgt_cfg, tgt_name)
    cols, data = _dump_extract_copy(dump_path, sschema, stbl, log)
    total=len(data)
    if total==0:
        log(f"  {qual}: 0 rows in the source dump - nothing to insert."); return
    if not pk:
        try: tcnt=get_count(tgt_cfg, tgt_name) or 0
        except Exception: tcnt=0
        if tcnt>0:
            log(f"  skip {tgt_name}: target has {tcnt} row(s) and NO primary key to detect duplicates - use 'replace' to overwrite."); return
    # load the source rows into a staging table, then compare by PK
    stg=f'{sschema}."_mig_stg_{stbl}"' if sschema else f'"_mig_stg_{stbl}"'
    import tempfile
    fd,loadsql=tempfile.mkstemp(suffix='.sql'); os.close(fd)
    try:
        with open(loadsql,'w',encoding='utf-8',newline='\n') as fh:
            fh.write(f"COPY {stg} {cols} FROM stdin;\n")
            fh.write("\n".join(data)); fh.write("\n\\.\n")
        e=make_engine(tgt_cfg)
        try:
            with e.begin() as c:
                c.execute(text(f"DROP TABLE IF EXISTS {stg}"))
                c.execute(text(f"CREATE TABLE {stg} (LIKE {tgt_name} INCLUDING DEFAULTS)"))
            # bulk-load the staging table via psql COPY (fast, handles any row content)
            pcmd=[_pgtool('psql'),'-h',_norm_host(tgt_cfg['host']),'-p',str(tgt_cfg['port']),
                  '-U',tgt_cfg['user'],'-d',tgt_cfg['db'],'-v','ON_ERROR_STOP=1','-q','-f',loadsql]
            pp=subprocess.run(pcmd, env=env, capture_output=True, text=True)
            if pp.returncode!=0:
                for l in [x for x in ((pp.stderr or '')+(pp.stdout or '')).splitlines() if x.strip()][-4:]: log("   "+l[:160])
                log(f"  ERROR staging {qual}: psql exit {pp.returncode}")
                with e.begin() as c: c.execute(text(f"DROP TABLE IF EXISTS {stg}"))
                return
            cond=" AND ".join(f't."{c}"=s."{c}"' for c in pk) if pk else None
            with e.begin() as c:
                staged=c.execute(text(f"SELECT count(*) FROM {stg}")).scalar() or 0
                if pk:
                    exists_n=c.execute(text(
                        f"SELECT count(*) FROM {stg} s WHERE EXISTS (SELECT 1 FROM {tgt_name} t WHERE {cond})")).scalar() or 0
                    res=c.execute(text(
                        f"INSERT INTO {tgt_name} SELECT s.* FROM {stg} s "
                        f"WHERE NOT EXISTS (SELECT 1 FROM {tgt_name} t WHERE {cond})"))
                    inserted=res.rowcount if res.rowcount is not None else (staged-exists_n)
                else:
                    exists_n=0
                    res=c.execute(text(f"INSERT INTO {tgt_name} SELECT s.* FROM {stg} s"))
                    inserted=res.rowcount if res.rowcount is not None else staged
                c.execute(text(f"DROP TABLE IF EXISTS {stg}"))
            try: fin=get_count(tgt_cfg, tgt_name)
            except Exception: fin=None
            if pk:
                log(f"  MERGE {tgt_name} (by PK {', '.join(pk)}):  {staged} source row(s)  ->  "
                    f"{exists_n} already exist (kept, not duplicated),  {inserted} new row(s) INSERTED."
                    + (f"  Target now {fin} rows." if fin is not None else ""))
            else:
                log(f"  {tgt_name} was empty: INSERTED all {inserted} source row(s)."
                    + (f"  Target now {fin} rows." if fin is not None else ""))
        finally:
            try:
                with e.begin() as c: c.execute(text(f"DROP TABLE IF EXISTS {stg}"))
            except Exception: pass
            e.dispose()
    except Exception as ex:
        log(f"  ERROR merging {tgt_name}: {ex}")
    finally:
        try: os.remove(loadsql)
        except Exception: pass

# ============ unified stats + merge (any source -> PostgreSQL target) ============
def _stg_names(tname):
    """Return (sql_qualified, schema, bare_table) for the staging table of a target table."""
    tsch,ttbl=split_obj(tname); stbl=f"_mig_stg_{ttbl}"
    sql=f'{tsch}."{stbl}"' if tsch else f'"{stbl}"'
    return sql, tsch, stbl

def _pg_copy_into_staging(src_cfg, tgt_cfg, src_name, stg_sql, collist, log):
    """Fast PostgreSQL->PostgreSQL COPY of the given columns from a source table into the staging table."""
    import psycopg2
    sel=', '.join(f'"{c}"' for c in collist)
    cols='('+sel+')'
    sconn=psycopg2.connect(host=_norm_host(src_cfg['host']),port=int(src_cfg['port']),user=src_cfg['user'],
                           password=src_cfg.get('pwd',''),dbname=src_cfg['db'],connect_timeout=20)
    tconn=psycopg2.connect(host=_norm_host(tgt_cfg['host']),port=int(tgt_cfg['port']),user=tgt_cfg['user'],
                           password=tgt_cfg.get('pwd',''),dbname=tgt_cfg['db'],connect_timeout=20)
    try:
        rfd,wfd=os.pipe(); rf=os.fdopen(rfd,'rb',buffering=1<<20); wf=os.fdopen(wfd,'wb',buffering=1<<20)
        err={}
        def _reader():
            # subquery form -> works for PARTITIONED parent tables too
            try: sconn.cursor().copy_expert(f'COPY (SELECT {sel} FROM {_full(src_name)}) TO STDOUT', wf)
            except Exception as e: err['e']=e
            finally:
                try: wf.close()
                except Exception: pass
        th=threading.Thread(target=_reader, daemon=True); th.start()
        tconn.cursor().copy_expert(f'COPY {stg_sql} {cols} FROM STDIN', rf); tconn.commit()
        th.join()
        try: rf.close()
        except Exception: pass
        if err.get('e'): raise err['e']
    finally:
        try: sconn.close()
        except Exception: pass
        try: tconn.close()
        except Exception: pass

def pg_stage_source(src_cfg, tgt_cfg, sname, tname, mapping, log):
    """Create a staging table on the PostgreSQL target (LIKE tname) and load the SOURCE rows into it.
    Returns (stg_sql, source_rows) or (None, 0). Applies a column rename mapping when given."""
    from sqlalchemy import text
    if _engine_family(tgt_cfg['engine'])!='postgres':
        log("  target must be PostgreSQL for this migration view."); return None,0
    stg_sql, tsch, stbl = _stg_names(tname)
    renamed = bool(mapping) and any(s!=t for s,t in mapping.items() if t)
    e=make_engine(tgt_cfg)
    try:
        with e.begin() as c:
            c.execute(text(f"DROP TABLE IF EXISTS {stg_sql}"))
            c.execute(text(f"CREATE TABLE {stg_sql} (LIKE {tname} INCLUDING DEFAULTS)"))
    except Exception as ex:
        log(f"  staging create failed: {ex}"); e.dispose(); return None,0
    e.dispose()
    eng=src_cfg['engine']
    try:
        if eng=='Dump File' and not renamed:
            if dump_kind(src_cfg.get('file',''))!='pgdmp':
                log("  plain .sql dump: use Database -> 'Migrate all object with data'."); return None,0
            qual=_dump_objname(sname); sschema,stbl2=split_obj(qual)
            cols,data=_dump_extract_copy(src_cfg['file'], sschema, stbl2, log)
            if not data: return stg_sql,0
            import tempfile
            fd,loadsql=tempfile.mkstemp(suffix='.sql'); os.close(fd)
            try:
                with open(loadsql,'w',encoding='utf-8',newline='\n') as fh:
                    fh.write(f"COPY {stg_sql} {cols} FROM stdin;\n"); fh.write("\n".join(data)); fh.write("\n\\.\n")
                env=os.environ.copy(); env['PGPASSWORD']=tgt_cfg.get('pwd',''); env['PGCONNECT_TIMEOUT']='20'
                pcmd=[_pgtool('psql'),'-h',_norm_host(tgt_cfg['host']),'-p',str(tgt_cfg['port']),'-U',tgt_cfg['user'],
                      '-d',tgt_cfg['db'],'-v','ON_ERROR_STOP=1','-q','-f',loadsql]
                pp=subprocess.run(pcmd, env=env, capture_output=True, text=True)
                if pp.returncode!=0:
                    for l in [x for x in ((pp.stderr or '')+(pp.stdout or '')).splitlines() if x.strip()][-4:]: log("   "+l[:160])
                    return None,0
            finally:
                try: os.remove(loadsql)
                except Exception: pass
        elif eng=='Dump File' and renamed:
            log("  column-renamed load from a dump isn't supported - load same-name, or restore whole DB."); return None,0
        elif _engine_family(eng)=='postgres' and not renamed:
            collist=get_target_columns(tgt_cfg, tname)
            _pg_copy_into_staging(src_cfg, tgt_cfg, sname, stg_sql, collist, log)
        else:
            # any other source (or a rename): read via pandas, rename to target columns, load staging
            df=read_source_table(src_cfg, sname)
            if mapping:
                keep=[c for c in mapping if mapping[c]]
                df=df[keep].rename(columns={c:mapping[c] for c in keep})
            df.to_sql(stbl, make_engine(tgt_cfg), schema=tsch, if_exists='append', index=False, chunksize=1000, method='multi')
        try: n=get_count(tgt_cfg, stg_sql.replace('"',''))
        except Exception: n=None
        return stg_sql, (n if n is not None else 0)
    except Exception as ex:
        log(f"  staging load failed: {str(ex).splitlines()[0]}"); return None,0

def pg_merge_counts(tgt_cfg, stg_sql, tname, pk):
    """(staged, already_exist, to_insert) comparing staging to the target by primary key."""
    from sqlalchemy import text
    e=make_engine(tgt_cfg)
    try:
        with e.connect() as c:
            staged=c.execute(text(f"SELECT count(*) FROM {stg_sql}")).scalar() or 0
            if pk:
                cond=" AND ".join(f't."{k}"=s."{k}"' for k in pk)
                ex=c.execute(text(f"SELECT count(*) FROM {stg_sql} s WHERE EXISTS (SELECT 1 FROM {tname} t WHERE {cond})")).scalar() or 0
            else: ex=0
            return staged, ex, staged-ex
    finally: e.dispose()

def pg_merge_insert(tgt_cfg, stg_sql, tname, pk, log):
    """INSERT the rows that are in staging but NOT in the target (by PK). Returns inserted count."""
    from sqlalchemy import text
    e=make_engine(tgt_cfg)
    try:
        with e.begin() as c:
            if pk:
                cond=" AND ".join(f't."{k}"=s."{k}"' for k in pk)
                res=c.execute(text(f"INSERT INTO {tname} SELECT s.* FROM {stg_sql} s WHERE NOT EXISTS (SELECT 1 FROM {tname} t WHERE {cond})"))
            else:
                res=c.execute(text(f"INSERT INTO {tname} SELECT s.* FROM {stg_sql} s"))
            return res.rowcount if res.rowcount is not None else 0
    finally: e.dispose()

def pg_drop_table(tgt_cfg, stg_sql):
    from sqlalchemy import text
    try:
        e=make_engine(tgt_cfg)
        with e.begin() as c: c.execute(text(f"DROP TABLE IF EXISTS {stg_sql}"))
        e.dispose()
    except Exception: pass

def migrate_data(src_cfg, tgt_cfg, names, mode, log, cancel=None):
    if src_cfg['engine']=='Dump File':
        # PGDMP archive + specific tables selected -> load each table's data straight into the PG target.
        # (For a full-database load use Database -> 'Migrate all object with data', which restores everything.)
        if dump_kind(src_cfg.get('file',''))=='pgdmp' and _engine_family(tgt_cfg['engine'])=='postgres' and names:
            seen=set()
            for n in names:
                if n in seen: continue
                seen.add(n)
                if cancel and cancel(): log("** data migration cancelled by user **"); break
                dump_data_to_pg(src_cfg['file'], tgt_cfg, n, _dump_objname(n), None, mode, log)
            log("DATA migration done."); return
        restore_dump(src_cfg['file'], tgt_cfg, 'data', log); return
    pg2pg = (_engine_family(src_cfg['engine'])=='postgres' and _engine_family(tgt_cfg['engine'])=='postgres')
    tgt_is_db = not is_file_engine(tgt_cfg['engine'])
    seen=set()
    for n in names:
        if n in seen: continue                 # dedupe: never process the same object twice
        seen.add(n)
        if cancel and cancel(): log("** data migration cancelled by user **"); break
        try:
            # 'append' onto a table that ALREADY has rows would DUPLICATE the data -> skip it
            if mode=='append' and tgt_is_db:
                try:
                    cnt=get_count(tgt_cfg, n)
                    if cnt and cnt>0:
                        log(f"  skip {n}: target already has {cnt} row(s) - append would duplicate (use 'replace' mode to overwrite)."); continue
                except Exception: pass
            log(f"migrating data: {n} ...")
            if pg2pg:
                try:
                    _pg_copy_table(src_cfg, tgt_cfg, n, mode, log); continue
                except Exception as ex:
                    log(f"  (fast COPY failed: {str(ex).splitlines()[0]} - using standard path)")
            df=read_source_table(src_cfg, n); write_target_table(tgt_cfg, n, df, mode, log)
        except Exception as ex: log(f"  ERROR on {n}: {ex}")
    log("DATA migration done.")

def migrate_one_mapped(src_cfg, tgt_cfg, src_name, tgt_name, mode, mapping, log):
    try:
        log(f"DATA: {src_name} -> {tgt_name} (column-mapped) ...")
        if src_cfg['engine']=='Dump File':          # dumps aren't pandas-readable -> load via pg_restore
            dump_data_to_pg(src_cfg['file'], tgt_cfg, src_name, tgt_name, mapping, mode, log)
            log("DATA migration done."); return
        df=read_source_table(src_cfg, src_name)
        if mapping:
            keep=[c for c in mapping if mapping[c]]
            df=df[keep].rename(columns={c: mapping[c] for c in keep})
        write_target_table(tgt_cfg, tgt_name, df, mode, log)
    except Exception as ex: log(f"  ERROR on {src_name}: {ex}")
    log("DATA migration done.")

def apply_derives(df, derivations, log=None):
    """Add SSIS-style derived (computed) columns. derivations = [(new_col, expr), ...].
    expr may reference existing column names; tries pandas eval first, then row-wise python eval."""
    import pandas as pd
    for col, expr in derivations:
        try:
            try:
                df[col]=df.eval(expr)
            except Exception:
                df[col]=df.apply(lambda r: eval(expr, {'__builtins__':{}}, {k:r[k] for k in df.columns}), axis=1)
            if log: log(f"  + derived column '{col}' = {expr}")
        except Exception as ex:
            if log: log(f"  ERROR deriving '{col}' ({expr}): {ex}")
    return df

class ColumnMapDialog:
    """SSIS-style mapping editor: Available Input/Destination lists + Input->Destination grid + OK/Cancel."""
    def __init__(self, parent, table, src_cols, tgt_cols):
        self.result=None; self.migrate_now=False
        win=tk.Toplevel(parent); win.title("Column Mapping Editor"); win.geometry("840x680"); win.configure(bg='#102A4A')
        win.transient(parent); win.grab_set()
        win.lift(); win.focus_force(); win.attributes('-topmost',True); win.after(400, lambda: win.attributes('-topmost',False))
        ttk.Label(win,text=f"Configure column mapping   (table: {table})",font=('Segoe UI',10,'bold')).pack(pady=6)

        # --- bottom buttons (pack first so they always show) ---
        btns=ttk.Frame(win); btns.pack(side='bottom',fill='x',pady=8)
        ttk.Button(btns,text="Migrate DATA",width=14,command=lambda:self._ok(win, migrate=True)).pack(side='right',padx=8)
        ttk.Button(btns,text="Save (OK)",width=12,command=lambda:self._ok(win, migrate=False)).pack(side='right',padx=4)
        ttk.Button(btns,text="Cancel",width=12,command=lambda:self._cancel(win)).pack(side='left',padx=8)

        # --- top: two reference column lists side by side ---
        top=ttk.Frame(win); top.pack(fill='x',padx=10,pady=4)
        lf=ttk.LabelFrame(top,text="Available Input Columns (source)"); lf.pack(side='left',fill='both',expand=True,padx=4)
        li=tk.Listbox(lf,height=8); li.pack(fill='both',expand=True)
        for c in src_cols: li.insert('end',c)
        rf=ttk.LabelFrame(top,text="Available Destination Columns (target)"); rf.pack(side='left',fill='both',expand=True,padx=4)
        ri=tk.Listbox(rf,height=8); ri.pack(fill='both',expand=True)
        for c in tgt_cols: ri.insert('end',c)

        # --- mapping grid ---
        ttk.Label(win,text="Mappings",font=('Segoe UI',9,'bold')).pack(anchor='w',padx=12,pady=(6,0))
        hdr=ttk.Frame(win); hdr.pack(fill='x',padx=12)
        ttk.Label(hdr,text="Input Column",width=42,font=('Segoe UI',9,'bold')).pack(side='left')
        ttk.Label(hdr,text="Destination Column",font=('Segoe UI',9,'bold')).pack(side='left')
        canvas=tk.Canvas(win,borderwidth=0); sb=ttk.Scrollbar(win,orient='vertical',command=canvas.yview)
        frm=ttk.Frame(canvas); canvas.configure(yscrollcommand=sb.set)
        sb.pack(side='right',fill='y'); canvas.pack(fill='both',expand=True,padx=12,pady=2)
        canvas.create_window((0,0),window=frm,anchor='nw')
        frm.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        self.combos={}; opts=['(skip)']+list(tgt_cols); low={str(c).lower():c for c in tgt_cols}
        for sc in src_cols:
            row=ttk.Frame(frm); row.pack(fill='x',pady=1)
            ttk.Label(row,text=sc,width=42).pack(side='left')
            var=tk.StringVar(value=low.get(str(sc).lower(),'(skip)'))
            ttk.Combobox(row,textvariable=var,values=opts,width=40,state='readonly').pack(side='left')
            self.combos[sc]=var
        parent.wait_window(win)
    def _ok(self,win, migrate=False):
        self.result={sc:(v.get() if v.get()!='(skip)' else None) for sc,v in self.combos.items()}
        self.migrate_now=migrate; win.destroy()
    def _cancel(self,win): self.result=None; win.destroy()

class MigrateDataDialog:
    """Shows SOURCE rows / DESTINATION rows / already-exist / to-migrate for one table,
    then MIGRATES the missing rows with live activity - all in this one popup."""
    NAVY='#102A4A'; LBLUE='#60AAE6'; LOGBG='#0A1F38'
    def __init__(self, parent, app, src_cfg, tgt_cfg, sname, tname):
        self.app=app; self.src_cfg=src_cfg; self.tgt_cfg=tgt_cfg; self.sname=sname; self.tname=tname
        self.stg=None; self.pk=[]; self.mapping=None; self.busy=False
        self.win=win=tk.Toplevel(parent); win.title(f"Migrate Data:  {sname}  ->  {tname}")
        win.geometry("860x580"); win.configure(bg=self.NAVY)
        win.transient(parent); win.lift(); win.focus_force()
        win.attributes('-topmost',True); win.after(500, lambda: win.attributes('-topmost',False))
        ttk.Label(win,text=f"{sname}   ->   {tname}",font=('Segoe UI',11,'bold'),foreground=self.LBLUE).pack(pady=(12,2))
        ttk.Label(win,text="Comparing SOURCE data against the DESTINATION table by primary key ...").pack()
        # --- stat cards ---
        cards=tk.Frame(win,bg=self.NAVY); cards.pack(fill='x',padx=12,pady=10)
        self.vals={}
        for key,label,color in [('src','Source rows','#9FD2FF'),('dst','Destination rows','#9FD2FF'),
                                 ('exist','Already exist','#7CFFB0'),('todo','Required to migrate','#FFD27C')]:
            cf=tk.Frame(cards,bg=self.LOGBG,bd=1,relief='ridge'); cf.pack(side='left',expand=True,fill='both',padx=4)
            tk.Label(cf,text=label,bg=self.LOGBG,fg='#9FD2FF',font=('Segoe UI',9)).pack(pady=(8,0))
            v=tk.Label(cf,text='...',bg=self.LOGBG,fg=color,font=('Segoe UI',20,'bold')); v.pack(pady=(0,8))
            self.vals[key]=v
        self.pklbl=tk.Label(win,text="",bg=self.NAVY,fg='#9FD2FF',font=('Consolas',9)); self.pklbl.pack()
        # --- activity log ---
        ttk.Label(win,text="Activity:",foreground=self.LBLUE).pack(anchor='w',padx=12,pady=(6,0))
        self.log=tk.Text(win,bg=self.LOGBG,fg='#DCE8F5',wrap='word',font=('Consolas',9),height=10)
        self.log.pack(fill='both',expand=True,padx=12,pady=(0,8))
        # --- buttons ---
        bf=tk.Frame(win,bg=self.NAVY); bf.pack(pady=8)
        bstyle=dict(bg=self.LBLUE,fg=self.NAVY,activebackground='#7CC0F5',activeforeground=self.NAVY,
                    font=('Segoe UI',9,'bold'),relief='raised',bd=2,padx=10,pady=4)
        self.btn_map=tk.Button(bf,text="Map Columns",command=self._map_columns,**dict(bstyle,bg='#FFD27C')); self.btn_map.pack(side='left',padx=6)
        self.btn_go=tk.Button(bf,text="Migrate Data (insert missing rows)",command=self._migrate,**bstyle); self.btn_go.pack(side='left',padx=6)
        self.btn_all=tk.Button(bf,text="Replace ALL (overwrite)",command=self._replace,**bstyle); self.btn_all.pack(side='left',padx=6)
        self.btn_ref=tk.Button(bf,text="Refresh",command=self._refresh,**bstyle); self.btn_ref.pack(side='left',padx=6)
        tk.Button(bf,text="Close",command=self._close,**bstyle).pack(side='left',padx=6)
        win.protocol("WM_DELETE_WINDOW", self._close)
        # Tk is NOT thread-safe -> worker threads push UI updates to this queue; the main thread drains it.
        self._q=queue.Queue(); self._alive=True
        self.win.after(120, self._drain)
        self._set_busy(True)
        self._refresh()
    # ---------- thread-safe UI plumbing ----------
    def _drain(self):
        if not self._alive: return
        try:
            while True:
                kind,a = self._q.get_nowait()
                if kind=='log':
                    self.log.insert('end', a+"\n"); self.log.see('end')
                elif kind=='set':
                    k,val=a; self.vals[k].config(text=str(val))
                elif kind=='pk':
                    self.pklbl.config(text=a)
                elif kind=='busy':
                    self.busy=a; st='disabled' if a else 'normal'
                    for btn in (self.btn_go,self.btn_all,self.btn_ref,self.btn_map):
                        try: btn.config(state=st)
                        except Exception: pass
        except queue.Empty: pass
        except Exception: pass
        try: self.win.after(120, self._drain)
        except Exception: pass
    def _log(self,m):   self._q.put(('log', m))
    def _setv(self,key,val): self._q.put(('set',(key,val)))
    def _setpk(self,text):   self._q.put(('pk', text))
    def _set_busy(self,b):   self._q.put(('busy', b))
    # ---------- actions ----------
    def _map_columns(self):
        if self.busy: return
        self._set_busy(True)
        def job():
            try: scols=self.app._source_columns(self.src_cfg, self.sname)
            except Exception as ex: scols=[]; self._log(f"read source columns: {ex}")
            try: tcols=get_target_columns(self.tgt_cfg, self.tname)
            except Exception as ex: tcols=[]; self._log(f"read target columns: {ex}")
            self._set_busy(False)
            def ui():
                if not scols or not tcols:
                    self._log("Could not read columns for mapping (need a real table on both sides)."); return
                dlg=ColumnMapDialog(self.win, f"{self.sname}  ->  {self.tname}", scols, tcols)
                if dlg.result is None:
                    self._log("Column mapping cancelled - keeping the previous mapping."); return
                self.mapping=dlg.result
                nmap=sum(1 for v in self.mapping.values() if v)
                pairs=[f"{s}->{t}" for s,t in self.mapping.items() if t and s!=t]
                self._log(f"Column mapping set: {nmap} column(s) mapped"+(f" (renamed: {', '.join(pairs[:6])}{' ...' if len(pairs)>6 else ''})" if pairs else " (same names)")+".")
                self._log("Re-staging the source with this mapping ...")
                self._refresh()   # re-stage + recompute the counts using the new mapping
            self.win.after(0, ui)
        self.app._run(job)
    def _refresh(self):
        if self.busy and self.stg is None: pass
        self._set_busy(True)
        for k in self.vals: self._setv(k,'...')
        def job():
            self._log("Reading destination row count ...")
            try: dst=get_count(self.tgt_cfg, self.tname)
            except Exception as ex: dst=None; self._log(f"  dest count error: {ex}")
            self._setv('dst', dst if dst is not None else 'n/a')
            self.pk=_pg_pk_cols(self.tgt_cfg, self.tname)
            self._setpk(f"primary key: {', '.join(self.pk)}" if self.pk else "no primary key on target - duplicates can't be detected (use Replace ALL)")
            self._log("Staging the source rows on the target for comparison ...")
            if self.stg: pg_drop_table(self.tgt_cfg, self.stg); self.stg=None
            stg, srcn = pg_stage_source(self.src_cfg, self.tgt_cfg, self.sname, self.tname, self.mapping, self._log)
            if not stg:
                self._log("Could not stage the source rows (see messages above).")
                self._setv('src','n/a'); self._setv('exist','n/a'); self._setv('todo','n/a')
                self._set_busy(False); return
            self.stg=stg
            staged, ex, todo = pg_merge_counts(self.tgt_cfg, self.stg, self.tname, self.pk)
            self._setv('src', staged); self._setv('exist', ex); self._setv('todo', todo)
            self._log(f"Source rows: {staged}   Destination rows: {dst if dst is not None else 'n/a'}   Already exist: {ex}   Required to migrate: {todo}")
            if todo==0 and staged>0: self._log("All source rows already exist in the destination - nothing to insert.")
            self._set_busy(False)
        self.app._run(job)
    def _migrate(self):
        if self.busy: return
        if not self.stg: self._log("Nothing staged yet - click Refresh."); return
        self._set_busy(True)
        def job():
            self._log("=== Migrating (inserting missing rows) ... ===")
            try:
                inserted=pg_merge_insert(self.tgt_cfg, self.stg, self.tname, self.pk, self._log)
                self._log(f"Inserted {inserted} new row(s) into {self.tname}.")
                self.app._log(f"DATA merge {self.sname} -> {self.tname}: {inserted} new row(s) inserted.")
            except Exception as ex:
                self._log(f"ERROR during migrate: {ex}")
            self._set_busy(False)
            self._refresh()
        self.app._run(job)
    def _replace(self):
        if self.busy: return
        if not self.app._popask("Replace ALL", f"TRUNCATE {self.tname} and load ALL source rows?\nThis DELETES the destination's current rows first."):
            self._log("Replace cancelled."); return
        if not self.stg: self._log("Nothing staged yet - click Refresh."); return
        self._set_busy(True)
        def job():
            from sqlalchemy import text
            self._log(f"=== Replacing ALL rows in {self.tname} ... ===")
            try:
                e=make_engine(self.tgt_cfg)
                with e.begin() as c:
                    c.execute(text(f"TRUNCATE TABLE {self.tname}"))
                    res=c.execute(text(f"INSERT INTO {self.tname} SELECT s.* FROM {self.stg} s"))
                    n=res.rowcount if res.rowcount is not None else 0
                e.dispose()
                self._log(f"Truncated and inserted {n} row(s) into {self.tname}.")
                self.app._log(f"DATA replace {self.sname} -> {self.tname}: {n} row(s).")
            except Exception as ex: self._log(f"ERROR during replace: {ex}")
            self._set_busy(False); self._refresh()
        self.app._run(job)
    def _close(self):
        self._alive=False
        def job():
            if self.stg: pg_drop_table(self.tgt_cfg, self.stg); self.stg=None
        try: self.app._run(job)
        except Exception: pass
        try: self.win.destroy()
        except Exception: pass

class MissingColumnDialog:
    """Compare ONE source table to a destination table by column, and ADD any columns that are
    missing on the destination (auto ALTER TABLE ... ADD COLUMN). PostgreSQL target."""
    NAVY='#102A4A'; LBLUE='#60AAE6'; LOGBG='#0A1F38'
    def __init__(self, parent, app, src_cfg, tgt_cfg, default_src='', default_tgt=''):
        self.app=app; self.src_cfg=src_cfg; self.tgt_cfg=tgt_cfg; self.missing=[]; self.busy=False
        self.win=win=tk.Toplevel(parent); win.title("Missing Object / Column Add")
        win.geometry("780x580"); win.configure(bg=self.NAVY)
        win.transient(parent); win.lift(); win.focus_force()
        win.attributes('-topmost',True); win.after(500, lambda: win.attributes('-topmost',False))
        ttk.Label(win,text="Compare a table's columns  (SOURCE  ->  DESTINATION)  and add any that are missing",
                  font=('Segoe UI',11,'bold'),foreground=self.LBLUE).pack(pady=(12,2))
        frm=tk.Frame(win,bg=self.NAVY); frm.pack(fill='x',padx=16,pady=6)
        tk.Label(frm,text="Source object (schema.table):",bg=self.NAVY,fg='#9FD2FF',width=26,anchor='w').grid(row=0,column=0,pady=4,sticky='w')
        self.svar=tk.StringVar(value=default_src)
        tk.Entry(frm,textvariable=self.svar,width=46,bg='#FFFFFF',fg=self.NAVY,font=('Consolas',10)).grid(row=0,column=1,pady=4,sticky='w')
        tk.Label(frm,text="Destination object (schema.table):",bg=self.NAVY,fg='#9FD2FF',width=26,anchor='w').grid(row=1,column=0,pady=4,sticky='w')
        self.tvar=tk.StringVar(value=default_tgt)
        tk.Entry(frm,textvariable=self.tvar,width=46,bg='#FFFFFF',fg=self.NAVY,font=('Consolas',10)).grid(row=1,column=1,pady=4,sticky='w')
        ttk.Label(win,text="Result:",foreground=self.LBLUE).pack(anchor='w',padx=16,pady=(6,0))
        self.txt=tk.Text(win,bg=self.LOGBG,fg='#DCE8F5',wrap='word',font=('Consolas',9),height=16)
        self.txt.pack(fill='both',expand=True,padx=16,pady=(0,8))
        bf=tk.Frame(win,bg=self.NAVY); bf.pack(pady=8)
        bstyle=dict(bg=self.LBLUE,fg=self.NAVY,activebackground='#7CC0F5',activeforeground=self.NAVY,
                    font=('Segoe UI',9,'bold'),relief='raised',bd=2,padx=10,pady=4)
        self.btn_cmp=tk.Button(bf,text="Compare",command=self._compare,**bstyle); self.btn_cmp.pack(side='left',padx=6)
        self.btn_add=tk.Button(bf,text="Missing Column Add",command=self._add_missing,state='disabled',**dict(bstyle,bg='#7CFFB0')); self.btn_add.pack(side='left',padx=6)
        tk.Button(bf,text="Close",command=self._close,**bstyle).pack(side='left',padx=6)
        win.protocol("WM_DELETE_WINDOW", self._close)
        self._q=queue.Queue(); self._alive=True
        self.win.after(120,self._drain)
        if default_src and default_tgt: self.win.after(300, self._compare)
    def _drain(self):
        if not self._alive: return
        try:
            while True:
                kind,a=self._q.get_nowait()
                if kind=='log': self.txt.insert('end',a+"\n"); self.txt.see('end')
                elif kind=='clear': self.txt.delete('1.0','end')
                elif kind=='addbtn': self.btn_add.config(state=a)
                elif kind=='busy':
                    self.busy=a; st='disabled' if a else 'normal'
                    for b in (self.btn_cmp,):
                        try: b.config(state=st)
                        except Exception: pass
        except queue.Empty: pass
        except Exception: pass
        try: self.win.after(120,self._drain)
        except Exception: pass
    def _log(self,m): self._q.put(('log',m))
    def _compare(self):
        if self.busy: return
        s=self.svar.get().strip(); t=self.tvar.get().strip()
        if not s or not t:
            self._log("Enter both a SOURCE and a DESTINATION object (schema.table)."); return
        if _engine_family(self.tgt_cfg['engine'])!='postgres':
            self._log("Missing-column add needs a PostgreSQL destination."); return
        self._q.put(('busy',True)); self._q.put(('addbtn','disabled')); self._q.put(('clear',None))
        def job():
            self._log(f"Comparing columns:  {s}  ->  {t}")
            try: scols=_pg_table_columns(self.src_cfg, s)
            except Exception as ex: self._log(f"read source columns error: {ex}"); self._q.put(('busy',False)); return
            try: tcols=_pg_table_columns(self.tgt_cfg, t)
            except Exception as ex: self._log(f"read destination columns error: {ex}"); self._q.put(('busy',False)); return
            if not scols: self._log(f"SOURCE '{s}' has no columns (does it exist?)."); self._q.put(('busy',False)); return
            if not tcols: self._log(f"DESTINATION '{t}' has no columns (does it exist?)."); self._q.put(('busy',False)); return
            tnames={c[0].lower() for c in tcols}
            self.missing=[c for c in scols if c[0].lower() not in tnames]
            self._log(f"SOURCE columns: {len(scols)}    DESTINATION columns: {len(tcols)}")
            if not self.missing:
                self._log("\n✔  No missing columns - the destination already has every source column."); self._q.put(('busy',False)); return
            self._log(f"\n{len(self.missing)} column(s) MISSING on the destination (will be added):")
            for name,typ,notnull,default in self.missing:
                self._log(f"   - {name}   {typ}" + (f"  DEFAULT {default}" if default else "") + ("   [source NOT NULL]" if notnull else ""))
            self._log("\nClick 'Missing Column Add' to ALTER the destination and add them.")
            self._q.put(('addbtn','normal')); self._q.put(('busy',False))
        self.app._run(job)
    def _add_missing(self):
        if self.busy or not self.missing: return
        t=self.tvar.get().strip()
        self._q.put(('busy',True)); self._q.put(('addbtn','disabled'))
        def job():
            from sqlalchemy import text
            self._log(f"\n=== Adding {len(self.missing)} column(s) to {t} ===")
            added=0; e=make_engine(self.tgt_cfg)
            try:
                for name,typ,notnull,default in self.missing:
                    ddl=f'ALTER TABLE {t} ADD COLUMN IF NOT EXISTS "{name}" {typ}'
                    if default: ddl+=f' DEFAULT {default}'   # keep default; skip NOT NULL (would fail on populated table)
                    try:
                        with e.begin() as c: c.execute(text(ddl))
                        self._log(f"  OK: added \"{name}\" {typ}"+("  (source was NOT NULL - added as NULLABLE to be safe)" if notnull else "")); added+=1
                    except Exception as ex:
                        self._log(f"  FAILED: \"{name}\": {str(ex).splitlines()[0]}")
            finally: e.dispose()
            self._log(f"=== Done: {added} column(s) added. Re-comparing ... ===")
            self._q.put(('busy',False))
            self.win.after(0, self._compare)   # refresh -> should now show no missing
        self.app._run(job)
    def _close(self):
        self._alive=False
        try: self.win.destroy()
        except Exception: pass

class TableMapDialog:
    """Step 1: pick SOURCE table -> DESTINATION table before mapping columns."""
    def __init__(self, parent, src_tables, tgt_tables, presel_src=None, presel_tgt=None):
        self.result=None
        win=tk.Toplevel(parent); win.title("Table Mapping  (Source -> Destination)"); win.geometry("600x210"); win.configure(bg='#102A4A')
        win.transient(parent); win.grab_set()
        win.lift(); win.focus_force(); win.attributes('-topmost',True); win.after(400, lambda: win.attributes('-topmost',False))
        ttk.Label(win,text="Map a SOURCE table to a DESTINATION table",font=('Segoe UI',10,'bold')).pack(pady=10)
        frm=ttk.Frame(win); frm.pack(pady=4)
        ttk.Label(frm,text="Source table:",width=18).grid(row=0,column=0,sticky='w',pady=5)
        self.svar=tk.StringVar(value=presel_src or (src_tables[0] if src_tables else ''))
        ttk.Combobox(frm,textvariable=self.svar,values=src_tables,width=46,state='readonly').grid(row=0,column=1)
        ttk.Label(frm,text="Destination table:",width=18).grid(row=1,column=0,sticky='w',pady=5)
        self.tvar=tk.StringVar(value=presel_tgt or (tgt_tables[0] if tgt_tables else ''))
        ttk.Combobox(frm,textvariable=self.tvar,values=tgt_tables,width=46,state='readonly').grid(row=1,column=1)
        btns=ttk.Frame(win); btns.pack(side='bottom',fill='x',pady=12)
        ttk.Button(btns,text="Next: Map Columns",width=20,command=lambda:self._ok(win)).pack(side='right',padx=8)
        ttk.Button(btns,text="Cancel",width=12,command=lambda:self._cancel(win)).pack(side='right')
        parent.wait_window(win)
    def _ok(self,win):
        if self.svar.get() and self.tvar.get(): self.result=(self.svar.get(), self.tvar.get())
        win.destroy()
    def _cancel(self,win): self.result=None; win.destroy()

class SchemaPickDialog:
    """Pick a TARGET schema from a dropdown (auto-loaded) or type a new one. result: None=cancel, ''=keep source."""
    def __init__(self, parent, schemas, default=None, title="Target schema",
                 prompt="Create the object(s) in which TARGET schema?", first="(keep source schema)",
                 with_migrate=False, check_cb=None):
        self.result=None; self.first=first; self.migrate_now=False; self.checklbl=None
        win=tk.Toplevel(parent); win.title(title)
        win.geometry("680x380" if check_cb else "480x220"); win.configure(bg='#102A4A'); win.transient(parent); win.grab_set()
        win.lift(); win.focus_force(); win.attributes('-topmost',True); win.after(400, lambda: win.attributes('-topmost',False))
        ttk.Label(win,text=prompt,font=('Segoe UI',10,'bold')).pack(pady=(14,2))
        ttk.Label(win,text="Pick a schema from the list (or type one).").pack()
        self.var=tk.StringVar(value=default or first)
        ttk.Combobox(win,textvariable=self.var,values=[first]+list(schemas),width=48).pack(pady=10)
        self.checkcombo=None; self.checkstatus=None
        if check_cb:
            self.checklbl=tk.Label(win,text="(click 'Check Object Name...' to list each object's status - existing ones are shown first)",
                                   bg='#0A1F38',fg='#9FD2FF',justify='left',anchor='w',font=('Consolas',8),wraplength=640)
            self.checklbl.pack(fill='x',padx=12,pady=(2,2))
            self.checkcombo=ttk.Combobox(win,values=[],width=74,state='readonly')
            self.checkcombo.pack(fill='x',padx=12,pady=(0,2))
            self.checkcombo.bind('<<ComboboxSelected>>', self._on_pick_obj)
            self.checkstatus=tk.Label(win,text='',bg='#102A4A',fg='#9FD2FF',anchor='w',font=('Segoe UI',11,'bold'))
            self.checkstatus.pack(fill='x',padx=12,pady=(0,6))
        btns=ttk.Frame(win); btns.pack(side='bottom',fill='x',pady=10)
        if with_migrate:
            ttk.Button(btns,text="Migrate Object",width=16,command=lambda:self._ok(win, True)).pack(side='right',padx=8)
        else:
            ttk.Button(btns,text="OK",width=12,command=lambda:self._ok(win, False)).pack(side='right',padx=8)
        ttk.Button(btns,text="Cancel",width=11,command=lambda:self._cancel(win)).pack(side='left',padx=6)
        if check_cb:
            ttk.Button(btns,text="Check Object Name Already created or not",command=lambda:self._check(check_cb)).pack(side='left',padx=6)
        parent.wait_window(win)
    def _curschema(self):
        v=self.var.get().strip()
        return '' if (v=='' or v==self.first) else v
    def _check(self, cb):
        self._setresults("checking target ...", []); cb(self._curschema(), self._setresults)
    def _on_pick_obj(self, *_):
        if not self.checkcombo or not self.checkstatus: return
        v=self.checkcombo.get()
        if not v: self.checkstatus.config(text=''); return
        name=v.split('->')[0].strip()
        if 'ALREADY EXISTS' in v:
            self.checkstatus.config(text=f"✔  {name}   ALREADY EXISTS on target", fg='#7CFFB0')
        else:
            self.checkstatus.config(text=f"✘  {name}   does NOT exist (will be created)", fg='#FF8A8A')
    def _setresults(self, summary, items):
        try:
            if self.checklbl is not None: self.checklbl.config(text=summary)
            if self.checkcombo is not None:
                self.checkcombo['values']=items
                if items: self.checkcombo.current(0); self._on_pick_obj()
                else:
                    self.checkcombo.set('')
                    if self.checkstatus: self.checkstatus.config(text='')
        except Exception: pass
    def _ok(self,win, migrate=False):
        self.result=self._curschema(); self.migrate_now=migrate; win.destroy()
    def _cancel(self,win): self.result=None; win.destroy()

class ComparePanel:
    """Two side-by-side panels: SOURCE (left) vs DESTINATION (right)."""
    def __init__(self, parent, title, left_label, left_text, right_label, right_text):
        win=tk.Toplevel(parent); win.title(title); win.geometry("1160x660"); win.configure(bg='#102A4A')
        win.transient(parent); win.lift(); win.focus_force()
        win.attributes('-topmost',True); win.after(400, lambda: win.attributes('-topmost',False))
        ttk.Label(win,text=title,font=('Segoe UI',11,'bold'),foreground='#60AAE6').pack(pady=(8,4))
        body=ttk.Frame(win); body.pack(fill='both',expand=True,padx=8,pady=4)
        for side,(lab,txt,anchor) in enumerate([(left_label,left_text,(0,4)),(right_label,right_text,(4,0))]):
            fr=ttk.LabelFrame(body,text=lab,padding=4); fr.pack(side='left',fill='both',expand=True,padx=anchor)
            yb=ttk.Scrollbar(fr,orient='vertical'); yb.pack(side='right',fill='y')
            xb=ttk.Scrollbar(fr,orient='horizontal'); xb.pack(side='bottom',fill='x')
            t=tk.Text(fr,wrap='none',bg='#0A1F38',fg='#DCE8F5',insertbackground='#DCE8F5',
                      yscrollcommand=yb.set,xscrollcommand=xb.set,font=('Consolas',9))
            t.pack(side='left',fill='both',expand=True); yb.config(command=t.yview); xb.config(command=t.xview)
            t.insert('1.0', txt or '(empty)'); t.configure(state='disabled')
        ttk.Button(win,text="Close",command=win.destroy).pack(pady=6)

class DataTypeEditDialog:
    """Grid of columns with EDITABLE target data types. result = list of (col, type) or None."""
    def __init__(self, parent, title, rows, pkcols=None):
        self.result=None; self.entries=[]; self.pkcols=pkcols or []
        win=tk.Toplevel(parent); win.title("Edit data types"); win.geometry("780x540"); win.configure(bg='#102A4A')
        win.transient(parent); win.grab_set(); win.lift(); win.focus_force()
        win.attributes('-topmost',True); win.after(400, lambda: win.attributes('-topmost',False))
        ttk.Label(win,text=title,font=('Segoe UI',11,'bold'),foreground='#60AAE6').pack(pady=(10,2))
        ttk.Label(win,text="Edit the TARGET data type for any column, then click Create Table.").pack()
        hdr=tk.Frame(win,bg='#102A4A'); hdr.pack(fill='x',padx=12,pady=(8,0))
        for txt,w in [("COLUMN",26),("SOURCE TYPE",22),("TARGET TYPE (editable)",28),("SUPPORT",12)]:
            tk.Label(hdr,text=txt,width=w,bg='#102A4A',fg='#9FD2FF',anchor='w',font=('Segoe UI',9,'bold')).pack(side='left')
        wrap=tk.Frame(win,bg='#0A1F38'); wrap.pack(fill='both',expand=True,padx=12,pady=6)
        canvas=tk.Canvas(wrap,bg='#0A1F38',highlightthickness=0)
        sb=ttk.Scrollbar(wrap,orient='vertical',command=canvas.yview)
        body=tk.Frame(canvas,bg='#0A1F38')
        body.bind('<Configure>', lambda e: canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.create_window((0,0),window=body,anchor='nw'); canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side='left',fill='both',expand=True); sb.pack(side='right',fill='y')
        canvas.bind_all('<MouseWheel>', lambda e: canvas.yview_scroll(int(-e.delta/120),'units'))
        for r in rows:
            row=tk.Frame(body,bg='#0A1F38'); row.pack(fill='x',pady=1)
            tk.Label(row,text=r['col'],width=26,bg='#0A1F38',fg='#DCE8F5',anchor='w',font=('Consolas',9)).pack(side='left')
            tk.Label(row,text=r['src'],width=22,bg='#0A1F38',fg='#DCE8F5',anchor='w',font=('Consolas',9)).pack(side='left')
            ev=tk.StringVar(value=r['tgt'])
            tk.Entry(row,textvariable=ev,width=28,bg='#FFFFFF',fg='#102A4A',font=('Consolas',9)).pack(side='left')
            st=r.get('status',''); good=('not' not in st.lower())
            tk.Label(row,text=st,width=13,bg='#0A1F38',fg=('#7CFFB0' if good else '#FF8A8A'),anchor='w',font=('Consolas',8)).pack(side='left')
            self.entries.append((r['col'], ev))
        btns=ttk.Frame(win); btns.pack(side='bottom',fill='x',pady=10)
        ttk.Button(btns,text="Create Table",width=14,command=lambda:self._ok(win)).pack(side='right',padx=8)
        ttk.Button(btns,text="Cancel",width=10,command=lambda:self._cancel(win)).pack(side='left',padx=8)
        parent.wait_window(win)
    def _ok(self,win):
        self.result=[(c, ev.get().strip()) for c,ev in self.entries if ev.get().strip()]
        win.destroy()
    def _cancel(self,win): self.result=None; win.destroy()

class MigrateObjectDialog:
    """Pick a SOURCE schema -> its objects load in a dropdown ('(Select All Objects)' on top).
    Pick one object -> shows EXISTS/NOT. 'Check' summarises the whole selection. 'Migrate Object' runs it."""
    def __init__(self, parent, schemas, obj_loader, check_cb, dtype_cb=None, tgt_schemas=None, preselect=None):
        self.schema=None; self.dest_schema=None; self.scope=[]; self.all_objects=[]; self.migrate=False; self.all_selected=False
        self._obj_loader=obj_loader; self._check_cb=check_cb; self._dtype_cb=dtype_cb; self._preselect=preselect
        win=tk.Toplevel(parent); win.title("Migrate Object"); win.geometry("720x500"); win.configure(bg='#102A4A')
        win.transient(parent); win.grab_set(); win.lift(); win.focus_force()
        win.attributes('-topmost',True); win.after(400, lambda: win.attributes('-topmost',False))
        ttk.Label(win,text="Migrate objects to the target",font=('Segoe UI',11,'bold'),foreground='#60AAE6').pack(pady=(12,2))
        ttk.Label(win,text="1) source schema   2) destination schema   3) object(s)   4) Start Migration").pack()
        ttk.Label(win,text="Source schema:",foreground='#60AAE6').pack(anchor='w',padx=12,pady=(8,0))
        self.svar=tk.StringVar(value=(schemas[0] if schemas else ''))
        self.scombo=ttk.Combobox(win,textvariable=self.svar,values=list(schemas),width=52,state='readonly')
        self.scombo.pack(fill='x',padx=12); self.scombo.bind('<<ComboboxSelected>>', lambda e: self._load())
        ttk.Label(win,text="Destination schema (on target - pick or type a new one):",foreground='#60AAE6').pack(anchor='w',padx=12,pady=(8,0))
        self.dvar=tk.StringVar(value=(schemas[0] if schemas else ''))
        self.dcombo=ttk.Combobox(win,textvariable=self.dvar,values=list(tgt_schemas or []),width=52)  # editable
        self.dcombo.pack(fill='x',padx=12)
        ttk.Label(win,text="Object:",foreground='#60AAE6').pack(anchor='w',padx=12,pady=(8,0))
        self.ovar=tk.StringVar(value='(Select All Objects)')
        self.ocombo=ttk.Combobox(win,textvariable=self.ovar,values=['(Select All Objects)'],width=66,state='readonly')
        self.ocombo.pack(fill='x',padx=12); self.ocombo.bind('<<ComboboxSelected>>', lambda e: self._on_pick())
        self.lbl=tk.Label(win,text="",bg='#0A1F38',fg='#9FD2FF',anchor='nw',justify='left',font=('Consolas',9),wraplength=684)
        self.lbl.pack(fill='both',expand=True,padx=12,pady=8)
        btns=ttk.Frame(win); btns.pack(side='bottom',fill='x',pady=10)
        ttk.Button(btns,text="Start Migration",width=15,command=lambda:self._go(win)).pack(side='right',padx=8)
        if dtype_cb: ttk.Button(btns,text="Check Data Type",width=15,command=self._check_dtype).pack(side='right',padx=6)
        ttk.Button(btns,text="Check Object Name Already created or not",command=self._check).pack(side='left',padx=6)
        ttk.Button(btns,text="Cancel",width=10,command=lambda:self._cancel(win)).pack(side='left',padx=6)
        win.after(150, self._load)
        parent.wait_window(win)
    def _scope(self):
        c=self.ovar.get()
        return [c] if (c and c!='(Select All Objects)') else list(self.all_objects)
    def _load(self):
        self.ocombo.set('loading...'); self.lbl.config(text=f"loading objects of schema '{self.svar.get()}' ...", fg='#9FD2FF')
        self._obj_loader(self.svar.get(), self._set_objects)
    def _set_objects(self, objs):
        self.all_objects=list(objs)
        self.ocombo['values']=['(Select All Objects)']+self.all_objects
        # if a specific object was pre-selected (user picked ONE in the source list) -> select JUST that one
        if self._preselect and self._preselect in self.all_objects:
            self.ovar.set(self._preselect); self._preselect=None
            self.lbl.config(text=f"Only this ONE object will migrate:\n  {self.ovar.get()}\n\n(change 'Object' to '(Select All Objects)' if you want the whole schema).", fg='#7CFFB0')
            self._on_pick()
        else:
            self.ocombo.current(0)
            self.lbl.config(text=f"{len(self.all_objects)} object(s) in schema '{self.svar.get()}'.\nKeep '(Select All Objects)' to migrate all, or pick one object to migrate just that one.", fg='#9FD2FF')
    def _on_pick(self):
        c=self.ovar.get()
        if c and c!='(Select All Objects)':
            self.lbl.config(text=f"checking {c} ...", fg='#9FD2FF'); self._check_cb(self.svar.get(), [c], self._show_pick)
        else:
            self.lbl.config(text=f"ALL {len(self.all_objects)} object(s) selected. Click 'Check...' to see how many already exist.", fg='#9FD2FF')
    def _show_pick(self, results):
        if not results: return
        name,ex=results[0]
        if ex: self.lbl.config(text=f"✔  {name}\n\nALREADY EXISTS on target", fg='#7CFFB0')
        else: self.lbl.config(text=f"✘  {name}\n\ndoes NOT exist (will be created)", fg='#FF8A8A')
    def _check(self):
        self.lbl.config(text="checking target ...", fg='#9FD2FF'); self._check_cb(self.svar.get(), self._scope(), self._show_check)
    def _show_check(self, results):
        exist=[n for n,e in results if e]; new=[n for n,e in results if not e]
        txt=f"{len(results)} object(s):  {len(exist)} already exist,  {len(new)} new.\n"
        if exist: txt+="\nALREADY EXISTS:\n"+"\n".join("  "+n for n in exist[:15])+("\n  ... and more" if len(exist)>15 else "")
        else: txt+="\n(none already exist - all will be created)"
        self.lbl.config(text=txt, fg='#9FD2FF')
    def _check_dtype(self):
        c=self.ovar.get()
        if not c or c=='(Select All Objects)':
            self.lbl.config(text="Pick a single object first (not '(Select All Objects)') to view/edit its data types.", fg='#FFD27C'); return
        self.lbl.config(text=f"loading data types of {c} ...", fg='#9FD2FF')
        self._dtype_cb(self.svar.get(), c)
    def _go(self, win):
        scope=self._scope()
        if not scope:
            self.lbl.config(text=f"No objects loaded for schema '{self.svar.get()}' yet.\nWait for the Object list to fill, or pick a schema that has objects - then click Start Migration.", fg='#FFD27C')
            return   # do NOT close/migrate with an empty selection
        self.schema=self.svar.get(); self.dest_schema=(self.dvar.get().strip() or self.svar.get())
        self.all_selected=(self.ovar.get()=='(Select All Objects)')
        self.scope=scope; self.migrate=True; win.destroy()
    def _cancel(self, win): self.migrate=False; win.destroy()

class OracleImpdpDialog:
    """Connection + mode for importing a binary Oracle .dmp via impdp. result = dict or None."""
    def __init__(self, parent, dmp_file, default=None):
        self.result=None; d=default or {}
        win=tk.Toplevel(parent); win.title("Import Oracle .dmp (impdp)"); win.geometry("480x380"); win.configure(bg='#102A4A')
        win.transient(parent); win.grab_set(); win.lift(); win.focus_force()
        win.attributes('-topmost',True); win.after(400, lambda: win.attributes('-topmost',False))
        ttk.Label(win,text="Import Oracle Data Pump .dmp into Oracle",font=('Segoe UI',11,'bold'),foreground='#60AAE6').pack(pady=(12,2))
        ttk.Label(win,text=os.path.basename(dmp_file)).pack()
        ttk.Label(win,text="(binary .dmp can only be read by Oracle impdp)",foreground='#9FD2FF').pack()
        frm=ttk.Frame(win); frm.pack(padx=16,pady=8,fill='x')
        self.v={}
        for i,(lab,key,dv) in enumerate([('Host','host','localhost'),('Port','port','1521'),('Service','db','XEPDB1'),('User','user','system'),('Password','pwd','')]):
            ttk.Label(frm,text=lab,width=10).grid(row=i,column=0,sticky='w',pady=3)
            self.v[key]=tk.StringVar(value=d.get(key,dv))
            tk.Entry(frm,textvariable=self.v[key],width=34,show=('*' if key=='pwd' else ''),bg='#FFFFFF',fg='#102A4A').grid(row=i,column=1,pady=3)
        self.mode=tk.StringVar(value='full')
        mf=ttk.Frame(win); mf.pack(pady=4)
        ttk.Radiobutton(mf,text="Full import (objects + data)",variable=self.mode,value='full').pack(side='left',padx=6)
        ttk.Radiobutton(mf,text="DDL only (validate)",variable=self.mode,value='sqlfile').pack(side='left',padx=6)
        btns=ttk.Frame(win); btns.pack(side='bottom',fill='x',pady=12)
        ttk.Button(btns,text="Import",width=12,command=lambda:self._ok(win)).pack(side='right',padx=8)
        ttk.Button(btns,text="Cancel",width=10,command=lambda:self._cancel(win)).pack(side='left',padx=8)
        parent.wait_window(win)
    def _ok(self,win):
        self.result={k:v.get() for k,v in self.v.items()}; self.result['mode']=self.mode.get(); win.destroy()
    def _cancel(self,win): self.result=None; win.destroy()

class ProgressWindow:
    """A popup that streams progress lines and shows a big status message on top when done.
    Collects any ERROR lines so the user can review them ('Check Errors') and auto-fix common
    ones ('Resolve Errors' -> on_resolve callback)."""
    def __init__(self, parent, title, on_cancel=None, on_resolve=None, on_stop=None, on_start=None):
        self.win=tk.Toplevel(parent); self.win.title(title); self.win.geometry("760x480"); self.win.configure(bg='#102A4A')
        self.win.transient(parent); self.win.lift(); self.win.focus_force()
        self.win.attributes('-topmost', True); self.win.after(500, lambda: self.win.attributes('-topmost', False))
        self.errors=[]; self.on_resolve=on_resolve
        self.timelbl=ttk.Label(self.win, text="", font=('Segoe UI',11), foreground='#FFD27C')
        self.timelbl.pack(pady=(10,0))
        self.status=ttk.Label(self.win, text="Working ...", font=('Segoe UI',12,'bold'), foreground='#60AAE6')
        self.status.pack(pady=(2,2))
        self.errlbl=tk.Label(self.win, text="Errors: 0", bg='#102A4A', fg='#7CFFB0', font=('Segoe UI',9,'bold'))
        self.errlbl.pack(pady=(0,6))
        self.txt=tk.Text(self.win, bg='#0A1F38', fg='#DCE8F5', wrap='word', font=('Consolas',9))
        self.txt.pack(fill='both', expand=True, padx=8, pady=(0,8))
        bf=tk.Frame(self.win, bg='#102A4A'); bf.pack(pady=8)
        bstyle=dict(bg='#60AAE6', fg='#102A4A', activebackground='#7CC0F5', activeforeground='#102A4A',
                    font=('Segoe UI',9,'bold'), relief='raised', bd=2, padx=10, pady=4)
        if on_start:
            tk.Button(bf, text="▶ Start Migration", command=on_start,
                      **dict(bstyle, bg='#7CFFB0', activebackground='#9BFFC4')).pack(side='left', padx=6)
        if on_stop:
            tk.Button(bf, text="■ Stop Now", command=on_stop,
                      **dict(bstyle, bg='#FF6B6B', activebackground='#FF8A8A')).pack(side='left', padx=6)
        if on_cancel:
            tk.Button(bf, text="Cancel migration", command=on_cancel, **bstyle).pack(side='left', padx=6)
        tk.Button(bf, text="Check Errors", command=self._show_errors,
                  **dict(bstyle, bg='#FFD27C')).pack(side='left', padx=6)
        if on_resolve:
            tk.Button(bf, text="Resolve Errors", command=self._do_resolve,
                      **dict(bstyle, bg='#7CFFB0')).pack(side='left', padx=6)
        tk.Button(bf, text="Close", command=self.win.destroy, **bstyle).pack(side='left', padx=6)
    def _is_err(self, m):
        low=m.lower()
        # ignore summaries, already-exists notes, and column names like 'error_code' (no word boundary)
        if any(s in low for s in ('error line(s)','0 error','on_error','already exists','no error')): return False
        return bool(re.search(r'\berror\b', low))   # matches 'error:'/'error on'/'ERROR' but NOT 'error_code'
    def set_time(self, text):
        try: self.timelbl.config(text=text)
        except Exception: pass
    def log(self, m):
        try:
            self.txt.insert('end', m+"\n"); self.txt.see('end')
            if self._is_err(m):
                self.errors.append(m.strip())
                self.errlbl.config(text=f"Errors: {len(self.errors)}", fg=('#FF8A8A' if self.errors else '#7CFFB0'))
        except Exception: pass
    def _show_errors(self):
        errs=self.errors
        win=tk.Toplevel(self.win); win.title("Migration errors"); win.geometry("760x520"); win.configure(bg='#102A4A')
        win.transient(self.win); win.lift(); win.focus_force()
        if not errs:
            tk.Label(win, text="✔  No errors detected in this migration.", bg='#102A4A', fg='#7CFFB0',
                     font=('Segoe UI',12,'bold')).pack(pady=30)
            tk.Button(win, text="Close", command=win.destroy, bg='#60AAE6', fg='#102A4A',
                      font=('Segoe UI',9,'bold')).pack(pady=8); return
        cats=self._categorize(errs)
        ttk.Label(win, text=f"{len(errs)} error line(s) found", font=('Segoe UI',11,'bold'), foreground='#FF8A8A').pack(pady=(10,2))
        ttk.Label(win, text="What they mean and how to fix them:").pack()
        t=tk.Text(win, bg='#0A1F38', fg='#DCE8F5', wrap='word', font=('Consolas',9))
        t.pack(fill='both', expand=True, padx=10, pady=8)
        for cat,(expl,items) in cats.items():
            t.insert('end', f"=== {cat}  ({len(items)}) ===\n{expl}\n")
            for it in items[:8]: t.insert('end', f"   - {it}\n")
            if len(items)>8: t.insert('end', f"   ... and {len(items)-8} more\n")
            t.insert('end', "\n")
        t.configure(state='disabled')
        auto=sum(len(v[1]) for k,v in cats.items() if k in ('Missing extension','Missing role'))
        msg=(f"'Resolve Errors' can auto-fix {auto} of these (create missing extensions/roles on the target)."
             if (auto and self.on_resolve) else "Use 'Resolve Errors' or fix on the target, then re-run the migration.")
        ttk.Label(win, text=msg, foreground='#FFD27C').pack(pady=(0,4))
        tk.Button(win, text="Close", command=win.destroy, bg='#60AAE6', fg='#102A4A', font=('Segoe UI',9,'bold')).pack(pady=6)
    def _categorize(self, errs):
        import re as _re
        cats={}
        def add(cat, expl, item):
            if cat not in cats: cats[cat]=(expl, [])
            cats[cat][1].append(item)
        for e in errs:
            low=e.lower()
            if 'extension' in low and ('not available' in low or 'does not exist' in low or 'could not' in low):
                add('Missing extension','A PostgreSQL extension the source uses is not installed on the target. Fix: CREATE EXTENSION IF NOT EXISTS <name>; (must be available on the server).', e)
            elif _re.search(r'role ".+" does not exist', low):
                add('Missing role','A role referenced by GRANT/OWNER does not exist on the target. Fix: CREATE ROLE <name>; (or restore with --no-owner --no-privileges).', e)
            elif 'already exists' in low:
                add('Already exists','The object is already present on the target (a re-run, or a non-empty target). Usually safe to ignore, or drop/recreate the target DB for a clean load.', e)
            elif 'permission denied' in low:
                add('Permission denied','The target user lacks a privilege. Fix: connect as a superuser/owner, or grant the needed rights.', e)
            elif 'does not exist' in low:
                add('Missing dependency','An object depends on something not yet created (type/table/function order). Often resolves on a full re-run; check the specific object.', e)
            else:
                add('Other',' Review the message; may need a manual fix.', e)
        return cats
    def _do_resolve(self):
        if not self.errors:
            messagebox.showinfo("Resolve Errors","No errors to resolve - this migration reported none.", parent=self.win); return
        if not self.on_resolve:
            messagebox.showinfo("Resolve Errors","Auto-resolve isn't available for this run.\nUse 'Check Errors' for the fix steps.", parent=self.win); return
        if not messagebox.askyesno("Resolve Errors",
            "Try to auto-fix the common errors on the TARGET database now?\n"
            "(creates any missing extensions / roles - safe, idempotent). Then re-run the migration.", parent=self.win): return
        self.on_resolve(self.errors)
    def done(self, message, ok=True):
        try:
            self.status.config(text=message, foreground='#7CFFB0' if ok else '#FF8A8A')
            if self.errors:
                self.errlbl.config(text=f"Errors: {len(self.errors)}   (click 'Check Errors')", fg='#FF8A8A')
            self.win.lift(); self.win.attributes('-topmost', True); self.win.after(700, lambda: self.win.attributes('-topmost', False))
        except Exception: pass

class SchemaSelectDialog:
    """Multi-select schemas to create. result = [schema, ...] or None."""
    def __init__(self, parent, schemas):
        self.result=None
        win=tk.Toplevel(parent); win.title("Select schema(s) to create"); win.geometry("380x440"); win.configure(bg='#102A4A')
        win.transient(parent); win.grab_set(); win.lift(); win.focus_force()
        win.attributes('-topmost', True); win.after(400, lambda: win.attributes('-topmost', False))
        ttk.Label(win, text="Select schema(s) to create on the target:", font=('Segoe UI',10,'bold')).pack(pady=(10,4))
        self.box=tk.Listbox(win, selectmode='extended', exportselection=False, bg='#FFFFFF', fg='#102A4A', selectbackground='#60AAE6')
        self.box.pack(fill='both', expand=True, padx=10, pady=4)
        for s in schemas: self.box.insert('end', s)
        btns=ttk.Frame(win); btns.pack(fill='x', pady=8)
        ttk.Button(btns, text="Create", command=lambda: self._ok(win)).pack(side='right', padx=8)
        ttk.Button(btns, text="Cancel", command=lambda: self._cancel(win)).pack(side='right')
        ttk.Button(btns, text="Select All", command=lambda: self.box.select_set(0,'end')).pack(side='left', padx=10)
        parent.wait_window(win)
    def _ok(self, win): self.result=[self.box.get(i) for i in self.box.curselection()]; win.destroy()
    def _cancel(self, win): self.result=None; win.destroy()

class DatabasePickDialog:
    """Pick ONE database from a dropdown. result = dbname or None.
    Optionally (src_schemas given) also shows SOURCE-schema + DESTINATION-schema dropdowns and an
    object dropdown ('(All Objects)' on top). After OK read: .result (db), .src_schema, .dst_schema, .obj_scope."""
    ALL_SCHEMAS='(All schemas)'; ALL_OBJECTS='(All Objects)'
    def __init__(self, parent, databases, default=None, oklabel="Next: Select Schema", prompt="Select the source database:",
                 editable=False, src_schemas=None, tgt_schemas=None, obj_loader=None):
        self.result=None; self.src_schema=None; self.dst_schema=None; self.obj_scope=None
        self._obj_loader=obj_loader; self._all_objects=[]
        self._has_schema=bool(src_schemas)
        h = 430 if self._has_schema else 210
        win=tk.Toplevel(parent); win.title("Select database"); win.geometry(f"520x{h}"); win.configure(bg='#102A4A')
        win.transient(parent); win.grab_set(); win.lift(); win.focus_force()
        win.attributes('-topmost', True); win.after(400, lambda: win.attributes('-topmost', False))
        ttk.Label(win, text=prompt, font=('Segoe UI',10,'bold')).pack(pady=(14,4))
        ttk.Label(win, text=f"{len(databases)} database(s) auto-loaded"+("  (or type a new name)" if editable else "")+".").pack()
        val = default if (default and (editable or default in databases)) else (databases[0] if databases else '')
        self.var=tk.StringVar(value=val)
        ttk.Combobox(win, textvariable=self.var, values=databases, width=48, state=('normal' if editable else 'readonly')).pack(pady=8)
        if self._has_schema:
            ss=[self.ALL_SCHEMAS]+list(src_schemas)
            ttk.Label(win, text="Source schema (auto-loaded):", foreground='#60AAE6').pack(anchor='w', padx=16, pady=(6,0))
            self.svar=tk.StringVar(value=self.ALL_SCHEMAS)
            self.scombo=ttk.Combobox(win, textvariable=self.svar, values=ss, width=48, state='readonly')
            self.scombo.pack(fill='x', padx=16); self.scombo.bind('<<ComboboxSelected>>', lambda e: self._load_objs())
            ttk.Label(win, text="Destination schema (auto-loaded - pick or type; blank = same as source):", foreground='#60AAE6').pack(anchor='w', padx=16, pady=(6,0))
            self.dvar=tk.StringVar(value='')
            self.dcombo=ttk.Combobox(win, textvariable=self.dvar, values=['']+list(tgt_schemas or []), width=48)  # editable
            self.dcombo.pack(fill='x', padx=16)
            ttk.Label(win, text="Object:", foreground='#60AAE6').pack(anchor='w', padx=16, pady=(6,0))
            self.ovar=tk.StringVar(value=self.ALL_OBJECTS)
            self.ocombo=ttk.Combobox(win, textvariable=self.ovar, values=[self.ALL_OBJECTS], width=48, state='readonly')
            self.ocombo.pack(fill='x', padx=16)
            self.hint=tk.Label(win, text="'(All schemas)' + '(All Objects)' = migrate the whole database.",
                               bg='#102A4A', fg='#9FD2FF', anchor='w', font=('Consolas',8), wraplength=486, justify='left')
            self.hint.pack(fill='x', padx=16, pady=(4,0))
        btns=ttk.Frame(win); btns.pack(side='bottom', fill='x', pady=12)
        ttk.Button(btns, text=oklabel, width=20, command=lambda: self._ok(win)).pack(side='right', padx=8)
        ttk.Button(btns, text="Cancel", command=lambda: self._cancel(win)).pack(side='right')
        parent.wait_window(win)
    def _load_objs(self):
        s=self.svar.get()
        if s==self.ALL_SCHEMAS or not self._obj_loader:
            self._all_objects=[]; self.ocombo['values']=[self.ALL_OBJECTS]; self.ocombo.current(0)
            self.hint.config(text="'(All schemas)' + '(All Objects)' = migrate the whole database."); return
        self.ocombo.set('loading...'); self.hint.config(text=f"loading objects of schema '{s}' ...")
        self._obj_loader(s, self._set_objs)
    def _set_objs(self, objs):
        self._all_objects=list(objs)
        self.ocombo['values']=[self.ALL_OBJECTS]+self._all_objects; self.ocombo.current(0)
        self.hint.config(text=f"{len(self._all_objects)} object(s) in schema. '(All Objects)' = whole schema, or pick ONE object.")
    def _ok(self, win):
        if not self.var.get(): return
        self.result=self.var.get()
        if self._has_schema:
            s=self.svar.get()
            self.src_schema=None if s==self.ALL_SCHEMAS else s
            self.dst_schema=(self.dvar.get().strip() or None)
            o=self.ovar.get()
            self.obj_scope=None if (o==self.ALL_OBJECTS or not o) else [o]
        win.destroy()
    def _cancel(self, win): self.result=None; win.destroy()

class CreateDatabaseDialog:
    """Plain text box to TYPE a new database name; existing DBs shown below as a reference list. result=name or None."""
    def __init__(self, parent, databases, default=None):
        self.result=None; self._existing=set(databases or [])
        win=tk.Toplevel(parent); win.title("Create Database"); win.geometry("480x400"); win.configure(bg='#102A4A')
        win.transient(parent); win.grab_set(); win.lift(); win.focus_force()
        win.attributes('-topmost', True); win.after(400, lambda: win.attributes('-topmost', False))
        ttk.Label(win, text="Create a database on the target server", font=('Segoe UI',11,'bold'), foreground='#60AAE6').pack(pady=(14,2))
        ttk.Label(win, text="Type the NEW database name, then click Create.").pack()
        ttk.Label(win, text="New database name:", foreground='#60AAE6').pack(anchor='w', padx=14, pady=(12,0))
        self.var=tk.StringVar(value=default or '')
        self.entry=tk.Entry(win, textvariable=self.var, width=46, bg='#FFFFFF', fg='#102A4A', font=('Consolas',12))
        self.entry.pack(fill='x', padx=14, ipady=3)
        self.note=tk.Label(win, text="", bg='#102A4A', fg='#9FD2FF', anchor='w', font=('Consolas',9))
        self.note.pack(fill='x', padx=14, pady=(4,2))
        ttk.Label(win, text="Existing databases on target (click to reuse a name):", foreground='#9FD2FF').pack(anchor='w', padx=14, pady=(6,0))
        self.box=tk.Listbox(win, height=7, bg='#0A1F38', fg='#DCE8F5', selectbackground='#60AAE6')
        self.box.pack(fill='both', expand=True, padx=14, pady=(0,6))
        for d in (databases or []): self.box.insert('end', d)
        self.box.bind('<<ListboxSelect>>', lambda e: self._pick())
        try: self.var.trace_add('write', lambda *a: self._upd())
        except Exception: self.entry.bind('<KeyRelease>', lambda e: self._upd())
        self.entry.bind('<Return>', lambda e: self._ok(win))
        self._upd()
        btns=ttk.Frame(win); btns.pack(side='bottom', fill='x', pady=12)
        ttk.Button(btns, text="Create", width=12, command=lambda: self._ok(win)).pack(side='right', padx=8)
        ttk.Button(btns, text="Cancel", width=10, command=lambda: self._cancel(win)).pack(side='left', padx=8)
        self.entry.focus_set()
        parent.wait_window(win)
    def _pick(self):
        s=self.box.curselection()
        if s: self.var.set(self.box.get(s[0]))
    def _upd(self):
        n=self.var.get().strip()
        if not n: self.note.config(text="enter a database name", fg='#FFD27C')
        elif n in self._existing: self.note.config(text=f"'{n}' already EXISTS - it will be used as-is", fg='#FFD27C')
        else: self.note.config(text=f"'{n}' is NEW - it will be created", fg='#7CFFB0')
    def _ok(self, win):
        if self.var.get().strip(): self.result=self.var.get().strip()
        win.destroy()
    def _cancel(self, win): self.result=None; win.destroy()

class DeriveColumnDialog:
    """SSIS-style Derived Column: define new computed columns. result: [(newcol, expr), ...] or None."""
    def __init__(self, parent, table, columns, existing=None):
        self.result=None; self.rows=list(existing or [])
        win=tk.Toplevel(parent); win.title(f"Derive Column  -  {table}"); win.geometry("680x540"); win.configure(bg='#102A4A')
        win.transient(parent); win.grab_set(); win.lift(); win.focus_force()
        win.attributes('-topmost',True); win.after(400, lambda: win.attributes('-topmost',False))
        ttk.Label(win,text=f"Add computed column(s) for:  {table}",font=('Segoe UI',10,'bold')).pack(pady=(10,2))
        ttk.Label(win,text="Available columns (use these names in the expression):",foreground='#60AAE6').pack(anchor='w',padx=10)
        cb=tk.Text(win,height=4,wrap='word',bg='#0A1F38',fg='#DCE8F5'); cb.pack(fill='x',padx=10)
        cb.insert('1.0', ", ".join(columns)); cb.configure(state='disabled')
        frm=ttk.Frame(win); frm.pack(fill='x',padx=10,pady=6)
        ttk.Label(frm,text="New column:").grid(row=0,column=0,sticky='w')
        self.nv=tk.StringVar(); ttk.Entry(frm,textvariable=self.nv,width=20).grid(row=0,column=1,padx=4)
        ttk.Label(frm,text="Expression:").grid(row=0,column=2,sticky='w')
        self.ev=tk.StringVar(); ttk.Entry(frm,textvariable=self.ev,width=30).grid(row=0,column=3,padx=4)
        ttk.Button(frm,text="Add",command=self._add).grid(row=0,column=4,padx=4)
        ttk.Label(win,text="Examples:   amount * 1.18    |    first_name + ' ' + last_name    |    user_id.astype(str)",
                  foreground='#9FD2FF').pack(anchor='w',padx=10)
        self.box=tk.Listbox(win,height=11,bg='#FFFFFF',fg='#102A4A',selectbackground='#60AAE6')
        self.box.pack(fill='both',expand=True,padx=10,pady=6)
        for n,ex in self.rows: self.box.insert('end',f"{n}  =  {ex}")
        btns=ttk.Frame(win); btns.pack(fill='x',pady=8)
        ttk.Button(btns,text="OK  (apply on next Migrate DATA)",command=lambda:self._ok(win)).pack(side='right',padx=8)
        ttk.Button(btns,text="Cancel",command=lambda:self._cancel(win)).pack(side='right')
        ttk.Button(btns,text="Remove selected",command=self._del).pack(side='left',padx=10)
        parent.wait_window(win)
    def _add(self):
        n=self.nv.get().strip(); ex=self.ev.get().strip()
        if n and ex: self.rows.append((n,ex)); self.box.insert('end',f"{n}  =  {ex}"); self.nv.set(''); self.ev.set('')
    def _del(self):
        s=self.box.curselection()
        if s: i=s[-1]; self.box.delete(i); del self.rows[i]
    def _ok(self,win): self.result=list(self.rows); win.destroy()
    def _cancel(self,win): self.result=None; win.destroy()

# ---------------- GUI ----------------
class App:
    def __init__(self, root, selftest=False):
        self.root=root; self.q=queue.Queue(); self.maps={}; self.pending=None; self.derives={}
        # Global handler: any Tkinter callback error (e.g. after the laptop sleeps/resumes) is LOGGED
        # instead of popping the ugly 'Exception in Tkinter callback' crash dialog.
        try: root.report_callback_exception = self._on_tk_error
        except Exception: pass
        root.title("DataMigrator - DB / File Migration (Windows + Linux)")
        root.geometry("1180x780")
        try:
            ico=os.path.join(os.path.dirname(os.path.abspath(__file__)),"hmh.ico")
            if os.path.exists(ico): root.iconbitmap(ico)
        except Exception: pass

        # ---- HMH logo theme (navy / light-blue / white) ----
        NAVY='#102A4A'; LBLUE='#60AAE6'; LBLUE_HOT='#7CC0F5'; WHITE='#FFFFFF'; LOGBG='#0A1F38'
        self.NAVY, self.LBLUE = NAVY, LBLUE
        root.configure(bg=NAVY)
        st=ttk.Style()
        try: st.theme_use('clam')
        except Exception: pass
        st.configure('.', background=NAVY, foreground=WHITE)
        st.configure('TFrame', background=NAVY)
        st.configure('TLabel', background=NAVY, foreground=WHITE)
        st.configure('TLabelframe', background=NAVY, bordercolor=LBLUE, relief='groove')
        st.configure('TLabelframe.Label', background=NAVY, foreground=LBLUE, font=('Segoe UI',10,'bold'))
        st.configure('TButton', background=LBLUE, foreground=NAVY, font=('Segoe UI',9,'bold'),
                     padding=(10,5), borderwidth=1, relief='raised', focuscolor=NAVY, anchor='center')
        st.map('TButton',
               background=[('active',LBLUE_HOT),('pressed',LBLUE_HOT),('disabled','#33567a')],
               foreground=[('disabled','#9fb8d0'),('pressed',NAVY),('active',NAVY),('!disabled',NAVY)])
        st.configure('TMenubutton', background=LBLUE, foreground=NAVY, font=('Segoe UI',9,'bold'), arrowcolor=NAVY, padding=(8,4))
        st.map('TMenubutton', background=[('active',LBLUE_HOT)], foreground=[('!disabled',NAVY)])
        st.configure('TRadiobutton', background=NAVY, foreground=WHITE)
        st.map('TRadiobutton', foreground=[('!disabled',WHITE)], background=[('active',NAVY)])
        st.configure('TEntry', fieldbackground=WHITE, foreground=NAVY)
        st.configure('TCombobox', fieldbackground=WHITE, foreground=NAVY, arrowcolor=NAVY)
        st.map('TCombobox', fieldbackground=[('readonly',WHITE)], foreground=[('readonly',NAVY)])
        st.configure('Treeview', background=WHITE, foreground=NAVY, fieldbackground=WHITE, rowheight=22)
        st.configure('Treeview.Heading', background=NAVY, foreground=WHITE, font=('Segoe UI',9,'bold'))
        st.map('Treeview', background=[('selected',LBLUE)], foreground=[('selected',NAVY)])
        st.configure('TScrollbar', background=LBLUE, troughcolor=NAVY, arrowcolor=NAVY)
        self._lst_style=dict(bg=WHITE, fg=NAVY, selectbackground=LBLUE, selectforeground=NAVY, highlightthickness=1, highlightbackground=LBLUE)
        self._log_style=dict(bg=LOGBG, fg='#DCE8F5', insertbackground='#DCE8F5')

        top=ttk.Frame(root,padding=8); top.pack(fill='x')
        # Generic defaults - NO hardcoded credentials. Type any system's connection into the panels.
        self.src=self._conn(top,"SOURCE",'PostgreSQL','5432',""); self.src['frame'].grid(row=0,column=0,padx=6,sticky='n')
        self.tgt=self._conn(top,"TARGET",'PostgreSQL','5432',""); self.tgt['frame'].grid(row=0,column=1,padx=6,sticky='n')

        actf=ttk.LabelFrame(top,text="Activity / Status",padding=6); actf.grid(row=0,column=2,padx=6,sticky='nsew')
        self.act=tk.Text(actf,width=40,height=15,wrap='word',state='disabled',**self._log_style); self.act.pack(fill='both',expand=True)
        self.act.tag_configure('ok',foreground='#7CFFB0'); self.act.tag_configure('err',foreground='#FF8A8A')
        self.act.tag_configure('info',foreground='#9FD2FF'); self.act.tag_configure('hot',foreground='#FFD27C')
        top.columnconfigure(2,weight=1)

        mid=ttk.Frame(root,padding=(8,0)); mid.pack(fill='x')
        ttk.Label(mid,text="(use Connect / Disconnect on each panel)   Write mode:").pack(side='left')
        self.mode=tk.StringVar(value='append')
        ttk.Combobox(mid,textvariable=self.mode,values=['append','replace','fail'],width=8,state='readonly').pack(side='left')
        ttk.Button(mid,text="Map Schema",command=self.on_objects).pack(side='left',padx=(12,8))
        ttk.Button(mid,text="Map Columns...",command=self.on_map).pack(side='left',padx=4)
        cmpmb=ttk.Menubutton(mid,text="Compare  ▾")
        cmpmenu=tk.Menu(cmpmb,tearoff=0,bg='#102A4A',fg='#FFFFFF',activebackground='#60AAE6',activeforeground='#102A4A')
        cmpmenu.add_command(label="Object Compare  (data types)", command=lambda:self.on_compare('object'))
        cmpmenu.add_command(label="Code Compare  (procedures / views)", command=lambda:self.on_compare('code'))
        cmpmenu.add_separator()
        cmpmenu.add_command(label="Derive Column  (add computed column)", command=self.on_derive_column)
        cmpmb['menu']=cmpmenu; cmpmb.pack(side='left',padx=(12,0))
        dbmb=ttk.Menubutton(mid,text="Database  ▾")
        dbmenu=tk.Menu(dbmb,tearoff=0,bg='#102A4A',fg='#FFFFFF',activebackground='#60AAE6',activeforeground='#102A4A')
        dbmenu.add_command(label="Create Database", command=self.on_create_database)
        dbmenu.add_command(label="Create Schema", command=self.on_create_schema)
        dbmenu.add_separator()
        dbmenu.add_command(label="Migrate all object with data", command=lambda:self.on_migrate_database(True))
        dbmenu.add_command(label="Resume interrupted migration", command=self.on_resume_migration)
        dbmenu.add_separator()
        dbmenu.add_command(label="Import Oracle .dmp (impdp)", command=self.on_import_dmp)
        dbmb['menu']=dbmenu; dbmb.pack(side='left',padx=(8,0))
        # Missing Object / Column add - compare one table's columns and ALTER-add any missing on the target
        tk.Button(mid,text="Missing Object Add",command=self.on_missing_object,
                  bg='#7CFFB0',fg='#102A4A',activebackground='#9BFFC4',font=('Segoe UI',9,'bold'),
                  relief='raised',bd=2,padx=8).pack(side='left',padx=(12,0))
        # Incremental Migration - create ALL objects missing on the target (tables, functions, sequences,
        # types, indexes, constraints, triggers, views), skipping ones that already exist.
        tk.Button(mid,text="Incremental Migration",command=self.on_incremental_migration,
                  bg='#FFC24D',fg='#102A4A',activebackground='#FFD27C',font=('Segoe UI',9,'bold'),
                  relief='raised',bd=2,padx=8).pack(side='left',padx=(8,0))
        # Resume is still available under the Database menu; kept off the toolbar to reduce clutter.
        self.btnResume=tk.Button(mid,text="⟳ Resume Migration",command=self.on_resume_migration,
                                 bg='#FFD27C',fg='#102A4A',activebackground='#FFE0A0',font=('Segoe UI',9,'bold'),
                                 relief='raised',bd=2,padx=8)   # created but NOT packed (removed from toolbar)

        body=ttk.Frame(root,padding=8); body.pack(fill='both',expand=True)
        left=ttk.Frame(body); left.pack(side='left',fill='y')
        sfr=ttk.Frame(left); sfr.pack(side='left',fill='y',padx=(0,6))
        self.lblTables=ttk.Label(sfr,text="SOURCE objects (0):",foreground=LBLUE,font=('Segoe UI',9,'bold')); self.lblTables.pack(anchor='w')
        self.cbSrcSchema=ttk.Combobox(sfr,state='readonly',width=28,values=['(all schemas)']); self.cbSrcSchema.set('(all schemas)'); self.cbSrcSchema.pack(fill='x',pady=(0,2))
        self.cbSrcSchema.bind('<<ComboboxSelected>>', lambda e: self._on_schema_pick('SOURCE'))
        self.lst=tk.Listbox(sfr,selectmode='extended',width=30,height=26,exportselection=False,**self._lst_style); self.lst.pack(fill='y',expand=True)
        self.lst.bind('<<ListboxSelect>>', self.on_select)
        ttk.Button(sfr,text="Select All (source)",command=lambda:self.lst.select_set(0,'end')).pack(fill='x')
        tfr=ttk.Frame(left); tfr.pack(side='left',fill='y')
        self.lblTTables=ttk.Label(tfr,text="TARGET objects (0):",foreground=WHITE,font=('Segoe UI',9,'bold')); self.lblTTables.pack(anchor='w')
        self.cbTgtSchema=ttk.Combobox(tfr,state='readonly',width=28,values=['(all schemas)']); self.cbTgtSchema.set('(all schemas)'); self.cbTgtSchema.pack(fill='x',pady=(0,2))
        self.cbTgtSchema.bind('<<ComboboxSelected>>', lambda e: self._on_schema_pick('TARGET'))
        self.tlst=tk.Listbox(tfr,selectmode='extended',width=30,height=26,exportselection=False,**self._lst_style); self.tlst.pack(fill='y',expand=True)
        self.tlst.bind('<<ListboxSelect>>', self.on_select_target)
        ttk.Button(tfr,text="Load Target objects",command=self.on_load_target).pack(fill='x')

        right=ttk.Frame(body); right.pack(side='left',fill='both',expand=True,padx=(8,0))
        self.lblCount=ttk.Label(right,text="Selected: (none)   Rows: -",font=('Segoe UI',10,'bold'),foreground=LBLUE); self.lblCount.pack(anchor='w')
        ttk.Button(right,text="Count & Show ALL data (selected table)",command=self.on_show_all).pack(anchor='w',pady=2)
        ttk.Label(right,text=f"Data (click a table = first {PREVIEW_ROWS} rows; button above = all rows, headers shown):").pack(anchor='w')
        pvwrap=ttk.Frame(right); pvwrap.pack(fill='both',expand=True)
        self.tree=ttk.Treeview(pvwrap,show='headings',height=14)
        vs=ttk.Scrollbar(pvwrap,orient='vertical',command=self.tree.yview); hs=ttk.Scrollbar(pvwrap,orient='horizontal',command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set,xscrollcommand=hs.set)
        self.tree.grid(row=0,column=0,sticky='nsew'); vs.grid(row=0,column=1,sticky='ns'); hs.grid(row=1,column=0,sticky='ew')
        pvwrap.rowconfigure(0,weight=1); pvwrap.columnconfigure(0,weight=1)
        ttk.Label(right,text="Log:").pack(anchor='w')
        self.log=tk.Text(right,wrap='none',height=8,**self._log_style); self.log.pack(fill='x')

        self.status=ttk.Label(root,text="Ready.",anchor='w',relief='sunken'); self.status.pack(fill='x')
        self.root.after(150,self._drain)
        if not selftest:
            self._load_conns()   # prefill the last-used connections (host/port/db/user/engine - never the password)
            self._log("Ready. Configure SOURCE+TARGET, Test, Load Objects. Click an object to preview its rows.")
            self.root.after(300, self._check_resume_banner)   # show Resume if a prior migration was interrupted

    # ---------- resume-after-interruption ----------
    def _resume_file(self):
        try: base=os.path.dirname(os.path.abspath(__file__))
        except Exception: base=os.getcwd()
        return os.path.join(base, '_resume_state.json')
    def _save_resume(self, d):
        try:
            import json
            with open(self._resume_file(),'w',encoding='utf-8') as f: json.dump(d,f)
        except Exception: pass
    def _load_resume(self):
        try:
            import json
            with open(self._resume_file(),encoding='utf-8') as f: return json.load(f)
        except Exception: return None
    def _clear_resume(self):
        try: os.remove(self._resume_file())
        except Exception: pass
    # ---------- remember last-used connections (NEVER the password) ----------
    def _conns_file(self):
        try: base=os.path.dirname(os.path.abspath(__file__))
        except Exception: base=os.getcwd()
        return os.path.join(base, '_last_conn.json')
    def _save_conns(self):
        try:
            import json
            keep=('engine','host','port','db','user','file')
            def grab(side): return {k:(side['vars'][k].get() if k in side['vars'] else '') for k in keep}
            with open(self._conns_file(),'w',encoding='utf-8') as f:
                json.dump({'src':grab(self.src),'tgt':grab(self.tgt)}, f)
        except Exception: pass
    def _load_conns(self):
        try:
            import json
            with open(self._conns_file(),encoding='utf-8-sig') as f: d=json.load(f)   # utf-8-sig tolerates a BOM
            for side,key in ((self.src,'src'),(self.tgt,'tgt')):
                for k,val in (d.get(key,{}) or {}).items():
                    if k in side['vars'] and val: side['vars'][k].set(val)
            self._log("Loaded last-used connection details (enter passwords to connect).")
        except Exception: pass
    def _check_resume_banner(self):
        # Resume button is no longer on the toolbar; just note an interrupted job in the log.
        rec=self._load_resume()
        try:
            if rec and rec.get('status')=='running':
                self._log(f"An earlier migration '{rec.get('source_db')} -> {rec.get('target_db')}' did not finish. "
                          f"Use Database menu -> 'Resume interrupted migration' to continue it.")
        except Exception: pass

    def on_missing_object(self):
        sc=self._cfg(self.src); tc=self._cfg(self.tgt)
        if _engine_family(tc['engine'])!='postgres':
            self._popinfo("Missing Object Add","This needs a PostgreSQL DESTINATION (it runs ALTER TABLE ... ADD COLUMN)."); return
        # prefill from the currently-selected source/target objects, if any
        ps=self.lst.get(self.lst.curselection()[-1]) if self.lst.curselection() else ''
        pt=self.tlst.get(self.tlst.curselection()[-1]) if self.tlst.curselection() else ''
        if ps and ':' in ps: ps=_dump_objname(ps)          # de-label a dump entry
        if not pt and ps: pt=ps                             # default: same name on target
        MissingColumnDialog(self.root, self, sc, tc, default_src=ps, default_tgt=pt)

    def _ask_incremental_schema(self, sc, default=None):
        """Modal dialog with a SCHEMA dropdown for Incremental Migration.
        Returns the chosen schema string, '(all schemas)', or None if cancelled."""
        import tkinter as tk
        from tkinter import ttk
        # load schemas from the SOURCE (falls back gracefully if it can't connect)
        try: names=get_db_schemas(sc)
        except Exception: names=[]
        values=['(all schemas)']+names
        dlg=tk.Toplevel(self.root); dlg.title("Incremental Migration"); dlg.transient(self.root)
        dlg.configure(bg='#1E1E1E'); dlg.resizable(False, False)
        try:
            ico=os.path.join(os.path.dirname(os.path.abspath(__file__)),"hmh.ico")
            if os.path.exists(ico): dlg.iconbitmap(ico)
        except Exception: pass
        result={'v':None}
        wrap=tk.Frame(dlg, bg='#1E1E1E', padx=18, pady=16); wrap.pack(fill='both', expand=True)
        tk.Label(wrap, text="Incremental Migration - create every MISSING object on the target",
                 bg='#1E1E1E', fg='#E6E6E6', font=('Segoe UI',10,'bold'), justify='left').pack(anchor='w')
        tk.Label(wrap, text=(f"tables, functions/procedures, sequences, types, indexes, constraints,\n"
                             f"triggers, views.   Existing objects are SKIPPED (dependency order handled).\n\n"
                             f"'{sc.get('db')}'  ->  '{self._cfg(self.tgt).get('db')}'   (objects only, no data)"),
                 bg='#1E1E1E', fg='#B8B8B8', font=('Segoe UI',9), justify='left').pack(anchor='w', pady=(6,12))
        row=tk.Frame(wrap, bg='#1E1E1E'); row.pack(fill='x')
        tk.Label(row, text="Schema:", bg='#1E1E1E', fg='#E6E6E6', font=('Segoe UI',9,'bold')).pack(side='left')
        cb=ttk.Combobox(row, state='readonly', width=34, values=values); cb.pack(side='left', padx=(8,0))
        cb.set(default if (default in values) else '(all schemas)')
        hint=tk.Label(wrap, text="Pick one schema, or '(all schemas)' to sync the whole database.",
                      bg='#1E1E1E', fg='#8A8A8A', font=('Segoe UI',8)).pack(anchor='w', pady=(4,14))
        btns=tk.Frame(wrap, bg='#1E1E1E'); btns.pack(fill='x')
        def ok():  result['v']=cb.get(); dlg.destroy()
        def no():  result['v']=None;    dlg.destroy()
        tk.Button(btns, text="Proceed", command=ok, bg='#2E7D32', fg='white',
                  activebackground='#1B5E20', activeforeground='white', relief='flat',
                  font=('Segoe UI',9,'bold'), padx=18, pady=5).pack(side='right')
        tk.Button(btns, text="Cancel", command=no, bg='#3A3A3A', fg='#E6E6E6',
                  activebackground='#4A4A4A', activeforeground='white', relief='flat',
                  font=('Segoe UI',9), padx=18, pady=5).pack(side='right', padx=(0,8))
        dlg.bind('<Return>', lambda e: ok()); dlg.bind('<Escape>', lambda e: no())
        dlg.update_idletasks()
        try:
            x=self.root.winfo_rootx()+(self.root.winfo_width()-dlg.winfo_width())//2
            y=self.root.winfo_rooty()+(self.root.winfo_height()-dlg.winfo_height())//3
            dlg.geometry(f"+{max(0,x)}+{max(0,y)}")
        except Exception: pass
        dlg.grab_set(); cb.focus_set(); self.root.wait_window(dlg)
        return result['v']

    def on_incremental_migration(self):
        """Create EVERY object that is missing on the target (tables, functions/procedures, sequences, types,
        indexes, constraints, triggers, views) - existing objects are skipped. Objects only, no data."""
        sc=self._cfg(self.src); tc=self._cfg(self.tgt)
        if _engine_family(sc['engine'])!='postgres' or _engine_family(tc['engine'])!='postgres':
            self._popinfo("Incremental Migration","Incremental migration needs a PostgreSQL SOURCE and a PostgreSQL TARGET."); return
        cur=self.cbSrcSchema.get()
        # ask the user which schema (dropdown) - default to the source panel's current schema
        choice=self._ask_incremental_schema(sc, default=cur)
        if choice is None:
            self._log("Incremental migration cancelled."); return
        schemas=None if choice=='(all schemas)' else [choice]
        scope_txt=(f"schema '{choice}'" if schemas else "ALL schemas")
        import time, threading
        dbname=f"{sc.get('db')} -> {tc.get('db')} [{scope_txt}]"
        cancel_event=threading.Event(); proc_holder={}
        def on_cancel(): cancel_event.set(); self._log("** incremental cancel requested **")
        def on_stop():
            cancel_event.set(); p=proc_holder.get('p')
            if p:
                try: p.kill()
                except Exception: pass
        def on_resolve(errors):
            def rjob(): pw.log(f"=== Resolve: {self._resolve_migration_errors(tc, errors, pw.log)} fix(es) applied. ===")
            self._run(rjob)
        starter={'f':None}
        pw=ProgressWindow(self.root, f"Incremental Migration - {dbname}", on_cancel=on_cancel, on_resolve=on_resolve,
                          on_stop=on_stop, on_start=lambda:(starter['f'] and starter['f']()))
        st={'start':time.time(),'fin':True,'running':False}
        def fmt(sec):
            sec=int(max(0,sec)); h=sec//3600; m=(sec%3600)//60; s=sec%60
            return (f"{h}h {m:02d}m" if h else (f"{m}m {s:02d}s" if m else f"{s}s"))
        def plog(m): self.root.after(0, lambda x=m: pw.log(x)); self._log(m)
        def tick():
            if st['fin']: return
            pw.set_time(f"Elapsed {fmt(time.time()-st['start'])}   |   comparing + creating missing objects ...")
            self.root.after(1000, tick)
        def job():
            plog(f"=== INCREMENTAL MIGRATION: compare {scope_txt} then create ONLY missing objects ({sc.get('db')} -> {tc.get('db')}) ===")
            ok=pg_incremental(sc, tc, tc['db'], schemas, plog, cancel=lambda: cancel_event.is_set(),
                              proc_holder=proc_holder)
            st['fin']=True; st['running']=False
            if cancel_event.is_set():
                self.root.after(0, lambda: pw.done("■  Incremental migration cancelled", False))
            elif ok:
                self.root.after(0, lambda: pw.done("✔  Incremental migration finished - only missing objects created, existing left untouched", True))
            else:
                self.root.after(0, lambda: pw.done("✘  Some missing objects failed (cross-schema dependency) - see log / Resolve", False))
        def do_start():
            if st['running']: self._log("An incremental migration is already running in this window."); return
            st['running']=True; cancel_event.clear(); proc_holder.clear(); st.update({'start':time.time(),'fin':False})
            def ui():
                pw.errors.clear(); pw.errlbl.config(text="Errors: 0", fg='#7CFFB0')
                pw.status.config(text="Working ...", foreground='#60AAE6'); pw.log("\n=== START incremental migration ===")
                pw.set_time("Elapsed 00:00   |   connecting ...")
            self.root.after(0, ui); self.root.after(300, tick); self._run(job)
        starter['f']=do_start; do_start()

    def on_resume_migration(self):
        rec=self._load_resume()
        if not rec or rec.get('status')!='running':
            self._popinfo("Resume Migration","No interrupted migration to resume.\n(one is saved automatically while a 'Migrate all object with data' runs.)"); return
        # rebuild source/target configs from the saved job; take passwords from the current panels
        scur=self._cfg(self.src); tcur=self._cfg(self.tgt)
        src=dict(rec.get('src',{})); src['pwd']=scur.get('pwd',''); src['file']=''
        tgt=dict(rec.get('tgt',{})); tgt['pwd']=tcur.get('pwd',''); tgt['file']=''
        source_db=rec.get('source_db'); target_db=rec.get('target_db'); with_data=rec.get('with_data',True)
        if not src.get('pwd') or not tgt.get('pwd'):
            self._popinfo("Resume Migration",
                f"Resuming '{source_db} -> {target_db}'.\n\nEnter the SOURCE and TARGET passwords in the connection panels first (they are not saved), then click Resume again."); return
        if not self._popask("Resume Migration",
            f"Resume the interrupted migration?\n\n'{source_db}'  ->  '{target_db}'\n\n"
            "It will keep tables already loaded and copy only the ones still missing."):
            return
        self._start_resume_migration(src, tgt, source_db, target_db, with_data)

    def _start_resume_migration(self, src, tgt, source_db, target_db, with_data):
        import time, threading
        dbname=f"{source_db} -> {target_db}"
        self._log(f"RESUMING migration: {dbname} ...")
        cancel_event=threading.Event(); proc_holder={}
        def on_cancel(): cancel_event.set(); self._log("** Resume cancel requested ... **")
        def on_stop():
            cancel_event.set()
            p=proc_holder.get('p')
            if p:
                try: p.kill()
                except Exception: pass
            self._log("** STOP - killing running pg process ... **")
        def on_resolve(errors):
            ntgt=dict(tgt); ntgt['db']=target_db
            def rjob(): pw.log(f"=== Resolve: {self._resolve_migration_errors(ntgt, errors, pw.log)} fix(es) applied. ===")
            self._run(rjob)
        starter={'f':None}
        pw=ProgressWindow(self.root, f"Resume Migration - {dbname}", on_cancel=on_cancel, on_resolve=on_resolve,
                          on_stop=on_stop, on_start=lambda:(starter['f'] and starter['f']()))
        st={'start':time.time(),'fin':True,'running':False}
        def fmt(sec):
            sec=int(max(0,sec)); h=sec//3600; m=(sec%3600)//60; s=sec%60
            return (f"{h}h {m:02d}m" if h else (f"{m}m {s:02d}s" if m else f"{s}s"))
        def progress(i,total,t):
            self.root.after(0, lambda: (pw.set_time(f"Elapsed {fmt(time.time()-st['start'])}   |   table {i}/{total}"),
                                        pw.status.config(text=f"copying {t[:80]}")))
        def plog(m): self.root.after(0, lambda x=m: pw.log(x)); self._log(m)
        def tick():
            if st['fin']: return
            pw.set_time(f"Elapsed {fmt(time.time()-st['start'])}   |   scanning tables ...")
            self.root.after(1000, tick)
        def job():
            ok=migrate_database_resume(src, tgt, target_db, with_data, plog,
                                       cancel=lambda: cancel_event.is_set(), progress=progress, proc_holder=proc_holder)
            st['fin']=True; st['running']=False
            if ok and not cancel_event.is_set():
                self._clear_resume()
                self.root.after(0, lambda: (pw.done("✔  Resume finished - migration complete", True),
                                            self._check_resume_banner()))
            elif cancel_event.is_set():
                self.root.after(0, lambda: pw.done("■  Resume stopped (progress kept - click Start Migration to continue)", False))
            else:
                self.root.after(0, lambda: pw.done("✘  Resume did not complete - see log (or Start Migration to retry)", False))
        def do_start():
            if st['running']:
                self._log("A resume is already running in this window."); return
            st['running']=True; cancel_event.clear(); proc_holder.clear()
            st.update({'start':time.time(),'fin':False})
            def ui():
                pw.errors.clear(); pw.errlbl.config(text="Errors: 0", fg='#7CFFB0')
                pw.status.config(text="Working ...", foreground='#60AAE6')
                pw.log("\n=== START resume ===")
                pw.set_time("Elapsed 00:00   |   scanning tables ...")
            self.root.after(0, ui)
            self.root.after(300, tick)
            self._run(job)
        starter['f']=do_start
        do_start()   # auto-start; the Start Migration button re-runs it

    def _conn(self,parent,title,deng,dport,dpwd=''):
        f=ttk.LabelFrame(parent,text=title,padding=6); v={}
        ttk.Label(f,text="Engine").grid(row=0,column=0,sticky='w')
        v['engine']=tk.StringVar(value=deng)
        ttk.Combobox(f,textvariable=v['engine'],values=ALL_ENGINES,width=16,state='readonly').grid(row=0,column=1,sticky='w')
        for i,(lab,key,dv) in enumerate([('Host','host','localhost'),('Port','port',dport),('Database/Service','db',''),('User','user',''),('Password','pwd',dpwd)],start=1):
            ttk.Label(f,text=lab).grid(row=i,column=0,sticky='w')
            v[key]=tk.StringVar(value=dv)
            ttk.Entry(f,textvariable=v[key],width=34,show=('*' if key=='pwd' else '')).grid(row=i,column=1,sticky='w')
        ttk.Label(f,text="File (CSV/Excel/Dump)").grid(row=6,column=0,sticky='w')
        v['file']=tk.StringVar(value='')
        ttk.Entry(f,textvariable=v['file'],width=34).grid(row=6,column=1,sticky='w')
        ttk.Button(f,text="Browse",command=lambda:v['file'].set(filedialog.askopenfilename(filetypes=[('Data / Dump','*.csv *.xlsx *.xls *.dmp *.dump *.backup *.sql'),('All files','*.*')]) or v['file'].get())).grid(row=6,column=2)
        bf=ttk.Frame(f); bf.grid(row=7,column=0,columnspan=3,pady=(8,0),sticky='w')
        ttk.Button(bf,text="Connect",width=13,command=lambda t=title:self.connect_side(t)).pack(side='left',padx=2)
        ttk.Button(bf,text="Disconnect",width=13,command=lambda t=title:self.disconnect_side(t)).pack(side='left',padx=2)
        return {'frame':f,'vars':v}

    def _cfg(self,side):
        c={k:var.get() for k,var in side['vars'].items()}
        if c.get('engine')=='SQL File': c['engine']='Dump File'   # 'SQL File' = a plain .sql text dump; handled like Dump File
        return c
    def _log(self,m): self.q.put(m)
    def _act_tag(self,m):
        low=m.lower()
        if any(w in low for w in ('error','fail','fatal','cannot','denied','refused','not found','no connection')): return 'err'
        if any(w in low for w in ('connected ok','done','finished','wrote ','created','loaded ','saved','ok -','migration')): return 'ok'
        if any(w in low for w in ('staged','click','migrate')): return 'hot'
        return 'info'
    def _drain(self):
        try:
            while True:
                m=self.q.get_nowait()
                self.log.insert('end',m+"\n"); self.log.see('end')
                self.act.configure(state='normal'); self.act.insert('end',m+"\n",self._act_tag(m)); self.act.see('end'); self.act.configure(state='disabled')
        except queue.Empty: pass
        except Exception: pass   # never let a transient UI error (e.g. after sleep/resume) kill the log loop
        try: self.root.after(150,self._drain)
        except Exception: pass
    def _run(self,fn): threading.Thread(target=lambda:self._safe(fn),daemon=True).start()
    def _safe(self,fn):
        try: fn()
        except Exception as ex: self._log("ERROR: "+str(ex)); self._log(traceback.format_exc())
    def _on_tk_error(self, exc, val, tb):
        # a GUI callback threw (often a transient error right after the laptop wakes from sleep) ->
        # log it quietly and keep running, instead of the default crash-traceback dialog.
        try:
            msg=str(val) or exc.__name__
            self._log("UI note (recovered): "+msg)
            low=msg.lower()
            if any(w in low for w in ('closed','reset','broken pipe','timeout','ssl','connection')):
                self._log("  (a connection dropped - likely the laptop slept or the tunnel blipped. "
                          "Just click Connect / retry the action; connections are re-opened automatically.)")
        except Exception: pass
    def _popask(self, title, msg):
        w=tk.Toplevel(self.root); w.withdraw(); w.attributes('-topmost', True)
        try: return messagebox.askyesno(title, msg, parent=w)
        finally: w.destroy()
    def _popinfo(self, title, msg):
        w=tk.Toplevel(self.root); w.withdraw(); w.attributes('-topmost', True)
        try: messagebox.showinfo(title, msg, parent=w)
        finally: w.destroy()

    def on_test(self):
        def job():
            for nm,side in (('SOURCE',self.src),('TARGET',self.tgt)):
                c=self._cfg(side)
                if is_file_engine(c['engine']):
                    ok=bool(c.get('file')) and os.path.exists(c['file'])
                    self._log(f"{nm} ({c['engine']}): {'OK file exists' if ok else 'file not set/found'}")
                else:
                    try:
                        from sqlalchemy import text
                        e=make_engine(c)
                        with e.connect() as con: con.execute(text("SELECT 1"))
                        e.dispose(); self._log(f"{nm} ({c['engine']}): OK")
                    except Exception as ex: self._log(f"{nm} ({c['engine']}): FAIL - {ex}")
            self.root.after(0, self.on_load)          # auto-load source objects
            self.root.after(0, self.on_load_target)   # auto-load target objects
        self._run(job)

    def on_disconnect(self):
        self.lst.delete(0,'end'); self.tlst.delete(0,'end')
        self.lblTables.config(text="SOURCE objects (0):"); self.lblTTables.config(text="TARGET objects (0):")
        self.tree.delete(*self.tree.get_children()); self.tree['columns']=()
        self.lblCount.config(text="Selected: (none)   Rows: -")
        self.maps.clear()
        self.status.config(text="Disconnected. Click 'Test Connections' to reconnect.")
        self._log("Disconnected - cleared loaded objects, preview and saved mappings. (Connections are opened per-operation and closed immediately, so nothing stays open.)")

    def connect_side(self, which):
        side = self.src if which=='SOURCE' else self.tgt
        cfg = self._cfg(side)
        def job():
            if is_file_engine(cfg['engine']):
                ok = bool(cfg.get('file')) and os.path.exists(cfg['file'])
                self._log(f"{which} ({cfg['engine']}): {'OK - file exists' if ok else 'file not set/found'}")
                if not ok: return
            else:
                # blank required fields are the #1 'can't connect' cause -> check them first, with a clear popup
                missing=[lab for lab,k in [('Host','host'),('Port','port'),('Database/Service','db'),('User','user')]
                         if not str(cfg.get(k,'')).strip()]
                if not str(cfg.get('pwd','')).strip(): missing.append('Password')
                if missing:
                    msg=f"Fill in the {which} connection - missing: "+", ".join(missing)+".\n(Passwords are not saved between sessions - re-enter it.)"
                    self._log(f"{which}: {msg}")
                    self.root.after(0, lambda mm=msg: self._popinfo("Connect", mm)); return
                try:
                    from sqlalchemy import text
                    e=make_engine(cfg)
                    with e.connect() as con: con.execute(text("SELECT 1"))
                    e.dispose(); self._log(f"{which} ({cfg['engine']}): connected OK")
                    self._save_conns()                    # remember this working connection (no password)
                except Exception as ex:
                    emsg=str(ex); m=emsg.lower(); u=cfg.get('user',''); db=cfg.get('db',''); host=cfg.get('host','')
                    self._log(f"{which} ({cfg['engine']}): FAIL - {emsg.splitlines()[0][:200]}")
                    hint=""
                    if 'password authentication failed' in m:
                        hint=f"Password authentication failed - check the USER and PASSWORD for '{which}' (both are case-sensitive)."
                    elif 'no password' in m:
                        hint=f"No password supplied - type the PASSWORD in the {which} panel (not saved between sessions)."
                    elif 'database' in m and 'does not exist' in m:
                        hint=f"Database '{db}' does not exist on this server. Check the Database/Service name" + (f" - try lowercase '{db.lower()}'" if db and db!=db.lower() else "")+"."
                    elif 'role' in m and 'does not exist' in m:
                        hint=f"User/role '{u}' does not exist on this server" + (f" - try lowercase '{u.lower()}'" if u and u!=u.lower() else "")+"."
                    elif any(w in m for w in ('timeout','timed out','could not connect','connection refused','could not translate host','network is unreachable','no route','name or service','operationalerror')):
                        hint=(f"Cannot reach the server at {host}:{cfg.get('port')}.\n"
                              "- Private AWS Aurora/RDS? Connect via your SSM tunnel: set Host to '127.0.0.1' (or 'localhost') and the tunnel's LOCAL port (e.g. 5432).\n"
                              "- Otherwise verify the host/port, that the VPN/tunnel is up, and the DB is running.")
                    elif 'ssl' in m:
                        hint="The server may require SSL (Aurora usually allows non-SSL; if enforced, an SSL connection option is needed)."
                    else:
                        hint="Check the host, port, database, user and password. If it's a private Aurora/RDS endpoint, use the SSM tunnel (Host 127.0.0.1)."
                    self._log("  HINT: "+hint.replace(chr(10),"  "))
                    self.root.after(0, lambda h=hint: self._popinfo(f"{which} connection FAILED", h))
                    return
            if is_file_engine(cfg['engine']):
                self.root.after(0, self.on_load if which=='SOURCE' else self.on_load_target)   # files: no schema
            else:
                self.root.after(0, lambda: self._populate_schemas(which))   # DB: fill schema dropdown + load
            self.root.after(0, lambda: self.status.config(text=f"{which} connected."))
        self._run(job)

    def disconnect_side(self, which):
        cb = self.cbSrcSchema if which=='SOURCE' else self.cbTgtSchema
        cb['values']=['(all schemas)']; cb.set('(all schemas)')
        if which=='SOURCE':
            self.lst.delete(0,'end'); self.lblTables.config(text="SOURCE objects (0):"); self.maps.clear()
        else:
            self.tlst.delete(0,'end'); self.lblTTables.config(text="TARGET objects (0):")
        self.tree.delete(*self.tree.get_children()); self.tree['columns']=()
        self.lblCount.config(text="Selected: (none)   Rows: -")
        self.status.config(text=f"{which} disconnected.")
        self._log(f"{which} disconnected - list cleared. (No live socket is held; connections are opened per-operation.)")

    def on_load(self):
        if not is_file_engine(self._cfg(self.src)['engine']):
            self._populate_schemas('SOURCE'); return    # DB: fill dropdown + load
        def job():
            c=self._cfg(self.src); self._log("Loading source objects...")
            objs=list_source_objects(c)
            if c['engine']=='Dump File' and not objs:
                k=dump_kind(c.get('file',''))
                if k=='binary': self._log("Binary Oracle Data Pump .dmp: row data can ONLY be read by Oracle impdp. To read its STRUCTURE here, put an extracted DDL .sql NEXT TO the .dmp (same folder), e.g. run:  impdp user/pass directory=DATA_PUMP_DIR dumpfile="+os.path.basename(c.get('file',''))+" sqlfile="+os.path.splitext(os.path.basename(c.get('file','')))[0]+"_ddl.sql  -- then reselect the .dmp (the tool auto-reads the companion DDL). For DATA: impdp into Oracle and use Oracle as the SOURCE engine.")
                elif k=='missing': self._log("Dump file not found.")
                else: self._log("No objects detected in the dump.")
            def fill():
                self.lst.delete(0,'end')
                if objs: self.lst.insert('end', *objs)   # batch insert (fast for large schemas)
                self.lblTables.config(text=f"SOURCE objects ({len(objs)}):")
            self.root.after(0,fill)
            self._log(f"Loaded {len(objs)} SOURCE objects.")
        self._run(job)

    def on_load_target(self):
        c=self._cfg(self.tgt)
        if is_file_engine(c['engine']): self._log("TARGET is a file - no object list."); return
        self._populate_schemas('TARGET')    # DB: fill dropdown + load

    def _side_widgets(self, which):
        if which=='SOURCE': return self._cfg(self.src), self.lst, self.lblTables, self.cbSrcSchema
        return self._cfg(self.tgt), self.tlst, self.lblTTables, self.cbTgtSchema

    def _populate_schemas(self, which):
        """After connect: fill this side's schema dropdown, then load all objects."""
        cfg,_,_,cb = self._side_widgets(which)
        if is_file_engine(cfg['engine']): return
        def job():
            self._log(f"Loading {which} schema list...")
            schemas=get_db_schemas(cfg)
            def fill():
                cb['values']=['(all schemas)']+schemas
                cb.set('(all schemas)')
            self.root.after(0, fill)
            self.root.after(0, lambda: self._load_objects(which, ''))   # default: load all
        self._run(job)

    def _on_schema_pick(self, which):
        """User picked a schema in the dropdown -> reload that schema's objects."""
        _,_,_,cb = self._side_widgets(which)
        v=cb.get(); schema='' if (not v or v=='(all schemas)') else v
        self._load_objects(which, schema)

    def _load_objects(self, which, schema):
        cfg,lst,lbl,_ = self._side_widgets(which)
        def job():
            if is_file_engine(cfg['engine']): objs=list_source_objects(cfg)
            elif schema: objs=list_schema_objects(cfg, schema)
            else: objs=list_source_objects(cfg)
            def fill():
                lst.delete(0,'end')
                if objs: lst.insert('end', *objs)        # batch insert (fast even for 11k+ objects)
                lbl.config(text=f"{which} objects ({len(objs)})"+(f" [schema: {schema}]" if schema else "")+":")
            self.root.after(0, fill)
            self._log(f"Loaded {len(objs)} {which} objects"+(f" from schema '{schema}'." if schema else "."))
        self._run(job)

    def on_select_target(self,evt=None):
        sel=self.tlst.curselection()
        if not sel: return
        name=self.tlst.get(sel[-1]); c=self._cfg(self.tgt)
        def job():
            try:
                cnt=get_count(c,name); df=get_preview(c,name)
                def show():
                    self.lblCount.config(text=f"[TARGET] {name}   Rows: {cnt}")
                    self._fill_tree(df)
                self.root.after(0,show)
                self._log(f"TARGET selected: {name} ({cnt} rows)")
            except Exception as ex: self._log(f"target preview {name}: {ex}")
        self._run(job)

    def _fill_tree(self, df):
        self.tree.delete(*self.tree.get_children())
        if df is None or len(df.columns)==0: self.tree['columns']=(); return
        cols=[str(x) for x in df.columns]; self.tree['columns']=cols
        for col in cols:
            self.tree.heading(col,text=col); self.tree.column(col,width=120,stretch=False)
        for _,row in df.iterrows():
            self.tree.insert('','end',values=[('' if v is None else str(v)) for v in row.tolist()])

    def on_select(self,evt=None):
        sel=self.lst.curselection()
        if not sel: return
        name=self.lst.get(sel[-1]); c=self._cfg(self.src)
        if c['engine']=='Dump File':
            def jobd():
                import pandas as pd
                obj=_dump_objname(name); cols=dump_table_columns(c['file'], obj)
                df=pd.DataFrame({'COLUMN_NAME':cols}) if cols else None
                def show():
                    self.lblCount.config(text=f"Selected: {obj}   Columns: {len(cols)}  (dump structure - no row data)")
                    self._fill_tree(df)
                self.root.after(0,show)
            self._run(jobd); return
        def job():
            try:
                cnt=get_count(c,name); df=get_preview(c,name)
                def show():
                    self.lblCount.config(text=f"Selected: {name}   Rows: {cnt if cnt is not None else 'n/a (dump - restore to a DB to view data)'}")
                    self._fill_tree(df)
                self.root.after(0,show)
                self._log(f"SOURCE selected: {name} ({cnt} rows)")
            except Exception as ex:
                self._log(f"preview {name}: {ex}")
        self._run(job)

    def on_show_all(self):
        sel=self.lst.curselection()
        if not sel: self._log("Select a table first."); return
        name=self.lst.get(sel[-1]); c=self._cfg(self.src)
        if c['engine']=='Dump File':
            def jobd():
                import pandas as pd
                obj=_dump_objname(name); cols=dump_table_columns(c['file'], obj)
                df=pd.DataFrame({'COLUMN_NAME':cols}) if cols else None
                def show():
                    self.lblCount.config(text=f"Selected: {obj}   Columns: {len(cols)}  (dump structure - no row data)")
                    self._fill_tree(df)
                self.root.after(0,show)
                self._log(f"{obj}: {len(cols)} columns parsed from the dump DDL. (No row data - dumps hold structure; restore to a DB to see data.)")
            self._run(jobd); return
        def job():
            try:
                self._log(f"Counting + loading ALL rows of {name} ...")
                cnt=get_count(c,name); df=get_preview(c,name,MAX_SHOW)
                shown = 0 if df is None else len(df)
                def show():
                    extra = f"   (showing {shown}{' - capped at '+str(MAX_SHOW) if cnt and cnt>MAX_SHOW else ''})"
                    self.lblCount.config(text=f"Selected: {name}   Rows: {cnt}{extra}")
                    self._fill_tree(df)
                self.root.after(0,show)
                self._log(f"{name}: total rows={cnt}, displayed {shown}.")
            except Exception as ex:
                self._log(f"show all {name}: {ex}")
        self._run(job)

    def _selected(self):
        sel=[self.lst.get(i) for i in self.lst.curselection()]
        return sel if sel else [self.lst.get(i) for i in range(self.lst.size())]

    def on_objects(self):
        sc=self._cfg(self.src); tc=self._cfg(self.tgt)
        # Dump source -> restore whatever is selected
        if sc['engine']=='Dump File':
            names=self._selected()
            if not names: self._log("No objects."); return
            def jobd(): self._log("=== MIGRATE OBJECT (dump restore) ==="); migrate_objects(sc,tc,names,None,self._log); self._log("=== migration finished ===")
            self._run(jobd); return
        # File source (CSV/Excel) -> pick target schema, migrate the selected file table(s)
        if is_file_engine(sc['engine']):
            names=self._selected()
            if not names: self._log("No objects."); return
            def prepf():
                schemas=get_db_schemas(tc)
                def uif():
                    dlg=SchemaPickDialog(self.root, schemas, with_migrate=True)
                    if dlg.result is None: self._log("Migrate OBJECTS cancelled."); return
                    schema=dlg.result or None
                    def job(): self._log("=== MIGRATE OBJECT ==="); migrate_objects(sc,tc,names,schema,self._log); self._log("=== migration finished ===")
                    self._run(job)
                self.root.after(0, uif)
            self._run(prepf); return
        # DB source -> schema dropdown -> object dropdown ('(Select All Objects)' on top)
        def obj_loader(schema, setobjs):
            def jl():
                try: objs=list_schema_objects(sc, schema)
                except Exception as ex: objs=[]; self._log(f"load objects of {schema}: {ex}")
                self.root.after(0, lambda: setobjs(objs))
            self._run(jl)
        def check_cb(schema, names_list, cb):
            def cjob():
                from sqlalchemy import inspect
                te=make_engine(tc); res=[]; vcache={}
                try:
                    insp=inspect(te)
                    for full in names_list:
                        s,t=split_obj(full); ts=s or schema
                        if ts not in vcache:
                            try: vcache[ts]=set(insp.get_view_names(schema=ts))
                            except Exception: vcache[ts]=set()
                        try: ex=insp.has_table(t, schema=ts) or (t in vcache[ts])
                        except Exception: ex=False
                        res.append((full, ex))
                finally: te.dispose()
                self.root.after(0, lambda: cb(res))
            self._run(cjob)
        def dtype_cb(schema, obj):
            def jl():
                from sqlalchemy import inspect
                s,t=split_obj(obj)
                try: cols=get_columns_any(sc, obj)        # [{'name','type'}]
                except Exception as ex: self._log(f"read columns of {obj}: {ex}"); return
                if not cols: self._log(f"No columns for {obj}."); return
                tdial=_dialect_for(tc['engine']); rows=[]
                for c in cols:
                    st=c['type']; src=str(st)
                    try: tgt=str(st.compile(dialect=tdial)); status='supported'
                    except Exception: tgt=''; status='NOT supported'
                    rows.append({'col':c['name'],'src':src,'tgt':tgt,'status':status})
                pk=[]
                try:
                    se=make_engine(sc); pk=(inspect(se).get_pk_constraint(t, schema=s) or {}).get('constrained_columns',[]) or []; se.dispose()
                except Exception: pk=[]
                def uigrid():
                    dlg=DataTypeEditDialog(self.root, f"Data types:  {obj}   ->   {tc['engine']}", rows, pk)
                    if dlg.result is None: self._log("Data type edit cancelled."); return
                    coltypes=dlg.result
                    def cjob():
                        from sqlalchemy import text
                        te=make_engine(tc)
                        try:
                            if s:
                                try:
                                    with te.begin() as c0: c0.execute(text(f'CREATE SCHEMA IF NOT EXISTS "{s}"'))
                                except Exception: pass
                            coldefs=",\n  ".join(f'"{c}" {ty}' for c,ty in coltypes)
                            pkclause=(",\n  PRIMARY KEY (" + ", ".join('"'+p+'"' for p in pk) + ")") if pk else ""
                            qn=f'"{s}"."{t}"' if s else f'"{t}"'
                            ddl=f"CREATE TABLE IF NOT EXISTS {qn} (\n  {coldefs}{pkclause}\n)"
                            self._log(f"=== CREATE TABLE {obj} (custom data types) ===")
                            self._log(ddl)
                            with te.begin() as c0: c0.execute(text(ddl))
                            self._log(f"✔  created {obj} on target with the edited data types.")
                        except Exception as ex: self._log(f"ERROR creating {obj}: {ex}")
                        finally: te.dispose()
                    self._run(cjob)
                self.root.after(0, uigrid)
            self._run(jl)
        def prep():
            schemas=get_db_schemas(sc)            # SOURCE schemas
            tgt_schemas=get_db_schemas(tc)        # DESTINATION schemas (auto-loaded)
            def ui():
                if not schemas:
                    self._popinfo("Migrate Object","No source schemas found. Connect the SOURCE database first."); return
                # if the user selected ONE object in the SOURCE list, pre-select it so ONLY that table migrates
                selsrc=[self.lst.get(i) for i in self.lst.curselection()]
                presel = selsrc[0] if len(selsrc)==1 and self._is_db_obj(selsrc[0]) else None
                cur = (split_obj(presel)[0] if presel else None) or self.cbSrcSchema.get()  # default schema to the picked object's schema
                slist=([cur]+[s for s in schemas if s!=cur]) if (cur and cur in schemas) else list(schemas)
                dlg=MigrateObjectDialog(self.root, slist, obj_loader, check_cb, dtype_cb, tgt_schemas=tgt_schemas, preselect=presel)
                if not dlg.migrate: self._log("Migrate OBJECTS cancelled."); return
                scope=dlg.scope
                if not scope: self._log("No objects selected."); return
                dsch=dlg.dest_schema or None
                pg2pg=(_engine_family(sc['engine'])=='postgres' and _engine_family(tc['engine'])=='postgres')
                same_schema=(not dsch) or (dsch==dlg.schema)
                if pg2pg and dlg.all_selected and same_schema:
                    # COMPLETE schema copy via pg_dump/pg_restore: partitioned tables + all partitions,
                    # sequences, functions, triggers, types, indexes, constraints AND data.
                    def jobp():
                        self._log(f"=== MIGRATE OBJECT: full schema '{dlg.schema}' via pg_dump/pg_restore (partitions/logs/sequences/functions + DATA - everything) ===")
                        ok=pg_dump_restore(sc, tc, tc['db'], self._log, with_data=True, schemas=[dlg.schema])
                        self._log("=== migration finished ===" if ok else "=== migration had errors (see log) ===")
                    self._run(jobp); return
                if pg2pg and same_schema:
                    # SPECIFIC tables, same schema -> pg_dump -t each table = FULL fidelity
                    # (columns + ALL indexes + constraints + defaults + owned sequences + DATA).
                    tbls=[o for o in scope if '.' in o]
                    if tbls:
                        def jobt():
                            self._log(f"=== MIGRATE OBJECT: {len(tbls)} table(s) via pg_dump/pg_restore -t (indexes/constraints/defaults/sequences + DATA - everything) ===")
                            ok=pg_dump_restore(sc, tc, tc['db'], self._log, with_data=True, tables=tbls)
                            self._log("=== migration finished ===" if ok else "=== migration had errors (see log) ===")
                        self._run(jobt); return
                # cross-schema rename / non-PG -> best-effort structure copy (SQLAlchemy reflection)
                desc=f"{len(scope)} object(s):  '{dlg.schema}'  ->  destination schema '{dsch or dlg.schema}'"
                def job():
                    self._log(f"=== MIGRATE OBJECT: {desc} (structure via reflection; for full index fidelity keep the SAME schema so pg_dump is used) ===")
                    migrate_objects(sc,tc,scope,dsch,self._log); self._log("=== migration finished ===")
                self._run(job)
            self.root.after(0, ui)
        self._run(prep)

    def on_final_migrate(self):
        p=self.pending
        if not p: self._log("Nothing staged. Click 'Map Schema' (pick a schema) first to stage it."); return
        self.pending=None
        def job(): self._log(f"=== FINALLY MIGRATE: {p['desc']} ==="); p['run'](); self._log("=== migration finished ===")
        self._run(job)

    def on_derive_column(self):
        sc=self._cfg(self.src)
        ssel=self.lst.curselection()
        if not ssel: self._log("Select a SOURCE table first, then add a derived column."); return
        sname=self.lst.get(ssel[-1])
        def prep():
            try: cols=self._source_columns(sc, sname)
            except Exception as ex: self._log("read columns: "+str(ex)); return
            def ui():
                dlg=DeriveColumnDialog(self.root, sname, cols, self.derives.get(sname))
                if dlg.result is None: self._log("Derive Column cancelled."); return
                if not dlg.result:
                    self.derives.pop(sname, None); self._log(f"Cleared derived columns for {sname}."); return
                self.derives[sname]=dlg.result
                self._log(f"Derived columns set for {sname}: "+", ".join(c for c,_ in dlg.result)+".  They will be added on next Migrate DATA.")
            self.root.after(0, ui)
        self._run(prep)

    def on_import_dmp(self):
        sc=self._cfg(self.src)
        if sc['engine']!='Dump File' or not sc.get('file'):
            self._popinfo("Import .dmp","Set the SOURCE engine = 'Dump File' and Browse to the Oracle .dmp first."); return
        dmp=sc['file']
        if dump_kind(dmp)!='binary':
            self._popinfo("Import .dmp","This is not a binary Oracle Data Pump dump.\nUse 'Migrate all object with data' for pg_dump/SQL dumps."); return
        default={'host':'localhost','port':'1521','db':'XEPDB1','user':'system','pwd':'Oracle_XE_2026'}
        dlg=OracleImpdpDialog(self.root, dmp, default)
        if not dlg.result: self._log("impdp import cancelled."); return
        ora=dlg.result; mode=ora.pop('mode','full')
        import threading
        cancel_event=threading.Event()
        def on_cancel(): cancel_event.set(); self._log("** impdp cancel requested **")
        pw=ProgressWindow(self.root, f"impdp - {os.path.basename(dmp)}", on_cancel=on_cancel)
        def plog(m): self.root.after(0, lambda x=m: pw.log(x)); self._log(m)
        def job():
            plog(f"=== impdp import of {os.path.basename(dmp)} into Oracle ({ora['user']}@{ora['host']}:{ora['port']}/{ora['db']}) ===")
            ok=oracle_impdp(dmp, ora, plog, cancel=lambda: cancel_event.is_set(), mode=mode)
            self.root.after(0, lambda: pw.done("✔  impdp finished - now set SOURCE engine = Oracle and migrate" if ok else "✘  impdp had errors (see log)", ok))
        self._run(job)

    def on_create_database(self):
        sc=self._cfg(self.src); tc=self._cfg(self.tgt)
        if is_file_engine(tc['engine']):
            self._popinfo("Create Database","The TARGET must be a database."); return
        self._log("Loading databases on the target server...")
        def prep():
            dbs=list_databases(tc)                          # auto-load existing target databases
            def ui():
                dlg=CreateDatabaseDialog(self.root, dbs, default=sc.get('db',''))
                if not dlg.result: self._log("Create Database cancelled."); return
                dbname=dlg.result
                pw=ProgressWindow(self.root, f"Create Database - {dbname}")
                def plog(m): self.root.after(0, lambda mm=m: pw.log(mm)); self._log(m)
                def job():
                    plog(f"Creating database '{dbname}' on target {tc['engine']} ...")
                    ok=create_database(tc, dbname, plog)
                    self.root.after(0, lambda: pw.done(f"✔  Database '{dbname}' created" if ok else f"✘  Could not create '{dbname}'", ok))
                self._run(job)
            self.root.after(0, ui)
        self._run(prep)

    def on_create_schema(self):
        tc=self._cfg(self.tgt); sc=self._cfg(self.src)
        if is_file_engine(tc['engine']):
            self._popinfo("Create Schema","The TARGET must be a database."); return
        if is_file_engine(sc['engine']):
            self._popinfo("Create Schema","SOURCE is a file (no databases/schemas). Connect a DATABASE source."); return
        DEFAULTS={'public','dbo'}     # default schemas - not offered (already exist on the target)
        # ---- final step: create the chosen schemas in DBNAME on the TARGET server ----
        def create_job(chosen, dbname):
            tcfg=dict(tc); tcfg['db']=dbname     # <-- create in the SAME-named database on the target
            pw=ProgressWindow(self.root, f"Create Schema  ->  {dbname}")
            def plog(m): self.root.after(0, lambda mm=m: pw.log(mm)); self._log(m)
            def job():
                from sqlalchemy import text, inspect
                plog(f"Target: database '{dbname}' on {tc.get('host')}:{tc.get('port')} ({tc['engine']})")
                te=make_engine(tcfg)
                # validate the target database exists / is reachable
                try:
                    with te.connect() as _c: pass
                except Exception as ex:
                    plog(f"target database '{dbname}' not reachable: {str(ex).splitlines()[0]}")
                    plog("-> Use 'Create Database' first to create it on the target server.")
                    self.root.after(0, lambda: pw.done(f"✘  target database '{dbname}' not found", False)); te.dispose(); return
                made=0; exists=0
                try:
                    try: present=set(inspect(te).get_schema_names())
                    except Exception: present=set()
                    for s in chosen:
                        if s in present:
                            plog(f"schema '{s}' already exists in '{dbname}' - skipped"); exists+=1; continue
                        try:
                            with te.begin() as c: c.execute(text(f'CREATE SCHEMA "{s}"'))
                            plog(f"created schema '{s}' in database '{dbname}'"); made+=1
                        except Exception as ex: plog(f"ERROR schema '{s}': {ex}")
                finally: te.dispose()
                msg=f"✔  {made} schema(s) created in '{dbname}'"
                if exists: msg+=f",  {exists} already existed"
                self.root.after(0, lambda: pw.done(msg, (made+exists)>0))
            self._run(job)
        # ---- step 2: pick schemas of the chosen database ----
        def pick_schemas(dbname):
            dbcfg=dict(sc); dbcfg['db']=dbname
            self._log(f"Loading schemas of database '{dbname}' ...")
            def prep2():
                schs=[s for s in get_db_schemas(dbcfg) if s and s.lower() not in DEFAULTS]
                def ui2():
                    if not schs:
                        self._popinfo("Create Schema", f"No non-default schemas found in database '{dbname}'."); return
                    dlg=SchemaSelectDialog(self.root, sorted(set(schs)))
                    if not dlg.result: self._log("Create schema cancelled."); return
                    create_job(dlg.result, dbname)
                self.root.after(0, ui2)
            self._run(prep2)
        # ---- step 1: pick the source database ----
        self._log("Loading databases on source server...")
        def prep():
            dbs=list_databases(sc)
            def ui():
                if not dbs:
                    self._popinfo("Create Schema","No databases found / source not reachable.\nConnect the SOURCE first."); return
                dlg=DatabasePickDialog(self.root, dbs, default=sc.get('db'))
                if not dlg.result: self._log("Database selection cancelled."); return
                pick_schemas(dlg.result)
            self.root.after(0, ui)
        self._run(prep)

    def on_migrate_database(self, with_data):
        self._log(f"Database migration requested (with data = {with_data}).")
        sc=self._cfg(self.src); tc=self._cfg(self.tgt)
        if is_file_engine(tc['engine']):
            self._popinfo("Database","The TARGET must be a DATABASE."); return
        # default destination name: source db (DB source) or the file's name (file source)
        if is_file_engine(sc['engine']):
            f=sc.get('file','')
            if not f: self._popinfo("Database","Select the SOURCE file (CSV/Excel/Dump) first (Browse)."); return
            default=os.path.splitext(os.path.basename(f))[0]
        else:
            default=sc.get('db','')
            if not default: self._popinfo("Database","Set the source Database/Service field first."); return
        # auto-load the DESTINATION databases + SOURCE/DEST schemas into one picker; OK starts the migration
        self._log("Loading destination databases + schemas...")
        def prep():
            tdbs=list_databases(tc)
            src_schemas=[] if is_file_engine(sc['engine']) else get_db_schemas(sc)   # SOURCE schemas (auto-loaded)
            tgt_schemas=get_db_schemas(tc)                                           # DEST schemas (auto-loaded)
            def obj_loader(schema, done):
                def jl():
                    try: objs=[o.split('.',1)[1] if '.' in o else o for o in list_schema_objects(sc, schema)]
                    except Exception: objs=[]
                    self.root.after(0, lambda: done(objs))
                self._run(jl)
            def ui():
                dlg=DatabasePickDialog(self.root, tdbs, default=default, editable=True,
                                       oklabel="OK", prompt="Select / type the DESTINATION database:",
                                       src_schemas=src_schemas, tgt_schemas=tgt_schemas, obj_loader=obj_loader)
                if not dlg.result: self._log("Database migration cancelled."); return
                self._start_db_migration(sc, tc, default, dlg.result, with_data,
                                         src_schema=dlg.src_schema, dst_schema=dlg.dst_schema, obj_scope=dlg.obj_scope)
            self.root.after(0, ui)
        self._run(prep)

    def _resolve_migration_errors(self, tgt_cfg, errors, log):
        """Auto-fix common target-side migration errors: create any MISSING extensions / roles
        (idempotent & safe). Returns the number of fixes applied."""
        import re
        from sqlalchemy import text
        exts=set(); roles=set()
        for e in errors:
            for m in re.finditer(r'extension "([^"]+)"', e): exts.add(m.group(1))
            m=re.search(r'role "([^"]+)" does not exist', e)
            if m: roles.add(m.group(1))
        if not exts and not roles:
            log("No auto-fixable errors detected (looked for missing extensions / roles)."); return 0
        log(f"Attempting to fix on target '{tgt_cfg.get('db')}': {len(exts)} extension(s), {len(roles)} role(s)...")
        applied=0
        eng=make_engine(tgt_cfg)
        try:
            for r in sorted(roles):
                rr=r.replace("'","''")
                try:
                    with eng.begin() as c:
                        c.execute(text(f"DO $$ BEGIN IF NOT EXISTS (SELECT 1 FROM pg_roles WHERE rolname='{rr}') THEN CREATE ROLE \"{r}\" NOLOGIN; END IF; END $$;"))
                    log(f"  OK: role '{r}' ensured"); applied+=1
                except Exception as ex:
                    log(f"  FAILED: role '{r}': {str(ex).splitlines()[0]}")
            for x in sorted(exts):
                try:
                    with eng.begin() as c:
                        c.execute(text(f'CREATE EXTENSION IF NOT EXISTS "{x}"'))
                    log(f"  OK: extension '{x}' ensured"); applied+=1
                except Exception as ex:
                    log(f"  FAILED: extension '{x}': {str(ex).splitlines()[0]} (may not be installed on the server)")
        except Exception as ex:
            log(f"resolve error: {ex}")
        finally: eng.dispose()
        return applied

    def _start_db_migration(self, sc, tc, source_db, target_db, with_data, src_schema=None, dst_schema=None, obj_scope=None):
        dwhat="+ DATA" if with_data else "(no data)"
        if obj_scope:
            what=f"object '{obj_scope[0]}' (schema '{src_schema}') {dwhat}"
        elif src_schema:
            what=f"ALL objects of schema '{src_schema}' {dwhat}"
        else:
            what=f"ALL objects {dwhat}"
        dline=f"\ndestination schema: '{dst_schema}'" if dst_schema else ""
        if not self._popask("Migrate Database",
            f"Migrate {what}\nfrom '{source_db}'  ->  destination database '{target_db}'{dline}\n(created on target if missing)?\n\nThis can be large / slow.   Yes = start,  No = cancel."):
            self._log("Database migration cancelled (No)."); return
        srcdb=dict(sc); srcdb['db']=source_db     # migrate the source database
        dbname=f"{source_db} -> {target_db}"
        # save a resume record (no passwords) so an interrupted whole-DB migration can be continued
        if not obj_scope:
            keep=('engine','host','port','db','user')
            self._save_resume({'status':'running',
                               'src':{k:srcdb.get(k) for k in keep},
                               'tgt':{k:tc.get(k) for k in keep},
                               'source_db':source_db,'target_db':target_db,'with_data':with_data})
            self.root.after(0, self._check_resume_banner)
        self._log(f"Starting DATABASE migration: {dbname} ...")
        import time, threading
        cancel_event=threading.Event(); proc_holder={}
        def on_cancel():
            cancel_event.set()
            self._log("** Cancel requested - stopping after the current object ... **")
            self.root.after(0, lambda: pw.status.config(text="cancelling - stopping after current object ..."))
        def on_stop():
            cancel_event.set()
            p=proc_holder.get('p')
            if p:
                try: p.kill()
                except Exception: pass
            self._log("** STOP - killing the running pg_dump/pg_restore now ... **")
            self.root.after(0, lambda: pw.status.config(text="STOPPED by user."))
        def on_resolve(errors):
            # auto-fix common target-side errors (missing extensions / roles), then advise re-run
            ntgt=dict(tc); ntgt['db']=target_db
            def rjob():
                fixed=self._resolve_migration_errors(ntgt, errors, pw.log)
                pw.log(f"=== Resolve finished: {fixed} fix(es) applied. If any were applied, click the migration again to re-run. ===")
                self.root.after(0, lambda: pw.status.config(text=(f"Applied {fixed} fix(es) - re-run the migration." if fixed else "Nothing auto-fixable - see Check Errors."),))
            self._run(rjob)
        starter={'f':None}
        pw=ProgressWindow(self.root, f"Migrate Database - {dbname}", on_cancel=on_cancel, on_resolve=on_resolve,
                          on_stop=on_stop, on_start=lambda:(starter['f'] and starter['f']()))
        st={'done':0,'total':0,'start':time.time(),'fin':True,'cur':'','running':False}
        def fmt(sec):
            sec=int(max(0,sec)); h=sec//3600; m=(sec%3600)//60; s=sec%60
            if h: return f"{h}h {m:02d}m"
            if m: return f"{m}m {s:02d}s"
            return f"{s}s"
        def plog(m):
            if ('created table ' in m) or (' rows -> ' in m):
                st['done']+=1
            mm=m.strip()
            if 'object(s) from source' in mm:      # set the estimate from the migration's own count
                try: st['total']=int(mm.split()[0])*(2 if with_data else 1)
                except Exception: pass
            if mm.startswith('creating:') or mm.startswith('migrating data:') or mm.startswith('created schema'):
                st['cur']=mm
            self.root.after(0, lambda x=m: pw.log(x)); self._log(m)
        def tick():
            if st['fin']: return
            el=time.time()-st['start']; done=st['done']; total=st['total']
            if total>0 and done>0:
                rem=(el/done)*(total-done)
                pw.set_time(f"Elapsed {fmt(el)}    |    step {done}/{total}    |    approx. remaining ~{fmt(rem)}")
            elif total>0:
                est=total*0.3   # rough upfront guess (~0.3s/step) until the first real step completes
                pw.set_time(f"Elapsed {fmt(el)}    |    {total} steps    |    estimated total ~{fmt(est)}  (refining...)")
            else:
                pw.set_time(f"Elapsed {fmt(el)}    |    connecting to source / loading object list ...")
            if st['cur'] and not cancel_event.is_set(): pw.status.config(text=(st['cur'])[:95])
            self.root.after(1000, tick)
        schemas=[src_schema] if src_schema else None
        def job():
            plog(f"Connecting to source '{source_db}' and reading its object list (times out in ~15s if unreachable)...")
            ok=migrate_database(srcdb, tc, with_data, plog, cancel=lambda: cancel_event.is_set(), target_db=target_db,
                                schemas=schemas, objects=obj_scope, dst_schema=dst_schema, proc_holder=proc_holder)
            st['fin']=True; st['running']=False
            el=time.time()-st['start']
            cancelled=cancel_event.is_set()
            if cancelled: msg="■  Migration CANCELLED  (click Start Migration to run again)"; good=False
            elif ok is False: msg="✘  Migration did NOT run - see log (or Resolve Errors, then Start Migration)"; good=False
            else: msg=f"✔  Database '{dbname}' migration finished"; good=True
            if good and not obj_scope:
                self._clear_resume()   # completed -> no resume needed
                self.root.after(0, self._check_resume_banner)
            self.root.after(0, lambda: (pw.set_time(f"{'Finished' if good else 'Stopped'} after {fmt(el)}    |    {st['done']} steps done"),
                                         pw.done(msg, good)))
        def do_start():
            if st['running']:
                self._log("A migration is already running in this window."); return
            st['running']=True; cancel_event.clear(); proc_holder.clear()
            st.update({'done':0,'total':0,'start':time.time(),'fin':False,'cur':''})
            # re-arm the resume record for this (re)run
            if not obj_scope:
                keep=('engine','host','port','db','user')
                self._save_resume({'status':'running','src':{k:srcdb.get(k) for k in keep},
                                   'tgt':{k:tc.get(k) for k in keep},
                                   'source_db':source_db,'target_db':target_db,'with_data':with_data})
                self.root.after(0, self._check_resume_banner)
            def ui():
                pw.errors.clear(); pw.errlbl.config(text="Errors: 0", fg='#7CFFB0')
                pw.status.config(text="Working ...", foreground='#60AAE6')
                pw.log("\n=== START migration ===")
                pw.set_time("Elapsed 00:00    |    connecting ...")
            self.root.after(0, ui)
            self.root.after(300, tick)
            self._run(job)
        starter['f']=do_start
        do_start()   # auto-start the first run; the Start Migration button re-runs it

    def on_compare(self, mode):
        sc=self._cfg(self.src); tc=self._cfg(self.tgt)
        if mode=='code' and is_file_engine(sc['engine']):
            messagebox.showinfo("Code Compare","Code Compare needs a DATABASE source (files have no procedures/views).\nUse Object Compare to check a file's data types against the destination.",parent=self.root); return
        if is_file_engine(tc['engine']):
            messagebox.showinfo("Compare","Pick a DATABASE target to compare against (the destination must be a DB).",parent=self.root); return
        ssel=self.lst.curselection()
        if not ssel:
            # fall back to a single-item list, else prompt
            if self.lst.size()==1: ssel=(0,)
            else:
                messagebox.showinfo("Select a table",
                    "Click a SOURCE object in the left list first, then choose Compare.",parent=self.root); return
        sname=self.lst.get(ssel[-1])
        tsel=self.tlst.curselection()
        tname=self.tlst.get(tsel[-1]) if tsel else sname   # default: same name on target
        self._log(f"Compare ({mode}) starting: {sname} ...")
        def job():
            bad=[]; title="COMPARE"; left="(loading...)"; right="(loading...)"; rlabel=tc['engine']
            try:
                if mode=='object':
                    title="OBJECT / DATA-TYPE COMPARE"
                    left=get_object_ddl(sc, sname)
                    if is_file_engine(tc['engine']):
                        right="-- target is a file (no DB data types) --"
                    else:
                        results=validate_types_on_target(sc, sname, tc, self._log)   # live check vs connected DB
                        right,bad=format_typecheck(sname, tc['engine'], results)
                    rlabel=f"DESTINATION data-type support ({tc['engine']})"
                else:
                    title="CODE COMPARE  (procedures / functions / views)"
                    left=get_code_source(sc, sname)
                    right=get_code_source(tc, tname) if not is_file_engine(tc['engine']) else "-- target is a file --"
                    rlabel=f"DESTINATION: {tname} ({tc['engine']})"
            except Exception as ex:
                left=f"-- error building SOURCE side:\n{ex}"; right=traceback.format_exc(); rlabel="error"
                self._log(f"Compare error: {ex}")
            def ui():
                try:
                    ComparePanel(self.root, title, f"SOURCE: {sname} ({sc['engine']})", left, rlabel, right)
                    if bad:
                        messagebox.showwarning("Unsupported data types",
                            f"{len(bad)} data type(s) in '{sname}' are NOT supported on {tc['engine']} (the connected target DB):\n\n"
                            + "\n".join(f"- {c}  ({t})" for c,t,_ in bad), parent=self.root)
                except Exception as ex:
                    self._log(f"Compare window error: {ex}")
            self.root.after(0, ui)
            self._log(f"{title}: {sname} vs {tname}" + (f"  ->  {len(bad)} UNSUPPORTED type(s)!" if bad else ""))
        self._run(job)

    def on_compare_code(self):
        sc=self._cfg(self.src); tc=self._cfg(self.tgt)
        if is_file_engine(sc['engine']): self._log("Compare Code needs a DATABASE source (CSV/Excel/Dump have no engine types)."); return
        if is_file_engine(tc['engine']): self._log("Compare Code needs a DATABASE target."); return
        names=self._selected()
        if not names:
            names=[self.lst.get(i) for i in range(self.lst.size())]   # none selected -> compare ALL loaded
            if not names: self._log("Connect a SOURCE and load/select objects first."); return
        def job():
            self._log(f"=== COMPARE CODE: {sc['engine']} -> {tc['engine']} ({len(names)} object(s)) ===")
            df, summary = compare_code(sc, tc, names, self._log)
            def show():
                self._fill_tree(df)
                self.lblCount.config(text=f"Compare Code: {sc['engine']} -> {tc['engine']}   ({len(df)} rows)")
            self.root.after(0, show)
            self._log(summary)
        self._run(job)

    def _source_columns(self, cfg, name):
        if cfg['engine']=='Dump File':
            return dump_table_columns(cfg['file'], _dump_objname(name))
        return [str(x) for x in get_preview(cfg, name, 1).columns]

    @staticmethod
    def _is_db_obj(n):
        """True for a real DB object row 'schema.table'; False for labels/headers/separators."""
        if not n: return False
        s=n.strip(); low=s.lower()
        if ':' in s: return False                      # 'SCHEMA:'/'TYPE:' dump labels contain a colon
        if low.startswith('(') or low.startswith('---') or low.startswith('—'): return False
        if low in ('(all schemas)','(no objects)'): return False
        return True

    @staticmethod
    def _dump_mappable(entry):
        """For a dump/file source: only TABLE and VIEW rows can be column-mapped (not SCHEMA/TYPE/INDEX/...)."""
        kind=entry.split(':',1)[0].strip().upper() if ':' in entry else ''
        return kind in ('TABLE','VIEW')

    def _mappable_sources(self):
        """SOURCE list rows that are real tables to map. Dump rows are 'KIND: name'; DB rows are 'schema.table'."""
        raw=[self.lst.get(i) for i in range(self.lst.size())]
        if is_file_engine(self._cfg(self.src)['engine']):
            labeled=[o for o in raw if ':' in o]
            if labeled: return [o for o in raw if self._dump_mappable(o)]   # dump: keep TABLE/VIEW only
            return [o for o in raw if o.strip()]                            # CSV/Excel: bare sheet/file names
        return [o for o in raw if self._is_db_obj(o)]                       # DB: real schema.table rows

    def on_map(self):
        sc0=self._cfg(self.src); tc0=self._cfg(self.tgt)
        if tc0['engine'] not in DB_ENGINES:
            self._popinfo("Map Columns","Column mapping needs a DATABASE target.\nSet the DESTINATION engine to PostgreSQL/MySQL/SQL Server/Oracle and Connect it first."); return
        src_tables=self._mappable_sources()
        tgt_tables=[o for o in (self.tlst.get(i) for i in range(self.tlst.size())) if self._is_db_obj(o)]
        if not src_tables:
            src_is_file=is_file_engine(sc0['engine'])
            msg=("The SOURCE dump has no TABLE/VIEW objects to map (only schemas/types/indexes/sequences).\nPick a dump that contains tables."
                 if src_is_file else
                 "No SOURCE objects loaded.\nConnect the SOURCE and load its objects first, then click Map Columns.")
            self._popinfo("Map Columns", msg); return
        if not tgt_tables:
            self._popinfo("Map Columns","No DESTINATION objects loaded.\nConnect the TARGET and load its objects first (Connect / Load Target objects), then click Map Columns."); return
        psel = self.lst.get(self.lst.curselection()[-1]) if self.lst.curselection() else None
        ptel = self.tlst.get(self.tlst.curselection()[-1]) if self.tlst.curselection() else None
        ps = psel if (psel in src_tables) else None    # ignore a header/separator that happens to be selected
        pt = ptel if (ptel in tgt_tables) else None
        pg_target = (_engine_family(tc0['engine'])=='postgres')
        # ---- ONE-CLICK: a SOURCE table is selected + a matching DESTINATION table -> open the stats popup straight away.
        if pg_target and ps:
            bare=_dump_objname(ps) if is_file_engine(sc0['engine']) else ps      # 'schema.table'
            tguess = pt or (bare if bare in tgt_tables else None) \
                     or next((t for t in tgt_tables if split_obj(t)[1]==split_obj(bare)[1]), None)  # same table name
            if tguess:
                self._log(f"Opening data migration view for {ps} -> {tguess} ...")
                MigrateDataDialog(self.root, self, sc0, tc0, ps, tguess); return
        # otherwise let the user pick the two tables, then open the popup
        tdlg=TableMapDialog(self.root, src_tables, tgt_tables, ps, pt)   # Step 1: pick tables
        if tdlg.result is None: self._log("Table mapping cancelled."); return
        sname,tname=tdlg.result
        if sname not in src_tables or tname not in tgt_tables:
            self._popinfo("Map Columns","Pick a real SOURCE table and DESTINATION table (not a 'SCHEMA:'/'TYPE:' row)."); return
        sc=sc0; tc=tc0
        # PostgreSQL target -> open the live stats + migrate popup (rows / already-exist / to-migrate + activity)
        if _engine_family(tc['engine'])=='postgres':
            self._log(f"Opening data migration view for {sname} -> {tname} ...")
            MigrateDataDialog(self.root, self, sc, tc, sname, tname); return
        def job():
            try: scols=self._source_columns(sc, sname)
            except Exception as ex:
                self._log("read source columns: "+str(ex))
                self.root.after(0, lambda: self._popinfo("Map Columns", f"Could not read columns of SOURCE '{sname}':\n{ex}\n\nPick a real table and try again.")); return
            if not scols:
                if is_file_engine(sc['engine']):
                    hint=(f"Could not read columns of '{sname}' from the dump.\n\n"
                          "If this is a pg_dump ARCHIVE, the tool uses pg_restore to read its structure - make sure "
                          "PostgreSQL's pg_restore is installed / on PATH. For an Oracle .dmp, put the extracted DDL .sql next to it.")
                else:
                    hint=f"No columns found for source '{sname}'.\nPick a real table (not a schema header)."
                self.root.after(0, lambda: self._popinfo("Map Columns", hint)); return
            try: tcols=get_target_columns(tc, tname)
            except Exception as ex:
                self._log("read target columns: "+str(ex))
                self.root.after(0, lambda: self._popinfo("Map Columns", f"Could not read DESTINATION '{tname}':\n{ex}")); return
            if not tcols:
                self.root.after(0, lambda: self._popinfo("Map Columns", f"Target table '{tname}' has no columns (does it exist?).")); return
            self._log(f"Opening column mapping for {sname} -> {tname} ({len(scols)} source / {len(tcols)} target cols)...")
            def ui():
                try:
                    dlg=ColumnMapDialog(self.root, f"{sname}  ->  {tname}", scols, tcols)
                    if dlg.result is None: self._log("Mapping cancelled."); return
                    self.maps[sname]={'target':tname,'cols':dlg.result}
                    nmap=sum(1 for v in dlg.result.values() if v)
                    if dlg.migrate_now:
                        # 'Migrate DATA' clicked in the editor -> run the mapped data migration now
                        def mjob():
                            self._log(f"=== DATA (mapped): {sname} -> {tname}, mode={self.mode.get()} ===")
                            migrate_one_mapped(sc, tc, sname, tname, self.mode.get(), dlg.result, self._log)
                        self._run(mjob)
                    else:
                        self._log(f"Mapping saved: {sname} -> {tname} ({nmap} columns). Select {sname} in SOURCE and click Migrate DATA.")
                except Exception as ex:
                    self._log("column dialog error: "+str(ex))
            self.root.after(0, ui)
        self._run(job)

    def on_data(self):
        names=self._selected()
        if not names: self._log("No objects."); return
        sc=self._cfg(self.src); tc=self._cfg(self.tgt)
        # single SOURCE table with saved derived columns and/or a source->target mapping (DB source only)
        if sc['engine']!='Dump File' and len(names)==1 and tc['engine'] in DB_ENGINES:
            sname=names[0]; m=self.maps.get(sname); der=self.derives.get(sname)
            if der:
                def jobd():
                    self._log(f"=== DATA (derived{'+mapped' if m else ''}): {sname}, mode={self.mode.get()} ===")
                    try:
                        df=read_source_table(sc, sname); df=apply_derives(df, der, self._log)
                        tgt_name=sname
                        if m:
                            tgt_name=m['target']; mp=m['cols']; keep=[c for c in mp if mp[c]]
                            ren={c:mp[c] for c in keep}; final=keep+[c for c,_ in der if c not in keep]
                            df=df[[c for c in final if c in df.columns]].rename(columns=ren)
                        write_target_table(tc, tgt_name, df, self.mode.get(), self._log)
                    except Exception as ex: self._log(f"  ERROR: {ex}")
                    self._log("DATA migration done.")
                self._run(jobd); return
            if m:
                def jobm(): self._log(f"=== DATA (mapped): {sname} -> {m['target']}, mode={self.mode.get()} ==="); migrate_one_mapped(sc,tc,sname,m['target'],self.mode.get(),m['cols'],self._log)
                self._run(jobm); return
        def job(): self._log(f"=== DATA migration: {len(names)} object(s), mode={self.mode.get()} ==="); migrate_data(sc,tc,names,self.mode.get(),self._log)
        self._run(job)

def main():
    st='--selftest' in sys.argv
    root=tk.Tk(); App(root,selftest=st)
    if st: root.update_idletasks(); print("SELFTEST_OK"); root.destroy(); return
    root.mainloop()

if __name__=='__main__': main()
