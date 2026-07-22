param([switch]$SelfTest)

# ============================================================
# PgClusterCompare - compare two PostgreSQL clusters (objects + data)
#   Two-panel object diff:  LEFT = DEV (source: DDL to apply / DEV version)
#                           RIGHT = TARGET (current / different version, or NOT PRESENT)
#   Button 1: OBJECT DIFF   Button 2: DATA DIFF -> INSERT statements
# Uses installed psql.exe / pg_dump.exe.
# ============================================================

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

$script:PSQL   = "C:\Program Files\PostgreSQL\17\bin\psql.exe"
$script:PGDUMP = "C:\Program Files\PostgreSQL\17\bin\pg_dump.exe"
# if PG17 isn't the installed version, auto-detect the newest installed PostgreSQL bin folder
$script:PGBIN = Split-Path $script:PSQL
if(-not (Test-Path $script:PSQL)){
  $newest = Get-ChildItem 'C:\Program Files\PostgreSQL' -Directory -ErrorAction SilentlyContinue |
            Sort-Object { [int]($_.Name -replace '\D','0') } -Descending | Select-Object -First 1
  if($newest){ $script:PGBIN = Join-Path $newest.FullName 'bin'
               $script:PSQL   = Join-Path $script:PGBIN 'psql.exe'
               $script:PGDUMP = Join-Path $script:PGBIN 'pg_dump.exe' }
}
$script:PGRESTORE = Join-Path $script:PGBIN 'pg_restore.exe'
$script:PGDUMPALL = Join-Path $script:PGBIN 'pg_dumpall.exe'
$script:cancelReq = $false   # set by the Cancel button; checked inside the compare loops
$script:missingObjs = @()    # filled during Compare: each = @{ Label; Ddl } for a missing/changed object

# Between long steps: let the UI process the Cancel click; return $true if the user cancelled.
function Test-Cancelled {
  try { [System.Windows.Forms.Application]::DoEvents() } catch {}
  return $script:cancelReq
}

function New-Conn($h,$p,$d,$u,$pw){ [pscustomobject]@{ DbHost=$h; Port=$p; Db=$d; User=$u; Pwd=$pw } }
function Read-Conn($b){ New-Conn $b['Host'].Text $b['Port'].Text $b['Database'].Text $b['User'].Text $b['Password'].Text }

function Invoke-PsqlRaw($conn,$sql){
  $env:PGPASSWORD = $conn.Pwd
  $env:PGCONNECT_TIMEOUT = '60'
  # Set session params via PGOPTIONS (NOT inline 'SET ...;') so psql does not echo a "SET" command
  # tag into the results - that was leaking bogus 'SET' rows into the schema / table lists.
  $env:PGOPTIONS = '-c statement_timeout=0 -c client_min_messages=warning'
  $ErrorActionPreference = 'Continue'
  & $script:PSQL '-h' $conn.DbHost '-p' "$($conn.Port)" '-U' $conn.User '-d' $conn.Db '-w' '-X' '-q' '-A' '-t' '-c' $sql 2>&1
}

function Test-Conn($conn){ $r=("$((Invoke-PsqlRaw $conn 'SELECT 1;') -join "`n")"); return ($r -match '(?m)^\s*1\s*$' -and $r -notmatch '(?i)error|failed|timeout|refused') }

function Get-KeySet($conn,$sql){
  $set = New-Object 'System.Collections.Generic.HashSet[string]'
  foreach($line in (Invoke-PsqlRaw $conn $sql)){ $t="$line".Trim(); if($t -ne ''){ [void]$set.Add($t) } }
  ,$set
}

function Get-Defs($conn,$sql){
  $raw = (Invoke-PsqlRaw $conn $sql) -join "`n"
  $list = New-Object System.Collections.ArrayList
  foreach($chunk in ($raw -split '@@ROWEND@@')){
    if($chunk.Trim() -eq ''){ continue }
    $parts = $chunk -split '@@KEYSEP@@',2
    if($parts.Count -eq 2){ [void]$list.Add([pscustomobject]@{ Key=$parts[0].Trim(); Ddl=$parts[1].Trim() }) }
  }
  ,$list
}

function Invoke-PgDumpTable($conn,$tbl){
  $env:PGPASSWORD = $conn.Pwd
  # IMPORTANT: keep this NON-terminating. Under the script-wide 'Stop', pg_dump writing to stderr
  # (e.g. one un-dumpable table) would throw and ABORT the whole compare. Continue = it never aborts.
  $ErrorActionPreference = 'Continue'
  # Use the QUALIFIED 'schema.table' pattern. (Do NOT split into -n <schema> -t <table>:
  # that form returns "no matching tables were found" for PARTITIONED tables.)
  $t = "$tbl".Trim()
  $out = & $script:PGDUMP '-h' $conn.DbHost '-p' "$($conn.Port)" '-U' $conn.User '-d' $conn.Db '-w' '--schema-only' '--no-owner' '--no-privileges' '-t' $t 2>&1 | ForEach-Object { "$_" }
  $joined = ($out -join "`n")
  if($LASTEXITCODE -ne 0 -or $joined -match '(?i)no matching tables were found'){
    return "-- (could not extract DDL for $tbl : " + ((($out | Where-Object { $_ -match '(?i)error|pg_dump' }) -join ' ').Trim()) + ")"
  }
  $joined
}

# Run DDL (CREATE/ALTER...) on a target DB. Returns @{ ok=$true/$false; out=<text> }.
function Invoke-PsqlExec($conn,$sql){
  $env:PGPASSWORD = $conn.Pwd
  $env:PGCONNECT_TIMEOUT = '30'
  $env:PGOPTIONS = '-c statement_timeout=0 -c client_min_messages=warning'
  $ErrorActionPreference = 'Continue'
  $out = & $script:PSQL '-h' $conn.DbHost '-p' "$($conn.Port)" '-U' $conn.User '-d' $conn.Db '-w' '-X' '-v' 'ON_ERROR_STOP=1' '-c' $sql 2>&1 | ForEach-Object { "$_" }
  return @{ ok = ($LASTEXITCODE -eq 0); out = ($out -join "`n") }
}

function Get-Schemas($conn){
  @(Invoke-PsqlRaw $conn "SELECT nspname FROM pg_namespace WHERE nspname NOT IN ('pg_catalog','information_schema','pg_toast') AND nspname NOT LIKE 'pg_temp%' AND nspname NOT LIKE 'pg_toast%' ORDER BY (nspname<>'public'), nspname" | ForEach-Object { "$_".Trim() } | Where-Object { $_ -ne '' -and $_ -notmatch '\s' -and $_ -notmatch '^(SET|BEGIN|COMMIT|ROLLBACK)$' -and $_ -notmatch '(?i)error|psql|fatal|refused|timeout|connection' })
}

# ---------- OBJECT COMPARE (one schema -> writes LEFT(dev) and RIGHT(target) panels) ----------
function Append-SchemaDiff($sbL,$sbR,$src,$tgt,$schema,$tgtLabel){
  $S = $schema -replace "'","''"

  # 1) TABLES  (base tables + partitioned PARENTS only; skip partition CHILDREN - they are auto-created
  #    from the parent, and dumping thousands of them over the tunnel is what made Compare look 'stuck')
  $tblQ = "SELECT n.nspname||'.'||c.relname FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace WHERE c.relkind IN ('r','p') AND NOT c.relispartition AND n.nspname='$S'"
  $srcTbl = Get-KeySet $src $tblQ
  $tgtTbl = Get-KeySet $tgt $tblQ
  $missTbl = @($srcTbl) | Where-Object { -not $tgtTbl.Contains($_) } | Sort-Object
  [void]$sbL.AppendLine("`n-- ===== [$schema] MISSING TABLES ($($missTbl.Count)) =====")
  [void]$sbR.AppendLine("`n-- ===== [$schema] MISSING TABLES =====")
  foreach($t in $missTbl){
    if(Test-Cancelled){ [void]$sbL.AppendLine("`n-- *** CANCELLED by user ***"); return }
    $tddl=(Invoke-PgDumpTable $src $t) -join "`n"
    [void]$sbL.AppendLine("`n-- TABLE $t"); [void]$sbL.AppendLine($tddl)
    [void]$sbR.AppendLine("-- $t : NOT PRESENT in target")
    $script:missingObjs += ,([pscustomobject]@{ Label="TABLE       $t"; Ddl=$tddl })
  }

  # 2) MISSING COLUMNS (tables in both)
  $colSql = "SELECT (n.nspname||'.'||c.relname)||'@@C@@'||a.attname||'@@C@@'||format_type(a.atttypid,a.atttypmod)||'@@C@@'||(NOT a.attnotnull)||'@@C@@'||COALESCE(pg_get_expr(d.adbin,d.adrelid),'') FROM pg_attribute a JOIN pg_class c ON c.oid=a.attrelid JOIN pg_namespace n ON n.oid=c.relnamespace LEFT JOIN pg_attrdef d ON d.adrelid=a.attrelid AND d.adnum=a.attnum WHERE c.relkind IN ('r','p') AND NOT c.relispartition AND a.attnum>0 AND NOT a.attisdropped AND n.nspname='$S'"
  $srcColRaw = Invoke-PsqlRaw $src $colSql
  $tgtCols = Get-KeySet $tgt ("SELECT (n.nspname||'.'||c.relname)||'.'||a.attname FROM pg_attribute a JOIN pg_class c ON c.oid=a.attrelid JOIN pg_namespace n ON n.oid=c.relnamespace WHERE c.relkind IN ('r','p') AND NOT c.relispartition AND a.attnum>0 AND NOT a.attisdropped AND n.nspname='$S'")
  [void]$sbL.AppendLine("`n-- ===== [$schema] MISSING COLUMNS (ALTER ... ADD COLUMN) =====")
  [void]$sbR.AppendLine("`n-- ===== [$schema] MISSING COLUMNS =====")
  foreach($line in $srcColRaw){
    if($script:cancelReq){ return }
    $t="$line".Trim(); if($t -eq ''){continue}
    $f=$t -split '@@C@@'; if($f.Count -lt 5){continue}
    $tbl=$f[0]; $col=$f[1]; $type=$f[2]; $nullable=$f[3]; $def=$f[4]
    if($missTbl -contains $tbl){continue}
    if($tgtCols.Contains("$tbl.$col")){continue}
    $stmt="ALTER TABLE $tbl ADD COLUMN $col $type"
    if($def -ne ''){$stmt+=" DEFAULT $def"}
    if($nullable -eq 'f'){$stmt+=" NOT NULL"}
    $stmt+=";"
    if($nullable -eq 'f' -and $def -eq ''){$stmt+="  -- WARNING: NOT NULL w/o default may fail on populated table"}
    [void]$sbL.AppendLine($stmt)
    [void]$sbR.AppendLine("-- $tbl.$col : column NOT PRESENT in target")
    $script:missingObjs += ,([pscustomobject]@{ Label="COLUMN      $tbl.$col"; Ddl=$stmt })
  }

  # missing-only categories: LEFT=ddl, RIGHT=not-present note
  $emit = {
    param($title,$srcDefSql,$tgtKeySql,$skipMissTable)
    $defs=Get-Defs $src $srcDefSql; $tkeys=Get-KeySet $tgt $tgtKeySql
    [void]$sbL.AppendLine("`n-- ===== [$schema] $title =====")
    [void]$sbR.AppendLine("`n-- ===== [$schema] $title =====")
    $shortT = ($title -replace 'MISSING ','').TrimEnd('S')
    foreach($d in $defs){
      if($tkeys.Contains($d.Key)){continue}
      if($skipMissTable){ $tp=($d.Key -split ' ')[0]; if($missTbl -contains $tp){continue} }
      [void]$sbL.AppendLine($d.Ddl)
      [void]$sbR.AppendLine("-- $($d.Key) : NOT PRESENT in target")
      $script:missingObjs += ,([pscustomobject]@{ Label=("{0,-11} {1}" -f $shortT, $d.Key); Ddl=$d.Ddl })
    }
  }

  # functions/procedures/views: LEFT=dev def, RIGHT=target def (if differs) or not-present
  $emitDef = {
    param($title,$defSql)
    $sDefs=Get-Defs $src $defSql; $tDefs=Get-Defs $tgt $defSql
    $tMap=@{}; foreach($d in $tDefs){ $tMap[$d.Key]=$d.Ddl }
    [void]$sbL.AppendLine("`n-- ===== [$schema] $title =====")
    [void]$sbR.AppendLine("`n-- ===== [$schema] $title =====")
    $kind = if($title -match 'VIEW'){'VIEW'}else{'FUNCTION'}
    foreach($d in $sDefs){
      if(-not $tMap.ContainsKey($d.Key)){
        [void]$sbL.AppendLine("-- [MISSING in target -> CREATE OR REPLACE] $($d.Key)")
        [void]$sbL.AppendLine($d.Ddl)
        [void]$sbR.AppendLine("-- $($d.Key) : NOT PRESENT in target")
        $script:missingObjs += ,([pscustomobject]@{ Label=("{0,-11} {1}" -f $kind, $d.Key); Ddl=$d.Ddl })
      } elseif( ($tMap[$d.Key].Trim()) -ne ($d.Ddl.Trim()) ){
        [void]$sbL.AppendLine("-- [DIFFERS] DEV version of $($d.Key):")
        [void]$sbL.AppendLine($d.Ddl)
        [void]$sbR.AppendLine("-- [DIFFERS] TARGET version of $($d.Key):")
        [void]$sbR.AppendLine($tMap[$d.Key])
        $script:missingObjs += ,([pscustomobject]@{ Label=("{0,-11} {1}  [CHANGED]" -f $kind, $d.Key); Ddl=$d.Ddl })
      }
    }
  }

  & $emit "MISSING SEQUENCES" `
    "SELECT schemaname||'.'||sequencename || E'\n@@KEYSEP@@\n' || 'CREATE SEQUENCE IF NOT EXISTS '||schemaname||'.'||sequencename||' AS '||data_type||' INCREMENT BY '||increment_by||' START WITH '||start_value||';' || E'\n@@ROWEND@@' FROM pg_sequences WHERE schemaname='$S'" `
    "SELECT schemaname||'.'||sequencename FROM pg_sequences WHERE schemaname='$S'" $false

  # NOTE: exclude C/internal functions and EXTENSION-owned functions (e.g. log_fdw's log_fdw_handler) -
  # those cannot be created with CREATE FUNCTION ('permission denied for language c'); they come from CREATE EXTENSION.
  & $emitDef "FUNCTIONS / PROCEDURES (missing or changed)" `
    "SELECT n.nspname||'.'||p.proname||'('||pg_get_function_identity_arguments(p.oid)||')' || E'\n@@KEYSEP@@\n' || pg_get_functiondef(p.oid) || E'\n@@ROWEND@@' FROM pg_proc p JOIN pg_namespace n ON n.oid=p.pronamespace WHERE p.prokind IN ('f','p') AND n.nspname='$S' AND p.prolang NOT IN (SELECT oid FROM pg_language WHERE lanname IN ('c','internal')) AND NOT EXISTS (SELECT 1 FROM pg_depend d WHERE d.classid='pg_proc'::regclass AND d.objid=p.oid AND d.deptype='e')"

  & $emitDef "VIEWS (missing or changed)" `
    "SELECT n.nspname||'.'||c.relname || E'\n@@KEYSEP@@\n' || 'CREATE OR REPLACE VIEW '||n.nspname||'.'||c.relname||' AS '||pg_get_viewdef(c.oid) || E'\n@@ROWEND@@' FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace WHERE c.relkind='v' AND n.nspname='$S'"

  # indexes (non-constraint), skip those on missing tables
  $idxDefSql="SELECT (n.nspname||'.'||ic.relname)||'@@T@@'||(n.nspname||'.'||tc.relname) || E'\n@@KEYSEP@@\n' || pg_get_indexdef(i.indexrelid)||';' || E'\n@@ROWEND@@' FROM pg_index i JOIN pg_class ic ON ic.oid=i.indexrelid JOIN pg_class tc ON tc.oid=i.indrelid JOIN pg_namespace n ON n.oid=ic.relnamespace WHERE i.indexrelid NOT IN (SELECT conindid FROM pg_constraint WHERE conindid<>0) AND n.nspname='$S'"
  $idxKeySql="SELECT n.nspname||'.'||ic.relname FROM pg_index i JOIN pg_class ic ON ic.oid=i.indexrelid JOIN pg_namespace n ON n.oid=ic.relnamespace WHERE i.indexrelid NOT IN (SELECT conindid FROM pg_constraint WHERE conindid<>0) AND n.nspname='$S'"
  $idxDefs=Get-Defs $src $idxDefSql; $idxTKeys=Get-KeySet $tgt $idxKeySql
  [void]$sbL.AppendLine("`n-- ===== [$schema] MISSING INDEXES =====")
  [void]$sbR.AppendLine("`n-- ===== [$schema] MISSING INDEXES =====")
  foreach($d in $idxDefs){
    $kk=$d.Key -split '@@T@@'; $idxKey=$kk[0]; $tblKey= if($kk.Count -gt 1){$kk[1]}else{''}
    if($idxTKeys.Contains($idxKey)){continue}
    if($missTbl -contains $tblKey){continue}
    [void]$sbL.AppendLine($d.Ddl)
    [void]$sbR.AppendLine("-- $idxKey : NOT PRESENT in target")
    $script:missingObjs += ,([pscustomobject]@{ Label="INDEX       $idxKey"; Ddl=$d.Ddl })
  }

  & $emit "MISSING CONSTRAINTS" `
    "SELECT (cn.nspname||'.'||cl.relname)||' '||c.conname || E'\n@@KEYSEP@@\n' || 'ALTER TABLE '||cn.nspname||'.'||cl.relname||' ADD CONSTRAINT '||c.conname||' '||pg_get_constraintdef(c.oid)||';' || E'\n@@ROWEND@@' FROM pg_constraint c JOIN pg_class cl ON cl.oid=c.conrelid JOIN pg_namespace cn ON cn.oid=cl.relnamespace WHERE cn.nspname='$S'" `
    "SELECT (cn.nspname||'.'||cl.relname)||' '||c.conname FROM pg_constraint c JOIN pg_class cl ON cl.oid=c.conrelid JOIN pg_namespace cn ON cn.oid=cl.relnamespace WHERE cn.nspname='$S'" $true
}

function Compare-Objects($src,$tgt,$schemaSel){
  $script:missingObjs = @()        # reset the missing-object list for this compare
  $sbL=New-Object System.Text.StringBuilder
  $sbR=New-Object System.Text.StringBuilder
  $schemas = if($schemaSel -and $schemaSel -ne '(ALL schemas)'){ @($schemaSel) } else { Get-Schemas $src }
  $srcLabel = "$($src.DbHost):$($src.Port)/$($src.Db)"
  $tgtLabel = "$($tgt.DbHost):$($tgt.Port)/$($tgt.Db)"
  [void]$sbL.AppendLine("-- LEFT = SOURCE (DEV)  $srcLabel")
  [void]$sbL.AppendLine("-- DDL to apply on target + DEV version of changed objects")
  [void]$sbL.AppendLine("-- scope: " + ($(if($schemaSel -and $schemaSel -ne '(ALL schemas)'){"schema '$schemaSel'"}else{"ALL schemas"})) + "   generated $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
  [void]$sbR.AppendLine("-- RIGHT = TARGET  $tgtLabel")
  [void]$sbR.AppendLine("-- current/different version of each object (or NOT PRESENT)")
  foreach($schema in $schemas){
    if(Test-Cancelled){ [void]$sbL.AppendLine("`n-- *** CANCELLED by user (before schema $schema) ***"); break }
    [void]$sbL.AppendLine("`n-- ########## SCHEMA: $schema ##########")
    [void]$sbR.AppendLine("`n-- ########## SCHEMA: $schema ##########")
    Append-SchemaDiff $sbL $sbR $src $tgt $schema $tgtLabel
  }
  [pscustomobject]@{ Left=$sbL.ToString(); Right=$sbR.ToString() }
}

# ---------- DATA COMPARE (one table; INSERTs only) ----------
function Compare-Data($src,$tgt,$tbl,$cap){
  if([string]::IsNullOrWhiteSpace($tbl)){ return "" }
  $pkSql = "SELECT a.attname FROM pg_index i JOIN pg_attribute a ON a.attrelid=i.indrelid AND a.attnum=ANY(i.indkey) WHERE i.indrelid='$tbl'::regclass AND i.indisprimary ORDER BY array_position(i.indkey,a.attnum)"
  $pk = @(Invoke-PsqlRaw $src $pkSql | ForEach-Object { "$_".Trim() } | Where-Object { $_ -ne '' -and $_ -notmatch '(?i)error' })
  if($pk.Count -eq 0){ return "" }
  $cols = @(Invoke-PsqlRaw $src ("SELECT a.attname FROM pg_attribute a WHERE a.attrelid='$tbl'::regclass AND a.attnum>0 AND NOT a.attisdropped ORDER BY a.attnum") | ForEach-Object { "$_".Trim() } | Where-Object { $_ -ne '' -and $_ -notmatch '(?i)error' })
  if($cols.Count -eq 0){ return "" }
  $keyExpr = '(' + (($pk | ForEach-Object { "COALESCE($_::text,'')" }) -join "||chr(31)||") + ')'
  $srcKeys = Get-KeySet $src "SELECT $keyExpr FROM $tbl"
  $tgtKeys = Get-KeySet $tgt "SELECT $keyExpr FROM $tbl"
  $missing = @($srcKeys) | Where-Object { -not $tgtKeys.Contains($_) }
  if($missing.Count -eq 0){ return "" }
  if($missing.Count -gt $cap){ $missing = $missing[0..($cap-1)] }
  $colList = $cols -join ', '
  $valExpr = ($cols | ForEach-Object { "quote_nullable($_)" }) -join "||','||"
  $sb = New-Object System.Text.StringBuilder
  $batchSize = 500
  for($i=0; $i -lt $missing.Count; $i += $batchSize){
    if(Test-Cancelled){ break }
    $batch = $missing[$i..([Math]::Min($i+$batchSize-1,$missing.Count-1))]
    $inList = ($batch | ForEach-Object { "'" + ($_ -replace "'","''") + "'" }) -join ','
    $genSql = "SELECT 'INSERT INTO $tbl ($colList) VALUES ('||$valExpr||');' FROM $tbl WHERE $keyExpr IN ($inList)"
    foreach($row in (Invoke-PsqlRaw $src $genSql)){ $r="$row".TrimEnd(); if($r -match '^INSERT INTO '){ [void]$sb.AppendLine($r) } }
  }
  $sb.ToString()
}

function Compare-DataAll($src,$tgt,$tables,$cap){
  $sb=New-Object System.Text.StringBuilder
  foreach($t in $tables){
    if(Test-Cancelled){ [void]$sb.AppendLine("-- *** CANCELLED by user ***"); break }
    $ins = Compare-Data $src $tgt $t $cap; if($ins.Trim() -ne ''){ [void]$sb.Append($ins) }
  }
  $sb.ToString()
}

# ---------- GUI ----------
function Load-Schemas {
  try {
    $script:status.Text="Loading schemas..."; $script:f.Refresh()
    $schemas = Get-Schemas (Read-Conn $script:srcBoxes)
    $script:cmbSchema.Items.Clear()
    [void]$script:cmbSchema.Items.Add('(ALL schemas)')
    foreach($sc in $schemas){ [void]$script:cmbSchema.Items.Add($sc) }
    $script:lblSchCount.Text = "($($schemas.Count) schemas)"
    if($script:cmbSchema.Items.Count -gt 1){ $script:cmbSchema.SelectedIndex=1 } else { $script:cmbSchema.SelectedIndex=0 }
    if($schemas.Count -eq 0){ $script:status.Text="Database not connected."; if([string]::IsNullOrWhiteSpace($script:outL.Text)){ $script:outL.Text="DATABASE NOT CONNECTED (no response within 60 seconds)." } }
    else { $script:status.Text="Loaded $($schemas.Count) schemas in database. Pick one and Compare." }
  } catch { $script:status.Text="Could not load schemas (is the tunnel up?): $($_.Exception.Message)" }
}

function Load-Tables {
  try {
    $sel = "$($script:cmbSchema.SelectedItem)"
    $script:cmbTable.Items.Clear()
    [void]$script:cmbTable.Items.Add('(ALL tables in schema)')
    if([string]::IsNullOrWhiteSpace($sel)){ $script:cmbTable.SelectedIndex=0; $script:lblTblCount.Text="(0 tables/views)"; return }
    if($sel -eq '(ALL schemas)'){
      $q = "SELECT n.nspname||'.'||c.relname FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace WHERE c.relkind IN ('r','p','v') AND NOT c.relispartition AND n.nspname NOT IN ('pg_catalog','information_schema','pg_toast') AND n.nspname NOT LIKE 'pg_temp%' AND n.nspname NOT LIKE 'pg_toast%' ORDER BY 1"
    } else {
      $S = $sel -replace "'","''"
      $q = "SELECT n.nspname||'.'||c.relname FROM pg_class c JOIN pg_namespace n ON n.oid=c.relnamespace WHERE c.relkind IN ('r','p','v') AND NOT c.relispartition AND n.nspname='$S' ORDER BY 1"
    }
    $tabs = @(Invoke-PsqlRaw (Read-Conn $script:srcBoxes) $q | ForEach-Object { "$_".Trim() } | Where-Object { $_ -ne '' -and $_ -notmatch '\s' -and $_ -notmatch '^(SET|BEGIN|COMMIT|ROLLBACK)$' -and $_ -notmatch '(?i)error|psql|fatal|refused|timeout|connection' })
    foreach($tn in $tabs){ [void]$script:cmbTable.Items.Add($tn) }
    $script:lblTblCount.Text = "($($tabs.Count) tables/views)"
    if($script:cmbTable.Items.Count -gt 1){ $script:cmbTable.SelectedIndex=1 } else { $script:cmbTable.SelectedIndex=0 }
    $script:status.Text="$sel : loaded $($tabs.Count) tables/views into the Data-table list."
  } catch { $script:status.Text="Could not load tables: $($_.Exception.Message)" }
}

# Run a client tool (pg_dump/pg_restore/psql/pg_dumpall) with an ARGUMENT ARRAY (splatting handles
# spaces in paths correctly). Password goes via PGPASSWORD, never on the command line.
function Invoke-Tool($exe,$conn,[string[]]$toolArgs){
  $env:PGPASSWORD = $conn.Pwd
  $env:PGCONNECT_TIMEOUT = '30'
  $ErrorActionPreference = 'Continue'
  $out = & $exe @toolArgs 2>&1 | ForEach-Object { "$_" }
  return @{ ok = ($LASTEXITCODE -eq 0); out = ($out -join "`n") }
}

# --------- BACKUP: dump ALL objects (tables, columns, indexes, functions, procedures, sequences,
#           constraints, triggers, views - everything) of a database, or one schema. ---------
function Show-BackupDialog {
  $d=New-Object System.Windows.Forms.Form
  $d.Text="Backup database  ->  pg_dump (all objects: tables, columns, indexes, functions, procedures, sequences, constraints, views)"
  $d.Size=New-Object System.Drawing.Size(720,458); $d.StartPosition='CenterParent'; $d.BackColor=[System.Drawing.Color]::FromArgb(236,240,248)
  try { $d.Icon = New-Object System.Drawing.Icon("C:\Users\user\hmh.ico") } catch {}

  $gb=New-Object System.Windows.Forms.GroupBox; $gb.Text="Which database to back up"; $gb.Location='12,10'; $gb.Size='690,58'; $d.Controls.Add($gb)
  $rbSrc=New-Object System.Windows.Forms.RadioButton; $rbSrc.Text="SOURCE  ($($script:srcBoxes['Host'].Text) / $($script:srcBoxes['Database'].Text))"; $rbSrc.Location='16,22'; $rbSrc.Size='330,22'; $rbSrc.Checked=$true; $gb.Controls.Add($rbSrc)
  $rbTgt=New-Object System.Windows.Forms.RadioButton; $rbTgt.Text="TARGET  ($($script:tgtBoxes['Host'].Text) / $($script:tgtBoxes['Database'].Text))"; $rbTgt.Location='356,22'; $rbTgt.Size='330,22'; $gb.Controls.Add($rbTgt)

  $lblSc=New-Object System.Windows.Forms.Label; $lblSc.Text="Scope:"; $lblSc.Location='16,84'; $lblSc.Size='55,20'; $d.Controls.Add($lblSc)
  $cmbSc=New-Object System.Windows.Forms.ComboBox; $cmbSc.DropDownStyle='DropDownList'; $cmbSc.Location='74,80'; $cmbSc.Size='300,24'; $d.Controls.Add($cmbSc)
  [void]$cmbSc.Items.Add('(whole database - ALL schemas, every object)')
  $btnLoadSc=New-Object System.Windows.Forms.Button; $btnLoadSc.Text="Load schemas"; $btnLoadSc.Location='384,79'; $btnLoadSc.Size='110,26'; $d.Controls.Add($btnLoadSc)
  $cmbSc.SelectedIndex=0
  # preselect the main window's schema if one is chosen
  $mainSel="$($script:cmbSchema.SelectedItem)"

  $gb2=New-Object System.Windows.Forms.GroupBox; $gb2.Text="Format  (pg_dump -F)"; $gb2.Location='12,116'; $gb2.Size='690,80'; $d.Controls.Add($gb2)
  $rbC=New-Object System.Windows.Forms.RadioButton; $rbC.Text="Custom  -Fc  (.dump) - compressed, selective + parallel restore (recommended)"; $rbC.Location='16,20'; $rbC.Size='500,22'; $rbC.Checked=$true; $gb2.Controls.Add($rbC)
  $rbP=New-Object System.Windows.Forms.RadioButton; $rbP.Text="Plain  -Fp  (.sql) - readable script, restore with psql"; $rbP.Location='16,44'; $rbP.Size='330,22'; $gb2.Controls.Add($rbP)
  $rbD=New-Object System.Windows.Forms.RadioButton; $rbD.Text="Directory  -Fd  (folder) - parallel dump/restore"; $rbD.Location='360,20'; $rbD.Size='250,22'; $gb2.Controls.Add($rbD)
  $rbT=New-Object System.Windows.Forms.RadioButton; $rbT.Text="Tar  -Ft  (.tar) - tar archive"; $rbT.Location='360,44'; $rbT.Size='200,22'; $gb2.Controls.Add($rbT)
  $lblJ=New-Object System.Windows.Forms.Label; $lblJ.Text="-j"; $lblJ.Location='566,46'; $lblJ.Size='20,20'; $gb2.Controls.Add($lblJ)
  $txtJ=New-Object System.Windows.Forms.TextBox; $txtJ.Text="4"; $txtJ.Location='586,44'; $txtJ.Size='36,22'; $txtJ.Enabled=$false; $gb2.Controls.Add($txtJ)

  $lblF=New-Object System.Windows.Forms.Label; $lblF.Text="Save to:"; $lblF.Location='16,212'; $lblF.Size='55,20'; $d.Controls.Add($lblF)
  $txtF=New-Object System.Windows.Forms.TextBox; $txtF.Location='74,209'; $txtF.Size='520,24'; $d.Controls.Add($txtF)
  $btnBr=New-Object System.Windows.Forms.Button; $btnBr.Text="Browse..."; $btnBr.Location='600,208'; $btnBr.Size='100,26'; $d.Controls.Add($btnBr)
  $dl=($script:srcBoxes['Database'].Text); $def=Join-Path ([Environment]::GetFolderPath('UserProfile')) ("Downloads\" + $dl + ".dump")
  $txtF.Text=$def

  $log=New-Object System.Windows.Forms.TextBox; $log.Multiline=$true; $log.ScrollBars='Vertical'; $log.ReadOnly=$true; $log.Location='12,244'; $log.Size='690,116'; $log.Font=New-Object System.Drawing.Font("Consolas",9); $log.BackColor=[System.Drawing.Color]::FromArgb(12,12,18); $log.ForeColor=[System.Drawing.Color]::FromArgb(200,230,201); $d.Controls.Add($log)

  $btnRun=New-Object System.Windows.Forms.Button; $btnRun.Text="Start Backup"; $btnRun.Location='12,370'; $btnRun.Size='200,32'; $btnRun.BackColor=[System.Drawing.Color]::SeaGreen; $btnRun.ForeColor=[System.Drawing.Color]::White; $btnRun.Font=New-Object System.Drawing.Font("Segoe UI",10,[System.Drawing.FontStyle]::Bold); $d.Controls.Add($btnRun)
  $btnCl=New-Object System.Windows.Forms.Button; $btnCl.Text="Close"; $btnCl.Location='222,370'; $btnCl.Size='100,32'; $d.Controls.Add($btnCl)

  $pickConn = { if($rbTgt.Checked){ Read-Conn $script:tgtBoxes } else { Read-Conn $script:srcBoxes } }
  # extension that matches the chosen format: custom->.dump  plain->.sql  tar->.tar  directory->(folder, no ext)
  $extOf = { if($rbP.Checked){'.sql'} elseif($rbT.Checked){'.tar'} elseif($rbD.Checked){''} else {'.dump'} }
  $syncExt = {
    $txtJ.Enabled = $rbD.Checked                       # -j only applies to directory format
    $p=$txtF.Text; if($p){ $stem=[System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($p), [System.IO.Path]::GetFileNameWithoutExtension($p)); $txtF.Text = $stem + (& $extOf) }
  }
  $rbC.Add_CheckedChanged($syncExt); $rbP.Add_CheckedChanged($syncExt); $rbD.Add_CheckedChanged($syncExt); $rbT.Add_CheckedChanged($syncExt)

  $btnLoadSc.Add_Click({
    try {
      $c = & $pickConn
      $log.AppendText("loading schemas from $($c.DbHost)/$($c.Db) ...`r`n")
      $cmbSc.Items.Clear(); [void]$cmbSc.Items.Add('(whole database - ALL schemas, every object)')
      foreach($s in (Get-Schemas $c)){ [void]$cmbSc.Items.Add($s) }
      $sel = 0
      if($mainSel -and $mainSel -ne '(ALL schemas)'){ $i=$cmbSc.Items.IndexOf($mainSel); if($i -ge 0){ $sel=$i } }
      $cmbSc.SelectedIndex=$sel
    } catch { $log.AppendText("could not load schemas: $($_.Exception.Message)`r`n") }
  })
  $btnBr.Add_Click({
    if($rbD.Checked){                                   # directory format -> pick a folder
      $fbd=New-Object System.Windows.Forms.FolderBrowserDialog; $fbd.Description="Choose an EMPTY folder for the directory-format dump"
      if($fbd.ShowDialog() -eq 'OK'){ $txtF.Text=$fbd.SelectedPath }
      return
    }
    $sfd=New-Object System.Windows.Forms.SaveFileDialog
    $sfd.Filter= if($rbP.Checked){"SQL script (*.sql)|*.sql|All files (*.*)|*.*"} elseif($rbT.Checked){"Tar archive (*.tar)|*.tar|All files (*.*)|*.*"} else {"Custom dump (*.dump)|*.dump|All files (*.*)|*.*"}
    $sfd.FileName=[System.IO.Path]::GetFileName($txtF.Text)
    if($sfd.ShowDialog() -eq 'OK'){ $txtF.Text=$sfd.FileName }
  })
  $btnCl.Add_Click({ $d.Close() })
  $btnRun.Add_Click({
    $c = & $pickConn
    $outFile = $txtF.Text.Trim()
    if(-not $outFile){ [System.Windows.Forms.MessageBox]::Show("Choose where to save the backup.","Backup")|Out-Null; return }
    $fmt = if($rbP.Checked){'p'} elseif($rbD.Checked){'d'} elseif($rbT.Checked){'t'} else {'c'}
    if($fmt -eq 'd' -and (Test-Path $outFile) -and @(Get-ChildItem -LiteralPath $outFile -ErrorAction SilentlyContinue).Count -gt 0){
      if([System.Windows.Forms.MessageBox]::Show("A directory-format dump needs an EMPTY folder.`r`n'$outFile' is not empty. Continue anyway?","Backup",'YesNo','Warning') -ne 'Yes'){ return }
    }
    $a = @('-h',$c.DbHost,'-p',"$($c.Port)",'-U',$c.User,'-d',$c.Db,'-w','--no-owner','--no-privileges','-F',$fmt,'-v','-f',$outFile)
    if($fmt -eq 'd'){ $jj=0; [void][int]::TryParse($txtJ.Text.Trim(),[ref]$jj); if($jj -gt 1){ $a+=@('-j',"$jj") } }
    $scSel = "$($cmbSc.SelectedItem)"
    if($scSel -and $scSel -notlike '(whole database*'){ $a += @('-n',$scSel); $scopeTxt="schema '$scSel'" } else { $scopeTxt="whole database (all schemas)" }
    $fmtName = if($rbP.Checked){'plain .sql'} elseif($rbD.Checked){'directory'} elseif($rbT.Checked){'tar'} else {'custom'}
    $btnRun.Enabled=$false; $btnCl.Enabled=$false; $d.Cursor='WaitCursor'
    $log.AppendText("pg_dump ($fmtName) $scopeTxt of $($c.Db)  ->  $outFile`r`nrunning (please wait) ...`r`n"); $d.Refresh()
    $r = Invoke-Tool $script:PGDUMP $c $a
    $d.Cursor='Default'; $btnRun.Enabled=$true; $btnCl.Enabled=$true
    if($r.ok -and (Test-Path $outFile)){
      if($fmt -eq 'd'){ $bytes=(Get-ChildItem -LiteralPath $outFile -Recurse -File -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum } else { $bytes=(Get-Item $outFile).Length }
      $sz=[math]::Round(($bytes)/1MB,2)
      $log.AppendText("DONE - backup written ($sz MB): $outFile`r`n")
      $script:status.Text="Backup complete: $outFile ($sz MB)."
    } else {
      $log.AppendText("FAILED:`r`n"+(($r.out -split "`n" | Where-Object { $_ -match '(?i)error|fatal|pg_dump' }) -join "`r`n")+"`r`n")
    }
  })
  $d.ShowDialog() | Out-Null
}

# --------- RESTORE: popup to restore a backup into SOURCE or TARGET, choosing scope
#           (whole database / single schema / whole cluster). ---------
function Show-RestoreDialog {
  $d=New-Object System.Windows.Forms.Form
  $d.Text="Restore backup  ->  choose scope (schema / whole database / cluster) and target"
  $d.Size=New-Object System.Drawing.Size(720,470); $d.StartPosition='CenterParent'; $d.BackColor=[System.Drawing.Color]::FromArgb(236,240,248)
  try { $d.Icon = New-Object System.Drawing.Icon("C:\Users\user\hmh.ico") } catch {}

  $lblF=New-Object System.Windows.Forms.Label; $lblF.Text="Backup file:"; $lblF.Location='16,16'; $lblF.Size='75,20'; $d.Controls.Add($lblF)
  $txtF=New-Object System.Windows.Forms.TextBox; $txtF.Location='94,13'; $txtF.Size='500,24'; $d.Controls.Add($txtF)
  $btnBr=New-Object System.Windows.Forms.Button; $btnBr.Text="Browse..."; $btnBr.Location='600,12'; $btnBr.Size='100,26'; $d.Controls.Add($btnBr)
  $lblK=New-Object System.Windows.Forms.Label; $lblK.Text="Detected format: -"; $lblK.Location='94,40'; $lblK.Size='500,18'; $lblK.ForeColor=[System.Drawing.Color]::DimGray; $d.Controls.Add($lblK)

  $gb=New-Object System.Windows.Forms.GroupBox; $gb.Text="Restore INTO which database"; $gb.Location='12,64'; $gb.Size='690,56'; $d.Controls.Add($gb)
  $rbSrc=New-Object System.Windows.Forms.RadioButton; $rbSrc.Text="SOURCE  ($($script:srcBoxes['Host'].Text) / $($script:srcBoxes['Database'].Text))"; $rbSrc.Location='16,22'; $rbSrc.Size='330,22'; $gb.Controls.Add($rbSrc)
  $rbTgt=New-Object System.Windows.Forms.RadioButton; $rbTgt.Text="TARGET  ($($script:tgtBoxes['Host'].Text) / $($script:tgtBoxes['Database'].Text))"; $rbTgt.Location='356,22'; $rbTgt.Size='330,22'; $rbTgt.Checked=$true; $gb.Controls.Add($rbTgt)

  $gb2=New-Object System.Windows.Forms.GroupBox; $gb2.Text="Scope"; $gb2.Location='12,126'; $gb2.Size='690,86'; $d.Controls.Add($gb2)
  $rbWhole=New-Object System.Windows.Forms.RadioButton; $rbWhole.Text="Whole database (everything in the dump)"; $rbWhole.Location='16,20'; $rbWhole.Size='320,22'; $rbWhole.Checked=$true; $gb2.Controls.Add($rbWhole)
  $rbSchema=New-Object System.Windows.Forms.RadioButton; $rbSchema.Text="Single schema:"; $rbSchema.Location='16,48'; $rbSchema.Size='120,22'; $gb2.Controls.Add($rbSchema)
  $cmbSc=New-Object System.Windows.Forms.ComboBox; $cmbSc.DropDownStyle='DropDown'; $cmbSc.Location='140,46'; $cmbSc.Size='190,24'; $gb2.Controls.Add($cmbSc)
  $btnLoadSc=New-Object System.Windows.Forms.Button; $btnLoadSc.Text="Load schemas"; $btnLoadSc.Location='338,46'; $btnLoadSc.Size='110,24'; $gb2.Controls.Add($btnLoadSc)
  $rbCluster=New-Object System.Windows.Forms.RadioButton; $rbCluster.Text="Whole CLUSTER (all databases + roles) - from a pg_dumpall .sql, runs on 'postgres'"; $rbCluster.Location='360,20'; $rbCluster.Size='320,44'; $gb2.Controls.Add($rbCluster)

  $gb3=New-Object System.Windows.Forms.GroupBox; $gb3.Text="Options"; $gb3.Location='12,218'; $gb3.Size='690,50'; $d.Controls.Add($gb3)
  $ckNoOwner=New-Object System.Windows.Forms.CheckBox; $ckNoOwner.Text="--no-owner"; $ckNoOwner.Location='16,20'; $ckNoOwner.Size='110,22'; $ckNoOwner.Checked=$true; $gb3.Controls.Add($ckNoOwner)
  $ckClean=New-Object System.Windows.Forms.CheckBox; $ckClean.Text="--clean --if-exists (drop first)"; $ckClean.Location='134,20'; $ckClean.Size='210,22'; $gb3.Controls.Add($ckClean)
  $lblJ=New-Object System.Windows.Forms.Label; $lblJ.Text="Parallel jobs -j:"; $lblJ.Location='360,22'; $lblJ.Size='100,20'; $gb3.Controls.Add($lblJ)
  $txtJ=New-Object System.Windows.Forms.TextBox; $txtJ.Text="4"; $txtJ.Location='456,19'; $txtJ.Size='40,24'; $gb3.Controls.Add($txtJ)

  $log=New-Object System.Windows.Forms.TextBox; $log.Multiline=$true; $log.ScrollBars='Vertical'; $log.ReadOnly=$true; $log.Location='12,274'; $log.Size='690,110'; $log.Font=New-Object System.Drawing.Font("Consolas",9); $log.BackColor=[System.Drawing.Color]::FromArgb(12,12,18); $log.ForeColor=[System.Drawing.Color]::FromArgb(200,230,201); $d.Controls.Add($log)

  $btnRun=New-Object System.Windows.Forms.Button; $btnRun.Text="Start Restore"; $btnRun.Location='12,392'; $btnRun.Size='200,32'; $btnRun.BackColor=[System.Drawing.Color]::SeaGreen; $btnRun.ForeColor=[System.Drawing.Color]::White; $btnRun.Font=New-Object System.Drawing.Font("Segoe UI",10,[System.Drawing.FontStyle]::Bold); $d.Controls.Add($btnRun)
  $btnCl=New-Object System.Windows.Forms.Button; $btnCl.Text="Close"; $btnCl.Location='222,392'; $btnCl.Size='100,32'; $d.Controls.Add($btnCl)

  $pickConn = { if($rbSrc.Checked){ Read-Conn $script:srcBoxes } else { Read-Conn $script:tgtBoxes } }
  $detect = {
    $p=$txtF.Text.Trim()
    if(-not (Test-Path $p)){ $lblK.Text="Detected format: -"; return 'missing' }
    $k='plain'
    if(Test-Path -LiteralPath $p -PathType Container){
      $k = if(Test-Path (Join-Path $p 'toc.dat')){'directory'}else{'directory'}   # -Fd dump = a folder
    } else {
      try { $fs=[System.IO.File]::OpenRead($p); $buf=New-Object byte[] 262; $n=$fs.Read($buf,0,262); $fs.Close()
            if($n -ge 5 -and [System.Text.Encoding]::ASCII.GetString($buf,0,5) -eq 'PGDMP'){ $k='custom' }
            elseif($n -ge 262 -and [System.Text.Encoding]::ASCII.GetString($buf,257,5) -eq 'ustar'){ $k='tar' }
            elseif($p -match '(?i)\.tar$'){ $k='tar' } } catch {}
    }
    $nice = switch($k){ 'custom'{'custom (-Fc)  ->  pg_restore'} 'tar'{'tar (-Ft)  ->  pg_restore'} 'directory'{'directory (-Fd)  ->  pg_restore'} default{'plain SQL  ->  psql'} }
    $lblK.Text = "Detected format: $nice"
    return $k
  }
  $btnBr.Add_Click({
    $ofd=New-Object System.Windows.Forms.OpenFileDialog; $ofd.Filter="PostgreSQL dumps (*.dump;*.sql;*.tar;*.backup)|*.dump;*.sql;*.tar;*.backup|All files (*.*)|*.*"
    if($ofd.ShowDialog() -eq 'OK'){ $txtF.Text=$ofd.FileName; & $detect | Out-Null }
    else { $fbd=New-Object System.Windows.Forms.FolderBrowserDialog; $fbd.Description="...or choose a directory-format (-Fd) dump FOLDER"; if($fbd.ShowDialog() -eq 'OK'){ $txtF.Text=$fbd.SelectedPath; & $detect | Out-Null } }
  })
  $txtF.Add_TextChanged({ & $detect | Out-Null })
  $btnLoadSc.Add_Click({
    try { $c=& $pickConn; $cmbSc.Items.Clear(); foreach($s in (Get-Schemas $c)){ [void]$cmbSc.Items.Add($s) }; if($cmbSc.Items.Count){ $cmbSc.SelectedIndex=0 } }
    catch { $log.AppendText("could not load schemas: $($_.Exception.Message)`r`n") }
  })
  $btnCl.Add_Click({ $d.Close() })
  $btnRun.Add_Click({
    $c = & $pickConn
    $p = $txtF.Text.Trim()
    if(-not (Test-Path $p)){ [System.Windows.Forms.MessageBox]::Show("Choose an existing backup file.","Restore")|Out-Null; return }
    $k = & $detect
    $exe=$null; $a=$null; $desc=$null
    if($rbCluster.Checked){
      if($k -ne 'plain'){ [System.Windows.Forms.MessageBox]::Show("A whole-CLUSTER restore needs a PLAIN .sql file from pg_dumpall.","Restore")|Out-Null; return }
      $exe=$script:PSQL; $a=@('-h',$c.DbHost,'-p',"$($c.Port)",'-U',$c.User,'-d','postgres','-w','-f',$p); $desc="cluster (all databases + roles)"
    } elseif($k -eq 'plain'){
      if($rbSchema.Checked){ [System.Windows.Forms.MessageBox]::Show("Single-schema restore needs a CUSTOM (.dump) file. A plain .sql restores as a whole.","Restore")|Out-Null; return }
      $exe=$script:PSQL; $a=@('-h',$c.DbHost,'-p',"$($c.Port)",'-U',$c.User,'-d',$c.Db,'-w','-f',$p); $desc="whole database (plain SQL via psql)"
    } else {
      $exe=$script:PGRESTORE; $a=@('-h',$c.DbHost,'-p',"$($c.Port)",'-U',$c.User,'-d',$c.Db,'-w','-v')
      if($ckNoOwner.Checked){ $a+='--no-owner' }
      if($ckClean.Checked){ $a+=@('--clean','--if-exists') }
      $jj=0; [void][int]::TryParse($txtJ.Text.Trim(),[ref]$jj); if($jj -gt 1){ $a+=@('-j',"$jj") }
      if($rbSchema.Checked){ $sc="$($cmbSc.Text)".Trim(); if(-not $sc){ [System.Windows.Forms.MessageBox]::Show("Type or pick a schema name.","Restore")|Out-Null; return }; $a+=@('-n',$sc); $desc="schema '$sc'" } else { $desc="whole database" }
      $a += $p
    }
    if([System.Windows.Forms.MessageBox]::Show("Restore $desc INTO $($c.DbHost)/$($c.Db)?`r`nThis writes to that database.","Confirm restore",'YesNo','Warning') -ne 'Yes'){ return }
    $btnRun.Enabled=$false; $btnCl.Enabled=$false; $d.Cursor='WaitCursor'
    $log.AppendText("restoring $desc into $($c.DbHost)/$($c.Db) ...`r`nrunning (please wait) ...`r`n"); $d.Refresh()
    $r = Invoke-Tool $exe $c $a
    $d.Cursor='Default'; $btnRun.Enabled=$true; $btnCl.Enabled=$true
    if($r.ok){ $log.AppendText("DONE - restore finished (exit 0).`r`n"); $script:status.Text="Restore complete ($desc)." }
    else { $log.AppendText("FINISHED WITH ERRORS:`r`n"+(($r.out -split "`n" | Where-Object { $_ -match '(?i)error|fatal' }) | Select-Object -First 20 -join "`r`n")+"`r`n") }
  })
  $d.ShowDialog() | Out-Null
}

function Show-MissingDialog {
  if(-not $script:missingObjs -or $script:missingObjs.Count -eq 0){
    [System.Windows.Forms.MessageBox]::Show("No missing objects collected. Click 'Compare' first - the missing objects (tables, columns, sequences, functions, views, indexes, constraints) are gathered during the compare.","Apply Missing Object") | Out-Null
    return
  }
  $d=New-Object System.Windows.Forms.Form
  $d.Text="Missing Objects  ->  select and APPLY to TARGET ($($script:tgtBoxes['Host'].Text)/$($script:tgtBoxes['Database'].Text))"
  $d.Size=New-Object System.Drawing.Size(1020,660); $d.StartPosition='CenterParent'; $d.BackColor=[System.Drawing.Color]::FromArgb(236,240,248)
  try { $d.Icon = New-Object System.Drawing.Icon("C:\Users\user\hmh.ico") } catch {}
  $lbl=New-Object System.Windows.Forms.Label; $lbl.Text="$($script:missingObjs.Count) missing/changed object(s). Select one or more (Ctrl/Shift), preview the DDL, then Apply."; $lbl.Location='10,8'; $lbl.Size='990,20'; $d.Controls.Add($lbl)
  $lst=New-Object System.Windows.Forms.ListBox; $lst.Location='10,34'; $lst.Size='470,520'; $lst.SelectionMode='MultiExtended'; $lst.Font=New-Object System.Drawing.Font("Consolas",9); $lst.Anchor='Top,Bottom,Left'
  foreach($m in $script:missingObjs){ [void]$lst.Items.Add($m.Label) }
  $d.Controls.Add($lst)
  $prev=New-Object System.Windows.Forms.TextBox; $prev.Multiline=$true; $prev.ScrollBars='Both'; $prev.WordWrap=$false; $prev.ReadOnly=$true; $prev.Font=New-Object System.Drawing.Font("Consolas",9); $prev.Location='490,34'; $prev.Size='510,520'; $prev.BackColor=[System.Drawing.Color]::FromArgb(235,242,255); $prev.Anchor='Top,Bottom,Left,Right'
  $d.Controls.Add($prev)
  $lst.Add_SelectedIndexChanged({
    $i=$lst.SelectedIndex
    if($i -ge 0 -and $i -lt $script:missingObjs.Count){ $prev.Text = ("" + $script:missingObjs[$i].Ddl) -replace "`n","`r`n" }
  })
  if($lst.Items.Count -gt 0){ $lst.SelectedIndex=0 }
  $stat=New-Object System.Windows.Forms.Label; $stat.Text="Ready."; $stat.Location='10,566'; $stat.Size='990,20'; $stat.Anchor='Bottom,Left,Right'; $d.Controls.Add($stat)

  function script:Apply-MissingItems($idxs){
    if(-not $idxs -or $idxs.Count -eq 0){ $stat.Text="Nothing selected."; return }
    $tgt=Read-Conn $script:tgtBoxes
    $okN=0; $failN=0; $rep=New-Object System.Text.StringBuilder
    $d.Cursor='WaitCursor'
    foreach($i in $idxs){
      $m=$script:missingObjs[$i]
      $r=Invoke-PsqlExec $tgt $m.Ddl
      if($r.ok){ $okN++; [void]$rep.AppendLine("OK   : $($m.Label)") }
      else {
        $failN++
        $emsg = (($r.out -split "`n" | Where-Object { $_ -match '(?i)error' }) -join ' ').Trim()
        [void]$rep.AppendLine("FAIL : $($m.Label)`r`n         $emsg")
        if($emsg -match '(?i)permission denied for language|language "?c"?'){
          [void]$rep.AppendLine("         -> This is an EXTENSION/C function - it can't be created with CREATE FUNCTION. Run CREATE EXTENSION <name> on the target instead.")
        } elseif($emsg -match '(?i)does not exist'){
          [void]$rep.AppendLine("         -> A dependency (referenced table/type/function) is not on the target yet. Apply that first, then retry.")
        }
      }
      $stat.Text="Applying ... $okN OK, $failN failed"; $d.Refresh()
    }
    $d.Cursor='Default'
    $prev.Text = ($rep.ToString()) -replace "`n","`r`n"
    $stat.Text="Done: $okN applied OK, $failN failed. (Re-run Compare to refresh the list.)"
  }

  $bApply=New-Object System.Windows.Forms.Button; $bApply.Text="Apply Selected to TARGET"; $bApply.Location='10,592'; $bApply.Size='210,30'; $bApply.BackColor=[System.Drawing.Color]::SeaGreen; $bApply.ForeColor=[System.Drawing.Color]::White; $bApply.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $bApply.Anchor='Bottom,Left'; $d.Controls.Add($bApply)
  $bAll=New-Object System.Windows.Forms.Button; $bAll.Text="Apply ALL Missing"; $bAll.Location='230,592'; $bAll.Size='170,30'; $bAll.BackColor=[System.Drawing.Color]::DarkOrange; $bAll.ForeColor=[System.Drawing.Color]::White; $bAll.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $bAll.Anchor='Bottom,Left'; $d.Controls.Add($bAll)
  $bClose=New-Object System.Windows.Forms.Button; $bClose.Text="Close"; $bClose.Location='410,592'; $bClose.Size='100,30'; $bClose.Anchor='Bottom,Left'; $d.Controls.Add($bClose)
  $bApply.Add_Click({ Apply-MissingItems @($lst.SelectedIndices) })
  $bAll.Add_Click({
    if([System.Windows.Forms.MessageBox]::Show("Apply ALL $($script:missingObjs.Count) missing object(s) to the TARGET now?","Apply ALL",'YesNo','Warning') -eq 'Yes'){
      Apply-MissingItems @(0..($script:missingObjs.Count-1))
    }
  })
  $bClose.Add_Click({ $d.Close() })
  [void]$d.ShowDialog()
}

function Build-Form {
  $script:f = New-Object System.Windows.Forms.Form
  $script:f.Text = "Compare Missing Object"
  $script:f.Size = New-Object System.Drawing.Size(1180,820)
  $script:f.StartPosition = 'CenterScreen'
  $script:f.BackColor = [System.Drawing.Color]::FromArgb(236,240,248)
  try { $script:f.Icon = New-Object System.Drawing.Icon("C:\Users\user\hmh.ico") } catch {}

  function Add-ConnGroup($title,$x,$dHost,$dPort,$dDb,$dUser,$dPwd){
    $g = New-Object System.Windows.Forms.GroupBox
    $g.Text=$title; $g.Location=New-Object System.Drawing.Point($x,10); $g.Size=New-Object System.Drawing.Size(560,150)
    $labels=@('Host','Port','Database','User','Password'); $defs=@($dHost,$dPort,$dDb,$dUser,$dPwd); $boxes=@{}
    for($i=0;$i -lt 5;$i++){
      $l=New-Object System.Windows.Forms.Label; $l.Text=$labels[$i]; $l.Location=New-Object System.Drawing.Point(10,(25+$i*24)); $l.Size=New-Object System.Drawing.Size(70,20); $g.Controls.Add($l)
      $t=New-Object System.Windows.Forms.TextBox; $t.Text=$defs[$i]; $t.Location=New-Object System.Drawing.Point(85,(22+$i*24)); $t.Size=New-Object System.Drawing.Size(460,20)
      if($labels[$i] -eq 'Password'){ $t.UseSystemPasswordChar=$true }
      $g.Controls.Add($t); $boxes[$labels[$i]]=$t
    }
    $script:f.Controls.Add($g)
    return $boxes
  }

  # Passwords are intentionally BLANK - type them into the Password box at runtime (never commit real passwords).
  $script:srcBoxes = Add-ConnGroup "Source Database" 10  "localhost" "5432" "iepfa" "iepfaadmin" ""
  $script:tgtBoxes = Add-ConnGroup "Target Database" 590 "localhost" "5433" "iepfa" "iepfaadmin" ""

  $script:btnTest = New-Object System.Windows.Forms.Button; $script:btnTest.Text="Connect / Load Schemas"; $script:btnTest.Location=New-Object System.Drawing.Point(10,168); $script:btnTest.Size=New-Object System.Drawing.Size(170,28); $script:btnTest.BackColor=[System.Drawing.Color]::Goldenrod; $script:btnTest.ForeColor=[System.Drawing.Color]::White; $script:btnTest.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $script:f.Controls.Add($script:btnTest)
  $btnTest = $script:btnTest
  $lblSch = New-Object System.Windows.Forms.Label; $lblSch.Text="Schema:"; $lblSch.Location=New-Object System.Drawing.Point(190,174); $lblSch.Size=New-Object System.Drawing.Size(55,20); $script:f.Controls.Add($lblSch)
  $script:cmbSchema = New-Object System.Windows.Forms.ComboBox; $script:cmbSchema.DropDownStyle='DropDownList'; $script:cmbSchema.Location=New-Object System.Drawing.Point(248,170); $script:cmbSchema.Size=New-Object System.Drawing.Size(160,24); $script:f.Controls.Add($script:cmbSchema)
  $script:lblSchCount = New-Object System.Windows.Forms.Label; $script:lblSchCount.Text="(0 schemas)"; $script:lblSchCount.Location=New-Object System.Drawing.Point(414,174); $script:lblSchCount.Size=New-Object System.Drawing.Size(95,20); $script:f.Controls.Add($script:lblSchCount)
  $script:btnObj  = New-Object System.Windows.Forms.Button; $script:btnObj.Text="Compare"; $script:btnObj.Location=New-Object System.Drawing.Point(515,168); $script:btnObj.Size=New-Object System.Drawing.Size(190,28); $script:btnObj.BackColor=[System.Drawing.Color]::CornflowerBlue; $script:btnObj.ForeColor=[System.Drawing.Color]::White; $script:btnObj.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $script:f.Controls.Add($script:btnObj)
  $btnObj = $script:btnObj
  $script:btnCancel = New-Object System.Windows.Forms.Button; $script:btnCancel.Text="Cancel Query"; $script:btnCancel.Location=New-Object System.Drawing.Point(713,168); $script:btnCancel.Size=New-Object System.Drawing.Size(120,28); $script:btnCancel.BackColor=[System.Drawing.Color]::Firebrick; $script:btnCancel.ForeColor=[System.Drawing.Color]::White; $script:btnCancel.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $script:btnCancel.Enabled=$false; $script:f.Controls.Add($script:btnCancel)
  $script:btnDisc = New-Object System.Windows.Forms.Button; $script:btnDisc.Text="Disconnect"; $script:btnDisc.Location=New-Object System.Drawing.Point(841,168); $script:btnDisc.Size=New-Object System.Drawing.Size(120,28); $script:btnDisc.BackColor=[System.Drawing.Color]::DimGray; $script:btnDisc.ForeColor=[System.Drawing.Color]::White; $script:btnDisc.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $script:f.Controls.Add($script:btnDisc)
  $script:btnApplyMiss = New-Object System.Windows.Forms.Button; $script:btnApplyMiss.Text="Apply Missing..."; $script:btnApplyMiss.Location=New-Object System.Drawing.Point(969,168); $script:btnApplyMiss.Size=New-Object System.Drawing.Size(180,28); $script:btnApplyMiss.BackColor=[System.Drawing.Color]::MediumSeaGreen; $script:btnApplyMiss.ForeColor=[System.Drawing.Color]::White; $script:btnApplyMiss.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $script:f.Controls.Add($script:btnApplyMiss)
  $script:btnApplyMiss.Add_Click({ Show-MissingDialog })

  $lblTbl = New-Object System.Windows.Forms.Label; $lblTbl.Text="Data table:"; $lblTbl.Location=New-Object System.Drawing.Point(10,208); $lblTbl.Size=New-Object System.Drawing.Size(70,20); $script:f.Controls.Add($lblTbl)
  $script:cmbTable = New-Object System.Windows.Forms.ComboBox; $script:cmbTable.DropDownStyle='DropDown'; $script:cmbTable.Location=New-Object System.Drawing.Point(85,205); $script:cmbTable.Size=New-Object System.Drawing.Size(170,24); $script:f.Controls.Add($script:cmbTable)
  $script:lblTblCount = New-Object System.Windows.Forms.Label; $script:lblTblCount.Text="(0 tables/views)"; $script:lblTblCount.Location=New-Object System.Drawing.Point(260,208); $script:lblTblCount.Size=New-Object System.Drawing.Size(110,20); $script:f.Controls.Add($script:lblTblCount)
  $script:cmbSchema.Add_SelectedIndexChanged({ Load-Tables })
  $script:btnData = New-Object System.Windows.Forms.Button; $script:btnData.Text="Generate Query"; $script:btnData.Location=New-Object System.Drawing.Point(378,202); $script:btnData.Size=New-Object System.Drawing.Size(220,28); $script:btnData.BackColor=[System.Drawing.Color]::SeaGreen; $script:btnData.ForeColor=[System.Drawing.Color]::White; $script:btnData.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $script:f.Controls.Add($script:btnData)
  $btnData = $script:btnData
  $btnSave = New-Object System.Windows.Forms.Button; $btnSave.Text="Save Output..."; $btnSave.Location=New-Object System.Drawing.Point(608,202); $btnSave.Size=New-Object System.Drawing.Size(120,28); $btnSave.BackColor=[System.Drawing.Color]::SlateGray; $btnSave.ForeColor=[System.Drawing.Color]::White; $script:f.Controls.Add($btnSave)
  $script:btnBackup = New-Object System.Windows.Forms.Button; $script:btnBackup.Text="Backup..."; $script:btnBackup.Location=New-Object System.Drawing.Point(735,202); $script:btnBackup.Size=New-Object System.Drawing.Size(96,28); $script:btnBackup.BackColor=[System.Drawing.Color]::SaddleBrown; $script:btnBackup.ForeColor=[System.Drawing.Color]::White; $script:btnBackup.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $script:f.Controls.Add($script:btnBackup)
  $script:btnBackup.Add_Click({ Show-BackupDialog })
  $script:btnRestore = New-Object System.Windows.Forms.Button; $script:btnRestore.Text="Restore..."; $script:btnRestore.Location=New-Object System.Drawing.Point(833,202); $script:btnRestore.Size=New-Object System.Drawing.Size(96,28); $script:btnRestore.BackColor=[System.Drawing.Color]::MediumPurple; $script:btnRestore.ForeColor=[System.Drawing.Color]::White; $script:btnRestore.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $script:f.Controls.Add($script:btnRestore)
  $script:btnRestore.Add_Click({ Show-RestoreDialog })
  # "running" indicator: an animated marquee bar shown only while a compare/query is running
  $script:runLbl = New-Object System.Windows.Forms.Label; $script:runLbl.Text="Running..."; $script:runLbl.Location=New-Object System.Drawing.Point(935,208); $script:runLbl.Size=New-Object System.Drawing.Size(64,20); $script:runLbl.ForeColor=[System.Drawing.Color]::Firebrick; $script:runLbl.Font=New-Object System.Drawing.Font("Segoe UI",9,[System.Drawing.FontStyle]::Bold); $script:runLbl.Visible=$false; $script:f.Controls.Add($script:runLbl)
  $script:spinner = New-Object System.Windows.Forms.ProgressBar; $script:spinner.Style='Marquee'; $script:spinner.MarqueeAnimationSpeed=25; $script:spinner.Location=New-Object System.Drawing.Point(1001,205); $script:spinner.Size=New-Object System.Drawing.Size(149,24); $script:spinner.Visible=$false; $script:f.Controls.Add($script:spinner)

  # two side-by-side output panels
  $lblL = New-Object System.Windows.Forms.Label; $lblL.Text="DEV Environment"; $lblL.Location=New-Object System.Drawing.Point(10,236); $lblL.Size=New-Object System.Drawing.Size(565,22); $lblL.ForeColor=[System.Drawing.Color]::White; $lblL.BackColor=[System.Drawing.Color]::SteelBlue; $lblL.TextAlign='MiddleCenter'; $lblL.Font=New-Object System.Drawing.Font("Segoe UI",10,[System.Drawing.FontStyle]::Bold); $script:f.Controls.Add($lblL)
  $lblR = New-Object System.Windows.Forms.Label; $lblR.Text="UAT Environment"; $lblR.Location=New-Object System.Drawing.Point(590,236); $lblR.Size=New-Object System.Drawing.Size(565,22); $lblR.ForeColor=[System.Drawing.Color]::White; $lblR.BackColor=[System.Drawing.Color]::IndianRed; $lblR.TextAlign='MiddleCenter'; $lblR.Font=New-Object System.Drawing.Font("Segoe UI",10,[System.Drawing.FontStyle]::Bold); $script:f.Controls.Add($lblR)

  $script:outL = New-Object System.Windows.Forms.TextBox
  $script:outL.Multiline=$true; $script:outL.ScrollBars='Both'; $script:outL.WordWrap=$false; $script:outL.Font=New-Object System.Drawing.Font("Consolas",9)
  $script:outL.Location=New-Object System.Drawing.Point(10,258); $script:outL.Size=New-Object System.Drawing.Size(565,480); $script:outL.Anchor='Top,Bottom,Left'; $script:outL.BackColor=[System.Drawing.Color]::FromArgb(235,242,255); $script:f.Controls.Add($script:outL)

  $script:outR = New-Object System.Windows.Forms.TextBox
  $script:outR.Multiline=$true; $script:outR.ScrollBars='Both'; $script:outR.WordWrap=$false; $script:outR.Font=New-Object System.Drawing.Font("Consolas",9)
  $script:outR.Location=New-Object System.Drawing.Point(590,258); $script:outR.Size=New-Object System.Drawing.Size(565,480); $script:outR.Anchor='Top,Bottom,Right'; $script:outR.BackColor=[System.Drawing.Color]::FromArgb(255,238,238); $script:f.Controls.Add($script:outR)

  $script:status = New-Object System.Windows.Forms.Label; $script:status.Text="Ready. Click 'Connect / Load Schemas'."; $script:status.Location=New-Object System.Drawing.Point(10,748); $script:status.Size=New-Object System.Drawing.Size(1140,20); $script:status.Anchor='Bottom,Left,Right'; $script:f.Controls.Add($script:status)

  $btnTest.Add_Click({
    $s=Read-Conn $script:srcBoxes; $t=Read-Conn $script:tgtBoxes
    $rs= if(Test-Conn $s){"OK"}else{"FAIL"}; $rt= if(Test-Conn $t){"OK"}else{"FAIL"}
    if($rs -eq 'OK'){
      Load-Schemas
      $names = @($script:cmbSchema.Items | ForEach-Object { "$_" } | Where-Object { $_ -ne '(ALL schemas)' })
      $script:outL.Text = "SOURCE: $rs    TARGET: $rt`r`n`r`nSchemas available in database '$($s.Db)'  ($($names.Count)):`r`n" + (($names | ForEach-Object { "  - $_" }) -join "`r`n")
      $script:outR.Text = ""
    } else {
      $script:outL.Text="DATABASE NOT CONNECTED`r`n`r`nSOURCE: $rs    TARGET: $rt`r`n`r`n(No response within 60 seconds. The watchdog should restore the tunnel within ~15s - then click Connect again.)"
      $script:status.Text="Database not connected."
    }
  })
  # enable/disable the action buttons while a query runs; Cancel is only usable while running
  function script:Set-Running($running){
    $script:btnObj.Enabled   = -not $running
    $script:btnData.Enabled  = -not $running
    $script:btnTest.Enabled  = -not $running
    $script:btnDisc.Enabled  = -not $running
    $script:btnApplyMiss.Enabled = -not $running
    $script:btnBackup.Enabled  = -not $running
    $script:btnRestore.Enabled = -not $running
    $script:btnCancel.Enabled= $running
    $script:spinner.Visible  = $running
    $script:runLbl.Visible   = $running
    $script:spinner.MarqueeAnimationSpeed = if($running){25}else{0}
    $script:f.Cursor = if($running){'WaitCursor'}else{'Default'}
    $script:f.Refresh()
  }
  $btnObj.Add_Click({
    $sel = "$($script:cmbSchema.SelectedItem)"; if([string]::IsNullOrWhiteSpace($sel)){ $sel='(ALL schemas)' }
    $script:cancelReq=$false; Set-Running $true
    $script:status.Text="Comparing objects for $sel ...  (Cancel Query to stop)"; $script:f.Refresh()
    try {
      $res = Compare-Objects (Read-Conn $script:srcBoxes) (Read-Conn $script:tgtBoxes) $sel
      $script:outL.Text = $res.Left  -replace "`n","`r`n"
      $script:outR.Text = $res.Right -replace "`n","`r`n"
      $mc = @($script:missingObjs).Count
      $script:status.Text= if($script:cancelReq){"Object diff CANCELLED for $sel."}else{"Object diff complete for $sel.  $mc missing/changed object(s) - click 'Apply Missing...' to add them to the target."}
    } catch { $script:outL.Text="ERROR: $($_.Exception.Message)"; $script:status.Text="Error." }
    finally { Set-Running $false }
  })
  $btnData.Add_Click({
    $selT = "$($script:cmbTable.Text)".Trim()
    $script:cancelReq=$false; Set-Running $true
    $script:status.Text="Comparing data for $selT ...  (Cancel Query to stop)"; $script:f.Refresh()
    try {
      if($selT -eq '(ALL tables in schema)'){
        $tbls = @($script:cmbTable.Items | ForEach-Object { "$_" } | Where-Object { $_ -ne '(ALL tables in schema)' -and $_ -ne '' })
        $script:outL.Text = (Compare-DataAll (Read-Conn $script:srcBoxes) (Read-Conn $script:tgtBoxes) $tbls 5000) -replace "`n","`r`n"
      } else {
        $script:outL.Text = (Compare-Data (Read-Conn $script:srcBoxes) (Read-Conn $script:tgtBoxes) $selT 5000) -replace "`n","`r`n"
      }
      if([string]::IsNullOrWhiteSpace($script:outL.Text)){ $script:outL.Text = "-- No missing rows / no INSERTs needed." }
      $script:outR.Text = "-- DATA diff is one-sided: INSERTs to add the missing rows to TARGET are on the LEFT."
      $script:status.Text= if($script:cancelReq){"Data diff CANCELLED."}else{"Data diff complete."}
    } catch { $script:outL.Text="ERROR: $($_.Exception.Message)"; $script:status.Text="Error." }
    finally { Set-Running $false }
  })
  $script:btnCancel.Add_Click({
    $script:cancelReq=$true
    $script:status.Text="Cancelling - stopping after the current step ..."
    # kill only the psql/pg_dump child processes started by THIS app (not other tools)
    try {
      Get-CimInstance Win32_Process -Filter "ParentProcessId=$PID" -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -eq 'pg_dump.exe' -or $_.Name -eq 'psql.exe' } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    } catch {}
  })
  $script:btnDisc.Add_Click({
    $script:cancelReq=$true
    $script:cmbSchema.Items.Clear(); $script:cmbTable.Items.Clear()
    $script:lblSchCount.Text="(0 schemas)"; $script:lblTblCount.Text="(0 tables/views)"
    $script:outL.Text=""; $script:outR.Text=""
    $script:status.Text="Disconnected. Edit connection details and click 'Connect / Load Schemas' to reconnect."
  })
  $btnSave.Add_Click({
    $dlg=New-Object System.Windows.Forms.SaveFileDialog; $dlg.Filter="SQL files (*.sql)|*.sql|Text (*.txt)|*.txt"; $dlg.FileName="cluster_diff.sql"
    if($dlg.ShowDialog() -eq 'OK'){
      $content = "===== LEFT: DEV (source) =====`r`n" + $script:outL.Text + "`r`n`r`n===== RIGHT: TARGET (current/differences) =====`r`n" + $script:outR.Text
      Set-Content -Path $dlg.FileName -Value $content -Encoding UTF8; $script:status.Text="Saved to $($dlg.FileName)"
    }
  })

  $script:f.Add_Shown({ Load-Schemas })
  return $script:f
}

if($SelfTest){ $null = Build-Form; Write-Output "SELFTEST_OK"; return }

[System.Windows.Forms.Application]::EnableVisualStyles()
$form = Build-Form
[void]$form.ShowDialog()
