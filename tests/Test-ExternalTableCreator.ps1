# Offline tests: the create, replace, restore and skip steps with a made-up database.
# Nothing connects to Azure or to a database.
# Run:  pwsh -NoProfile -File ./tests/Test-ExternalTableCreator.ps1
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$path = Join-Path (Split-Path $PSScriptRoot -Parent) 'ExternalTableCreator.ps1'
$ast  = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
# Load the tool's functions without opening its window.
$ast.FindAll({param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst]},$false) | ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
foreach($a in $ast.EndBlock.Statements){ if($a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -match '^\$script:(Sql|UnsupportedTypes|WrapperMarker)'){ . ([scriptblock]::Create($a.Extent.Text)) } }
$script:pass = 0; $script:fail = 0
function Check($What, $Condition) {
    if ($Condition) { $script:pass++; Write-Output "PASS $What" } else { $script:fail++; Write-Output "FAIL $What" }
}
function Tbl([string[]]$cols,[object[]]$rows){ $dt=[System.Data.DataTable]::new(); foreach($c in $cols){[void]$dt.Columns.Add($c,[object])}; foreach($r in $rows){ [void]$dt.Rows.Add([object[]]$r) }; ,$dt }
$n=[DBNull]::Value
$colNames='COLUMN_NAME','DATA_TYPE','CHARACTER_MAXIMUM_LENGTH','NUMERIC_PRECISION','NUMERIC_SCALE','IS_NULLABLE','DATETIME_PRECISION','COLLATION_NAME'
function Write-Log($m,$l){ $script:log.Add($m) }
function Get-ErrorText($e){ "$e" }
function Invoke-SqlTable($Conn,$Sql,$Params){
  if($Sql -eq $script:SqlColumns){ if($Conn.Name -eq 'dest'){ return Tbl $colNames @(,@('a]b','nvarchar',-1,$n,$n,'NO',$n,'Latin1_General_BIN')) }
      if($Params['@object'] -like '*_ext'){ return Tbl $colNames @(,@('x','nvarchar',-1,$n,$n,'YES',$n,'C')) }
      if($script:srcXml){ return Tbl $colNames @(,@('x','xml',-1,$n,$n,'YES',$n,$n)) }
      return Tbl $colNames @(@('d','decimal',$n,18,4,'NO',$n,$n),@('s','nvarchar',50,$n,$n,'YES',$n,'C'),@('t','datetime2',$n,$n,$n,'NO',0,$n)) }
  if($Sql -eq $script:SqlDestObjectInfo){ if($script:destKind){ return Tbl 'type_desc','is_external' @(,@('USER_TABLE',$(if($script:destKind -eq 'ext'){1}else{0}))) }; return Tbl 'type_desc','is_external' @() }
  if($Sql -eq $script:SqlExistingExternalTable){ return Tbl 'remote_schema_name','remote_object_name','data_source_name','data_source_type' @(,@('dbo',"o'x",'ds]1',$script:dsType)) }
  if($Sql -eq $script:SqlObjectPermissions){ return Tbl 'state_desc','permission_name','grantee','column_name' @(@('GRANT','SELECT','u]1',$n),@('DENY','SELECT','u2','a]b'),@('REVOKE','SELECT','u3','c')) }
  if($Sql -eq $script:SqlSourceViewInfo){ return Tbl 'type_desc','is_ours' @() }
  throw "unexpected query $Sql" }
function Invoke-SqlNonQuery($Conn,$Sql){ $script:ran.Add("$($Conn.Name): $Sql"); if($script:failCreate -and $Sql -like 'CREATE EXTERNAL*' -and -not ($Sql -like "*o''x*")){ $Conn.State='Closed'; throw 'boom' } }
function Conn($name){ $c=[pscustomobject]@{Name=$name;State='Open'}; $c|Add-Member ScriptMethod Open {$this.State='Open'}; $c|Add-Member ScriptMethod Close {$this.State='Closed'}; $c }
function Go($kind,$ifx='drop',[switch]$dry){ $script:destKind=$kind; $script:ran=[System.Collections.Generic.List[string]]::new(); $script:log=[System.Collections.Generic.List[string]]::new(); $script:dest=Conn 'dest'
  Invoke-OneExternalTable -SrcConn (Conn 'src') -DestConn $script:dest -SrcSchema 'dbo' -SrcObject 'T*/x' -DestDb 'd' -DestSchema 'ex]t' -DestName 'T' -DataSource 'ds' -IfExists $ifx -DryRun ([bool]$dry) -SrcDb 's' }
$script:RunStats=@{Views=0;RemoteUser=''}; $script:srcXml=$false; $script:dsType='RDBMS'; $script:failCreate=$false
$r=Go $null; $sql=$ran[0]
Check 'a new external table has the right columns, types and names' ($r -eq 'created' -and $sql.Contains('CREATE EXTERNAL TABLE [ex]]t].[T]') -and $sql.Contains('[d] DECIMAL(18,4) NOT NULL') -and $sql.Contains('[s] NVARCHAR(50) NULL') -and $sql.Contains('[t] DATETIME2(0) NOT NULL') -and -not $sql.Contains('COLLATE') -and $sql.Contains("OBJECT_NAME = N'T*/x'"))
$r=Go 'ext'
Check 'an existing external table is dropped and recreated' ($ran[0] -eq 'dest: DROP EXTERNAL TABLE [ex]]t].[T];' -and $ran[1] -like 'dest: CREATE*')
Check 'permissions are put back, including column-level ones' ($ran -contains 'dest: GRANT SELECT ON [ex]]t].[T] TO [u]]1];' -and $ran -contains 'dest: DENY SELECT ON [ex]]t].[T] ([a]]b]) TO [u2];' -and $ran -contains 'dest: REVOKE SELECT ON [ex]]t].[T] ([c]) FROM [u3];')
$script:failCreate=$true; $threw=$false; try{Go 'ext'}catch{$threw=$true}
Check 'a failed create brings the old table back, even after a lost connection' ($threw -and $ran[2].Contains("OBJECT_NAME = N'o''x'") -and $ran[2].Contains('[a]]b] NVARCHAR(MAX) COLLATE Latin1_General_BIN NOT NULL') -and $ran[2].Contains('DATA_SOURCE = [ds]]1]') -and $ran.Count -eq 6 -and $dest.State -eq 'Open')
$script:failCreate=$false; $script:dsType='SHARD_MAP_MANAGER'; $msg=''; try{Go 'ext'}catch{$msg="$_"}
Check 'a table that could not be rebuilt is not dropped' ($msg -like 'Not dropped*' -and $ran.Count -eq 0); $script:dsType='RDBMS'
$script:srcXml=$true
Check 'skip changes nothing' ((Go 'ext' 'skip') -eq 'skipped' -and $ran.Count -eq 0)
$msg=''; try{Go 'table'}catch{$msg="$_"}
Check 'a normal table is never replaced' ($msg -like '*not an external table*' -and $ran.Count -eq 0)
$r=Go $null
Check 'xml columns go through a view in the source' ($ran[0] -like 'src: CREATE OR ALTER VIEW*' -and $ran[0].Contains('Source: [dbo].[T* /x] */') -and $ran[0].Contains('FROM [dbo].[T*/x];') -and $ran[1].Contains("OBJECT_NAME = N'T*/x_ext'"))
$r=Go 'ext' 'drop' -dry
Check 'a dry run changes nothing' ($r -eq 'dryrun' -and $ran.Count -eq 0)
"$script:pass passed, $script:fail failed"
exit [int]($script:fail -gt 0)
