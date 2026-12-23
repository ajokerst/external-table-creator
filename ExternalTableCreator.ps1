<#
.SYNOPSIS
  External Table Creator - a Windows GUI that creates Azure SQL Database elastic query external tables.

.DESCRIPTION
  Creates external tables (CREATE EXTERNAL TABLE ... WITH (DATA_SOURCE, SCHEMA_NAME, OBJECT_NAME))
  in a destination database, using the column list of tables or views in a source database.

  Workflow
    1. Connect: Entra ID (one Azure sign-in, token reused for every connection) or SQL login
    2. Destination: database, schema (type a new name to create it), external data source
    3. Source: database, schema, then tick the tables / views you want (filter box supported)
    4. Options: drop & recreate or skip existing, optional name prefix / suffix, dry run
    5. Execute

  Behaviour
    - The new definition is built before an existing external table is dropped. If CREATE then
      fails, the previous definition is re-created and object/column permissions are re-applied.
    - A destination object that is not an external table is never touched.
    - For column types external tables do not support (xml, json, text, ntext, geography, geometry,
      hierarchyid) a view [schema].[Object_ext] can be created in the SOURCE database that casts
      them to NVARCHAR(MAX). image has no automatic conversion and fails with a message.

  Requires Windows PowerShell 5.1 and the Az.Accounts + Az.Sql modules for Entra sign-in.
  SQL login mode works without the Az modules. See README.md.

.PARAMETER TenantId
  Optional Microsoft Entra tenant ID (or domain) to sign in to. Leave it out to use your default tenant.

.EXAMPLE
  .\ExternalTableCreator.ps1

.EXAMPLE
  .\ExternalTableCreator.ps1 -TenantId contoso.onmicrosoft.com
#>
param(
    [string]$TenantId = ''
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Data
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:TenantId    = $TenantId
$script:RunStats    = @{ Views = 0; RemoteUser = '' }
$script:AzAvailable = $false
$script:AzImportError = ''
try {
    Import-Module Az.Accounts -ErrorAction Stop
    Import-Module Az.Sql -ErrorAction Stop
    $script:AzAvailable = $true
}
catch {
    $script:AzImportError = $_.Exception.Message
}

$script:State = @{
    SignedIn       = $false
    Account        = ''
    Subscriptions  = @()
    ServerMap      = @{}          # FQDN -> Az server object
    DataSources    = @{}          # name -> @{ Type; Location; Database }
    Objects        = @()          # source objects: PSCustomObject @{ Name; Type }
    ShownNames     = New-Object System.Collections.Generic.List[string]
    Checked        = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    SuppressCheck  = $false
    LoadedServer   = ''
    LoadedSrcDb    = ''
    LoadedDestDb   = ''
    Cancel         = $false
    Busy           = $false
    SigningIn      = $false
    CloseAfterRun  = $false
}

# =====================================================================
# SQL text
# =====================================================================
$script:SqlListDatabases = @"
SELECT name
FROM sys.databases
WHERE state_desc = 'ONLINE' AND name <> 'master'
ORDER BY name;
"@

$script:SqlListDestSchemas = @"
SELECT s.name
FROM sys.schemas s
WHERE s.schema_id < 16384
  AND s.name NOT IN ('sys', 'INFORMATION_SCHEMA', 'guest')
ORDER BY s.name;
"@

$script:SqlListSourceSchemas = @"
SELECT DISTINCT s.name
FROM sys.schemas s
JOIN sys.objects o ON o.schema_id = s.schema_id
WHERE o.type IN ('U', 'V')
  AND o.is_ms_shipped = 0
ORDER BY s.name;
"@

# Only RDBMS sources are valid for this tool (SHARD_MAP_MANAGER needs DISTRIBUTION, BLOB_STORAGE is not elastic query).
$script:SqlListDataSources = @"
SELECT name, type_desc, location, database_name
FROM sys.external_data_sources
ORDER BY name;
"@

$script:SqlListDataSourcesFallback = @"
SELECT name, type_desc, location, CAST(NULL AS sysname) AS database_name
FROM sys.external_data_sources
ORDER BY name;
"@

# Tables (optionally views) in one schema. External tables in the source are excluded.
$script:SqlListObjects = @"
SELECT o.name,
       CASE o.type WHEN 'V' THEN 'VIEW' ELSE 'TABLE' END AS obj_type
FROM sys.objects o
JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE s.name = @schema
  AND o.is_ms_shipped = 0
  AND (o.type = 'U' OR (@incViews = N'1' AND o.type = 'V'))
  AND NOT EXISTS (SELECT 1 FROM sys.external_tables et WHERE et.object_id = o.object_id)
ORDER BY o.name;
"@

$script:SqlColumns = @"
SELECT COLUMN_NAME,
       DATA_TYPE,
       CHARACTER_MAXIMUM_LENGTH,
       NUMERIC_PRECISION,
       NUMERIC_SCALE,
       IS_NULLABLE,
       DATETIME_PRECISION,
       COLLATION_NAME
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_SCHEMA = @schema AND TABLE_NAME = @object
ORDER BY ORDINAL_POSITION;
"@

$script:SqlSchemaExists = "SELECT 1 FROM sys.schemas WHERE name = @schema;"

# Source object with the wrapper view name: does it exist, and did this tool create it?
$script:SqlSourceViewInfo = @"
SELECT o.type_desc,
       CASE WHEN OBJECT_DEFINITION(o.object_id) LIKE N'%Generated by ExternalTableCreator%' THEN 1 ELSE 0 END AS is_ours
FROM sys.objects o
JOIN sys.schemas s ON s.schema_id = o.schema_id
WHERE s.name = @schema AND o.name = @object;
"@

# Remote login the data source uses (for the permissions note on wrapper views)
$script:SqlDataSourceCredential = @"
SELECT c.credential_identity
FROM sys.external_data_sources ds
JOIN sys.database_scoped_credentials c ON c.credential_id = ds.credential_id
WHERE ds.name = @ds;
"@

# Types not supported in Azure SQL DB external table columns (Microsoft Learn, CREATE EXTERNAL TABLE)
# and how the wrapper view converts them. 'none' = no automatic conversion.
$script:UnsupportedTypes = @{
    'xml'         = 'convert'
    'json'        = 'convert'
    'text'        = 'convert'
    'ntext'       = 'convert'
    'geography'   = 'tostring'
    'geometry'    = 'tostring'
    'hierarchyid' = 'tostring'
    'image'       = 'none'
}
$script:WrapperMarker = 'Generated by ExternalTableCreator'

$script:SqlDestObjectInfo = @"
SELECT o.type_desc,
       CASE WHEN et.object_id IS NULL THEN 0 ELSE 1 END AS is_external
FROM sys.objects o
JOIN sys.schemas s ON s.schema_id = o.schema_id
LEFT JOIN sys.external_tables et ON et.object_id = o.object_id
WHERE s.name = @schema AND o.name = @object;
"@

$script:SqlObjectPermissions = @"
SELECT p.state_desc, p.permission_name, pr.name AS grantee, c.name AS column_name
FROM sys.database_permissions p
JOIN sys.database_principals pr ON pr.principal_id = p.grantee_principal_id
LEFT JOIN sys.columns c ON c.object_id = p.major_id AND c.column_id = p.minor_id
WHERE p.class = 1
  AND p.major_id = OBJECT_ID(QUOTENAME(@schema) + N'.' + QUOTENAME(@object))
ORDER BY p.minor_id, pr.name, p.permission_name;
"@

$script:SqlExistingExternalTable = @"
SELECT et.remote_schema_name,
       et.remote_object_name,
       ds.name AS data_source_name,
       ds.type_desc AS data_source_type
FROM sys.external_tables et
JOIN sys.schemas s ON s.schema_id = et.schema_id
JOIN sys.external_data_sources ds ON ds.data_source_id = et.data_source_id
WHERE s.name = @schema AND et.name = @object;
"@

# =====================================================================
# Pure helpers (no UI, no DB) - unit tested
# =====================================================================
function Get-QuotedIdentifier {
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { throw 'Identifier cannot be empty.' }
    return '[' + $Name.Replace(']', ']]') + ']'
}

function Get-QuotedNLiteral {
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Value)
    return "N'" + $Value.Replace("'", "''") + "'"
}

function ConvertFrom-DbNull {
    param($Value)
    if ($null -eq $Value -or $Value -is [System.DBNull]) { return $null }
    return $Value
}

function Format-SqlType {
    param(
        [Parameter(Mandatory = $true)][string]$DataType,
        $MaxLength,
        $Precision,
        $Scale,
        $DateTimePrecision
    )
    $MaxLength         = ConvertFrom-DbNull $MaxLength
    $Precision         = ConvertFrom-DbNull $Precision
    $Scale             = ConvertFrom-DbNull $Scale
    $DateTimePrecision = ConvertFrom-DbNull $DateTimePrecision

    $dt = $DataType.ToUpperInvariant()

    if (@('NVARCHAR', 'NCHAR', 'VARCHAR', 'CHAR', 'BINARY', 'VARBINARY') -contains $dt) {
        if ($null -eq $MaxLength) { return $dt }
        if ([int]$MaxLength -eq -1) { return "$dt(MAX)" }
        return ('{0}({1})' -f $dt, [int]$MaxLength)
    }
    if (@('DECIMAL', 'NUMERIC') -contains $dt) {
        if ($null -eq $Precision) { return $dt }
        $s = 0
        if ($null -ne $Scale) { $s = [int]$Scale }
        return ('{0}({1},{2})' -f $dt, [int]$Precision, $s)
    }
    if (@('DATETIME2', 'TIME', 'DATETIMEOFFSET') -contains $dt) {
        # INFORMATION_SCHEMA puts the fractional-seconds scale in DATETIME_PRECISION for these types.
        $p = $DateTimePrecision
        if ($null -eq $p) { $p = $Scale }
        if ($null -eq $p) { return $dt }
        return ('{0}({1})' -f $dt, [int]$p)
    }
    return $dt
}

function Format-ColumnLine {
    param(
        [Parameter(Mandatory = $true)][string]$ColumnName,
        [Parameter(Mandatory = $true)][string]$TypeText,
        [Parameter(Mandatory = $true)][string]$IsNullable
    )
    $nullText = 'NOT NULL'
    if ($IsNullable -eq 'YES') { $nullText = 'NULL' }
    return ('    {0} {1} {2}' -f (Get-QuotedIdentifier $ColumnName), $TypeText, $nullText)
}

function New-ExternalTableSql {
    param(
        [Parameter(Mandatory = $true)][string]$DestSchema,
        [Parameter(Mandatory = $true)][string]$DestName,
        [Parameter(Mandatory = $true)][string[]]$ColumnLines,
        [Parameter(Mandatory = $true)][string]$DataSource,
        [Parameter(Mandatory = $true)][string]$RemoteSchema,
        [Parameter(Mandatory = $true)][string]$RemoteObject
    )
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine(('CREATE EXTERNAL TABLE {0}.{1}' -f (Get-QuotedIdentifier $DestSchema), (Get-QuotedIdentifier $DestName)))
    [void]$sb.AppendLine('(')
    [void]$sb.AppendLine(($ColumnLines -join (",`r`n")))
    [void]$sb.AppendLine(')')
    [void]$sb.AppendLine('WITH (')
    [void]$sb.AppendLine(('    DATA_SOURCE = {0},' -f (Get-QuotedIdentifier $DataSource)))
    [void]$sb.AppendLine(('    SCHEMA_NAME = {0},' -f (Get-QuotedNLiteral $RemoteSchema)))
    [void]$sb.AppendLine(('    OBJECT_NAME = {0}' -f (Get-QuotedNLiteral $RemoteObject)))
    [void]$sb.Append(');')
    return $sb.ToString()
}

function Get-WrapperExpression {
    param([Parameter(Mandatory = $true)][string]$ColumnName, [string]$Handling)
    $q = Get-QuotedIdentifier $ColumnName
    switch ($Handling) {
        'convert'  { return ('CONVERT(NVARCHAR(MAX), {0}) AS {0}' -f $q) }
        'tostring' { return ('CONVERT(NVARCHAR(MAX), {0}.ToString()) AS {0}' -f $q) }
        default    { return $q }
    }
}

function New-WrapperViewSql {
    param(
        [Parameter(Mandatory = $true)][string]$Schema,
        [Parameter(Mandatory = $true)][string]$ViewName,
        [Parameter(Mandatory = $true)][string]$SourceObject,
        [Parameter(Mandatory = $true)][object[]]$Columns
    )
    $exprs = @($Columns | ForEach-Object { '    ' + (Get-WrapperExpression -ColumnName $_.Name -Handling $_.Handling) })
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine(('CREATE OR ALTER VIEW {0}.{1}' -f (Get-QuotedIdentifier $Schema), (Get-QuotedIdentifier $ViewName)))
    [void]$sb.AppendLine('AS')
    [void]$sb.AppendLine(('/* {0}. Wrapper for an elastic query external table.' -f $script:WrapperMarker))
    # A name containing */ or /* would end or nest the comment and break the statement.
    $sourceText = ('{0}.{1}' -f (Get-QuotedIdentifier $Schema), (Get-QuotedIdentifier $SourceObject)).Replace('*/', '* /').Replace('/*', '/ *')
    [void]$sb.AppendLine(('   Column types external tables do not support are cast to NVARCHAR(MAX). Source: {0} */' -f $sourceText))
    [void]$sb.AppendLine('SELECT')
    [void]$sb.AppendLine(($exprs -join (",`r`n")))
    [void]$sb.Append(('FROM {0}.{1};' -f (Get-QuotedIdentifier $Schema), (Get-QuotedIdentifier $SourceObject)))
    return $sb.ToString()
}

function ConvertTo-WrappedColumns {
    # Column list as the wrapper view will expose it (used for dry runs, before the view exists).
    param([Parameter(Mandatory = $true)][object[]]$Columns)
    $out = foreach ($c in $Columns) {
        if ([string]::IsNullOrEmpty($c.Handling)) { $c }
        else { [pscustomobject]@{ Name = $c.Name; DataType = 'nvarchar'; TypeText = 'NVARCHAR(MAX)'; IsNullable = 'YES'; Handling = '' } }
    }
    return , @($out)
}

function ConvertTo-ColumnLines {
    param([Parameter(Mandatory = $true)][object[]]$Columns, [switch]$KeepCollation)
    $lines = foreach ($c in $Columns) {
        $type = $c.TypeText
        if ($KeepCollation -and $c.Collation) { $type = "$type COLLATE $($c.Collation)" }
        Format-ColumnLine -ColumnName $c.Name -TypeText $type -IsNullable $c.IsNullable
    }
    return , [string[]]@($lines)
}

function Test-NameFilter {
    param([string]$Name, [string]$Filter)
    if ([string]::IsNullOrWhiteSpace($Filter)) { return $true }
    $f = $Filter.Trim()
    if ($f.Contains('*') -or $f.Contains('?')) { return ($Name -like $f) }
    return ($Name.IndexOf($f, [System.StringComparison]::OrdinalIgnoreCase) -ge 0)
}

function Get-ServerHost {
    # Normalizes 'tcp:srv.database.windows.net,1433' -> 'srv.database.windows.net'
    param([string]$Server)
    if ([string]::IsNullOrWhiteSpace($Server)) { return '' }
    $s = $Server.Trim()
    if ($s.StartsWith('tcp:', [System.StringComparison]::OrdinalIgnoreCase)) { $s = $s.Substring(4) }
    $comma = $s.IndexOf(',')
    if ($comma -ge 0) { $s = $s.Substring(0, $comma) }
    return $s.Trim()
}

function Get-ErrorText {
    param($ErrorRecord)
    $ex = $ErrorRecord
    if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ex = $ErrorRecord.Exception }
    $sqlEx = $ex
    while ($null -ne $sqlEx -and -not ($sqlEx -is [System.Data.SqlClient.SqlException])) { $sqlEx = $sqlEx.InnerException }
    if ($null -ne $sqlEx) { return $sqlEx.Message }
    $inner = $ex
    while ($null -ne $inner.InnerException) { $inner = $inner.InnerException }
    return $inner.Message
}

# =====================================================================
# Logging
# =====================================================================
$script:txtLog = $null
$script:LogColors = @{
    INFO  = [System.Drawing.Color]::Black
    OK    = [System.Drawing.Color]::ForestGreen
    WARN  = [System.Drawing.Color]::DarkOrange
    ERR   = [System.Drawing.Color]::Firebrick
    SQL   = [System.Drawing.Color]::RoyalBlue
    DEBUG = [System.Drawing.Color]::DimGray
}

function Write-Log {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$Message,
        [ValidateSet('INFO', 'OK', 'WARN', 'ERR', 'SQL', 'DEBUG')][string]$Level = 'INFO'
    )
    $ts = (Get-Date).ToString('HH:mm:ss')
    $box = $script:txtLog
    if ($null -eq $box) { Write-Host "[$ts] $Message"; return }
    $text = if ($Level -eq 'SQL') { $Message + "`r`n" } else { "[$ts] $Message`r`n" }
    $box.SelectionStart  = $box.TextLength
    $box.SelectionLength = 0
    $box.SelectionColor  = $script:LogColors[$Level]
    $box.AppendText($text)
    $box.SelectionColor  = $box.ForeColor
    $box.ScrollToCaret()
}

function Show-ErrorBox {
    param([string]$Text, [string]$Title = 'External Table Creator')
    [void][System.Windows.Forms.MessageBox]::Show($Text, $Title, 'OK', 'Error')
}

# =====================================================================
# Auth + connections
# =====================================================================
function Convert-SecureStringToPlainText {
    param([Parameter(Mandatory = $true)][System.Security.SecureString]$SecureString)
    $bstr = [IntPtr]::Zero
    try {
        $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($SecureString)
        return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
    }
    finally {
        if ($bstr -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
    }
}

function Get-SqlAccessToken {
    # Get-AzAccessToken caches and refreshes the token itself, so calling it per connection is cheap.
    $tokenObj = (Get-AzAccessToken -ResourceUrl 'https://database.windows.net/' -ErrorAction Stop).Token
    if ($tokenObj -is [System.Security.SecureString]) { $tokenObj = Convert-SecureStringToPlainText -SecureString $tokenObj }
    $plain = [string]$tokenObj
    if ([string]::IsNullOrWhiteSpace($plain)) { throw 'Azure returned an empty SQL access token.' }
    return $plain
}

function Get-AuthMode {
    if ($script:cboAuth.SelectedIndex -eq 1) { return 'SQL' }
    return 'Entra'
}

function Get-ServerText {
    return (Get-ServerHost $script:cboServer.Text)
}

function New-SqlConn {
    param([Parameter(Mandatory = $true)][string]$Database)
    $server = Get-ServerText
    if ([string]::IsNullOrWhiteSpace($server)) { throw 'Server is required.' }

    $raw = $script:cboServer.Text.Trim()
    $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
    if ($raw.Contains(',') -or $raw.Contains('\')) { $b['Data Source'] = $raw } else { $b['Data Source'] = "tcp:$server,1433" }
    $b['Initial Catalog']        = $Database
    $b['Encrypt']                = $true
    $b['TrustServerCertificate'] = $false
    $b['Connect Timeout']        = 60   # allows serverless auto-resume
    $b['Application Name']       = 'ExternalTableCreator'

    $mode = Get-AuthMode
    if ($mode -eq 'SQL') {
        $user = $script:txtUser.Text.Trim()
        $pass = $script:txtPwd.Text
        if ([string]::IsNullOrWhiteSpace($user) -or [string]::IsNullOrEmpty($pass)) { throw 'SQL login: username and password are required.' }
        $b['User ID']  = $user
        $b['Password'] = $pass
        $conn = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
    }
    else {
        if (-not $script:State.SignedIn) { throw 'Sign in to Azure first (step 1).' }
        $token = Get-SqlAccessToken
        $conn = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
        $conn.AccessToken = $token
    }
    try { $conn.Open() }
    catch { $conn.Dispose(); throw }
    return $conn
}

function Invoke-SqlTable {
    param(
        [Parameter(Mandatory = $true)]$Conn,
        [Parameter(Mandatory = $true)][string]$Sql,
        [hashtable]$Params = @{}
    )
    $cmd = $Conn.CreateCommand()
    $cmd.CommandText    = $Sql
    $cmd.CommandTimeout = 120
    foreach ($k in $Params.Keys) {
        $p = $cmd.Parameters.Add($k, [System.Data.SqlDbType]::NVarChar, 256)
        $p.Value = [string]$Params[$k]
    }
    $dt = New-Object System.Data.DataTable
    $rdr = $null
    try {
        $rdr = $cmd.ExecuteReader()
        $dt.Load($rdr)
    }
    finally {
        if ($null -ne $rdr) { $rdr.Dispose() }
        $cmd.Dispose()
    }
    return , $dt
}

function Invoke-SqlNonQuery {
    param(
        [Parameter(Mandatory = $true)]$Conn,
        [Parameter(Mandatory = $true)][string]$Sql
    )
    $cmd = $Conn.CreateCommand()
    $cmd.CommandText    = $Sql
    $cmd.CommandTimeout = 300
    try { [void]$cmd.ExecuteNonQuery() }
    finally { $cmd.Dispose() }
}

function Close-SqlConn {
    param($Conn)
    if ($null -ne $Conn) { try { $Conn.Dispose() } catch { } }
}

# =====================================================================
# Metadata helpers (DB)
# =====================================================================
function Get-SourceColumns {
    # Returns one object per column: Name, DataType (lower case), TypeText, IsNullable, Handling
    # Handling is '' for supported types, else the wrapper-view conversion from $script:UnsupportedTypes.
    param($Conn, [string]$Schema, [string]$Object)
    $dt = Invoke-SqlTable -Conn $Conn -Sql $script:SqlColumns -Params @{ '@schema' = $Schema; '@object' = $Object }
    $cols = New-Object System.Collections.Generic.List[object]
    foreach ($r in $dt.Rows) {
        $dataType = ([string]$r['DATA_TYPE']).ToLowerInvariant()
        $type = Format-SqlType -DataType $dataType -MaxLength $r['CHARACTER_MAXIMUM_LENGTH'] `
            -Precision $r['NUMERIC_PRECISION'] -Scale $r['NUMERIC_SCALE'] -DateTimePrecision $r['DATETIME_PRECISION']
        $handling = ''
        if ($script:UnsupportedTypes.ContainsKey($dataType)) { $handling = [string]$script:UnsupportedTypes[$dataType] }
        $cols.Add([pscustomobject]@{
                Name       = [string]$r['COLUMN_NAME']
                DataType   = $dataType
                TypeText   = $type
                IsNullable = [string]$r['IS_NULLABLE']
                Handling   = $handling
                Collation  = [string](ConvertFrom-DbNull $r['COLLATION_NAME'])
            })
    }
    if ($cols.Count -eq 0) {
        throw "No columns returned for [$Schema].[$Object]. It may not exist, or you may lack permission to see it."
    }
    return , $cols.ToArray()
}

function Get-SourceViewInfo {
    param($Conn, [string]$Schema, [string]$Object)
    $dt = Invoke-SqlTable -Conn $Conn -Sql $script:SqlSourceViewInfo -Params @{ '@schema' = $Schema; '@object' = $Object }
    if ($dt.Rows.Count -eq 0) { return $null }
    return [pscustomobject]@{
        TypeDesc = [string]$dt.Rows[0]['type_desc']
        IsOurs   = ([int]$dt.Rows[0]['is_ours'] -eq 1)
    }
}

function Test-SchemaExists {
    param($Conn, [string]$Schema)
    $dt = Invoke-SqlTable -Conn $Conn -Sql $script:SqlSchemaExists -Params @{ '@schema' = $Schema }
    return ($dt.Rows.Count -gt 0)
}

function Get-DestObjectInfo {
    param($Conn, [string]$Schema, [string]$Object)
    $dt = Invoke-SqlTable -Conn $Conn -Sql $script:SqlDestObjectInfo -Params @{ '@schema' = $Schema; '@object' = $Object }
    if ($dt.Rows.Count -eq 0) { return $null }
    return [pscustomobject]@{
        TypeDesc   = [string]$dt.Rows[0]['type_desc']
        IsExternal = ([int]$dt.Rows[0]['is_external'] -eq 1)
    }
}

function Get-ExistingExternalTableSql {
    # Rebuilds the current definition of an external table so it can be restored if a recreate fails.
    param($Conn, [string]$Schema, [string]$Object)
    $dt = Invoke-SqlTable -Conn $Conn -Sql $script:SqlExistingExternalTable -Params @{ '@schema' = $Schema; '@object' = $Object }
    if ($dt.Rows.Count -eq 0) { throw 'Existing external table metadata not found.' }
    $row = $dt.Rows[0]
    # Only RDBMS definitions can be rebuilt; anything else must not be dropped.
    $dsType = [string](ConvertFrom-DbNull $row['data_source_type'])
    if ($dsType -ne 'RDBMS') { throw "it uses a '$dsType' data source, which this tool cannot re-create" }
    $remoteSchema = ConvertFrom-DbNull $row['remote_schema_name']
    $remoteObject = ConvertFrom-DbNull $row['remote_object_name']
    if ($null -eq $remoteSchema) { $remoteSchema = $Schema }
    if ($null -eq $remoteObject) { $remoteObject = $Object }
    $cols = ConvertTo-ColumnLines -Columns (Get-SourceColumns -Conn $Conn -Schema $Schema -Object $Object) -KeepCollation
    return (New-ExternalTableSql -DestSchema $Schema -DestName $Object -ColumnLines $cols `
            -DataSource ([string]$row['data_source_name']) -RemoteSchema ([string]$remoteSchema) -RemoteObject ([string]$remoteObject))
}

function Get-ObjectPermissionSql {
    # Object-level GRANT/DENY statements, so they can be re-applied after DROP + CREATE.
    param($Conn, [string]$Schema, [string]$Object)
    $dt = Invoke-SqlTable -Conn $Conn -Sql $script:SqlObjectPermissions -Params @{ '@schema' = $Schema; '@object' = $Object }
    $target = '{0}.{1}' -f (Get-QuotedIdentifier $Schema), (Get-QuotedIdentifier $Object)
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($r in $dt.Rows) {
        $column = [string](ConvertFrom-DbNull $r['column_name'])
        $out.Add((Format-PermissionSql -StateDesc ([string]$r['state_desc']) -Permission ([string]$r['permission_name']) -Target $target -Grantee ([string]$r['grantee']) -Column $column))
    }
    return , $out.ToArray()
}

function Format-PermissionSql {
    param([string]$StateDesc, [string]$Permission, [string]$Target, [string]$Grantee, [string]$Column = '')
    $g = Get-QuotedIdentifier $Grantee
    if ($Column) { $Target = '{0} ({1})' -f $Target, (Get-QuotedIdentifier $Column) }
    switch ($StateDesc) {
        'REVOKE'                  { return ('REVOKE {0} ON {1} FROM {2};' -f $Permission, $Target, $g) }
        'GRANT_WITH_GRANT_OPTION' { return ('GRANT {0} ON {1} TO {2} WITH GRANT OPTION;' -f $Permission, $Target, $g) }
        'DENY'                    { return ('DENY {0} ON {1} TO {2};' -f $Permission, $Target, $g) }
        default                   { return ('GRANT {0} ON {1} TO {2};' -f $Permission, $Target, $g) }
    }
}

function Invoke-ReapplyPermissions {
    param($Conn, [string[]]$Statements, [bool]$DryRun)
    foreach ($p in @($Statements)) {
        Write-Log $p 'SQL'
        if ($DryRun) { continue }
        try { Invoke-SqlNonQuery -Conn $Conn -Sql $p }
        catch { Write-Log ("Could not re-apply permission: {0}" -f (Get-ErrorText $_)) 'ERR' }
    }
}

# =====================================================================
# UI construction helpers
# =====================================================================
function Add-Ctl {
    param($Parent, $Control, [int]$X, [int]$Y, [int]$W, [int]$H = 0)
    $Control.Location = New-Object System.Drawing.Point($X, $Y)
    if ($H -gt 0) { $Control.Size = New-Object System.Drawing.Size($W, $H) } else { $Control.Width = $W }
    [void]$Parent.Controls.Add($Control)
    return $Control
}

function New-Lbl {
    param([string]$Text)
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $Text
    $l.AutoSize = $false
    $l.Height = 23
    $l.TextAlign = [System.Drawing.ContentAlignment]::MiddleLeft
    return $l
}

function New-Cbo {
    param([bool]$Editable)
    $c = New-Object System.Windows.Forms.ComboBox
    if ($Editable) { $c.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDown }
    else { $c.DropDownStyle = [System.Windows.Forms.ComboBoxStyle]::DropDownList }
    $c.MaxDropDownItems = 25
    return $c
}

function New-Btn {
    param([string]$Text)
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $Text
    $b.Height = 27
    return $b
}

function Set-ComboItems {
    param($Combo, [string[]]$Items)
    $Combo.BeginUpdate()
    try {
        $Combo.Items.Clear()
        foreach ($i in $Items) { [void]$Combo.Items.Add($i) }
    }
    finally { $Combo.EndUpdate() }
}

function Select-ComboValue {
    # Selects an item case-insensitively. Returns $true if found.
    param($Combo, [string]$Value)
    for ($i = 0; $i -lt $Combo.Items.Count; $i++) {
        if ([string]::Equals([string]$Combo.Items[$i], $Value, [System.StringComparison]::OrdinalIgnoreCase)) {
            $Combo.SelectedIndex = $i
            return $true
        }
    }
    return $false
}

function Set-WaitCursor {
    param([bool]$On)
    # No DoEvents here: pumping messages mid-load let queued clicks run re-entrantly.
    if ($On) { $c = [System.Windows.Forms.Cursors]::WaitCursor } else { $c = [System.Windows.Forms.Cursors]::Default }
    $script:form.Cursor = $c
    [System.Windows.Forms.Cursor]::Current = $c
}

# =====================================================================
# Build form
# =====================================================================
$script:form = New-Object System.Windows.Forms.Form
$script:form.Text = 'External Table Creator (elastic query)'
$script:form.StartPosition = 'CenterScreen'
$script:form.Size = New-Object System.Drawing.Size(1125, 980)
$script:form.MinimumSize = New-Object System.Drawing.Size(1125, 800)
$script:form.Font = New-Object System.Drawing.Font('Segoe UI', 9)

# ---- 1. Connect ----
$grpConn = Add-Ctl $script:form (New-Object System.Windows.Forms.GroupBox) 10 8 1090 122
$grpConn.Text = '1. Connect'

[void](Add-Ctl $grpConn (New-Lbl 'Auth:') 12 22 80)
$script:cboAuth = Add-Ctl $grpConn (New-Cbo $false) 95 22 190
Set-ComboItems $script:cboAuth @('Entra ID (Azure sign-in)', 'SQL login')
$script:cboAuth.SelectedIndex = 0
$script:btnSignIn = Add-Ctl $grpConn (New-Btn 'Sign in') 295 20 100
$script:btnSwitch = Add-Ctl $grpConn (New-Btn 'Switch account') 400 20 115
$script:lblLogin  = Add-Ctl $grpConn (New-Lbl 'Not signed in') 525 22 555
$script:lblLogin.ForeColor = [System.Drawing.Color]::DimGray

[void](Add-Ctl $grpConn (New-Lbl 'Subscription:') 12 54 80)
$script:cboSub = Add-Ctl $grpConn (New-Cbo $false) 95 54 340
[void](Add-Ctl $grpConn (New-Lbl 'Server:') 450 54 50)
$script:cboServer = Add-Ctl $grpConn (New-Cbo $true) 505 54 400
$script:btnLoadDbs = Add-Ctl $grpConn (New-Btn 'Load databases') 915 52 160

$script:lblUser = Add-Ctl $grpConn (New-Lbl 'SQL user:') 12 86 80
$script:txtUser = Add-Ctl $grpConn (New-Object System.Windows.Forms.TextBox) 95 87 250
$script:lblPwd  = Add-Ctl $grpConn (New-Lbl 'Password:') 360 86 65
$script:txtPwd  = Add-Ctl $grpConn (New-Object System.Windows.Forms.TextBox) 430 87 250
$script:txtPwd.UseSystemPasswordChar = $true

# ---- 2. Destination ----
$grpDest = Add-Ctl $script:form (New-Object System.Windows.Forms.GroupBox) 10 136 540 212
$grpDest.Text = '2. Destination (where the external tables are created)'

[void](Add-Ctl $grpDest (New-Lbl 'Database:') 12 24 100)
$script:cboDestDb = Add-Ctl $grpDest (New-Cbo $true) 115 24 410
[void](Add-Ctl $grpDest (New-Lbl 'Schema:') 12 56 100)
$script:cboDestSchema = Add-Ctl $grpDest (New-Cbo $true) 115 56 410
$lblSchemaHint = Add-Ctl $grpDest (New-Lbl 'Pick one, or type a new name to create it.') 115 80 410
$lblSchemaHint.ForeColor = [System.Drawing.Color]::DimGray
[void](Add-Ctl $grpDest (New-Lbl 'Data source:') 12 108 100)
$script:cboDs = Add-Ctl $grpDest (New-Cbo $false) 115 108 410
$script:lblDsInfo = Add-Ctl $grpDest (New-Lbl '') 115 134 410 40
$script:lblDsInfo.ForeColor = [System.Drawing.Color]::DimGray
$script:chkCreateSchema = Add-Ctl $grpDest (New-Object System.Windows.Forms.CheckBox) 115 178 410
$script:chkCreateSchema.Text = 'Create destination schema if missing'
$script:chkCreateSchema.Checked = $true

# ---- 3. Source ----
$grpSrc = Add-Ctl $script:form (New-Object System.Windows.Forms.GroupBox) 560 136 540 480
$grpSrc.Text = '3. Source (tables / views the external tables point at)'

[void](Add-Ctl $grpSrc (New-Lbl 'Database:') 12 24 90)
$script:cboSrcDb = Add-Ctl $grpSrc (New-Cbo $true) 105 24 420
[void](Add-Ctl $grpSrc (New-Lbl 'Schema:') 12 56 90)
$script:cboSrcSchema = Add-Ctl $grpSrc (New-Cbo $false) 105 56 420
$script:chkViews = Add-Ctl $grpSrc (New-Object System.Windows.Forms.CheckBox) 105 86 120
$script:chkViews.Text = 'Include views'
[void](Add-Ctl $grpSrc (New-Lbl 'Filter:') 240 86 45)
$script:txtFilter = Add-Ctl $grpSrc (New-Object System.Windows.Forms.TextBox) 290 87 235
$script:clbObjects = Add-Ctl $grpSrc (New-Object System.Windows.Forms.CheckedListBox) 12 118 513 312
$script:clbObjects.CheckOnClick = $true
$script:clbObjects.IntegralHeight = $false
$script:btnCheckAll   = Add-Ctl $grpSrc (New-Btn 'Check all shown') 12 438 125
$script:btnUncheckAll = Add-Ctl $grpSrc (New-Btn 'Uncheck all') 142 438 100
$script:lblCount = Add-Ctl $grpSrc (New-Lbl '') 250 440 275

# ---- 4. Options ----
$grpOpt = Add-Ctl $script:form (New-Object System.Windows.Forms.GroupBox) 10 354 540 262
$grpOpt.Text = '4. Options and run'

$script:rbDrop = Add-Ctl $grpOpt (New-Object System.Windows.Forms.RadioButton) 15 22 510
$script:rbDrop.Text = 'If the external table exists: drop and recreate'
$script:rbDrop.Checked = $true
$script:rbSkip = Add-Ctl $grpOpt (New-Object System.Windows.Forms.RadioButton) 15 46 510
$script:rbSkip.Text = 'If the external table exists: skip it'

[void](Add-Ctl $grpOpt (New-Lbl 'Name prefix:') 15 80 80)
$script:txtPrefix = Add-Ctl $grpOpt (New-Object System.Windows.Forms.TextBox) 98 81 150
[void](Add-Ctl $grpOpt (New-Lbl 'Name suffix:') 265 80 80)
$script:txtSuffix = Add-Ctl $grpOpt (New-Object System.Windows.Forms.TextBox) 348 81 150
$script:lblPreview = Add-Ctl $grpOpt (New-Lbl '') 15 110 510
$script:lblPreview.ForeColor = [System.Drawing.Color]::DimGray

$script:chkDryRun = Add-Ctl $grpOpt (New-Object System.Windows.Forms.CheckBox) 15 140 510
$script:chkDryRun.Text = 'Dry run (log the SQL only, change nothing)'

$script:chkAutoWrap = Add-Ctl $grpOpt (New-Object System.Windows.Forms.CheckBox) 15 164 515
$script:chkAutoWrap.Text = 'Auto-create wrapper views in the source db for xml / text / geography... columns'
$script:chkAutoWrap.Checked = $true

$script:btnExecute = Add-Ctl $grpOpt (New-Btn 'Execute') 15 205 200 42
$script:btnExecute.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
$script:btnCancel = Add-Ctl $grpOpt (New-Btn 'Cancel') 225 205 120 42
$script:btnCancel.Enabled = $false
$script:btnClearLog = Add-Ctl $grpOpt (New-Btn 'Clear log') 405 205 120 42

# ---- Log ----
$grpLog = Add-Ctl $script:form (New-Object System.Windows.Forms.GroupBox) 10 622 1090 305
$grpLog.Text = 'Log'
$grpLog.Anchor = 'Top, Bottom, Left, Right'
$script:txtLog = New-Object System.Windows.Forms.RichTextBox
$script:txtLog.Dock = 'Fill'
$script:txtLog.ReadOnly = $true
$script:txtLog.BackColor = [System.Drawing.Color]::White
$script:txtLog.Font = New-Object System.Drawing.Font('Consolas', 9)
$script:txtLog.WordWrap = $false
[void]$grpLog.Controls.Add($script:txtLog)

$script:InputGroups = @($grpConn, $grpDest, $grpSrc)

# =====================================================================
# UI state
# =====================================================================
function Update-AuthControls {
    $isEntra = ((Get-AuthMode) -eq 'Entra')
    $canSignIn = $isEntra -and -not $script:State.SigningIn
    $script:cboAuth.Enabled   = -not $script:State.SigningIn
    $script:btnSignIn.Enabled = $canSignIn
    $script:btnSwitch.Enabled = $canSignIn
    $script:cboSub.Enabled    = $isEntra
    $script:txtUser.Enabled   = -not $isEntra
    $script:txtPwd.Enabled    = -not $isEntra
    $script:lblUser.Enabled   = -not $isEntra
    $script:lblPwd.Enabled    = -not $isEntra
}

function Set-LoginLabel {
    param([ValidateSet('None', 'Busy', 'Ok', 'Failed')][string]$Status, [string]$Account = '')
    switch ($Status) {
        'None'   { $script:lblLogin.Text = 'Not signed in'; $script:lblLogin.ForeColor = [System.Drawing.Color]::DimGray }
        'Busy'   { $script:lblLogin.Text = 'Waiting for Azure sign-in (check for a browser or account picker window)...'; $script:lblLogin.ForeColor = [System.Drawing.Color]::DarkOrange }
        'Ok'     { $script:lblLogin.Text = "Signed in as $Account"; $script:lblLogin.ForeColor = [System.Drawing.Color]::ForestGreen }
        'Failed' { $script:lblLogin.Text = 'Sign-in failed. See the log.'; $script:lblLogin.ForeColor = [System.Drawing.Color]::Firebrick }
    }
}

function Set-Busy {
    param([bool]$On)
    $script:State.Busy = $On
    foreach ($g in $script:InputGroups) { $g.Enabled = -not $On }
    foreach ($c in @($script:rbDrop, $script:rbSkip, $script:txtPrefix, $script:txtSuffix, $script:chkDryRun, $script:chkAutoWrap, $script:btnExecute, $script:btnClearLog)) { $c.Enabled = -not $On }
    $script:btnCancel.Enabled = $On
    Set-WaitCursor $On
}

function Update-CountLabel {
    $script:lblCount.Text = ('Shown {0} of {1}   |   Checked {2}' -f $script:State.ShownNames.Count, @($script:State.Objects).Count, $script:State.Checked.Count)
    Update-Preview
}

function Update-Preview {
    $schema = $script:cboDestSchema.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($schema)) { $schema = '<schema>' }
    $sample = 'TableName'
    foreach ($o in @($script:State.Objects)) { if ($script:State.Checked.Contains($o.Name)) { $sample = $o.Name; break } }
    $name = $script:txtPrefix.Text + $sample + $script:txtSuffix.Text
    $script:lblPreview.Text = "Destination name example: [$schema].[$name]"
}

function Update-ObjectList {
    $script:State.SuppressCheck = $true
    $clb = $script:clbObjects
    $clb.BeginUpdate()
    try {
        $clb.Items.Clear()
        $script:State.ShownNames.Clear()
        $f = $script:txtFilter.Text
        foreach ($o in @($script:State.Objects)) {
            if (-not (Test-NameFilter -Name $o.Name -Filter $f)) { continue }
            $label = $o.Name
            if ($o.Type -eq 'VIEW') { $label = "$($o.Name)   (view)" }
            $idx = $clb.Items.Add($label)
            $script:State.ShownNames.Add($o.Name)
            if ($script:State.Checked.Contains($o.Name)) { $clb.SetItemChecked($idx, $true) }
        }
    }
    finally {
        $clb.EndUpdate()
        $script:State.SuppressCheck = $false
    }
    Update-CountLabel
}

function Clear-SourceObjects {
    $script:State.Objects = @()
    $script:State.Checked.Clear()
    Update-ObjectList
}

function Reset-Databases {
    $script:State.LoadedSrcDb  = ''
    $script:State.LoadedDestDb = ''
    Set-ComboItems $script:cboSrcDb @()
    Set-ComboItems $script:cboDestDb @()
    $script:cboSrcDb.Text = ''
    $script:cboDestDb.Text = ''
    Set-ComboItems $script:cboSrcSchema @()
    Set-ComboItems $script:cboDestSchema @()
    $script:cboDestSchema.Text = ''
    Set-ComboItems $script:cboDs @()
    $script:State.DataSources = @{}
    $script:lblDsInfo.Text = ''
    Clear-SourceObjects
}

# =====================================================================
# Azure sign-in (runs Connect-AzAccount in a background runspace so the UI stays responsive)
# =====================================================================
function Complete-SignIn {
    param([string]$Account)
    $script:State.SignedIn = $true
    $script:State.Account  = $Account
    Set-LoginLabel -Status Ok -Account $Account
    Write-Log "Signed in to Azure as $Account" 'OK'
    Update-Subscriptions
}

function Start-AzureSignIn {
    param([switch]$Force)
    if (-not $script:AzAvailable) {
        Write-Log "Az.Accounts / Az.Sql could not be loaded: $($script:AzImportError)" 'ERR'
        Write-Log 'Install with: Install-Module Az.Accounts, Az.Sql -Scope CurrentUser   (or use SQL login)' 'WARN'
        Show-ErrorBox 'The Az.Accounts and Az.Sql modules are required for Entra sign-in. See the log.'
        return
    }

    if (-not $Force) {
        $ctx = Get-AzContext -ErrorAction SilentlyContinue
        if ($null -ne $ctx -and $null -ne $ctx.Account -and $null -ne $ctx.Tenant -and (-not $script:TenantId -or $ctx.Tenant.Id -eq $script:TenantId)) {
            try {
                Set-WaitCursor $true
                [void](Get-SqlAccessToken)
                Set-WaitCursor $false
                Write-Log 'Reusing the existing Azure session (use Switch account to change it).' 'DEBUG'
                Complete-SignIn -Account ([string]$ctx.Account.Id)
                return
            }
            catch {
                Set-WaitCursor $false
                Write-Log ("Existing Azure session could not get a SQL token ({0}). Starting a fresh sign-in." -f (Get-ErrorText $_)) 'WARN'
            }
        }
    }

    $script:State.SignedIn = $false
    $script:State.SigningIn = $true
    Set-LoginLabel -Status Busy
    Update-AuthControls
    Write-Log 'Starting Azure sign-in...' 'INFO'
    Write-Log 'If a browser opens, it may show a brief localhost page after sign-in. That is normal.' 'DEBUG'

    $syncHash = [hashtable]::Synchronized(@{ Done = $false; Success = $false; Error = $null; Account = $null })
    $runspace = [RunspaceFactory]::CreateRunspace($Host)
    $runspace.Open()
    $ps = [PowerShell]::Create()
    $ps.Runspace = $runspace
    [void]$ps.AddScript({
            param($SyncHash, $TenantId)
            try {
                Import-Module Az.Accounts -ErrorAction Stop
                $connect = @{ ErrorAction = 'Stop' }
                if ($TenantId) { $connect['TenantId'] = $TenantId }
                Connect-AzAccount @connect | Out-Null
                $ctx = Get-AzContext -ErrorAction Stop
                $SyncHash.Account = $ctx.Account.Id
                $SyncHash.Success = $true
            }
            catch {
                $SyncHash.Error   = $_.Exception.Message
                $SyncHash.Success = $false
            }
            finally {
                $SyncHash.Done = $true
            }
        })
    [void]$ps.AddParameter('SyncHash', $syncHash)
    [void]$ps.AddParameter('TenantId', $script:TenantId)
    $async = $ps.BeginInvoke()

    $script:LoginTimer = New-Object System.Windows.Forms.Timer
    $script:LoginTimer.Interval = 500
    $script:LoginTimer.Tag = @{ Sync = $syncHash; Async = $async; PS = $ps; Runspace = $runspace }
    $script:LoginTimer.Add_Tick({
            $td = $script:LoginTimer.Tag
            if (-not $td.Sync.Done) { return }
            $script:LoginTimer.Stop()
            try { [void]$td.PS.EndInvoke($td.Async) } catch { }
            try { $td.PS.Dispose(); $td.Runspace.Close(); $td.Runspace.Dispose() } catch { }
            $script:State.SigningIn = $false
            Update-AuthControls

            if ($td.Sync.Success) {
                $ctx = Get-AzContext -ErrorAction SilentlyContinue
                if ($null -eq $ctx -or $null -eq $ctx.Account) {
                    Set-LoginLabel -Status Failed
                    Write-Log 'Sign-in finished in the background, but this window cannot see the Azure context. Check that Az context autosave is enabled (Enable-AzContextAutosave -Scope CurrentUser).' 'ERR'
                    return
                }
                Complete-SignIn -Account ([string]$td.Sync.Account)
            }
            else {
                Set-LoginLabel -Status Failed
                Write-Log ("Azure sign-in failed: {0}" -f $td.Sync.Error) 'ERR'
            }
        })
    $script:LoginTimer.Start()
}

# =====================================================================
# Loaders
# =====================================================================
function Update-Subscriptions {
    try {
        Set-WaitCursor $true
        Write-Log 'Loading subscriptions...' 'DEBUG'
        $azArgs = @{ ErrorAction = 'Stop' }
        if ($script:TenantId) { $azArgs['TenantId'] = $script:TenantId }
        $subs = @(Get-AzSubscription @azArgs | Sort-Object -Property Name)
        $script:State.Subscriptions = $subs
        Set-ComboItems $script:cboSub @($subs | ForEach-Object { '{0}  ({1})' -f $_.Name, $_.Id })
        Write-Log ("Loaded {0} subscription(s)." -f $subs.Count) 'OK'
        if ($subs.Count -eq 0) { return }

        $pick = 0
        $ctx = Get-AzContext -ErrorAction SilentlyContinue
        if ($null -ne $ctx -and $null -ne $ctx.Subscription) {
            for ($i = 0; $i -lt $subs.Count; $i++) { if ($subs[$i].Id -eq $ctx.Subscription.Id) { $pick = $i; break } }
        }
        $script:cboSub.SelectedIndex = $pick
        Update-Servers
    }
    catch { Write-Log ("Could not load subscriptions: {0}" -f (Get-ErrorText $_)) 'ERR' }
    finally { Set-WaitCursor $false }
}

function Update-Servers {
    $idx = $script:cboSub.SelectedIndex
    if ($idx -lt 0) { return }
    $sub = @($script:State.Subscriptions)[$idx]
    try {
        Set-WaitCursor $true
        Write-Log ("Loading SQL servers in subscription {0}..." -f $sub.Name) 'DEBUG'
        $azArgs = @{ SubscriptionId = $sub.Id; ErrorAction = 'Stop' }
        if ($script:TenantId) { $azArgs['Tenant'] = $script:TenantId }
        Set-AzContext @azArgs | Out-Null
        $servers = @(Get-AzSqlServer -ErrorAction Stop | Sort-Object -Property ServerName)
        $script:State.ServerMap = @{}
        foreach ($s in $servers) { $script:State.ServerMap[[string]$s.FullyQualifiedDomainName] = $s }
        $typed = $script:cboServer.Text
        Set-ComboItems $script:cboServer @($servers | ForEach-Object { [string]$_.FullyQualifiedDomainName })
        $script:cboServer.Text = $typed
        Write-Log ("Loaded {0} server(s). Pick one, or type a server name." -f $servers.Count) 'OK'
        if ($servers.Count -eq 1) {
            $script:cboServer.SelectedIndex = 0
            Update-Databases
        }
    }
    catch { Write-Log ("Could not list servers (you can still type a server name): {0}" -f (Get-ErrorText $_)) 'WARN' }
    finally { Set-WaitCursor $false }
}

function Update-Databases {
    $server = Get-ServerText
    if ([string]::IsNullOrWhiteSpace($server)) { Show-ErrorBox 'Enter or pick a server first.'; return }
    if ((Get-AuthMode) -eq 'Entra' -and -not $script:State.SignedIn) { Show-ErrorBox 'Sign in to Azure first.'; return }
    Reset-Databases
    $script:State.LoadedServer = ''
    $dbs = @()
    try {
        Set-WaitCursor $true
        $azServer = $null
        if ((Get-AuthMode) -eq 'Entra') {
            foreach ($k in $script:State.ServerMap.Keys) {
                if ([string]::Equals($k, $server, [System.StringComparison]::OrdinalIgnoreCase)) { $azServer = $script:State.ServerMap[$k] }
            }
        }

        if ($null -ne $azServer) {
            try {
                Write-Log ("Listing databases on {0} (Azure)..." -f $server) 'DEBUG'
                $dbs = @(Get-AzSqlDatabase -ResourceGroupName $azServer.ResourceGroupName -ServerName $azServer.ServerName -ErrorAction Stop |
                        Where-Object { $_.DatabaseName -ne 'master' } | ForEach-Object { [string]$_.DatabaseName } | Sort-Object)
            }
            catch {
                Write-Log ("Azure listing failed, trying [master]: {0}" -f (Get-ErrorText $_)) 'WARN'
                $dbs = @()
            }
        }

        if ($dbs.Count -eq 0) {
            $conn = $null
            try {
                Write-Log ("Listing databases from [master] on {0}..." -f $server) 'DEBUG'
                $conn = New-SqlConn -Database 'master'
                $dt = Invoke-SqlTable -Conn $conn -Sql $script:SqlListDatabases
                $dbs = @($dt.Rows | ForEach-Object { [string]$_['name'] })
            }
            catch {
                Write-Log ("Could not list databases from [master]: {0}" -f (Get-ErrorText $_)) 'WARN'
                Write-Log 'You can still type the database names into the Database boxes.' 'WARN'
            }
            finally { Close-SqlConn $conn }
        }

        Set-ComboItems $script:cboSrcDb $dbs
        Set-ComboItems $script:cboDestDb $dbs
        $script:State.LoadedServer = $server
        if ($dbs.Count -gt 0) { Write-Log ("Loaded {0} database(s)." -f $dbs.Count) 'OK' }
    }
    finally { Set-WaitCursor $false }
}

function Update-DestMetadata {
    param([string]$Database)
    $Database = $Database.Trim()
    if ([string]::IsNullOrWhiteSpace($Database) -or $Database -eq $script:State.LoadedDestDb) { return }
    $script:State.LoadedDestDb = ''
    $typedSchema = $script:cboDestSchema.Text
    Set-ComboItems $script:cboDestSchema @()
    Set-ComboItems $script:cboDs @()
    $script:State.DataSources = @{}
    $script:lblDsInfo.Text = ''

    $conn = $null
    try {
        Set-WaitCursor $true
        Write-Log ("Loading schemas and external data sources from [{0}]..." -f $Database) 'DEBUG'
        $conn = New-SqlConn -Database $Database
        $schemas = @((Invoke-SqlTable -Conn $conn -Sql $script:SqlListDestSchemas).Rows | ForEach-Object { [string]$_['name'] })
        try { $dsTable = Invoke-SqlTable -Conn $conn -Sql $script:SqlListDataSources }
        catch { $dsTable = Invoke-SqlTable -Conn $conn -Sql $script:SqlListDataSourcesFallback }

        $dsNames = New-Object System.Collections.Generic.List[string]
        $otherDs = 0
        foreach ($r in $dsTable.Rows) {
            $n = [string]$r['name']
            if ([string](ConvertFrom-DbNull $r['type_desc']) -ne 'RDBMS') { $otherDs++; continue }
            $dsNames.Add($n)
            $script:State.DataSources[$n] = @{
                Type     = [string](ConvertFrom-DbNull $r['type_desc'])
                Location = [string](ConvertFrom-DbNull $r['location'])
                Database = [string](ConvertFrom-DbNull $r['database_name'])
            }
        }

        Set-ComboItems $script:cboDestSchema $schemas
        if (-not [string]::IsNullOrWhiteSpace($typedSchema)) { $script:cboDestSchema.Text = $typedSchema }
        elseif (-not (Select-ComboValue $script:cboDestSchema 'ext')) { $script:cboDestSchema.Text = '' }

        Set-ComboItems $script:cboDs $dsNames.ToArray()
        $script:State.LoadedDestDb = $Database
        Write-Log ("Loaded {0} schema(s) and {1} RDBMS external data source(s)." -f $schemas.Count, $dsNames.Count) 'OK'
        if ($otherDs -gt 0) { Write-Log ("{0} non-RDBMS data source(s) hidden (not usable for this tool)." -f $otherDs) 'DEBUG' }
        if ($dsNames.Count -eq 0) {
            Write-Log ("No RDBMS external data sources exist in [{0}]. Create one first (CREATE EXTERNAL DATA SOURCE ... TYPE = RDBMS)." -f $Database) 'WARN'
        }
        elseif ($dsNames.Count -eq 1) {
            $script:cboDs.SelectedIndex = 0
            Update-DataSourceInfo -Name $dsNames[0]
        }
    }
    catch {
        Write-Log ("Could not load destination metadata from [{0}]: {1}" -f $Database, (Get-ErrorText $_)) 'ERR'
    }
    finally {
        Close-SqlConn $conn
        Set-WaitCursor $false
        Update-Preview
    }
}

function Update-DataSourceInfo {
    param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name) -or -not $script:State.DataSources.ContainsKey($Name)) { $script:lblDsInfo.Text = ''; return }
    $d = $script:State.DataSources[$Name]
    $info = "Type: $($d.Type)   Location: $($d.Location)"
    if (-not [string]::IsNullOrWhiteSpace($d.Database)) { $info += "`r`nPoints at database: $($d.Database)" }
    $script:lblDsInfo.Text = $info

    $dsHost = Get-ServerHost $d.Location
    if (-not [string]::IsNullOrWhiteSpace($dsHost) -and -not [string]::Equals($dsHost, (Get-ServerText), [System.StringComparison]::OrdinalIgnoreCase)) {
        Write-Log ("Data source [{0}] points at server {1}, not the connected server {2}. Source columns are read from the connected server." -f $Name, $dsHost, (Get-ServerText)) 'WARN'
    }

    # The external table queries the data source's database, so that is the right place to read columns from.
    if (-not [string]::IsNullOrWhiteSpace($d.Database) -and -not [string]::Equals($d.Database, $script:cboSrcDb.Text.Trim(), [System.StringComparison]::OrdinalIgnoreCase)) {
        if (Select-ComboValue $script:cboSrcDb $d.Database) {
            Write-Log ("Source database set to [{0}] to match data source [{1}]." -f $d.Database, $Name) 'INFO'
            Update-SourceSchemas -Database $d.Database
        }
    }
}

function Update-SourceSchemas {
    param([string]$Database)
    $Database = $Database.Trim()
    if ([string]::IsNullOrWhiteSpace($Database) -or $Database -eq $script:State.LoadedSrcDb) { return }
    $script:State.LoadedSrcDb = ''
    Set-ComboItems $script:cboSrcSchema @()
    Clear-SourceObjects

    $conn = $null
    try {
        Set-WaitCursor $true
        Write-Log ("Loading source schemas from [{0}]..." -f $Database) 'DEBUG'
        $conn = New-SqlConn -Database $Database
        $schemas = @((Invoke-SqlTable -Conn $conn -Sql $script:SqlListSourceSchemas).Rows | ForEach-Object { [string]$_['name'] })
        Set-ComboItems $script:cboSrcSchema $schemas
        $script:State.LoadedSrcDb = $Database
        Write-Log ("Loaded {0} source schema(s) that contain tables or views." -f $schemas.Count) 'OK'
    }
    catch {
        Write-Log ("Could not load source schemas from [{0}]: {1}" -f $Database, (Get-ErrorText $_)) 'ERR'
        return
    }
    finally {
        Close-SqlConn $conn
        Set-WaitCursor $false
    }

    if ($script:cboSrcSchema.Items.Count -gt 0) {
        if (-not (Select-ComboValue $script:cboSrcSchema 'dbo')) { $script:cboSrcSchema.SelectedIndex = 0 }
        Update-SourceObjects
    }
}

function Update-SourceObjects {
    $db = $script:State.LoadedSrcDb
    $schema = [string]$script:cboSrcSchema.SelectedItem
    if ([string]::IsNullOrWhiteSpace($db) -or [string]::IsNullOrWhiteSpace($schema)) { Clear-SourceObjects; return }

    $conn = $null
    try {
        Set-WaitCursor $true
        $incViews = '0'
        if ($script:chkViews.Checked) { $incViews = '1' }
        $conn = New-SqlConn -Database $db
        $dt = Invoke-SqlTable -Conn $conn -Sql $script:SqlListObjects -Params @{ '@schema' = $schema; '@incViews' = $incViews }
        $objs = @($dt.Rows | ForEach-Object { [pscustomobject]@{ Name = [string]$_['name']; Type = [string]$_['obj_type'] } })
        $script:State.Objects = $objs

        # Keep ticks only for names that still exist
        $keep = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
        foreach ($o in $objs) { if ($script:State.Checked.Contains($o.Name)) { [void]$keep.Add($o.Name) } }
        $script:State.Checked.Clear()
        foreach ($n in $keep) { [void]$script:State.Checked.Add($n) }

        $views = @($objs | Where-Object { $_.Type -eq 'VIEW' }).Count
        Write-Log ("[{0}].[{1}]: {2} table(s), {3} view(s)." -f $db, $schema, ($objs.Count - $views), $views) 'OK'
    }
    catch {
        $script:State.Objects = @()
        Write-Log ("Could not load objects from [{0}].[{1}]: {2}" -f $db, $schema, (Get-ErrorText $_)) 'ERR'
    }
    finally {
        Close-SqlConn $conn
        Set-WaitCursor $false
        Update-ObjectList
    }
}

# =====================================================================
# Create one external table
# Returns 'created', 'skipped' or 'dryrun'. Throws on failure.
# =====================================================================
function Invoke-OneExternalTable {
    param(
        $SrcConn, $DestConn,
        [string]$SrcSchema, [string]$SrcObject,
        [string]$DestDb, [string]$DestSchema, [string]$DestName,
        [string]$DataSource, [string]$IfExists, [bool]$DryRun,
        [string]$SrcDb = '', [bool]$AutoWrap = $true
    )
    # 1. What is already there? Checked first so a skipped object changes nothing, not even a wrapper view.
    $existing = Get-DestObjectInfo -Conn $DestConn -Schema $DestSchema -Object $DestName
    if ($null -ne $existing) {
        if (-not $existing.IsExternal) {
            throw ("[{0}].[{1}] already exists as {2} (not an external table). Left unchanged. Use a prefix/suffix or another schema." -f $DestSchema, $DestName, $existing.TypeDesc)
        }
        if ($IfExists -eq 'skip') {
            Write-Log 'Already exists. Skipped.' 'WARN'
            return 'skipped'
        }
    }

    # 2. Build the new definition. Nothing is dropped if this fails.
    $srcCols = Get-SourceColumns -Conn $SrcConn -Schema $SrcSchema -Object $SrcObject
    $remoteObject = $SrcObject
    $createCols = $srcCols

    $bad = @($srcCols | Where-Object { -not [string]::IsNullOrEmpty($_.Handling) })
    if ($bad.Count -gt 0) {
        $badText = (@($bad | ForEach-Object { '{0} ({1})' -f $_.Name, $_.DataType }) -join ', ')
        $noConv = @($bad | Where-Object { $_.Handling -eq 'none' })
        if ($noConv.Count -gt 0) {
            throw ("Column type(s) not supported by external tables and with no automatic conversion: {0}. Create a view in the source that converts them, then point an external table at it." -f (@($noConv | ForEach-Object { '{0} ({1})' -f $_.Name, $_.DataType }) -join ', '))
        }
        if (-not $AutoWrap) {
            throw ("Column type(s) not supported by external tables: {0}. Tick 'Auto-create wrapper views' to handle them." -f $badText)
        }

        $viewName = $SrcObject + '_ext'
        if ($viewName.Length -gt 128) { throw ("Wrapper view name is longer than 128 characters: {0}" -f $viewName) }
        $vinfo = Get-SourceViewInfo -Conn $SrcConn -Schema $SrcSchema -Object $viewName
        if ($null -ne $vinfo) {
            if ($vinfo.TypeDesc -ne 'VIEW') {
                throw ("[{0}].[{1}] already exists in the source as {2}. Wrapper view not created." -f $SrcSchema, $viewName, $vinfo.TypeDesc)
            }
            if (-not $vinfo.IsOurs) {
                throw ("View [{0}].[{1}] already exists in the source and was not created by this tool. Left unchanged." -f $SrcSchema, $viewName)
            }
        }

        $viewSql = New-WrapperViewSql -Schema $SrcSchema -ViewName $viewName -SourceObject $SrcObject -Columns $srcCols
        Write-Log ("Unsupported column type(s): {0}. Using wrapper view [{1}].[{2}]." -f $badText, $SrcSchema, $viewName) 'INFO'
        Write-Log ("Run in SOURCE database [{0}]:" -f $SrcDb) 'INFO'
        Write-Log $viewSql 'SQL'
        if ($DryRun) {
            $createCols = ConvertTo-WrappedColumns -Columns $srcCols
        }
        else {
            Invoke-SqlNonQuery -Conn $SrcConn -Sql $viewSql
            $script:RunStats.Views++
            if ($null -eq $vinfo) { Write-Log 'Wrapper view created.' 'OK' } else { Write-Log 'Wrapper view updated.' 'OK' }
            # Read the view's real column metadata so the external table matches it exactly.
            $createCols = Get-SourceColumns -Conn $SrcConn -Schema $SrcSchema -Object $viewName
        }
        $remoteObject = $viewName
        if (-not [string]::IsNullOrWhiteSpace($script:RunStats.RemoteUser)) {
            Write-Log ("The data source logs in as '{0}'. That user needs SELECT on [{1}].[{2}] in [{3}] (a schema-level SELECT grant covers it)." -f $script:RunStats.RemoteUser, $SrcSchema, $viewName, $SrcDb) 'DEBUG'
        }
        Write-Log ("Run in DESTINATION database [{0}]:" -f $DestDb) 'INFO'
    }

    $cols = ConvertTo-ColumnLines -Columns $createCols
    $createSql = New-ExternalTableSql -DestSchema $DestSchema -DestName $DestName -ColumnLines $cols `
        -DataSource $DataSource -RemoteSchema $SrcSchema -RemoteObject $remoteObject

    # 3. Save the definition and permissions of an existing table, then drop it.
    $restoreSql = $null
    $permSql = @()
    if ($null -ne $existing) {
        try { $restoreSql = Get-ExistingExternalTableSql -Conn $DestConn -Schema $DestSchema -Object $DestName }
        catch {
            throw ("Not dropped: could not save the current definition for rollback ({0})." -f (Get-ErrorText $_))
        }
        $permSql = Get-ObjectPermissionSql -Conn $DestConn -Schema $DestSchema -Object $DestName   # string[]; do not wrap in @(), that nests it
        if ($permSql.Count -gt 0) { Write-Log ("{0} object permission(s) found. They will be re-applied after the recreate." -f $permSql.Count) 'INFO' }

        $dropSql = 'DROP EXTERNAL TABLE {0}.{1};' -f (Get-QuotedIdentifier $DestSchema), (Get-QuotedIdentifier $DestName)
        Write-Log $dropSql 'SQL'
        if (-not $DryRun) { Invoke-SqlNonQuery -Conn $DestConn -Sql $dropSql }
    }

    # 4. Create
    Write-Log $createSql 'SQL'
    if ($DryRun) {
        Invoke-ReapplyPermissions -Conn $DestConn -Statements $permSql -DryRun $true
        return 'dryrun'
    }

    try {
        Invoke-SqlNonQuery -Conn $DestConn -Sql $createSql
    }
    catch {
        $err = Get-ErrorText $_
        if ($null -ne $existing) {
            if ($null -ne $restoreSql) {
                try {
                    # A failed CREATE can leave the connection broken; reopen it for the restore.
                    if ($DestConn.State -ne 'Open') { $DestConn.Close(); $DestConn.Open() }
                    Invoke-SqlNonQuery -Conn $DestConn -Sql $restoreSql
                    Write-Log 'CREATE failed. The previous definition was restored.' 'WARN'
                    Invoke-ReapplyPermissions -Conn $DestConn -Statements $permSql -DryRun $false
                }
                catch {
                    Write-Log ("CREATE failed and the restore also failed: {0}" -f (Get-ErrorText $_)) 'ERR'
                    Write-Log ("Previous definition. Run it manually in database [{0}]:" -f $DestDb) 'ERR'
                    Write-Log $restoreSql 'SQL'
                }
            }
            else {
                Write-Log 'CREATE failed after the DROP, and no saved definition was available to restore.' 'ERR'
            }
        }
        throw $err
    }
    Write-Log 'Created.' 'OK'
    Invoke-ReapplyPermissions -Conn $DestConn -Statements $permSql -DryRun $false
    return 'created'
}

# =====================================================================
# Execute
# =====================================================================
function Invoke-Execute {
    $srcDb      = $script:cboSrcDb.Text.Trim()
    $destDb     = $script:cboDestDb.Text.Trim()
    $srcSchema  = [string]$script:cboSrcSchema.SelectedItem
    $destSchema = $script:cboDestSchema.Text.Trim()
    $ds         = [string]$script:cboDs.SelectedItem
    $prefix     = $script:txtPrefix.Text.Trim()
    $suffix     = $script:txtSuffix.Text.Trim()
    $dryRun     = $script:chkDryRun.Checked
    $ifExists   = 'drop'
    if ($script:rbSkip.Checked) { $ifExists = 'skip' }

    if ([string]::IsNullOrWhiteSpace($destDb))     { Show-ErrorBox 'Pick a destination database.'; return }
    if ([string]::IsNullOrWhiteSpace($destSchema)) { Show-ErrorBox 'Pick or type a destination schema.'; return }
    if ([string]::IsNullOrWhiteSpace($ds))         { Show-ErrorBox 'Pick an external data source.'; return }
    if ([string]::IsNullOrWhiteSpace($srcDb))      { Show-ErrorBox 'Pick a source database.'; return }
    if ([string]::IsNullOrWhiteSpace($srcSchema))  { Show-ErrorBox 'Pick a source schema.'; return }
    if ($srcDb -ne $script:State.LoadedSrcDb)      { Show-ErrorBox 'The source database box changed but its objects are not loaded. Press Tab or pick it from the list.'; return }
    if (-not [string]::Equals((Get-ServerText), $script:State.LoadedServer, [System.StringComparison]::OrdinalIgnoreCase)) {
        Show-ErrorBox 'The Server box changed since databases were loaded. Press Enter in the Server box or click Load databases.'; return
    }
    if ($destDb -ne $script:State.LoadedDestDb)    { Show-ErrorBox 'The destination database box changed but its metadata is not loaded. Press Tab or pick it from the list.'; return }

    $targets = @($script:State.Objects | Where-Object { $script:State.Checked.Contains($_.Name) })
    if ($targets.Count -eq 0) { Show-ErrorBox 'Tick at least one table or view in step 3.'; return }

    foreach ($t in $targets) {
        $n = $prefix + $t.Name + $suffix
        if ($n.Length -gt 128) { Show-ErrorBox ("Destination name is longer than 128 characters:`r`n{0}" -f $n); return }
    }

    # The external table reads from the data source's database. Warn if the columns come from somewhere else.
    $dsInfo = $script:State.DataSources[$ds]
    if ($null -ne $dsInfo -and -not [string]::IsNullOrWhiteSpace($dsInfo.Database) -and
        -not [string]::Equals($dsInfo.Database, $srcDb, [System.StringComparison]::OrdinalIgnoreCase)) {
        $msg = "Data source [$ds] points at database [$($dsInfo.Database)], but the source database is [$srcDb].`r`n`r`n" +
        "Columns will be read from [$srcDb], while the external tables will query [$($dsInfo.Database)]. Continue?"
        $ans = [System.Windows.Forms.MessageBox]::Show($msg, 'Source / data source mismatch', 'YesNo', 'Warning')
        if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    }

    if (-not $dryRun) {
        $existsText = 'Existing external tables with the same name will be skipped.'
        if ($ifExists -eq 'drop') { $existsText = 'Existing external tables with the same name will be DROPPED and recreated.' }
        $names = @($targets | Select-Object -First 15 | ForEach-Object { '  ' + $_.Name })
        if ($targets.Count -gt 15) { $names += ('  ... and {0} more' -f ($targets.Count - 15)) }
        if ($script:chkAutoWrap.Checked) { $existsText += "`r`nWrapper views may be created or updated in SOURCE db [$srcDb] for unsupported column types." }
        $msg = "Server: {0}`r`nCreate {1} external table(s) in [{2}].[{3}] using data source [{4}]?`r`n`r`n{5}`r`n`r`n{6}" -f (Get-ServerText), $targets.Count, $destDb, $destSchema, $ds, $existsText, ($names -join "`r`n")
        $ans = [System.Windows.Forms.MessageBox]::Show($msg, 'Confirm', 'YesNo', 'Question')
        if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    }

    $script:txtLog.Clear()
    $script:State.Cancel = $false
    Set-Busy $true

    $created = 0; $skipped = 0; $failed = 0; $dry = 0; $cancelled = $false
    $script:RunStats = @{ Views = 0; RemoteUser = '' }
    $autoWrap = $script:chkAutoWrap.Checked
    $failures = New-Object System.Collections.Generic.List[string]
    $srcConn = $null; $destConn = $null
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        Write-Log ("Server: {0}   Auth: {1}" -f (Get-ServerText), (Get-AuthMode)) 'DEBUG'
        Write-Log ("Source: [{0}].[{1}]   Destination: [{2}].[{3}]   Data source: [{4}]" -f $srcDb, $srcSchema, $destDb, $destSchema, $ds) 'DEBUG'
        Write-Log ("Objects: {0}   If exists: {1}   Prefix: '{2}'   Suffix: '{3}'" -f $targets.Count, $ifExists, $prefix, $suffix) 'DEBUG'
        if ($dryRun) { Write-Log 'DRY RUN: nothing will be changed. SQL below would run in the destination database.' 'WARN' }
        Write-Log ("External table DDL runs in destination database [{0}]. Wrapper views (if any) run in source database [{1}]." -f $destDb, $srcDb) 'INFO'

        $srcConn  = New-SqlConn -Database $srcDb
        $destConn = New-SqlConn -Database $destDb

        try {
            $cred = Invoke-SqlTable -Conn $destConn -Sql $script:SqlDataSourceCredential -Params @{ '@ds' = $ds }
            if ($cred.Rows.Count -gt 0) { $script:RunStats.RemoteUser = [string](ConvertFrom-DbNull $cred.Rows[0]['credential_identity']) }
        }
        catch { Write-Log ("Could not read the data source credential (informational only): {0}" -f (Get-ErrorText $_)) 'DEBUG' }

        if (-not (Test-SchemaExists -Conn $destConn -Schema $destSchema)) {
            if (-not $script:chkCreateSchema.Checked) {
                throw ("Destination schema [{0}] does not exist in [{1}]. Tick 'Create destination schema if missing' or pick an existing schema." -f $destSchema, $destDb)
            }
            $schemaSql = 'CREATE SCHEMA {0};' -f (Get-QuotedIdentifier $destSchema)
            Write-Log ("Schema [{0}] does not exist." -f $destSchema) 'INFO'
            Write-Log $schemaSql 'SQL'
            if ($dryRun) { Write-Log 'Dry run: schema not created.' 'WARN' }
            else {
                Invoke-SqlNonQuery -Conn $destConn -Sql $schemaSql
                Write-Log ("Schema [{0}] created." -f $destSchema) 'OK'
            }
        }

        $i = 0
        foreach ($t in $targets) {
            [System.Windows.Forms.Application]::DoEvents()
            if ($script:State.Cancel) { $cancelled = $true; Write-Log 'Cancelled. Remaining objects were not processed.' 'WARN'; break }
            $i++
            $destName = $prefix + $t.Name + $suffix
            Write-Log ("[{0}/{1}] {2} [{3}].[{4}]  ->  [{5}].[{6}]" -f $i, $targets.Count, $t.Type.ToLower(), $srcSchema, $t.Name, $destSchema, $destName) 'INFO'
            try {
                $r = Invoke-OneExternalTable -SrcConn $srcConn -DestConn $destConn -SrcSchema $srcSchema -SrcObject $t.Name `
                    -DestDb $destDb -DestSchema $destSchema -DestName $destName -DataSource $ds -IfExists $ifExists -DryRun $dryRun `
                    -SrcDb $srcDb -AutoWrap $autoWrap
                switch ($r) {
                    'created' { $created++ }
                    'skipped' { $skipped++ }
                    'dryrun'  { $dry++ }
                }
            }
            catch {
                $failed++
                $e = Get-ErrorText $_
                $failures.Add(("{0}: {1}" -f $t.Name, $e))
                Write-Log ("Failed: {0}" -f $e) 'ERR'
            }
        }
    }
    catch {
        $failed++
        Write-Log ("Stopped: {0}" -f (Get-ErrorText $_)) 'ERR'
    }
    finally {
        Close-SqlConn $srcConn
        Close-SqlConn $destConn
        Set-Busy $false
    }

    Write-Log ('=' * 70) 'DEBUG'
    if ($dryRun) { Write-Log ("Dry run summary: would create {0}, skipped {1}, failed {2}  ({3:N1}s)" -f $dry, $skipped, $failed, $sw.Elapsed.TotalSeconds) 'INFO' }
    else { Write-Log ("Summary: created {0}, skipped {1}, failed {2}, wrapper views created/updated {3}  ({4:N1}s)" -f $created, $skipped, $failed, $script:RunStats.Views, $sw.Elapsed.TotalSeconds) 'INFO' }
    if ($failures.Count -gt 0) {
        Write-Log 'Failures:' 'ERR'
        foreach ($f in $failures) { Write-Log ("  - {0}" -f $f) 'ERR' }
    }
    if ($cancelled) { Write-Log 'Stopped early (cancelled).' 'WARN' }
    elseif ($failed -eq 0) { Write-Log 'Finished with no errors.' 'OK' }
    else { Write-Log 'Finished with errors.' 'WARN' }
    if ($script:State.CloseAfterRun) { $script:form.Close() }
}

# =====================================================================
# Events
# =====================================================================
$script:cboAuth.Add_SelectionChangeCommitted({
        Update-AuthControls
        $script:State.SignedIn = $false
        if ((Get-AuthMode) -eq 'SQL') {
            Set-LoginLabel -Status None
            $script:lblLogin.Text = 'SQL login: enter server, user, password, then Load databases'
        }
        else { Set-LoginLabel -Status None }
        Reset-Databases
    })

$script:btnSignIn.Add_Click({ Start-AzureSignIn })
$script:btnSwitch.Add_Click({ Start-AzureSignIn -Force })

$script:cboSub.Add_SelectionChangeCommitted({ Update-Servers })

$script:cboServer.Add_SelectionChangeCommitted({
        param($s, $e)
        $script:cboServer.Text = [string]$s.SelectedItem
        Update-Databases
    })
$script:cboServer.Add_KeyDown({
        param($s, $e)
        if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) { $e.SuppressKeyPress = $true; Update-Databases }
    })
$script:btnLoadDbs.Add_Click({ Update-Databases })

# Editable DB boxes: load on list pick, on Enter, or when leaving the box after typing.
$script:cboDestDb.Add_SelectionChangeCommitted({ param($s, $e) Update-DestMetadata -Database ([string]$s.SelectedItem) })
$script:cboDestDb.Add_Leave({ param($s, $e) Update-DestMetadata -Database $s.Text })
$script:cboDestDb.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) { $e.SuppressKeyPress = $true; Update-DestMetadata -Database $s.Text } })

$script:cboSrcDb.Add_SelectionChangeCommitted({ param($s, $e) Update-SourceSchemas -Database ([string]$s.SelectedItem) })
$script:cboSrcDb.Add_Leave({ param($s, $e) Update-SourceSchemas -Database $s.Text })
$script:cboSrcDb.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq [System.Windows.Forms.Keys]::Enter) { $e.SuppressKeyPress = $true; Update-SourceSchemas -Database $s.Text } })

$script:cboDs.Add_SelectionChangeCommitted({ param($s, $e) Update-DataSourceInfo -Name ([string]$s.SelectedItem) })
$script:cboDestSchema.Add_TextChanged({ Update-Preview })

$script:cboSrcSchema.Add_SelectionChangeCommitted({
        $script:State.Checked.Clear()
        # SelectedItem is already updated when this event fires
        Update-SourceObjects
    })
$script:chkViews.Add_CheckedChanged({ Update-SourceObjects })
$script:txtFilter.Add_TextChanged({ Update-ObjectList })

$script:clbObjects.Add_ItemCheck({
        param($s, $e)
        if ($script:State.SuppressCheck) { return }
        if ($e.Index -lt 0 -or $e.Index -ge $script:State.ShownNames.Count) { return }
        $name = $script:State.ShownNames[$e.Index]
        if ($e.NewValue -eq [System.Windows.Forms.CheckState]::Checked) { [void]$script:State.Checked.Add($name) }
        else { [void]$script:State.Checked.Remove($name) }
        Update-CountLabel
    })

$script:btnCheckAll.Add_Click({
        foreach ($n in $script:State.ShownNames) { [void]$script:State.Checked.Add($n) }
        Update-ObjectList
    })
$script:btnUncheckAll.Add_Click({
        $script:State.Checked.Clear()
        Update-ObjectList
    })

$script:txtPrefix.Add_TextChanged({ Update-Preview })
$script:txtSuffix.Add_TextChanged({ Update-Preview })

$script:btnExecute.Add_Click({ Invoke-Execute })
$script:btnCancel.Add_Click({
        $script:State.Cancel = $true
        Write-Log 'Cancel requested. Stopping after the current object...' 'WARN'
    })
$script:btnClearLog.Add_Click({ $script:txtLog.Clear() })

$script:form.Add_FormClosing({
        param($s, $e)
        if ($script:State.Busy) {
            $e.Cancel = $true
            $ans = [System.Windows.Forms.MessageBox]::Show('A run is in progress. Stop after the current object and close?', 'Confirm', 'YesNo', 'Warning')
            if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) {
                $script:State.Cancel = $true
                $script:State.CloseAfterRun = $true
                Write-Log 'Closing after the current object...' 'WARN'
            }
            return
        }
        if ($null -ne (Get-Variable -Name LoginTimer -Scope Script -ErrorAction SilentlyContinue)) {
            try { $script:LoginTimer.Stop() } catch { }
        }
    })

# =====================================================================
# Start
# =====================================================================
Update-AuthControls
Update-CountLabel
Write-Log 'Step 1: Sign in (or switch Auth to SQL login), pick a server, then Load databases.' 'INFO'
if (-not $script:AzAvailable) {
    Write-Log ("Az modules not available, Entra sign-in is disabled: {0}" -f $script:AzImportError) 'WARN'
    Write-Log 'Install with: Install-Module Az.Accounts, Az.Sql -Scope CurrentUser' 'WARN'
    $script:cboAuth.SelectedIndex = 1
    Update-AuthControls
    $script:lblLogin.Text = 'SQL login: enter server, user, password, then Load databases'
}

[void]$script:form.ShowDialog()
$script:form.Dispose()
