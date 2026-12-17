# $db = New-Connection $filePath
# try { $table = $db.ExecuteQuery('SELECT * FROM ImportQueue WHERE RunId = ?', @($runId)) }
# finally { $db.Dispose() }

Set-StrictMode -Version Latest

class Database : System.IDisposable {
    [System.Data.OleDb.OleDbConnection]$Connection
    [int]$TimeoutSec = 60
    hidden [System.Data.OleDb.OleDbTransaction]$Transaction

    Database([System.Data.OleDb.OleDbConnection]$conn) {
        $this.Connection = $conn
    }

    # 既存の Access 関数に渡すときは元の接続を使用する。
    static [System.Data.OleDb.OleDbConnection] op_Implicit([Database]$db) {
        return $db.Connection
    }

    hidden [System.Data.OleDb.OleDbTransaction] CurrentTransaction() {
        if ($this.Transaction -and !$this.Transaction.Connection) {
            $this.ClearTransaction()
        }
        return $this.Transaction
    }

    # パラメータは SQL の ? と同じ順番で渡す。
    [System.Data.DataTable] ExecuteQuery([string]$sql) {
        return $this.ExecuteQuery($sql, @())
    }

    [System.Data.DataTable] ExecuteQuery([string]$sql, [object[]]$parameters) {
        return $this.ExecuteQuery($sql, $parameters, $this.CurrentTransaction())
    }

    [System.Data.DataTable] ExecuteQuery([string]$sql, [object[]]$parameters, [System.Data.OleDb.OleDbTransaction]$tx) {
        return $this.ExecuteQuery($sql, $parameters, $tx, $this.TimeoutSec)
    }

    [System.Data.DataTable] ExecuteQuery([string]$sql, [object[]]$parameters, [System.Data.OleDb.OleDbTransaction]$tx, [int]$seconds) {
        $result = Invoke-AccessQuery -Connection $this.Connection -Sql $sql `
            -Parameters $parameters -Transaction $tx -TimeoutSec $seconds
        return $result
    }

    [int] ExecuteNonQuery([string]$sql) {
        return $this.ExecuteNonQuery($sql, @())
    }

    [int] ExecuteNonQuery([string]$sql, [object[]]$parameters) {
        return $this.ExecuteNonQuery($sql, $parameters, $this.CurrentTransaction())
    }

    [int] ExecuteNonQuery([string]$sql, [object[]]$parameters, [System.Data.OleDb.OleDbTransaction]$tx) {
        return $this.ExecuteNonQuery($sql, $parameters, $tx, $this.TimeoutSec)
    }

    [int] ExecuteNonQuery([string]$sql, [object[]]$parameters, [System.Data.OleDb.OleDbTransaction]$tx, [int]$seconds) {
        $result = Invoke-AccessNonQuery -Connection $this.Connection -Sql $sql `
            -Parameters $parameters -Transaction $tx -TimeoutSec $seconds
        return $result
    }

    [int] BulkInsert([string]$sql, [System.Data.DataTable]$rows) {
        return (Invoke-AccessBulkInsert -Connection $this.Connection -Sql $sql -Rows $rows -Transaction ($this.CurrentTransaction()))
    }

    [System.Data.OleDb.OleDbTransaction] BeginTransaction() {
        $this.Transaction = $this.Connection.BeginTransaction()
        return $this.Transaction
    }

    [void] Commit() {
        if (!$this.Transaction) { throw 'トランザクションが開始されていません。' }
        $this.Transaction.Commit()
        $this.ClearTransaction()
    }

    [void] Rollback() {
        if ($this.Transaction) {
            try { $this.Transaction.Rollback() }
            finally { $this.ClearTransaction() }
        }
    }

    hidden [void] ClearTransaction() {
        if ($this.Transaction) {
            $this.Transaction.Dispose()
            $this.Transaction = $null
        }
    }

    [void] Close() { $this.Dispose() }

    [void] Dispose() {
        try { $this.ClearTransaction() }
        finally { $this.Connection.Dispose() }
    }
}

function New-Connection {
    [CmdletBinding()]
    [OutputType([Database])]
    param(
        [Parameter(Mandatory, Position=0)][Alias('DbPath')][string]$FilePath,
        [SecureString]$Password,
        [int]$TimeoutSec = 30
    )
    $conn = New-AccessConnection -DbPath $FilePath -Password $Password -TimeoutSec $TimeoutSec
    return [Database]::new($conn)
}

$script:AccessTransactions = @{}

function New-AccessConnection {
    <#
    .SYNOPSIS
        ACE 接続を開いて返す。呼び出し側が必ず Close-AccessConnection する。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$DbPath,
        [SecureString]$Password,
        [int]$TimeoutSec = 30
    )
    if (-not (Test-Path -LiteralPath $DbPath -PathType Leaf)) {
        $er = [System.Management.Automation.ErrorRecord]::new(
            [System.IO.FileNotFoundException]::new("Access DB が見つかりません: $DbPath", $DbPath),
            'AccessDbNotFound', 'ObjectNotFound', $DbPath)
        $PSCmdlet.ThrowTerminatingError($er)
    }

    $csb = [System.Data.OleDb.OleDbConnectionStringBuilder]::new()
    $csb.Provider = 'Microsoft.ACE.OLEDB.12.0'
    $csb['Data Source'] = (Resolve-Path -LiteralPath $DbPath).ProviderPath
    $csb['Mode'] = 'Share Deny None'
    $csb['Persist Security Info'] = $false
    if ($Password) {
        $csb['Jet OLEDB:Database Password'] = [System.Net.NetworkCredential]::new('', $Password).Password
    }

    $csb['Connect Timeout'] = $TimeoutSec
    $conn = [System.Data.OleDb.OleDbConnection]::new($csb.ConnectionString)

    try { $conn.Open() }
    catch {
        $conn.Dispose()
        $PSCmdlet.ThrowTerminatingError((ConvertTo-AccessError -Exception $_.Exception -Operation 'Connect'))
    }
    $conn
}

function Close-AccessConnection {
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowNull()][System.Data.OleDb.OleDbConnection]$Connection)
    if ($null -eq $Connection) { return }
    try { if ($Connection.State -ne 'Closed') { $Connection.Close() } }
    finally { $Connection.Dispose() }
}

function Add-OleDbParameter {
    <#
    .SYNOPSIS
        パラメータを SQL の ? の出現順に束縛する。
    .NOTES
        [ordered]@{ Value = ...; OleDbType = ...; Size = ... } で型とサイズを明示できる。
        省略時は値から型推論。長文や日付は明示した方が安全。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Data.OleDb.OleDbCommand]$Command,
        [AllowNull()][object[]]$Parameters
    )
    if ($null -eq $Parameters) { return }
    foreach ($p in $Parameters) {
        $op = $Command.CreateParameter()
        if ($null -eq $p) {
            $op.Value = [System.DBNull]::Value
        }
        elseif ($p -is [System.Collections.IDictionary]) {
            if ($p.Contains('OleDbType')) { $op.OleDbType = $p['OleDbType'] }
            if ($p.Contains('Size')) { $op.Size = [int]$p['Size'] }
            $op.Value = if ($null -eq $p['Value']) { [System.DBNull]::Value } else { $p['Value'] }
        }
        else {
            $op.Value = $p
        }
        [void]$Command.Parameters.Add($op)
    }
}

function New-AccessCommand {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Data.OleDb.OleDbConnection]$Connection,
        [Parameter(Mandatory)][string]$Sql,
        [AllowNull()][object[]]$Parameters,
        [System.Data.OleDb.OleDbTransaction]$Transaction,
        [int]$TimeoutSec = 60
    )
    $cmd = $Connection.CreateCommand()
    $cmd.CommandText = $Sql
    $cmd.CommandTimeout = $TimeoutSec
    if (!$Transaction) { $Transaction = $script:AccessTransactions[$Connection] }
    if ($Transaction) { $cmd.Transaction = $Transaction }
    Add-OleDbParameter -Command $cmd -Parameters $Parameters
    $cmd
}

function Invoke-AccessQuery {
    <#
    .SYNOPSIS
        SELECT を実行し DataTable を返す。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Data.OleDb.OleDbConnection]$Connection,
        [Parameter(Mandatory)][string]$Sql,
        [AllowNull()][object[]]$Parameters,
        [System.Data.OleDb.OleDbTransaction]$Transaction,
        [int]$TimeoutSec = 60
    )
    $cmd = $null; $adapter = $null; $result = $null
    try {
        $cmd = New-AccessCommand -Connection $Connection -Sql $Sql -Parameters $Parameters -Transaction $Transaction -TimeoutSec $TimeoutSec
        $adapter = [System.Data.OleDb.OleDbDataAdapter]::new($cmd)
        $table = [System.Data.DataTable]::new()
        [void]$adapter.Fill($table)
        $result = $table
    }
    catch {
        $PSCmdlet.ThrowTerminatingError((ConvertTo-AccessError -Exception $_.Exception -Sql $Sql -Operation 'Query'))
    }
    finally {
        if ($adapter) { $adapter.Dispose() }
        if ($cmd) { $cmd.Dispose() }
    }
    return ,$result
}

function Invoke-AccessNonQuery {
    <#
    .SYNOPSIS
        INSERT/UPDATE/DELETE を実行し影響行数を返す。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Data.OleDb.OleDbConnection]$Connection,
        [Parameter(Mandatory)][string]$Sql,
        [AllowNull()][object[]]$Parameters,
        [System.Data.OleDb.OleDbTransaction]$Transaction,
        [int]$TimeoutSec = 60
    )
    $cmd = $null; $result = -1
    try {
        $cmd = New-AccessCommand -Connection $Connection -Sql $Sql -Parameters $Parameters -Transaction $Transaction -TimeoutSec $TimeoutSec
        $result = $cmd.ExecuteNonQuery()
    }
    catch {
        $PSCmdlet.ThrowTerminatingError((ConvertTo-AccessError -Exception $_.Exception -Sql $Sql -Operation 'NonQuery'))
    }
    finally {
        if ($cmd) { $cmd.Dispose() }
    }
    $result
}

function Invoke-AccessBulkInsert {
    <#
    .SYNOPSIS
        DataAdapter でまとめて INSERT する。DataTable の列順は SQL の ? と一致させること。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Data.OleDb.OleDbConnection]$Connection,
        [Parameter(Mandatory)][string]$Sql,
        [Parameter(Mandatory)][System.Data.DataTable]$Rows,
        [System.Data.OleDb.OleDbTransaction]$Transaction
    )
    $cmd = $null; $adapter = $null; $result = 0
    try {
        $cmd = New-AccessCommand -Connection $Connection -Sql $Sql -Transaction $Transaction
        foreach ($col in $Rows.Columns) {
            $p = $cmd.CreateParameter()
            $p.SourceColumn = $col.ColumnName
            [void]$cmd.Parameters.Add($p)
        }
        $adapter = [System.Data.OleDb.OleDbDataAdapter]::new($cmd)
        $adapter.InsertCommand = $cmd
        $result = $adapter.Update($Rows)
    }
    catch {
        $PSCmdlet.ThrowTerminatingError((ConvertTo-AccessError -Exception $_.Exception -Sql $Sql -Operation 'BulkInsert'))
    }
    finally {
        if ($adapter) { $adapter.Dispose() }
        if ($cmd) { $cmd.Dispose() }
    }
    $result
}

function Invoke-AccessTransaction {
    <#
    .SYNOPSIS
        スクリプトブロックを 1 トランザクションで実行する。ネスト時は外側に合流する。
    .NOTES
        本体は $tx を受け取る。成功時 commit、例外時 rollback して投げ直す。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Data.OleDb.OleDbConnection]$Connection,
        [Parameter(Mandatory)][scriptblock]$Body,
        [ValidateRange(1, 3)][int]$RetryMax = 1
    )
    if ($script:AccessTransactions.ContainsKey($Connection)) { return (& $Body $script:AccessTransactions[$Connection]) }

    $attempt = 0
    while ($true) {
        $attempt++
        $tx = $Connection.BeginTransaction()
        $script:AccessTransactions[$Connection] = $tx
        try {
            $result = & $Body $tx
            $tx.Commit()
            return $result
        }
        catch {
            try { $tx.Rollback() } catch { }
            $retryable = ($_.FullyQualifiedErrorId -match 'AccessGeneralFailure|AccessUnexpected')
            if ($attempt -ge $RetryMax -or -not $retryable) { throw }
            Start-Sleep -Milliseconds (300 * $attempt)
        }
        finally {
            $script:AccessTransactions.Remove($Connection)
            if ($tx) { $tx.Dispose() }
        }
    }
}

function Get-AceProviderInfo {
    <#
    .SYNOPSIS
        ACE プロバイダの有無とビット数整合を返す。起動時検査用。
    #>
    [CmdletBinding()]
    param()
    $platform = $null
    $c2r = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
    if (Test-Path -LiteralPath $c2r) {
        $platform = (Get-ItemProperty -LiteralPath $c2r -Name 'Platform' -ErrorAction SilentlyContinue).Platform
    }
    if (-not $platform) {
        if (Test-Path -LiteralPath 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\16.0\Common\InstallRoot') { $platform = 'x86' }
        elseif (Test-Path -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Office\16.0\Common\InstallRoot') { $platform = 'x64' }
    }

    $installed = $false
    try {
        $rows = [System.Data.OleDb.OleDbEnumerator]::GetElements()
        foreach ($row in $rows) {
            if ($row['SOURCES_NAME'] -like 'Microsoft.ACE.OLEDB.*') { $installed = $true; break }
        }
    }
    catch { $installed = $false }

    $proc64 = [Environment]::Is64BitProcess
    $mismatch = $false
    if ($platform -eq 'x86' -and $proc64) { $mismatch = $true }
    if ($platform -eq 'x64' -and -not $proc64) { $mismatch = $true }

    [PSCustomObject]@{
        ProcessIs64Bit  = $proc64
        OfficePlatform  = $platform
        AceInstalled    = $installed
        BitnessMismatch = $mismatch
    }
}

function ConvertTo-AccessError {
    <#
    .SYNOPSIS
        OleDb 例外を ErrorId 付き ErrorRecord に変換する。呼び出し側は ErrorId で分岐する。
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][System.Exception]$Exception,
        [string]$Sql,
        [string]$Operation = 'Access'
    )
    $id = switch ($Exception.HResult) {
        -2147217873 { 'AccessDuplicateKey' }
        -2147217900 { 'AccessSyntaxError' }
        -2147217865 { 'AccessObjectNotFound' }
        -2147217904 { 'AccessParameterMismatch' }
        -2147467259 { 'AccessGeneralFailure' }
        default     { 'AccessUnexpected' }
    }
    $detail = $Exception.Message
    if ($Exception -is [System.Data.OleDb.OleDbException] -and $Exception.Errors.Count -gt 0) {
        $detail = ($Exception.Errors | ForEach-Object { '({0}) {1}' -f $_.NativeError, $_.Message }) -join ' | '
    }
    $text = '[{0}] {1} :: SQL={2}' -f $Operation, $detail, ($Sql -replace '\s+', ' ')
    [System.Management.Automation.ErrorRecord]::new(
        [System.Exception]::new($text, $Exception), $id, 'InvalidOperation', $null)
}


