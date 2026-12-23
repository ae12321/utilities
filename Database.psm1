using namespace System.Data
using namespace System.Data.OleDb
#requires -Version 5.1

class Database {
    hidden [OleDbConnection] $Connection
    hidden [OleDbTransaction] $Transaction
    hidden [int] $Timeout

    Database([string]$path, [string]$provider, [int]$seconds, [bool]$readOnly) {
        $builder = [OleDbConnectionStringBuilder]::new()
        $builder.Provider = $provider
        $builder["Data Source"] = $path
        if ($readOnly) { $builder['Mode'] = 'Read' }
        $this.Timeout = $seconds
        $this.Connection = [OleDbConnection]::new($builder.ConnectionString)
        $this.Open()
    }

    [void] Open() {
        if ($this.Connection.State -eq [ConnectionState]::Closed) {
            $this.Connection.Open()
        }
    }

    [void] Close() {
        try { $this.Rollback() }
        finally { $this.Connection.Close() }
    }

    [void] BeginTransaction() {
        if ($this.Transaction) { throw 'A transaction is already active.' }
        $this.Transaction = $this.Connection.BeginTransaction()
    }

    [void] Commit() {
        if (!$this.Transaction) { throw 'No active transaction.' }
        $this.Transaction.Commit()
        $this.Transaction.Dispose()
        $this.Transaction = $null
    }

    [void] Rollback() {
        if (!$this.Transaction) { return }
        try { $this.Transaction.Rollback() }
        finally {
            $this.Transaction.Dispose()
            $this.Transaction = $null
        }
    }

    # OleDb binds ? placeholders in order. Supply an OleDbParameter for explicit types.
    hidden [OleDbCommand] CreateCommand([string]$sql, [object[]]$values) {
        $cmd = $this.Connection.CreateCommand()
        try {
            $cmd.CommandText = $sql
            $cmd.CommandTimeout = $this.Timeout
            $cmd.Transaction = $this.Transaction
            foreach ($value in $values) {
                if ($value -is [OleDbParameter]) {
                    $param = [OleDbParameter]$value.Clone()
                } else {
                    $param = [OleDbParameter]::new()
                    $param.Value = $value
                }
                if ($null -eq $param.Value) { $param.Value = [DBNull]::Value }
                $null = $cmd.Parameters.Add($param)
            }
            return $cmd
        } catch {
            $cmd.Dispose()
            throw
        }
    }

    [DataTable] Query([string]$sql) {
        return $this.Query($sql, @())
    }

    [DataTable] Query([string]$sql, [object[]]$values) {
        $cmd = $this.CreateCommand($sql, $values)
        try {
            $adapter = [OleDbDataAdapter]::new($cmd)
            try {
                $table = [DataTable]::new()
                $null = $adapter.Fill($table)
                return $table
            } finally { $adapter.Dispose() }
        } finally { $cmd.Dispose() }
    }

    [int] Execute([string]$sql) {
        return $this.Execute($sql, @())
    }

    [int] Execute([string]$sql, [object[]]$values) {
        $cmd = $this.CreateCommand($sql, $values)
        try { return $cmd.ExecuteNonQuery() }
        finally { $cmd.Dispose() }
    }

    [object] Scalar([string]$sql) {
        return $this.Scalar($sql, @())
    }

    [object] Scalar([string]$sql, [object[]]$values) {
        $cmd = $this.CreateCommand($sql, $values)
        try { return $cmd.ExecuteScalar() }
        finally { $cmd.Dispose() }
    }
}

<#
.SYNOPSIS
Opens an existing Access database. Call Close() in a finally block.
.EXAMPLE
$db = New-Database -Path .\Database1.accdb -ReadOnly
try { $db.Query('SELECT * FROM [user] WHERE [id] = ?', @(2)) }
finally { $db.Close() }
#>
function New-Database {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position=0)]
        [ValidateNotNullOrEmpty()]
        [string]$Path,
        [ValidateNotNullOrEmpty()]
        [string]$Provider = 'Microsoft.ACE.OLEDB.16.0',
        [ValidateRange(1,3600)]
        [int]$Timeout = 30,
        [switch]$ReadOnly
    )
    $file = Get-Item -LiteralPath $Path -ErrorAction Stop
    if ($file -isnot [System.IO.FileInfo]) { throw 'Specify a database file.' }
    return [Database]::new($file.FullName, $Provider, $Timeout, $ReadOnly.IsPresent)
}

Export-ModuleMember -Function New-Database

