Set-StrictMode -Version Latest

class Logger {
    [string]$Path
    [string]$RunId
    [ValidateSet('Debug','Info','Warn','Error')]
    [string]$MinLevel
    hidden [System.Text.UTF8Encoding]$Utf8 = [System.Text.UTF8Encoding]::new($false)
    hidden [hashtable]$Levels = @{ Debug=0; Info=1; Warn=2; Error=3 }

    Logger([string]$logDir, [string]$id, [string]$level) {
        $this.RunId = $id
        $this.MinLevel = $level
        $dir = New-Item -ItemType Directory -Path $logDir -Force -ErrorAction Stop
        $name = 'log_{0}_{1}.log' -f $id, (Get-Date -Format 'yyyyMMddHHmmss')
        $this.Path = Join-Path $dir.FullName $name
        [System.IO.File]::AppendAllText($this.Path, '', $this.Utf8)
    }

    [void] Debug([string]$message) { $this.WriteLog('Debug', $message, $null) }
    [void] Debug([string]$message, [object]$data) { $this.WriteLog('Debug', $message, $data) }

    [void] Info([string]$message) { $this.WriteLog('Info', $message, $null) }
    [void] Info([string]$message, [object]$data) { $this.WriteLog('Info', $message, $data) }

    [void] Warn([string]$message) { $this.WriteLog('Warn', $message, $null) }
    [void] Warn([string]$message, [object]$data) { $this.WriteLog('Warn', $message, $data) }

    [void] Error([string]$message) { $this.WriteLog('Error', $message, $null) }
    [void] Error([string]$message, [object]$data) { $this.WriteLog('Error', $message, $data) }

    hidden [void] WriteLog([string]$level, [string]$message) {
        $this.WriteLog($level, $message, $null)
    }

    hidden [void] WriteLog([string]$Level, [string]$Message, [object]$Data) {
        if ($this.Levels[$Level] -lt $this.Levels[$this.MinLevel]) {
            return
        }
        # ログメッセージ
        $timestamp = Get-Date -Format 'yyyy-MM-dd HH:mm:ss.fff'
        $line = "$timestamp [$($Level.PadRight(5))] $Message"
        if ($null -ne $Data) {
            try {
                $json = ConvertTo-Json -InputObject $Data -Compress -Depth 5 -ErrorAction Stop
                $line += " $json"
            }
            catch {
                $line += " [JSON変換失敗]"
            }
        }
        try {
            [System.IO.File]::AppendAllText(
                $this.Path,
                $line + [Environment]::NewLine,
                $this.Utf8
            )
        }
        catch {
            Write-Warning "ログ出力失敗: $($_.Exception.Message)"
        }
    }
}

function New-Logger {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$LogDir,
        [Parameter(Mandatory)][ValidatePattern('^[a-zA-Z0-9_-]+$')][string]$RunId,  # 英数字/ハイフン/アンダースコアのみ許容
        [ValidateSet('Debug', 'Info', 'Warn', 'Error')][string]$MinLevel = 'Info'
    )

    return [Logger]::new($LogDir, $RunId, $MinLevel)
}
