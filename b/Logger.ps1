# ロガー生成
function New-Logger {
    param(
        [Parameter(Mandatory)][string]$LogDir,
        [Parameter(Mandatory)][ValidatePattern('^[a-zA-Z0-9_-]+$')][string]$RunId,  # 英数字/ハイフン/アンダースコアのみ許容
        [ValidateSet('Debug', 'Info', 'Warn', 'Error')][string]$MinLevel = 'Info'
    )

    # ログファイルパスの設定
    $dir = New-Item -ItemType Directory -Path $LogDir -Force -ErrorAction Stop
    $timestamp = Get-Date -Format 'yyyyMMddHHmmss'
    $logName = 'log_{0}_{1}.log' -f $RunId, $timestamp
    $logPath = Join-Path $dir.FullName $logName

    # ログファイル初期化
    $utf8 = [System.Text.UTF8Encoding]::new($false) #bomなし
    [System.IO.File]::AppendAllText($logPath, '', $utf8)

    # ロガー生成
    $logger = [PSCustomObject]@{
        Path = $logPath
        MinLevel = $MinLevel
        RunId = $RunId
        Utf8 = $utf8
        Levels = @{Debug=0; Info=1; Warn=2; Error=3}
    }

    # 共通設定
    $logger | Add-Member -MemberType ScriptMethod -Name WriteLog -Value {
        param($Level, $Message, $Data)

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
    # メソッド設置
    $logger | Add-Member -MemberType ScriptMethod -Name Debug -Value {
        param($Message, $Data)
        $this.WriteLog('Debug', $Message, $Data)
    }
    $logger | Add-Member -MemberType ScriptMethod -Name Info -Value {
        param($Message, $Data)
        $this.WriteLog('Info', $Message, $Data)
    }
    $logger | Add-Member -MemberType ScriptMethod -Name Warn -Value {
        param($Message, $Data)
        $this.WriteLog('Warn', $Message, $Data)
    }
    $logger | Add-Member -MemberType ScriptMethod -Name Error -Value {
        param($Message, $Data)
        $this.WriteLog('Error', $Message, $Data)
    }

    return $logger
}
