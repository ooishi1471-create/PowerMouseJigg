<# : Setup-Jiggler.cmd (cmd + PowerShell)
@echo off
setlocal
set "JIG_SETUP=%~f0"
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -STA -Command "& ([scriptblock]::Create([IO.File]::ReadAllText($env:JIG_SETUP, [Text.Encoding]::UTF8)))"
exit /b %errorlevel%
#>

# Mouse Jiggler セットアップ
#  - Jiggler.ps1 を %LOCALAPPDATA%\MouseJiggler に配置する（管理者権限は不要）
#  - ダウンロードの印（Zone.Identifier）を外す。実行ポリシーのシステム設定は変えない
#  - 起動コマンドは -ExecutionPolicy RemoteSigned（そのプロセスだけに適用。印のないローカルファイルを許可）
#  - スタートメニューのショートカット・Windows 起動時の常駐（HKCU の Run）を登録する
#  - 上書きインストールでは、インストール済みの ps1 から設定と記録を引き継ぐ
#  - アンインストールでは、上記の登録と配置したフォルダを削除する

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing

$Title    = 'Mouse Jiggler セットアップ'
$SrcPath  = Join-Path (Split-Path -Parent $env:JIG_SETUP) 'Jiggler.ps1'
$Dir      = Join-Path $env:LOCALAPPDATA 'MouseJiggler'
$Dst      = Join-Path $Dir 'Jiggler.ps1'
$Lnk      = Join-Path ([Environment]::GetFolderPath('Programs')) 'Mouse Jiggler.lnk'
$RunKey   = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
$RunName  = 'MouseJiggler'
$PsExe    = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$PsArgs   = '-NoProfile -STA -WindowStyle Hidden -ExecutionPolicy RemoteSigned -File "{0}"' -f $Dst
$StoreRe  = '(?ms)^#<STORE>\r?\n.*?^#</STORE>\r?$'

function Get-RunValue { try { (Get-ItemProperty -LiteralPath $RunKey -Name $RunName -ErrorAction Stop).$RunName } catch { $null } }

# インストール先の ps1 を実行中のプロセス
function Get-Running {
	@(Get-CimInstance Win32_Process -Filter "Name='powershell.exe' or Name='pwsh.exe'" -ErrorAction SilentlyContinue |
		Where-Object { $_.CommandLine -and $_.CommandLine -like "*$Dst*" })
}

function Show-Msg([string]$Text, [string]$Icon = 'Information', [string]$Buttons = 'OK') {
	[Windows.Forms.MessageBox]::Show($script:Form, $Text, $Title, $Buttons, $Icon)
}

# 実行中なら終了してよいか確認する。続けてよければ $true
function Stop-Running {
	$p = Get-Running
	if (-not $p.Count) { return $true }
	if ((Show-Msg 'インストール先の Mouse Jiggler が実行中です。終了して続けますか？' 'Question' 'YesNo') -ne 'Yes') { return $false }
	foreach ($x in $p) { Stop-Process -Id $x.ProcessId -Force -ErrorAction SilentlyContinue }
	Start-Sleep -Milliseconds 800
	$true
}

function Install-Jiggler([bool]$Shortcut, [bool]$Startup, [bool]$Launch) {
	if (-not (Test-Path -LiteralPath $SrcPath)) { throw "Jiggler.ps1 が見つかりません。Setup-Jiggler.cmd と同じフォルダに置いてください。`n$SrcPath" }
	$new = [IO.File]::ReadAllText($SrcPath)
	if ($new -notmatch $StoreRe) { throw 'Jiggler.ps1 の保存領域が見つかりません。正しいファイルか確認してください。' }
	if (-not (Stop-Running)) { return $false }
	$kept = $false
	[void](New-Item -ItemType Directory -Path $Dir -Force)
	if (Test-Path -LiteralPath $Dst) {
		# 設定と記録はps1自身の保存領域にあるので、新しいps1に移してから置き換える
		$old = [IO.File]::ReadAllText($Dst)
		$m = [regex]::Match($old, $StoreRe)
		if ($m.Success) {
			$n = [regex]::Match($new, $StoreRe)
			$new = $new.Substring(0, $n.Index) + $m.Value + $new.Substring($n.Index + $n.Length)
			$kept = $true
		}
		Copy-Item -LiteralPath $Dst -Destination ($Dst + '.bak') -Force
	}
	[IO.File]::WriteAllText($Dst, $new, (New-Object Text.UTF8Encoding $true))
	Unblock-File -LiteralPath $Dst

	if ($Shortcut) {
		$ws = New-Object -ComObject WScript.Shell
		$s = $ws.CreateShortcut($Lnk)
		$s.TargetPath = $PsExe
		$s.Arguments = $PsArgs
		$s.WorkingDirectory = $Dir
		$s.IconLocation = "$PsExe,0"
		$s.Description = 'Mouse Jiggler（通知領域に常駐）'
		$s.Save()
		[void][Runtime.InteropServices.Marshal]::ReleaseComObject($ws)
	}
	elseif (Test-Path -LiteralPath $Lnk) { Remove-Item -LiteralPath $Lnk -Force }

	if ($Startup) { Set-ItemProperty -LiteralPath $RunKey -Name $RunName -Value ('"{0}" {1}' -f $PsExe, $PsArgs) }
	else { Remove-ItemProperty -LiteralPath $RunKey -Name $RunName -ErrorAction SilentlyContinue }

	if ($Launch) { Start-Process -FilePath $PsExe -ArgumentList $PsArgs -WorkingDirectory $Dir -WindowStyle Hidden }

	$msg = "インストールしました。`n`n配置先: $Dst"
	if ($kept) { $msg += "`n設定と記録を引き継ぎました（以前のファイル: Jiggler.ps1.bak）。" }
	if ($Shortcut) { $msg += "`nスタートメニュー: Mouse Jiggler" }
	$msg += "`n自動起動: " + $(if ($Startup) { '登録しました' } else { '登録していません' })
	[void](Show-Msg $msg)
	$true
}

function Uninstall-Jiggler {
	if ((Show-Msg "アンインストールします。保存した設定と記録も削除されます。よろしいですか？`n`n$Dir" 'Warning' 'YesNo') -ne 'Yes') { return $false }
	if (-not (Stop-Running)) { return $false }
	Remove-ItemProperty -LiteralPath $RunKey -Name $RunName -ErrorAction SilentlyContinue
	if (Test-Path -LiteralPath $Lnk) { Remove-Item -LiteralPath $Lnk -Force }
	if (Test-Path -LiteralPath $Dir) { Remove-Item -LiteralPath $Dir -Recurse -Force }
	[void](Show-Msg 'アンインストールしました。')
	$true
}

# ===== 画面 =====
[Windows.Forms.Application]::EnableVisualStyles()
$f = New-Object Windows.Forms.Form
$script:Form = $f
$f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96)
$f.AutoScaleMode = 'Dpi'
$f.Font = New-Object Drawing.Font('Yu Gothic UI', 9)
$f.Text = $Title
$f.FormBorderStyle = 'FixedDialog'
$f.MaximizeBox = $false; $f.MinimizeBox = $false
$f.StartPosition = 'CenterScreen'
$f.ClientSize = New-Object Drawing.Size(460, 262)

function Add-Ctl([string]$Type, [int]$X, [int]$Y, [string]$Text, [int]$W = 0, [int]$H = 0) {
	$c = New-Object "System.Windows.Forms.$Type"
	$c.Location = New-Object Drawing.Point($X, $Y)
	if ($W) { $c.Size = New-Object Drawing.Size($W, $H) } else { $c.AutoSize = $true }
	$c.Text = $Text
	$f.Controls.Add($c)
	$c
}

$installed = Test-Path -LiteralPath $Dst
$run = Get-RunValue
$info = Add-Ctl 'Label' 16 14 '' 428 54
$info.Text = "配置先: $Dst`n状態: " + $(if ($installed) { 'インストール済み（上書きすると設定と記録を引き継ぎます）' } else { '未インストール' }) +
	"`nインストール元: " + $(if (Test-Path -LiteralPath $SrcPath) { $SrcPath } else { '（Jiggler.ps1 が見つかりません）' })
$info.AutoEllipsis = $true

$g = New-Object Windows.Forms.GroupBox
$g.Text = 'オプション'; $g.Location = New-Object Drawing.Point(16, 76); $g.Size = New-Object Drawing.Size(428, 108)
$f.Controls.Add($g)
function Add-Check([int]$Y, [string]$Text, [bool]$On) {
	$c = New-Object Windows.Forms.CheckBox
	$c.Location = New-Object Drawing.Point(14, $Y); $c.AutoSize = $true; $c.Text = $Text; $c.Checked = $On
	$g.Controls.Add($c)
	$c
}
$cbLnk = Add-Check 24 'スタートメニューにショートカットを作成する' ((-not $installed) -or (Test-Path -LiteralPath $Lnk))
$cbRun = Add-Check 50 'Windowsの起動時に通知領域に常駐する' ([bool]$run)
$cbGo  = Add-Check 76 'インストール後に起動する' $true

$bIns = Add-Ctl 'Button' 16 204 $(if ($installed) { '上書きインストール' } else { 'インストール' }) 140 30
$bUn  = Add-Ctl 'Button' 164 204 'アンインストール' 120 30
$bUn.Enabled = $installed -or [bool]$run -or (Test-Path -LiteralPath $Lnk)
$bEnd = Add-Ctl 'Button' 344 204 '閉じる' 100 30
$f.CancelButton = $bEnd

$bIns.add_Click({
	try { if (Install-Jiggler $cbLnk.Checked $cbRun.Checked $cbGo.Checked) { $f.Close() } }
	catch { [void](Show-Msg $_.Exception.Message 'Warning') }
})
$bUn.add_Click({
	try { if (Uninstall-Jiggler) { $f.Close() } }
	catch { [void](Show-Msg $_.Exception.Message 'Warning') }
})
$bEnd.add_Click({ $f.Close() })

[void]$f.ShowDialog()
$f.Dispose()
