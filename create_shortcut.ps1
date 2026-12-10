# デスクトップに「配管長略図生成」ショートカットを作成するスクリプト。
# 既に同名のショートカットが存在する場合は上書きせず終了する（何度実行しても安全）。

$ErrorActionPreference = "Stop"

$ProjectDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$BatPath = Join-Path $ProjectDir "配管長略図生成.bat"
$DesktopDir = [Environment]::GetFolderPath("Desktop")
$ShortcutPath = Join-Path $DesktopDir "配管長略図生成.lnk"
$JwcadExe = "C:\JWW\Jw_win.exe"

if (Test-Path $ShortcutPath) {
    Write-Host "既にショートカットが存在するため、上書きせず終了します: $ShortcutPath"
    exit 0
}

if (-not (Test-Path $BatPath)) {
    Write-Host "起動用batファイルが見つかりません: $BatPath"
    exit 1
}

$WScriptShell = New-Object -ComObject WScript.Shell
$Shortcut = $WScriptShell.CreateShortcut($ShortcutPath)
$Shortcut.TargetPath = $BatPath
$Shortcut.WorkingDirectory = $ProjectDir
if (Test-Path $JwcadExe) {
    $Shortcut.IconLocation = "$JwcadExe,0"
}
$Shortcut.Description = "配管長略図生成ツールを起動します"
$Shortcut.Save()

Write-Host "ショートカットを作成しました: $ShortcutPath"
