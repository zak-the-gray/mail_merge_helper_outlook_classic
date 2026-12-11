# Installs Mail Merge Helper for Outlook (classic) for the current Windows user (no admin rights needed):
#  - copies the tool to %LOCALAPPDATA%\MailMergeHelper
#  - adds Start menu and Desktop shortcuts
#  - the Outlook ribbon button (OutlookRibbonButton.bas) starts the tool from that folder
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$src  = Split-Path -Parent $MyInvocation.MyCommand.Path
$dest = Join-Path $env:LOCALAPPDATA 'MailMergeHelper'
$name = 'Mail Merge Helper for Outlook (classic)'
try {
    if (-not (Test-Path $dest)) { [void](New-Item -ItemType Directory -Path $dest) }
    foreach ($f in @('MailMergeHelper.ps1', 'MailMergeHelper.ico', 'Mail Merge Recipients.xlsx', 'OutlookRibbonButton.bas', 'How to add the Outlook button.html', 'Uninstall.ps1', 'Uninstall.bat')) {
        $p = Join-Path $src $f
        if (Test-Path $p) { Copy-Item $p $dest -Force; Unblock-File (Join-Path $dest $f) -ErrorAction SilentlyContinue }
    }

    $icon = Join-Path $dest 'MailMergeHelper.ico'

    $ws = New-Object -ComObject WScript.Shell
    $targets = @(
        (Join-Path ([Environment]::GetFolderPath('Programs')) "$name.lnk"),
        (Join-Path ([Environment]::GetFolderPath('Desktop')) "$name.lnk")
    )
    foreach ($t in $targets) {
        $lnk = $ws.CreateShortcut($t)
        $lnk.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
        $lnk.Arguments = "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$dest\MailMergeHelper.ps1`""
        $lnk.WorkingDirectory = $dest
        $lnk.WindowStyle = 7
        $lnk.IconLocation = $icon
        $lnk.Description = $name
        $lnk.Save()
    }
    $ans = [System.Windows.Forms.MessageBox]::Show(
        "Installed.`r`n`r`nOpen it from the Start menu or the Desktop: '$name'.`r`n`r`nDo you also want a button in Outlook's ribbon? Click Yes to open the 2-minute guide.",
        $name, 'YesNo', 'Information')
    if ($ans -eq 'Yes') { Start-Process (Join-Path $dest 'How to add the Outlook button.html') }
} catch {
    [void][System.Windows.Forms.MessageBox]::Show("Installation failed:`r`n" + $_.Exception.Message, $name, 'OK', 'Error')
}
