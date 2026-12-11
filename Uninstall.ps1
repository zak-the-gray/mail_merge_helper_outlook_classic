# Removes Mail Merge Helper for Outlook (classic) for the current user.
Add-Type -AssemblyName System.Windows.Forms
$name = 'Mail Merge Helper for Outlook (classic)'
$ok = [System.Windows.Forms.MessageBox]::Show("Remove $name from this computer?`r`n(Your saved sender addresses are kept.)", $name, 'YesNo', 'Question')
if ($ok -ne 'Yes') { exit }
foreach ($t in @(
    (Join-Path ([Environment]::GetFolderPath('Programs')) "$name.lnk"),
    (Join-Path ([Environment]::GetFolderPath('Desktop')) "$name.lnk"))) {
    Remove-Item $t -ErrorAction SilentlyContinue
}
$dest = Join-Path $env:LOCALAPPDATA 'MailMergeHelper'
Start-Process cmd.exe -ArgumentList "/c timeout /t 2 >nul & rmdir /s /q `"$dest`"" -WindowStyle Hidden
[void][System.Windows.Forms.MessageBox]::Show("Removed. If you added the Outlook ribbon button, remove it in Outlook: File > Options > Customize Ribbon.", $name, 'OK', 'Information')
