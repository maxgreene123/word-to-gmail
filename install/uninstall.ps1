# Removes Word to Gmail and puts back what install.ps1 changed. Start it with Uninstall.cmd
# or from Settings > Apps > Installed apps. No administrator rights are needed.
#
#   - signs out of Gmail (cancelling this PC's access at Google)
#   - puts your previous default mail program back
#   - deletes the program from Documents\Word to Gmail, its registry entries, its Start menu
#     shortcut and its data folder (%LOCALAPPDATA%\WordToGmail)
# Your client.json is left in Documents\Word to Gmail; delete it yourself if you no longer want it.

$ErrorActionPreference = 'Stop'
$target = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Word to Gmail'
$clientName = 'WordToGmail'
Set-Location $env:SystemRoot   # so that this window does not keep the program folder in use

try {
    if (Test-Path "$target\WordToGmail.exe") { Start-Process "$target\WordToGmail.exe" -ArgumentList '--signout' -Wait }

    # Program files first: if Word still has the DLL open this fails, and nothing else has been changed yet.
    try {
        foreach ($item in 'x64', 'x86', 'WordToGmail.exe', 'README.md', 'uninstall.ps1', 'Uninstall.cmd') {
            if (Test-Path "$target\$item") { Remove-Item "$target\$item" -Recurse -Force }
        }
    } catch { throw "Could not delete the program files. Close Word (and any other Office program) and run Uninstall.cmd again." }
    if ((Test-Path $target) -and -not (Get-ChildItem $target -Force)) { Remove-Item $target }

    $user = [Microsoft.Win32.Registry]::CurrentUser
    $mail = $user.OpenSubKey('Software\Clients\Mail', $true)
    if ($mail) {
        if ([string]$mail.GetValue('') -eq $clientName) {
            $saved = $user.OpenSubKey('Software\WordToGmail')
            $previous = if ($saved) { [string]$saved.GetValue('PreviousDefaultMail') } else { '' }
            if ($previous) { $mail.SetValue('', $previous) } else { $mail.DeleteValue('', $false) }
        }
        $mail.DeleteSubKeyTree($clientName, $false)
    }
    $user.DeleteSubKeyTree('Software\WordToGmail', $false)
    $user.DeleteSubKeyTree('Software\Microsoft\Windows\CurrentVersion\Uninstall\WordToGmail', $false)
    Remove-Item (Join-Path ([Environment]::GetFolderPath('Programs')) 'Word to Gmail.lnk') -ErrorAction SilentlyContinue
    Remove-Item (Join-Path $env:LOCALAPPDATA 'WordToGmail') -Recurse -Force -ErrorAction SilentlyContinue

    Write-Host 'Word to Gmail has been removed.'
    if (Test-Path "$target\client.json") { Write-Host "Your client.json was left in $target" }
}
catch {
    Write-Host ''
    Write-Host "NOT FINISHED: $($_.Exception.Message)" -ForegroundColor Red
}
Read-Host 'Press Enter to close' | Out-Null
