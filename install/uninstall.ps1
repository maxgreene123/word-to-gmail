# Removes Word to Gmail and puts back what install.ps1 changed. Start it with Uninstall.cmd
# or from Settings > Apps > Installed apps. No administrator rights are needed.
#
#   - signs out of Gmail (asking Google to cancel this PC's access)
#   - puts your previous default mail program back
#   - deletes the program from Documents\Word to Gmail, its registry entries, its Start menu
#     shortcut and its data folder (%LOCALAPPDATA%\WordToGmail)
# Your client.json is left in Documents\Word to Gmail; delete it yourself if you no longer want it.

$ErrorActionPreference = 'Stop'
$target = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Word to Gmail'
$clientName = 'WordToGmail'
$exe = Join-Path $target 'WordToGmail.exe'

# Neither this window nor PowerShell itself may keep the program folder in use.
Set-Location -LiteralPath $env:SystemRoot
[Environment]::CurrentDirectory = $env:SystemRoot

try {
    # 1. Check first that nothing is using the program, so that a refusal leaves everything as it was.
    foreach ($file in 'WordToGmail.exe', 'x64\WordToGmailMapi.dll', 'x86\WordToGmailMapi.dll') {
        $path = Join-Path $target $file
        if (Test-Path -LiteralPath $path) {
            try { [IO.File]::Open($path, 'Open', 'ReadWrite', 'None').Dispose() }
            catch { throw 'The program is in use. Close Word (and any other Office program) and the Word to Gmail window, then run Uninstall.cmd again. Nothing was changed.' }
        }
    }

    # 2. Sign out. Exit code 3 means the sign-in was forgotten here but Google could not be reached.
    $revoked = $true
    if (Test-Path -LiteralPath $exe) {
        $signOut = Start-Process -FilePath $exe -ArgumentList '--signout' -Wait -PassThru
        $revoked = $signOut.ExitCode -ne 3
    }

    # 3. Put the previous default mail program back and remove the registry entries.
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

    # 4. Delete the shortcut, the data folder and the program files.
    $shortcut = Join-Path ([Environment]::GetFolderPath('Programs')) 'Word to Gmail.lnk'
    if (Test-Path -LiteralPath $shortcut) { Remove-Item -LiteralPath $shortcut -Force }
    $data = Join-Path $env:LOCALAPPDATA 'WordToGmail'
    if (Test-Path -LiteralPath $data) { Remove-Item -LiteralPath $data -Recurse -Force -ErrorAction SilentlyContinue }
    foreach ($item in 'WordToGmail.exe', 'x64', 'x86', 'README.md', 'uninstall.ps1', 'Uninstall.cmd') {
        $path = Join-Path $target $item
        if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Recurse -Force }
    }
    if ((Test-Path -LiteralPath $target) -and -not (Get-ChildItem -LiteralPath $target -Force)) {
        Remove-Item -LiteralPath $target -Force -ErrorAction SilentlyContinue
    }

    Write-Host 'Word to Gmail has been removed.'
    if (Test-Path -LiteralPath (Join-Path $target 'client.json')) { Write-Host "Your client.json was left in $target" }
    if (-not $revoked) {
        Write-Host ''
        Write-Host 'Google could not be reached to cancel the permission. To cancel it yourself, open' -ForegroundColor Yellow
        Write-Host 'https://myaccount.google.com/connections and remove "Word to Gmail".' -ForegroundColor Yellow
    }
}
catch {
    Write-Host ''
    Write-Host "NOT FINISHED: $($_.Exception.Message)" -ForegroundColor Red
}
Read-Host 'Press Enter to close' | Out-Null
