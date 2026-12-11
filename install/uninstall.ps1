# Removes Word to Gmail and puts back what install.ps1 changed. Start it with Uninstall.cmd
# or from Settings > Apps > Installed apps.
#
# Part 1 runs as you: signs out of Gmail (cancelling this PC's access at Google), puts your
#   previous default mail program back, and deletes %LOCALAPPDATA%\WordToGmail.
# Part 2 asks for administrator approval and removes the program files and registry entries.
param([switch]$Machine)

$ErrorActionPreference = 'Stop'
$target = Join-Path $env:ProgramFiles 'WordToGmail'
$clientName = 'WordToGmail'
$powershell = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
Set-Location $env:SystemRoot   # so that this window does not keep the program folder in use

function Open-Registry($hive, $view) { [Microsoft.Win32.RegistryKey]::OpenBaseKey($hive, $view) }

try {
    if (-not $Machine) {
        # ---------------- Part 1: as the user ----------------
        if (Test-Path "$target\WordToGmail.exe") { Start-Process "$target\WordToGmail.exe" -ArgumentList '--signout' -Wait }

        $user = Open-Registry CurrentUser Default
        $mail = $user.OpenSubKey('Software\Clients\Mail', $true)
        $saved = $user.OpenSubKey('Software\WordToGmail')
        if ($mail -and [string]$mail.GetValue('') -eq $clientName) {
            $previous = if ($saved) { [string]$saved.GetValue('PreviousDefaultMail') } else { '' }
            if ($previous) { $mail.SetValue('', $previous) } else { $mail.DeleteValue('', $false) }
        }
        $user.DeleteSubKeyTree('Software\WordToGmail', $false)
        Remove-Item (Join-Path $env:LOCALAPPDATA 'WordToGmail') -Recurse -Force -ErrorAction SilentlyContinue

        Write-Host 'Windows will now ask for permission to remove the program. Choose Yes.'
        $script = Join-Path $env:TEMP 'WordToGmail-uninstall.ps1'
        Copy-Item $PSCommandPath $script -Force
        $arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$script`" -Machine"
        try { $elevated = Start-Process $powershell -ArgumentList $arguments -Verb RunAs -Wait -PassThru }
        catch { throw 'Removal was cancelled before the program files were deleted. Run Uninstall.cmd again to finish.' }
        finally { Remove-Item $script -ErrorAction SilentlyContinue }
        if ($elevated.ExitCode -ne 0) { throw 'Removal did not finish, see the other window for the reason.' }
        Write-Host 'Word to Gmail has been removed.'
    }
    else {
        # ---------------- Part 2: as administrator ----------------
        if (Test-Path $target) {
            try { Remove-Item $target -Recurse -Force }
            catch { throw "Could not delete $target. Close Word (and any other Office program) and run Uninstall.cmd again." }
        }
        if ([Environment]::Is64BitOperatingSystem) { $views = 'Registry64', 'Registry32' } else { $views = @('Default') }
        foreach ($view in $views) {
            $machineKey = Open-Registry LocalMachine $view
            $machineKey.DeleteSubKeyTree("SOFTWARE\Clients\Mail\$clientName", $false)
            $saved = $machineKey.OpenSubKey('SOFTWARE\WordToGmail')
            if ($saved) {
                # install.ps1 switched the "MAPI" flag on; put back whatever was there before.
                $messaging = $machineKey.CreateSubKey('SOFTWARE\Microsoft\Windows Messaging Subsystem')
                $previous = [string]$saved.GetValue('PreviousMapiFlag')
                if ($previous) { $messaging.SetValue('MAPI', $previous) } else { $messaging.DeleteValue('MAPI', $false) }
                $machineKey.DeleteSubKeyTree('SOFTWARE\WordToGmail', $false)
            }
        }
        Remove-Item "$env:ProgramData\Microsoft\Windows\Start Menu\Programs\Word to Gmail.lnk" -ErrorAction SilentlyContinue
        (Open-Registry LocalMachine Default).DeleteSubKeyTree('SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\WordToGmail', $false)
        exit 0
    }
}
catch {
    Write-Host ''
    Write-Host "NOT FINISHED: $($_.Exception.Message)" -ForegroundColor Red
    if ($Machine) { Read-Host 'Press Enter to close' | Out-Null }
    exit 1
}
Read-Host 'Press Enter to close' | Out-Null
