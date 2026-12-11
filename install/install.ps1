# Installs Word to Gmail. Start it by double-clicking Install.cmd.
#
# Part 1 runs as you (the person who uses Word):
#   - makes "Word to Gmail" your default mail program for "send as attachment"
#   - creates the folder Documents\Word to Gmail, which is where client.json goes
# Part 2 asks for administrator approval and then:
#   - copies the program to C:\Program Files\WordToGmail (only administrators can change files there)
#   - tells Windows that a mail program called "Word to Gmail" exists, and where its DLL is
#   - adds a Start menu shortcut and an entry under Settings > Apps so it can be removed
# Everything done here is undone by Uninstall.cmd.
param([switch]$Machine)

$ErrorActionPreference = 'Stop'
$source = $PSScriptRoot
$target = Join-Path $env:ProgramFiles 'WordToGmail'
$clientName = 'WordToGmail'
$powershell = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"

function Open-Registry($hive, $view) { [Microsoft.Win32.RegistryKey]::OpenBaseKey($hive, $view) }

try {
    if ([Environment]::Is64BitOperatingSystem -and -not [Environment]::Is64BitProcess) {
        throw 'Please start Install.cmd by double-clicking it in File Explorer.'
    }

    if (-not $Machine) {
        # ---------------- Part 1: as the user ----------------
        foreach ($file in 'WordToGmail.exe', 'x64\WordToGmailMapi.dll', 'x86\WordToGmailMapi.dll', 'uninstall.ps1', 'Uninstall.cmd') {
            if (-not (Test-Path (Join-Path $source $file))) { throw "The file $file is missing. Extract the whole zip file first, then run Install.cmd again." }
        }
        Write-Host 'Windows will now ask for permission to install. Choose Yes.'
        $arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$PSCommandPath`" -Machine"
        try { $elevated = Start-Process $powershell -ArgumentList $arguments -Verb RunAs -Wait -PassThru }
        catch { throw 'Installation was cancelled, nothing was changed.' }
        if ($elevated.ExitCode -ne 0) { throw 'Installation did not finish, see the other window for the reason.' }

        # Remember the current default mail program (so uninstalling can put it back), then switch.
        $user = Open-Registry CurrentUser Default
        $mail = $user.CreateSubKey('Software\Clients\Mail')
        $previous = [string]$mail.GetValue('')
        if ($previous -ne $clientName) {
            $user.CreateSubKey('Software\WordToGmail').SetValue('PreviousDefaultMail', $previous)
            $mail.SetValue('', $clientName)
        }

        # client.json (from Google Cloud) lives in Documents\Word to Gmail. If it was put next to
        # Install.cmd instead, copy it there; a file already in Documents is never overwritten.
        $documents = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Word to Gmail'
        New-Item -ItemType Directory -Force $documents | Out-Null
        if (-not (Test-Path "$documents\client.json") -and (Test-Path "$source\client.json")) {
            Copy-Item "$source\client.json" $documents
        }

        Write-Host ''
        Write-Host 'Installed. If Word is open, close it and open it again.'
        if (Test-Path "$documents\client.json") {
            Write-Host 'A small window will open: click "Sign in to Gmail" once.'
            Start-Process (Join-Path $target 'WordToGmail.exe')
        } else {
            Write-Host 'One step is left: put the client.json file from Google Cloud into this folder' -ForegroundColor Yellow
            Write-Host "  $documents" -ForegroundColor Yellow
            Write-Host 'then open "Word to Gmail" from the Start menu and click "Sign in to Gmail".' -ForegroundColor Yellow
            Start-Process explorer.exe $documents
        }
        exit 0
    }

    # ---------------- Part 2: as administrator ----------------
    New-Item -ItemType Directory -Force $target, "$target\x64", "$target\x86" | Out-Null
    try {
        Copy-Item "$source\WordToGmail.exe", "$source\uninstall.ps1", "$source\Uninstall.cmd" $target -Force
        Copy-Item "$source\x64\WordToGmailMapi.dll" "$target\x64" -Force
        Copy-Item "$source\x86\WordToGmailMapi.dll" "$target\x86" -Force
    } catch { throw "Could not copy the program files. Close Word (and any other Office program) and run Install.cmd again.`n$_" }
    if (Test-Path "$source\README.md") { Copy-Item "$source\README.md" $target -Force }
    Get-ChildItem $target -Recurse -File | Unblock-File

    # Register the mail program. 64-bit programs see the first view, 32-bit programs the second.
    if ([Environment]::Is64BitOperatingSystem) { $views = @{ Registry64 = 'x64'; Registry32 = 'x86' } } else { $views = @{ Default = 'x86' } }
    foreach ($view in $views.Keys) {
        $machineKey = Open-Registry LocalMachine $view
        $client = $machineKey.CreateSubKey("SOFTWARE\Clients\Mail\$clientName")
        $client.SetValue('', 'Word to Gmail')
        $client.SetValue('DLLPath', "$target\$($views[$view])\WordToGmailMapi.dll")

        # The switch programs look at to know that "send as attachment" is available at all.
        $messaging = $machineKey.CreateSubKey('SOFTWARE\Microsoft\Windows Messaging Subsystem')
        if ([string]$messaging.GetValue('MAPI') -ne '1') {
            $machineKey.CreateSubKey('SOFTWARE\WordToGmail').SetValue('PreviousMapiFlag', [string]$messaging.GetValue('MAPI'))
            $messaging.SetValue('MAPI', '1')
        }
    }

    # Start menu shortcut for signing in and out.
    $shortcut = (New-Object -ComObject WScript.Shell).CreateShortcut("$env:ProgramData\Microsoft\Windows\Start Menu\Programs\Word to Gmail.lnk")
    $shortcut.TargetPath = "$target\WordToGmail.exe"
    $shortcut.Description = 'Sign in or out of Gmail for sending documents from Word'
    $shortcut.Save()

    # Entry under Settings > Apps > Installed apps.
    $uninstall = (Open-Registry LocalMachine Default).CreateSubKey('SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\WordToGmail')
    $uninstall.SetValue('DisplayName', 'Word to Gmail')
    $uninstall.SetValue('DisplayVersion', (Get-Item "$target\WordToGmail.exe").VersionInfo.FileVersion)
    $uninstall.SetValue('DisplayIcon', "$target\WordToGmail.exe")
    $uninstall.SetValue('InstallLocation', $target)
    $uninstall.SetValue('UninstallString', "`"$target\Uninstall.cmd`"")
    $uninstall.SetValue('NoModify', 1, 'DWord')
    $uninstall.SetValue('NoRepair', 1, 'DWord')
    exit 0
}
catch {
    Write-Host ''
    Write-Host "NOT INSTALLED: $($_.Exception.Message)" -ForegroundColor Red
    if ($Machine) { Read-Host 'Press Enter to close' | Out-Null }
    exit 1
}
