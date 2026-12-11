# Installs Word to Gmail for the person who runs it. Start it by double-clicking Install.cmd.
#
# No administrator rights are needed and nothing outside your own Windows account is changed:
#   - copies the program into Documents\Word to Gmail (client.json goes in that same folder)
#   - tells Windows, for your account only, that a mail program called "Word to Gmail" exists,
#     and makes it your default for "send as attachment" (your previous choice is remembered)
#   - adds a Start menu shortcut and an entry under Settings > Apps so it can be removed
# Everything done here is undone by Uninstall.cmd.

$ErrorActionPreference = 'Stop'
$source = $PSScriptRoot
$target = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Word to Gmail'
$clientName = 'WordToGmail'

# Word loads the DLL, so the DLL has to match Word: 64-bit or 32-bit. The answer is read
# from the first bytes of WINWORD.EXE itself.
function Get-WordArchitecture {
    foreach ($view in 'Registry64', 'Registry32') {
        $key = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', $view).OpenSubKey('SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe')
        if (-not $key) { continue }
        $path = [string]$key.GetValue('')
        if (-not $path -or -not (Test-Path -LiteralPath $path)) { continue }
        $bytes = New-Object byte[] 4096
        $stream = [IO.File]::OpenRead($path)
        try { [void]$stream.Read($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
        $machine = [BitConverter]::ToUInt16($bytes, [BitConverter]::ToInt32($bytes, 0x3C) + 4)
        if ($machine -eq 0x14C) { return 'x86' } else { return 'x64' }
    }
    return $null
}

try {
    foreach ($file in 'WordToGmail.exe', 'x64\WordToGmailMapi.dll', 'x86\WordToGmailMapi.dll', 'uninstall.ps1', 'Uninstall.cmd') {
        if (-not (Test-Path (Join-Path $source $file))) { throw "The file $file is missing. Extract the whole zip file first, then run Install.cmd again." }
    }

    $architecture = Get-WordArchitecture
    if (-not $architecture) {
        $architecture = if ([Environment]::Is64BitOperatingSystem) { 'x64' } else { 'x86' }
        Write-Host "Microsoft Word was not found on this PC. Installing anyway, for $architecture Word." -ForegroundColor Yellow
    }

    # Copy the program. (Skipped when the zip was extracted straight into Documents\Word to Gmail.)
    New-Item -ItemType Directory -Force $target, "$target\x64", "$target\x86" | Out-Null
    if ((Resolve-Path $source).Path.TrimEnd('\') -ne (Resolve-Path $target).Path.TrimEnd('\')) {
        try {
            Copy-Item "$source\WordToGmail.exe", "$source\uninstall.ps1", "$source\Uninstall.cmd" $target -Force
            Copy-Item "$source\x64\WordToGmailMapi.dll" "$target\x64" -Force
            Copy-Item "$source\x86\WordToGmailMapi.dll" "$target\x86" -Force
        } catch { throw "Could not copy the program files. Close Word (and any other Office program) and run Install.cmd again.`n$_" }
        if (Test-Path "$source\README.md") { Copy-Item "$source\README.md" $target -Force }
        # A client.json left next to Install.cmd is brought along; one already in place is never overwritten.
        if (-not (Test-Path "$target\client.json") -and (Test-Path "$source\client.json")) { Copy-Item "$source\client.json" $target }
    }
    Get-ChildItem $target -Recurse -File | Unblock-File

    # Register the mail program for this Windows account.
    $user = [Microsoft.Win32.Registry]::CurrentUser
    $client = $user.CreateSubKey("Software\Clients\Mail\$clientName")
    $client.SetValue('', 'Word to Gmail')
    $client.SetValue('DLLPath', "$target\$architecture\WordToGmailMapi.dll")

    # Remember the current default mail program (so uninstalling can put it back), then switch.
    $mail = $user.CreateSubKey('Software\Clients\Mail')
    $previous = [string]$mail.GetValue('')
    if ($previous -ne $clientName) {
        $user.CreateSubKey('Software\WordToGmail').SetValue('PreviousDefaultMail', $previous)
        $mail.SetValue('', $clientName)
    }

    # Start menu shortcut for signing in and out.
    $shortcut = (New-Object -ComObject WScript.Shell).CreateShortcut((Join-Path ([Environment]::GetFolderPath('Programs')) 'Word to Gmail.lnk'))
    $shortcut.TargetPath = "$target\WordToGmail.exe"
    $shortcut.Description = 'Sign in or out of Gmail for sending documents from Word'
    $shortcut.Save()

    # Entry under Settings > Apps > Installed apps.
    $uninstall = $user.CreateSubKey('Software\Microsoft\Windows\CurrentVersion\Uninstall\WordToGmail')
    $uninstall.SetValue('DisplayName', 'Word to Gmail')
    $uninstall.SetValue('DisplayVersion', (Get-Item "$target\WordToGmail.exe").VersionInfo.FileVersion)
    $uninstall.SetValue('DisplayIcon', "$target\WordToGmail.exe")
    $uninstall.SetValue('InstallLocation', $target)
    $uninstall.SetValue('UninstallString', "`"$target\Uninstall.cmd`"")
    $uninstall.SetValue('NoModify', 1, 'DWord')
    $uninstall.SetValue('NoRepair', 1, 'DWord')

    Write-Host ''
    Write-Host "Installed in $target (for $architecture Word)."
    Write-Host 'If Word is open, close it and open it again.'
    if (Test-Path "$target\client.json") {
        Write-Host 'A small window will open: click "Sign in to Gmail" once.'
        Start-Process "$target\WordToGmail.exe"
    } else {
        Write-Host 'One step is left: put the client.json file from Google Cloud into that folder,' -ForegroundColor Yellow
        Write-Host 'then open "Word to Gmail" from the Start menu and click "Sign in to Gmail".' -ForegroundColor Yellow
        Start-Process explorer.exe $target
    }
    exit 0
}
catch {
    Write-Host ''
    Write-Host "NOT INSTALLED: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
