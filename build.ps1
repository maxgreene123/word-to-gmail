# Builds everything into .\dist and runs the tests.
# Needs only "Visual Studio Build Tools" (C++ tools, Windows SDK, C# compiler, .NET Framework 4.8 targeting pack).
# Nothing is downloaded: there are no third-party packages.
param([switch]$Zip)

$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$dist = Join-Path $root 'dist'
$obj = Join-Path $root 'obj'

$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
if (-not (Test-Path $vswhere)) { throw 'Visual Studio Build Tools are not installed.' }
$vs = & $vswhere -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
if (-not $vs) { throw 'The Visual Studio C++ build tools are not installed.' }
$vcvars = Join-Path $vs 'VC\Auxiliary\Build\vcvarsall.bat'
$csc = Join-Path $vs 'MSBuild\Current\Bin\Roslyn\csc.exe'
$framework = "${env:ProgramFiles(x86)}\Reference Assemblies\Microsoft\Framework\.NETFramework\v4.8"
foreach ($needed in $vcvars, $csc, "$framework\mscorlib.dll") {
    if (-not (Test-Path $needed)) { throw "Missing build tool: $needed" }
}

Remove-Item $dist, $obj -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force "$dist\x64", "$dist\x86", "$obj\x64", "$obj\x86" | Out-Null

# --- The DLL that Word loads, once for 64-bit Office and once for 32-bit Office ---
foreach ($arch in 'x64', 'x86') {
    $compile = @(
        'cl', '/nologo', '/W4', '/WX', '/O1', '/MT', '/GS', '/guard:cf', '/Brepro', '/LD',
        "`"$root\mapi\WordToGmailMapi.c`"",
        "/Fo`"$obj\$arch\\`"", "/Fe`"$dist\$arch\WordToGmailMapi.dll`"",
        '/link', "/DEF:`"$root\mapi\WordToGmailMapi.def`"", "/IMPLIB:`"$obj\$arch\WordToGmailMapi.lib`"",
        '/DYNAMICBASE', '/NXCOMPAT', '/guard:cf', '/CETCOMPAT', '/Brepro', '/RELEASE',
        'kernel32.lib', 'shell32.lib', 'ole32.lib', 'bcrypt.lib'
    ) -join ' '
    $harness = "cl /nologo /W4 /WX `"$root\tests\MapiHarness.c`" /Fo`"$obj\$arch\\`" /Fe`"$obj\$arch\MapiHarness.exe`""
    cmd /c "`"$vcvars`" $arch >nul 2>&1 && $compile && $harness"
    if ($LASTEXITCODE -ne 0) { throw "Building the $arch DLL failed." }
}

# --- WordToGmail.exe (.NET Framework 4.8, part of Windows 10 and 11) ---
$references = 'mscorlib', 'System', 'System.Core', 'System.Net.Http', 'System.Web.Extensions',
    'System.Security', 'System.Numerics', 'System.Windows.Forms', 'System.Drawing' | ForEach-Object { "/reference:$framework\$_.dll" }
$common = @('/nologo', '/noconfig', '/nostdlib+', '/optimize+', '/deterministic+', '/warnaserror+', '/platform:anycpu', '/codepage:65001') + $references
$appSources = (Get-ChildItem "$root\app\*.cs").FullName

& $csc @common /target:winexe "/win32manifest:$root\app\app.manifest" "/out:$dist\WordToGmail.exe" $appSources
if ($LASTEXITCODE -ne 0) { throw 'Building WordToGmail.exe failed.' }

# --- Tests: the same source files plus tests\Tests.cs ---
& $csc @common /target:exe /main:WordToGmail.Tests.Tests "/out:$obj\WordToGmailTests.exe" $appSources "$root\tests\Tests.cs"
if ($LASTEXITCODE -ne 0) { throw 'Building the tests failed.' }
& "$obj\WordToGmailTests.exe"
if ($LASTEXITCODE -ne 0) { throw 'Tests failed.' }

# --- Tests for the DLL: a test program calls it like Word would, with a stand-in for WordToGmail.exe ---
$layout = Join-Path $obj 'layout'
New-Item -ItemType Directory -Force $layout | Out-Null
& $csc @common /target:winexe "/out:$layout\WordToGmail.exe" "$root\tests\HelperStub.cs"
if ($LASTEXITCODE -ne 0) { throw 'Building the stand-in helper failed.' }
foreach ($arch in 'x64', 'x86') {
    New-Item -ItemType Directory -Force "$layout\$arch" | Out-Null
    Copy-Item "$dist\$arch\WordToGmailMapi.dll" "$layout\$arch"
    & "$root\tests\Test-Dll.ps1" -Layout $layout -Arch $arch -Harness "$obj\$arch\MapiHarness.exe"
    if ($LASTEXITCODE -ne 0) { throw "DLL tests failed ($arch)." }
}

# Exactly these files go into the download; nothing else that happens to be lying around.
foreach ($file in 'install\Install.cmd', 'install\install.ps1', 'install\Uninstall.cmd', 'install\uninstall.ps1', 'README.md') {
    Copy-Item -LiteralPath (Join-Path $root $file) -Destination $dist
}

if ($Zip) {
    $zipPath = Join-Path $root 'WordToGmail.zip'
    Remove-Item $zipPath -ErrorAction SilentlyContinue
    # A client.json belongs to one person's Google Cloud project and must never be shipped,
    # even if one was dropped into .\dist while testing.
    $contents = Get-ChildItem $dist | Where-Object { $_.Name -notlike 'client*.json' }
    Compress-Archive -Path $contents.FullName -DestinationPath $zipPath
    "SHA-256 of WordToGmail.zip: " + (Get-FileHash $zipPath -Algorithm SHA256).Hash
}
"Build finished: $dist"
