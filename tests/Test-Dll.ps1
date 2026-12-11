# Checks the DLL that Word loads, without Word and without Gmail.
# -Layout is a folder laid out like the installed program, but with a stand-in WordToGmail.exe
# (tests\HelperStub.cs) that only records how it was started:
#     <Layout>\WordToGmail.exe
#     <Layout>\<Arch>\WordToGmailMapi.dll
param([string]$Layout, [string]$Arch, [string]$Harness)

$ErrorActionPreference = 'Stop'
$script:failures = 0
function Check($condition, $what) { if (-not $condition) { $script:failures++; Write-Host "  failed: $what" } }
function Read-Utf8($path) { if (Test-Path -LiteralPath $path) { [IO.File]::ReadAllText($path, [Text.Encoding]::UTF8) } else { $null } }
function Get-Names($folder) { (Get-ChildItem -LiteralPath $folder -Name) -join '|' }

$outbox = Join-Path $env:LOCALAPPDATA 'WordToGmail\outbox'
$sample = Join-Path $Layout 'sample file.docx'
[IO.File]::WriteAllBytes($sample, [byte[]](1..200))
Remove-Item "$Layout\started-*.txt" -ErrorAction SilentlyContinue

& $Harness "$Layout\$Arch\WordToGmailMapi.dll" $sample
Check ($LASTEXITCODE -eq 0) "the harness reported a problem (exit code $LASTEXITCODE)"

# The DLL starts the helper without waiting for it, so give the five stand-ins a moment.
$deadline = (Get-Date).AddSeconds(30)
do {
    $started = @(Get-ChildItem "$Layout\started-*.txt")
    if ($started.Count -ge 5) { break }
    Start-Sleep -Milliseconds 200
} while ((Get-Date) -lt $deadline)
Check ($started.Count -eq 5) "expected the helper to be started 5 times, saw $($started.Count)"

$folders = @{}
foreach ($file in $started) {
    $arguments = [IO.File]::ReadAllText($file.FullName).Split("`t")
    Check ($arguments.Count -eq 2 -and $arguments[0] -eq '--send') "helper arguments were: $arguments"
    $folder = $arguments[1]
    Check ((Split-Path $folder -Parent) -eq $outbox) "folder is not directly inside the outbox: $folder"
    Check ((Split-Path $folder -Leaf) -match '^[0-9a-f]{16}$') "folder name is not 16 random hex digits: $folder"
    $folders[(Read-Utf8 "$folder\subject.txt")] = $folder
}

$e = [string][char]0xE9
$u = [string][char]0xFC

# 1. Unicode call
$w = $folders["case-w $u  Bcc: injected@example.com`n"]
Check $w 'the Unicode request was not found (line breaks in the subject must become spaces)'
if ($w) {
    Check ((Read-Utf8 "$w\body.txt") -ceq "Hello`r`nWorld $e") 'body text'
    Check ((Read-Utf8 "$w\to.txt") -ceq "anna@example.com`n") 'to.txt'
    Check ((Read-Utf8 "$w\cc.txt") -ceq "SMTP:bob@example.com`n") 'cc.txt'
    Check ((Read-Utf8 "$w\bcc.txt") -ceq "carol@example.com`n") 'bcc.txt'
    Check ((Get-Names "$w\a0") -ceq "Contrat ${e}t$e _final__.docx") "a0 holds: $(Get-Names "$w\a0")"
    Check ((Get-Names "$w\a1") -ceq 'sample file.docx') "a1 holds: $(Get-Names "$w\a1")"
    Check ((Get-Names "$w\a2") -ceq '_UL .txt') "a2 holds: $(Get-Names "$w\a2")"
    Check (-not (Test-Path "$w\a3")) 'unexpected fourth attachment'
    $copy = Join-Path "$w\a0" (Get-Names "$w\a0")
    Check ((Get-FileHash -LiteralPath $copy).Hash -eq (Get-FileHash -LiteralPath $sample).Hash) 'the copied attachment differs from the original'
}

# 2. Non-Unicode call
$a = $folders["case-a`n"]
Check $a 'the non-Unicode request was not found'
if ($a) {
    Check ((Read-Utf8 "$a\body.txt") -ceq 'ansi body') 'non-Unicode body text'
    Check ((Read-Utf8 "$a\to.txt") -ceq "dave@example.com`n") 'non-Unicode to.txt'
    Check ((Get-Names "$a\a0") -ceq 'ansi name.pdf') "non-Unicode a0 holds: $(Get-Names "$a\a0")"
}

# 2b. Non-Unicode call carrying UTF-8, which is what Word really sends
$dash = [string][char]0x2013
$w8 = $folders["case-u M${e}moire $dash x`n"]
Check $w8 'the UTF-8 request was not found (UTF-8 text must be read as UTF-8)'
if ($w8) { Check ((Get-Names "$w8\a0") -ceq "M${e}moire $dash final.docx") "UTF-8 a0 holds: $(Get-Names "$w8\a0")" }

# 2c. Non-Unicode call in the system code page (e-acute as the byte E9)
$accent = [Text.Encoding]::Default.GetString([byte[]](0xE9))
$l = $folders["case-l caf$accent`n"]
Check $l 'the code-page request was not found (text that is not UTF-8 must be read in the system code page)'
if ($l) { Check ((Get-Names "$l\a0") -ceq "caf$accent.docx") "code-page a0 holds: $(Get-Names "$l\a0")" }

# 3. MAPISendDocuments
$d = $folders["`n"]
Check $d 'the MAPISendDocuments request was not found'
if ($d) {
    Check ((Get-Names "$d\a0") -ceq 'one.docx') "documents a0 holds: $(Get-Names "$d\a0")"
    Check ((Get-Names "$d\a1") -ceq 'two.docx') "documents a1 holds: $(Get-Names "$d\a1")"
}

# 4. A failed request must leave nothing in the outbox.
$leftover = Get-ChildItem $outbox -Directory | Where-Object { (Read-Utf8 "$($_.FullName)\subject.txt") -like 'case-missing*' }
Check (-not $leftover) 'the failed request left a folder behind'

foreach ($folder in $folders.Values) { Remove-Item -LiteralPath $folder -Recurse -Force }
Remove-Item "$Layout\started-*.txt"

if ($script:failures) { Write-Host "FAIL  DLL ($Arch)"; exit 1 }
Write-Host "ok    DLL ($Arch)"
exit 0
