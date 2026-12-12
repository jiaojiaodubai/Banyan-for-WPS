<#
.SYNOPSIS
    Word (VBA) side of the cross-host consistency harness.

.DESCRIPTION
    Opens a throwaway Word document through COM, imports the Banyan VBA source
    modules from the Word VBA front-end repo plus test\consistency\word-scenario.bas,
    runs RunConsistencyScenario (scenarios A-E), writes the normalized field JSON
    and closes everything again without saving.

    The scenario inputs are read by the VBA module from
    test\consistency\scenario-data.json, the same file the WPS side imports, so
    both hosts build their fields from identical data.

    Safety:
      * only WINWORD processes that did not exist before this script are killed;
      * a watchdog helper process force-closes those processes if the COM call
        hangs (e.g. a modal VBA compile-error dialog), so a broken scenario can
        never leave Word suspended forever;
      * the finally block always closes the document (no save), quits Word and
        releases the COM object.

.PARAMETER OutputPath
    JSON output path. Defaults to test\consistency\out\word-fields.json.

.PARAMETER WordRepoRoot
    Path to the Word VBA front-end repo (VBA sources + VbeEncodingHelpers.ps1).
    Defaults to the sibling submodule `integrations/Banyan-for-Word-VBA` in the
    Banyan plugin workspace.

.PARAMETER RunTimeoutSeconds
    Hard limit for the COM run before the watchdog kills the automation Word.
    A healthy run takes well under a minute; the default is deliberately loose.

.EXAMPLE
    pwsh -NoProfile -ExecutionPolicy Bypass -File .\test\consistency\run-word.ps1
#>
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path $PSScriptRoot "out\word-fields.json"),
    [string]$WordRepoRoot = "",
    [int]$RunTimeoutSeconds = 240
)

$ErrorActionPreference = "Stop"

# --- Validate inputs -------------------------------------------------------
if ([string]::IsNullOrWhiteSpace($WordRepoRoot)) {
    $siblingRepo = Join-Path $PSScriptRoot "..\..\..\Banyan-for-Word-VBA"
    $WordRepoRoot = (Resolve-Path -LiteralPath $siblingRepo).Path
}
$helperPath = Join-Path $WordRepoRoot "VbeEncodingHelpers.ps1"
if (-not (Test-Path -LiteralPath $helperPath)) {
    throw "VbeEncodingHelpers.ps1 not found under '$WordRepoRoot'. Pass -WordRepoRoot <path-to-Banyan-for-Word-VBA>."
}
. $helperPath

$scenarioDataPath = Join-Path $PSScriptRoot "scenario-data.json"
$scenarioModulePath = Join-Path $PSScriptRoot "word-scenario.bas"
foreach ($requiredPath in @($scenarioDataPath, $scenarioModulePath)) {
    if (-not (Test-Path -LiteralPath $requiredPath)) {
        throw "Required consistency file not found: $requiredPath"
    }
}

$outputDirectory = Split-Path -Parent $OutputPath
if (-not [string]::IsNullOrEmpty($outputDirectory) -and -not (Test-Path -LiteralPath $outputDirectory)) {
    New-Item -ItemType Directory -Path $outputDirectory | Out-Null
}
if (Test-Path -LiteralPath $OutputPath) {
    Remove-Item -LiteralPath $OutputPath -Force
}

$importRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("banyan-consistency-import-" + [System.Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $importRoot | Out-Null

# Modules that the scenario depends on. The list mirrors test\Run-Tests.ps1 in
# the Word repo (the VBA project compiles as a whole, so the full set is
# imported even though scenarios A-E only call a few entry points).
$srcFiles = @(
    "src\Dictionary.cls",
    "src\JsonConverter.bas",
    "src\modJson.bas",
    "src\modDict.bas",
    "src\modI10n.bas",
    "src\modDiagnostics.bas",
    "src\modShell.bas",
    "src\modHttp.bas",
    "src\modProgress.bas",
    "src\modField.bas",
    "src\modChapterBreak.bas",
    "src\modPreference.bas",
    "src\modCitation.bas",
    "src\modBibliography.bas",
    "src\modRefresh.bas",
    "src\modConvert.bas",
    "src\modFinalize.bas",
    "src\modBusinessLogic.bas",
    "src\modAutomation.bas",
    "src\modRibbonCallbacks.bas",
    "src\modTest.bas"
)

function Import-VbaFile([string]$sourcePath, [string]$moduleName = "") {
    $fileName = [System.IO.Path]::GetFileName($sourcePath)
    $targetPath = Join-Path $script:importRoot $fileName
    $text = Get-VbeImportText $sourcePath
    if ($sourcePath.EndsWith(".bas") -and $text -notmatch "Attribute VB_Name") {
        if ([string]::IsNullOrEmpty($moduleName)) {
            $moduleName = [System.IO.Path]::GetFileNameWithoutExtension($sourcePath)
        }
        $text = "Attribute VB_Name = `"$moduleName`"`r`n" + $text
    }
    # Debug configuration on purpose: DiagnosticsReraiseIfDev then surfaces
    # swallowed business errors as loud COM failures instead of silent no-ops.
    if ($fileName -eq "modTest.bas") {
        $text = Set-VbeDevModeConstant $text $true
    }
    Write-VbeImportText $targetPath $text
    $script:vbProject.VBComponents.Import($targetPath) | Out-Null
}

# --- Watchdog: never let a modal VBA dialog suspend Word forever -----------
$watchdogDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ("banyan-consistency-watchdog-" + [System.Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $watchdogDirectory | Out-Null
$watchdogPidFile = Join-Path $watchdogDirectory "word-pids.txt"
$watchdogScriptPath = Join-Path $watchdogDirectory "watchdog.ps1"
$watchdogSource = @'
param([int]$TimeoutSeconds, [string]$PidFile)
Start-Sleep -Seconds $TimeoutSeconds
$idLines = @(Get-Content -LiteralPath $PidFile -ErrorAction SilentlyContinue)
foreach ($idLine in $idLines) {
    $targetId = 0
    if ([int]::TryParse([string]$idLine, [ref]$targetId) -and $targetId -gt 0) {
        Stop-Process -Id $targetId -Force -ErrorAction SilentlyContinue
    }
}
'@
Set-Content -LiteralPath $watchdogScriptPath -Value $watchdogSource -Encoding UTF8

$watchdogProcess = $null
$word = $null
$document = $null
$jsonText = $null
$script:importRoot = $importRoot
$preExistingWordPids = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

function Get-NewWordPids {
    $currentWordPids = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    return @($currentWordPids | Where-Object { $_ -notin $preExistingWordPids })
}

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0

    $document = $word.Documents.Add()
    $document.Content.Text = "Banyan consistency fixture. "
    $script:vbProject = $document.VBProject

    foreach ($relativePath in $srcFiles) {
        Import-VbaFile (Join-Path $WordRepoRoot $relativePath)
    }
    # VBA module names must be valid identifiers; the checked-in file name keeps
    # the hyphen for readability, the imported module is named explicitly.
    Import-VbaFile $scenarioModulePath "modConsistencyScenario"

    # Record the automation Word pid, then arm the watchdog before running.
    $newWordPids = @()
    for ($attempt = 0; $attempt -lt 30 -and $newWordPids.Count -eq 0; $attempt++) {
        Start-Sleep -Milliseconds 200
        $newWordPids = Get-NewWordPids
    }
    Set-Content -LiteralPath $watchdogPidFile -Value ($newWordPids -join "`r`n") -Encoding ASCII
    $watchdogProcess = Start-Process -FilePath (Get-Process -Id $PID).Path `
        -ArgumentList @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
        "-File", "`"$watchdogScriptPath`"", "-TimeoutSeconds", $RunTimeoutSeconds,
        "-PidFile", "`"$watchdogPidFile`"") `
        -WindowStyle Hidden -PassThru

    Write-Host "Running scenarios A-G in Word $($word.Version) ..."
    $jsonText = $word.Run("modConsistencyScenario.RunConsistencyScenario", $OutputPath, $scenarioDataPath)
    if ([string]::IsNullOrWhiteSpace([string]$jsonText)) {
        throw "RunConsistencyScenario returned no JSON (see Word error description above)."
    }
}
catch {
    Write-Host ("WORD SIDE FAILED: " + $_.Exception.Message)
    throw
}
finally {
    if ($watchdogProcess) {
        try { Stop-Process -Id $watchdogProcess.Id -Force -ErrorAction SilentlyContinue } catch {}
    }

    # Close the throwaway document without saving, then quit Word.
    try {
        if ($word -and $word.Documents.Count -gt 0) {
            while ($word.Documents.Count -gt 0) {
                $word.Documents.Item(1).Close(0) | Out-Null
            }
        }
    }
    catch {
        Write-Host ("Document close failed (will force-close the automation instance): " + $_.Exception.Message)
    }
    try {
        if ($word) { $word.Quit() }
    }
    catch {
        Write-Host ("Word quit failed (will force-close the automation instance): " + $_.Exception.Message)
    }
    try {
        if ($word) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    }
    catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    # Give a gracefully quitting Word a moment to actually exit before deciding
    # it is stuck (a modal dialog or busy COM state keeps it alive).
    for ($waitRound = 0; $waitRound -lt 24; $waitRound++) {
        if (@(Get-NewWordPids).Count -eq 0) { break }
        Start-Sleep -Milliseconds 250
    }

    # Only kill automation instances that appeared while this script ran. A
    # modal VBA compile-error dialog blocks Quit(); without this the process
    # would stay alive and hold the VBProject.
    $leftoverWordPids = @(Get-NewWordPids)
    foreach ($wordPid in $leftoverWordPids) {
        Stop-Process -Id $wordPid -Force -ErrorAction SilentlyContinue
    }
    if ($leftoverWordPids.Count -gt 0) {
        Write-Host ("Forced close of automation Word process(es): " + ($leftoverWordPids -join ", "))
        Start-Sleep -Milliseconds 500
    }

    Remove-Item -Recurse -Force $importRoot -ErrorAction SilentlyContinue
    Remove-Item -Recurse -Force $watchdogDirectory -ErrorAction SilentlyContinue
}

# --- Validate and summarize output ----------------------------------------
if (-not (Test-Path -LiteralPath $OutputPath)) {
    throw "Word scenario finished but produced no output file: $OutputPath"
}
$rawOutput = [System.IO.File]::ReadAllText($OutputPath, [System.Text.Encoding]::UTF8)
$rawOutput = $rawOutput.TrimStart([char]0xFEFF)
if ($rawOutput.Length -eq 0) {
    throw "Word scenario output is empty: $OutputPath"
}

try {
    $parsedOutput = $rawOutput | ConvertFrom-Json
}
catch {
    throw "Word scenario output is not valid JSON ($OutputPath): $($_.Exception.Message)"
}

$scenarioCount = @($parsedOutput.scenarios).Count
$fieldCount = 0
foreach ($scenario in @($parsedOutput.scenarios)) {
    $fieldCount += @($scenario.fields).Count
}

Write-Host ("Word side OK: {0} scenario(s), {1} field record(s) -> {2}" -f $scenarioCount, $fieldCount, (Resolve-Path -LiteralPath $OutputPath).Path)
Write-Host "Next: run the WPS side (see test\consistency\README.md), then:"
Write-Host ("  node test\consistency\compare.mjs --word `"{0}`" --wps `"<wps-fields.json>`"" -f (Resolve-Path -LiteralPath $OutputPath).Path)
