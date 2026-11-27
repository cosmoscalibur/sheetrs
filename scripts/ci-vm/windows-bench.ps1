# Runs in the Windows machine: compiles the synthetic book that scripts/ci-vm.sh sent (C:\sheetrs\bench\) and runs it compiled
# and without compiling it, for three sets of inputs (`base`: the inputs of the book, `many`: every numeric input moved by
# 1 %, `all`: every formula calculated). Prints `label<TAB>wall_ms<TAB>peak_kib<TAB>exit` for each step and whether the four
# outputs of each set are the same bytes. The peak is the high-water mark of the working set, read while the process runs.
$ErrorActionPreference = 'Continue'
$env:PATH = "$env:USERPROFILE\.cargo\bin;$env:PATH"
$env:CARGO_TARGET_DIR = 'C:\sheetrs\target'
$env:CARGO_TERM_COLOR = 'never'
Set-Location 'C:\sheetrs\src'
cargo build --release --locked -p sheetrs-cli --bins
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
$sheetrs = 'C:\sheetrs\target\release\sheetrs.exe'
$work = 'C:\sheetrs\bench'
$book = "$work\sintetico.xlsx"
$now = '46000.5'

function Measure-Step($Label, $Exe, [string[]]$Arguments) {
    $info = New-Object Diagnostics.ProcessStartInfo
    $info.FileName = $Exe
    $info.Arguments = ($Arguments | ForEach-Object { if ($_ -match '\s') { '"' + $_ + '"' } else { $_ } }) -join ' '
    $info.UseShellExecute = $false
    $info.RedirectStandardError = $true
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $process = [Diagnostics.Process]::Start($info)
    $null = $process.Handle
    $errors = $process.StandardError.ReadToEndAsync()
    $peak = 0
    while (-not $process.WaitForExit(10)) {
        try { $process.Refresh(); $peak = [Math]::Max($peak, $process.PeakWorkingSet64) } catch { }
    }
    $clock.Stop()
    "{0}`t{1}`t{2}`t{3}" -f $Label, $clock.ElapsedMilliseconds, [int]($peak / 1024), $process.ExitCode
}

Measure-Step 'compile' $sheetrs @('compile', $book, '--now', $now, '-o', "$work\sintetico.exe")
$artifact = "$work\sintetico.exe"
& $artifact --manifest | Out-File -Encoding ascii "$work\sintetico.manifest.json"
foreach ($scenario in 'base', 'many', 'all') {
    $extra = @()
    if ($scenario -eq 'many') { $extra = @('--input', "$work\sintetico.many.inputs.json") }
    if ($scenario -eq 'all') { $extra = @('--all') }
    $common = @('--now', $now, '--seed', '7') + $extra
    Measure-Step "compiled_$scenario" $artifact ($common + @('--output', "$work\$scenario.compiled.json"))
    Measure-Step "runtime_$scenario" $sheetrs (@('run', $book, '--uncompiled', '--manifest-file', "$work\sintetico.manifest.json") + $common + @('--output', "$work\$scenario.runtime.json"))
    $same = (Get-FileHash "$work\$scenario.compiled.json").Hash -eq (Get-FileHash "$work\$scenario.runtime.json").Hash
    "same_$scenario`t$same"
}
