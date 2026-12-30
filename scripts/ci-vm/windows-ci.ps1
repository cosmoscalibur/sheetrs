# Runs in the Windows machine: the steps of the check job of .github/workflows/ci.yml, in the same order,
# on the tree that scripts/ci-vm.sh copied to C:\sheetrs\src. Build output lives in C:\sheetrs\target.
$ErrorActionPreference = 'Continue'
$env:PATH = "$env:USERPROFILE\.cargo\bin;$env:PATH"
$env:CARGO_TARGET_DIR = 'C:\sheetrs\target'
$env:CARGO_TERM_COLOR = 'never'
Set-Location 'C:\sheetrs\src'
$steps = @(
    @('cargo', 'fmt', '--all', '--check'),
    @('cargo', 'clippy', '--locked', '--workspace', '--exclude', 'sheetrs-py', '--all-targets', '--', '-D', 'warnings'),
    @('cargo', 'test', '--locked', '--workspace', '--exclude', 'sheetrs-py', '--no-fail-fast')
)
foreach ($s in $steps) {
    Write-Host "::: $($s -join ' ')"
    & $s[0] $s[1..($s.Length - 1)]
    if ($LASTEXITCODE -ne 0) { Write-Host "::: FAILED ($LASTEXITCODE): $($s -join ' ')"; exit $LASTEXITCODE }
}
Write-Host '::: all steps passed'
exit 0
