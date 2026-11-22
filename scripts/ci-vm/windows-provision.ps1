# Runs in the Windows machine, once per Rust version: the MSVC linker and the Rust toolchain of CI.
param([string]$RustVersion)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$work = 'C:\sheetrs'
New-Item -ItemType Directory -Force -Path $work | Out-Null
function Get-File($Uri, $OutFile) {
    for ($i = 1; ; $i++) {
        try { Invoke-WebRequest -UseBasicParsing $Uri -OutFile $OutFile; return }
        catch { if ($i -ge 5) { throw }; Write-Host "download failed ($i), retrying: $($_.Exception.Message)"; Start-Sleep 10 }
    }
}
$marker = "$work\provisioned-rust-$RustVersion"
if (Test-Path $marker) { Write-Host "already provisioned: Rust $RustVersion"; exit 0 }

$vswhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
$hasMsvc = (Test-Path $vswhere) -and (& $vswhere -products '*' -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath)
if (-not $hasMsvc) {
    Write-Host 'installing Visual Studio Build Tools (MSVC linker and Windows SDK)'
    Get-File https://aka.ms/vs/17/release/vs_BuildTools.exe "$work\vs_BuildTools.exe"
    $p = Start-Process -Wait -PassThru "$work\vs_BuildTools.exe" -ArgumentList @(
        '--quiet', '--wait', '--norestart', '--nocache',
        '--add', 'Microsoft.VisualStudio.Component.VC.Tools.x86.x64',
        '--add', 'Microsoft.VisualStudio.Component.Windows11SDK.22621')
    if ($p.ExitCode -notin 0, 3010) { throw "vs_BuildTools exited with $($p.ExitCode)" }
    Remove-Item "$work\vs_BuildTools.exe"
}

Write-Host "installing Rust $RustVersion"
$base = 'https://static.rust-lang.org/rustup/dist/x86_64-pc-windows-msvc'
Get-File "$base/rustup-init.exe" "$work\rustup-init.exe"
$expected = ((New-Object Net.WebClient).DownloadString("$base/rustup-init.exe.sha256") -split '\s+')[0]
if ((Get-FileHash "$work\rustup-init.exe" -Algorithm SHA256).Hash -ne $expected.ToUpper()) { throw 'rustup-init checksum mismatch' }
& "$work\rustup-init.exe" -y --no-modify-path --profile minimal --default-toolchain $RustVersion -c clippy -c rustfmt
if ($LASTEXITCODE -ne 0) { throw "rustup-init exited with $LASTEXITCODE" }
Remove-Item "$work\rustup-init.exe"
& "$env:USERPROFILE\.cargo\bin\rustc.exe" --version
Set-Content $marker (Get-Date -Format o)
