$ErrorActionPreference = 'Stop'
if (-not $env:GITHUB_OUTPUT -or -not $env:RUNNER_TEMP) { throw 'Run on a GitHub Actions Windows runner.' }
$pf86 = ${env:ProgramFiles(x86)}
$vswhere = Join-Path $pf86 'Microsoft Visual Studio\Installer\vswhere.exe'
$msbuild = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -find 'MSBuild\Current\Bin\amd64\MSBuild.exe' | Select-Object -First 1
if (-not $msbuild -or -not (Test-Path -LiteralPath $msbuild -PathType Leaf)) { throw 'Visual Studio MSBuild x64 and the C++ x64 toolset are required.' }
$iscc = Join-Path $pf86 'Inno Setup 6\ISCC.exe'
if (-not (Test-Path -LiteralPath $iscc -PathType Leaf)) { throw 'Inno Setup is missing from the runner.' }
if ([version]([Diagnostics.FileVersionInfo]::GetVersionInfo($iscc).FileVersionRaw) -lt [version]'6.7') { throw 'Inno Setup 6.7 or newer is required.' }
$tlbexp = Join-Path $pf86 'Microsoft SDKs\Windows\v10.0A\bin\NETFX 4.8 Tools\x64\TlbExp.exe'
if (-not (Test-Path -LiteralPath $tlbexp -PathType Leaf)) { throw '.NET Framework 4.8 x64 TlbExp is missing.' }
$pia = Join-Path $pf86 'Microsoft Visual Studio\Shared\Visual Studio Tools for Office\PIA\Office15'
foreach ($file in 'Microsoft.Office.Interop.Word.dll','Microsoft.Office.Interop.PowerPoint.dll','Microsoft.Vbe.Interop.dll') {
    if (-not (Test-Path -LiteralPath (Join-Path $pia $file) -PathType Leaf)) { throw "Visual Studio Office 15 PIA not found: $file" }
}
$hhc = Join-Path $pf86 'HTML Help Workshop\hhc.exe'
if (-not (Test-Path -LiteralPath $hhc -PathType Leaf)) {
    # Microsoft's original URL returns 404. Use the archived original, pinned to its published package digest.
    $archiveUrl = 'https://web.archive.org/web/20200918004813id_/https://download.microsoft.com/download/0/A/9/0A939EF6-E31C-430F-A3DF-DFAE7960D564/htmlhelp.exe'
    $expected = 'b2b3140d42a818870c1ab13c1c7b8d4536f22bd994fa90aade89729a6009a3ae'
    $bootstrapper = Join-Path $env:RUNNER_TEMP 'vbai-htmlhelp.exe'
    $extractDir = Join-Path $env:RUNNER_TEMP 'vbai-html-help-workshop'
    Invoke-WebRequest -Uri $archiveUrl -OutFile $bootstrapper -TimeoutSec 90
    if ((Get-FileHash -LiteralPath $bootstrapper -Algorithm SHA256).Hash -ine $expected) { throw 'HTML Help Workshop archive hash mismatch.' }
    $sevenZip = Join-Path $env:ProgramFiles '7-Zip\7z.exe'
    if (-not (Test-Path -LiteralPath $sevenZip -PathType Leaf)) { throw '7-Zip is required to extract the verified compiler.' }
    & $sevenZip x -y "-o$extractDir" $bootstrapper
    if ($LASTEXITCODE -ne 0) { throw 'Could not extract HTML Help Workshop.' }
    # Older distributions can contain an inner CAB. Extract it without running legacy system installers.
    foreach ($cab in Get-ChildItem -LiteralPath $extractDir -Recurse -File -Filter '*.cab') {
        & $sevenZip x -y "-o$($cab.DirectoryName)" $cab.FullName
        if ($LASTEXITCODE -ne 0) { throw 'Could not extract an HTML Help Workshop cabinet.' }
    }
    $compiler = @(Get-ChildItem -LiteralPath $extractDir -Recurse -File -Filter 'hhc.exe')
    if ($compiler.Count -ne 1) { throw 'Expected exactly one hhc.exe in the verified archive.' }
    $hhc = $compiler[0].FullName
}
"msbuild=$msbuild","iscc=$iscc","hhc=$hhc" | Add-Content -LiteralPath $env:GITHUB_OUTPUT -Encoding utf8
Write-Host "MSBuild: $msbuild; Inno Setup: $iscc; HTML Help: $hhc"
