$ErrorActionPreference = 'Stop'
if (-not $env:RUNNER_TEMP) { throw 'The GitHub Actions runner temp directory is required.' }
$version = '6.7.1'
$uri = "https://github.com/jrsoftware/issrc/releases/download/is-6_7_1/innosetup-$version.exe"
$expectedHash = '4d11e8050b6185e0d49bd9e8cc661a7a59f44959a621d31d11033124c4e8a7b0'
$bootstrapper = Join-Path $env:RUNNER_TEMP "vbai-innosetup-$version.exe"
$destination = Join-Path $env:RUNNER_TEMP "vbai-inno-$version"
if (Test-Path -LiteralPath $destination) { throw "Choose a fresh Inno Setup directory: $destination" }
Invoke-WebRequest -Uri $uri -OutFile $bootstrapper -TimeoutSec 90
if ((Get-FileHash -LiteralPath $bootstrapper -Algorithm SHA256).Hash -ine $expectedHash) { throw 'Inno Setup installer hash mismatch.' }
if ((Get-AuthenticodeSignature -LiteralPath $bootstrapper).Status -ne 'Valid') { throw 'The pinned Inno Setup installer has no trusted signature.' }
$process = Start-Process -FilePath $bootstrapper -ArgumentList @('/VERYSILENT','/SUPPRESSMSGBOXES','/NORESTART','/SP-','/CURRENTUSER',"/DIR=`"$destination`"") -PassThru -Wait
$iscc = Join-Path $destination 'ISCC.exe'
if ($process.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $iscc -PathType Leaf)) { throw "Inno Setup $version installation failed (exit $($process.ExitCode))." }
$iscc
