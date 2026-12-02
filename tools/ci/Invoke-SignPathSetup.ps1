[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][ValidateSet('PrepareUninstaller','AssembleSetup','Verify')][string]$Stage,
    [Parameter(Mandatory=$true)][ValidatePattern('^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$')][string]$Version,
    [Parameter(Mandatory=$true)][string]$WorkDirectory,
    [string]$PackageDirectory,
    [string]$CompilerPath,
    [string]$ExpectedPublisher = 'SignPath Foundation'
)
$ErrorActionPreference = 'Stop'
$work = [IO.Path]::GetFullPath($WorkDirectory)
$cache = Join-Path $work 'inno-cache'
$signInputs = Join-Path $work 'input'
$signed = Join-Path $work 'signed'
$installerName = 'VBAi-Setup-win-x64.exe'
$receiptPath = Join-Path $work 'uninstaller-name.txt'
$inno = Join-Path $PSScriptRoot '..\installer\VBAi.iss'
function Get-Sha256([string]$Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant() }
function Assert-Signature([string]$Path) {
    $sig = Get-AuthenticodeSignature -LiteralPath $Path
    if ($sig.Status -ne 'Valid' -or $sig.SignatureType -ne 'Authenticode' -or -not $sig.TimeStamperCertificate) {
        throw "Expected a trusted, timestamped embedded Authenticode signature: $Path ($($sig.Status))"
    }
    $publisher = $sig.SignerCertificate.GetNameInfo([Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false)
    if ($publisher -cne $ExpectedPublisher) { throw "Unexpected publisher for ${Path}: $publisher" }
    return $sig
}
function Assert-Metadata([string]$Path) {
    $info = [Diagnostics.FileVersionInfo]::GetVersionInfo($Path)
    # Inno's version resource uses space-padded fields.
    $padding = [char[]]@(' ', [char]0)
    $name = ([string]$info.ProductName).TrimEnd($padding)
    $productVersion = ([string]$info.ProductVersion).TrimEnd($padding)
    if ($name -cne 'VBAi' -or $productVersion -cne $Version) {
        throw "Unexpected VBAi product metadata: $Path ($name, $productVersion)"
    }
}
function Invoke-Inno([string]$Output) {
    if (-not $PackageDirectory -or -not $CompilerPath) { throw 'Inno Setup and the validated package directory are required.' }
    $package = (Resolve-Path -LiteralPath $PackageDirectory).Path
    $compiler = (Resolve-Path -LiteralPath $CompilerPath).Path
    if (Test-Path -LiteralPath $Output) { throw "Output already exists: $Output" }
    $buildArgs = @("/DProductVersion=$Version", "/DPackageDirectory=$package", "/DSetupOutputDirectory=$Output", "/DSignPathUninstallerDirectory=$cache", $inno)
    & $compiler @buildArgs | Out-Host
    return $LASTEXITCODE
}
function Read-UninstallerName {
    $name = [IO.File]::ReadAllText($receiptPath).Trim()
    if ($name -notmatch '^uninst-[a-zA-Z0-9_.-]+\.(e32|e64|exe)$' -or [IO.Path]::GetFileName($name) -ne $name) { throw 'Invalid Inno uninstaller filename.' }
    return $name
}

switch ($Stage) {
    'PrepareUninstaller' {
        if (Test-Path -LiteralPath $work) { throw 'Choose a fresh SignPath staging directory.' }
        New-Item -ItemType Directory -Path $cache,(Join-Path $signInputs 'uninstaller') | Out-Null
        $probeOutput = Join-Path $work 'probe-setup'
        $code = Invoke-Inno $probeOutput
        $binaries = @(Get-ChildItem -LiteralPath $cache -File | Where-Object { $_.Name -match '^uninst-[a-zA-Z0-9_.-]+\.(e32|e64|exe)$' })
        # Inno stops and leaves an unsigned cache entry when external signing is required.
        if ($code -ne 2 -or $binaries.Count -ne 1 -or (Test-Path -LiteralPath (Join-Path $probeOutput $installerName))) {
            throw "Inno did not produce the expected standalone unsigned uninstaller (exit $code)."
        }
        $uninstaller = $binaries[0]
        $candidate = Join-Path $signInputs 'uninstaller\VBAi-Uninstaller.exe'
        Copy-Item -LiteralPath $uninstaller.FullName -Destination $candidate
        Assert-Metadata $candidate
        if ((Get-AuthenticodeSignature -LiteralPath $candidate).Status -ne 'NotSigned') { throw 'Expected an unsigned uninstaller.' }
        [IO.File]::WriteAllText($receiptPath, $uninstaller.Name)
        Write-Host 'Inno produced the expected standalone unsigned uninstaller.'
    }
    'AssembleSetup' {
        $name = Read-UninstallerName
        $signedUninstaller = Join-Path $signed 'uninstaller\VBAi-Uninstaller.exe'
        Assert-Metadata $signedUninstaller
        $null = Assert-Signature $signedUninstaller
        $cached = Join-Path $cache $name
        Copy-Item -LiteralPath $signedUninstaller -Destination $cached -Force
        $setupOutput = Join-Path $work 'assembly'
        $code = Invoke-Inno $setupOutput
        if ($code -ne 0) { throw "Inno packaging with the signed uninstaller failed (exit $code)." }
        if ((Get-Sha256 $cached) -cne (Get-Sha256 $signedUninstaller)) { throw 'The validated uninstaller cache entry changed during assembly.' }
        $setup = Join-Path $setupOutput $installerName
        Assert-Metadata $setup
        if ((Get-AuthenticodeSignature -LiteralPath $setup).Status -ne 'NotSigned') { throw 'Expected an unsigned outer Setup before submission.' }
        $setupInput = Join-Path $signInputs 'setup'
        New-Item -ItemType Directory -Path $setupInput | Out-Null
        Copy-Item -LiteralPath $setup -Destination (Join-Path $setupInput $installerName)
    }
    'Verify' {
        $signedUninstaller = Join-Path $signed 'uninstaller\VBAi-Uninstaller.exe'
        $signedSetup = Join-Path $signed "setup\$installerName"
        Assert-Metadata $signedUninstaller
        Assert-Metadata $signedSetup
        $uninstallerSignature = Assert-Signature $signedUninstaller
        $setupSignature = Assert-Signature $signedSetup
        if ((Get-Sha256 (Join-Path $cache (Read-UninstallerName))) -cne (Get-Sha256 $signedUninstaller)) { throw 'The signed uninstaller changed after assembly.' }
        $result = Join-Path $work 'verified'
        New-Item -ItemType Directory -Path $result -ErrorAction Stop | Out-Null
        Copy-Item -LiteralPath $signedSetup -Destination (Join-Path $result $installerName)
        $hash = Get-Sha256 $signedSetup
        [IO.File]::WriteAllText((Join-Path $result 'SHA256SUMS.txt'), "$hash  $installerName`r`n")
        $receipt = [ordered]@{
            Product = 'VBAi'; Version = $Version; Architecture = 'win-x64'; SourceCommit = $env:GITHUB_SHA; SourceRef = $env:GITHUB_REF
            WorkflowRun = $env:GITHUB_RUN_ID; WorkflowAttempt = $env:GITHUB_RUN_ATTEMPT
            SetupSigningRequest = $env:SIGNPATH_SETUP_REQUEST; UninstallerSigningRequest = $env:SIGNPATH_UNINSTALLER_REQUEST
            SetupSha256 = $hash; SetupSigner = $setupSignature.SignerCertificate.Subject
            SetupSignerCertificateSha256 = $setupSignature.SignerCertificate.GetCertHashString([Security.Cryptography.HashAlgorithmName]::SHA256)
            UninstallerSha256 = Get-Sha256 $signedUninstaller; UninstallerSigner = $uninstallerSignature.SignerCertificate.Subject
            UninstallerSignerCertificateSha256 = $uninstallerSignature.SignerCertificate.GetCertHashString([Security.Cryptography.HashAlgorithmName]::SHA256)
            SignatureValidation = 'TRUSTED_AND_TIMESTAMPED'; NativeInstallation = 'NOT_RUN'; InstalledUninstaller = 'NOT_RUN'
        }
        [IO.File]::WriteAllText((Join-Path $result 'signing-receipt.json'), ($receipt | ConvertTo-Json))
    }
}

# Standalone generation expects ISCC to return 2. Do not propagate that
# expected native result to the GitHub Actions PowerShell shell wrapper.
exit 0
