# Code signing policy

[Documentation](README.md)

## Current distribution

The maintainer selected an unsigned public 1.0.0 release. Neither Setup nor its
uninstaller has an Authenticode signature. SHA-256 checksums are supplied for
integrity, and release notes disclose this status. The automatic updater's
Windows trust and publisher checks are unchanged: an unsigned package cannot
be applied through it. Do not install a self-signed certificate into a user's
trust stores to bypass these checks.

## Signed build path

`tools/installer/Build-Installer.ps1` uses Inno Setup 6.7 or newer. Signed
compilation requires a provider adapter accepting `-Path`. Inno calls the adapter
for its generated uninstaller and the final setup. The wrapper requires a valid
embedded Authenticode signature and a timestamp before compilation can finish.
Provider credentials belong in a key store or CI secrets, never source files,
compiler arguments or release assets.

The optional `Sign-WithCertificate.ps1` adapter invokes Microsoft SignTool with
SHA-256 file/timestamp digests and an explicit certificate thumbprint. It does
not generate or import certificates. Set `VBAI_SIGNTOOL_PATH`,
`VBAI_SIGNING_CERTIFICATE_THUMBPRINT` and `VBAI_SIGNING_TIMESTAMP_URL` when an
approved certificate is available. Microsoft documents
[SignTool verification](https://learn.microsoft.com/en-us/windows/win32/seccrypto/signtool)
and [timestamping](https://learn.microsoft.com/en-us/windows/win32/seccrypto/time-stamping-authenticode-signatures).

## SignPath Foundation application preparation

No application has been submitted and no signing service has been granted.
The maintainer has selected study of the free open-source route. Before applying:

1. Publish the source and genuine unsigned release with their license/notice scope.
2. Review all bundled dependencies against the Foundation's eligibility rules.
3. Identify actual authors, reviewers and signing approvers; require MFA.
4. Provide the repository, release artifacts, build instructions and privacy policy.
5. Agree with SignPath on source-to-binary verification and the GitHub build chain.
6. Integrate the assigned project, artifact configuration and production signing
   policy after approval, then qualify setup and uninstall signatures separately.

The application entry point is [SignPath Foundation](https://signpath.org/apply.html).
Its [conditions](https://signpath.org/terms.html) require an actively maintained,
documented, released open-source project and define signing roles and provenance
constraints. Acceptance must not be assumed from the chosen MPL/MIT licenses.
The provider signs PE files and scripts; it does not list Inno installers as a
container format for nested signing. Therefore signing the outer EXE alone does
not sign the embedded uninstaller. The Inno signing callback must be connected
to an approved build integration for both files before claiming signed delivery.
See [SignPath artifact formats](https://docs.signpath.io/artifact-configuration/reference)
and [Inno signed uninstallers](https://jrsoftware.org/ishelp/topic_setup_signeduninstaller.htm).

After approval, add the provider's required attribution and the real named roles
to this policy. Until then, VBAi does not claim SignPath sponsorship.

## GitHub Actions candidate workflow

[Windows release build](../.github/workflows/windows-release.yml) compiles all
13 CHM editions, builds the Windows x64 COM payload and uploads an unsigned
installer, checksum and build receipt. It also checks that Inno can emit the
standalone unsigned uninstaller. Changes to release inputs are built
without signing. The default CI version (0.0.0) is for smoke builds only. To try
a release version manually, use **Run workflow**, enter `X.Y.Z` and leave
`sign` unchecked. The workflow does not publish GitHub Releases, create tags,
or install the add-in into a native VBA host.

The `windows-2025` runner must have MSBuild x64, the Visual C++ toolchain,
Office 15 PIAs and the .NET Framework 4.8 SDK. The workflow provisions the
upstream Inno Setup 6.7.1 installer by SHA-256 and Authenticode on both jobs.
It uses HTML Help Workshop if installed; otherwise it extracts a
SHA-256-pinned copy of the archived Microsoft bootstrapper. The pinned
French manual's CRLF checkout is intentional: all translations authenticate
those exact reviewed bytes.

### Enable signing only after SignPath approval

The proposed two-stage Inno build needs validation with the Foundation. Do not
enable this job or represent it as working with live SignPath until the project
and both artifact configurations are approved.

1. Create a protected GitHub environment named `signpath-production`. Limit
   deployment to protected release tags, require review according to the
   approved policy, and restrict who can create matching tags. Confirm that
   the chosen tag points to a reviewed commit on the protected release history.
2. Link the SignPath GitHub trusted build system and configure two ZIP artifact
   definitions with one PE at the archive root: `VBAi-Uninstaller.exe` and
   `VBAi-Setup-win-x64.exe`, respectively. Enforce the real product metadata
   and the Foundation's approval policy on both signing requests. The version
   metadata emitted by Inno uses trailing spaces; verify how SignPath normalizes
   the fields. Confirm that SignPath accepts both the generation and embedding steps.
3. In the protected environment set the `SIGNPATH_API_TOKEN` secret and the
   `SIGNPATH_ORGANIZATION_ID`, `SIGNPATH_PROJECT_SLUG`, `SIGNPATH_POLICY_SLUG`,
   `SIGNPATH_UNINSTALLER_CONFIGURATION` and `SIGNPATH_SETUP_CONFIGURATION`
   variables. Do not store the API token as a repository variable. Set the
   repository variable `VBAI_SIGNPATH_ENABLED` to `true` only after approval.
4. Run the workflow on the matching `vX.Y.Z` tag with `sign` selected. Inno
   emits the standalone uninstaller for the first signing request; the workflow
   validates its returned signature, feeds it back into Inno, and submits the
   resulting Setup separately. The verified result includes fresh checksums
   and a signing receipt. A denied, missing or timed-out signing request
   produces no verified artifact.
5. Independently install the candidate on disposable Windows and verify the
   installed uninstaller and a manual upgrade from 1.0.0. The 1.0.0 updater
   has no pinned publisher certificate, so it will reject even a correctly
   signed installer. The signing receipt records the signer-certificate SHA-256
   for maintainer review; it must not grant trust or change the updater policy.
   Test automatic updates separately from a build shipped with an explicitly
   approved pin. The workflow does not qualify those scenarios or publish an
   update. Do not replace the published unsigned 1.0.0 installer in place.
