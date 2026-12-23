# 📦 Releases and verification

> Applies to v1.3.0. The add-in asset is first published with v1.4.0.

Releases are published on the
[Releases page](https://github.com/danielep71/VBA-EXCEL_UI/releases). Each
one is built from an annotated `vX.Y.Z` tag by the Release workflow, and its
notes are the version's section of the
[changelog](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md).
Versions follow Semantic Versioning for the public `UI_*` API.

## 📦 What a release carries

| Asset | What it is | How to check it |
|---|---|---|
| `VBA-EXCEL_UI-X.Y.Z.zip`, `VBA-EXCEL_UI-X.Y.Z.tar.gz` | The source archives, built from the tag with `git archive` | `SHA256SUMS` and `gh attestation verify` |
| `SHA256SUMS` | The SHA-256 of the two archives | `gh attestation verify` |
| `EXCEL_UI_DEMO_vX.Y.Z.xlsm` | The tested [demo workbook](Demo-Workbook), when the release has one | The SHA-256 on the release page |
| `EXCEL_UI_vX.Y.Z.xlam` | The [Excel add-in](Excel-Add-in), from v1.4.0 on | The SHA-256 on the release page |
| `VBA-EXCEL_UI-X.Y.Z-evidence.json`, `.txt` | The certification evidence bound to the tag | `VBA-EXCEL_UI-X.Y.Z-evidence-SHA256SUMS.txt` |
| `VBA-EXCEL_UI-X.Y.Z-certification.json`, `.txt` | The runtime evidence of the Excel run | `VBA-EXCEL_UI-X.Y.Z-evidence-SHA256SUMS.txt` |
| `VBA-EXCEL_UI-X.Y.Z-evidence-SHA256SUMS.txt` | The SHA-256 of the four evidence files | The SHA-256 on the release page |

[Testing and certification](Testing-and-Certification) explains what the
evidence proves.

## 🔍 Check a source archive

Download the archive and `SHA256SUMS` into one folder.

On Linux, macOS or Git Bash:

```bash
sha256sum -c SHA256SUMS --ignore-missing
```

In PowerShell:

```powershell
Get-FileHash -Algorithm SHA256 .\VBA-EXCEL_UI-X.Y.Z.zip
Get-Content .\SHA256SUMS
```

The two hashes must be equal.

Then check where the files come from. The Release workflow attests every file
it builds, and the [GitHub CLI](https://cli.github.com/) verifies that
attestation:

```bash
gh attestation verify VBA-EXCEL_UI-X.Y.Z.zip --repo danielep71/VBA-EXCEL_UI
gh attestation verify SHA256SUMS --repo danielep71/VBA-EXCEL_UI
```

A passing check proves that the file was built by this repository's workflow
from the tag.

## 🔍 Check the demo workbook and the add-in

I build the demo workbook and the add-in on Windows with Excel, from a clean
checkout of the tag, and attach them after the workflow has run. They carry no
attestation. The release page shows the SHA-256 of each asset next to its
name; compare it with your download:

```powershell
Get-FileHash -Algorithm SHA256 .\EXCEL_UI_DEMO_vX.Y.Z.xlsm
Get-FileHash -Algorithm SHA256 .\EXCEL_UI_vX.Y.Z.xlam
```

An equal hash proves that your copy is the file I published, complete and
unchanged. Before I attach either file, its build checks that:

- the VBA it holds matches the source of the tag, module by module;
- it holds no `Auto_Open` or `Workbook_Open` procedure; the only code the
  add-in runs when it loads is its Ribbon `onLoad`, which sets Ctrl+Shift+U;
- it opens in Excel with macros enabled, and that test leaves the file byte
  for byte unchanged.

If you need more than that, build your own from the tag with
`tools\Build-EXCEL_UI-Demo.cmd` or `tools\Build-EXCEL_UI-AddIn.cmd`.

## 🧾 Check the evidence files

Download the five evidence files into one folder and run:

```bash
sha256sum -c VBA-EXCEL_UI-X.Y.Z-evidence-SHA256SUMS.txt
```

## 🔢 Which version should I use?

Use the latest release. Every module of one installation must come from the
same release: a project that mixes versions does not compile. Read the
changelog from your version to the new one before you upgrade, and replace all
four modules together, as the *Upgrade* section of
[INSTALLATION](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md)
describes.

To report a vulnerability, do not open an issue: follow
[SECURITY](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/SECURITY.md).

## 📚 Repository documents

- [RELEASING](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/RELEASING.md):
  the release procedure,
  [the evidence it binds to the tag](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/RELEASING.md#release-proof)
  and [the checks after publication](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/RELEASING.md#11-verify-after-publication)
- [CHANGELOG](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CHANGELOG.md)
- [SECURITY](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/SECURITY.md)
