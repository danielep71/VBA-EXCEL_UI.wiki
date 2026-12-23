# 🧪 Testing and certification

> Applies to v1.3.0. On `main`, the scripted Excel checks also build and try
> the add-in planned for v1.4.0.

Static checks cannot prove how Excel behaves. Every release is therefore
certified on a real Windows Excel host, and the evidence of that run is
published with the release.

## 🧪 The test modules

The six modules of `test/` are optional. Import them after the four production
modules, from the same commit, in the order of the development table of
[INSTALLATION](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#production-source-package).
Their runners:

| Runner | What it is |
|---|---|
| `Test_EXCEL_UI_RunReleaseCertification` | **The release gate** |
| `Test_EXCEL_UI_RunAll`, `Test_EXCEL_UI_RunCore`, `Test_EXCEL_UI_RunTitleBarOnly` | Interactive runners for development; not certification |
| `Test_EXCEL_UI_RunSnapshotIdentity` | A unit of the release gate, also runnable alone |
| `Test_EXCEL_UI_RunTitleBarSdiIdentity` | A unit of the release gate; opens and closes windows |
| `Test_EXCEL_UI_RunAchievedStateVerification` | A unit of the release gate; toggles every element and reads it back |
| `Test_EXCEL_UI_RunCertificationSelfTest` | An isolated unit of the release gate: a failed certification must raise |
| `Test_EXCEL_UI_RunOwnershipCleanupChecks` | An isolated unit of the release gate: cleanup, unit and inventory failures must fail certification |
| `Test_EXCEL_UI_RunRibbonSdiProbe` | A measurement of the Ribbon across windows; asserts nothing |

> [!IMPORTANT]
> The runners change the real Excel interface of the running process and
> create and close temporary workbooks. Save your work first, and run them in
> an Excel instance you do not need. A destructive runner refuses to start
> while a snapshot exists, and leaves that snapshot in place.

While you develop, run the narrowest runner that covers your change. The
interactive runners record no case inventory and produce no evidence, so their
result never stands for a release.

## ✅ The release gate

`Test_EXCEL_UI_RunReleaseCertification` runs six units and ends with a verdict
line. A passing run reads:

```text
RESULT: PASS | COMPLETE | units=6 failed=0 skipped=0 cleanup=OK
```

It checks three things beyond the unit results:

| Check | What it proves |
|---|---|
| **Case inventory** | The cases that ran are exactly the 69 cases of `tools/certification-manifest.json`: none missing, none twice, none unexpected |
| **Achieved state** | Each write of the `AchievedStateVerification` unit is read back from Excel or from the window frame, not through the component's own getters. The v1.3.0 certification read back 70 observations |
| **Cleanup** | Excel ends the run as it started it: no snapshot left behind, the same workbooks and windows, and the interface as it was on entry |

Completeness and correctness are separate. A run that skipped a unit, or could
not record a unit, a skip or a finding, is `FAIL | INCOMPLETE`, whatever its
unit counters say. A failed run raises an error that carries the verdict and
every finding.

The run writes `EXCEL_UI_certification_<timestamp>.json` and `.txt` to
`%TEMP%`. Both name the Excel build, the host and every case.

## 🔏 Certify a commit

On Windows, from a clean checkout:

```powershell
cd <your clone>
git status
.\tools\Certify-EXCEL_UI.cmd
```

The script builds a development workbook from the checked-out commit, compiles
it, runs the release gate, collects the evidence into a bundle folder next to
the checkout and validates it. It runs unattended: it needs no key press and no
click, and it lowers the macro security of the Excel instance it starts, and of
no other.

You need desktop Excel (64-bit for certification), Git, Python 3.11 or later
to validate the bundle (without it the run is not validated), and **Trust access to the VBA project object model** turned on in the Trust
Center. The script stops when that setting is off; it never turns it on.

The bundle holds:

| File | Content |
|---|---|
| `session.json` | The run, the commit and tree, each step and the result |
| `host.json` | Windows, Excel version, build and bitness, and the Trust Center settings |
| `source-digests.json` | The SHA-256 of each module at the commit and of the file imported |
| `certification.json`, `certification.txt` | What the workbook wrote: units, cases, achieved state, cleanup and verdict |
| `EXCEL_UI-development.xlsm`, `export/` | The workbook that ran and its exported VBA |

Validate a bundle again at any time, without Excel:

```bash
python3 tools/check_excel_evidence.py <bundle> --commit <full-sha>
```

## 🏃 Run every Excel check

```powershell
cd <your clone>
.\tools\Check-EXCEL_UI.cmd
```

`Check-EXCEL_UI` runs the certification unchanged, then each interactive
runner with its own log, the demo checks, two timed demo builds and, on
`main`, the add-in build with the actions of its Ribbon tab. It writes a
`summary.txt` with one line per step and ends with `RESULT: PASS` or
`RESULT: FAIL`. A full run takes about six and a half minutes; do not use
Excel meanwhile.

`.\tools\Check-EXCEL_UI.cmd -Smoke` builds, compiles and runs
`Test_EXCEL_UI_RunCore` only, in about a minute. Use it after each VBA edit;
it is never release evidence.

## 📦 What a release publishes

For each release, the certification bundle is bound to the tag and published
as five files:

| Asset | Content |
|---|---|
| `VBA-EXCEL_UI-X.Y.Z-evidence.json`, `.txt` | The tag, the certified commit, the SHA-256 of every module, the run, the verdict, the host and the static-check run |
| `VBA-EXCEL_UI-X.Y.Z-certification.json`, `.txt` | The runtime evidence the workbook wrote |
| `VBA-EXCEL_UI-X.Y.Z-evidence-SHA256SUMS.txt` | The SHA-256 of the other four |

Only a `.md` file or a path under `docs/` may change between the certified
commit and the tagged one, and the evidence lists each such path.
[Releases and verification](Releases-and-Verification) shows how to check them.

## 📚 Repository documents

- [README: Regression testing](https://github.com/danielep71/VBA-EXCEL_UI#regression-testing)
- [docs/EXCEL.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL.md):
  [certification](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL.md#certification),
  [the case inventory](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL.md#case-inventory),
  [achieved state](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL.md#achieved-state),
  [cleanup](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL.md#cleanup)
  and [Excel checks](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL.md#checks)
- [RELEASING: Certify in Excel](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/RELEASING.md#6-certify-in-excel)
- [INSTALLATION: Validation](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/INSTALLATION.md#validation)
