# 🔧 Development

> Applies to `main`.

This page is a map for changing the code. The rules themselves are in
[CONTRIBUTING](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CONTRIBUTING.md).

## 📁 Repository layout

| Location | What it holds |
|---|---|
| `src/` | The four production modules: the only code a user imports |
| `test/` | The six test modules: regression runners and the release certification |
| `demo/` | The three modules of the demo workbook |
| `addin/` | The module and the Ribbon XML of the Excel add-in |
| `tools/` | The static gate, the release tool and the Windows workbook scripts |
| `tests/` | The unit tests of the tools |
| `docs/` | Examples, troubleshooting, architecture, the title bar, the Excel tooling, the house style and the governance rules |
| `images/` | Documentation images, the only home for binary files |
| `.github/` | Workflows, rulesets, repository settings, issue and pull-request templates, labels and the Excel evidence policy |

No workbook or add-in is committed: release binaries are attached to the
GitHub Releases. [tools/vba-projects.json](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/tools/vba-projects.json)
lists the modules of each configuration: production, development, demo and
add-in.

```mermaid
flowchart TD
    CALLER[Your workbook, the add-in, the demo or the tests]
    FACADE[M_EXCEL_UI<br/>public facade and targeting]
    RUNTIME[M_EXCEL_UI_RUNTIME<br/>host operations and diagnostics]
    SNAPSHOT[M_EXCEL_UI_SNAPSHOT<br/>snapshot state and window identity]
    TITLEBAR[M_EXCEL_UI_TITLEBAR<br/>Windows API and owned style bits]
    CALLER --> FACADE
    FACADE --> RUNTIME
    FACADE --> SNAPSHOT
    FACADE --> TITLEBAR
    SNAPSHOT --> RUNTIME
    SNAPSHOT --> TITLEBAR
```

[docs/ARCHITECTURE.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/ARCHITECTURE.md)
describes what each module owns and how a call flows through them.

## 🧰 The tools

| Task | Command | Needs |
|---|---|---|
| Run every static check | `python3 tools/verify.py --ci` | Python 3.11+, Node.js, Ruff and mypy |
| Fix VBA formatting | `python3 tools/reformat.py --write src/*.bas test/*.bas demo/*.bas` | Python |
| Update the public API manifest | `python3 tools/vba_api.py --write` | Python |
| Update the module tables of INSTALLATION | `python3 tools/render_docs.py --write` | Python |
| Import modules into a workbook | `tools\Sync-EXCEL_UI-VBA.cmd` | Windows and Excel |
| Certify a commit | `tools\Certify-EXCEL_UI.cmd` | Windows and 64-bit Excel |
| Run every Excel check | `tools\Check-EXCEL_UI.cmd` | Windows and Excel |
| Build the demo workbook | `tools\Build-EXCEL_UI-Demo.cmd` | Windows and Excel |
| Build the add-in | `tools\Build-EXCEL_UI-AddIn.cmd` | Windows and Excel |

The Windows scripts need **Trust access to the VBA project object model**
turned on in the Trust Center; they stop when it is off and never turn it on.

### `verify.py --ci`

`verify.py` runs every static check in one declared order and ends with one
`RESULT` line: `PASS`, `FAIL` or `INCOMPLETE`. `--list` shows the checks,
`--only` and `--skip` select them. With `--ci`, a missing tool fails instead of
being skipped. CI runs the same command on every pull request.

Install Ruff and mypy from the hash-locked requirements:

```text
python3 -m pip install --require-hashes --only-binary=:all: -r tools/requirements-quality-ci.txt
```

## 📝 The VBA source

- Edit the exported `.bas` files, never only a workbook. The repository is
  the source; a workbook is built from it.
- Follow the house style of
  [docs/VBA_HOUSE_STYLE.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/VBA_HOUSE_STYLE.md):
  CRLF line endings, a documentation header on every procedure, and a module
  `VERSION` equal to the root `VERSION`.
- A change to a `Public` declaration of `src/` needs `tools/vba_api.py --write`.
  A change to the `[supported]` section is a Semantic Versioning event: declare
  it in the pull request and in the changelog.
- A change to VBA behaviour needs `Test_EXCEL_UI_RunReleaseCertification` on a
  real Excel host; static checks cannot replace it
  ([Testing and certification](Testing-and-Certification)).

## 🔀 From issue to merge

```mermaid
flowchart LR
    I[Issue] --> B[Branch from main]
    B --> C[Change, CHANGELOG entry]
    C --> V[verify.py --ci]
    V --> X{VBA behaviour changed?}
    X -- yes --> E[Check-EXCEL_UI on Windows]
    X -- no --> P[Pull request]
    E --> P
    P --> R[CI and review]
    R --> M[Merge]
```

1. **Issue.** Open one before a feature, a public-API change, a new dependency
   or a broad refactor. Every issue follows the triage rules of
   [docs/ISSUE_LABELS.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/ISSUE_LABELS.md).
2. **Branch.** Start from `main`, on a branch named `fix/`, `feat/`, `docs/`,
   `test/` or `chore/` plus a description. One coherent change per branch.
3. **Changelog.** Add one or two sentences under `[Unreleased]` in
   `CHANGELOG.md`, with the issue link.
4. **Checks.** Run `python3 tools/verify.py --ci` and fix every finding. For a
   VBA change, run `tools\Check-EXCEL_UI.cmd` on the head.
5. **Pull request.** Fill in the template: what changes and why, the issue,
   the `verify.py` result and, for a VBA change, the certification verdict.
   Write `Closes #N` only when every acceptance criterion is met, `Refs #N`
   otherwise.
6. **Review.** Every review thread is resolved before the merge. A new push
   makes a review stale.

Behaviour is documented in `README.md`, `INSTALLATION.md` or `docs/`. This Wiki
is a guide that links to those files; I review it for each release.

## 📚 Repository documents

- [CONTRIBUTING](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/CONTRIBUTING.md)
- [docs/REPOSITORY_STRUCTURE.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/REPOSITORY_STRUCTURE.md)
- [docs/ARCHITECTURE.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/ARCHITECTURE.md)
- [docs/EXCEL.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/EXCEL.md)
- [docs/GOVERNANCE.md](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/docs/GOVERNANCE.md)
- [RELEASING](https://github.com/danielep71/VBA-EXCEL_UI/blob/main/RELEASING.md)
