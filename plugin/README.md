<div align="center">

<img src="assets/icon.svg" alt="oxoffice-skills icon" width="128">

# oxoffice-skills

**Word, PowerPoint and Excel skills for AI agents: read, write, edit, review and render `.docx` and `.pptx` files, and read,
edit, calculate and render `.xlsx` workbooks, with [oxoffice](https://github.com/oxoffice-dev/oxoffice).**

[![License: MIT](https://img.shields.io/badge/license-MIT-22c55e)](https://github.com/oxoffice-dev/oxoffice-skills/blob/main/LICENSE)
[![Platforms](https://img.shields.io/badge/platforms-Linux%20%7C%20macOS%20%7C%20Windows-0ea5a4)](#-install)
[![Built on oxoffice](https://img.shields.io/badge/built%20on-oxoffice-4f46e5)](https://github.com/oxoffice-dev/oxoffice)
[![Skills](https://img.shields.io/badge/skills-docx%20%C2%B7%20pptx%20%C2%B7%20xlsx-f97316)](skills/)

</div>

| ![A redline of two versions of a report, rendered by oxoffice](assets/screenshot-docx.png) | ![A slide built and rendered by oxoffice](assets/screenshot-pptx.png) |
|:---:|:---:|
| 📝 A redline of two versions of a report, in reviewer colours | 📊 A slide built and rendered from code |

<p align="center"><sub>Both pictures come straight out of oxoffice: no Word, no PowerPoint, no LibreOffice.</sub></p>

Give your agent real Office skills. This plugin teaches it to work on Word, PowerPoint and Excel files through the
`oxoffice` command line and the `oxoffice` Python package, instead of LibreOffice round trips, python-docx,
python-pptx, openpyxl or hand-written XML.

## ✨ Why oxoffice-skills

- ⚡ **Native and fast**: one `oxoffice` call for whole-file work, the Python package for anything finer. No office
  suite to install.
- 🎯 **Loads by itself**: the skills step in as soon as a `.docx`, `.pptx` or `.xlsx` shows up, even when you don't name a
  tool.
- ✍️ **Safe edits**: counted find and replace across runs, text edited without losing its formatting, and the input
  never written over.
- 🔍 **Real tracked changes**: list, accept and reject revisions, and build a redline of two versions.
- 📌 **Stable, not frozen**: the skills take oxoffice 0.18.0 or any later release and send the agent to the guide
  that ships inside it, `oxoffice docx guide` (`pptx`, `xlsx`), written for the version it runs: a new oxoffice does
  not wait for a new plugin.
- 🧪 **Examples that run**: every example of that guide runs on each push to oxoffice's `main`, against the build
  of that commit.
- 📗 **Workbooks without losing anything**: cells, formulas, styles and notes are read as Excel shows them, edited in
  place with every other part kept byte for byte, and written new from a CSV or from code. Formulas are calculated
  (110 functions, dynamic arrays and `LAMBDA` included; the rest is told as skipped), sheets, rows and columns move with every reference
  following, names, tables, validation, conditional formats and comments are written, two workbooks are compared, and
  a workbook renders to PDF or PNG.
- 🔐 **Nothing behind your back**: the skills fetch oxoffice once, from PyPI or conda, when it is missing; its
  releases are built in public CI with checksums and a signed provenance, and oxoffice itself makes no network call.
- 🩹 **Honest about gaps**: `oxoffice limitations` lists what the build cannot do yet, each with a workaround, and
  the skills hand that one step to the built-in skills.

## 🚀 Install

In Claude Code:

```
/plugin marketplace add oxoffice-dev/oxoffice-skills
/plugin install oxoffice@oxoffice-skills
```

oxoffice is the one prerequisite, 0.18.0 or later. The skills use the `oxoffice` already installed, else get it
through `uv`, `pip`, `pixi` or `conda`. Without any of them, they tell you how to install it from its [official instructions](https://github.com/oxoffice-dev/oxoffice#-install) and
fall back to the built-in Word, PowerPoint and Excel skills meanwhile.

oxoffice itself is also available on its own, for use outside the skills:

| Channel | Command |
| --- | --- |
| 🐍 PyPI | `pip install oxoffice`, `uv add oxoffice` or `uv tool install oxoffice` |
| 🟢 conda | `pixi global install -c https://prefix.dev/hadim/oxoffice -c conda-forge oxoffice` |
| 📦 GitHub release | the [releases page](https://github.com/oxoffice-dev/oxoffice/releases), with checksums and a signed build provenance |
| 🐚 Installers | the shell and PowerShell installers, in oxoffice's own [install instructions](https://github.com/oxoffice-dev/oxoffice#-install) |

Details in [`skills/docx/references/install.md`](skills/docx/references/install.md).

## 🧩 What is inside

| Path | What |
| --- | --- |
| [`skills/docx/`](skills/docx/) | the Word skill: reading, writing, editing, comments, tracked changes, redlines, charts, conversions, password-protected files |
| [`skills/pptx/`](skills/pptx/) | the PowerPoint skill: reading, building, editing, rendering, merging decks, password-protected files |
| [`skills/xlsx/`](skills/xlsx/) | the Excel skill: reading and writing cells, formulas (calculated) and styles, sheets, rows and columns, tables, validation, comments, diff, PDF and PNG render, CSV in and out, new workbooks, password-protected files |
| `skills/*/references/` | how to install and run oxoffice (`install.md`); the rest is in oxoffice's own guide, `oxoffice <format> guide` |

## 🔒 Privacy

No server, no account, no telemetry. Your documents never leave your machine: oxoffice runs locally and makes
no network request. The one download is oxoffice itself, once, when no copy is found: from PyPI through uv or
pip, or from prefix.dev through pixi or conda, and it carries none of your data.
See [PRIVACY.md](https://github.com/oxoffice-dev/oxoffice-skills/blob/main/PRIVACY.md).

## 📄 License

[MIT](https://github.com/oxoffice-dev/oxoffice-skills/blob/main/LICENSE).
