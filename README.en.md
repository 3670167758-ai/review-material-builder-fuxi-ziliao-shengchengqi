# review-material-builder｜复习资料生成器

**A configurable, print-first Chinese study-guide builder.** It turns reviewed notes and question banks into a consistent A4 revision handout: chapter explanations, selective colour cues, ten exercise types, and answers immediately after each question.

[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE) ![version](https://img.shields.io/badge/version-v1.0.0-blue)

> At v1.0.0 the rendering pipeline is tested on Windows 10/11 with Microsoft Edge. The full author guide is currently in Chinese: [README.md](README.md).

## What is in this repository?

- A generic engine and template (**not tied to one subject**).
- An original fictional mini example, *Effective Learning and Time Management*: 22 pages, 26 self-written questions, 10 question types, and 41 automatically positioned TOC entries.
- Schema tests, a reference PDF for text regression, and MIT licensing.
- **No real course materials, copyrighted slides, exams, or private notes.**

![Cover preview](docs/preview-cover.png)

## Quick start (Windows PowerShell)

Prerequisites: Python 3.10+ (tested with 3.12.14), Microsoft Edge, and Chinese fonts SimSun / SimHei / KaiTi plus Times New Roman.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python tools/run.py
```

The deliverable is `output/minimal-course-review.pdf`.

Optional overrides: set `RMB_EDGE` to a custom `msedge.exe` path, or `RMB_PY_LIBS` to a directory containing the Python PDF dependencies. Run the schema tests without third-party packages using:

```powershell
python -m unittest discover -s tests -v
```

## How it works

```text
project.json + content/*.md + content/q_*.json
    → tools/build_docx.py  (structured intermediate DOCX)
    → tools/render_html.py (paper-first HTML/CSS with semantic colour roles)
    → tools/export_pdf.py  (Edge print, real TOC page numbers, metadata)
    → output/<output_stem>.pdf
    → tools/validate.py    (structural checks before publishing)
```

- `project.json` controls the title, cover, running header, metadata, TOC overview, and per-section titles/notes.
- Ten JSON banks: terms, single choice, multiple choice, fill-in-the-blank, short answer, essay, calculation, integrated case, true/false, and drawing prompt.
- Answers come **after** question stems/options. Semantic colours are consistent: green for results, blue for explanations, purple for formulas, orange for pitfalls/conditions, and red only for a small number of must-memorise points.
- Pages are typeset on a white background for print readability; groups protect headings and full questions from being split by page breaks.

## Design boundaries

- **Content correctness is the author's responsibility.** The validator checks structure, not facts, arithmetic, citations, or copyright.
- **Windows-first.** Other platforms and Linux/macOS Edge setups were not tested.
- **No automatic authoring or OCR.** Bring reviewed, licensed source material and write/verify the explanations and exercises.
- **Not a guarantee of identical pages everywhere.** Browser and system-font versions can affect pagination. `tools/verify_reference.py` compares extracted text of the original demo with its golden reference.
- Do not push real course notes, exams, student data, or confidential material to a public fork or PR.

See [CONTRIBUTING.md](CONTRIBUTING.md) for collaboration rules. Contributions to rendering robustness, documentation and original examples are welcome.

## License

[MIT](LICENSE) © 2026 review-material-builder contributors. Third-party Python packages, Microsoft Edge, and system fonts are not redistributed here and remain under their own terms.
