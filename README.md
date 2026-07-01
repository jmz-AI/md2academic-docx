# md2academic-docx

Convert Chinese academic Markdown (with footnotes) to properly formatted Word `.docx` files following Chinese academic publishing standards (CY/T 120-2015, CY/T 121-2015).

## Features

- **Three-phase pipeline**: pandoc → python-docx formatting → lxml section/header fixes
- **Per-chapter footnote restart**: `numRestart=eachSect` — footnotes renumber from 1 per chapter
- **Navigation pane bookmarks**: Heading 1-6 with proper outline levels
- **Title page formatting**: SimHei 22pt title, KaiTi subtitle
- **Body formatting**: SimSun 12pt, 1.5x line spacing, 2-char first-line indent
- **Block quotes**: KaiTi 10.5pt, 1.25x spacing, hanging indent
- **Bibliography**: Hanging indent, compact spacing
- **Static headers**: Chapter title in header (STYLEREF fallback removed for reliability)
- **Page footers**: Centered page numbers

## Quick Start

```bash
# Install
pip install -e .

# Phase 1: Convert Markdown to raw docx via pandoc
pandoc input.md --from=markdown+footnotes --to=docx -o _temp.docx

# Phase 2: Apply academic formatting (python-docx)
md2academic format _temp.docx _formatted.docx

# Phase 3: Fix sections, per-chapter footnotes, headers (lxml)
md2academic sections _formatted.docx output.docx
```

Or run the full pipeline:

```bash
md2academic pipeline input.md output.docx
```

## Pipeline Details

### Phase 1: pandoc
Converts Markdown to `.docx` with footnotes preserved. Uses default pandoc output — no `--reference-docx` needed.

### Phase 2: python-docx formatting
- Cleans duplicate Heading styles
- Sets page format: A4, margins T2.8/B2.2/L2.8/R2.0cm
- Configures `docDefaults`: SimSun 12pt, 1.5x spacing
- Formats headings: SimHei, H1 center/page-break, H2-H6 left
- Formats Block Text (KaiTi 10.5pt) and Footnote Text (SimSun 9pt)
- Adds STYLEREF headers and PAGE footers

### Phase 3: lxml section/header fixes
- Detects H1 paragraphs as chapter boundaries (skips title H1)
- Creates sectPr break at each chapter start
- Sets `numRestart=eachSect` for per-chapter footnote numbering
- Replaces headers with static XML (avoids Word 365 STYLEREF issues)
- Validates output ZIP integrity

## Requirements

- Python 3.9+
- [pandoc](https://pandoc.org/installing.html) (system dependency)
- `python-docx` — Phase 2 body formatting
- `lxml` — Phase 3 OOXML low-level fixes

## License

MIT
