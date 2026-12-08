# Academic Typesetter Skill for DesignCraft

An open-source AI agent skill and Python typesetting engine that turns Word (`.docx`) scholarly manuscripts into print-ready, **PDF/X-4-validated** academic journal PDFs and reusable [DesignCraft](https://github.com/storytold/designcraft) (`.designcraft`) templates.

## Features

- **Profile-Driven Branding:** Define any journal & publisher once in `profiles/<slug>.json` (colors in hex auto-converted to print CMYK, logos, license, disclaimer, typography, and page grid).
- **JAVAR / IJMS-Grade Editorial Layout:** A4 asymmetric reading column (`362 pt` prose measure for optimal readability) with full-width (`491 pt`) masthead, figures, tables, and references.
- **Official Scholarly Badges:** Bundled 600 DPI sRGB-profiled **Crossmark**, **CC BY 4.0**, and inline non-breaking **ORCID iD** icons.
- **Interactive PDF Hyperlinks:** Automatically creates PDF anchors on every Reference (`ref-1` … `ref-N`) and Figure (`fig-1` … `fig-N`), and links every in-text citation (`[1,2]`, `[3–6]`), figure callout, author ORCID icon, email (`mailto:`), DOI, Crossmark, CC BY, and journal/publisher URL.
- **Strict Print Compliance:** Pure `[Black]` body typography, CMYK brand swatches, sRGB ICC profiling via macOS `sips`, `preflight.run` verification (`0 errors, 0 warnings`), and `designcraft-cli validate-pdf` (`PDF/X-4 valid`).
- **Two Modes:**
  - `template` — generates a clean 3-page reusable master template (`.designcraft` + `.pdf`) for any journal profile.
  - `typeset` — parses a `.docx` manuscript (text, superscripts, embedded images, captions, references) and outputs a complete typeset issue (`.designcraft` + `.pdf` + PNG page previews).

## Prerequisites

- macOS with [DesignCraft](https://getartcraft.com/apps/designcraft) installed at `/Applications/DesignCraft.app` (or set `DESIGNCRAFT_CLI` env var).
- Python 3.9+ (uses standard library only — zero pip dependencies).

## Quick Start

### 1. Generate a Reusable Master Template
```bash
python3 scripts/typeset_journal.py template \
  --profile profiles/jar.json \
  --out jar-pdf-template.designcraft \
  --pdf jar-pdf-template.pdf
```

### 2. Typeset a Word Manuscript (`.docx`)
```bash
python3 scripts/typeset_journal.py typeset \
  --profile profiles/jar.json \
  --docx /path/to/Manuscript.docx \
  --out JAR-Vol1-Issue1.designcraft \
  --pdf JAR-Vol1-Issue1.pdf \
  --render-dir ./preview
```

### 3. Add a New Journal Profile
1. Copy `profiles/example-journal.json` to `profiles/<your-journal>.json`.
2. Prepare PDF/X-4-compliant logos using `scripts/prepare_assets.py`:
   ```bash
   python3 scripts/prepare_assets.py svg my-logo.svg assets/my-logo-srgb.png
   python3 scripts/prepare_assets.py icc my-logo.jpg assets/my-logo-srgb.jpg
   ```
3. Run `template` or `typeset` with `--profile profiles/<your-journal>.json`.

## Installing as an AI Agent Skill

- **Antigravity (global):** Copy or symlink this repo into `~/.gemini/config/skills/academic-typesetter/`
- **Universal `.agents` skills:** Symlink into `~/.agents/skills/academic-typesetter`

## Versioning

This project follows [Semantic Versioning](https://semver.org/). See [CHANGELOG.md](./CHANGELOG.md) for release history.

## License

[MIT](./LICENSE) © MD. Hasanur Rahman
