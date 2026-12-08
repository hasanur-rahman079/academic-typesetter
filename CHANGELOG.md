# Changelog

All notable changes to **academic-typesetter** will be documented in this file.
This project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.1.1] - 2026-12-08

### Changed
- Standardized ISSN label to `eISSN: XXXX-XXXX` (removing redundant `(Online)` suffix).
- Refined Page 1 top masthead spacing: wider breathing gaps around the vertical divider hairline, aligned the publisher teal accent bar directly to the vertical divider, and increased masthead vertical leading.
- Added clearer vertical breathing room (`14 pt`) between Abstract body text and `Keywords:`.
- Bolded the Academic Editor's name line automatically in the right metadata sidebar.

## [1.1.0] - 2026-12-08

### Changed
- **Page 1 Masthead Redesign:** Top-left horizontal journal logo (`JAR`) + vertical divider + masthead metadata paired with top-right horizontal publisher logo (`GBBRN OPEN ACCESS`).
- **Crossmark Placement:** Moved official Crossmark ("Check for updates") badge into the right metadata sidebar alongside the CC BY 4.0 badge.
- **Full-Width Body Grid:** Switched body prose, back matter, and references to continuous full-width single-column layout (`491 pt`) inspired by *Autophagy Reports* — eliminating unused right-column whitespace and preventing half-empty breaks before References.
- **Journal Metadata Accuracy (`profiles/jar.json`):** Updated journal abbreviation to `J. Autophagy Rev.` and canonical URL to `www.gbbrn.org/jar`.
- **Affiliations Cleanup:** Automatically strips individual author email addresses from affiliations so only the corresponding author's email appears in `#Correspondence:`.
- **Figure Captions:** Explicitly bolds both `Figure N.` (in brand primary color) and the entire figure title sentence up to the first period (in crisp black bold).
- **Back-Matter Sections:** Added standard *Autophagy Reports*-style sections after Conclusion: **Acknowledgements**, **Author contributions** (CRediT), **Abbreviations** (tab-aligned glossary auto-detected from manuscript terms), **Disclosure statement**, **Funding**, and **Data availability statement**.
- **DOCX Hyperlink Extraction:** Fixed Word XML parser to traverse `<w:hyperlink>` descendants (`.//w:r`) so hyperlinked correspondence emails are never dropped.

## [1.0.0] - 2026-12-08

### Added
- Initial public release of the `academic-typesetter` agent skill and Python typesetting engine for DesignCraft (`designcraft-cli`).
- `scripts/typeset_journal.py` supporting `template` (3-page reusable master template) and `typeset` (`.docx` → `.designcraft` + tagged PDF/X-4 + PNG previews).
- `scripts/prepare_assets.py` for hex-to-CMYK conversion, high-DPI SVG rasterization, and sRGB ICC profile embedding.
- `profiles/jar.json` (Journal of Autophagy Reviews — GBBRN, `#0F4C81` primary / `#0E6B6B` publisher teal) and `profiles/example-journal.json`.
- High-resolution sRGB-profiled scholarly badges (`crossmark-srgb.png`, `cc-by-srgb.png`, `orcid-srgb.png`).
- Full interactive PDF hyperlink wiring (in-text citations `[N]` → References, `Figure N` → Figures, inline ORCID iD icons, `mailto:` emails, DOI, Crossmark, CC BY 4.0, and website links).
- Automatic preflight verification (`0 errors, 0 warnings`) and PDF/X-4 validation.
