# Changelog

All notable changes to **academic-typesetter** will be documented in this file.
This project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.3.3] - 2026-12-14

### Changed
- **Running Footer Author Format (`Surname Initials`):** Upgraded running footer author labels to Vancouver/PubMed `Surname Initials` format matching `HOW TO CITE` — `Rahman MA` (1 author), `Rahman MA and Mazumder A` (2 authors), `Mazumder A et al.` (3+ authors, with *`et al.`* italicized).

## [1.3.2] - 2026-12-14

### Added
- Support for per-manuscript `--meta` overrides: `keywords`, `extra_italic_terms` (appended to profile italic GREP terms), and `fig_max_h` (per-figure max image height map).

### Fixed
- **Single- & Dual-Author Running Footer:** Properly formats running footer author strings as `Surname` (1 author), `Surname1 and Surname2` (2 authors), or `Surname et al.` (3+ authors), instead of appending `et al.` to sole-author articles.

## [1.3.1] - 2026-12-14

### Changed
- **Refined Top Print Margin (`58 pt` / `~20.5 mm`):** Raised Page 1 `masthead_top_y` from `54 pt` → `66 pt` (placing the top masthead border rule at `58 pt`) and matched Pages 2+ `margins.top` to `58 pt` for classic editorial balance across physical A4 prints (matching MDPI *Cancers* and SpringerOpen *EJNMMI Research*), while slightly tightening Abstract card bottom slack so `1. Introduction` retains its full presence on Page 1.

## [1.3.0] - 2026-12-11

### Changed
- **Framed Soft-Tinted Masthead:** Added a matching top branded border rule above the 3-zone Page 1 masthead, applied a light rounded `JAR Tint` background to the center journal-info column (no heavy inner white box), and enhanced typography sizing (`13.8 pt` journal title, `8.5 pt` semibold issue line).
- **Homepage & Continuous Publication Support:** Replaced `eISSN` in the masthead with hyperlinked `Homepage: www.gbbrn.org/jar | doi: ...`, moved `eISSN: XXXX-XXXX` cleanly into the right sidebar between the License/Article History block and `HOW TO CITE`, and added `continuous_publication: true` + `article_number` support (`Number: N` in masthead, `Vol(Issue): N` in How to Cite and running footer).
- **Universal Italic `et al.`:** Added italic `et al.` GREP styling to the running footer (`JAR Footer Mid`) and right sidebar (`JAR Sidebar Body`).

### Fixed
- **Regex Word-Boundary Bug on `et al.`:** Removed the trailing `\b` after terms ending in a literal period (`et al\.`) in `italic_pat` so `et al.` followed by spaces is italicized everywhere (body, abstract, captions, references, and footers).

## [1.2.2] - 2026-12-11

### Changed
- Updated `SKILL.md` to accurately reflect `v1.2.1` full-width layout (`487 pt`), symmetric 3-zone masthead, horizontal Crossmark row, balanced 4-side print margins, canonical DOI citation line, and exact caption fitting.
- Added a **Scholarly Design & QA Standards** section codifying print margins, visual restraint (avoiding left-border/pipe clutter), font verification, 2-column reference alignment hygiene, and mandatory visual QA checks.

## [1.2.1] - 2026-12-11

### Changed
- **How to Cite DOI URL:** Switched the **HOW TO CITE** sidebar entry (and masthead DOI link) from the journal website URL to the canonical `https://doi.org/<doi>` URL on its own clean line (matching JAVAR scholarly citation format).

### Fixed
- **Exact Figure Caption Fitting:** Replaced the rough character-per-line caption height estimate (`len / 100 + 1`, which left ~45 pt of empty whitespace under multi-line captions) with exact DesignCraft `object.fit` (`fitFrameToContent`) + `document.inspect` height measurement so divider rules sit cleanly `9 pt` below every figure caption.

## [1.2.0] - 2026-12-11

### Changed
- **Symmetric 3-Zone Top Masthead:** Updated Page 1 masthead to display the new JAR emblem on the left, centered journal title and metadata framed between subtle vertical hairlines in the middle, and the new GBBRN Open Access Publishing logo on the right, with pure `#FFFFFF` backgrounds and generous breathing room.
- **Horizontal Crossmark in Article Type Row:** Added `crossmark_placement: "article_type_row"` support and official horizontal Crossmark badge (`assets/badges/crossmark-horizontal-srgb.png`) aligned flush-right on the `REVIEW ARTICLE` row, keeping the CC BY 4.0 badge solo in the right metadata sidebar.
- **Balanced 4-Side Print Margins:** Expanded top (`52 pt` Page 1 / `56 pt` body pages), left/right (`54 pt`), and bottom (`50 pt` below footer text, `footer_rule_y: 774 pt`) print margins for crisp, uniform A4 physical printing.

### Fixed
- **Reference Anchor Byte-Offset Safety:** Inserted named `ref-N` anchors in reverse order after paragraph styling and external URL linking so the final reference never loses styling or link bounds.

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
