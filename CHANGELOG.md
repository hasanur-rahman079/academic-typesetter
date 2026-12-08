# Changelog

All notable changes to **academic-typesetter** will be documented in this file.
This project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.0.0] - 2026-12-08

### Added
- Initial public release of the `academic-typesetter` agent skill and Python typesetting engine for DesignCraft (`designcraft-cli`).
- `scripts/typeset_journal.py` supporting `template` (3-page reusable master template) and `typeset` (`.docx` → `.designcraft` + tagged PDF/X-4 + PNG previews).
- `scripts/prepare_assets.py` for hex-to-CMYK conversion, high-DPI SVG rasterization, and sRGB ICC profile embedding.
- `profiles/jar.json` (Journal of Autophagy Reviews — GBBRN, `#0F4C81` primary / `#0E6B6B` publisher teal) and `profiles/example-journal.json`.
- High-resolution sRGB-profiled scholarly badges (`crossmark-srgb.png`, `cc-by-srgb.png`, `orcid-srgb.png`).
- Full interactive PDF hyperlink wiring (in-text citations `[N]` → References, `Figure N` → Figures, inline ORCID iD icons, `mailto:` emails, DOI, Crossmark, CC BY 4.0, and website links).
- Automatic preflight verification (`0 errors, 0 warnings`) and PDF/X-4 validation.
