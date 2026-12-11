---
name: academic-typesetter
description: >-
  Typeset Word (.docx) scholarly manuscripts into print-ready PDF/X-4 journal
  articles and reusable DesignCraft (.designcraft) templates using brand
  profiles, official Crossmark/CC BY/ORCID badges, and interactive PDF citation
  hyperlinks. Trigger whenever the user attaches or mentions a manuscript .docx,
  asks to typeset an article for Journal of Autophagy Reviews (JAR) / GBBRN, or
  asks to design a PDF template for a new academic journal or publisher.
---

# Academic Journal Typesetter (`designcraft-cli` + Brand Profiles)

Repeatable, print-grade scholarly publishing workflow powered by **DesignCraft CLI** and versioned JSON journal profiles.

## Package Structure

- **Engine:** [scripts/typeset_journal.py](./scripts/typeset_journal.py) (`typeset` and `template` subcommands)
- **Asset Prep:** [scripts/prepare_assets.py](./scripts/prepare_assets.py) (hex → CMYK conversion, SVG → 600 DPI sRGB PNG, ICC profile embedding)
- **Profiles:** [profiles/jar.json](./profiles/jar.json) (Journal of Autophagy Reviews — GBBRN), [profiles/example-journal.json](./profiles/example-journal.json)
- **Standard Badges:** `assets/badges/` (`crossmark-horizontal-srgb.png`, `crossmark-srgb.png`, `cc-by-srgb.png`, `orcid-srgb.png`)

---

## Workflow 1: Typeset a New Manuscript (`.docx` → `.designcraft` + PDF/X-4)

When the user supplies a Word manuscript (e.g. *"Typeset `@Manuscript.docx` for JAR"*):

1. **Select or confirm the journal profile** (default for JAR: [profiles/jar.json](./profiles/jar.json)).
2. **Create a small metadata JSON** (optional `--meta meta.json`) if the user provided Volume, Issue, Month, Year, DOI, ISSN, Article History dates, Academic Editor, or author ORCID URLs:
   ```json
   {
     "volume": "1",
     "issue": "2",
     "month": "January",
     "year": "2027",
     "doi": "10.xxxxx/jar.2027.0102",
     "orcids": {
       "Author Full Name": "https://orcid.org/0000-0002-1234-5678"
     }
   }
   ```
3. **Run the typesetting engine:**
   ```bash
   python3 "<SKILL_DIR>/scripts/typeset_journal.py" typeset \
     --profile "<SKILL_DIR>/profiles/jar.json" \
     --docx "/path/to/Manuscript.docx" \
     --meta "/tmp/meta.json" \
     --out "/path/to/Output.designcraft" \
     --pdf "/path/to/Output.pdf" \
     --render-dir "/tmp/preview"
   ```
   The engine automatically:
   - Extracts `.docx` text, superscripts, and embedded figures (attaching sRGB ICC profiles to every figure for PDF/X-4), strips individual author emails from affiliations (keeping ONLY the corresponding author email in `#Correspondence:`), and appends the 6 standard back-matter sections (Acknowledgements, Author contributions, Abbreviations, Disclosure statement, Funding, Data availability statement).
   - Converts journal brand hex colors (`primary_hex`, `publisher_hex`) to print CMYK swatches (zero preflight RGB warnings).
   - Sets pure crisp **`[Black]`** scholarly serif typography (`Source Serif 4` + `Source Sans 3`) on a continuous full-width single-column grid (`487 pt`) with balanced 4-side print margins (`52 pt` Page 1 top, `56 pt` body top, `54 pt` left/right, `50 pt` below footer text, `footer_rule_y: 774 pt`).
   - Builds the symmetric 3-zone Page 1 masthead (journal logo left, centered journal title/issue/`eISSN`/DOI between subtle hairlines, publisher logo right), places horizontal Crossmark in the Article Type row, solo CC BY 4.0 badge + canonical `https://doi.org/<doi>` on its own line in **How to Cite** in the right sidebar, and inline non-breaking ORCID iD icons (`\u202f` + right-to-left `anchored.insert`).
   - Bolds `Figure N.` + figure title sentence up to the first period and exact-fits every figure caption frame via `object.fit` + `document.inspect` so divider rules have zero wasted whitespace.
   - Wires internal PDF anchors & hyperlinks (applying styles + external URLs first, then reverse-order `anchor.create`, then internal `[1,2]` → `ref-N` and `Figure N` → `fig-N` links), auto-expands page counts if body text oversets, exports tagged **PDF/X-4**, and runs `designcraft-cli validate-pdf`.
4. **Mandatory Visual QA Pass:**
   - Check preflight output (`errors=0, warnings=0`).
   - Visually inspect rendered PNGs in `/tmp/preview/page-001.png` … `page-00N.png` via `read_file`.
   - Verify: no orphaned ORCID icons, no clipped Keywords or Academic Editor lines, balanced figure spacing, no awkward orphan headings, and crisp footer alignment.
   - If Page 1 has an unusually long author/affiliation block, pass fine-tuned coordinates in `--meta` (`auth_bottom`, `aff_top`, `aff_bottom`, `band_bottom`) and re-run until preflight is `0 errors, 0 warnings` and visuals are spotless.
5. **Optional Live Handoff:** If the user wants live GUI tweaks in DesignCraft, connect to `--control 7979` via the `designcraft` skill and open the saved `.designcraft` file.

---

## Workflow 2: Onboard a New Journal or Publisher

When the user asks to design a PDF template for a **new journal or publisher**:

1. **Gather brand inputs:**
   - Journal full name, short citation abbreviation, ISSN, website URL, DOI prefix
   - Publisher name, short name, website, disclaimer text
   - Brand hex colors (`primary_hex`, `publisher_hex`)
   - Journal logo & publisher logo files (plus reference layout preference, e.g., JAVAR asymmetric single-column vs. two-column)
2. **Prepare PDF/X-4-compliant logos:**
   ```bash
   # Rasterize SVG logos at 5x and embed sRGB ICC profile:
   python3 "<SKILL_DIR>/scripts/prepare_assets.py" svg logo.svg assets/logo-srgb.png
   # Or embed sRGB ICC profile into existing PNG/JPEG:
   python3 "<SKILL_DIR>/scripts/prepare_assets.py" icc logo.jpg assets/logo-srgb.jpg
   ```
3. **Create `profiles/<slug>.json`** copied from [profiles/example-journal.json](./profiles/example-journal.json) and filled with the new journal's brand config.
4. **Generate & verify the reusable master template:**
   ```bash
   python3 "<SKILL_DIR>/scripts/typeset_journal.py" template \
     --profile "<SKILL_DIR>/profiles/<slug>.json" \
     --out "<slug>-pdf-template.designcraft" \
     --pdf "<slug>-pdf-template.pdf" \
     --render-dir "/tmp/preview-tpl"
   ```
5. Visually inspect all 3 rendered template pages, confirm `preflight errors=0 warnings=0` and `PDF/X-4 valid: true`.

---

## Scholarly Design & QA Standards

Apply these invariants across all journals (single-column like JAR and 2-column like JoSEP):

- **Equal 4-Side Print Margins:** Maintain ≥`50 pt` (`~18 mm`) clear margin on all four edges (before Page 1 masthead, above Page 2+ content, left/right, and below footer text) so physical A4/Letter prints frame evenly.
- **Visual Restraint:** Avoid stacking vertical left-border accent bars ("pipes") on mastheads, article types, and callout cards. Use uniform all-4-corners rounded cards and subtle middle dots (`·`) in metadata; reserve pipes (`|`) strictly for journal-signature section/table/figure labels when requested. Keep running headers simple and box-free (or optically centered).
- **Front-Matter & Citation Precision:**
  - Use `eISSN: XXXX-XXXX` (never append redundant `(Online)`).
  - Put `https://doi.org/<doi>` on its own clean line in **How to Cite** (not the journal homepage URL).
  - Use official vector-sourced badges rasterized to sRGB PNG (`CROSSMARK_Color_horizontal.svg` / square Crossmark, `by.svg` / `by_sa.svg`, inline ORCID iD); never invent text badges or "Open Access" corner buttons.
  - Keep ONLY the corresponding author's email in Correspondence (strip emails from affiliation lines).
- **Typography & Reference Hygiene:** Verify target fonts are installed in macOS system/user font directories before scripting (`Arial` + `STIX Two Text` or `Source Sans 3` + `Source Serif 4`; pure `[Black]` body ink). Left-align (`align: "left"`) references in narrow/2-column grids so long URLs never create wide word-spacing rivers, and tune column breaks so no reference splits across columns.
- **Visual QA Checklist (every page):** Confirm zero overset (`preflight errors=0 warnings=0`), `PDF/X-4 valid: true`, zero dead whitespace under figure captions, zero split or unstyled final references, zero off-white rectangles around placed logos, and clean figure crops.

---

## Versioning & Continuous Improvement

Canonical GitHub repository: `~/Developer/projects/academic-typesetter` (mirrored to `~/.gemini/config/skills/academic-typesetter` and `~/.agents/skills/academic-typesetter`).

Whenever a new house-style rule, layout refinement, table formatter, or journal profile is perfected:
1. Update the script/profile in `~/Developer/projects/academic-typesetter`.
2. Sync to `~/.gemini/config/skills/academic-typesetter/`.
3. Record the change in `CHANGELOG.md`, commit, tag the next semantic version (`v1.1.0`, `v1.1.1`, etc.), and push to GitHub.
4. **Never commit private/unpublished client manuscripts (`.docx`)** to the public repository — only commit generic scripts, public journal profiles, and public standard badges.
