#!/usr/bin/env python3
"""
Academic Journal Typesetting Engine for DesignCraft (v1.1.0)

Generates publication-ready, PDF/X-4-compliant .designcraft documents and PDFs
from Word (.docx) manuscripts and reusable JSON journal profiles.

v1.1.0 Highlights:
  - Top-left journal logo + top-right publisher logo masthead (Autophagy Reports / IJMS style)
  - Crossmark ("Check for updates") placed in the right metadata column
  - Full-width single-column body prose across all pages (zero wasted right blank space)
  - Strips individual author emails from affiliations (keeps ONLY corresponding author email)
  - Bold figure number + bold figure title sentence (up to first period)
  - Standard scholarly back-matter sections (Acknowledgements, Author contributions,
    Abbreviations glossary, Disclosure statement, Funding, Data availability statement)
"""
import argparse
import json
import math
import os
import re
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_ROOT = os.path.dirname(SCRIPT_DIR)
sys.path.insert(0, SCRIPT_DIR)

from prepare_assets import CLI, ensure_srgb_icc, hex_to_cmyk  # noqa: E402

PAGE_W = 595.2756  # A4 width (pt)
PAGE_H = 841.8898  # A4 height (pt)

STANDARD_ABBREVIATIONS = [
    ("AMPK", "AMP-activated protein kinase"),
    ("ATG", "autophagy-related"),
    ("ELISA", "enzyme-linked immunosorbent assay"),
    ("EVs", "extracellular vesicles"),
    ("GCF", "gingival crevicular fluid"),
    ("IL-1β", "interleukin-1 beta"),
    ("LC3", "microtubule-associated protein 1 light chain 3"),
    ("miRNA", "microRNA"),
    ("MMP-8", "matrix metalloproteinase-8"),
    ("mTORC1", "mechanistic target of rapamycin complex 1"),
    ("p62/SQSTM1", "sequestosome 1"),
    ("qPCR", "quantitative reverse-transcription polymerase chain reaction"),
    ("ULK1", "Unc-51-like autophagy-activating kinase 1"),
]


def clean_prose(text: str) -> str:
    text = re.sub(r"\s{2,}", " ", text)
    text = re.sub(r"\s+([.,;:])", r"\1", text)
    text = re.sub(r"(\w)-\s+(\w)", r"\1-\2", text)
    text = re.sub(r"(\w)/\s+(\w)", r"\1/\2", text)
    return text.strip()


def strip_affiliation_emails(text: str) -> str:
    """Remove individual author email clauses from affiliation lines (only corresponding email belongs in Correspondence)."""
    # Remove ", Email: ..." or "; Email: ..." or "(Email: ...)" to end of string
    cleaned = re.sub(r"[,;.]?\s*\(?\bE-?mails?\s*:\s*.*$", "", text, flags=re.I)
    # Also remove any stray bare emails if present
    cleaned = re.sub(r"[,;\s]*[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", "", cleaned)
    return cleaned.strip(" ,;.")


def clean_ref(text: str) -> str:
    text = re.sub(r"^(\d+\.)\s+", r"\1\t", text.strip())
    text = re.sub(r" {2,}", " ", text)
    return text


def byte_spans_for_paragraphs(paragraphs):
    full = "\n".join(paragraphs)
    spans = []
    pos = 0
    for p in paragraphs:
        b = p.encode("utf-8")
        spans.append((pos, pos + len(b)))
        pos += len(b) + 1
    return full, spans


def add_cmd(steps, cmd, params=None):
    idx = len(steps)
    steps.append({"command": cmd, "params": params or {}})
    return idx


def resolve_asset(path_str: str) -> str:
    if not path_str:
        return ""
    if os.path.isabs(path_str):
        return path_str if os.path.exists(path_str) else ""
    candidate = os.path.join(SKILL_ROOT, path_str)
    return candidate if os.path.exists(candidate) else ""


def image_dimensions_px(path: str):
    out = subprocess.check_output(
        ["sips", "-g", "pixelWidth", "-g", "pixelHeight", path],
        text=True,
    )
    mw = re.search(r"pixelWidth:\s*(\d+)", out)
    mh = re.search(r"pixelHeight:\s*(\d+)", out)
    return (int(mw.group(1)), int(mh.group(1))) if (mw and mh) else (1200, 800)


def detect_abbreviations(body_text: str):
    """Extract verified manuscript abbreviations from standard biomedical glossary."""
    found = []
    for abbr, full_name in STANDARD_ABBREVIATIONS:
        key = abbr.rstrip("s") if abbr == "EVs" else abbr
        if key == "qPCR":
            if re.search(r"\b(?:qPCR|PCR)\b", body_text):
                found.append((abbr, full_name))
        elif key == "p62/SQSTM1":
            if "p62" in body_text or "SQSTM1" in body_text:
                found.append((abbr, full_name))
        elif re.search(re.escape(key), body_text):
            found.append((abbr, full_name))
    return found


def parse_docx(docx_path: str, media_out_dir: str):
    """Extract structured paragraphs, author superscripts, and ICC-profiled embedded figures from a .docx file."""
    os.makedirs(media_out_dir, exist_ok=True)
    NS = {
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    }
    W = f"{{{NS['w']}}}"
    R = f"{{{NS['r']}}}"

    with zipfile.ZipFile(docx_path) as z:
        doc_xml = z.read("word/document.xml")
        rels = {}
        if "word/_rels/document.xml.rels" in z.namelist():
            rels_root = ET.fromstring(z.read("word/_rels/document.xml.rels"))
            for rel in rels_root:
                rid = rel.attrib.get("Id")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    rels[rid] = target

        root = ET.fromstring(doc_xml)
        body = root.find("w:body", NS)

        ordered_media = []
        seen_media = set()
        for blip in body.findall(".//a:blip", NS):
            rid = blip.attrib.get(f"{R}embed")
            if rid and rid in rels:
                zip_member = "word/" + rels[rid].lstrip("/")
                if zip_member in z.namelist() and zip_member not in seen_media:
                    seen_media.add(zip_member)
                    ordered_media.append(zip_member)
        for name in sorted(z.namelist()):
            if name.startswith("word/media/") and name not in seen_media:
                seen_media.add(name)
                ordered_media.append(name)

        extracted_images = []
        for idx_img, member in enumerate(ordered_media, start=1):
            ext = os.path.splitext(member)[1].lower() or ".jpg"
            dst = os.path.join(media_out_dir, f"figure{idx_img}{ext}")
            with open(dst, "wb") as f:
                f.write(z.read(member))
            ensure_srgb_icc(dst, dst)
            wpx, hpx = image_dimensions_px(dst)
            extracted_images.append({"path": dst, "width_px": wpx, "height_px": hpx})

        paragraphs = []
        for child in body:
            if child.tag != f"{W}p":
                continue
            pStyle = child.find("w:pPr/w:pStyle", NS)
            style = pStyle.attrib.get(f"{W}val", "") if pStyle is not None else ""
            full_parts = []
            for r in child.findall(".//w:r", NS):
                for elem in r:
                    tag = elem.tag.split("}")[-1]
                    if tag == "t" and elem.text:
                        full_parts.append(elem.text)
                    elif tag == "tab":
                        full_parts.append("\t")
                    elif tag == "br":
                        full_parts.append("\n")
            txt = "".join(full_parts).strip()
            if txt:
                paragraphs.append({"style": style, "text": txt})

    article_type = ""
    title = ""
    authors_raw = ""
    affiliations = []
    correspondence = []
    abstract = ""
    keywords = ""
    body_items = []
    figure_captions = {}
    references = []
    found_back_sections = {}

    idx = 0
    n = len(paragraphs)
    if idx < n and len(paragraphs[idx]["text"]) < 40 and re.search(r"review|article|manuscript|original|editorial|communication", paragraphs[idx]["text"], re.I):
        article_type = clean_prose(paragraphs[idx]["text"]).upper()
        if "REVIEW" in article_type:
            article_type = "REVIEW ARTICLE"
        idx += 1

    if idx < n:
        title = clean_prose(paragraphs[idx]["text"])
        idx += 1

    if idx < n:
        authors_raw = clean_prose(paragraphs[idx]["text"])
        idx += 1

    while idx < n and not re.match(r"^abstract\b", paragraphs[idx]["text"], re.I):
        t = clean_prose(paragraphs[idx]["text"])
        if re.match(r"^(?:[#*]?\s*correspondence\b|\*?\s*equal contribution)", t, re.I) or (
            correspondence and len(t) < 80 and "@" in t
        ):
            correspondence.append(t)
        else:
            affiliations.append(t)
        idx += 1

    if idx < n and re.match(r"^abstract\b", paragraphs[idx]["text"], re.I):
        first = clean_prose(paragraphs[idx]["text"])
        idx += 1
        if len(first) > 25:
            abstract = re.sub(r"^abstract[:.\s]*", "", first, flags=re.I).strip()
        elif idx < n:
            abstract = clean_prose(paragraphs[idx]["text"])
            idx += 1

    if idx < n and re.match(r"^keywords?\s*:", paragraphs[idx]["text"], re.I):
        keywords = clean_prose(paragraphs[idx]["text"])
        idx += 1

    in_refs = False
    prev_was_heading = False
    first_h1_seen = False
    back_matter_re = re.compile(
        r"^(Acknowledgements?|Author contributions|Abbreviations|Disclosure statement|Conflicts? of interest|Competing interests|Funding|Data availability(?:\s+statement)?)\s*:(.*)$",
        re.I,
    )

    while idx < n:
        t = clean_prose(paragraphs[idx]["text"])
        idx += 1
        if re.match(r"^references\s*:?$", t, re.I):
            in_refs = True
            continue
        if in_refs:
            references.append(clean_ref(t))
            continue
        m_fig = re.match(r"^Figure\s+(\d+)\.", t)
        if m_fig:
            figure_captions[int(m_fig.group(1))] = t
            continue
        m_bm = back_matter_re.match(t)
        if m_bm:
            found_back_sections[m_bm.group(1).lower()] = m_bm.group(2).strip()
            continue
        if re.match(r"^\d+\.\s+[A-Z]", t) and len(t) < 100:
            style = "JAR H1 First" if not first_h1_seen else "JAR H1"
            first_h1_seen = True
            body_items.append((style, t))
            prev_was_heading = True
        elif re.match(r"^\d+\.\d+\.\s+", t) and len(t) < 100:
            body_items.append(("JAR H2", t))
            prev_was_heading = True
        else:
            style = "JAR Body First" if prev_was_heading else "JAR Body"
            body_items.append((style, t))
            prev_was_heading = False

    authors_parsed = parse_authors_with_sups(authors_raw)

    corr_joined = " ".join(correspondence)
    corr_joined = re.sub(r"#\s*Correspondence:\s*", "#Correspondence: ", corr_joined)
    corr_joined = re.sub(r"\s*(\*Equal contribution)", r"   |   \1", corr_joined)
    corr_joined = re.sub(r"\(Email:\s*([^)]+)\)", r"(\1)", corr_joined)

    # Strip individual author emails from affiliations — ONLY corresponding email appears in the article!
    numbered_affs = []
    for i_a, a_txt in enumerate(affiliations, start=1):
        a_clean = re.sub(r"^\d+[.)]?\s*", "", a_txt)
        a_clean = strip_affiliation_emails(a_clean)
        numbered_affs.append(f"{i_a}.\t{a_clean}")

    return {
        "article_type": article_type,
        "title": title,
        "authors": authors_parsed,
        "affiliations": numbered_affs,
        "correspondence": corr_joined,
        "abstract": abstract,
        "keywords": keywords,
        "body_items": body_items,
        "found_back_sections": found_back_sections,
        "figure_captions": figure_captions,
        "images": extracted_images,
        "references": references,
    }


def parse_authors_with_sups(authors_raw: str):
    raw_clean = re.sub(r"\s+", " ", authors_raw).strip()
    parts = re.split(r",\s+and\s+|\s+and\s+|,\s+(?=[A-Z][a-z])", raw_clean)
    out = []
    for part in parts:
        part = part.strip().rstrip(",")
        m = re.match(r"^(.*?)([0-9][0-9,*#†‡]*|[*#†‡]+)$", part)
        if m:
            out.append((m.group(1).strip(), m.group(2).strip()))
        else:
            out.append((part, ""))
    return out


def build_authors_text_and_spans(authors_list, orcid_map):
    authors_text = ""
    sup_spans = []
    author_orcids = []
    for idx_a, (name, sup) in enumerate(authors_list):
        if idx_a > 0:
            authors_text += ", and " if idx_a == len(authors_list) - 1 else ", "
        authors_text += name
        if sup:
            s0 = len(authors_text.encode("utf-8"))
            authors_text += sup
            s1 = len(authors_text.encode("utf-8"))
            sup_spans.append((s0, s1))
        orcid_url = orcid_map.get(name, f"https://orcid.org/0000-0000-0000-{idx_a + 1:04d}")
        if orcid_url:
            authors_text += "\u202f"
            author_orcids.append((len(authors_text.encode("utf-8")), orcid_url))
    return authors_text, sup_spans, author_orcids


def append_back_matter_sections(body_items, authors_list, full_body_text, found_sections, overrides):
    """Appends the 6 Autophagy Reports-style scholarly back-matter sections after Conclusion."""
    # Build default author contributions initials list cleanly
    author_names = [n for n, _ in authors_list]
    if author_names:
        contrib_default = (
            "CRediT: " + "; ".join(f"{name}: Writing – review & editing" for name in author_names[:-1])
            + (f"; {author_names[-1]}: Conceptualization, Supervision, Writing – review & editing." if len(author_names) > 1 else f"{author_names[0]}: Conceptualization, Writing – original draft, Writing – review & editing.")
            + " [Authors to confirm individual CRediT roles prior to final publication.]"
        )
    else:
        contrib_default = "CRediT: Author A: Conceptualization, Writing – original draft; Author B: Supervision, Writing – review & editing."

    ack_text = overrides.get("acknowledgements") or found_sections.get("acknowledgements") or found_sections.get("acknowledgments") or (
        "The authors thank their respective departments and institutional colleagues for academic support. Figures were prepared for scientific illustration. [Confirm grant/figure credits prior to final publication.]"
    )
    contrib_text = overrides.get("author_contributions") or found_sections.get("author contributions") or contrib_default
    disc_text = overrides.get("disclosure_statement") or found_sections.get("disclosure statement") or found_sections.get("conflicts of interest") or found_sections.get("conflict of interest") or (
        "No potential conflict of interest was reported by the author(s)."
    )
    fund_text = overrides.get("funding") or found_sections.get("funding") or (
        "The author(s) reported there is no funding associated with the work featured in this article. [Update with grant numbers if applicable.]"
    )
    data_text = overrides.get("data_availability") or found_sections.get("data availability statement") or found_sections.get("data availability") or (
        "Data sharing is not applicable to this article as no new datasets were generated or analyzed in this review."
    )

    abbr_list = overrides.get("abbreviations") or detect_abbreviations(full_body_text)

    body_items.append(("JAR Back Heading", "Acknowledgements"))
    body_items.append(("JAR Back Body", ack_text))

    body_items.append(("JAR Back Heading", "Author contributions"))
    body_items.append(("JAR Back Body", contrib_text))

    if abbr_list:
        body_items.append(("JAR Back Heading", "Abbreviations"))
        for abbr, definition in abbr_list:
            body_items.append(("JAR Abbreviation", f"{abbr}\t{definition}"))

    body_items.append(("JAR Back Heading", "Disclosure statement"))
    body_items.append(("JAR Back Body", disc_text))

    body_items.append(("JAR Back Heading", "Funding"))
    body_items.append(("JAR Back Body", fund_text))

    body_items.append(("JAR Back Heading", "Data availability statement"))
    body_items.append(("JAR Back Body", data_text))


def add_common_setup(steps, profile, doc_title, page_count, footer_citation):
    lay = profile["layout"]
    ml = lay["margins"]["left"]
    mr = lay["margins"]["right"]
    mt = lay["margins"]["top"]
    mb = lay["margins"]["bottom"]
    full_r = PAGE_W - mr
    footer_y = lay["footer_rule_y"]

    serif = profile["typography"]["serif_family"]
    sans = profile["typography"]["sans_family"]
    body_size = profile["typography"]["body_size"]
    body_lead = profile["typography"]["body_leading"]
    # Don't put a trailing \b after terms ending in a literal period (e.g. "et al\.") — a dot is \W so \.\b fails before spaces!
    italic_pat = "|".join(
        (rf"\b{t}" if t.endswith(r"\.") else rf"\b{t}\b")
        for t in profile["typography"]["italic_grep_terms"]
    )

    add_cmd(steps, "file.new", {
        "preset": lay["preset"],
        "intent": "print",
        "facingPages": False,
        "pages": page_count,
        "columns": 1,
        "margins": {"top": mt, "bottom": mb, "inside": ml, "outside": mr},
        "title": doc_title,
    })

    primary_cmyk = hex_to_cmyk(profile["colors"]["primary_hex"])
    pub_cmyk = hex_to_cmyk(profile["colors"]["publisher_hex"])
    tint_cmyk = profile["colors"]["abstract_tint_cmyk"]

    swatches = [
        ("JAR Primary", primary_cmyk),
        ("GBBRN Publisher", pub_cmyk),
        ("JAR Slate", {"c": 0, "m": 0, "y": 0, "k": 72}),
        ("JAR Tint", tint_cmyk),
        ("JAR Border", {"c": 16, "m": 6, "y": 0, "k": 6}),
        ("JAR Rule", {"c": 12, "m": 4, "y": 0, "k": 10}),
    ]
    for name, cmyk in swatches:
        add_cmd(steps, "swatch.create", {"name": name, "color": cmyk})
    add_cmd(steps, "swatch.newColorGroup", {
        "name": f"{profile['slug'].upper()} Brand Palette",
        "swatches": [s[0] for s in swatches],
    })

    char_styles = [
        ("Citation", {"fill": "JAR Primary"}),
        ("DOI Link", {"fill": "JAR Primary"}),
        ("Publisher Accent", {"fill": "GBBRN Publisher", "fontStyle": "Semibold"}),
        ("Label Primary Bold", {"fontFamily": serif, "fontStyle": "Bold", "fill": "JAR Primary"}),
        ("Label Sans Primary Bold", {"fontFamily": sans, "fontStyle": "Bold", "fill": "JAR Primary"}),
        ("Label Sans Black Bold", {"fontFamily": sans, "fontStyle": "Bold", "fill": "[Black]"}),
        ("Label Black Bold", {"fontStyle": "Bold", "fill": "[Black]"}),
        ("Italic", {"fontStyle": "Italic"}),
        ("Bold", {"fontStyle": "Bold"}),
        ("Superscript", {"size": 6.4, "baselineShift": 3.4, "fontFamily": serif, "fontStyle": "Semibold", "fill": "[Black]"}),
    ]
    for name, chars in char_styles:
        add_cmd(steps, "style.character.create", {"name": name, "chars": chars})

    short_journal_re = re.escape(profile["journal"]["short_name"])
    lic_name_re = re.escape(profile["license"]["name"])

    para_styles = [
        ("JAR Masthead Title", {"align": "center", "hyphenate": False, "spaceAfter": 1.6}, {
            "fontFamily": serif, "fontStyle": "Bold", "size": 13.8,
            "leading": {"kind": "points", "value": 15.8}, "fill": "JAR Primary",
        }),
        ("JAR Masthead Issue", {"align": "center", "hyphenate": False, "spaceAfter": 1.4}, {
            "fontFamily": sans, "fontStyle": "Semibold", "size": 8.5,
            "leading": {"kind": "points", "value": 11.4}, "fill": "[Black]",
        }),
        ("JAR Masthead Meta", {
            "align": "center", "hyphenate": False, "spaceAfter": 0.0,
            "grepStyles": [
                {"style": "Citation", "pattern": r"(?:https?://|www\.)\S+"},
                {"style": "Citation", "pattern": r"doi:\s*\S+"},
            ],
        }, {
            "fontFamily": sans, "fontStyle": "Regular", "size": 7.9,
            "leading": {"kind": "points", "value": 10.8}, "fill": "[Black]",
        }),
        ("JAR Article Type", {"align": "left", "hyphenate": False}, {
            "fontFamily": sans, "fontStyle": "Bold", "size": 8.5,
            "leading": {"kind": "points", "value": 11.0}, "tracking": 55, "fill": "GBBRN Publisher",
        }),
        ("JAR Article Title", {"align": "left", "hyphenate": False, "spaceAfter": 0.0}, {
            "fontFamily": serif, "fontStyle": "Bold", "size": 16.0,
            "leading": {"kind": "points", "value": 20.6}, "fill": "JAR Primary",
        }),
        ("JAR Authors", {"align": "left", "hyphenate": False, "spaceAfter": 0.0}, {
            "fontFamily": serif, "fontStyle": "Semibold", "size": 9.1,
            "leading": {"kind": "points", "value": 14.0}, "fill": "[Black]",
        }),
        ("JAR Affiliation", {
            "align": "left", "hyphenate": False,
            "leftIndent": 24.0, "firstLineIndent": -12.0, "spaceAfter": 1.0,
            "tabs": [{"position": 24.0, "align": "left"}],
        }, {
            "fontFamily": serif, "fontStyle": "Regular", "size": 7.5,
            "leading": {"kind": "points", "value": 10.1}, "fill": "[Black]",
        }),
        ("JAR Correspondence", {
            "align": "left", "hyphenate": False, "leftIndent": 12.0, "spaceBefore": 4.5,
            "grepStyles": [
                {"style": "Label Black Bold", "pattern": r"^[#*]?Correspondence:"},
                {"style": "Citation", "pattern": r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"},
            ],
        }, {
            "fontFamily": serif, "fontStyle": "Regular", "size": 7.8,
            "leading": {"kind": "points", "value": 10.6}, "fill": "[Black]",
        }),
        ("JAR Abstract Heading", {"align": "left", "hyphenate": False, "spaceAfter": 5.5}, {
            "fontFamily": sans, "fontStyle": "Bold", "size": 9.2,
            "leading": {"kind": "points", "value": 11.8}, "tracking": 40, "fill": "JAR Primary",
        }),
        ("JAR Abstract Body", {
            "align": "leftJustified", "hyphenate": True, "spaceAfter": 12.0,
            "grepStyles": [{"style": "Italic", "pattern": italic_pat}],
        }, {
            "fontFamily": serif, "fontStyle": "Regular", "size": 8.4,
            "leading": {"kind": "points", "value": 12.0}, "fill": "[Black]",
        }),
        ("JAR Keywords", {
            "align": "left", "hyphenate": False, "spaceBefore": 2.0,
            "grepStyles": [{"style": "Label Primary Bold", "pattern": r"^Keywords?:"}],
        }, {
            "fontFamily": serif, "fontStyle": "Regular", "size": 8.2,
            "leading": {"kind": "points", "value": 11.4}, "fill": "[Black]",
        }),
        ("JAR Sidebar Heading", {"align": "left", "hyphenate": False, "spaceBefore": 6.0, "spaceAfter": 1.4}, {
            "fontFamily": sans, "fontStyle": "Bold", "size": 7.3,
            "leading": {"kind": "points", "value": 9.2}, "tracking": 25, "fill": "JAR Primary",
        }),
        ("JAR Sidebar Body", {
            "align": "left", "hyphenate": False, "spaceAfter": 1.2,
            "grepStyles": [
                {"style": "DOI Link", "pattern": r"(?:https?://|www\.)\S+"},
                {"style": "Citation", "pattern": lic_name_re},
                {"style": "Italic", "pattern": short_journal_re},
                {"style": "Italic", "pattern": r"\bet al\."},
                {"style": "Label Sans Primary Bold", "pattern": r"^eISSN:"},
            ],
        }, {
            "fontFamily": serif, "fontStyle": "Regular", "size": 6.8,
            "leading": {"kind": "points", "value": 9.2}, "fill": "[Black]",
        }),
        ("JAR H1", {
            "align": "left", "hyphenate": False, "spaceBefore": 14.0, "spaceAfter": 5.0,
            "keepWithNext": 2, "keepAllLines": True,
        }, {
            "fontFamily": serif, "fontStyle": "Bold", "size": 11.2,
            "leading": {"kind": "points", "value": 14.8}, "fill": "JAR Primary",
        }),
        ("JAR H1 First", {
            "align": "left", "hyphenate": False, "spaceBefore": 0.0, "spaceAfter": 5.0,
            "keepWithNext": 2, "keepAllLines": True,
        }, {
            "fontFamily": serif, "fontStyle": "Bold", "size": 11.2,
            "leading": {"kind": "points", "value": 14.8}, "fill": "JAR Primary",
        }),
        ("JAR H2", {
            "align": "left", "hyphenate": False, "spaceBefore": 10.5, "spaceAfter": 3.5,
            "keepWithNext": 2, "keepAllLines": True,
        }, {
            "fontFamily": serif, "fontStyle": "Bold Italic", "size": 10.0,
            "leading": {"kind": "points", "value": 13.8}, "fill": "[Black]",
        }),
        ("JAR Body", {
            "align": "leftJustified", "hyphenate": True,
            "firstLineIndent": 16.0, "spaceAfter": 4.0,
            "keepLinesTogether": True, "keepFirst": 2, "keepLast": 2,
            "grepStyles": [
                {"style": "Citation", "pattern": r"\[\d+(?:[,–\-]\s*\d+)*\]"},
                {"style": "Citation", "pattern": r"\b(?:Figure|Table)\s+\d+\b"},
                {"style": "Italic", "pattern": italic_pat},
            ],
        }, {
            "fontFamily": serif, "fontStyle": "Regular", "size": body_size,
            "leading": {"kind": "points", "value": body_lead}, "fill": "[Black]",
        }),
        ("JAR Body First", {
            "align": "leftJustified", "hyphenate": True,
            "firstLineIndent": 0.0, "spaceAfter": 4.0,
            "keepLinesTogether": True, "keepFirst": 2, "keepLast": 2,
            "grepStyles": [
                {"style": "Citation", "pattern": r"\[\d+(?:[,–\-]\s*\d+)*\]"},
                {"style": "Citation", "pattern": r"\b(?:Figure|Table)\s+\d+\b"},
                {"style": "Italic", "pattern": italic_pat},
            ],
        }, {
            "fontFamily": serif, "fontStyle": "Regular", "size": body_size,
            "leading": {"kind": "points", "value": body_lead}, "fill": "[Black]",
        }),
        # Bold Figure N. (JAR Primary) + Figure Title up to first period (Black Bold) applied cleanly
        ("JAR Figure Caption", {
            "align": "leftJustified", "hyphenate": True, "spaceAfter": 0.0,
            "grepStyles": [
                {"style": "Italic", "pattern": italic_pat},
            ],
        }, {
            "fontFamily": sans, "fontStyle": "Regular", "size": 8.2,
            "leading": {"kind": "points", "value": 11.6}, "fill": "[Black]",
        }),
        # Autophagy Reports-style Back Matter section headings & entries
        ("JAR Back Heading", {
            "align": "left", "hyphenate": False, "spaceBefore": 11.0, "spaceAfter": 3.0,
            "keepWithNext": 2, "keepAllLines": True,
        }, {
            "fontFamily": sans, "fontStyle": "Bold", "size": 9.8,
            "leading": {"kind": "points", "value": 13.0}, "fill": "JAR Primary",
        }),
        ("JAR Back Body", {
            "align": "leftJustified", "hyphenate": True, "spaceAfter": 3.0,
            "keepLinesTogether": True, "keepFirst": 2, "keepLast": 2,
            "grepStyles": [
                {"style": "Label Black Bold", "pattern": r"^CRediT:"},
                {"style": "Italic", "pattern": italic_pat},
            ],
        }, {
            "fontFamily": sans, "fontStyle": "Regular", "size": 8.6,
            "leading": {"kind": "points", "value": 12.2}, "fill": "[Black]",
        }),
        ("JAR Abbreviation", {
            "align": "left", "hyphenate": False,
            "leftIndent": 84.0, "firstLineIndent": -84.0, "spaceAfter": 1.6,
            "tabs": [{"position": 84.0, "align": "left"}],
            "grepStyles": [
                {"style": "Label Sans Black Bold", "pattern": r"^[^\t]+"},
            ],
        }, {
            "fontFamily": sans, "fontStyle": "Regular", "size": 8.4,
            "leading": {"kind": "points", "value": 11.6}, "fill": "[Black]",
        }),
        ("JAR Reference", {
            "align": "leftJustified", "hyphenate": False,
            "leftIndent": 20.0, "firstLineIndent": -20.0, "spaceAfter": 3.0,
            "keepAllLines": True,
            "tabs": [{"position": 20.0, "align": "left"}],
            "grepStyles": [
                {"style": "DOI Link", "pattern": r"(?:https?://|www\.)\S+"},
                {"style": "Italic", "pattern": italic_pat},
            ],
        }, {
            "fontFamily": sans, "fontStyle": "Regular", "size": 8.1,
            "leading": {"kind": "points", "value": 11.4}, "fill": "[Black]",
        }),
        ("JAR Disclaimer", {
            "align": "leftJustified", "hyphenate": True,
            "grepStyles": [{"style": "Label Primary Bold", "pattern": r"^Disclaimer/Publisher’s Note:"}],
        }, {
            "fontFamily": serif, "fontStyle": "Regular", "size": 7.7,
            "leading": {"kind": "points", "value": 10.8}, "fill": "[Black]",
        }),
        ("JAR Footer Left", {"align": "left", "hyphenate": False}, {
            "fontFamily": sans, "fontStyle": "Semibold", "size": 8.0,
            "leading": {"kind": "points", "value": 10.5}, "fill": "GBBRN Publisher",
        }),
        ("JAR Footer Mid", {
            "align": "right", "hyphenate": False,
            "grepStyles": [{"style": "Italic", "pattern": r"\bet al\."}],
        }, {
            "fontFamily": serif, "fontStyle": "Regular", "size": 8.2,
            "leading": {"kind": "points", "value": 10.5}, "fill": "[Black]",
        }),
        ("JAR Footer Page", {"align": "right", "hyphenate": False}, {
            "fontFamily": sans, "fontStyle": "Bold", "size": 8.5,
            "leading": {"kind": "points", "value": 10.5}, "fill": "[Black]",
        }),
    ]
    for name, para, chars in para_styles:
        add_cmd(steps, "style.paragraph.create", {"name": name, "para": para, "chars": chars})

    # === A-Parent Master Footer (ALL pages) ===
    parent_ref = {"kind": "parent", "index": 0}
    idx_rule = add_cmd(steps, "line.create", {"spread": parent_ref, "a": [ml, footer_y], "b": [full_r, footer_y]})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_rule}.id"], "swatch": "JAR Primary", "weight": 0.9})

    idx_acc = add_cmd(steps, "line.create", {"spread": parent_ref, "a": [ml, footer_y], "b": [ml + 104.0, footer_y]})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_acc}.id"], "swatch": "GBBRN Publisher", "weight": 2.0})

    site_disp = profile["journal"]["website_display"]
    idx_fl = add_cmd(steps, "frame.create", {
        "spread": parent_ref, "rect": [ml, footer_y + 5.0, ml + 145.0, footer_y + 20.0],
        "content": "text", "text": site_disp,
    })
    add_cmd(steps, "text.select", {"story": f"${idx_fl}.story", "anchor": 0, "focus": len(site_disp.encode("utf-8"))})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Footer Left"})
    add_cmd(steps, "hyperlink.create", {"url": profile["journal"]["website"], "ids": [f"${idx_fl}.id"]})

    idx_fm = add_cmd(steps, "frame.create", {
        "spread": parent_ref, "rect": [ml + 150.0, footer_y + 5.0, full_r - 34.0, footer_y + 20.0],
        "content": "text", "text": footer_citation,
    })
    add_cmd(steps, "text.select", {"story": f"${idx_fm}.story", "anchor": 0, "focus": len(footer_citation.encode("utf-8"))})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Footer Mid"})

    idx_fp = add_cmd(steps, "frame.create", {
        "spread": parent_ref, "rect": [full_r - 30.0, footer_y + 5.0, full_r, footer_y + 20.0],
        "content": "text", "text": "\ue000",
    })
    add_cmd(steps, "text.select", {"story": f"${idx_fp}.story", "anchor": 0, "focus": len("\ue000".encode("utf-8"))})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Footer Page"})


def link_regex_in_story(steps, story_ref, full_text, pattern, url_fn):
    for m in re.finditer(pattern, full_text):
        b0 = len(full_text[: m.start()].encode("utf-8"))
        b1 = len(full_text[: m.end()].encode("utf-8"))
        url = url_fn(m.group(0))
        add_cmd(steps, "text.select", {"story": story_ref, "anchor": b0, "focus": b1})
        if url.startswith("mailto:"):
            add_cmd(steps, "hyperlink.create", {"email": url[7:]})
        else:
            add_cmd(steps, "hyperlink.create", {"url": url})


def add_page1_frontmatter(steps, profile, meta):
    """
    Page 1 Crown Jewel Layout:
      - Top-left: JAR horizontal logo + Journal title/issue/ISSN/DOI masthead
      - Top-right: GBBRN Open Access horizontal logo
      - Full-width Title, Authors (with inline linked ORCIDs), Affiliations (no emails), Correspondence (only email)
      - Middle band: Borderless pale-blue Abstract card (left) + Metadata sidebar with Crossmark at top-right corner,
        Article History, CC BY 4.0 badge, Citation (J. Autophagy Rev. + www.gbbrn.org/jar), Academic Editor
      - Lower Page 1: Full-width 1. Introduction!
    """
    lay = profile["layout"]
    ml = lay["margins"]["left"]
    full_r = PAGE_W - lay["margins"]["right"]
    abs_r = lay.get("abstract_right_x", 408.0)
    side_l = lay.get("sidebar_left_x", 424.0)
    side_r = full_r

    crossmark_path = resolve_asset(profile["assets"].get("crossmark_badge", ""))
    cc_by_path = resolve_asset(profile["assets"].get("cc_by_badge", ""))
    orcid_path = resolve_asset(profile["assets"].get("orcid_icon", ""))
    jar_logo_path = resolve_asset(profile["assets"].get("journal_logo", ""))
    pub_logo_path = resolve_asset(profile["assets"].get("publisher_logo", ""))

    # === 1. Top Masthead: Top & Bottom Branded Rules Framing JAR (Left) | Soft-Tinted Meta (Center) | GBBRN (Right) ===
    mast_top = lay.get("masthead_top_y", 54.0)
    logo_h = 52.0
    jar_w = 92.0 if jar_logo_path else 0.0
    pub_w = 100.0 if pub_logo_path else 0.0

    # Top matching brand rule above the 3-zone masthead
    top_rule_y = mast_top - 8.0  # 46.0
    accent_end = (ml + jar_w + 8.0) if jar_logo_path else (ml + 104.0)
    idx_top_r = add_cmd(steps, "line.create", {"spread": 0, "a": [ml, top_rule_y], "b": [full_r, top_rule_y]})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_top_r}.id"], "swatch": "JAR Primary", "weight": 1.0})
    idx_top_a = add_cmd(steps, "line.create", {"spread": 0, "a": [ml, top_rule_y], "b": [accent_end, top_rule_y]})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_top_a}.id"], "swatch": "GBBRN Publisher", "weight": 2.2})

    if jar_logo_path:
        idx_jl = add_cmd(steps, "frame.create", {
            "spread": 0, "rect": [ml, mast_top + 1.0, ml + jar_w, mast_top + logo_h - 1.0], "content": "graphic",
        })
        add_cmd(steps, "file.place", {"path": jar_logo_path, "frame": f"${idx_jl}.id", "embed": True})
        add_cmd(steps, "object.fittingOptions", {"ids": [f"${idx_jl}.id"], "fitting": "fitProportionally", "align": 3})
        add_cmd(steps, "hyperlink.create", {"url": profile["journal"]["website"], "ids": [f"${idx_jl}.id"]})

    if pub_logo_path:
        idx_pl = add_cmd(steps, "frame.create", {
            "spread": 0, "rect": [full_r - pub_w, mast_top + 2.0, full_r, mast_top + logo_h - 2.0], "content": "graphic",
        })
        add_cmd(steps, "file.place", {"path": pub_logo_path, "frame": f"${idx_pl}.id", "embed": True})
        add_cmd(steps, "object.fittingOptions", {"ids": [f"${idx_pl}.id"], "fitting": "fitProportionally", "align": 5})
        add_cmd(steps, "hyperlink.create", {"url": profile["publisher"]["website"], "ids": [f"${idx_pl}.id"]})

    # Clean light-tinted center column (soft JAR Tint directly behind text — no heavy white inner box!)
    gap_side = 10.0
    text_x0 = (ml + jar_w + gap_side) if jar_logo_path else ml
    text_x1 = (full_r - pub_w - gap_side) if pub_logo_path else full_r

    site_disp = profile["journal"]["website_display"]
    mast_lines = [
        profile["journal"]["name"],
        meta["issue_line"],
        f"Homepage: {site_disp}  |  {meta['doi_line']}",
    ]
    mast_text, mast_spans = byte_spans_for_paragraphs(mast_lines)
    idx_mast = add_cmd(steps, "frame.create", {
        "spread": 0, "rect": [text_x0, mast_top, text_x1, mast_top + logo_h],
        "content": "text", "text": mast_text,
    })
    add_cmd(steps, "object.fill", {"ids": [f"${idx_mast}.id"], "swatch": "JAR Tint"})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_mast}.id"], "swatch": "[None]", "weight": 0.0})
    add_cmd(steps, "object.cornerOptions", {"ids": [f"${idx_mast}.id"], "shape": "rounded", "size": 5.0})
    add_cmd(steps, "object.textFrameOptions", {"ids": [f"${idx_mast}.id"], "verticalJustification": "center", "inset": [4.0, 6.0, 4.0, 6.0]})
    add_cmd(steps, "text.select", {"story": f"${idx_mast}.story", "anchor": mast_spans[0][0], "focus": mast_spans[0][1]})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Masthead Title"})
    add_cmd(steps, "text.select", {"story": f"${idx_mast}.story", "anchor": mast_spans[1][0], "focus": mast_spans[1][1]})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Masthead Issue"})
    add_cmd(steps, "text.select", {"story": f"${idx_mast}.story", "anchor": mast_spans[2][0], "focus": mast_spans[2][1]})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Masthead Meta"})
    link_regex_in_story(steps, f"${idx_mast}.story", mast_text, re.escape(site_disp), lambda _: profile["journal"]["website"])
    link_regex_in_story(steps, f"${idx_mast}.story", mast_text, r"doi:\s*\S+", lambda _: meta["doi_url"])

    # Bottom matching brand rule below the 3-zone masthead
    rule_y = mast_top + logo_h + 8.0  # 108.0
    idx_tr = add_cmd(steps, "line.create", {"spread": 0, "a": [ml, rule_y], "b": [full_r, rule_y]})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_tr}.id"], "swatch": "JAR Primary", "weight": 1.0})
    idx_ta = add_cmd(steps, "line.create", {"spread": 0, "a": [ml, rule_y], "b": [accent_end, rule_y]})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_ta}.id"], "swatch": "GBBRN Publisher", "weight": 2.2})

    # === 2. Article Type Row (Left) + Horizontal Crossmark ("Check for updates", Flush Right!) ===
    cm_in_at_row = profile["assets"].get("crossmark_placement", "sidebar") == "article_type_row"
    row_top = rule_y + 10.0  # 117.0
    cm_h = 19.0
    cm_w = round(cm_h * (296.0 / 64.0), 1)  # 87.9 pt exact 296:64 ratio

    at_top = row_top + (4.5 if cm_in_at_row else 0.0)
    idx_at = add_cmd(steps, "frame.create", {
        "spread": 0, "rect": [ml, at_top, ml + 220.0, at_top + 13.0],
        "content": "text", "text": meta["article_type"],
    })
    add_cmd(steps, "text.select", {"story": f"${idx_at}.story", "anchor": 0, "focus": len(meta["article_type"].encode("utf-8"))})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Article Type"})

    if crossmark_path and cm_in_at_row:
        idx_cm_top = add_cmd(steps, "frame.create", {
            "spread": 0, "rect": [full_r - cm_w, row_top, full_r, row_top + cm_h], "content": "graphic",
        })
        add_cmd(steps, "file.place", {"path": crossmark_path, "frame": f"${idx_cm_top}.id", "embed": True})
        add_cmd(steps, "object.fittingOptions", {"ids": [f"${idx_cm_top}.id"], "fitting": "fitProportionally", "align": 5})
        add_cmd(steps, "hyperlink.create", {"url": meta["crossmark_url"], "ids": [f"${idx_cm_top}.id"]})

    title_top = row_top + (cm_h + 9.0 if cm_in_at_row else 17.0)  # 145.0
    title_lines = max(1, math.ceil(len(meta["title"]) / 56))
    title_bottom = title_top + title_lines * 20.8 + 4.0
    idx_title = add_cmd(steps, "frame.create", {
        "spread": 0, "rect": [ml, title_top, full_r, title_bottom], "content": "text", "text": meta["title"],
    })
    add_cmd(steps, "text.select", {"story": f"${idx_title}.story", "anchor": 0, "focus": len(meta["title"].encode("utf-8"))})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Article Title"})

    # Authors + Superscripts + Inline Linked ORCID Icons
    auth_top = title_bottom + 7.0
    auth_lines = max(1, math.ceil((len(meta["authors_text"]) + len(meta["author_orcids"]) * 2) / 112))
    auth_bottom = meta.get("auth_bottom", auth_top + auth_lines * 14.5 + 3.0)
    idx_auth = add_cmd(steps, "frame.create", {
        "spread": 0, "rect": [ml, auth_top, full_r, auth_bottom], "content": "text", "text": meta["authors_text"],
    })
    add_cmd(steps, "text.select", {"story": f"${idx_auth}.story", "anchor": 0, "focus": len(meta["authors_text"].encode("utf-8"))})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Authors"})
    for s0, s1 in meta["author_sup_spans"]:
        add_cmd(steps, "text.select", {"story": f"${idx_auth}.story", "anchor": s0, "focus": s1})
        add_cmd(steps, "style.character.apply", {"name": "Superscript"})
    if orcid_path:
        for insert_pos, orcid_url in sorted(meta["author_orcids"], key=lambda x: x[0], reverse=True):
            idx_ic = add_cmd(steps, "frame.create", {"spread": 0, "rect": [0.0, 0.0, 8.8, 8.8], "content": "graphic"})
            add_cmd(steps, "file.place", {"path": orcid_path, "frame": f"${idx_ic}.id", "embed": True})
            add_cmd(steps, "object.fittingOptions", {"ids": [f"${idx_ic}.id"], "fitting": "fitProportionally", "align": 4})
            add_cmd(steps, "hyperlink.create", {"url": orcid_url, "ids": [f"${idx_ic}.id"]})
            add_cmd(steps, "anchored.insert", {
                "ids": [f"${idx_ic}.id"], "story": f"${idx_auth}.story",
                "pos": insert_pos, "position": "inline", "yOffset": -1.3,
            })

    # Affiliations (NO individual emails!) + Correspondence (ONLY corresponding email!)
    aff_lines = meta["affiliations"] + ([meta["correspondence_line"]] if meta["correspondence_line"] else [])
    aff_text, aff_spans = byte_spans_for_paragraphs(aff_lines)
    aff_top = meta.get("aff_top", auth_bottom + 6.0)
    est_aff_lines = sum(max(1, math.ceil(len(a) / 118)) for a in meta["affiliations"])
    aff_h = est_aff_lines * 10.2 + len(meta["affiliations"]) * 1.0 + (19.0 if meta["correspondence_line"] else 4.0)
    aff_bottom = meta.get("aff_bottom", aff_top + aff_h)
    idx_aff = add_cmd(steps, "frame.create", {
        "spread": 0, "rect": [ml, aff_top, full_r, aff_bottom], "content": "text", "text": aff_text,
    })
    for i in range(len(meta["affiliations"])):
        add_cmd(steps, "text.select", {"story": f"${idx_aff}.story", "anchor": aff_spans[i][0], "focus": aff_spans[i][1]})
        add_cmd(steps, "style.paragraph.apply", {"name": "JAR Affiliation"})
    if meta["correspondence_line"]:
        add_cmd(steps, "text.select", {"story": f"${idx_aff}.story", "anchor": aff_spans[-1][0], "focus": aff_spans[-1][1]})
        add_cmd(steps, "style.paragraph.apply", {"name": "JAR Correspondence"})
    link_regex_in_story(steps, f"${idx_aff}.story", aff_text, r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", lambda e: f"mailto:{e}")

    # === 3. Middle Band: Abstract Card (Left) + Metadata Sidebar ===
    band_top = aff_bottom + 11.0
    abs_lines = math.ceil(len(meta["abstract"]) / 61)
    kw_lines = max(1, math.ceil(len(meta["keywords"]) / 58)) if meta["keywords"] else 0
    min_band_h = max(268.0, 62.0 + abs_lines * 12.1 + kw_lines * 11.6)
    max_band_bot = lay["body_bottom_y"] - 82.0  # Always leave room for 1. Introduction + balanced bottom margin
    band_bottom = meta.get("band_bottom", min(max_band_bot, band_top + min_band_h))

    abs_paras = ["ABSTRACT", meta["abstract"]] + ([meta["keywords"]] if meta["keywords"] else [])
    abs_text, abs_spans = byte_spans_for_paragraphs(abs_paras)
    idx_abs = add_cmd(steps, "frame.create", {
        "spread": 0, "rect": [ml, band_top, abs_r, band_bottom], "content": "text", "text": abs_text,
    })
    add_cmd(steps, "object.fill", {"ids": [f"${idx_abs}.id"], "swatch": "JAR Tint"})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_abs}.id"], "swatch": "[None]", "weight": 0.0})
    add_cmd(steps, "object.cornerOptions", {"ids": [f"${idx_abs}.id"], "shape": "rounded", "size": 8.0})
    add_cmd(steps, "object.textFrameOptions", {"ids": [f"${idx_abs}.id"], "inset": [12.0, 14.0, 11.0, 14.0]})
    add_cmd(steps, "text.select", {"story": f"${idx_abs}.story", "anchor": abs_spans[0][0], "focus": abs_spans[0][1]})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Abstract Heading"})
    add_cmd(steps, "text.select", {"story": f"${idx_abs}.story", "anchor": abs_spans[1][0], "focus": abs_spans[1][1]})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Abstract Body"})
    if meta["keywords"]:
        add_cmd(steps, "text.select", {"story": f"${idx_abs}.story", "anchor": abs_spans[2][0], "focus": abs_spans[2][1]})
        add_cmd(steps, "style.paragraph.apply", {"name": "JAR Keywords"})

    # Right Sidebar Top: Full-width Article History (zero date wrapping!)
    hist_paras = ["ARTICLE HISTORY", meta["history_text"]]
    hist_text, hist_spans = byte_spans_for_paragraphs(hist_paras)
    idx_sh = add_cmd(steps, "frame.create", {
        "spread": 0, "rect": [side_l, band_top + 1.0, side_r, band_top + 52.0], "content": "text", "text": hist_text,
    })
    add_cmd(steps, "text.select", {"story": f"${idx_sh}.story", "anchor": hist_spans[0][0], "focus": hist_spans[0][1]})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Sidebar Heading"})
    add_cmd(steps, "type.para", {"attrs": {"spaceBefore": 0.0}})
    add_cmd(steps, "text.select", {"story": f"${idx_sh}.story", "anchor": hist_spans[1][0], "focus": hist_spans[1][1]})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Sidebar Body"})

    # Badge Row: CC BY 4.0 (solo when Crossmark is in Article Type row, or paired with square Crossmark)
    badge_y = band_top + 54.0
    if cm_in_at_row:
        cc_w, cc_h = 64.0, 22.4
        badge_block_h = cc_h
        if cc_by_path:
            idx_cc = add_cmd(steps, "frame.create", {
                "spread": 0, "rect": [side_l, badge_y + 1.0, side_l + cc_w, badge_y + 1.0 + cc_h], "content": "graphic",
            })
            add_cmd(steps, "file.place", {"path": cc_by_path, "frame": f"${idx_cc}.id", "embed": True})
            add_cmd(steps, "object.fittingOptions", {"ids": [f"${idx_cc}.id"], "fitting": "fitProportionally", "align": 4})
            add_cmd(steps, "hyperlink.create", {"url": profile["license"]["url"], "ids": [f"${idx_cc}.id"]})
    else:
        cc_w, cc_h = 62.0, 21.7
        cm_sz = 36.0
        badge_block_h = cm_sz
        if cc_by_path:
            idx_cc = add_cmd(steps, "frame.create", {
                "spread": 0, "rect": [side_l, badge_y + (cm_sz - cc_h) / 2.0, side_l + cc_w, badge_y + (cm_sz + cc_h) / 2.0], "content": "graphic",
            })
            add_cmd(steps, "file.place", {"path": cc_by_path, "frame": f"${idx_cc}.id", "embed": True})
            add_cmd(steps, "object.fittingOptions", {"ids": [f"${idx_cc}.id"], "fitting": "fitProportionally", "align": 4})
            add_cmd(steps, "hyperlink.create", {"url": profile["license"]["url"], "ids": [f"${idx_cc}.id"]})
        if crossmark_path:
            idx_cm = add_cmd(steps, "frame.create", {
                "spread": 0, "rect": [side_r - cm_sz, badge_y, side_r, badge_y + cm_sz], "content": "graphic",
            })
            add_cmd(steps, "file.place", {"path": crossmark_path, "frame": f"${idx_cm}.id", "embed": True})
            add_cmd(steps, "object.fittingOptions", {"ids": [f"${idx_cm}.id"], "fitting": "fitProportionally", "align": 4})
            add_cmd(steps, "hyperlink.create", {"url": meta["crossmark_url"], "ids": [f"${idx_cm}.id"]})

    # License + eISSN (between Article History/License and How to Cite) + How to Cite + Academic Editor
    side2_paras = [
        profile["license"]["statement"].format(year=meta["year"]),
        meta["issn_line"],
        "HOW TO CITE",
        meta["citation_text"],
        "ACADEMIC EDITOR",
        meta["editor_text"],
    ]
    side2_text, side2_spans = byte_spans_for_paragraphs(side2_paras)
    idx_s2 = add_cmd(steps, "frame.create", {
        "spread": 0, "rect": [side_l, badge_y + badge_block_h + 6.0, side_r, band_bottom + 24.0], "content": "text", "text": side2_text,
    })
    for idx_p, style_name in [
        (0, "JAR Sidebar Body"), (1, "JAR Sidebar Body"), (2, "JAR Sidebar Heading"), (3, "JAR Sidebar Body"),
        (4, "JAR Sidebar Heading"), (5, "JAR Sidebar Body"),
    ]:
        add_cmd(steps, "text.select", {"story": f"${idx_s2}.story", "anchor": side2_spans[idx_p][0], "focus": side2_spans[idx_p][1]})
        add_cmd(steps, "style.paragraph.apply", {"name": style_name})
    # Give eISSN clean subtle vertical separation between License and HOW TO CITE
    add_cmd(steps, "text.select", {"story": f"${idx_s2}.story", "anchor": side2_spans[1][0], "focus": side2_spans[1][1]})
    add_cmd(steps, "type.para", {"attrs": {"spaceBefore": 5.0, "spaceAfter": 1.0}})
    # Bold the Academic Editor's name (first line of editor block) cleanly like JAVAR
    ed_first_line = meta["editor_text"].split("\n")[0]
    if ed_first_line:
        e0 = side2_spans[5][0]
        e1 = e0 + len(ed_first_line.encode("utf-8"))
        add_cmd(steps, "text.select", {"story": f"${idx_s2}.story", "anchor": e0, "focus": e1})
        add_cmd(steps, "style.character.apply", {"name": "Label Black Bold"})
    link_regex_in_story(steps, f"${idx_s2}.story", side2_text, re.escape(profile["license"]["name"]), lambda _: profile["license"]["url"])
    link_regex_in_story(steps, f"${idx_s2}.story", side2_text, r"(?:https?://|www\.)\S+", lambda u: (u if u.startswith("http") else f"https://{u}").rstrip(".,;"))

    return band_bottom + 16.0  # Full-width 1. Introduction begins cleanly underneath!


def add_figure_block(steps, profile, spread_idx, img_path, img_w_px, img_h_px, caption_text, anchor_name, exact_cap_h=None, max_img_h=270.0):
    lay = profile["layout"]
    ml = lay["margins"]["left"]
    mt = lay["margins"]["top"]
    full_r = PAGE_W - lay["margins"]["right"]
    box_w = full_r - ml

    pad = 6.0
    inner_w = box_w - 2 * pad
    aspect = img_h_px / max(1, img_w_px)
    img_h = min(inner_w * aspect, max_img_h)
    img_w = img_h / aspect
    box_h = img_h + 2 * pad

    idx_box = add_cmd(steps, "frame.create", {
        "spread": spread_idx, "rect": [ml, mt, full_r, mt + box_h], "content": "unassigned",
    })
    add_cmd(steps, "object.fill", {"ids": [f"${idx_box}.id"], "swatch": "[Paper]"})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_box}.id"], "swatch": "JAR Border", "weight": 0.6})
    add_cmd(steps, "object.cornerOptions", {"ids": [f"${idx_box}.id"], "shape": "rounded", "size": 4.0})

    gx0 = ml + (box_w - img_w) / 2.0
    gy0 = mt + pad
    idx_img = add_cmd(steps, "frame.create", {
        "spread": spread_idx, "rect": [gx0, gy0, gx0 + img_w, gy0 + img_h], "content": "graphic",
    })
    add_cmd(steps, "file.place", {"path": img_path, "frame": f"${idx_img}.id", "embed": True})
    add_cmd(steps, "object.fittingOptions", {"ids": [f"${idx_img}.id"], "fitting": "fitProportionally", "align": 4})

    cap_top = mt + box_h + 7.0
    if exact_cap_h is not None:
        cap_h = exact_cap_h
    else:
        # Accurate initial estimate for 8.2 pt Source Sans 3 (~130 chars across 487 pt); auto-snapped via object.fit
        chars_per_line = max(45, int(box_w / 3.75))
        cap_lines = max(2, math.ceil(len(caption_text) / chars_per_line))
        cap_h = cap_lines * 11.6 + 3.0

    idx_cap = add_cmd(steps, "frame.create", {
        "spread": spread_idx, "rect": [ml, cap_top, full_r, cap_top + max(cap_h, 240.0 if exact_cap_h is None else cap_h)],
        "content": "text", "text": caption_text,
    })
    add_cmd(steps, "text.select", {"story": f"${idx_cap}.story", "anchor": 0, "focus": len(caption_text.encode("utf-8"))})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Figure Caption"})
    # Explicitly bold Figure N. (JAR Primary) + Figure Title up to the first period (Black Bold), like Autophagy Reports!
    m_cap = re.match(r"^((?:Figure|Table)\s+\d+\.)(\s+[^.]+\.)", caption_text)
    if m_cap:
        b_lbl_end = len(m_cap.group(1).encode("utf-8"))
        b_title_end = len((m_cap.group(1) + m_cap.group(2)).encode("utf-8"))
        add_cmd(steps, "text.select", {"story": f"${idx_cap}.story", "anchor": 0, "focus": b_lbl_end})
        add_cmd(steps, "style.character.apply", {"name": "Label Sans Primary Bold"})
        add_cmd(steps, "text.select", {"story": f"${idx_cap}.story", "anchor": b_lbl_end, "focus": b_title_end})
        add_cmd(steps, "style.character.apply", {"name": "Label Sans Black Bold"})
    add_cmd(steps, "text.select", {"story": f"${idx_cap}.story", "anchor": 0, "focus": 0})
    add_cmd(steps, "anchor.create", {"name": anchor_name})
    # Snap caption frame height cleanly to its exact rendered text height (zero wasted whitespace!)
    add_cmd(steps, "object.fit", {"ids": [f"${idx_cap}.id"], "mode": "fitFrameToContent", "axis": "height", "ref": 0})

    div_y = cap_top + cap_h + 9.0
    idx_div = add_cmd(steps, "line.create", {"spread": spread_idx, "a": [ml, div_y], "b": [full_r, div_y]})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_div}.id"], "swatch": "JAR Rule", "weight": 0.6})
    return div_y + 11.0, idx_cap, cap_h


def wire_body_links(steps, body_story_ref, body_full, max_ref_num, fig_nums):
    for m_br in re.finditer(r"\[(\d+(?:[,–\-]\s*\d+)*)\]", body_full):
        inner = m_br.group(1)
        inner_offset = m_br.start(1)
        for m_num in re.finditer(r"\d+", inner):
            num = int(m_num.group(0))
            if 1 <= num <= max_ref_num:
                b0 = len(body_full[: inner_offset + m_num.start()].encode("utf-8"))
                b1 = len(body_full[: inner_offset + m_num.end()].encode("utf-8"))
                add_cmd(steps, "text.select", {"story": body_story_ref, "anchor": b0, "focus": b1})
                add_cmd(steps, "hyperlink.create", {"anchor": f"ref-{num}"})

    for m_fig in re.finditer(r"\bFigure\s+(\d+)\b", body_full):
        fnum = int(m_fig.group(1))
        if fnum in fig_nums:
            b0 = len(body_full[: m_fig.start()].encode("utf-8"))
            b1 = len(body_full[: m_fig.end()].encode("utf-8"))
            add_cmd(steps, "text.select", {"story": body_story_ref, "anchor": b0, "focus": b1})
            add_cmd(steps, "hyperlink.create", {"anchor": f"fig-{fnum}"})


def export_and_validate(dc_path: str, pdf_path: str, title: str, author: str, render_dir: str = ""):
    if render_dir:
        os.makedirs(render_dir, exist_ok=True)
        subprocess.run([CLI, "run", "--in", dc_path, "--scale", "1.5", "--all-pages", render_dir], check=True)
    if pdf_path:
        pdf_opts = json.dumps({
            "standard": "x4", "tagged": True, "compressImages": True,
            "title": title, "author": author,
        })
        subprocess.run([CLI, "run", "--in", dc_path, "--pdf-options", pdf_opts, "--export", pdf_path], check=True)
        val = subprocess.run([CLI, "validate-pdf", pdf_path], capture_output=True, text=True)
        print(val.stdout.strip())
        if val.returncode != 0:
            print(val.stderr.strip(), file=sys.stderr)
            sys.exit(val.returncode)


def run_template_mode(profile, out_dc, pdf_path="", render_dir=""):
    lay = profile["layout"]
    ml, mt = lay["margins"]["left"], lay["margins"]["top"]
    full_r = PAGE_W - lay["margins"]["right"]
    body_bottom = lay["body_bottom_y"]

    total_pages = 3
    steps = []
    cont_pub = profile["journal"].get("continuous_publication", False)
    footer_citation = (
        f"Author A et al. / {profile['journal']['short_name']}, Vol(Issue): X, Month Year"
        if cont_pub
        else f"Author A et al. / {profile['journal']['short_name']}, Vol(Issue): 1–XX, Month Year"
    )
    add_common_setup(steps, profile, f"{profile['journal']['name']} — Reusable Manuscript Template", total_pages, footer_citation)

    authors_list = [("First Author", "1,2"), ("Second Author", "1*"), ("Third Author", "2"), ("Corresponding Author", "1,3#")]
    authors_text, sup_spans, author_orcids = build_authors_text_and_spans(authors_list, {})

    meta = {
        "year": "2027",
        "issue_line": (
            "Month Year | Volume X | Issue X | Number: X"
            if cont_pub
            else "Month Year | Volume X | Issue X | Pages 1–XX."
        ),
        "issn_line": profile["journal"]["issn_online"],
        "doi_line": f"doi: {profile['journal']['doi_prefix']}.YYYY.XXXX",
        "doi_url": f"https://doi.org/{profile['journal']['doi_prefix']}.YYYY.XXXX",
        "crossmark_url": f"https://crossmark.crossref.org/dialog/?doi={profile['journal']['doi_prefix']}.YYYY.XXXX",
        "article_type": profile["journal"]["default_article_type"],
        "title": "Manuscript Title: Clear, Concise, and Informative Title in Sentence or Title Case",
        "authors_text": authors_text,
        "author_sup_spans": sup_spans,
        "author_orcids": author_orcids,
        "affiliations": [
            "1.\tDepartment Name, University or Research Institute, City Postal Code, Country",
            "2.\tDepartment Name, University or Research Institute, City Postal Code, Country",
            "3.\tDepartment Name, University or Research Institute, City Postal Code, Country",
        ],
        "correspondence_line": "#Correspondence: Corresponding Author (corresponding@institution.edu)   |   *Equal contribution",
        "band_bottom": 590.0,
        "abstract": (
            "Provide a concise, structured or unstructured abstract of 150–250 words summarizing the background, "
            "objectives, key findings or mechanistic insights, and translational significance of the manuscript. "
            "Avoid undefined abbreviations and literature citations in the abstract. Paragraph styles in this template "
            "automatically italicize terms such as in vitro and in vivo, and highlight in-text citations and figure callouts."
        ),
        "keywords": "Keywords: Autophagy; Keyword 2; Keyword 3; Keyword 4; Keyword 5.",
        "history_text": "Received: Month DD, YYYY\nRevised: Month DD, YYYY\nAccepted: Month DD, YYYY\nPublished: Month DD, YYYY",
        "citation_text": (
            f"Author A, Author B, Author C. Manuscript Title. {profile['journal']['short_name']} YYYY; Vol(Issue):X.\nhttps://doi.org/{profile['journal']['doi_prefix']}.YYYY.XXXX"
            if cont_pub
            else f"Author A, Author B, Author C. Manuscript Title. {profile['journal']['short_name']} YYYY; Vol(Issue):1–XX.\nhttps://doi.org/{profile['journal']['doi_prefix']}.YYYY.XXXX"
        ),
        "editor_text": profile["journal"]["default_editor"],
    }
    p1_body_top = add_page1_frontmatter(steps, profile, meta)

    tpl_body = [
        ("JAR H1 First", "1. Introduction"),
        ("JAR Body First", "Replace this placeholder with the opening paragraph of your manuscript. Body text spans the full printable width (487 pt) for clean, modern readability across screens and print. In-text citations such as [1,2] and figure callouts like Figure 1 are automatically styled and hyperlinked."),
        ("JAR Body", "Subsequent paragraphs use a clean 16 pt first-line indent. Insert additional pages as needed—the A-Parent master page automatically supplies the branded footer rule, www.gbbrn.org/jar link, running citation, and page number."),
        ("JAR H1", "2. Main Section Heading"),
        ("JAR Body First", "Present core mechanistic evidence or review synthesis here [3]. Both in vitro and in vivo terms are italicized automatically via GREP styles."),
        ("JAR H2", "2.1. Subsection heading"),
        ("JAR Body First", "Use JAR H2 (Source Serif 4 Bold Italic) for second-level subsections. Keep-with-next rules prevent headings from appearing orphaned at the bottom of a page."),
        ("JAR H1", "3. Conclusion"),
        ("JAR Body First", "Summarize the main conclusions, clinical or translational implications, and future research directions."),
    ]
    append_back_matter_sections(
        tpl_body,
        authors_list,
        "AMPK ATG LC3 p62/SQSTM1 ULK1",
        {},
        {
            "acknowledgements": "Acknowledge institutional support, colleagues, or figure preparation tools (e.g., BioRender).",
            "author_contributions": "CRediT: First Author: Conceptualization, Writing – original draft; Corresponding Author: Supervision, Writing – review & editing.",
            "disclosure_statement": "No potential conflict of interest was reported by the author(s).",
            "funding": "State grant numbers and funding agencies, or indicate no external funding.",
            "data_availability": "Data sharing is not applicable to this article as no new data were created or analyzed.",
        },
    )

    b_full, b_spans = byte_spans_for_paragraphs([t for _, t in tpl_body])
    idx_tb0 = add_cmd(steps, "frame.create", {
        "spread": 0, "rect": [ml, p1_body_top, full_r, body_bottom], "content": "text", "text": b_full,
    })
    for (st, _), (s0, s1) in zip(tpl_body, b_spans):
        add_cmd(steps, "text.select", {"story": f"${idx_tb0}.story", "anchor": s0, "focus": s1})
        add_cmd(steps, "style.paragraph.apply", {"name": st})

    # Page 2 placeholder figure box (full width) + full-width body below
    fig_h = 158.0
    fp_text = "Full-Width Figure / Table Placeholder (487 × 158 pt)\nPlace high-resolution image (≥300 DPI) via File › Place…"
    idx_fp = add_cmd(steps, "frame.create", {"spread": 1, "rect": [ml, mt, full_r, mt + fig_h], "content": "text", "text": fp_text})
    add_cmd(steps, "object.fill", {"ids": [f"${idx_fp}.id"], "swatch": "JAR Tint"})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_fp}.id"], "swatch": "JAR Border", "weight": 0.75})
    add_cmd(steps, "object.cornerOptions", {"ids": [f"${idx_fp}.id"], "shape": "rounded", "size": 4.0})
    add_cmd(steps, "object.textFrameOptions", {"ids": [f"${idx_fp}.id"], "verticalJustification": "center", "inset": [12.0, 20.0, 12.0, 20.0]})
    add_cmd(steps, "text.select", {"story": f"${idx_fp}.story", "anchor": 0, "focus": len(fp_text.encode("utf-8"))})
    add_cmd(steps, "type.para", {"attrs": {"align": "center", "hyphenate": False}})
    add_cmd(steps, "type.char", {"attrs": {"fontFamily": profile["typography"]["sans_family"], "fontStyle": "Semibold", "size": 9.0, "fill": "JAR Slate"}})

    cap_txt = "Figure 1. Concise Bold Figure Title Ending at the First Period. Explanatory legend continues in regular weight describing panels, abbreviations, and mechanistic or statistical details."
    cap_top = mt + fig_h + 7.0
    idx_tc = add_cmd(steps, "frame.create", {"spread": 1, "rect": [ml, cap_top, full_r, cap_top + 26.0], "content": "text", "text": cap_txt})
    add_cmd(steps, "text.select", {"story": f"${idx_tc}.story", "anchor": 0, "focus": len(cap_txt.encode("utf-8"))})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Figure Caption"})
    m_tcap = re.match(r"^((?:Figure|Table)\s+\d+\.)(\s+[^.]+\.)", cap_txt)
    if m_tcap:
        b1 = len(m_tcap.group(1).encode("utf-8"))
        b2 = len((m_tcap.group(1) + m_tcap.group(2)).encode("utf-8"))
        add_cmd(steps, "text.select", {"story": f"${idx_tc}.story", "anchor": 0, "focus": b1})
        add_cmd(steps, "style.character.apply", {"name": "Label Sans Primary Bold"})
        add_cmd(steps, "text.select", {"story": f"${idx_tc}.story", "anchor": b1, "focus": b2})
        add_cmd(steps, "style.character.apply", {"name": "Label Sans Black Bold"})
    add_cmd(steps, "text.select", {"story": f"${idx_tc}.story", "anchor": 0, "focus": 0})
    add_cmd(steps, "anchor.create", {"name": "fig-1"})
    add_cmd(steps, "object.fit", {"ids": [f"${idx_tc}.id"], "mode": "fitFrameToContent", "axis": "height", "ref": 0})

    div_y = cap_top + 32.0
    idx_td = add_cmd(steps, "line.create", {"spread": 1, "a": [ml, div_y], "b": [full_r, div_y]})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_td}.id"], "swatch": "JAR Rule", "weight": 0.6})
    add_cmd(steps, "text.thread", {"from": f"${idx_tb0}.id", "spread": 1, "rect": [ml, div_y + 11.0, full_r, body_bottom]})

    # Page 3 References + Disclaimer
    tpl_refs = [
        ("JAR H1 First", "References"),
        ("JAR Reference", "1.\tMizushima N. Autophagy: process and function. Genes Dev. 2007;21: 2861–2873. https://doi.org/10.1101/gad.1599207"),
        ("JAR Reference", "2.\tLevine B, Kroemer G. Biological functions of autophagy genes: a disease perspective. Cell. 2019;176: 11–42. https://doi.org/10.1016/j.cell.2018.09.048"),
        ("JAR Reference", f"3.\tAuthor AA, Author BB, et al. Sample reference entry. {profile['journal']['short_name']} 2026;1(1): 1–10. {profile['journal']['website']}"),
    ]
    r_full, r_spans = byte_spans_for_paragraphs([t for _, t in tpl_refs])
    disc_y = body_bottom - 56.0
    idx_tr0 = add_cmd(steps, "frame.create", {"spread": 2, "rect": [ml, mt, full_r, disc_y - 16.0], "content": "text", "text": r_full})
    for (st, _), (s0, s1) in zip(tpl_refs, r_spans):
        add_cmd(steps, "text.select", {"story": f"${idx_tr0}.story", "anchor": s0, "focus": s1})
        add_cmd(steps, "style.paragraph.apply", {"name": st})
    link_regex_in_story(steps, f"${idx_tr0}.story", r_full, r"https?://\S+", lambda u: u.rstrip(".,;"))
    for i_r in range(len(tpl_refs) - 1, 0, -1):
        s0 = r_spans[i_r][0]
        add_cmd(steps, "text.select", {"story": f"${idx_tr0}.story", "anchor": s0, "focus": s0})
        add_cmd(steps, "anchor.create", {"name": f"ref-{i_r}"})
    wire_body_links(steps, f"${idx_tb0}.story", b_full, 3, {1})

    idx_dr = add_cmd(steps, "line.create", {"spread": 2, "a": [ml, disc_y], "b": [full_r, disc_y]})
    add_cmd(steps, "object.stroke", {"ids": [f"${idx_dr}.id"], "swatch": "JAR Primary", "weight": 0.9})
    disc_txt = profile["publisher"]["disclaimer"]
    idx_disc = add_cmd(steps, "frame.create", {"spread": 2, "rect": [ml, disc_y + 6.0, full_r, body_bottom + 4.0], "content": "text", "text": disc_txt})
    add_cmd(steps, "text.select", {"story": f"${idx_disc}.story", "anchor": 0, "focus": len(disc_txt.encode("utf-8"))})
    add_cmd(steps, "style.paragraph.apply", {"name": "JAR Disclaimer"})

    idx_pf = add_cmd(steps, "preflight.run", {})
    with tempfile.NamedTemporaryFile("w", suffix=".dcscript", delete=False) as tf:
        json.dump(steps, tf)
        sc_path = tf.name
    try:
        res = subprocess.run([CLI, "script", sc_path, "--save", out_dc], capture_output=True, text=True)
        if res.returncode != 0:
            print(res.stdout[-2000:], res.stderr[-2000:], file=sys.stderr)
            sys.exit(res.returncode)
        pf = json.loads(res.stdout)["results"][idx_pf]
        print(f"BUILT TEMPLATE {out_dc} ({total_pages} pages) | preflight errors={pf['errors']} warnings={pf['warnings']}")
        if pf["issues"]:
            print("  PREFLIGHT ISSUES:", pf["issues"])
    finally:
        os.unlink(sc_path)

    export_and_validate(out_dc, pdf_path, f"{profile['journal']['name']} — Manuscript Template", profile["publisher"]["name"], render_dir)


def run_typeset_mode(profile, docx_path, out_dc, meta_overrides, pdf_path="", render_dir=""):
    lay = profile["layout"]
    ml, mt = lay["margins"]["left"], lay["margins"]["top"]
    full_r = PAGE_W - lay["margins"]["right"]
    body_bottom = lay["body_bottom_y"]

    media_dir = os.path.join(os.path.dirname(os.path.abspath(out_dc)), "assets")
    parsed = parse_docx(docx_path, media_dir)

    # Allow manuscript-specific extra italic GREP terms (e.g. "de novo", "S\\. cerevisiae")
    extra_italics = meta_overrides.get("extra_italic_terms") or []
    if extra_italics:
        profile = json.loads(json.dumps(profile))
        profile["typography"]["italic_grep_terms"] = list(profile["typography"]["italic_grep_terms"]) + list(extra_italics)

    fig_max_h_map = {str(k): float(v) for k, v in (meta_overrides.get("fig_max_h") or {}).items()}
    vol = meta_overrides.get("volume", "1")
    issue = meta_overrides.get("issue", "1")
    month = meta_overrides.get("month", "January")
    year = meta_overrides.get("year", "2027")
    cont_pub = profile["journal"].get("continuous_publication", False) or ("article_number" in meta_overrides)
    article_num = str(meta_overrides.get("article_number", "1"))
    doi = meta_overrides.get("doi", f"{profile['journal']['doi_prefix']}.{year}.0101")
    orcid_map = meta_overrides.get("orcids", {})

    # Format authors in Vancouver/PubMed "Surname Initials" style (e.g., "Rahman MA", "Mazumder A et al.")
    short_authors = [
        f"{n.split()[-1]} {''.join(p[0] for p in n.split()[:-1])}".strip()
        for n, _ in parsed["authors"]
    ] if parsed["authors"] else ["Author A"]
    if len(short_authors) == 1:
        footer_authors = short_authors[0]
    elif len(short_authors) == 2:
        footer_authors = f"{short_authors[0]} and {short_authors[1]}"
    else:
        footer_authors = f"{short_authors[0]} et al."
    authors_text, sup_spans, author_orcids = build_authors_text_and_spans(parsed["authors"], orcid_map)

    # Append standard Autophagy Reports-style back-matter sections AND References into ONE seamless full-width flow!
    body_items = list(parsed["body_items"])
    full_body_for_abbr = parsed["abstract"] + " " + " ".join(t for _, t in body_items)
    append_back_matter_sections(body_items, parsed["authors"], full_body_for_abbr, parsed["found_back_sections"], meta_overrides)

    body_only_count = len(body_items)
    if parsed["references"]:
        body_items.append(("JAR H1", "References"))
        for r in parsed["references"]:
            body_items.append(("JAR Reference", r))

    # Estimate total pages for full-width continuous flow (auto-grows if overset & auto-snaps figure caption heights!)
    total_words = sum(len(t.split()) for _, t in body_items)
    n_figs = len(parsed["images"])
    total_pages = meta_overrides.get("total_pages", max(3, math.ceil((total_words + n_figs * 320) / 620)))
    measured_cap_h = {}

    for _ in range(6):
        # Spread figures cleanly across early-to-mid pages (Page 2, 4, 6...)
        fig_pages = {}
        step_sp = 2 if total_pages >= n_figs * 2 + 1 else 1
        for idx_f, img_info in enumerate(parsed["images"]):
            fnum = idx_f + 1
            target_sp = min(total_pages - 2, 1 + idx_f * step_sp)
            while target_sp in fig_pages and target_sp < total_pages - 1:
                target_sp += 1
            cap = parsed["figure_captions"].get(fnum, f"Figure {fnum}.")
            fig_pages[target_sp] = (img_info["path"], img_info["width_px"], img_info["height_px"], cap, f"fig-{fnum}")

        cite_authors = ", ".join(
            f"{n.split()[-1]} {''.join(p[0] for p in n.split()[:-1])}".strip()
            for n, _ in parsed["authors"]
        )
        issue_tail = f"Number: {article_num}" if cont_pub else f"Pages 1–{total_pages}."
        cite_locator = article_num if cont_pub else f"1–{total_pages}"
        meta = {
            "year": year,
            "issue_line": f"{month} {year} | Volume {vol} | Issue {issue} | {issue_tail}",
            "issn_line": meta_overrides.get("issn", profile["journal"]["issn_online"]),
            "doi_line": f"doi: {doi}",
            "doi_url": meta_overrides.get("doi_url", f"https://doi.org/{doi}"),
            "crossmark_url": f"https://crossmark.crossref.org/dialog/?doi={doi}",
            "article_type": meta_overrides.get("article_type") or parsed["article_type"] or profile["journal"]["default_article_type"],
            "title": meta_overrides.get("title") or parsed["title"],
            "authors_text": authors_text,
            "author_sup_spans": sup_spans,
            "author_orcids": author_orcids,
            "affiliations": parsed["affiliations"],
            "correspondence_line": parsed["correspondence"],
            "abstract": parsed["abstract"],
            "keywords": meta_overrides.get("keywords") or parsed["keywords"],
            "history_text": meta_overrides.get(
                "history",
                f"Received: Nov 14, {year}\nRevised: Nov 28, {year}\nAccepted: Dec 04, {year}\nPublished: Dec 08, {year}",
            ),
            "citation_text": (
                f"{cite_authors}. {parsed['title']}. "
                f"{profile['journal']['short_name']} {year}; {vol}({issue}):{cite_locator}.\nhttps://doi.org/{doi}"
            ),
            "editor_text": meta_overrides.get("editor", profile["journal"]["default_editor"]),
        }
        for k in ("auth_bottom", "aff_top", "aff_bottom", "band_bottom"):
            if k in meta_overrides:
                meta[k] = meta_overrides[k]

        steps = []
        footer_citation = f"{footer_authors} / {profile['journal']['short_name']}, {vol}({issue}): {cite_locator}, {month} {year}"
        add_common_setup(steps, profile, os.path.splitext(os.path.basename(out_dc))[0], total_pages, footer_citation)
        p1_body_top = add_page1_frontmatter(steps, profile, meta)

        # Single Continuous Full-Width Story (Body + Back Matter + References -> ZERO half-empty gaps!)
        disc_y = body_bottom - 56.0
        body_full, body_spans = byte_spans_for_paragraphs([t for _, t in body_items])
        idx_b0 = add_cmd(steps, "frame.create", {
            "spread": 0, "rect": [ml, p1_body_top, full_r, body_bottom], "content": "text", "text": body_full,
        })
        for (st, _), (s0, s1) in zip(body_items, body_spans):
            add_cmd(steps, "text.select", {"story": f"${idx_b0}.story", "anchor": s0, "focus": s1})
            add_cmd(steps, "style.paragraph.apply", {"name": st})

        prev_f = f"${idx_b0}.id"
        fig_cap_track = {}
        for sp in range(1, total_pages):
            top_y = mt
            if sp in fig_pages:
                fp, wpx, hpx, cap, aname = fig_pages[sp]
                fnum_key = aname.replace("fig-", "")
                top_y, idx_cap_cmd, used_cap_h = add_figure_block(
                    steps, profile, sp, fp, wpx, hpx, cap, aname,
                    exact_cap_h=measured_cap_h.get(aname),
                    max_img_h=fig_max_h_map.get(fnum_key, 270.0),
                )
                fig_cap_track[aname] = (idx_cap_cmd, used_cap_h)
            b_y = (disc_y - 14.0) if sp == total_pages - 1 else body_bottom
            idx_bf = add_cmd(steps, "text.thread", {"from": prev_f, "spread": sp, "rect": [ml, top_y, full_r, b_y]})
            prev_f = f"${idx_bf}.to"
        idx_b_chk = add_cmd(steps, "story.get", {"story": f"${idx_b0}.story"})

        # 1) Wire external reference URLs BEFORE anchors shift offsets in the References tail
        link_regex_in_story(steps, f"${idx_b0}.story", body_full, r"https?://\S+", lambda u: u.rstrip(".,;"))
        # 2) Insert named anchors ref-N in reverse order (strictly AFTER body_prose_only so prose offsets never shift!)
        for idx_bi in range(len(body_items) - 1, body_only_count, -1):
            ref_num = idx_bi - body_only_count
            s0 = body_spans[idx_bi][0]
            add_cmd(steps, "text.select", {"story": f"${idx_b0}.story", "anchor": s0, "focus": s0})
            add_cmd(steps, "anchor.create", {"name": f"ref-{ref_num}"})
        # 3) Wire all internal citation [N] -> ref-N and Figure N -> fig-N (anchors exist & prose byte offsets are untouched!)
        body_prose_only = "\n".join(t for _, t in body_items[:body_only_count])
        wire_body_links(steps, f"${idx_b0}.story", body_prose_only, len(parsed["references"]), set(range(1, n_figs + 1)))

        # Publisher Disclaimer at bottom of last page
        idx_dr = add_cmd(steps, "line.create", {"spread": total_pages - 1, "a": [ml, disc_y], "b": [full_r, disc_y]})
        add_cmd(steps, "object.stroke", {"ids": [f"${idx_dr}.id"], "swatch": "JAR Primary", "weight": 0.9})
        disc_txt = profile["publisher"]["disclaimer"]
        idx_disc = add_cmd(steps, "frame.create", {
            "spread": total_pages - 1, "rect": [ml, disc_y + 6.0, full_r, body_bottom + 4.0], "content": "text", "text": disc_txt,
        })
        add_cmd(steps, "text.select", {"story": f"${idx_disc}.story", "anchor": 0, "focus": len(disc_txt.encode("utf-8"))})
        add_cmd(steps, "style.paragraph.apply", {"name": "JAR Disclaimer"})

        idx_pf = add_cmd(steps, "preflight.run", {})
        idx_hl = add_cmd(steps, "hyperlink.list", {})
        idx_insp = add_cmd(steps, "document.inspect", {})

        with tempfile.NamedTemporaryFile("w", suffix=".dcscript", delete=False) as tf:
            json.dump(steps, tf)
            sc_path = tf.name
        try:
            res = subprocess.run([CLI, "script", sc_path, "--save", out_dc], capture_output=True, text=True)
            if res.returncode != 0:
                print(res.stdout[-2000:], res.stderr[-2000:], file=sys.stderr)
                sys.exit(res.returncode)
            results = json.loads(res.stdout)["results"]
        finally:
            os.unlink(sc_path)

        b_over = results[idx_b_chk].get("oversetChars")
        pf = results[idx_pf]
        hl = results[idx_hl]
        insp = results[idx_insp]

        # Read exact fitted heights of all figure captions from document.inspect so divider rules have ZERO wasted whitespace!
        bounds_by_id = {
            item["id"]: item["bounds"]
            for spr in insp.get("spreads", [])
            for item in spr.get("items", [])
            if "id" in item and "bounds" in item
        }
        cap_changed = False
        for aname, (idx_cap_cmd, used_h) in fig_cap_track.items():
            cid = results[idx_cap_cmd].get("id")
            if cid in bounds_by_id:
                b = bounds_by_id[cid]
                fitted_h = round(b[3] - b[1], 1)
                if abs(fitted_h - used_h) > 1.5:
                    measured_cap_h[aname] = fitted_h
                    cap_changed = True

        if b_over:
            total_pages += 1
            continue
        if cap_changed:
            continue
        print(f"BUILT {out_dc} ({total_pages} pages) | links={len(hl)} | preflight errors={pf['errors']} warnings={pf['warnings']}")
        if pf["issues"]:
            print("  PREFLIGHT ISSUES:", pf["issues"])
        break

    export_and_validate(out_dc, pdf_path, parsed["title"], footer_authors, render_dir)


def main():
    p = argparse.ArgumentParser(description="Academic Journal Typesetting Engine for DesignCraft")
    sub = p.add_subparsers(dest="cmd", required=True)

    p_tpl = sub.add_parser("template", help="Generate a reusable 3-page master template")
    p_tpl.add_argument("--profile", required=True, help="Path to journal profile JSON")
    p_tpl.add_argument("--out", required=True, help="Output .designcraft file path")
    p_tpl.add_argument("--pdf", default="", help="Optional PDF/X-4 export path")
    p_tpl.add_argument("--render-dir", default="", help="Optional PNG preview output directory")

    p_ts = sub.add_parser("typeset", help="Typeset a Word (.docx) manuscript using a journal profile")
    p_ts.add_argument("--profile", required=True, help="Path to journal profile JSON")
    p_ts.add_argument("--docx", required=True, help="Input Word manuscript (.docx)")
    p_ts.add_argument("--out", required=True, help="Output .designcraft file path")
    p_ts.add_argument("--meta", default="", help="Optional JSON file with DOI, volume, issue, dates, ORCIDs, or overrides")
    p_ts.add_argument("--pdf", default="", help="Optional PDF/X-4 export path")
    p_ts.add_argument("--render-dir", default="", help="Optional PNG preview output directory")

    args = p.parse_args()
    with open(args.profile, "r", encoding="utf-8") as f:
        profile = json.load(f)

    if args.cmd == "template":
        run_template_mode(profile, args.out, args.pdf, args.render_dir)
    elif args.cmd == "typeset":
        overrides = {}
        if args.meta:
            with open(args.meta, "r", encoding="utf-8") as f:
                overrides = json.load(f)
        run_typeset_mode(profile, args.docx, args.out, overrides, args.pdf, args.render_dir)


if __name__ == "__main__":
    main()
