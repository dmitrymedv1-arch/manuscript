import copy
import html as _html
import io
import json
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

import ref_formatter

st.set_page_config(page_title="SciDocx Normalizer", layout="wide")

SOFFICE_PATH = shutil.which("soffice") or shutil.which("libreoffice")

BLOCK_ROLES = [
    "Ignore",
    "Title",
    "H1 (Section)",
    "H2 (Subsection)",
    "H3 (Sub-subsection)",
    "Body text",
    "Equation",
    "Figure caption",
    "Scheme caption",
    "Table caption",
    "References heading",
    "References",
]

DEFAULT_SCRIPT_RULES_CFG = {
    "unit_format": "power",          # "power" (W·cm^{−2}) | "slash" (W/cm^{2})
    "unit_sep": "·",                 # "·" | " "
    "use_typographic_minus": True,   # "−" (U+2212) вместо "-" / "–"
    "decisions": {},                 # {item_key: {"status": "accepted"|"rejected"|"pending", "markup": str, "variants": list[str], "whole_word": bool, "category": str}}
    "custom_rules": [],              # [{"id": str, "pattern": str, "markup": str, "whole_word": bool, "enabled": bool}]
}

DEFAULT_JOURNAL_STYLE = {
    "preset_name": "Default Journal",
    "link_color": "#000000",
    "obj_link_bold": True,
    "link_bold": False,
    "link_underline": False,
    "number_headings": True,
    "toc_mode": "Нет",
    "sec_ref_prefix": "Section",
    "sec_ref_plural": "Sections",
    "fig_cap_prefix": "Figure",
    "fig_cap_sep": ". ",
    "fig_cap_bold_prefix": True,
    "fig_ref_prefix": "Fig.",
    "fig_ref_plural": "Figs.",
    "sch_cap_prefix": "Scheme",
    "sch_cap_sep": ". ",
    "sch_cap_bold_prefix": True,
    "sch_ref_prefix": "Scheme",
    "sch_ref_plural": "Schemes",
    "tbl_cap_prefix": "Table",
    "tbl_cap_sep": ". ",
    "tbl_cap_bold_prefix": True,
    "tbl_ref_prefix": "Table",
    "tbl_ref_plural": "Tables",
    "eq_align": "center",
    "eq_indent_cm": 1.25,
    "eq_num_format": "({n})",
    "eq_ref_prefix": "Eq.",
    "eq_ref_plural": "Eqs.",
    "cit_input_mode": "brackets",
    "cit_style": "brackets",
    "cit_comma_space": True,
    "cit_punct_pos": "before",
    "ref_num_format": "[{n}]\t",
    "ref_style": copy.deepcopy(ref_formatter.DEFAULT_REF_STYLE_CONFIG),
    "convert_unicode_scripts": True,
    "script_rules": copy.deepcopy(DEFAULT_SCRIPT_RULES_CFG),
}

UNICODE_SUB_MAP = str.maketrans({
    "₀": "0", "₁": "1", "₂": "2", "₃": "3", "₄": "4",
    "₅": "5", "₆": "6", "₇": "7", "₈": "8", "₉": "9",
    "₊": "+", "₋": "−", "₌": "=", "₍": "(", "₎": ")",
    "ₐ": "a", "ₑ": "e", "ₒ": "o", "ₓ": "x", "ₕ": "h",
    "ₖ": "k", "ₗ": "l", "ₘ": "m", "ₙ": "n", "ₚ": "p",
    "ₛ": "s", "ₜ": "t", "ᵢ": "i", "ⱼ": "j", "ᵣ": "r",
    "ᵤ": "u", "ᵥ": "v", "ᵦ": "β", "ᵧ": "γ", "ᵨ": "ρ",
    "ᵩ": "φ", "ᵪ": "χ",
})

UNICODE_SUP_MAP = str.maketrans({
    "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4",
    "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9",
    "⁺": "+", "⁻": "−", "⁼": "=", "⁽": "(", "⁾": ")",
    "ⁱ": "i", "ⁿ": "n", "ᵃ": "a", "ᵇ": "b", "ᶜ": "c",
    "ᵈ": "d", "ᵉ": "e", "ᶠ": "f", "ᵍ": "g", "ʰ": "h",
    "ʲ": "j", "ᵏ": "k", "ˡ": "l", "ᵐ": "m", "ᵒ": "o",
    "ᵖ": "p", "ʳ": "r", "ˢ": "s", "ᵗ": "t", "ᵘ": "u",
    "ᵛ": "v", "ʷ": "w", "ˣ": "x", "ʸ": "y", "ᶻ": "z",
})

_SUB_CHARS = "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₒₓₕₖₗₘₙₚₛₜᵢⱼᵣᵤᵥᵦᵧᵨᵩᵪ"
_SUP_CHARS = "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁱⁿᵃᵇᶜᵈᵉᶠᵍʰʲᵏˡᵐᵒᵖʳˢᵗᵘᵛʷˣʸᶻ"
UNICODE_SCRIPT_SPLIT_RE = re.compile(rf"([{_SUB_CHARS}]+|[{_SUP_CHARS}]+)")

MATH_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
CAPTION_TOKEN_RE = r"(?:S?\d+[a-z]?|[A-Z]\d*)"
REF_NUM_TOKEN_RE = r"(?:S?\d+|[A-Z]\d*)"

DOI_IN_PAYLOAD_RE = re.compile(r"(?:https?://(?:dx\.)?doi\.org/|doi:\s*)?(10\.\d{4,9}/[^\s,;\]\)]+)", re.IGNORECASE)
_ONE_CIT_ATOM = r"(?:(?:https?://(?:dx\.)?doi\.org/|doi:\s*)?10\.\d{4,9}/[^\s,;\]\)]+|\d+(?:\s*[-–—]\s*\d+)?)"
BRACKET_CIT_RE = re.compile(
    rf"(?<!Eq\.\s)(?<!Eqs\.\s)(?<!Equation\s)(?<!Equations\s)"
    rf"\[\s*({_ONE_CIT_ATOM}(?:\s*(?:[,;]|\s+[-–—]\s+)\s*{_ONE_CIT_ATOM})*)\s*\]",
    re.IGNORECASE,
)
SUP_CIT_RE = re.compile(r"@@SUP\[\(?(\d+(?:\s*[-–—,]\s*\d+)*)\)?\]@@(?![A-Z])")
_UNIT_BEFORE_SUP_RE = re.compile(
    r"(?:^|[\s(/·\-–—])(?:[nμµmc kMG]?[WVAFJSΩ]|eV|[kMG]?Hz|[nμµmc kM]?m|[nμµmk]?g|[nμµm]?L|mol|mmol|μmol|Pa|kPa|MPa|GPa|bar|atm|min|h|s|M|N)$"
)
_BACKFILL_BRACKET_RE = re.compile(r"\[([^\[\]]{6,})\]")
_ONE_DOI_ATOM = r"(?:https?://(?:dx\.)?doi\.org/|doi:\s*)?10\.\d{4,9}/[^\s,;\]\)]+"
_BARE_DOI_LIST_RE = re.compile(
    rf"{_ONE_DOI_ATOM}(?:\s*(?:[,;]|\s+[-–—]\s+)\s*{_ONE_DOI_ATOM})*",
    re.IGNORECASE,
)


# ==============================================================================
# 1. СОСТОЯНИЕ И КОНВЕРТАЦИЯ .DOC
# ==============================================================================

def init_session_state():
    if "style_cfg" not in st.session_state:
        st.session_state.style_cfg = copy.deepcopy(DEFAULT_JOURNAL_STYLE)
    if "script_rules" not in st.session_state.style_cfg:
        st.session_state.style_cfg["script_rules"] = copy.deepcopy(DEFAULT_SCRIPT_RULES_CFG)
    if "docx_bytes" not in st.session_state:
        st.session_state.docx_bytes = None
    if "docx_name" not in st.session_state:
        st.session_state.docx_name = ""
    if "blocks" not in st.session_state:
        st.session_state.blocks = []
    if "undo_stack" not in st.session_state:
        st.session_state.undo_stack = []
    if "output_docx_bytes" not in st.session_state:
        st.session_state.output_docx_bytes = None
    if "diagnostics" not in st.session_state:
        st.session_state.diagnostics = []
    if "script_editing_key" not in st.session_state:
        st.session_state.script_editing_key = None


def convert_doc_to_docx(file_bytes: bytes, orig_name: str) -> bytes:
    if orig_name.lower().endswith(".docx"):
        return file_bytes
    if not SOFFICE_PATH:
        raise RuntimeError("Для конвертации .doc в .docx требуется установленный LibreOffice (soffice).")
    with tempfile.TemporaryDirectory() as tmpdir:
        in_path = os.path.join(tmpdir, "input.doc")
        with open(in_path, "wb") as f:
            f.write(file_bytes)
        subprocess.run(
            [SOFFICE_PATH, "--headless", "--convert-to", "docx", "--outdir", tmpdir, in_path],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=60,
        )
        out_path = os.path.join(tmpdir, "input.docx")
        with open(out_path, "rb") as f:
            return f.read()


# ==============================================================================
# 2. ПАРСИНГ СТРУКТУРЫ DOCX
# ==============================================================================

def _extract_paragraph_text_with_sup_markers(paragraph) -> str:
    parts = []

    def _walk(el):
        for child in el:
            if child.tag == qn("w:sdt"):
                sdt_c = child.find(qn("w:sdtContent"))
                if sdt_c is not None:
                    _walk(sdt_c)
            elif child.tag == qn("w:r"):
                rPr = child.find(qn("w:rPr"))
                is_sup = False
                if rPr is not None:
                    va = rPr.find(qn("w:vertAlign"))
                    if va is not None and va.get(qn("w:val")) == "superscript":
                        is_sup = True
                for sub in child:
                    if sub.tag == qn("w:t") and sub.text:
                        parts.append(f"@@SUP[{sub.text}]@@" if is_sup else sub.text)
                    elif sub.tag == qn("w:br"):
                        parts.append(" ")
            elif child.tag == qn("w:hyperlink"):
                _walk(child)

    _walk(paragraph._p)
    return "".join(parts).replace("]@@@@SUP[", "")


def _has_equation_xml(paragraph) -> bool:
    if paragraph._p.findall(f".//{MATH_NS}oMath"):
        return True
    for obj in paragraph._p.findall(f".//{qn('w:object')}"):
        ole = obj.find(".//{urn:schemas-microsoft-com:office:office}OLEObject")
        if ole is not None:
            prog = (ole.get("ProgID") or "").lower()
            if "equation" in prog or "mathtype" in prog:
                return True
    return False


def _auto_detect_role(text: str, style_name: str, has_eq: bool, in_refs: bool) -> str:
    s = text.strip()
    st_low = (style_name or "").lower()

    # Abstract всегда игнорируется, даже если ему назначен стиль заголовка
    if re.fullmatch(r"(?:\d+(?:\.\d+)*\.?\s*)?abstract\s*[:.]?", s, re.IGNORECASE):
        return "Ignore"

    if re.fullmatch(r"(?:\d+\.\s*)?(?:references|bibliography|literature|works\s+cited)\s*[:.]?", s, re.IGNORECASE):
        return "References heading"
    if in_refs:
        return "References" if s else "Ignore"

    if has_eq and (not s or re.fullmatch(r"[\(\[]\s*[A-Za-z0-9]+\s*[\)\]]\.?", s)):
        return "Equation"

    if re.match(rf"^(?:Figure|Fig\.?)\s+{CAPTION_TOKEN_RE}\s*[\.\:\-–—•]\s*", s, re.IGNORECASE):
        return "Figure caption"
    if re.match(rf"^(?:Scheme|Схема)\s+{CAPTION_TOKEN_RE}\s*[\.\:\-–—•]\s*", s, re.IGNORECASE):
        return "Scheme caption"
    if re.match(rf"^(?:Table|Таблица)\s+{CAPTION_TOKEN_RE}\s*[\.\:\-–—•]\s*", s, re.IGNORECASE):
        return "Table caption"

    if "heading 1" in st_low or re.match(r"^\d+\.\s+[A-ZА-ЯЁ]", s):
        return "H1 (Section)"
    if "heading 2" in st_low or re.match(r"^\d+\.\d+\.?\s+[A-ZА-ЯЁ]", s):
        return "H2 (Subsection)"
    if "heading 3" in st_low or re.match(r"^\d+\.\d+\.\d+\.?\s+[A-ZА-ЯЁ]", s):
        return "H3 (Sub-subsection)"

    if not s:
        return "Ignore"
    return "Body text"


def parse_docx_structure(file_bytes: bytes) -> list[dict]:
    doc = docx.Document(io.BytesIO(file_bytes))
    blocks = []
    in_refs = False

    body_items = []
    p_counter = 0
    t_counter = 0
    for child in doc.element.body:
        if child.tag == qn("w:p"):
            body_items.append(("p", p_counter, doc.paragraphs[p_counter]))
            p_counter += 1
        elif child.tag == qn("w:tbl"):
            body_items.append(("tbl", t_counter, doc.tables[t_counter]))
            t_counter += 1

    table_cell_texts: dict[int, list[str]] = {}
    for kind, t_idx, tbl in body_items:
        if kind != "tbl":
            continue
        t_lines = []
        for tr in tbl._tbl.findall(qn("w:tr")):
            for tc in tr.findall(qn("w:tc")):
                for p_el in tc.findall(qn("w:p")):
                    cp = docx.text.paragraph.Paragraph(p_el, tbl)
                    m_txt = _extract_paragraph_text_with_sup_markers(cp).strip()
                    if m_txt:
                        t_lines.append(m_txt)
        table_cell_texts[t_idx] = t_lines

    last_table_cap_block = None
    unassigned_tables = list(range(t_counter))

    for kind, idx, obj in body_items:
        if kind == "p":
            raw = obj.text.strip()
            has_eq = _has_equation_xml(obj)
            style_name = obj.style.name if obj.style else ""
            role = _auto_detect_role(raw, style_name, has_eq, in_refs)
            if role == "References heading":
                in_refs = True
            elif not raw and not has_eq:
                role = "Ignore"

            blk = {
                "p_idx": idx,
                "id": idx + 1,
                "role": role,
                "raw_text": raw,
                "marked_text": _extract_paragraph_text_with_sup_markers(obj),
                "has_eq": has_eq,
                "table_marked_lines": [],
            }
            if role == "Table caption":
                last_table_cap_block = blk
            blocks.append(blk)
        elif kind == "tbl":
            if last_table_cap_block is not None and not last_table_cap_block["table_marked_lines"]:
                last_table_cap_block["table_marked_lines"] = table_cell_texts.get(idx, [])
                if idx in unassigned_tables:
                    unassigned_tables.remove(idx)

    tbl_cap_blocks = [b for b in blocks if b["role"] == "Table caption" and not b["table_marked_lines"]]
    for blk, t_idx in zip(tbl_cap_blocks, list(unassigned_tables)):
        blk["table_marked_lines"] = table_cell_texts.get(t_idx, [])
        unassigned_tables.remove(t_idx)

    if unassigned_tables and blocks:
        orphan_lines = []
        for t_idx in unassigned_tables:
            orphan_lines.extend(table_cell_texts.get(t_idx, []))
        blocks[0]["orphan_table_lines"] = orphan_lines

    return blocks


def detect_existing_references(blocks: list[dict]) -> dict[int, dict]:
    refs: dict[int, dict] = {}
    auto_n = 1
    for b in blocks:
        if b["role"] != "References":
            continue
        raw = b["raw_text"].strip()
        if not raw:
            continue
        m = re.match(r"^(?:\[(\d+)\]|(\d+)[\.\)])\s+(.*)$", raw)
        if m:
            num = int(m.group(1) or m.group(2))
            body = m.group(3).strip()
        else:
            m_sp = re.match(r"^(\d+)\s+(?!10\.\d{4,9}/)(.*)$", raw)
            if m_sp:
                num = int(m_sp.group(1))
                body = m_sp.group(2).strip()
            else:
                num = auto_n
                body = raw
        doi = ref_formatter.extract_doi_from_text(body)
        refs[num] = {
            "old_num": num,
            "raw": body,
            "doi": doi.lower() if doi else None,
            "doi_orig": doi,
        }
        auto_n = num + 1
    return refs


# ==============================================================================
# 3. ПЕРЕНУМЕРАЦИЯ ОБЪЕКТОВ И ЗАГОЛОВКОВ
# ==============================================================================

def _extract_caption_token(text: str, role: str) -> str:
    s = text.strip()
    if role == "Figure caption":
        m = re.match(rf"^(?:Figure|Fig\.?)\s+({CAPTION_TOKEN_RE})\b", s, re.IGNORECASE)
    elif role == "Scheme caption":
        m = re.match(rf"^(?:Scheme|Схема)\s+({CAPTION_TOKEN_RE})\b", s, re.IGNORECASE)
    elif role == "Table caption":
        m = re.match(rf"^(?:Table|Таблица)\s+({CAPTION_TOKEN_RE})\b", s, re.IGNORECASE)
    elif role == "Equation":
        m = re.search(r"[\(\[]\s*([A-Za-z0-9]+)\s*[\)\]]\s*$", s)
    else:
        m = None
    return m.group(1) if m else ""


def build_all_entity_maps(blocks: list[dict]) -> dict:
    maps = {"fig": {}, "sch": {}, "tbl": {}, "eq": {}, "sec": {}}
    order_lists = {"fig": [], "sch": [], "tbl": [], "eq": [], "sec": []}
    p_idx_to_new = {"fig": {}, "sch": {}, "tbl": {}, "eq": {}, "sec": {}}

    role_to_kind = {
        "Figure caption": "fig",
        "Scheme caption": "sch",
        "Table caption": "tbl",
        "Equation": "eq",
    }

    counters = {"fig": 0, "sch": 0, "tbl": 0, "eq": 0}
    h1, h2, h3 = 0, 0, 0

    for b in blocks:
        role = b["role"]
        if role in role_to_kind:
            kind = role_to_kind[role]
            counters[kind] += 1
            new_n = counters[kind]
            old_tok = _extract_caption_token(b["raw_text"], role) or str(new_n)
            if old_tok not in maps[kind]:
                maps[kind][old_tok] = new_n
            p_idx_to_new[kind][b["p_idx"]] = new_n
            order_lists[kind].append({"p_idx": b["p_idx"], "old": old_tok, "new": new_n, "text": b["raw_text"]})

        elif role in ("H1 (Section)", "H2 (Subsection)", "H3 (Sub-subsection)"):
            m_old = re.match(r"^(\d+(?:\.\d+)*)\.?\s+", b["raw_text"].strip())
            old_sec = m_old.group(1) if m_old else ""
            if role == "H1 (Section)":
                h1 += 1
                h2, h3 = 0, 0
                new_sec = f"{h1}"
            elif role == "H2 (Subsection)":
                if h1 == 0:
                    h1 = 1
                h2 += 1
                h3 = 0
                new_sec = f"{h1}.{h2}"
            else:
                if h1 == 0:
                    h1 = 1
                if h2 == 0:
                    h2 = 1
                h3 += 1
                new_sec = f"{h1}.{h2}.{h3}"

            if old_sec and old_sec not in maps["sec"]:
                maps["sec"][old_sec] = new_sec
            maps["sec"][new_sec] = new_sec
            p_idx_to_new["sec"][b["p_idx"]] = new_sec
            order_lists["sec"].append({
                "p_idx": b["p_idx"],
                "old": old_sec,
                "new": new_sec,
                "text": b["raw_text"],
                "role": role,
            })

    return {"maps": maps, "lists": order_lists, "p_idx_to_new": p_idx_to_new}


# ==============================================================================
# 4. ЦИТИРОВАНИЕ, ПАНЕЛИ И ПЛАН REFERENCES
# ==============================================================================

def parse_caption_panels(caption_text: str) -> dict[str, str]:
    panels: dict[str, str] = {"_all": caption_text}
    matches = list(re.finditer(r"(?:(?<=^)|(?<=[\s:;.,–—]))\(?([a-z])\)(?=\s)", caption_text))
    if not matches:
        return panels
    panels["_pre"] = caption_text[: matches[0].start()]
    for i, m in enumerate(matches):
        letter = m.group(1)
        start = m.end()
        end = matches[i + 1].start() if i + 1 < len(matches) else len(caption_text)
        panels[letter] = caption_text[start:end]
    return panels


def parse_citation_payload(payload: str) -> list[dict]:
    items = []
    tokens = re.split(r"\s*[,;]\s*|\s+[-–—]\s+", payload.strip())
    for tok in tokens:
        tok = tok.strip()
        if not tok:
            continue
        m_doi = DOI_IN_PAYLOAD_RE.fullmatch(tok)
        if m_doi:
            clean_doi = m_doi.group(1).rstrip(".")
            items.append({"type": "doi", "value": clean_doi.lower(), "orig": clean_doi})
            continue
        m_rng = re.fullmatch(r"(\d+)\s*[-–—]\s*(\d+)", tok)
        if m_rng:
            a, b = int(m_rng.group(1)), int(m_rng.group(2))
            if 1 <= a <= b <= 5000 and (b - a) <= 200:
                for n in range(a, b + 1):
                    items.append({"type": "num", "value": n})
            else:
                return []
        elif tok.isdigit():
            n = int(tok)
            if 1 <= n <= 5000:
                items.append({"type": "num", "value": n})
            else:
                return []
        else:
            return []
    return items


def _is_scientific_superscript(sup_text: str, left_context: str, right_context: str) -> bool:
    s = sup_text.strip()
    if not s or s == "0" or any(ch in s for ch in "+-−/"):
        return True
    if not re.fullmatch(r"\(?\d+(?:\s*[-–—,]\s*\d+)*\)?", s):
        return True
    if left_context and left_context[-1].isdigit():
        return True
    if left_context and not left_context[-1].isspace():
        if left_context[-1] == "/" or _UNIT_BEFORE_SUP_RE.search(left_context):
            return True
    if right_context and (right_context[0].isupper() or right_context[0] in "+-−"):
        return True
    return False


def extract_citations_from_marked_text(marked_text: str, allow_superscript: bool = False) -> list[dict]:
    found = []
    for m in BRACKET_CIT_RE.finditer(marked_text):
        items = parse_citation_payload(m.group(1))
        if items:
            found.append((m.start(), items))

    if allow_superscript:
        for m in SUP_CIT_RE.finditer(marked_text):
            raw_inner = m.group(1)
            if _is_scientific_superscript(raw_inner, marked_text[: m.start()], marked_text[m.end() :]):
                continue
            items = parse_citation_payload(raw_inner)
            if items:
                found.append((m.start(), items))

    found.sort(key=lambda x: x[0])
    result = []
    for _, items in found:
        result.extend(items)
    return result


def _expand_panel_letters(spec: str) -> list[str]:
    letters = []
    for part in re.split(r"[,&]", spec):
        part = part.strip()
        m = re.match(r"^([a-z])\s*[-–—]\s*([a-z])$", part)
        if m:
            for c in range(ord(m.group(1)), ord(m.group(2)) + 1):
                letters.append(chr(c))
        elif re.match(r"^[a-z]$", part):
            letters.append(part)
    return letters


def compute_citation_plan(
    blocks: list[dict],
    existing_refs: dict[int, dict],
    entity_data: dict,
    style_cfg: dict | None = None,
) -> dict:
    allow_sup = (style_cfg or {}).get("cit_input_mode", "brackets") == "superscript"

    doi_to_old_num: dict[str, int] = {}
    for num, info in existing_refs.items():
        if info["doi"] and info["doi"] not in doi_to_old_num:
            doi_to_old_num[info["doi"]] = num

    cap_panels = {"fig": {}, "sch": {}, "tbl": {}}
    table_bodies: dict[int, list[str]] = {}
    for kind in ("fig", "sch", "tbl"):
        for item in entity_data["lists"][kind]:
            blk = blocks[item["p_idx"]]
            cap_panels[kind][item["new"]] = parse_caption_panels(blk["marked_text"])
            if kind == "tbl":
                table_bodies[item["new"]] = blk.get("table_marked_lines", [])

    ordered_keys: list[tuple[str, object]] = []
    key_to_new: dict[tuple[str, object], int] = {}
    doi_orig_map: dict[str, str] = {}
    dedup_events: list[str] = []
    new_dois: list[str] = []

    def register_item(it: dict):
        if it["type"] == "doi":
            d_low = it["value"]
            doi_orig_map[d_low] = it["orig"]
            if d_low in doi_to_old_num:
                old_n = doi_to_old_num[d_low]
                key = ("old", old_n)
                if key not in key_to_new:
                    key_to_new[key] = len(ordered_keys) + 1
                    ordered_keys.append(key)
                    dedup_events.append(f"DOI `{it['orig']}` совпал с существующей ссылкой [{old_n}] → новый номер [{key_to_new[key]}]")
            else:
                key = ("doi", d_low)
                if key not in key_to_new:
                    key_to_new[key] = len(ordered_keys) + 1
                    ordered_keys.append(key)
                    new_dois.append(it["orig"])
        else:
            if not existing_refs:
                return
            old_n = it["value"]
            key = ("old", old_n)
            if key not in key_to_new:
                key_to_new[key] = len(ordered_keys) + 1
                ordered_keys.append(key)

    scanned_panels: set[tuple[str, int, str]] = set()
    scanned_table_bodies: set[int] = set()

    def scan_caption_for_mention(kind: str, new_num: int, panel_letters: list[str]):
        if new_num in cap_panels[kind]:
            pdict = cap_panels[kind][new_num]
            if not panel_letters:
                if (kind, new_num, "_all") not in scanned_panels:
                    scanned_panels.add((kind, new_num, "_all"))
                    for it in extract_citations_from_marked_text(pdict["_all"], allow_superscript=allow_sup):
                        register_item(it)
            else:
                if "_pre" in pdict and (kind, new_num, "_pre") not in scanned_panels:
                    scanned_panels.add((kind, new_num, "_pre"))
                    for it in extract_citations_from_marked_text(pdict["_pre"], allow_superscript=allow_sup):
                        register_item(it)
                for ltr in panel_letters:
                    if ltr in pdict and (kind, new_num, ltr) not in scanned_panels:
                        scanned_panels.add((kind, new_num, ltr))
                        for it in extract_citations_from_marked_text(pdict[ltr], allow_superscript=allow_sup):
                            register_item(it)

        if kind == "tbl" and new_num not in scanned_table_bodies:
            scanned_table_bodies.add(new_num)
            for cell_line in table_bodies.get(new_num, []):
                cits = extract_citations_from_marked_text(cell_line, allow_superscript=allow_sup)
                for it in cits:
                    register_item(it)
                if not cits and "10." in cell_line:
                    for m_b in _BARE_DOI_LIST_RE.finditer(cell_line):
                        for it in parse_citation_payload(m_b.group(0)):
                            register_item(it)

    fig_map = entity_data["maps"]["fig"]
    sch_map = entity_data["maps"]["sch"]
    tbl_map = entity_data["maps"]["tbl"]

    fig_pat = rf"\b(?:Figures?|Figs?\.?)\s+({REF_NUM_TOKEN_RE})(?:\s*\(([a-z](?:\s*[-–,]\s*[a-z])*)\)|([a-z](?:[-–,][a-z])*))?\b"
    sch_pat = rf"\b(?:Schemes?|Схем[аы]?)\s+({REF_NUM_TOKEN_RE})(?:\s*\(([a-z](?:\s*[-–,]\s*[a-z])*)\)|([a-z](?:[-–,][a-z])*))?\b"

    for b in blocks:
        if b["role"] not in ("Body text", "H1 (Section)", "H2 (Subsection)", "H3 (Sub-subsection)"):
            continue
        m_txt = b["marked_text"].replace("\u00a0", " ")
        events = []

        for m in BRACKET_CIT_RE.finditer(m_txt):
            items = parse_citation_payload(m.group(1))
            if items:
                events.append((m.start(), "cit", items))

        if allow_sup:
            for m in SUP_CIT_RE.finditer(m_txt):
                raw_inner = m.group(1)
                if _is_scientific_superscript(raw_inner, m_txt[: m.start()], m_txt[m.end() :]):
                    continue
                items = parse_citation_payload(raw_inner)
                if items:
                    events.append((m.start(), "cit", items))

        for m in re.finditer(fig_pat, m_txt, re.IGNORECASE):
            new_n = fig_map.get(m.group(1))
            if new_n:
                panel_raw = m.group(2) or m.group(3) or ""
                events.append((m.start(), "mention", ("fig", new_n, _expand_panel_letters(panel_raw))))

        for m in re.finditer(sch_pat, m_txt, re.IGNORECASE):
            new_n = sch_map.get(m.group(1))
            if new_n:
                panel_raw = m.group(2) or m.group(3) or ""
                events.append((m.start(), "mention", ("sch", new_n, _expand_panel_letters(panel_raw))))

        for m in re.finditer(rf"\b(?:Tables?|Таблиц[аы]?)\s+({CAPTION_TOKEN_RE})(?:\s*(?:[-–—,]|\b(?:and|и)\b)\s*({CAPTION_TOKEN_RE}))?", m_txt, re.IGNORECASE):
            for grp_i in (1, 2):
                tok = m.group(grp_i)
                if tok and tok in tbl_map:
                    events.append((m.start(), "mention", ("tbl", tbl_map[tok], [])))

        events.sort(key=lambda x: x[0])
        for _, etype, payload in events:
            if etype == "cit":
                for it in payload:
                    register_item(it)
            else:
                kind, new_n, panels = payload
                scan_caption_for_mention(kind, new_n, panels)

    for kind in ("fig", "sch", "tbl"):
        for new_n in sorted(cap_panels[kind].keys()):
            scan_caption_for_mention(kind, new_n, [])

    if blocks:
        for cell_line in blocks[0].get("orphan_table_lines", []):
            cits = extract_citations_from_marked_text(cell_line, allow_superscript=allow_sup)
            for it in cits:
                register_item(it)
            if not cits and "10." in cell_line:
                for m_b in _BARE_DOI_LIST_RE.finditer(cell_line):
                    for it in parse_citation_payload(m_b.group(0)):
                        register_item(it)

    ordered_refs = []
    used_old_nums = set()
    for new_idx, (k_type, k_val) in enumerate(ordered_keys, start=1):
        if k_type == "old":
            used_old_nums.add(k_val)
            ex = existing_refs.get(k_val)
            ordered_refs.append({
                "new_num": new_idx,
                "source": f"old [{k_val}]",
                "doi": ex["doi_orig"] if ex else None,
                "raw": ex["raw"] if ex else f"[Missing reference #{k_val}]",
            })
        else:
            ordered_refs.append({
                "new_num": new_idx,
                "source": "NEW DOI",
                "doi": doi_orig_map.get(k_val, str(k_val)),
                "raw": "",
            })

    unused_old = sorted(set(existing_refs.keys()) - used_old_nums)
    return {
        "key_to_new": key_to_new,
        "doi_to_old_num": doi_to_old_num,
        "ordered_refs": ordered_refs,
        "new_dois": new_dois,
        "dedup_events": dedup_events,
        "unused_old": unused_old,
    }


def compress_nums_to_ranges(nums: list[int]) -> list[tuple[int, int]]:
    if not nums:
        return []
    uniq = sorted(set(nums))
    groups = []
    start = prev = uniq[0]
    for n in uniq[1:]:
        if n == prev + 1:
            prev = n
        else:
            groups.append((start, prev))
            start = prev = n
    groups.append((start, prev))
    return groups


def resolve_citation_items_to_new_nums(items: list[dict], cit_plan: dict) -> list[int]:
    key_to_new = cit_plan["key_to_new"]
    doi_to_old = cit_plan["doi_to_old_num"]
    nums = []
    for it in items:
        if it["type"] == "doi":
            d = it["value"].strip().lower()
            n = key_to_new.get(("old", doi_to_old[d])) if d in doi_to_old else key_to_new.get(("doi", d))
        else:
            n = key_to_new.get(("old", it["value"]))
        if n is not None:
            nums.append(n)
    return sorted(set(nums))


# ==============================================================================
# 4.5. СКАНЕР И РАЗМЕТКА ИНДЕКСОВ, ЕДИНИЦ И ХИМИЧЕСКИХ ФОРМУЛ
# ==============================================================================

_UNIT_ATOM = (
    r"(?:mW|kW|MW|μW|µW|W|mA|μA|µA|kA|A|mV|kV|V|mΩ|kΩ|MΩ|Ω|Ohm|mS|μS|µS|S|"
    r"kJ|MJ|J|eV|meV|keV|MeV|Hz|kHz|MHz|GHz|Pa|kPa|MPa|GPa|bar|atm|"
    r"nm|μm|µm|mm|cm|dm|km|m|ng|μg|µg|mg|kg|g|mL|μL|µL|L|"
    r"mmol|μmol|µmol|mol|min|ms|μs|µs|ns|h|s|K|N|F|mF|μF|µF|C|T|Hz|wt%|mol%|vol%)"
)
_UNIT_EXP_CHARS = rf"(?:[-–—−]?\d+|[{_SUP_CHARS}]+)"

_COMPOUND_UNIT_RE = re.compile(
    rf"(?<![A-Za-z0-9_])"
    rf"({_UNIT_ATOM})"
    rf"(?:\s*([·⋅\*/])\s*({_UNIT_ATOM})(?:\^?({_UNIT_EXP_CHARS}))?|"
    rf"\s+({_UNIT_ATOM})\^?([-–—−]\d+|[{_SUP_CHARS}]+)|"
    rf"\^?([-–—−]\d+|[{_SUP_CHARS}]+))"
    rf"(?![A-Za-z0-9_])"
)

_SCI_NOTATION_RE = re.compile(
    rf"(?<![A-Za-z0-9_.])"
    rf"(?:(\d+(?:\.\d+)?)\s*([×x*·])\s*)?"
    rf"10(?:\^?\s*([-–—−]\s*\d+)|([{_SUP_CHARS}]+)|\^\s*(\d+))"
    rf"(?![A-Za-z0-9_])"
)

_CHEM_ELEMENTS = (
    "He|Li|Be|Ne|Na|Mg|Al|Si|Cl|Ar|Ca|Sc|Ti|Cr|Mn|Fe|Co|Ni|Cu|Zn|Ga|Ge|As|Se|Br|Kr|"
    "Rb|Sr|Zr|Nb|Mo|Tc|Ru|Rh|Pd|Ag|Cd|In|Sn|Sb|Te|Xe|Cs|Ba|La|Ce|Pr|Nd|Pm|Sm|Eu|Gd|"
    "Tb|Dy|Ho|Er|Tm|Yb|Lu|Hf|Ta|Re|Os|Ir|Pt|Au|Hg|Tl|Pb|Bi|Po|At|Rn|Fr|Ra|Ac|Th|Pa|"
    "Np|Pu|Am|Cm|Bk|Cf|Es|Fm|Md|No|Lr|"
    "H|B|C|N|O|F|P|S|K|V|Y|I|W|U"
)

_CHEM_ION_RE = re.compile(
    rf"(?<![A-Za-z0-9_])((?:{_CHEM_ELEMENTS})(?:\d+)?)\s*([2-9]?[+\-−])(?![A-Za-z0-9_])"
)

_CHEM_FORMULA_RE = re.compile(
    rf"(?<![A-Za-z0-9_])"
    rf"((?:\((?:{_CHEM_ELEMENTS})(?:,(?:{_CHEM_ELEMENTS}))+\)|(?:{_CHEM_ELEMENTS}))"
    rf"(?:(?:[0-9]+(?:\.[0-9]+)?|[{_SUB_CHARS}]+|[0-9]+[-–—−][δxy]|δ)?(?:\((?:{_CHEM_ELEMENTS})(?:,(?:{_CHEM_ELEMENTS}))+\)|(?:{_CHEM_ELEMENTS}))){{1,8}}"
    rf"(?:[0-9]+(?:\.[0-9]+)?|[{_SUB_CHARS}]+|[0-9]+[-–—−][δxy]))"
    rf"(?![A-Za-z0-9_])"
)

_CHEM_SIMPLE_MOL_RE = re.compile(
    r"(?<![A-Za-z0-9_])(H2O|CO2|O2|N2|H2|CH4|NH3|SO2|NO2|NO3|CO3|SO4|PO4|OH|CeO2|ZrO2|TiO2|SiO2|Al2O3|Fe2O3|Co3O4|NiO|BaO|SrO|La2O3|Y2O3|Gd2O3|Sm2O3)(?![A-Za-z0-9_])"
)

_MASK_URL_DOI_RE = re.compile(r"https?://\S+|doi:\s*10\.\d{4,9}/\S+|10\.\d{4,9}/\S+", re.IGNORECASE)


def _normalize_exp_str(raw_exp: str, use_typographic_minus: bool = True) -> str:
    if not raw_exp:
        return ""
    s = raw_exp.translate(UNICODE_SUP_MAP).replace(" ", "")
    if use_typographic_minus:
        s = re.sub(r"[-–—]", "−", s)
    else:
        s = re.sub(r"[–—−]", "-", s)
    return s


def _negate_exp(exp_norm: str, use_typographic_minus: bool = True) -> str:
    minus = "−" if use_typographic_minus else "-"
    if not exp_norm:
        return f"{minus}1"
    if exp_norm[0] in "-–—−":
        val = exp_norm[1:]
        return "" if val == "1" else val
    return f"{minus}{exp_norm}"


def _format_unit_markup(u1: str, u2: str | None, exp2_signed: str, script_cfg: dict) -> str:
    unit_format = script_cfg.get("unit_format", "power")
    sep = script_cfg.get("unit_sep", "·")
    use_minus = bool(script_cfg.get("use_typographic_minus", True))
    minus = "−" if use_minus else "-"

    if not u2:
        exp_clean = _normalize_exp_str(exp2_signed, use_minus)
        return f"{u1}^{{{exp_clean}}}" if exp_clean else u1

    exp_clean = _normalize_exp_str(exp2_signed, use_minus)
    is_neg = exp_clean.startswith(("-", "−"))

    if unit_format == "slash" and is_neg:
        pos_exp = exp_clean.lstrip("-−")
        if pos_exp == "1":
            return f"{u1}/{u2}"
        return f"{u1}/{u2}^{{{pos_exp}}}"

    # power format (or positive exponent)
    if exp_clean in ("", "1"):
        return f"{u1}{sep}{u2}"
    if exp_clean in ("-1", "−1"):
        return f"{u1}{sep}{u2}^{{{minus}1}}"
    return f"{u1}{sep}{u2}^{{{exp_clean}}}"


def _format_chem_formula_markup(raw_formula: str, use_typographic_minus: bool = True) -> str:
    s = raw_formula.translate(UNICODE_SUB_MAP)
    minus = "−" if use_typographic_minus else "-"
    s = re.sub(
        r"(\d+(?:\.\d+)?(?:[-–—−][δxy])?)",
        lambda m: f"_{{{re.sub(r'[-–—−]', minus, m.group(1))}}}",
        s,
    )
    return s


def script_markup_to_html(markup_text: str) -> str:
    """Рендерит разметку (^{sup}, _{sub}, **bold**, *italic*) в безопасный HTML."""
    s = _html.escape(str(markup_text or ""))
    s = re.sub(r"_\{([^{}]+)\}", r"<sub>\1</sub>", s)
    s = re.sub(r"\^\{([^{}]+)\}", r"<sup>\1</sup>", s)
    s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"\*(.+?)\*", r"<em>\1</em>", s)
    return s


def parse_script_markup_to_tokens(markup_text: str) -> list[dict]:
    """Разбирает разметку (^{sup}, _{sub}, **bold**, *italic*) в список токенов для Word XML."""
    token_re = re.compile(r"(\^\{[^{}]+\}|_\{[^{}]+\}|\*\*[^*]+\*\*|\*[^*]+\*)")
    tokens = []
    pos = 0
    for m in token_re.finditer(markup_text):
        if m.start() > pos:
            tokens.append({"text": markup_text[pos:m.start()], "bold": None, "italic": None, "vert_align": None})
        chunk = m.group(0)
        if chunk.startswith("^{") and chunk.endswith("}"):
            tokens.append({"text": chunk[2:-1], "bold": None, "italic": None, "vert_align": "superscript"})
        elif chunk.startswith("_{") and chunk.endswith("}"):
            tokens.append({"text": chunk[2:-1], "bold": None, "italic": None, "vert_align": "subscript"})
        elif chunk.startswith("**") and chunk.endswith("**"):
            tokens.append({"text": chunk[2:-2], "bold": True, "italic": None, "vert_align": None})
        elif chunk.startswith("*") and chunk.endswith("*"):
            tokens.append({"text": chunk[1:-1], "bold": None, "italic": True, "vert_align": None})
        pos = m.end()
    if pos < len(markup_text):
        tokens.append({"text": markup_text[pos:], "bold": None, "italic": None, "vert_align": None})
    return tokens


def suggest_custom_markup(pattern: str, script_cfg: dict | None = None) -> str:
    """Автоматически предлагает разметку для пользовательского элемента (например, Rp -> *R*_{p})."""
    s = pattern.strip()
    if not s:
        return ""
    cfg = script_cfg or DEFAULT_SCRIPT_RULES_CFG
    use_minus = bool(cfg.get("use_typographic_minus", True))

    # 1. Единица измерения
    m_u = _COMPOUND_UNIT_RE.fullmatch(s)
    if m_u:
        u1 = m_u.group(1)
        if m_u.group(2):
            op, u2, exp2 = m_u.group(2), m_u.group(3), m_u.group(4) or "1"
            exp_signed = _negate_exp(_normalize_exp_str(exp2, use_minus), use_minus) if op == "/" else _normalize_exp_str(exp2, use_minus)
            return _format_unit_markup(u1, u2, exp_signed, cfg)
        if m_u.group(5):
            return _format_unit_markup(u1, m_u.group(5), _normalize_exp_str(m_u.group(6), use_minus), cfg)
        if m_u.group(7):
            return _format_unit_markup(u1, None, _normalize_exp_str(m_u.group(7), use_minus), cfg)

    # 2. Физическая величина вида Rp, Ea, Tg, R0, j0, V_oc
    m_phys = re.fullmatch(r"([A-Za-z])([a-z0-9]{1,3})", s)
    if m_phys and s not in ("cm", "mm", "nm", "km", "mg", "kg", "ms", "ns", "wt", "mol", "vol", "bar", "atm", "min"):
        return f"*{m_phys.group(1)}*_{{{m_phys.group(2)}}}"

    # 3. Парциальное давление вида pO2, pH2O
    m_p = re.fullmatch(r"(p)([A-Z][A-Za-z0-9]+)", s)
    if m_p:
        return f"*{m_p.group(1)}*_{{{_format_chem_formula_markup(m_p.group(2), use_minus)}}}"

    # 4. Химическая формула с цифрами
    if re.search(r"[A-Za-z]\d", s):
        return _format_chem_formula_markup(s, use_minus)

    return s


def _extract_snippet(text: str, start: int, end: int, radius: int = 38) -> str:
    lo = max(0, start - radius)
    hi = min(len(text), end + radius)
    prefix = "…" if lo > 0 else ""
    suffix = "…" if hi < len(text) else ""
    return f"{prefix}{text[lo:hi].strip()}{suffix}"


def scan_document_scripts_and_units(blocks: list[dict], script_cfg: dict) -> list[dict]:
    """Сканирует текст и таблицы (без References/Ignore/Equation), группирует единицы, формулы и степени."""
    use_minus = bool(script_cfg.get("use_typographic_minus", True))
    minus = "−" if use_minus else "-"

    text_sources: list[str] = []
    for b in blocks:
        if b["role"] in ("Body text", "Figure caption", "Scheme caption", "Table caption"):
            if b["raw_text"]:
                text_sources.append(b["raw_text"])
        for tline in b.get("table_marked_lines", []):
            clean_tl = re.sub(r"@@SUP\[(.*?)\]@@", r"\1", tline)
            if clean_tl.strip():
                text_sources.append(clean_tl)
    if blocks:
        for tline in blocks[0].get("orphan_table_lines", []):
            clean_tl = re.sub(r"@@SUP\[(.*?)\]@@", r"\1", tline)
            if clean_tl.strip():
                text_sources.append(clean_tl)

    groups: dict[str, dict] = {}

    def _add_hit(key: str, category: str, variant: str, suggested_markup: str, whole_word: bool, snippet: str):
        if key not in groups:
            groups[key] = {
                "key": key,
                "category": category,
                "variants": {},
                "count": 0,
                "suggested_markup": suggested_markup,
                "whole_word": whole_word,
                "snippets": [],
            }
        g = groups[key]
        g["variants"][variant] = g["variants"].get(variant, 0) + 1
        g["count"] += 1
        if len(g["snippets"]) < 2 and snippet not in g["snippets"]:
            g["snippets"].append(snippet)

    for src_text in text_sources:
        # Маскируем DOI и URL пробелами той же длины, чтобы сохранить индексы срезов
        masked = _MASK_URL_DOI_RE.sub(lambda m: " " * len(m.group(0)), src_text)

        # 1. Единицы измерения
        for m in _COMPOUND_UNIT_RE.finditer(masked):
            raw_tok = m.group(0)
            u1 = m.group(1)
            if m.group(2):
                op, u2, exp2 = m.group(2), m.group(3), m.group(4) or "1"
                exp_norm = _normalize_exp_str(exp2, use_minus)
                exp_signed = _negate_exp(exp_norm, use_minus) if op == "/" else exp_norm
                canon_exp = exp_signed.replace("−", "-")
                key = f"unit:{u1}|{u2}^{canon_exp}"
                suggested = _format_unit_markup(u1, u2, exp_signed, script_cfg)
            elif m.group(5):
                u2 = m.group(5)
                exp_signed = _normalize_exp_str(m.group(6), use_minus)
                canon_exp = exp_signed.replace("−", "-")
                key = f"unit:{u1}|{u2}^{canon_exp}"
                suggested = _format_unit_markup(u1, u2, exp_signed, script_cfg)
            else:
                exp_signed = _normalize_exp_str(m.group(7), use_minus)
                canon_exp = exp_signed.replace("−", "-")
                key = f"unit:{u1}^{canon_exp}"
                suggested = _format_unit_markup(u1, None, exp_signed, script_cfg)
            _add_hit(key, "Единицы измерения", raw_tok, suggested, False, _extract_snippet(src_text, m.start(), m.end()))

        # 2. Степени десятки
        for m in _SCI_NOTATION_RE.finditer(masked):
            raw_tok = m.group(0)
            coef = m.group(1)
            exp_raw = m.group(3) or m.group(4) or m.group(5) or ""
            exp_norm = _normalize_exp_str(exp_raw, use_minus)
            if coef:
                suggested = f"{coef} × 10^{{{exp_norm}}}"
                key = f"sci:{coef}x10^{exp_norm.replace('−', '-')}"
            else:
                suggested = f"10^{{{exp_norm}}}"
                key = f"sci:10^{exp_norm.replace('−', '-')}"
            _add_hit(key, "Степени десятки", raw_tok, suggested, False, _extract_snippet(src_text, m.start(), m.end()))

        # 3. Ионы (O2-, Co3+)
        for m in _CHEM_ION_RE.finditer(masked):
            raw_tok = m.group(0)
            base_el, charge = m.group(1), m.group(2)
            charge_norm = re.sub(r"[-–—−]", minus, charge)
            base_fmt = _format_chem_formula_markup(base_el, use_minus)
            suggested = f"{base_fmt}^{{{charge_norm}}}"
            key = f"chem:{raw_tok}"
            _add_hit(key, "Химические формулы", raw_tok, suggested, True, _extract_snippet(src_text, m.start(), m.end()))

        # 4. Химические формулы (BaCeO3, (Ba,Sr)ZrO3, H2O, CO2 и т.д.)
        seen_chem_spans = []
        for m in _CHEM_FORMULA_RE.finditer(masked):
            raw_tok = m.group(0)
            if not re.search(rf"[0-9{_SUB_CHARS}]", raw_tok):
                continue
            seen_chem_spans.append((m.start(), m.end()))
            suggested = _format_chem_formula_markup(raw_tok, use_minus)
            key = f"chem:{raw_tok.translate(UNICODE_SUB_MAP)}"
            _add_hit(key, "Химические формулы", raw_tok, suggested, True, _extract_snippet(src_text, m.start(), m.end()))

        for m in _CHEM_SIMPLE_MOL_RE.finditer(masked):
            if any(a <= m.start() and m.end() <= b for a, b in seen_chem_spans):
                continue
            raw_tok = m.group(0)
            if not re.search(r"\d", raw_tok):
                continue
            suggested = _format_chem_formula_markup(raw_tok, use_minus)
            key = f"chem:{raw_tok}"
            _add_hit(key, "Химические формулы", raw_tok, suggested, True, _extract_snippet(src_text, m.start(), m.end()))

    # 5. Подсчёт пользовательских правил в документе
    for crule in script_cfg.get("custom_rules", []):
        pat = crule.get("pattern", "").strip()
        if not pat:
            continue
        ww = bool(crule.get("whole_word", True))
        rx = re.compile(rf"(?<![A-Za-z0-9_]){re.escape(pat)}(?![A-Za-z0-9_])" if ww else re.escape(pat))
        cnt = 0
        snips = []
        for src_text in text_sources:
            masked = _MASK_URL_DOI_RE.sub(lambda m: " " * len(m.group(0)), src_text)
            for m in rx.finditer(masked):
                cnt += 1
                if len(snips) < 2:
                    sn = _extract_snippet(src_text, m.start(), m.end())
                    if sn not in snips:
                        snips.append(sn)
        c_key = f"custom:{crule['id']}"
        groups[c_key] = {
            "key": c_key,
            "category": "Пользовательские",
            "variants": {pat: cnt},
            "count": cnt,
            "suggested_markup": crule.get("markup", pat),
            "whole_word": ww,
            "snippets": snips,
            "custom_id": crule["id"],
        }

    result = list(groups.values())
    result.sort(key=lambda x: (-x["count"], x["category"], x["key"]))
    return result


def collect_active_script_rules(style_cfg: dict) -> list[dict]:
    """Собирает список активных правил замены для экспорта в .docx."""
    script_cfg = style_cfg.get("script_rules") or {}
    decisions = script_cfg.get("decisions") or {}
    rules = []

    for item_key, dec in decisions.items():
        if dec.get("status") != "accepted":
            continue
        markup = dec.get("markup", "")
        variants = dec.get("variants") or []
        ww = bool(dec.get("whole_word", False))
        for var in variants:
            if var and markup:
                rules.append({"pattern": var, "markup": markup, "whole_word": ww})

    for crule in script_cfg.get("custom_rules") or []:
        if not crule.get("enabled", True):
            continue
        pat = (crule.get("pattern") or "").strip()
        markup = (crule.get("markup") or "").strip()
        if pat and markup:
            rules.append({"pattern": pat, "markup": markup, "whole_word": bool(crule.get("whole_word", True))})

    # Сортируем от длинных паттернов к коротким, чтобы W·cm–2 сработал раньше cm–2
    rules.sort(key=lambda r: -len(r["pattern"]))
    return rules


def apply_script_rules_to_paragraph(paragraph, active_rules: list[dict]):
    """Применяет принятые правила индексов/единиц к обычным runs абзаца (не трогая гиперссылки и формулы)."""
    if not active_rules:
        return
    p_el = paragraph._p
    orig_children = list(p_el)

    # Разворачиваем w:sdt, но не трогаем гиперссылки
    flat_children = []
    for ch in orig_children:
        if ch.tag == qn("w:sdt"):
            sdt_c = ch.find(qn("w:sdtContent"))
            if sdt_c is not None:
                flat_children.extend(list(sdt_c))
                continue
        flat_children.append(ch)

    segments = []
    curr_runs = []
    pending_bms = []
    for ch in flat_children:
        # Теги проверки орфографии Word (красное подчёркивание) часто рвут слово пополам — пропускаем их
        if ch.tag == qn("w:proofErr"):
            continue
        if ch.tag in (qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
            if curr_runs:
                pending_bms.append(ch)
            else:
                segments.append(("opaque", ch))
        elif _is_plain_text_run(ch):
            curr_runs.append(ch)
        else:
            if curr_runs:
                segments.append(("runs", (curr_runs, pending_bms)))
                curr_runs, pending_bms = [], []
            segments.append(("opaque", ch))
    if curr_runs:
        segments.append(("runs", (curr_runs, pending_bms)))

    compiled = []
    for r in active_rules:
        pat = r["pattern"]
        rx = re.compile(rf"(?<![A-Za-z0-9_]){re.escape(pat)}(?![A-Za-z0-9_])" if r["whole_word"] else re.escape(pat))
        compiled.append((rx, parse_script_markup_to_tokens(r["markup"])))

    new_children = []
    any_changed = False

    for seg_type, payload in segments:
        if seg_type == "opaque":
            new_children.append(payload)
            continue

        runs, bms = payload
        chars, char_rPr = [], []
        for r in runs:
            rPr = r.find(qn("w:rPr"))
            r_parts = []
            for sub in r:
                if sub.tag == qn("w:t") and sub.text:
                    r_parts.append(sub.text)
                elif sub.tag == qn("w:br"):
                    r_parts.append(" ")
            for c in "".join(r_parts):
                chars.append(c)
                char_rPr.append(rPr)

        full_text = "".join(chars)
        if not full_text.strip():
            new_children.extend(runs)
            new_children.extend(bms)
            continue

        # Маскируем DOI/URL, чтобы не повредить ссылки
        masked = _MASK_URL_DOI_RE.sub(lambda m: " " * len(m.group(0)), full_text)
        occupied = [False] * len(full_text)
        replacements = []

        for rx, tokens in compiled:
            for m in rx.finditer(masked):
                s_i, e_i = m.start(), m.end()
                if s_i < e_i and not any(occupied[s_i:e_i]):
                    for k in range(s_i, e_i):
                        occupied[k] = True
                    replacements.append((s_i, e_i, tokens))

        if not replacements:
            new_children.extend(runs)
            new_children.extend(bms)
            continue

        any_changed = True
        replacements.sort(key=lambda x: x[0])
        cursor = 0

        def emit_slice(a: int, b: int):
            idx = a
            while idx < b:
                rPr = char_rPr[idx]
                nxt = idx + 1
                while nxt < b and char_rPr[nxt] is rPr:
                    nxt += 1
                new_children.append(_make_run_el(full_text[idx:nxt], base_rPr=rPr))
                idx = nxt

        for s_i, e_i, tokens in replacements:
            emit_slice(cursor, s_i)
            base_rPr = char_rPr[s_i]
            for tok in tokens:
                new_children.append(
                    _make_run_el(
                        tok["text"],
                        base_rPr=base_rPr,
                        bold=tok["bold"],
                        italic=tok["italic"],
                        vert_align=tok["vert_align"] if tok["vert_align"] is not None else "baseline",
                    )
                )
            cursor = e_i
        emit_slice(cursor, len(full_text))
        new_children.extend(bms)

    if not any_changed:
        return

    for ch in orig_children:
        p_el.remove(ch)
    for ch in new_children:
        p_el.append(ch)


# ==============================================================================
# 5. XML-МОДИФИКАЦИЯ DOCX
# ==============================================================================

class BookmarkCounter:
    def __init__(self, start: int = 100):
        self.val = start

    def next(self) -> int:
        self.val += 1
        return self.val


def add_bookmark_to_paragraph(paragraph, name: str, bm_id: int):
    bm_start = OxmlElement("w:bookmarkStart")
    bm_start.set(qn("w:id"), str(bm_id))
    bm_start.set(qn("w:name"), name)

    bm_end = OxmlElement("w:bookmarkEnd")
    bm_end.set(qn("w:id"), str(bm_id))

    p_el = paragraph._p
    pPr = p_el.find(qn("w:pPr"))
    insert_pos = list(p_el).index(pPr) + 1 if pPr is not None else 0
    p_el.insert(insert_pos, bm_start)
    p_el.append(bm_end)


def _make_run_el(text: str, base_rPr=None, color_hex: str | None = None, bold: bool | None = None,
                 italic: bool | None = None, underline: bool | None = None, vert_align: str | None = None):
    r = OxmlElement("w:r")
    rPr = copy.deepcopy(base_rPr) if base_rPr is not None else OxmlElement("w:rPr")

    if color_hex:
        for old_c in rPr.findall(qn("w:color")):
            rPr.remove(old_c)
        c_el = OxmlElement("w:color")
        c_el.set(qn("w:val"), color_hex.lstrip("#").upper())
        rPr.append(c_el)

    if bold is not None:
        for old_b in rPr.findall(qn("w:b")):
            rPr.remove(old_b)
        if bold:
            rPr.append(OxmlElement("w:b"))

    if italic is not None:
        for old_i in rPr.findall(qn("w:i")):
            rPr.remove(old_i)
        if italic:
            rPr.append(OxmlElement("w:i"))

    if underline is not None:
        for old_u in rPr.findall(qn("w:u")):
            rPr.remove(old_u)
        u_el = OxmlElement("w:u")
        u_el.set(qn("w:val"), "single" if underline else "none")
        rPr.append(u_el)

    if vert_align is not None:
        for old_va in rPr.findall(qn("w:vertAlign")):
            rPr.remove(old_va)
        if vert_align in ("superscript", "subscript"):
            va = OxmlElement("w:vertAlign")
            va.set(qn("w:val"), vert_align)
            rPr.append(va)

    if len(rPr) > 0:
        r.append(rPr)

    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    return r


def _make_hyperlink_el(anchor: str, text: str, style_cfg: dict, base_rPr=None,
                       vert_align: str | None = None, is_citation: bool = False):
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("w:anchor"), anchor)
    hl.set(qn("w:history"), "1")
    bold_flag = bool(style_cfg.get("link_bold", False)) if is_citation else bool(style_cfg.get("obj_link_bold", False))
    r = _make_run_el(
        text,
        base_rPr=base_rPr,
        color_hex=style_cfg.get("link_color", "#000000"),
        bold=bold_flag,
        underline=bool(style_cfg.get("link_underline", False)),
        vert_align=vert_align,
    )
    hl.append(r)
    return hl


def convert_unicode_scripts_in_paragraph(paragraph):
    p_el = paragraph._p
    for r in list(p_el.findall(qn("w:r"))):
        if any(r.find(qn(tag)) is not None for tag in ("w:drawing", "w:object", "w:pict", "w:fldChar", "w:footnoteReference", "w:br", "w:tab")):
            continue
        t_els = r.findall(qn("w:t"))
        if not t_els:
            continue
        full_txt = "".join(t.text or "" for t in t_els)
        if not UNICODE_SCRIPT_SPLIT_RE.search(full_txt):
            continue

        base_rPr = r.find(qn("w:rPr"))
        parts = UNICODE_SCRIPT_SPLIT_RE.split(full_txt)
        parent = r.getparent()
        idx = list(parent).index(r)
        parent.remove(r)

        offset = 0
        for part in parts:
            if not part:
                continue
            if part[0] in _SUB_CHARS:
                new_r = _make_run_el(part.translate(UNICODE_SUB_MAP), base_rPr=base_rPr, vert_align="subscript")
            elif part[0] in _SUP_CHARS:
                new_r = _make_run_el(part.translate(UNICODE_SUP_MAP), base_rPr=base_rPr, vert_align="superscript")
            else:
                new_r = _make_run_el(part, base_rPr=base_rPr)
            parent.insert(idx + offset, new_r)
            offset += 1


def _build_citation_elements(nums: list[int], style_cfg: dict, base_rPr=None) -> list:
    groups = compress_nums_to_ranges(nums)
    if not groups:
        return []

    cit_style = style_cfg.get("cit_style", "brackets")
    is_sup = cit_style in ("sup", "sup_parens")
    va = "superscript" if is_sup else None
    sep = ", " if style_cfg.get("cit_comma_space", True) else ","

    els = []
    if cit_style == "brackets":
        els.append(_make_run_el("[", base_rPr=base_rPr))
    elif cit_style == "sup_parens":
        els.append(_make_run_el("(", base_rPr=base_rPr, vert_align=va))

    for g_idx, (a, b) in enumerate(groups):
        if g_idx > 0:
            els.append(_make_run_el(sep, base_rPr=base_rPr, vert_align=va))
        if b - a >= 2:
            els.append(_make_hyperlink_el(f"ref_{a}", str(a), style_cfg, base_rPr=base_rPr, vert_align=va, is_citation=True))
            els.append(_make_run_el("–", base_rPr=base_rPr, vert_align=va))
            els.append(_make_hyperlink_el(f"ref_{b}", str(b), style_cfg, base_rPr=base_rPr, vert_align=va, is_citation=True))
        elif b == a + 1:
            els.append(_make_hyperlink_el(f"ref_{a}", str(a), style_cfg, base_rPr=base_rPr, vert_align=va, is_citation=True))
            els.append(_make_run_el(sep, base_rPr=base_rPr, vert_align=va))
            els.append(_make_hyperlink_el(f"ref_{b}", str(b), style_cfg, base_rPr=base_rPr, vert_align=va, is_citation=True))
        else:
            els.append(_make_hyperlink_el(f"ref_{a}", str(a), style_cfg, base_rPr=base_rPr, vert_align=va, is_citation=True))

    if cit_style == "brackets":
        els.append(_make_run_el("]", base_rPr=base_rPr))
    elif cit_style == "sup_parens":
        els.append(_make_run_el(")", base_rPr=base_rPr, vert_align=va))
    return els


def _get_text_width_twips(doc) -> int:
    sec = doc.sections[0]
    try:
        w = sec.page_width.twips - sec.left_margin.twips - sec.right_margin.twips
        return max(5000, int(w))
    except Exception:
        return 9070


def format_equation_paragraph(paragraph, eq_num: int, style_cfg: dict, text_w_twips: int, bm_counter: BookmarkCounter):
    p_el = paragraph._p
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_el.insert(0, pPr)

    for old_tabs in pPr.findall(qn("w:tabs")):
        pPr.remove(old_tabs)

    tabs = OxmlElement("w:tabs")
    eq_align = style_cfg.get("eq_align", "center")
    if eq_align == "center":
        t_center = OxmlElement("w:tab")
        t_center.set(qn("w:val"), "center")
        t_center.set(qn("w:pos"), str(text_w_twips // 2))
        tabs.append(t_center)
    else:
        paragraph.paragraph_format.left_indent = Cm(float(style_cfg.get("eq_indent_cm", 1.25)))

    t_right = OxmlElement("w:tab")
    t_right.set(qn("w:val"), "right")
    t_right.set(qn("w:pos"), str(text_w_twips))
    tabs.append(t_right)
    pPr.append(tabs)

    for r in reversed(list(p_el.findall(qn("w:r")))):
        if any(r.find(qn(tag)) is not None for tag in ("w:drawing", "w:object", "w:pict")):
            break
        txt = "".join(t.text or "" for t in r.findall(qn("w:t"))).strip()
        if not txt or re.fullmatch(r"[\(\[]\s*[A-Za-z0-9]+\s*[\)\]]\.?", txt):
            p_el.remove(r)
        else:
            break

    if eq_align == "center":
        tab_r = OxmlElement("w:r")
        tab_r.append(OxmlElement("w:tab"))
        insert_pos = list(p_el).index(pPr) + 1
        p_el.insert(insert_pos, tab_r)

    num_str = style_cfg.get("eq_num_format", "({n})").format(n=eq_num)
    end_r = OxmlElement("w:r")
    end_r.append(OxmlElement("w:tab"))
    t_el = OxmlElement("w:t")
    t_el.text = num_str
    end_r.append(t_el)
    p_el.append(end_r)

    add_bookmark_to_paragraph(paragraph, f"eq_{eq_num}", bm_counter.next())


def format_caption_paragraph(paragraph, kind: str, new_num: int, style_cfg: dict, bm_counter: BookmarkCounter):
    prefix_cfg = style_cfg.get(f"{kind}_cap_prefix", "Figure")
    sep_cfg = style_cfg.get(f"{kind}_cap_sep", ". ")
    bold_pref = bool(style_cfg.get(f"{kind}_cap_bold_prefix", True))

    if kind == "fig":
        pat = re.compile(rf"^(?:Figure|Fig\.?)\s+{CAPTION_TOKEN_RE}\s*[\.\:\-–—•]?\s*", re.IGNORECASE)
    elif kind == "sch":
        pat = re.compile(rf"^(?:Scheme|Схема)\s+{CAPTION_TOKEN_RE}\s*[\.\:\-–—•]?\s*", re.IGNORECASE)
    else:
        pat = re.compile(rf"^(?:Table|Таблица)\s+{CAPTION_TOKEN_RE}\s*[\.\:\-–—•]?\s*", re.IGNORECASE)

    m = pat.match(paragraph.text)
    if m:
        remaining = m.end()
        base_rPr = None
        for r in list(paragraph._p.findall(qn("w:r"))):
            t_els = r.findall(qn("w:t"))
            if not t_els:
                continue
            if base_rPr is None:
                base_rPr = r.find(qn("w:rPr"))
            r_txt = "".join(t.text or "" for t in t_els)
            if len(r_txt) <= remaining:
                remaining -= len(r_txt)
                r.getparent().remove(r)
            else:
                new_t_str = r_txt[remaining:]
                for extra_t in t_els[1:]:
                    r.remove(extra_t)
                t_els[0].text = new_t_str
                t_els[0].set(qn("xml:space"), "preserve")
                remaining = 0
            if remaining <= 0:
                break

        pref_r = _make_run_el(f"{prefix_cfg} {new_num}{sep_cfg}", base_rPr=base_rPr, bold=bold_pref)
        pPr = paragraph._p.find(qn("w:pPr"))
        ins_pos = list(paragraph._p).index(pPr) + 1 if pPr is not None else 0
        paragraph._p.insert(ins_pos, pref_r)

    add_bookmark_to_paragraph(paragraph, f"{kind}_{new_num}", bm_counter.next())


def _flatten_paragraph_children(p_el, unwrap_all_hyperlinks: bool = False) -> list:
    flat = []
    for ch in list(p_el):
        if ch.tag == qn("w:sdt"):
            sdt_content = ch.find(qn("w:sdtContent"))
            if sdt_content is not None:
                flat.extend(_flatten_paragraph_children(sdt_content, unwrap_all_hyperlinks=unwrap_all_hyperlinks))
        elif ch.tag == qn("w:hyperlink") and (unwrap_all_hyperlinks or ch.get(qn("w:anchor"))):
            for sub in list(ch):
                if sub.tag == qn("w:r"):
                    flat.append(sub)
        else:
            flat.append(ch)
    return flat


def _is_plain_text_run(el) -> bool:
    if el.tag != qn("w:r"):
        return False
    if any(el.find(qn(t)) is not None for t in ("w:drawing", "w:object", "w:pict", "w:fldChar", "w:footnoteReference", "w:endnoteReference", "w:tab")):
        return False
    return bool(el.findall(qn("w:t")) or el.findall(qn("w:br")))


def rewrite_paragraph_crossrefs_and_citations(paragraph, entity_data: dict, cit_plan: dict, style_cfg: dict):
    p_el = paragraph._p
    orig_children = list(p_el)
    children = _flatten_paragraph_children(p_el, unwrap_all_hyperlinks=False)
    segments = []
    curr_runs = []

    for ch in children:
        if ch.tag == qn("w:proofErr"):
            continue
        if ch.tag == qn("w:pPr") or ch.tag in (qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
            if curr_runs:
                segments.append(("runs", curr_runs))
                curr_runs = []
            segments.append(("opaque", ch))
        elif _is_plain_text_run(ch):
            curr_runs.append(ch)
        else:
            if curr_runs:
                segments.append(("runs", curr_runs))
                curr_runs = []
            segments.append(("opaque", ch))
    if curr_runs:
        segments.append(("runs", curr_runs))

    new_children = []
    any_changed = False
    for seg_type, payload in segments:
        if seg_type == "opaque":
            new_children.append(payload)
        else:
            processed, changed = _process_run_segment(payload, entity_data, cit_plan, style_cfg)
            if changed:
                any_changed = True
            new_children.extend(processed)

    # Не трогаем XML абзаца, если не было ни одной замены
    if not any_changed:
        return

    for ch in orig_children:
        p_el.remove(ch)
    for ch in new_children:
        p_el.append(ch)


def _process_run_segment(runs: list, entity_data: dict, cit_plan: dict, style_cfg: dict) -> tuple[list, bool]:
    chars, char_rPr, char_sup = [], [], []
    for r in runs:
        rPr = r.find(qn("w:rPr"))
        is_sup = False
        if rPr is not None:
            va = rPr.find(qn("w:vertAlign"))
            if va is not None and va.get(qn("w:val")) == "superscript":
                is_sup = True
        r_parts = []
        for sub in r:
            if sub.tag == qn("w:t") and sub.text:
                r_parts.append(sub.text)
            elif sub.tag == qn("w:br"):
                r_parts.append(" ")
        for c in "".join(r_parts):
            chars.append(c)
            char_rPr.append(rPr)
            char_sup.append(is_sup)

    full_text = "".join(chars)
    if not full_text.strip():
        return runs, False

    replacements: list[tuple[int, int, list]] = []
    occupied = [False] * len(full_text)

    def mark_if_free(s: int, e: int, els: list):
        if s >= e or any(occupied[s:e]):
            return
        for i in range(s, e):
            occupied[i] = True
        replacements.append((s, e, els))

    fig_map = entity_data["maps"]["fig"]
    sch_map = entity_data["maps"]["sch"]
    tbl_map = entity_data["maps"]["tbl"]
    eq_map = entity_data["maps"]["eq"]
    sec_map = entity_data["maps"]["sec"]

    eq_pref = style_cfg.get("eq_ref_prefix", "Eq.")
    eq_fmt = style_cfg.get("eq_num_format", "({n})")
    for m in re.finditer(r"\b(?:Equations?|Eqs?\.?)\s*[\(\[]\s*([A-Za-z0-9]+)\s*[\)\]]", full_text, re.IGNORECASE):
        new_n = eq_map.get(m.group(1))
        if new_n:
            mark_if_free(m.start(), m.end(), [_make_hyperlink_el(f"eq_{new_n}", f"{eq_pref} {eq_fmt.format(n=new_n)}", style_cfg, base_rPr=char_rPr[m.start()])])

    fig_pref = style_cfg.get("fig_ref_prefix", "Fig.")
    fig_pat = rf"\b(?:Figures?|Figs?\.?)\s+({REF_NUM_TOKEN_RE})(?:\s*\(([a-z](?:\s*[-–,]\s*[a-z])*)\)|([a-z](?:[-–,][a-z])*))?\b"
    for m in re.finditer(fig_pat, full_text, re.IGNORECASE):
        new_n = fig_map.get(m.group(1))
        if new_n:
            panel = (m.group(2) or m.group(3) or "").replace(" ", "")
            mark_if_free(m.start(), m.end(), [_make_hyperlink_el(f"fig_{new_n}", f"{fig_pref} {new_n}{panel}", style_cfg, base_rPr=char_rPr[m.start()])])

    sch_pref = style_cfg.get("sch_ref_prefix", "Scheme")
    sch_pat = rf"\b(?:Schemes?|Схем[аы]?)\s+({REF_NUM_TOKEN_RE})(?:\s*\(([a-z](?:\s*[-–,]\s*[a-z])*)\)|([a-z](?:[-–,][a-z])*))?\b"
    for m in re.finditer(sch_pat, full_text, re.IGNORECASE):
        new_n = sch_map.get(m.group(1))
        if new_n:
            panel = (m.group(2) or m.group(3) or "").replace(" ", "")
            mark_if_free(m.start(), m.end(), [_make_hyperlink_el(f"sch_{new_n}", f"{sch_pref} {new_n}{panel}", style_cfg, base_rPr=char_rPr[m.start()])])

    tbl_pref = style_cfg.get("tbl_ref_prefix", "Table")
    tbl_pref_pl = style_cfg.get("tbl_ref_plural", "Tables")
    _tbl_sep = r"(?:,\s*\b(?:and|и)\b|[-–—,]|\b(?:and|и)\b)"
    tbl_pat = rf"\b(?:Tables?|Таблиц[аы]?)\s+({REF_NUM_TOKEN_RE})((?:\s*{_tbl_sep}\s*{REF_NUM_TOKEN_RE})*)\b"
    for m in re.finditer(tbl_pat, full_text, re.IGNORECASE):
        new_n1 = tbl_map.get(m.group(1))
        if not new_n1:
            continue
        base_rPr = char_rPr[m.start()]
        tail = m.group(2) or ""
        if tail:
            els = [_make_hyperlink_el(f"tbl_{new_n1}", f"{tbl_pref_pl} {new_n1}", style_cfg, base_rPr=base_rPr)]
            for sm in re.finditer(rf"(\s*{_tbl_sep}\s*)({REF_NUM_TOKEN_RE})", tail, re.IGNORECASE):
                sep_txt, tok_i = sm.group(1), sm.group(2)
                els.append(_make_run_el(sep_txt, base_rPr=base_rPr))
                new_ni = tbl_map.get(tok_i)
                if new_ni:
                    els.append(_make_hyperlink_el(f"tbl_{new_ni}", str(new_ni), style_cfg, base_rPr=base_rPr))
                else:
                    els.append(_make_run_el(tok_i, base_rPr=base_rPr))
            mark_if_free(m.start(), m.end(), els)
        else:
            mark_if_free(m.start(), m.end(), [_make_hyperlink_el(f"tbl_{new_n1}", f"{tbl_pref} {new_n1}", style_cfg, base_rPr=base_rPr)])

    sec_pref = style_cfg.get("sec_ref_prefix", "Section")
    for m in re.finditer(r"\b(?:Sections?|Sec\.?)\s+(\d+(?:\.\d+)*)\b", full_text, re.IGNORECASE):
        new_s = sec_map.get(m.group(1))
        if new_s:
            mark_if_free(m.start(), m.end(), [_make_hyperlink_el("sec_" + new_s.replace(".", "_"), f"{sec_pref} {new_s}", style_cfg, base_rPr=char_rPr[m.start()])])

    allow_sup = style_cfg.get("cit_input_mode", "brackets") == "superscript"
    punct_pos = style_cfg.get("cit_punct_pos", "before")
    cit_style = style_cfg.get("cit_style", "brackets")
    cit_matches = []

    for m in BRACKET_CIT_RE.finditer(full_text):
        if not any(occupied[m.start():m.end()]):
            items = parse_citation_payload(m.group(1))
            if items:
                cit_matches.append((m.start(), m.end(), items))

    if allow_sup:
        i, n_len = 0, len(full_text)
        while i < n_len:
            if char_sup[i] and not occupied[i]:
                j = i
                while j < n_len and char_sup[j] and not occupied[j]:
                    j += 1
                sub_s = full_text[i:j].strip()
                if not _is_scientific_superscript(sub_s, full_text[:i], full_text[j:]):
                    items = parse_citation_payload(sub_s.strip("()"))
                    if items:
                        cit_matches.append((i, j, items))
                i = j
            else:
                i += 1

    for s, e, items in cit_matches:
        new_nums = resolve_citation_items_to_new_nums(items, cit_plan)
        if not new_nums:
            continue
        base_rPr = char_rPr[s]
        cit_els = _build_citation_elements(new_nums, style_cfg, base_rPr=base_rPr)

        lead_punct_m = re.search(r"([.,;:!?]+|\)[.,;:!?]*)$", full_text[:s])
        trail_punct_m = re.match(r"^(\s*(?:\)[.,;:!?]*|[.,;:!?]+))", full_text[e:])
        lead_space_m = re.search(r"(\s+)$", full_text[:s])

        if punct_pos == "after":
            if trail_punct_m:
                p_txt = trail_punct_m.group(1).lstrip()
                new_s = lead_space_m.start() if lead_space_m else s
                new_e = e + len(trail_punct_m.group(1))
                out_els = [_make_run_el(p_txt, base_rPr=base_rPr)]
                if cit_style == "brackets":
                    out_els.append(_make_run_el(" ", base_rPr=base_rPr))
                out_els.extend(cit_els)
                mark_if_free(new_s, new_e, out_els)
            else:
                new_s = lead_space_m.start() if (lead_space_m and cit_style != "brackets") else s
                mark_if_free(new_s, e, cit_els)
        else:
            if lead_punct_m:
                p_txt = lead_punct_m.group(1)
                new_s = lead_punct_m.start()
                out_els = []
                if cit_style == "brackets":
                    out_els.append(_make_run_el(" ", base_rPr=base_rPr))
                out_els.extend(cit_els)
                out_els.append(_make_run_el(p_txt, base_rPr=base_rPr))
                mark_if_free(new_s, e, out_els)
            else:
                out_els = []
                if cit_style == "brackets" and s > 0 and not full_text[s - 1].isspace():
                    out_els.append(_make_run_el(" ", base_rPr=base_rPr))
                out_els.extend(cit_els)
                mark_if_free(s, e, out_els)

    if not replacements:
        return runs, False

    replacements.sort(key=lambda x: x[0])
    out = []
    cursor = 0

    def emit_plain_slice(a: int, b: int):
        idx = a
        while idx < b:
            rPr = char_rPr[idx]
            nxt = idx + 1
            while nxt < b and char_rPr[nxt] is rPr:
                nxt += 1
            out.append(_make_run_el(full_text[idx:nxt], base_rPr=rPr))
            idx = nxt

    for s, e, els in replacements:
        emit_plain_slice(cursor, s)
        out.extend(els)
        cursor = e
    emit_plain_slice(cursor, len(full_text))
    return out, True


def _backfill_unreplaced_dois_from_refs(doc, ordered_refs: list[dict], style_cfg: dict, skip_p_els: set):
    """Обратная сверка по готовому списку References: заменяет оставшиеся [doi] в тексте и любые DOI в таблицах."""
    doi_to_num: dict[str, int] = {}
    for r_item in ordered_refs:
        d = (r_item.get("doi") or "").strip().lower()
        if d:
            doi_to_num[d] = int(r_item["new_num"])
    if not doi_to_num:
        return

    def _resolve_doi_list_str(raw_str: str) -> list[int]:
        tokens = re.split(r"\s*[,;]\s*|\s+[-–—]\s+", raw_str.strip())
        matched_nums = []
        for tok in tokens:
            tok = tok.strip()
            if not tok:
                continue
            m_doi = DOI_IN_PAYLOAD_RE.fullmatch(tok)
            if not m_doi:
                return []
            d_low = m_doi.group(1).rstrip(".").lower()
            if d_low in doi_to_num:
                matched_nums.append(doi_to_num[d_low])
            else:
                return []
        return sorted(set(matched_nums))

    def _process_para_backfill(paragraph, allow_bare_doi: bool = False):
        p_el = paragraph._p
        if p_el in skip_p_els:
            return
        if "10." not in _extract_paragraph_text_with_sup_markers(paragraph):
            return

        orig_children = list(p_el)
        children = _flatten_paragraph_children(p_el, unwrap_all_hyperlinks=True)

        segments = []
        curr_runs = []
        pending_bms = []

        for ch in children:
            if ch.tag in (qn("w:bookmarkStart"), qn("w:bookmarkEnd")):
                if curr_runs:
                    pending_bms.append(ch)
                else:
                    segments.append(("opaque", ch))
            elif _is_plain_text_run(ch):
                curr_runs.append(ch)
            else:
                if curr_runs:
                    segments.append(("runs", (curr_runs, pending_bms)))
                    curr_runs, pending_bms = [], []
                segments.append(("opaque", ch))
        if curr_runs:
            segments.append(("runs", (curr_runs, pending_bms)))

        new_children = []
        any_changed = False

        for seg_type, payload in segments:
            if seg_type == "opaque":
                new_children.append(payload)
                continue

            runs, bms = payload
            chars, char_rPr = [], []
            for r in runs:
                rPr = r.find(qn("w:rPr"))
                r_parts = []
                for sub in r:
                    if sub.tag == qn("w:t") and sub.text:
                        r_parts.append(sub.text)
                    elif sub.tag == qn("w:br"):
                        r_parts.append(" ")
                for c in "".join(r_parts):
                    chars.append(c)
                    char_rPr.append(rPr)

            full_text = "".join(chars)
            replacements = []
            occupied = [False] * len(full_text)

            if "10." in full_text:
                # 1) DOI в квадратных скобках: [10.xxx], [https://doi.org/10.xxx]
                for m in _BACKFILL_BRACKET_RE.finditer(full_text):
                    inner = m.group(1)
                    if "10." not in inner:
                        continue
                    nums = _resolve_doi_list_str(inner)
                    if nums and not any(occupied[m.start():m.end()]):
                        for k in range(m.start(), m.end()):
                            occupied[k] = True
                        replacements.append((m.start(), m.end(), nums))

                # 2) «Голые» DOI без скобок (только в таблицах): 10.xxx, https://doi.org/10.xxx
                if allow_bare_doi:
                    for m in _BARE_DOI_LIST_RE.finditer(full_text):
                        s_i, e_i = m.start(), m.end()
                        while e_i > s_i and full_text[e_i - 1] == ".":
                            e_i -= 1
                        if s_i >= e_i or any(occupied[s_i:e_i]):
                            continue
                        nums = _resolve_doi_list_str(full_text[s_i:e_i])
                        if nums:
                            for k in range(s_i, e_i):
                                occupied[k] = True
                            replacements.append((s_i, e_i, nums))

                replacements.sort(key=lambda x: x[0])

            if not replacements:
                new_children.extend(runs)
                new_children.extend(bms)
                continue

            any_changed = True
            cursor = 0

            def emit_slice(a: int, b: int):
                idx = a
                while idx < b:
                    rPr = char_rPr[idx]
                    nxt = idx + 1
                    while nxt < b and char_rPr[nxt] is rPr:
                        nxt += 1
                    new_children.append(_make_run_el(full_text[idx:nxt], base_rPr=rPr))
                    idx = nxt

            for s, e, nums in replacements:
                emit_slice(cursor, s)
                new_children.extend(_build_citation_elements(nums, style_cfg, base_rPr=char_rPr[s]))
                cursor = e
            emit_slice(cursor, len(full_text))
            new_children.extend(bms)

        if not any_changed:
            return

        for ch in orig_children:
            p_el.remove(ch)
        for ch in new_children:
            p_el.append(ch)

    for p in doc.paragraphs:
        _process_para_backfill(p, allow_bare_doi=False)
    for tc in doc.element.body.iter(qn("w:tc")):
        for p_el in tc.findall(qn("w:p")):
            _process_para_backfill(docx.text.paragraph.Paragraph(p_el, doc), allow_bare_doi=True)


def _insert_paragraph_before(paragraph, text: str = "", style: str | None = None):
    new_p = OxmlElement("w:p")
    paragraph._p.addprevious(new_p)
    p_obj = docx.text.paragraph.Paragraph(new_p, paragraph._parent)
    if style:
        try:
            p_obj.style = style
        except Exception:
            pass
    if text:
        p_obj.add_run(text)
    return p_obj


def _strip_paragraph_numbering(paragraph):
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is not None:
        for numPr in pPr.findall(qn("w:numPr")):
            pPr.remove(numPr)


def _append_toc_entry_line(paragraph, level: int, num_str: str, title_str: str, anchor: str,
                           style_cfg: dict, text_w_twips: int):
    p_el = paragraph._p
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_el.insert(0, pPr)

    for old_tabs in pPr.findall(qn("w:tabs")):
        pPr.remove(old_tabs)

    tabs = OxmlElement("w:tabs")
    num_tab_pos = int((level - 1) * 340 + 520)
    t_left = OxmlElement("w:tab")
    t_left.set(qn("w:val"), "left")
    t_left.set(qn("w:pos"), str(num_tab_pos))
    tabs.append(t_left)

    t_right = OxmlElement("w:tab")
    t_right.set(qn("w:val"), "right")
    t_right.set(qn("w:leader"), "dot")
    t_right.set(qn("w:pos"), str(text_w_twips))
    tabs.append(t_right)
    pPr.append(tabs)

    paragraph.paragraph_format.left_indent = Cm((level - 1) * 0.6)
    paragraph.paragraph_format.space_before = Pt(1.5 if level == 1 else 0.5)
    paragraph.paragraph_format.space_after = Pt(1.5 if level == 1 else 0.5)

    hl = OxmlElement("w:hyperlink")
    hl.set(qn("w:anchor"), anchor)
    hl.set(qn("w:history"), "1")

    color_hex = style_cfg.get("link_color", "#000000").lstrip("#").upper()
    is_italic = level >= 2

    def _make_toc_run(txt: str | None = None, is_tab: bool = False):
        r = OxmlElement("w:r")
        rPr = OxmlElement("w:rPr")
        c_el = OxmlElement("w:color")
        c_el.set(qn("w:val"), color_hex)
        rPr.append(c_el)
        if is_italic:
            rPr.append(OxmlElement("w:i"))
        r.append(rPr)
        if is_tab:
            r.append(OxmlElement("w:tab"))
        elif txt is not None:
            t = OxmlElement("w:t")
            t.set(qn("xml:space"), "preserve")
            t.text = txt
            r.append(t)
        return r

    if num_str:
        hl.append(_make_toc_run(f"{num_str}."))
        hl.append(_make_toc_run(is_tab=True))
    hl.append(_make_toc_run(title_str))
    hl.append(_make_toc_run(is_tab=True))

    r_begin = _make_toc_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    r_begin.append(fld_begin)
    hl.append(r_begin)

    r_instr = OxmlElement("w:r")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" PAGEREF {anchor} \\h "
    r_instr.append(instr)
    hl.append(r_instr)

    r_sep = _make_toc_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep.append(fld_sep)
    hl.append(r_sep)

    hl.append(_make_toc_run("1"))

    r_end = _make_toc_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end.append(fld_end)
    hl.append(r_end)

    p_el.append(hl)


def _update_heading_keep_style(paragraph, level: int, new_sec: str, num_headings: bool) -> str:
    """Обновляет номер заголовка, сохраняя исходный шрифт, размер и цвет runs."""
    _strip_paragraph_numbering(paragraph)

    p_el = paragraph._p
    pPr = p_el.find(qn("w:pPr"))
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_el.insert(0, pPr)
    for old_ol in pPr.findall(qn("w:outlineLvl")):
        pPr.remove(old_ol)
    ol = OxmlElement("w:outlineLvl")
    ol.set(qn("w:val"), str(level - 1))
    pPr.append(ol)

    full_txt = paragraph.text
    m_num = re.match(r"^\s*\d+(?:\.\d+)*\.?\s*", full_txt)
    cut_len = m_num.end() if m_num else len(full_txt) - len(full_txt.lstrip())
    clean_title = full_txt[cut_len:].strip()

    remaining = cut_len
    first_rPr = None
    for r in list(p_el.findall(qn("w:r"))):
        t_els = r.findall(qn("w:t"))
        if not t_els:
            continue
        if first_rPr is None:
            first_rPr = r.find(qn("w:rPr"))
        r_txt = "".join(t.text or "" for t in t_els)
        if len(r_txt) <= remaining:
            remaining -= len(r_txt)
            r.getparent().remove(r)
        else:
            new_s = r_txt[remaining:]
            for extra_t in t_els[1:]:
                r.remove(extra_t)
            t_els[0].text = new_s
            t_els[0].set(qn("xml:space"), "preserve")
            remaining = 0
        if remaining <= 0:
            break

    if num_headings and new_sec:
        prefix_run = _make_run_el(f"{new_sec}. ", base_rPr=first_rPr)
        ins_pos = list(p_el).index(pPr) + 1
        p_el.insert(ins_pos, prefix_run)

    return clean_title


def process_and_export_docx(file_bytes: bytes, blocks: list[dict], style_cfg: dict) -> tuple[bytes, dict, dict]:
    doc = docx.Document(io.BytesIO(file_bytes))
    orig_paras = list(doc.paragraphs)
    bm_counter = BookmarkCounter(start=100)
    text_w_twips = _get_text_width_twips(doc)

    existing_refs = detect_existing_references(blocks)
    entity_data = build_all_entity_maps(blocks)
    cit_plan = compute_citation_plan(blocks, existing_refs, entity_data, style_cfg)
    active_script_rules = collect_active_script_rules(style_cfg)

    # 1. Конвертация Unicode sub/sup
    if style_cfg.get("convert_unicode_scripts", True):
        for p in orig_paras:
            convert_unicode_scripts_in_paragraph(p)

    # 2. Заголовки H1–H3 с сохранением исходного стиля
    first_h1_para = None
    toc_entries = []
    sec_p_map = entity_data["p_idx_to_new"]["sec"]
    num_headings = bool(style_cfg.get("number_headings", True))

    for b in blocks:
        role = b["role"]
        p = orig_paras[b["p_idx"]]
        if role in ("H1 (Section)", "H2 (Subsection)", "H3 (Sub-subsection)"):
            level = 1 if role == "H1 (Section)" else (2 if role == "H2 (Subsection)" else 3)
            if level == 1 and first_h1_para is None:
                first_h1_para = p
            new_sec = sec_p_map[b["p_idx"]]
            clean_title = _update_heading_keep_style(p, level, new_sec, num_headings)
            anchor = "sec_" + new_sec.replace(".", "_")
            add_bookmark_to_paragraph(p, anchor, bm_counter.next())
            toc_entries.append((level, new_sec if num_headings else "", clean_title, anchor))

    # 3. Уравнения
    for p_idx, eq_num in entity_data["p_idx_to_new"]["eq"].items():
        format_equation_paragraph(orig_paras[p_idx], eq_num, style_cfg, text_w_twips, bm_counter)

    # 4. Подписи рисунков, схем, таблиц
    for kind in ("fig", "sch", "tbl"):
        for p_idx, new_n in entity_data["p_idx_to_new"][kind].items():
            p = orig_paras[p_idx]
            format_caption_paragraph(p, kind, new_n, style_cfg, bm_counter)
            rewrite_paragraph_crossrefs_and_citations(p, entity_data, cit_plan, style_cfg)
            if active_script_rules:
                apply_script_rules_to_paragraph(p, active_script_rules)

    # 5. Основной текст и ячейки таблиц
    for b in blocks:
        if b["role"] == "Body text":
            p = orig_paras[b["p_idx"]]
            rewrite_paragraph_crossrefs_and_citations(p, entity_data, cit_plan, style_cfg)
            if active_script_rules:
                apply_script_rules_to_paragraph(p, active_script_rules)

    convert_uni = bool(style_cfg.get("convert_unicode_scripts", True))
    for tc in doc.element.body.iter(qn("w:tc")):
        for p_el in tc.findall(qn("w:p")):
            cp = docx.text.paragraph.Paragraph(p_el, doc)
            if convert_uni:
                convert_unicode_scripts_in_paragraph(cp)
            rewrite_paragraph_crossrefs_and_citations(cp, entity_data, cit_plan, style_cfg)
            if active_script_rules:
                apply_script_rules_to_paragraph(cp, active_script_rules)

    # 6. Пересборка References (Crossref)
    ref_blocks = [b for b in blocks if b["role"] == "References"]
    ref_heading_block = next((b for b in blocks if b["role"] == "References heading"), None)
    ordered_refs = cit_plan["ordered_refs"]
    ref_style_cfg = style_cfg.get("ref_style", ref_formatter.DEFAULT_REF_STYLE_CONFIG)
    formatted_ref_results = []
    ref_p_els: set = set()

    ref_heading_p = None
    if ref_heading_block is not None:
        ref_heading_p = orig_paras[ref_heading_block["p_idx"]]
        _strip_paragraph_numbering(ref_heading_p)
        add_bookmark_to_paragraph(ref_heading_p, "sec_references", bm_counter.next())
        ref_p_els.add(ref_heading_p._p)

    if ordered_refs:
        pbar = st.progress(0.0, text="Форматирование References (Crossref)...")
        try:
            formatted_ref_results = ref_formatter.batch_format_references(
                ordered_refs,
                ref_style_cfg,
                progress_callback=lambda f, m: pbar.progress(min(1.0, max(0.0, f)), text=m),
            )
        finally:
            pbar.empty()

        if ref_blocks:
            first_ref_p = orig_paras[ref_blocks[0]["p_idx"]]
            for rb in ref_blocks[1:]:
                p_del = orig_paras[rb["p_idx"]]._p
                if p_del.getparent() is not None:
                    p_del.getparent().remove(p_del)
            insert_anchor_p = first_ref_p
        elif ref_heading_p is not None:
            insert_anchor_p = doc.add_paragraph()
        else:
            ref_heading_p = doc.add_paragraph("References")
            add_bookmark_to_paragraph(ref_heading_p, "sec_references", bm_counter.next())
            ref_p_els.add(ref_heading_p._p)
            insert_anchor_p = doc.add_paragraph()

        ref_fmt = style_cfg.get("ref_num_format", "[{n}]\t")
        for idx_r, (r_item, res) in enumerate(zip(ordered_refs, formatted_ref_results)):
            num_prefix = ref_fmt.format(n=r_item["new_num"])
            if idx_r == 0:
                rp = insert_anchor_p
                rp.text = ""
            else:
                new_p_el = OxmlElement("w:p")
                rp._p.addnext(new_p_el)
                rp = docx.text.paragraph.Paragraph(new_p_el, insert_anchor_p._parent)
            _strip_paragraph_numbering(rp)
            ref_formatter.write_formatted_ref_to_paragraph(rp, num_prefix, res, ref_style_cfg)
            add_bookmark_to_paragraph(rp, f"ref_{r_item['new_num']}", bm_counter.next())
            ref_p_els.add(rp._p)

        # Обратная сверка оставшихся [doi] по готовому списку References
        _backfill_unreplaced_dois_from_refs(doc, ordered_refs, style_cfg, skip_p_els=ref_p_els)

    cit_plan["formatted_results"] = formatted_ref_results

    # 7. Оглавление перед первым H1
    toc_mode = style_cfg.get("toc_mode", "Нет")
    if toc_mode != "Нет" and first_h1_para is not None and toc_entries:
        toc_h = _insert_paragraph_before(first_h1_para, toc_mode)
        _strip_paragraph_numbering(toc_h)
        toc_h.paragraph_format.space_after = Pt(6)
        first_h1_r = first_h1_para._p.find(qn("w:r"))
        if first_h1_r is not None and first_h1_r.find(qn("w:rPr")) is not None:
            toc_r = toc_h._p.find(qn("w:r"))
            if toc_r is not None:
                toc_r.insert(0, copy.deepcopy(first_h1_r.find(qn("w:rPr"))))

        all_toc_items = list(toc_entries)
        if ref_heading_p is not None:
            ref_title_clean = re.sub(r"^\d+(?:\.\d+)*\.?\s*", "", ref_heading_p.text.strip()) or "References"
            all_toc_items.append((1, "", ref_title_clean, "sec_references"))

        for level, num_s, title_s, anchor in all_toc_items:
            tp = _insert_paragraph_before(first_h1_para)
            _append_toc_entry_line(tp, level, num_s, title_s, anchor, style_cfg, text_w_twips)

        spacer_p = _insert_paragraph_before(first_h1_para)
        spacer_p.paragraph_format.space_before = Pt(6)
        spacer_p.paragraph_format.space_after = Pt(6)

        settings_el = doc.settings.element
        if settings_el.find(qn("w:updateFields")) is None:
            upd = OxmlElement("w:updateFields")
            upd.set(qn("w:val"), "true")
            settings_el.append(upd)

    out_buf = io.BytesIO()
    doc.save(out_buf)
    return out_buf.getvalue(), entity_data, cit_plan


# ==============================================================================
# 6. ДИАГНОСТИКА
# ==============================================================================

def _nat_token_key(tok: str):
    return [int(p) if p.isdigit() else p.lower() for p in re.split(r"(\d+)", str(tok))]


def run_diagnostics(blocks: list[dict], entity_data: dict, cit_plan: dict) -> list[tuple[str, str]]:
    issues = []

    # Проверка иерархии и нумерации заголовков H1..Hlast (без автоизменения ролей)
    sec_list = entity_data["lists"]["sec"]
    seen_h1 = False
    seen_h2 = False
    prev_h1_old = 0
    for item in sec_list:
        role = item["role"]
        title_short = item["text"][:60]
        if role == "H1 (Section)":
            seen_h1 = True
            seen_h2 = False
            if item["old"] and item["old"].isdigit():
                n_old = int(item["old"])
                if prev_h1_old and n_old != prev_h1_old + 1:
                    issues.append(("warning", f"Заголовок H1 «{title_short}»: исходный номер {n_old} идёт после {prev_h1_old} (перенумерован в {item['new']})."))
                prev_h1_old = n_old
        elif role == "H2 (Subsection)":
            if not seen_h1:
                issues.append(("warning", f"Заголовок H2 «{title_short}» идёт до первого H1 — при необходимости измените роль вручную на вкладке 2."))
            seen_h2 = True
        elif role == "H3 (Sub-subsection)":
            if not seen_h2:
                issues.append(("warning", f"Заголовок H3 «{title_short}» идёт без предшествующего H2 — при необходимости измените роль вручную на вкладке 2."))

    fig_map = entity_data["maps"]["fig"]
    sch_map = entity_data["maps"]["sch"]
    tbl_map = entity_data["maps"]["tbl"]

    avail_panels = {"fig": {}, "sch": {}}
    for kind in ("fig", "sch"):
        for item in entity_data["lists"][kind]:
            blk = blocks[item["p_idx"]]
            pdict = parse_caption_panels(blk["raw_text"])
            avail_panels[kind][item["new"]] = {k for k in pdict.keys() if len(k) == 1}

    cited = {"fig": set(), "sch": set(), "tbl": set()}
    missing_targets = {"fig": set(), "sch": set(), "tbl": set()}

    fig_mention_re = re.compile(
        r"\b(?:Figures?|Figs?\.?)\s+(S?\d+|[A-Z]\d*)(?:\s*\(([a-z](?:\s*[-–,]\s*[a-z])*)\)|([a-z](?:[-–,][a-z])*))?\b",
        re.IGNORECASE,
    )
    sch_mention_re = re.compile(
        r"\b(?:Schemes?|Схем[аы]?)\s+(S?\d+|[A-Z]\d*)(?:\s*\(([a-z](?:\s*[-–,]\s*[a-z])*)\)|([a-z](?:[-–,][a-z])*))?\b",
        re.IGNORECASE,
    )
    tbl_mention_re = re.compile(
        r"\b(?:Tables?|Таблиц[аы]?)\s+(S?\d+|[A-Z]\d*)\b",
        re.IGNORECASE,
    )

    for b in blocks:
        if b["role"] != "Body text":
            continue
        raw = b["raw_text"].replace("\u00a0", " ")

        for m in fig_mention_re.finditer(raw):
            tok = m.group(1)
            panel_spec = m.group(2) or m.group(3) or ""
            if tok in fig_map:
                new_n = fig_map[tok]
                cited["fig"].add(new_n)
                if panel_spec and avail_panels["fig"].get(new_n):
                    for ltr in _expand_panel_letters(panel_spec):
                        if ltr not in avail_panels["fig"][new_n]:
                            issues.append(("warning", f"Figure {new_n}: в тексте есть ссылка на панель ({ltr}), но в подписи она не найдена."))
            elif not tok.upper().startswith("S"):
                missing_targets["fig"].add(tok)

        for m in sch_mention_re.finditer(raw):
            tok = m.group(1)
            panel_spec = m.group(2) or m.group(3) or ""
            if tok in sch_map:
                new_n = sch_map[tok]
                cited["sch"].add(new_n)
                if panel_spec and avail_panels["sch"].get(new_n):
                    for ltr in _expand_panel_letters(panel_spec):
                        if ltr not in avail_panels["sch"][new_n]:
                            issues.append(("warning", f"Scheme {new_n}: в тексте есть ссылка на панель ({ltr}), но в подписи она не найдена."))
            elif not tok.upper().startswith("S"):
                missing_targets["sch"].add(tok)

        for m in tbl_mention_re.finditer(raw):
            tok = m.group(1)
            if tok in tbl_map:
                cited["tbl"].add(tbl_map[tok])
            elif not tok.upper().startswith("S"):
                missing_targets["tbl"].add(tok)

    for kind, label in (("fig", "Figure"), ("sch", "Scheme"), ("tbl", "Table")):
        all_new = {item["new"] for item in entity_data["lists"][kind]}
        for n in sorted(all_new - cited[kind]):
            issues.append(("warning", f"{label} {n}: есть подпись, но нет упоминания в основном тексте."))
        for tok in sorted(missing_targets[kind], key=_nat_token_key):
            issues.append(("error", f"{label} {tok}: упомянут в тексте, но подпись не найдена."))

    if cit_plan["new_dois"]:
        issues.append(("info", f"Добавлено новых ссылок по DOI: {len(cit_plan['new_dois'])}."))
    for ev in cit_plan["dedup_events"]:
        issues.append(("info", ev))
    if cit_plan["unused_old"]:
        issues.append(("warning", f"Неиспользованные старые ссылки из References (исключены из нового списка): {cit_plan['unused_old']}."))

    for idx_r, res in enumerate(cit_plan.get("formatted_results", []), start=1):
        if res.get("is_error"):
            issues.append(("warning", f"Reference [{idx_r}]: DOI не найден или Crossref не ответил (выделено жёлтым в .docx)."))
        elif res.get("missing_metadata"):
            issues.append(("warning", f"Reference [{idx_r}]: {res['missing_metadata']} (выделено розовым в .docx)."))

    if not any(lvl in ("error", "warning") for lvl, _ in issues):
        issues.append(("success", "Критичных проблем парности и нумерации не обнаружено."))
    return issues


# ==============================================================================
# 7. ИНТЕРФЕЙС STREAMLIT
# ==============================================================================

def render_tab_style():
    st.subheader("Профиль форматирования журнала (JSON)")
    c_up, c_dl = st.columns(2)
    up_json = c_up.file_uploader("Загрузить пресет (.json)", type=["json"], key="style_up")
    if up_json is not None and st.session_state.get("last_style_id") != up_json.file_id:
        loaded = json.load(up_json)
        st.session_state.style_cfg.update(loaded)
        if "script_rules" not in st.session_state.style_cfg:
            st.session_state.style_cfg["script_rules"] = copy.deepcopy(DEFAULT_SCRIPT_RULES_CFG)
        st.session_state.last_style_id = up_json.file_id
        st.success("Пресет загружен.")
        st.rerun()

    c_dl.download_button(
        "💾 Скачать пресет (.json)",
        data=json.dumps(st.session_state.style_cfg, indent=2, ensure_ascii=False),
        file_name=f"{st.session_state.style_cfg.get('preset_name', 'journal')}.json",
        mime="application/json",
    )

    cfg = st.session_state.style_cfg
    with st.form("form_journal_style"):
        c1, c2, c3, c4, c5 = st.columns([2, 1, 1.3, 1.3, 1.2])
        cfg["preset_name"] = c1.text_input("Название профиля", value=cfg["preset_name"])
        cfg["link_color"] = c2.color_picker("Цвет гиперссылок", value=cfg["link_color"])
        cfg["obj_link_bold"] = c3.checkbox("Жирные рис./табл./ур. в тексте", value=bool(cfg.get("obj_link_bold", True)))
        cfg["link_bold"] = c4.checkbox("Жирные ссылки [1–5]", value=bool(cfg.get("link_bold", False)))
        cfg["link_underline"] = c5.checkbox("Подчёркивание ссылок", value=bool(cfg.get("link_underline", False)))

        st.markdown("**Заголовки, оглавление и Юникод**")
        h1, h2, h3 = st.columns(3)
        cfg["number_headings"] = h1.checkbox("Сквозная нумерация H1–H3", value=cfg["number_headings"])
        toc_opts = ["Нет", "Contents", "0. Contents"]
        cfg["toc_mode"] = h2.selectbox("Оглавление перед введением", toc_opts, index=toc_opts.index(cfg["toc_mode"]))
        cfg["convert_unicode_scripts"] = h3.checkbox("Конвертировать Unicode ₀₁₂/⁰¹² в Word sub/sup", value=cfg["convert_unicode_scripts"])

        st.markdown("**Рисунки, схемы и таблицы**")
        r1, r2, r3, r4 = st.columns(4)
        cfg["fig_cap_prefix"] = r1.text_input("Подпись рис. (префикс)", value=cfg["fig_cap_prefix"])
        cfg["fig_cap_sep"] = r2.text_input("Разделитель рис.", value=cfg["fig_cap_sep"])
        cfg["fig_ref_prefix"] = r3.text_input("Ссылка в тексте (рис.)", value=cfg["fig_cap_prefix"])
        cfg["fig_cap_bold_prefix"] = r4.checkbox("Жирный префикс рис.", value=cfg["fig_cap_bold_prefix"])

        s1, s2, s3, s4 = st.columns(4)
        cfg["sch_cap_prefix"] = s1.text_input("Подпись схемы", value=cfg["sch_cap_prefix"])
        cfg["sch_cap_sep"] = s2.text_input("Разделитель схемы", value=cfg["sch_cap_sep"])
        cfg["sch_ref_prefix"] = s3.text_input("Ссылка в тексте (схемы)", value=cfg["sch_ref_prefix"])
        cfg["sch_cap_bold_prefix"] = s4.checkbox("Жирный префикс схемы", value=cfg["sch_cap_bold_prefix"])

        t1, t2, t3, t4 = st.columns(4)
        cfg["tbl_cap_prefix"] = t1.text_input("Подпись таблицы", value=cfg["tbl_cap_prefix"])
        cfg["tbl_cap_sep"] = t2.text_input("Разделитель табл.", value=cfg["tbl_cap_sep"])
        cfg["tbl_ref_prefix"] = t3.text_input("Ссылка в тексте (табл.)", value=cfg["tbl_ref_prefix"])
        cfg["tbl_cap_bold_prefix"] = t4.checkbox("Жирный префикс табл.", value=cfg["tbl_cap_bold_prefix"])

        st.markdown("**Уравнения (без таблиц, через табуляции)**")
        e1, e2, e3, e4 = st.columns(4)
        cfg["eq_align"] = e1.selectbox("Выравнивание", ["center", "indent"], index=0 if cfg["eq_align"] == "center" else 1)
        cfg["eq_indent_cm"] = e2.number_input("Отступ (см, для indent)", min_value=0.0, max_value=5.0, value=float(cfg["eq_indent_cm"]), step=0.25)
        cfg["eq_num_format"] = e3.selectbox("Номер справа", ["({n})", "[{n}]"], index=0 if cfg["eq_num_format"] == "({n})" else 1)
        cfg["eq_ref_prefix"] = e4.text_input("Ссылка на уравнение", value=cfg["eq_ref_prefix"])

        st.markdown("**Цитирования и нумерация References**")
        q0, q1, q2, q3, q4 = st.columns([1.3, 1.2, 1, 1.3, 1])
        in_opts = ["brackets", "superscript"]
        in_labels = {
            "brackets": "В исходнике: [1–5] / [DOI]",
            "superscript": "В исходнике: надстрочные ¹⁻⁵",
        }
        curr_in = cfg.get("cit_input_mode", "brackets")
        cfg["cit_input_mode"] = q0.selectbox(
            "Ссылки в исходном файле",
            in_opts,
            index=in_opts.index(curr_in) if curr_in in in_opts else 0,
            format_func=lambda x: in_labels[x],
            help="Если в исходном .docx ссылки в квадратных скобках, надстрочные степени (10⁴, ¹H, cm²) не будут затрагиваться.",
        )

        cit_opts = ["brackets", "sup", "sup_parens"]
        cit_labels = {"brackets": "[1–5]", "sup": "¹⁻⁵ (надстроч.)", "sup_parens": "⁽¹⁻⁵⁾ (надстроч. в скобках)"}
        cfg["cit_style"] = q1.selectbox("Итоговый формат ссылок", cit_opts, index=cit_opts.index(cfg["cit_style"]), format_func=lambda x: cit_labels[x])
        cfg["cit_comma_space"] = q2.checkbox("Пробел ([1, 2])", value=cfg["cit_comma_space"])
        cfg["cit_punct_pos"] = q3.selectbox(
            "Положение относительно знаков",
            ["before", "after"],
            index=0 if cfg["cit_punct_pos"] == "before" else 1,
            format_func=lambda x: "До знака (... [1].)" if x == "before" else "После знака (... .^[1])",
        )
        ref_opts = ["[{n}]\t", "{n}.\t", "{n}\t", "{n})\t"]
        cfg["ref_num_format"] = q4.selectbox("Нумерация References", ref_opts, index=ref_opts.index(cfg["ref_num_format"]))

        if st.form_submit_button("Сохранить настройки стиля", type="primary"):
            st.success("Настройки стиля сохранены.")

    st.divider()
    st.subheader("Конструктор стиля списка литературы (References)")
    ref_cfg = cfg.setdefault("ref_style", copy.deepcopy(ref_formatter.DEFAULT_REF_STYLE_CONFIG))

    c_pr, c_rf = st.columns([2, 1])
    preset_keys = list(ref_formatter.PRESET_OPTIONS.keys())
    curr_p = ref_cfg.get("preset", "cta_style")
    ref_cfg["preset"] = c_pr.selectbox(
        "Стиль библиографии",
        preset_keys,
        index=preset_keys.index(curr_p) if curr_p in preset_keys else 0,
        format_func=lambda k: ref_formatter.PRESET_OPTIONS[k],
    )
    ref_cfg["reformat_existing"] = c_rf.checkbox(
        "Переформатировать существующие ссылки через Crossref",
        value=bool(ref_cfg.get("reformat_existing", True)),
        help="Если снять галочку, через Crossref оформятся только новые ссылки, вставленные по DOI.",
    )

    if ref_cfg["preset"] == "custom":
        g1, g2, g3, g4 = st.columns(4)
        ref_cfg["author_format"] = g1.selectbox("Формат авторов", ref_formatter.AUTHOR_FORMATS, index=ref_formatter.AUTHOR_FORMATS.index(ref_cfg.get("author_format", "Smith AA")))
        ref_cfg["author_separator"] = g2.selectbox("Разделитель авторов", [", ", "; "], index=0 if ref_cfg.get("author_separator", ", ") == ", " else 1)
        ref_cfg["et_al_limit"] = g3.number_input("Et al после (0 = все)", min_value=0, step=1, value=int(ref_cfg.get("et_al_limit") or 0))
        ref_cfg["journal_style"] = g4.selectbox("Название журнала", ref_formatter.JOURNAL_STYLES, index=ref_formatter.JOURNAL_STYLES.index(ref_cfg.get("journal_style", "{J Abbr}")))

        g5, g6, g7, g8 = st.columns(4)
        ref_cfg["page_format"] = g5.selectbox("Страницы", ref_formatter.PAGE_FORMATS, index=ref_formatter.PAGE_FORMATS.index(ref_cfg.get("page_format", "122–128")))
        ref_cfg["doi_format"] = g6.selectbox("Формат DOI", ref_formatter.DOI_FORMATS, index=ref_formatter.DOI_FORMATS.index(ref_cfg.get("doi_format", "https://doi.org/10.10/xxx")))
        ref_cfg["doi_hyperlink"] = g7.checkbox("DOI как гиперссылка", value=bool(ref_cfg.get("doi_hyperlink", True)))
        ref_cfg["final_punctuation"] = g8.selectbox("Точка в конце", ["", "."], index=1 if ref_cfg.get("final_punctuation") == "." else 0)

        a1, a2, _ = st.columns([1, 1, 2])
        ref_cfg["use_and_bool"] = a1.checkbox("Использовать 'and'", value=bool(ref_cfg.get("use_and_bool", False)))
        ref_cfg["use_ampersand_bool"] = a2.checkbox("Использовать '&'", value=bool(ref_cfg.get("use_ampersand_bool", False)))

        st.markdown("**Порядок элементов (до 8)**")
        curr_els = list(ref_cfg.get("elements", []))
        while len(curr_els) < 8:
            curr_els.append(["", {"italic": False, "bold": False, "parentheses": False, "separator": ". "}])

        new_els = []
        for i in range(8):
            e_name, e_cfg = curr_els[i]
            ec1, ec2, ec3, ec4, ec5 = st.columns([2, 1, 1, 1, 2])
            sel_e = ec1.selectbox(
                f"Эл. {i+1}",
                ref_formatter.AVAILABLE_ELEMENTS,
                index=ref_formatter.AVAILABLE_ELEMENTS.index(e_name) if e_name in ref_formatter.AVAILABLE_ELEMENTS else 0,
                key=f"ref_el_{i}",
                label_visibility="collapsed",
            )
            it_v = ec2.checkbox("I", value=bool(e_cfg.get("italic", False)), key=f"ref_it_{i}")
            bd_v = ec3.checkbox("B", value=bool(e_cfg.get("bold", False)), key=f"ref_bd_{i}")
            pr_v = ec4.checkbox("( )", value=bool(e_cfg.get("parentheses", False)), key=f"ref_pr_{i}")
            sp_v = ec5.text_input(f"sep_{i}", value=str(e_cfg.get("separator", ". ")), key=f"ref_sp_{i}", label_visibility="collapsed")
            if sel_e:
                new_els.append([sel_e, {"italic": it_v, "bold": bd_v, "parentheses": pr_v, "separator": sp_v}])
        ref_cfg["elements"] = new_els

    preview_html = ref_formatter.get_preview_html(ref_cfg)
    st.markdown(
        f"<div style='padding:10px;border:1px solid #ddd;border-radius:6px;background:#fafafa;'><b>Предпросмотр ссылки:</b><br>{preview_html}</div>",
        unsafe_allow_html=True,
    )


def render_tab_upload_and_tag():
    up = st.file_uploader("Загрузить рукопись (.doc / .docx)", type=["docx", "doc"])
    if up is not None and st.button("Распарсить документ", type="primary"):
        try:
            raw_b = convert_doc_to_docx(up.getvalue(), up.name)
            st.session_state.docx_bytes = raw_b
            st.session_state.docx_name = up.name
            st.session_state.blocks = parse_docx_structure(raw_b)
            st.session_state.undo_stack = []
            st.session_state.output_docx_bytes = None
            st.success(f"Загружено абзацев: {len(st.session_state.blocks)}.")
        except Exception as e:
            st.error(f"Ошибка загрузки: {e}")

    blocks = st.session_state.blocks
    if not blocks:
        return

    c_left, c_right = st.columns([1, 2.5])
    with c_left:
        st.subheader("Назначить роль диапазону")
        with st.form("form_range_role"):
            s_id = st.number_input("С абзаца №", 1, len(blocks), 1)
            e_id = st.number_input("По абзац №", 1, len(blocks), 1)
            r_sel = st.selectbox("Роль", BLOCK_ROLES)
            if st.form_submit_button("Применить", type="primary"):
                st.session_state.undo_stack.append(copy.deepcopy(blocks))
                lo, hi = min(s_id, e_id), max(s_id, e_id)
                for b in blocks:
                    if lo <= b["id"] <= hi:
                        b["role"] = r_sel
                st.rerun()

        if st.button("↩️ Отменить (Undo)", disabled=not st.session_state.undo_stack, use_container_width=True):
            st.session_state.blocks = st.session_state.undo_stack.pop()
            st.rerun()

    with c_right:
        st.subheader("Разметка абзацев")
        f1, f2 = st.columns([1, 2])
        r_flt = f1.selectbox("Фильтр по роли", ["Все"] + BLOCK_ROLES)
        q_flt = f2.text_input("Поиск по тексту", "").strip().lower()

        vis = [b for b in blocks if (r_flt == "Все" or b["role"] == r_flt) and (not q_flt or q_flt in b["raw_text"].lower())]
        df = pd.DataFrame([{"#": b["id"], "Роль": b["role"], "Текст": b["raw_text"][:180]} for b in vis])
        edited = st.data_editor(
            df,
            hide_index=True,
            use_container_width=True,
            height=480,
            disabled=["#", "Текст"],
            column_config={"Роль": st.column_config.SelectboxColumn("Роль", options=BLOCK_ROLES, required=True)},
            key="blocks_ed",
        )
        if st.button("Сохранить изменения ролей из таблицы", type="primary"):
            st.session_state.undo_stack.append(copy.deepcopy(blocks))
            lut = dict(zip(edited["#"].tolist(), edited["Роль"].tolist()))
            for b in blocks:
                if b["id"] in lut:
                    b["role"] = lut[b["id"]]
            st.success("Роли обновлены.")
            st.rerun()


def render_tab_renumber_preview():
    blocks = st.session_state.blocks
    if not blocks:
        st.info("Сначала загрузите документ на вкладке 2.")
        return

    existing_refs = detect_existing_references(blocks)
    entity_data = build_all_entity_maps(blocks)
    cit_plan = compute_citation_plan(blocks, existing_refs, entity_data, st.session_state.style_cfg)

    st.subheader("Карта перенумерации объектов (Figures, Schemes, Tables, Equations)")
    cols = st.columns(4)
    for col, (kind, title) in zip(cols, [("fig", "Figures"), ("sch", "Schemes"), ("tbl", "Tables"), ("eq", "Equations")]):
        items = entity_data["lists"][kind]
        col.markdown(f"**{title} ({len(items)})**")
        if items:
            df_e = pd.DataFrame([{"Было": x["old"], "Стало": x["new"]} for x in items])
            col.dataframe(df_e, hide_index=True, use_container_width=True)
        else:
            col.caption("Нет элементов")

    st.divider()
    st.subheader(f"Итоговый порядок References ({len(cit_plan['ordered_refs'])})")
    if cit_plan["ordered_refs"]:
        df_r = pd.DataFrame([
            {
                "Новый №": r["new_num"],
                "Источник": r["source"],
                "DOI": r["doi"] or "",
                "Текст": (r["raw"][:120] + "…") if len(r["raw"]) > 120 else r["raw"],
            }
            for r in cit_plan["ordered_refs"]
        ])
        st.dataframe(df_r, hide_index=True, use_container_width=True, height=400)
    else:
        st.info("Цитирования в тексте не обнаружены.")


def _render_script_inline_editor(item_key: str, label: str, initial_markup: str, on_save_cb):
    """Инлайн-редактор с JS-панелью: выделите фрагмент мышкой и нажмите кнопку индекса/курсива/жирного."""
    safe_id = re.sub(r"[^A-Za-z0-9_]", "_", item_key)
    inp_key = f"script_inp_{safe_id}"
    if inp_key not in st.session_state:
        st.session_state[inp_key] = initial_markup

    aria_id = f"SCRIPT_INP_{safe_id}"

    with st.container(border=True):
        st.caption(f"Редактирование **{label}** — выделите фрагмент мышкой (например, `−2` или `p`) и нажмите кнопку:")
        components.html(
            f"""
            <style>
              body {{ margin: 0; padding: 2px 0; font-family: sans-serif; }}
              .sbar {{ display: flex; flex-wrap: wrap; gap: 6px; }}
              .sbtn {{
                padding: 4px 11px; font-size: 13px; border: 1px solid #ccc;
                border-radius: 5px; background: #fff; cursor: pointer; color: #222;
              }}
              .sbtn:hover {{ background: #eef3ff; border-color: #3b6fd8; }}
            </style>
            <div class="sbar">
              <button class="sbtn" onmousedown="event.preventDefault(); wrapSel('^{{', '}}', '2')">X<sup>2</sup> Верхн.</button>
              <button class="sbtn" onmousedown="event.preventDefault(); wrapSel('_{{', '}}', '2')">X<sub>2</sub> Нижн.</button>
              <button class="sbtn" onmousedown="event.preventDefault(); wrapSel('*', '*', 'x')"><i>I</i> Курсив</button>
              <button class="sbtn" onmousedown="event.preventDefault(); wrapSel('**', '**', 'x')"><b>B</b> Жирный</button>
              <button class="sbtn" onmousedown="event.preventDefault(); insertChar('−')">− Минус</button>
              <button class="sbtn" onmousedown="event.preventDefault(); insertChar('·')">· Точка</button>
            </div>
            <script>
              function _applyVal(el, newVal, newPos) {{
                const nativeSetter = Object.getOwnPropertyDescriptor(
                  window.parent.HTMLInputElement.prototype, 'value'
                ).set;
                nativeSetter.call(el, newVal);
                el.dispatchEvent(new window.parent.Event('input', {{ bubbles: true }}));
                el.focus();
                el.setSelectionRange(newPos, newPos);
              }}
              function wrapSel(prefix, suffix, placeholder) {{
                const el = window.parent.document.querySelector('input[aria-label="{aria_id}"]');
                if (!el) return;
                const start = el.selectionStart;
                const end = el.selectionEnd;
                const val = el.value;
                const selected = val.substring(start, end) || placeholder;
                const newVal = val.substring(0, start) + prefix + selected + suffix + val.substring(end);
                const newPos = start + prefix.length + selected.length + suffix.length;
                _applyVal(el, newVal, newPos);
              }}
              function insertChar(ch) {{
                const el = window.parent.document.querySelector('input[aria-label="{aria_id}"]');
                if (!el) return;
                const start = el.selectionStart;
                const end = el.selectionEnd;
                const val = el.value;
                const newVal = val.substring(0, start) + ch + val.substring(end);
                _applyVal(el, newVal, start + ch.length);
              }}
            </script>
            """,
            height=42,
        )

        curr_val = st.text_input(aria_id, key=inp_key, label_visibility="collapsed")
        st.markdown(
            f"<div style='padding:6px 10px;border:1px solid #e2e2e2;border-radius:5px;background:#fafafa;margin-bottom:6px;'>"
            f"<span style='color:#666;font-size:0.85em;'>Предпросмотр в Word:</span> &nbsp;"
            f"<span style='font-size:1.05em;'>{script_markup_to_html(curr_val)}</span></div>",
            unsafe_allow_html=True,
        )

        c_ok, c_canc, _ = st.columns([1.2, 1, 3])
        if c_ok.button("💾 Применить и принять", key=f"sc_save_{safe_id}", type="primary", use_container_width=True):
            on_save_cb(curr_val)
            st.session_state.script_editing_key = None
            st.session_state.pop(inp_key, None)
            st.rerun()
        if c_canc.button("Отмена", key=f"sc_canc_{safe_id}", use_container_width=True):
            st.session_state.script_editing_key = None
            st.session_state.pop(inp_key, None)
            st.rerun()


def render_tab_scripts_and_units():
    script_cfg = st.session_state.style_cfg.setdefault("script_rules", copy.deepcopy(DEFAULT_SCRIPT_RULES_CFG))
    decisions = script_cfg.setdefault("decisions", {})
    custom_rules = script_cfg.setdefault("custom_rules", [])

    st.subheader("Надстрочные и подстрочные индексы, единицы измерения и формулы")
    st.caption(
        "По умолчанию все найденные элементы отклонены — при экспорте заменяются только те, которые вы явно приняли (✅). "
        "Правки записываются нативным форматированием Word (w:vertAlign, курсив, жирный) и сохраняются в JSON-профиль."
    )

    # 1. Глобальные настройки стиля единиц
    s1, s2, s3 = st.columns([1.5, 1.2, 1.5])
    fmt_opts = ["power", "slash"]
    fmt_labels = {"power": "Степенной (W·cm⁻²)", "slash": "Через слэш (W/cm²)"}
    script_cfg["unit_format"] = s1.selectbox(
        "Стандарт записи единиц",
        fmt_opts,
        index=fmt_opts.index(script_cfg.get("unit_format", "power")),
        format_func=lambda x: fmt_labels[x],
    )
    sep_opts = ["·", " "]
    sep_labels = {"·": "Средняя точка (Ω·cm²)", " ": "Пробел (Ω cm²)"}
    script_cfg["unit_sep"] = s2.selectbox(
        "Разделитель единиц",
        sep_opts,
        index=sep_opts.index(script_cfg.get("unit_sep", "·")),
        format_func=lambda x: sep_labels[x],
    )
    script_cfg["use_typographic_minus"] = s3.checkbox(
        "Типографический минус (−) в степенях",
        value=bool(script_cfg.get("use_typographic_minus", True)),
    )

    # 2. Добавление пользовательского элемента (Rp, Ea, pO2 и др.)
    with st.expander("➕ Добавить свой элемент (например, Rp, Ea, pO2, W·cm–2)", expanded=False):
        ca1, ca2, ca3 = st.columns([1.5, 1.8, 1])
        new_pat = ca1.text_input("Исходный текст в статье", placeholder="Например: Rp", key="custom_pat_in")
        auto_sug = suggest_custom_markup(new_pat, script_cfg) if new_pat.strip() else ""
        new_mk = ca2.text_input(
            "Разметка (^{верх}, _{низ}, *курсив*)",
            value=auto_sug,
            placeholder="Например: *R*_{p}",
            key="custom_mk_in",
        )
        new_ww = ca3.checkbox("Только целое слово", value=True, key="custom_ww_in")
        if new_mk.strip():
            st.markdown(
                f"Предпросмотр: **{new_pat}** → <span style='font-size:1.05em;'>{script_markup_to_html(new_mk)}</span>",
                unsafe_allow_html=True,
            )
        if st.button("Добавить правило", type="primary", disabled=not (new_pat.strip() and new_mk.strip())):
            cid = f"c_{len(custom_rules) + 1}_{re.sub(r'[^A-Za-z0-9]', '', new_pat)[:10]}"
            custom_rules.append({
                "id": cid,
                "pattern": new_pat.strip(),
                "markup": new_mk.strip(),
                "whole_word": bool(new_ww),
                "enabled": True,
            })
            st.success(f"Правило для «{new_pat.strip()}» добавлено.")
            st.rerun()

    blocks = st.session_state.blocks
    if not blocks:
        st.info("Загрузите документ на вкладке 2, чтобы просканировать единицы измерения и формулы. Пользовательские правила уже можно добавлять выше.")
        return

    scanned = scan_document_scripts_and_units(blocks, script_cfg)

    # Синхронизируем не редактировавшиеся вручную записи с актуальным глобальным стилем единиц
    for it in scanned:
        if it["category"] == "Пользовательские":
            continue
        k = it["key"]
        if k in decisions and not decisions[k].get("is_manual", False):
            decisions[k]["markup"] = it["suggested_markup"]
            decisions[k]["variants"] = list(it["variants"].keys())

    # 3. Фильтры и массовые действия
    st.divider()
    f1, f2, b1, b2, b3 = st.columns([1.5, 1.5, 1, 1, 1])
    cat_opts = ["Все", "Единицы измерения", "Химические формулы", "Степени десятки", "Пользовательские"]
    sel_cat = f1.selectbox("Категория", cat_opts, key="script_cat_flt")
    q_txt = f2.text_input("Поиск", "", key="script_q_flt").strip().lower()

    if b1.button("✅ Принять все", use_container_width=True):
        for it in scanned:
            if it["category"] == "Пользовательские":
                for cr in custom_rules:
                    if cr["id"] == it.get("custom_id"):
                        cr["enabled"] = True
            else:
                k = it["key"]
                prev = decisions.get(k, {})
                is_man = bool(prev.get("is_manual", False))
                decisions[k] = {
                    "status": "accepted",
                    "markup": prev.get("markup") if is_man else it["suggested_markup"],
                    "is_manual": is_man,
                    "variants": list(it["variants"].keys()),
                    "whole_word": it["whole_word"],
                    "category": it["category"],
                }
        st.rerun()

    if b2.button("❌ Отклонить все", use_container_width=True):
        for it in scanned:
            if it["category"] == "Пользовательские":
                for cr in custom_rules:
                    if cr["id"] == it.get("custom_id"):
                        cr["enabled"] = False
            else:
                k = it["key"]
                prev = decisions.get(k, {})
                is_man = bool(prev.get("is_manual", False))
                decisions[k] = {
                    "status": "rejected",
                    "markup": prev.get("markup") if is_man else it["suggested_markup"],
                    "is_manual": is_man,
                    "variants": list(it["variants"].keys()),
                    "whole_word": it["whole_word"],
                    "category": it["category"],
                }
        st.rerun()

    if b3.button("🔄 Сбросить", use_container_width=True):
        script_cfg["decisions"] = {}
        st.session_state.script_editing_key = None
        st.rerun()

    visible = [
        it for it in scanned
        if (sel_cat == "Все" or it["category"] == sel_cat)
        and (not q_txt or q_txt in " ".join(it["variants"].keys()).lower() or q_txt in it["suggested_markup"].lower())
    ]

    acc_cnt = sum(1 for v in decisions.values() if v.get("status") == "accepted") + sum(1 for cr in custom_rules if cr.get("enabled", True))
    st.caption(f"Показано элементов: **{len(visible)}** из {len(scanned)} | Принято к замене при экспорте: **{acc_cnt}**")

    if not visible:
        st.info("По выбранному фильтру элементов не найдено.")
        return

    for it in visible:
        item_key = it["key"]
        is_custom = it["category"] == "Пользовательские"
        safe_id = re.sub(r"[^A-Za-z0-9_]", "_", item_key)

        if is_custom:
            crule = next((c for c in custom_rules if c["id"] == it.get("custom_id")), None)
            if crule is None:
                continue
            status = "accepted" if crule.get("enabled", True) else "rejected"
            eff_markup = crule.get("markup", it["suggested_markup"])
            is_manual = True
        else:
            dec = decisions.get(item_key, {})
            # По умолчанию всё отклонено, пока пользователь явно не примет
            status = dec.get("status", "rejected")
            is_manual = bool(dec.get("is_manual", False))
            eff_markup = dec.get("markup") if (is_manual and dec.get("markup")) else it["suggested_markup"]

        variants_str = ", ".join(f"`{v}` ({c})" for v, c in sorted(it["variants"].items(), key=lambda x: -x[1]))
        badge = "✅ Принято" if status == "accepted" else "❌ Отклонено"

        with st.container(border=True):
            c_info, c_prev, c_act = st.columns([2.4, 1.8, 1.8])
            with c_info:
                st.markdown(f"**{it['category']}** · встречено **{it['count']}** раз · {badge}")
                st.markdown(f"Найдено: {variants_str}")
                if it["snippets"]:
                    with st.expander("Контекст в статье", expanded=False):
                        for sn in it["snippets"]:
                            st.caption(sn)

            with c_prev:
                st.markdown(
                    f"<div style='padding:8px 10px;border:1px solid #e5e5e5;border-radius:6px;background:#fcfcfc;'>"
                    f"<span style='font-size:0.8em;color:#777;'>В Word будет:</span><br>"
                    f"<span style='font-size:1.1em;'>{script_markup_to_html(eff_markup)}</span></div>",
                    unsafe_allow_html=True,
                )

            with c_act:
                ac1, ac2, ac3 = st.columns(3)
                if ac1.button("✅", key=f"acc_{safe_id}", help="Принять предложение", use_container_width=True):
                    if is_custom:
                        crule["enabled"] = True
                    else:
                        decisions[item_key] = {
                            "status": "accepted",
                            "markup": eff_markup,
                            "is_manual": is_manual,
                            "variants": list(it["variants"].keys()),
                            "whole_word": it["whole_word"],
                            "category": it["category"],
                        }
                    st.rerun()

                if ac2.button("❌", key=f"rej_{safe_id}", help="Отклонить", use_container_width=True):
                    if is_custom:
                        crule["enabled"] = False
                    else:
                        decisions[item_key] = {
                            "status": "rejected",
                            "markup": eff_markup,
                            "is_manual": is_manual,
                            "variants": list(it["variants"].keys()),
                            "whole_word": it["whole_word"],
                            "category": it["category"],
                        }
                    st.rerun()

                if ac3.button("✏️", key=f"edt_{safe_id}", help="Редактировать вручную", use_container_width=True):
                    st.session_state.script_editing_key = item_key
                    st.session_state.pop(f"script_inp_{safe_id}", None)
                    st.rerun()

                if is_custom:
                    if st.button("🗑️ Удалить правило", key=f"del_{safe_id}", use_container_width=True):
                        script_cfg["custom_rules"] = [c for c in custom_rules if c["id"] != crule["id"]]
                        st.rerun()

            if st.session_state.script_editing_key == item_key:
                def _save_edited(new_mk, _is_custom=is_custom, _key=item_key, _it=it, _crule=crule if is_custom else None):
                    if _is_custom and _crule is not None:
                        _crule["markup"] = new_mk
                        _crule["enabled"] = True
                    else:
                        decisions[_key] = {
                            "status": "accepted",
                            "markup": new_mk,
                            "is_manual": True,
                            "variants": list(_it["variants"].keys()),
                            "whole_word": _it["whole_word"],
                            "category": _it["category"],
                        }

                _render_script_inline_editor(
                    item_key=item_key,
                    label=", ".join(it["variants"].keys()),
                    initial_markup=eff_markup,
                    on_save_cb=_save_edited,
                )


def render_tab_export():
    if not st.session_state.docx_bytes or not st.session_state.blocks:
        st.info("Сначала загрузите и разметьте документ на вкладке 2.")
        return

    if st.button("🚀 Проверить и собрать модифицированный .docx", type="primary"):
        try:
            out_bytes, entity_data, cit_plan = process_and_export_docx(
                st.session_state.docx_bytes,
                st.session_state.blocks,
                st.session_state.style_cfg,
            )
            st.session_state.output_docx_bytes = out_bytes
            st.session_state.diagnostics = run_diagnostics(st.session_state.blocks, entity_data, cit_plan)
            st.success("Документ успешно собран!")
        except Exception as e:
            st.error(f"Ошибка при сборке .docx: {e}")

    if st.session_state.diagnostics:
        st.subheader("Диагностика")
        for lvl, msg in st.session_state.diagnostics:
            if lvl == "error":
                st.error(msg)
            elif lvl == "warning":
                st.warning(msg)
            elif lvl == "info":
                st.info(msg)
            else:
                st.success(msg)

    if st.session_state.output_docx_bytes:
        base_name = os.path.splitext(st.session_state.docx_name)[0] or "manuscript"
        st.download_button(
            f"📄 Скачать {base_name}_formatted.docx",
            data=st.session_state.output_docx_bytes,
            file_name=f"{base_name}_formatted.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
        )


def main():
    init_session_state()
    logo_path = Path(__file__).resolve().parent / "logo.png"
    if logo_path.exists():
        st.image(str(logo_path), width=520)
    tabs = st.tabs([
        "1. Стиль журнала (JSON)",
        "2. Загрузка и разметка (.doc/.docx)",
        "3. Перенумерация и References",
        "4. Индексы и единицы",
        "5. Диагностика и экспорт .docx",
    ])
    with tabs[0]:
        render_tab_style()
    with tabs[1]:
        render_tab_upload_and_tag()
    with tabs[2]:
        render_tab_renumber_preview()
    with tabs[3]:
        render_tab_scripts_and_units()
    with tabs[4]:
        render_tab_export()


if __name__ == "__main__":
    main()
