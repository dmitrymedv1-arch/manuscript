import concurrent.futures
import csv
import html
import json
import logging
import os
import re
import sqlite3
from typing import Any, Callable, Dict, List, Optional, Tuple

from crossref.restful import Works
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

logger = logging.getLogger(__name__)

DB_PATH = "doi_cache.db"
LTWA_CSV_PATH = "ltwa.csv"
CACHE_TTL_HOURS = 24 * 7
CROSSREF_WORKERS = 3
REQUEST_TIMEOUT = 30

AUTHOR_FORMATS = [
    "AA Smith", "A.A. Smith", "Smith AA", "Smith A.A", "Smith, A.A.",
    "A A Smith", "A. A. Smith", "Smith A A", "Smith A. A.", "Smith A. A", "Smith, A. A.",
]
PAGE_FORMATS = ["122 - 128", "122-128", "122 – 128", "122–128", "122–8", "122"]
DOI_FORMATS = ["10.10/xxx", "doi:10.10/xxx", "DOI:10.10/xxx", "https://doi.org/10.10/xxx"]
JOURNAL_STYLES = ["{Full Journal Name}", "{J. Abbr.}", "{J Abbr}"]
AVAILABLE_ELEMENTS = ["", "Authors", "Title", "Journal", "Year", "Volume", "Issue", "Pages", "DOI"]

PRESET_OPTIONS = {
    "custom": "Custom (Конструктор)",
    "gost_style": "1. ГОСТ",
    "acs_style": "2. ACS (MDPI)",
    "rsc_style": "3. RSC",
    "cta_style": "4. CTA",
    "style5": "5. Style 5 (Elsevier-like)",
    "style6": "6. Style 6 (Author-Year)",
    "style7": "7. Style 7 (APA-like)",
    "style8": "8. Style 8 (Short)",
    "style9": "9. RCR",
    "style10": "10. Style 10 (Springer-like)",
}

DEFAULT_REF_STYLE_CONFIG: Dict[str, Any] = {
    "preset": "cta_style",
    "reformat_existing": True,
    "author_format": "Smith AA",
    "author_separator": ", ",
    "et_al_limit": 0,
    "use_and_bool": False,
    "use_ampersand_bool": False,
    "journal_style": "{J Abbr}",
    "page_format": "122–128",
    "doi_format": "https://doi.org/10.10/xxx",
    "doi_hyperlink": True,
    "final_punctuation": "",
    "elements": [
        ["Authors", {"italic": False, "bold": False, "parentheses": False, "separator": ". "}],
        ["Title", {"italic": False, "bold": False, "parentheses": False, "separator": ". "}],
        ["Journal", {"italic": True, "bold": False, "parentheses": False, "separator": " "}],
        ["Year", {"italic": False, "bold": True, "parentheses": False, "separator": ", "}],
        ["Volume", {"italic": False, "bold": False, "parentheses": False, "separator": ", "}],
        ["Pages", {"italic": False, "bold": False, "parentheses": False, "separator": ". "}],
        ["DOI", {"italic": False, "bold": False, "parentheses": False, "separator": ""}],
    ],
}

DOI_RE = re.compile(
    r"(?:https?://(?:dx\.)?doi\.org/|doi\s*:\s*)?(10\.\d{4,9}/[-._;()/:A-Za-z0-9]+)",
    re.IGNORECASE,
)


def extract_doi_from_text(text: str) -> Optional[str]:
    if not text:
        return None
    m = DOI_RE.search(str(text))
    if not m:
        return None
    return m.group(1).rstrip(".,;:").strip()


# ==============================================================================
# КЭШ DOI (SQLite) И СОКРАЩЕНИЯ ЖУРНАЛОВ (LTWA)
# ==============================================================================

class DOICache:
    def __init__(self, db_path: str = DB_PATH):
        self.db_path = db_path
        self._init_db()

    def _init_db(self):
        with sqlite3.connect(self.db_path) as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS doi_cache (
                    doi TEXT PRIMARY KEY,
                    metadata TEXT NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    accessed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
                """
            )
            conn.execute("CREATE INDEX IF NOT EXISTS idx_doi ON doi_cache(doi)")

    def get(self, doi: str) -> Optional[Dict]:
        try:
            with sqlite3.connect(self.db_path) as conn:
                row = conn.execute(
                    'SELECT metadata FROM doi_cache WHERE doi = ? AND datetime(accessed_at) > datetime("now", ?)',
                    (doi, f"-{CACHE_TTL_HOURS} hours"),
                ).fetchone()
                if row:
                    conn.execute("UPDATE doi_cache SET accessed_at = CURRENT_TIMESTAMP WHERE doi = ?", (doi,))
                    return json.loads(row[0])
        except Exception as e:
            logger.error(f"Cache get error for {doi}: {e}")
        return None

    def set(self, doi: str, metadata: Dict):
        try:
            with sqlite3.connect(self.db_path) as conn:
                conn.execute(
                    "INSERT OR REPLACE INTO doi_cache (doi, metadata) VALUES (?, ?)",
                    (doi, json.dumps(metadata)),
                )
        except Exception as e:
            logger.error(f"Cache set error for {doi}: {e}")


class JournalAbbreviation:
    def __init__(self):
        self.ltwa_data: Dict[str, Optional[str]] = {}
        self.load_ltwa_data()
        self.uppercase_abbreviations = {"acs", "ecs", "rsc", "ieee", "iet", "acm", "aims", "bmc", "bmj", "npj"}
        self.special_endings = {
            "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M",
            "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z",
            "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X",
        }

    def load_ltwa_data(self):
        if not os.path.exists(LTWA_CSV_PATH):
            return
        try:
            with open(LTWA_CSV_PATH, "r", encoding="utf-8") as f:
                reader = csv.reader(f, delimiter="\t")
                next(reader, None)
                for row in reader:
                    if len(row) >= 2:
                        word = row[0].strip()
                        abbr = row[1].strip() if row[1].strip() else None
                        self.ltwa_data[word] = abbr
        except Exception as e:
            logger.error(f"Error loading {LTWA_CSV_PATH}: {e}")

    def abbreviate_word(self, word: str) -> str:
        w = word.lower()
        if w in self.ltwa_data:
            return self.ltwa_data[w] or word
        for ltwa_w, abbr in self.ltwa_data.items():
            if ltwa_w.endswith("-") and w.startswith(ltwa_w[:-1]):
                return abbr or word
        return word

    def extract_special_endings(self, journal_name: str) -> Tuple[str, str]:
        patterns = [
            r"\s+([A-Z])\s*$",
            r"\s+([IVX]+)\s*$",
            r"\s+Part\s+([A-Z0-9]+)\s*$",
            r"\s+([A-Z]):\s+[A-Z]",
        ]
        for pat in patterns:
            m = re.search(pat, journal_name)
            if m:
                ending = m.group(1)
                if ending in self.special_endings or re.match(r"^[A-Z]$", ending):
                    return journal_name[: m.start()].strip(), ending
        return journal_name, ""

    def abbreviate_journal_name(self, journal_name: str, style: str = "{J. Abbr.}") -> str:
        if not journal_name:
            return ""
        if style == "{Full Journal Name}":
            return journal_name

        base_name, special_ending = self.extract_special_endings(journal_name)
        stop = {"a", "an", "the", "of", "in", "and", "&", "for", "on", "with", "by"}
        words = [w.replace(":", "") for w in base_name.split() if w.lower() not in stop]

        if len(words) <= 1:
            result = journal_name
        else:
            out = []
            for i, word in enumerate(words):
                abbr = self.abbreviate_word(word.lower())
                if abbr and word[0].isupper():
                    abbr = abbr[0].upper() + abbr[1:]
                if i == 0 and abbr.lower() in self.uppercase_abbreviations:
                    abbr = abbr.upper()
                out.append(abbr)
            if style == "{J. Abbr.}":
                result = " ".join(out)
            elif style == "{J Abbr}":
                result = " ".join(a.replace(".", "") for a in out)
            else:
                result = base_name

        if special_ending:
            if ":" in journal_name and f"{special_ending}:" in journal_name:
                result += f" {special_ending}:"
                after = journal_name.split(f"{special_ending}:", 1)[1].strip()
                if after:
                    result += f" {after}"
            else:
                result += f" {special_ending}"

        return re.sub(r"\.\.+", ".", result)


doi_cache = DOICache()
journal_abbrev = JournalAbbreviation()
_crossref_works = Works()


# ==============================================================================
# ПОИСК DOI И ИЗВЛЕЧЕНИЕ МЕТАДАННЫХ ИЗ CROSSREF
# ==============================================================================

class DOIProcessor:
    def __init__(self):
        self.cache = doi_cache
        self.works = _crossref_works

    def find_doi(self, reference: str) -> Optional[str]:
        explicit = extract_doi_from_text(reference)
        if explicit:
            return explicit
        return self._find_bibliographic_doi(reference)

    def _find_bibliographic_doi(self, reference: str) -> Optional[str]:
        clean_ref = re.sub(r"\s*(https?://doi\.org/|doi:|DOI:)\s*[^\s,;]+", "", reference, flags=re.IGNORECASE).strip()
        if len(clean_ref) < 30:
            return None
        try:
            query = self.works.query(bibliographic=clean_ref).sort("relevance").order("desc")
            for result in query:
                if "DOI" in result:
                    return result["DOI"]
                break
        except Exception as e:
            logger.error(f"Bibliographic search error: {e}")
        return None

    def extract_metadata_with_cache(self, doi: str) -> Optional[Dict]:
        cached = self.cache.get(doi)
        if cached:
            return cached
        meta = self._extract_metadata_from_api(doi)
        if meta:
            self.cache.set(doi, meta)
        return meta

    def _extract_metadata_from_api(self, doi: str) -> Optional[Dict]:
        try:
            result = self.works.doi(doi)
            if not result:
                return None

            author_list = []
            for a in result.get("author", []):
                author_list.append({
                    "given": a.get("given", ""),
                    "family": self._normalize_name(a.get("family", "")),
                })

            title = ""
            if result.get("title"):
                title = self._clean_text(result["title"][0])
                title = re.sub(r"</?sub>|</?i>|</?SUB>|</?I>", "", title, flags=re.IGNORECASE)

            journal = self._clean_text(result["container-title"][0]) if result.get("container-title") else ""

            year = None
            for field in ("published-print", "published", "issued", "published-online", "created"):
                if field in result and "date-parts" in result[field]:
                    dp = result[field]["date-parts"]
                    if dp and dp[0]:
                        year = dp[0][0]
                        break

            return {
                "authors": author_list,
                "title": title,
                "journal": journal,
                "year": year,
                "volume": result.get("volume", ""),
                "issue": result.get("issue", ""),
                "pages": result.get("page", ""),
                "article_number": result.get("article-number", ""),
                "doi": doi,
            }
        except Exception as e:
            logger.error(f"Crossref error for {doi}: {e}")
            return None

    def _normalize_name(self, name: str) -> str:
        if not name:
            return ""
        if any(sep in name for sep in ("-", "'", "’")):
            parts = re.split(r"([-'’])", name)
            return "".join(
                p if p in ("-", "'", "’") else (p[0].upper() + p[1:].lower() if len(p) > 1 else p.upper())
                for p in parts if p
            )
        return name[0].upper() + name[1:].lower() if len(name) > 1 else name.upper()

    def _clean_text(self, text: str) -> str:
        if not text:
            return ""
        text = re.sub(r"<[^>]+>", "", text)
        text = html.unescape(text)
        text = re.sub(r"&[^;]+;", "", text)
        text = re.sub(r"\s+", " ", text.replace("\n", " ").replace("\r", "")).strip()
        if text and (text.isupper() or sum(1 for c in text if c.isupper()) > len(text) * 0.7):
            text = text.title()
            for w in (" A ", " An ", " The ", " And ", " But ", " Or ", " For ", " Nor ", " On ", " At ", " To ", " By ", " In ", " Of ", " With ", " As ", " Is ", " Via "):
                text = text.replace(w, w.lower())
        return text


# ==============================================================================
# ФОРМАТТЕРЫ (CUSTOM + 10 ПРЕСЕТОВ)
# ==============================================================================

class BaseCitationFormatter:
    def __init__(self, style_config: Dict[str, Any]):
        self.style_config = style_config

    def format_authors(self, authors: List[Dict[str, str]]) -> str:
        if not authors:
            return ""
        fmt = self.style_config.get("author_format", "AA Smith")
        sep = self.style_config.get("author_separator", ", ")
        et_al = self.style_config.get("et_al_limit") or 0
        use_and = bool(self.style_config.get("use_and_bool", False))
        use_amp = bool(self.style_config.get("use_ampersand_bool", False))

        limit = len(authors) if (use_and or use_amp or et_al <= 0) else et_al
        parts = []
        for author in authors[:limit]:
            given = author.get("given", "")
            family = author.get("family", "")
            inits = given.split()[:2]
            i1 = inits[0][0] if inits else ""
            i2 = inits[1][0].upper() if len(inits) > 1 else ""

            if fmt == "AA Smith":
                s = f"{i1}{i2} {family}"
            elif fmt == "A.A. Smith":
                s = f"{i1}.{i2}. {family}" if i2 else f"{i1}. {family}"
            elif fmt == "Smith AA":
                s = f"{family} {i1}{i2}"
            elif fmt == "Smith A.A":
                s = f"{family} {i1}.{i2}." if i2 else f"{family} {i1}"
            elif fmt == "Smith, A.A.":
                s = f"{family}, {i1}.{i2}." if i2 else f"{family}, {i1}."
            elif fmt == "A A Smith":
                s = f"{i1} {i2} {family}" if i2 else f"{i1} {family}"
            elif fmt == "A. A. Smith":
                s = f"{i1}. {i2}. {family}" if i2 else f"{i1}. {family}"
            elif fmt == "Smith A A":
                s = f"{family} {i1} {i2}" if i2 else f"{family} {i1}"
            elif fmt == "Smith A. A.":
                s = f"{family} {i1}. {i2}." if i2 else f"{family} {i1}."
            elif fmt == "Smith A. A":
                s = f"{family} {i1}. {i2}" if i2 else f"{family} {i1}"
            elif fmt == "Smith, A. A.":
                s = f"{family}, {i1}. {i2}." if i2 else f"{family}, {i1}."
            else:
                s = f"{i1}. {family}"
            parts.append(s.strip())

        out = ""
        for idx, p in enumerate(parts):
            out += p
            if idx < len(parts) - 1:
                if idx == len(parts) - 2 and (use_and or use_amp):
                    out += " and " if use_and else " & "
                else:
                    out += sep
        if et_al > 0 and len(authors) > et_al and not (use_and or use_amp):
            out += " et al"
        return out.strip()

    def format_pages(self, pages: str, article_number: str, style_type: str = "default") -> str:
        page_format = self.style_config.get("page_format", "122–128")
        if pages and pages.strip():
            if style_type == "rsc":
                return pages.split("-")[0].strip() if "-" in pages else pages.strip()
            if style_type == "cta":
                if "-" in pages:
                    st_p, en_p = [x.strip() for x in pages.split("-", 1)]
                    if len(st_p) == len(en_p) and st_p[:-1] == en_p[:-1]:
                        return f"{st_p}–{en_p[-1]}"
                    if len(st_p) > 1 and len(en_p) > 1 and st_p[:-2] == en_p[:-2]:
                        return f"{st_p}–{en_p[-2:]}"
                    return f"{st_p}–{en_p}"
                return pages.strip()
            if "-" not in pages:
                return pages.strip()
            st_p, en_p = [x.strip() for x in pages.split("-", 1)]
            if page_format == "122 - 128":
                return f"{st_p} - {en_p}"
            if page_format == "122-128":
                return f"{st_p}-{en_p}"
            if page_format == "122 – 128":
                return f"{st_p} – {en_p}"
            if page_format == "122–128":
                return f"{st_p}–{en_p}"
            if page_format == "122–8":
                k = 0
                while k < len(st_p) and k < len(en_p) and st_p[k] == en_p[k]:
                    k += 1
                return f"{st_p}–{en_p[k:]}"
            if page_format == "122":
                return st_p
        return (article_number or "").strip()

    def format_doi(self, doi: str) -> Tuple[str, str]:
        fmt = self.style_config.get("doi_format", "https://doi.org/10.10/xxx")
        if fmt == "10.10/xxx":
            val = doi
        elif fmt == "doi:10.10/xxx":
            val = f"doi:{doi}"
        elif fmt == "DOI:10.10/xxx":
            val = f"DOI:{doi}"
        else:
            val = f"https://doi.org/{doi}"
        return val, f"https://doi.org/{doi}"

    def format_journal_name(self, journal_name: str, override_style: Optional[str] = None) -> str:
        st_j = override_style or self.style_config.get("journal_style", "{Full Journal Name}")
        return journal_abbrev.abbreviate_journal_name(journal_name, st_j)

    def format_reference(self, metadata: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        raise NotImplementedError


class CustomCitationFormatter(BaseCitationFormatter):
    def format_reference(self, metadata: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        raw_els = []
        for el_name, cfg in self.style_config.get("elements", []):
            if not el_name:
                continue
            val = ""
            doi_val = None
            if el_name == "Authors":
                val = self.format_authors(metadata.get("authors", []))
            elif el_name == "Title":
                val = metadata.get("title", "")
            elif el_name == "Journal":
                val = self.format_journal_name(metadata.get("journal", ""))
            elif el_name == "Year":
                val = str(metadata["year"]) if metadata.get("year") else ""
            elif el_name == "Volume":
                val = str(metadata.get("volume", ""))
            elif el_name == "Issue":
                val = str(metadata.get("issue", ""))
            elif el_name == "Pages":
                val = self.format_pages(metadata.get("pages", ""), metadata.get("article_number", ""))
            elif el_name == "DOI":
                doi_val = metadata.get("doi", "")
                val, _ = self.format_doi(doi_val) if doi_val else ("", "")

            if val:
                if cfg.get("parentheses"):
                    val = f"({val})"
                raw_els.append((
                    val,
                    bool(cfg.get("italic", False)),
                    bool(cfg.get("bold", False)),
                    cfg.get("separator", ""),
                    el_name == "DOI" and bool(self.style_config.get("doi_hyperlink", True)),
                    doi_val,
                ))

        cleaned = []
        for i, item in enumerate(raw_els):
            val, it, bd, sep, is_hl, d_val = item
            if i == len(raw_els) - 1:
                sep = ""
            cleaned.append((val, it, bd, sep, is_hl, d_val))
        return cleaned, False


def _fmt_authors_custom(authors: List[Dict], pattern: str, sep: str = ", ", last_sep: Optional[str] = None) -> str:
    out = []
    for a in authors:
        inits = a.get("given", "").split()[:2]
        i1 = inits[0][0] if inits else ""
        i2 = inits[1][0].upper() if len(inits) > 1 else ""
        fam = a.get("family", "")
        if pattern == "Fam I.I.":
            out.append(f"{fam} {i1}.{i2}." if i2 else f"{fam} {i1}.")
        elif pattern == "Fam, I.I.":
            out.append(f"{fam}, {i1}.{i2}." if i2 else f"{fam}, {i1}.")
        elif pattern == "I.I. Fam":
            out.append(f"{i1}.{i2}. {fam}" if i2 else f"{i1}. {fam}")
        elif pattern == "I. I. Fam":
            out.append(f"{i1}. {i2}. {fam}" if i2 else f"{i1}. {fam}")
        elif pattern == "I.I.Fam":
            out.append(f"{i1}.{i2}.{fam}" if i2 else f"{i1}.{fam}")
        elif pattern == "Fam II":
            out.append(f"{fam} {i1}{i2}" if i2 else f"{fam} {i1}")
    if last_sep and len(out) >= 2:
        return sep.join(out[:-1]) + last_sep + out[-1]
    return sep.join(out)


class GOSTCitationFormatter(BaseCitationFormatter):
    def format_reference(self, m: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        authors_str = _fmt_authors_custom(m.get("authors", []), "Fam I.I.")
        journal = m.get("journal", "")
        doi_url = f"https://doi.org/{m['doi']}"
        head = f"{authors_str} {m.get('title', '')} // {journal}. – {m.get('year', '')}. – Vol. {m.get('volume', '')}"
        if m.get("issue"):
            head += f", № {m['issue']}"
        if m.get("article_number"):
            head += f". – Art. {m['article_number'].strip()}"
        elif m.get("pages"):
            head += f". – P. {m['pages'].strip()}"
        head += ". – "
        return [(head, False, False, "", False, None), (doi_url, False, False, "", True, m["doi"])], False


class ACSCitationFormatter(BaseCitationFormatter):
    def format_reference(self, m: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        authors_str = _fmt_authors_custom(m.get("authors", []), "Fam, I.I.", sep="; ")
        journal = self.format_journal_name(m.get("journal", ""), "{J. Abbr.}")
        pages = m.get("pages", "").replace("-", "–") or m.get("article_number", "")
        doi_url = f"https://doi.org/{m['doi']}"
        return [
            (authors_str, False, False, " ", False, None),
            (m.get("title", ""), False, False, ". ", False, None),
            (journal, True, False, " ", False, None),
            (str(m.get("year", "")), False, True, ", ", False, None),
            (m.get("volume", ""), True, False, ", ", False, None),
            (pages, False, False, ". ", False, None),
            (doi_url, False, False, "", True, m["doi"]),
        ], False


class RSCCitationFormatter(BaseCitationFormatter):
    def format_reference(self, m: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        authors_str = _fmt_authors_custom(m.get("authors", []), "I.I. Fam", sep=", ", last_sep=" and ")
        journal = self.format_journal_name(m.get("journal", ""), "{J. Abbr.}")
        pages = self.format_pages(m.get("pages", ""), m.get("article_number", ""), "rsc")
        return [
            (authors_str, False, False, ", ", False, None),
            (journal, True, False, ", ", False, None),
            (str(m.get("year", "")), False, False, ", ", False, None),
            (m.get("volume", ""), False, True, ", ", False, None),
            (pages, False, False, ".", False, None),
        ], False


class CTACitationFormatter(BaseCitationFormatter):
    def format_reference(self, m: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        authors_str = _fmt_authors_custom(m.get("authors", []), "Fam II")
        journal = self.format_journal_name(m.get("journal", ""), "{J Abbr}")
        pages = self.format_pages(m.get("pages", ""), m.get("article_number", ""), "cta")
        els = [
            (authors_str, False, False, ". ", False, None),
            (m.get("title", ""), False, False, ". ", False, None),
            (journal, True, False, ". ", False, None),
            (str(m.get("year", "")), False, False, ";", False, None),
            (m.get("volume", ""), False, False, "", False, None),
        ]
        if m.get("issue"):
            els.append((f"({m['issue']})", False, False, ":", False, None))
        else:
            els.append(("", False, False, ":", False, None))
        els.extend([
            (pages, False, False, ". ", False, None),
            ("doi:", False, False, "", False, None),
            (m["doi"], False, False, "", True, m["doi"]),
        ])
        return els, False


class Style5Formatter(BaseCitationFormatter):
    def format_reference(self, m: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        authors_str = _fmt_authors_custom(m.get("authors", []), "I.I. Fam")
        journal = self.format_journal_name(m.get("journal", ""), "{J. Abbr.}")
        pages = m.get("pages", "").replace("-", "–") or m.get("article_number", "")
        doi_url = f"https://doi.org/{m['doi']}"
        return [
            (authors_str, False, False, ", ", False, None),
            (m.get("title", ""), False, False, ", ", False, None),
            (journal, False, False, " ", False, None),
            (m.get("volume", ""), False, False, " (", False, None),
            (str(m.get("year", "")), False, False, ") ", False, None),
            (pages, False, False, ". ", False, None),
            (doi_url, False, False, "", True, m["doi"]),
        ], False


class Style6Formatter(BaseCitationFormatter):
    def format_reference(self, m: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        authors_str = _fmt_authors_custom(m.get("authors", []), "Fam, I.I.")
        pages = m.get("pages", "").replace("-", "–") or m.get("article_number", "")
        doi_url = f"https://doi.org/{m['doi']}"
        return [
            (authors_str, False, False, " (", False, None),
            (str(m.get("year", "")), False, False, "). ", False, None),
            (m.get("title", ""), False, False, ". ", False, None),
            (m.get("journal", ""), False, False, " ", False, None),
            (m.get("volume", ""), True, False, ", ", False, None),
            (pages, False, False, ". ", False, None),
            (doi_url, False, False, "", True, m["doi"]),
        ], False


class Style7Formatter(BaseCitationFormatter):
    def format_reference(self, m: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        authors_str = _fmt_authors_custom(m.get("authors", []), "Fam, I.I.", sep=", ", last_sep=" & ")
        pages = m.get("pages", "").replace("-", "–") or m.get("article_number", "")
        doi_url = f"https://doi.org/{m['doi']}"
        els = [
            (authors_str, False, False, " (", False, None),
            (str(m.get("year", "")), False, False, "). ", False, None),
            (m.get("title", ""), False, False, ". ", False, None),
            (m.get("journal", ""), True, False, " ", False, None),
            (m.get("volume", ""), True, False, "", False, None),
        ]
        if m.get("issue"):
            els.append((f"({m['issue']})", False, False, ", ", False, None))
        else:
            els.append(("", False, False, ", ", False, None))
        els.extend([
            (pages, False, False, ". ", False, None),
            (doi_url, False, False, "", True, m["doi"]),
        ])
        return els, False


class Style8Formatter(BaseCitationFormatter):
    def format_reference(self, m: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        authors_str = _fmt_authors_custom(m.get("authors", []), "I. I. Fam")
        journal = self.format_journal_name(m.get("journal", ""), "{J. Abbr.}")
        pages = self.format_pages(m.get("pages", ""), m.get("article_number", ""), "rsc")
        return [
            (authors_str, False, False, ", ", False, None),
            (journal, True, False, " ", False, None),
            (str(m.get("year", "")), True, False, ", ", False, None),
            (m.get("volume", ""), False, True, ", ", False, None),
            (pages, False, False, ".", False, None),
        ], False


class Style9Formatter(BaseCitationFormatter):
    def format_reference(self, m: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        authors_str = _fmt_authors_custom(m.get("authors", []), "I.I.Fam")
        journal = self.format_journal_name(m.get("journal", ""), "{J. Abbr.}")
        pages = self.format_pages(m.get("pages", ""), m.get("article_number", ""), "rsc")
        doi_url = f"https://doi.org/{m['doi']}"
        els = [
            (authors_str, False, False, ". ", False, None),
            (journal, True, False, ", ", False, None),
            (m.get("volume", ""), False, True, ", " if pages else " (", False, None),
        ]
        if pages:
            els.append((pages, False, False, " (", False, None))
        els.extend([
            (str(m.get("year", "")), False, False, "); ", False, None),
            (doi_url, False, False, "", True, m["doi"]),
        ])
        return els, False


class Style10Formatter(BaseCitationFormatter):
    def format_reference(self, m: Dict[str, Any]) -> Tuple[List[Tuple], bool]:
        authors_str = _fmt_authors_custom(m.get("authors", []), "Fam II")
        journal = self.format_journal_name(m.get("journal", ""), "{J Abbr}")
        pages = m.get("pages", "").replace("-", "–") or m.get("article_number", "")
        doi_url = f"https://doi.org/{m['doi']}"
        els = [
            (authors_str, False, False, " (", False, None),
            (str(m.get("year", "")), False, False, ") ", False, None),
            (m.get("title", ""), False, False, ". ", False, None),
            (journal, False, False, " ", False, None),
            (m.get("volume", ""), False, False, "", False, None),
        ]
        if m.get("issue"):
            els.append((f"({m['issue']})", False, False, ":", False, None))
        else:
            els.append(("", False, False, ":", False, None))
        els.extend([
            (pages, False, False, ". ", False, None),
            (doi_url, False, False, "", True, m["doi"]),
        ])
        return els, False


FORMATTER_MAP = {
    "gost_style": GOSTCitationFormatter,
    "acs_style": ACSCitationFormatter,
    "rsc_style": RSCCitationFormatter,
    "cta_style": CTACitationFormatter,
    "style5": Style5Formatter,
    "style6": Style6Formatter,
    "style7": Style7Formatter,
    "style8": Style8Formatter,
    "style9": Style9Formatter,
    "style10": Style10Formatter,
    "custom": CustomCitationFormatter,
}


def create_formatter(ref_style_cfg: Dict[str, Any]) -> BaseCitationFormatter:
    preset = ref_style_cfg.get("preset", "custom")
    cls = FORMATTER_MAP.get(preset, CustomCitationFormatter)
    return cls(ref_style_cfg)


# ==============================================================================
# ПАКЕТНАЯ ОБРАБОТКА И ЗАПИСЬ В DOCX
# ==============================================================================

def _check_missing_metadata(metadata: Dict[str, Any]) -> Optional[str]:
    missing = []
    if not metadata.get("volume"):
        missing.append("volume")
    if not metadata.get("pages") and not metadata.get("article_number"):
        missing.append("pages/article number")
    if not missing:
        return None
    return f"Отсутствуют метаданные ({', '.join(missing)}) — проверьте источник."


def batch_format_references(
    ordered_refs: List[Dict[str, Any]],
    ref_style_cfg: Dict[str, Any],
    progress_callback: Optional[Callable[[float, str], None]] = None,
) -> List[Dict[str, Any]]:
    """
    Параллельно получает метаданные Crossref и форматирует весь список ordered_refs.
    Если reformat_existing=False, старые ссылки без флага NEW DOI остаются в исходном виде.
    """
    processor = DOIProcessor()
    formatter = create_formatter(ref_style_cfg)
    reformat_existing = bool(ref_style_cfg.get("reformat_existing", True))

    results: List[Optional[Dict[str, Any]]] = [None] * len(ordered_refs)
    to_fetch: List[Tuple[int, str, str]] = []  # (idx, doi, raw)

    for idx, item in enumerate(ordered_refs):
        is_new = item.get("source") == "NEW DOI"
        raw_txt = item.get("raw", "")
        doi_val = item.get("doi")

        if not is_new and not reformat_existing and raw_txt:
            results[idx] = {
                "elements": [(raw_txt, False, False, "", False, None)],
                "is_error": False,
                "metadata": None,
                "doi": doi_val,
                "missing_metadata": None,
            }
            continue

        if not doi_val and raw_txt:
            doi_val = processor.find_doi(raw_txt)

        if doi_val:
            to_fetch.append((idx, doi_val, raw_txt))
        else:
            results[idx] = {
                "elements": raw_txt or "[DOI не найден — проверьте ссылку вручную]",
                "is_error": True,
                "metadata": None,
                "doi": None,
                "missing_metadata": None,
            }

    total_fetch = len(to_fetch)
    if total_fetch > 0:
        completed = 0
        with concurrent.futures.ThreadPoolExecutor(max_workers=CROSSREF_WORKERS) as executor:
            fut_map = {
                executor.submit(processor.extract_metadata_with_cache, doi): (idx, doi, raw_txt)
                for idx, doi, raw_txt in to_fetch
            }
            for fut in concurrent.futures.as_completed(fut_map):
                idx, doi, raw_txt = fut_map[fut]
                try:
                    meta = fut.result(timeout=REQUEST_TIMEOUT)
                except Exception:
                    meta = None

                if meta:
                    els, is_err = formatter.format_reference(meta)
                    results[idx] = {
                        "elements": els,
                        "is_error": is_err,
                        "metadata": meta,
                        "doi": doi,
                        "missing_metadata": _check_missing_metadata(meta),
                    }
                else:
                    results[idx] = {
                        "elements": raw_txt or f"https://doi.org/{doi} [Crossref не ответил]",
                        "is_error": True,
                        "metadata": None,
                        "doi": doi,
                        "missing_metadata": None,
                    }

                completed += 1
                if progress_callback:
                    progress_callback(completed / total_fetch, f"Crossref: {completed}/{total_fetch}")

    return [r for r in results if r is not None]


def _add_external_hyperlink(paragraph, text: str, url: str):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hl = OxmlElement("w:hyperlink")
    hl.set(qn("r:id"), r_id)
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    c = OxmlElement("w:color")
    c.set(qn("w:val"), "0000FF")
    rPr.append(c)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    r.append(t)
    hl.append(r)
    paragraph._p.append(hl)


def _shade_run(run, fill_hex: str):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill_hex)
    run._element.get_or_add_rPr().append(shd)


def write_formatted_ref_to_paragraph(paragraph, num_prefix: str, ref_result: Dict[str, Any], ref_style_cfg: Dict[str, Any]):
    """Записывает отформатированную ссылку в абзац Word с курсивом, жирным, DOI-ссылкой и подсветкой проблем."""
    paragraph.add_run(num_prefix)
    elements = ref_result["elements"]
    is_error = ref_result["is_error"]
    missing_warn = ref_result.get("missing_metadata")

    if is_error or isinstance(elements, str):
        r = paragraph.add_run(str(elements))
        if is_error:
            _shade_run(r, "FFFF00")
        return

    for j, (val, italic, bold, sep, is_hl, doi_val) in enumerate(elements):
        if is_hl and doi_val:
            _add_external_hyperlink(paragraph, val, f"https://doi.org/{doi_val}")
        elif val:
            r = paragraph.add_run(val)
            if italic:
                r.font.italic = True
            if bold:
                r.font.bold = True
            if missing_warn:
                _shade_run(r, "FFC0CB")

        if sep and j < len(elements) - 1:
            paragraph.add_run(sep)

    if ref_style_cfg.get("final_punctuation") == "." and ref_style_cfg.get("preset") == "custom":
        paragraph.add_run(".")


def get_preview_html(ref_style_cfg: Dict[str, Any]) -> str:
    """Генерирует HTML-предпросмотр выбранного стиля на тестовой статье."""
    sample = {
        "authors": [{"given": "Daniel R.", "family": "Dreyer"}, {"given": "Sungjin", "family": "Park"}],
        "title": "The chemistry of graphene oxide",
        "journal": "Chemical Society Reviews",
        "year": 2010,
        "volume": "39",
        "issue": "1",
        "pages": "228-240",
        "article_number": "",
        "doi": "10.1039/B917103G",
    }
    formatter = create_formatter(ref_style_cfg)
    elements, _ = formatter.format_reference(sample)
    parts = []
    for j, (val, italic, bold, sep, is_hl, _) in enumerate(elements):
        v = html.escape(str(val))
        if is_hl:
            v = f"<span style='color:#0000EE;text-decoration:underline;'>{v}</span>"
        if italic and bold:
            v = f"<b><i>{v}</i></b>"
        elif italic:
            v = f"<i>{v}</i>"
        elif bold:
            v = f"<b>{v}</b>"
        parts.append(v)
        if sep and j < len(elements) - 1:
            parts.append(html.escape(sep))
    if ref_style_cfg.get("final_punctuation") == "." and ref_style_cfg.get("preset") == "custom":
        parts.append(".")
    return "".join(parts)