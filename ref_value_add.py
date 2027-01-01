"""
Value-add mode for Step 3 — Reference Conversion (Auto).

Rule: the original reference text is kept exactly as it is, unless a change
is 100% certain. Every reference gets colour (character-style) tagging.

    Tier A  journal, book, edited book, book chapter — parsed with confidence
            -> colour tagging + a small whitelist of certain fixes
    Tier B  everything else (web, news, report, lecture, ...) or low confidence
            -> colour tagging only, no text change at all

The AI / database proposal (segments from build_segments_apa/ama) is used for
two things only:
    1. to know which part of the reference is author, year, title, source ...
    2. as the source of candidate changes, each of which is accepted only if it
       is on the whitelist below; everything else is rejected and the original
       text is kept.

Whitelist (Tier A only):
    - hyphen -> en dash between digits, when the proposal has the en dash
    - straight quotes -> curly quotes
    - several spaces -> one space (no other whitespace change, e.g. the French
      narrow no-break space before ':' is kept)
    - a duplicated period is removed
    - capital letter for the first word of a title / subtitle (after : ? ! —)
    - lowercase for a Title Case title word, only when the title is in Title
      Case, the word is not a known proper noun, and the same word is used in
      lowercase elsewhere in the document (evidence that it is a common word)
    - French month name in the date -> English month name
    - a DOI found in the database, added only when the database record matches
      the reference exactly (title, first author, year, volume, first page)
"""

from __future__ import annotations

import copy
import difflib
import logging
import re
import unicodedata
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Set, Tuple

from docx.oxml import OxmlElement
from docx.oxml.ns import qn

logger = logging.getLogger(__name__)

AUTHOR_NAME = "S4C Reference Converter"

TIER_A_TYPES = frozenset({"journal", "book", "edited_book", "book_chapter"})
TITLE_STYLES = frozenset({"bib_title", "bib_article", "bib_book", "bib_chaptertitle"})
INLINE_ITALIC = "bib_inline_italic"

# Small words that are always lowercase inside an English Title Case title.
_SMALL_WORDS = frozenset({
    "a", "an", "the", "and", "but", "or", "nor", "for", "so", "yet",
    "as", "at", "by", "in", "of", "on", "per", "to", "up", "via", "vs",
    "with", "from", "into", "onto", "over", "than", "upon", "among",
})

_FRENCH_MONTHS = {
    "janvier": "January", "février": "February", "fevrier": "February",
    "mars": "March", "avril": "April", "mai": "May", "juin": "June",
    "juillet": "July", "août": "August", "aout": "August",
    "septembre": "September", "octobre": "October", "novembre": "November",
    "décembre": "December", "decembre": "December",
}
_ENGLISH_MONTHS = frozenset({
    "january", "february", "march", "april", "may", "june", "july",
    "august", "september", "october", "november", "december",
})

_TOKEN_RE = re.compile(r"\w+|\s+|[^\w\s]", re.UNICODE)
_SUBTITLE_MARKS = frozenset({":", "?", "!", "—"})


# ─────────────────────────────────────────────────────────────────────────────
# Data
# ─────────────────────────────────────────────────────────────────────────────

@dataclass
class Chunk:
    text: str
    style: Optional[str]
    kind: str            # "keep" | "ins" | "del"
    src: int             # index into the original text used for run formatting


@dataclass
class ValueAddResult:
    tier: str
    tier_reason: str
    chunks: List[Chunk]
    accepted: List[str] = field(default_factory=list)
    rejected: List[str] = field(default_factory=list)
    comments: List[str] = field(default_factory=list)

    @property
    def final_text(self) -> str:
        return "".join(c.text for c in self.chunks if c.kind != "del")


# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────

def _tokens(text: str) -> List[str]:
    return _TOKEN_RE.findall(text)


_MATCH_MAP = {"‘": "'", "’": "'", "“": '"', "”": '"', "–": "-", "—": "-",
              "‐": "-", "‑": "-", " ": " "}
# styles that name the source (colour may be extended over a shortened name)
_SOURCE_STYLES = frozenset({"bib_publisher", "bib_journal", "bib_institution"})
# types whose source part is always tagged by the proposal
_JOURNAL_LIKE = frozenset({"journal"})
_NAME_STYLES = frozenset({"bib_surname", "bib_fname", "bib_ed-surname", "bib_ed-fname"})
# style for an untagged source part, by reference type (None = leave it)
_FALLBACK_SOURCE = {"website": "bib_journal", "report": "bib_institution", "thesis": None}


def _norm_match(text: str) -> str:
    """Case / quote / dash folding that keeps every character in place."""
    out = []
    for c in text or "":
        c = _MATCH_MAP.get(c, c)
        low = c.lower()
        out.append(low if len(low) == 1 else c)
    return "".join(out)


_PARTICLES = frozenset({"de", "van", "von", "der", "den", "da", "di", "du", "la", "le", "del", "della",
                        "dos", "das", "ten", "ter", "bin", "ibn", "al", "el", "st."})
_ORG_WORDS = frozenset({
    "association", "foundation", "institute", "institution", "university", "department", "organization",
    "organisation", "agency", "centre", "center", "centers", "council", "society", "ministry", "fund",
    "government", "office", "committee", "board", "commission", "college", "services", "service",
    "health", "national", "international", "group", "inc", "ltd", "corporation", "company", "network",
    "alliance", "coalition", "federation", "bureau", "authority", "trust", "statistics", "nations",
    "union", "league", "academy", "press", "hospital", "clinic", "program", "programme", "project",
    "team", "consortium", "partnership", "initiative", "school", "library", "museum", "news", "times"})


def _name_word(w: str) -> bool:
    w2 = w.replace("'", "").replace("’", "").replace("-", "")
    return bool(w2) and w2.isalpha() and w[0].isupper() and not (len(w) > 1 and w.isupper())


def _surnameish(t: str) -> bool:
    """'Hantool', 'Al-Alaboush', 'Singh Kaswan', 'de Beaumont'."""
    words = t.split()
    if not words or len(words) > 4:
        return False
    if any(w.lower().strip(".,") in _ORG_WORDS for w in words):
        return False
    return any(_name_word(w) for w in words) and all(_name_word(w) or w.lower() in _PARTICLES for w in words)


def _initials(t: str) -> bool:
    """'D. A.', 'E.-S.', 'J. A. J.', 'Y. M.' (also with Jr.)."""
    t = re.sub(r",?\s*(?:Jr|Sr|II|III)\.?$", "", t.strip())
    return bool(re.fullmatch(r"[A-Z][a-z]?\.(?:[\s\-]*[A-Z][a-z]?\.)*", t))


def _direct_name(t: str) -> Optional[Tuple[int, int]]:
    """'Ellen M. Harper' -> (end of given names, start of surname) offsets."""
    words = list(re.finditer(r"\S+", t))
    if len(words) < 2 or len(words) > 5:
        return None
    if any(w.group(0).lower().strip(".,") in _ORG_WORDS for w in words):
        return None
    # surname starts at the last word, or at a particle before it
    s = len(words) - 1
    while s - 1 >= 1 and words[s - 1].group(0).lower() in _PARTICLES:
        s -= 1
    given, sur = words[:s], words[s:]
    if not _name_word(given[0].group(0)):
        return None
    for w in given[1:]:
        g = w.group(0)
        if not (_name_word(g) or re.fullmatch(r"[A-Z]\.(?:-?[A-Z]\.)*", g)):
            return None
    if not _name_word(sur[-1].group(0)):
        return None
    return given[-1].end(), sur[0].start()


def _org_key(text: str) -> str:
    k = _fold(text)
    return re.sub(r"^the\s+", "", k)


def _fold(text: str) -> str:
    """Lowercase, strip accents/punctuation and squash spaces (for matching)."""
    t = unicodedata.normalize("NFKD", text or "")
    t = "".join(c for c in t if not unicodedata.combining(c))
    t = re.sub(r"[^\w\s]", " ", t.lower())
    return re.sub(r"\s+", " ", t).strip()


def resolve_inline_italic(segments: Sequence[Tuple[str, Optional[str]]]) -> List[Tuple[str, Optional[str], bool]]:
    """Replace 'bib_inline_italic' by the surrounding title style.

    Italic words inside a title used to lose the title style (only the spaces
    between them were coloured). Returns (text, style, force_italic)."""
    out: List[Tuple[str, Optional[str], bool]] = []
    segs = list(segments)
    for idx, (text, style) in enumerate(segs):
        if style != INLINE_ITALIC:
            out.append((text, style, False))
            continue
        base = None
        for j in range(idx - 1, -1, -1):
            if segs[j][1] and segs[j][1] != INLINE_ITALIC:
                base = segs[j][1]
                break
        if base not in TITLE_STYLES:
            for j in range(idx + 1, len(segs)):
                if segs[j][1] and segs[j][1] != INLINE_ITALIC:
                    if segs[j][1] in TITLE_STYLES:
                        base = segs[j][1]
                    break
        out.append((text, base if base in TITLE_STYLES else None, True))
    return out


def build_doc_vocabulary(doc) -> Set[str]:
    """Words that appear in lowercase somewhere in the document.

    A Title Case word is only lowercased if the author also writes it in
    lowercase elsewhere — strong evidence that it is a common word and not a
    proper noun (e.g. 'trials' yes, 'Canadian' / 'Montreal' / 'Trump' no)."""
    vocab: Set[str] = set()
    try:
        for p in doc.paragraphs:
            text = p.text
            for w in re.findall(r"\b[a-zà-ÿ][a-zà-ÿ'’-]*\b", text):
                vocab.add(w.lower())
            # capitalised in the middle of a sentence -> evidence of a proper noun
            # (body text only: reference entries may hold Title Case titles)
            if _REF_LIKE.search(text[:250]):
                continue
            for m in re.finditer(r"(?<=[a-zà-ÿ,;] )([A-ZÀ-Þ][a-zà-ÿ'’-]+)", text):
                vocab.add(PROPER_MARK + m.group(1).lower())
    except Exception as exc:  # pragma: no cover
        logger.debug(f"vocabulary build failed: {exc}")
    return vocab


PROPER_MARK = "\x01"
_REF_LIKE = re.compile(r"\((?:\d{4}[a-z]?|n\.d\.)[,)]")


def _forms(word: str) -> List[str]:
    w = word.lower().strip("'’")
    out = [w]
    for suf, rep in (("ies", "y"), ("es", ""), ("s", ""), ("ing", ""), ("ed", ""), ("ed", "e"), ("ly", "")):
        if w.endswith(suf) and len(w) - len(suf) >= 3:
            out.append(w[: len(w) - len(suf)] + rep)
    out += [w + "s", w + "es"]
    return out


def _seen_lower(word: str, vocab: Set[str]) -> bool:
    return any(f in vocab for f in _forms(word))


def _seen_proper(word: str, vocab: Set[str]) -> bool:
    return (PROPER_MARK + word.lower()) in vocab or _is_proper_noun(word)


def _is_proper_noun(word: str) -> bool:
    try:
        import ReferenceConversion as rc
        rc._load_proper_noun_dict()
        canon = rc._PROPER_NOUN_CANONICAL or {}
        if word.lower() in canon:
            return True
        if rc._PROPER_NOUNS.fullmatch(word):
            return True
    except Exception:
        pass
    return False


# ─────────────────────────────────────────────────────────────────────────────
# Tier
# ─────────────────────────────────────────────────────────────────────────────

def classify_tier(raw_text: str, meta: Dict, ref_type: str, ai_ok: bool = True) -> Tuple[str, str]:
    if not ai_ok:
        return "B", "no AI result (tagging only)"
    rt = (ref_type or "").lower()
    if rt not in TIER_A_TYPES:
        return "B", f"type '{rt or 'unknown'}' gets tagging only"
    raw_f = _fold(raw_text)
    title = (meta.get("bib_chaptertitle") or meta.get("bib_article")
             or meta.get("bib_title") or meta.get("bib_book") or "")
    if not title or _fold(title) not in raw_f:
        return "B", "title not found verbatim in the reference"
    year = re.search(r"\d{4}", meta.get("bib_year") or "")
    if not year or year.group(0) not in raw_text:
        return "B", "year not found in the reference"
    first = (meta.get("bib_surname") or meta.get("bib_organization")
             or meta.get("bib_ed_surname") or "").split("|")[0].strip()
    if first and _fold(first) and _fold(first) not in raw_f:
        return "B", "first author not found in the reference"
    if rt == "journal":
        journal = meta.get("bib_journal") or ""
        if journal and _fold(journal) not in raw_f:
            # Journal name differs (e.g. DB expansion) — still Tier A, the guard
            # rejects the journal change, but note it.
            return "A", "journal name differs from source (kept as in source)"
    return "A", f"{rt} parsed with confidence"


# ─────────────────────────────────────────────────────────────────────────────
# DOI verification
# ─────────────────────────────────────────────────────────────────────────────

def _clean_doi(value: str) -> str:
    v = str(value or "").strip()
    v = re.sub(r"^(?:https?://(?:dx\.)?doi\.org/|doi:\s*)", "", v, flags=re.I)
    return v.rstrip(".")


JOURNAL_TYPES = frozenset({"journal-article", "journal", ""})
BOOK_TYPES = frozenset({"book", "monograph", "edited-book", "reference-book", "book-set", "book-series"})
CHAPTER_TYPES = frozenset({"book-chapter", "book-section", "book-part", "reference-entry"})
CONFIDENT = 0.85


def _ratio(a: str, b: str) -> float:
    a, b = _fold(a), _fold(b)
    if not a or not b:
        return 0.0
    return difflib.SequenceMatcher(None, a, b).ratio()


def _first(v) -> str:
    if isinstance(v, list):
        return str(v[0]) if v else ""
    return str(v or "")


def _src_fields(raw: str, meta: Optional[Dict]) -> Dict[str, str]:
    """Title / journal / volume / pages of the SOURCE reference (from the AI
    metadata when available, checked against the raw text)."""
    meta = meta or {}
    f = {
        "title": meta.get("bib_article") or meta.get("bib_chaptertitle") or meta.get("bib_title") or meta.get("bib_book") or "",
        "journal": meta.get("bib_journal") or "",
        "publisher": meta.get("bib_publisher") or "",
        "volume": "", "fpage": "",
    }
    if not f["title"]:
        m = re.search(r"\)\.\s+(.+?[.?!])(?:\s|$)", raw)
        f["title"] = m.group(1).rstrip(".") if m else ""
    vol = str(meta.get("bib_volume") or "").strip()
    if vol and re.search(r"(?<![\w.])" + re.escape(vol) + r"(?![\w])", raw):
        f["volume"] = vol
    fp = str(meta.get("bib_fpage") or "").strip()
    if fp and re.search(r"(?<![\w])" + re.escape(fp) + r"(?![\w])", raw):
        f["fpage"] = fp
    if not f["fpage"]:
        m = re.search(r",\s*([A-Za-z]?\d+)\s*[-–‑]\s*[A-Za-z]?\d+\s*\.?\s*(?:https?://\S+|doi:\S+)?\s*$", raw)
        if m:
            f["fpage"] = m.group(1)
    # Journal name and volume straight from the text: "... Title. Journal, 22(4), 1–9."
    if not f["volume"] or not f["journal"]:
        lo = raw.find(f["title"]) + len(f["title"]) if f["title"] and f["title"] in raw else 0
        m = re.search(r"(?:^|[.?!])\s+([^.]{2,120}?),\s*(\d+)\s*(?:\([^)]*\))?\s*(?:[,.]|$)", raw[lo:])
        if m:
            f["journal"] = f["journal"] or m.group(1).strip()
            f["volume"] = f["volume"] or m.group(2)
    return f


def verify_db_match(raw_text: str, cr: Optional[Dict], meta: Optional[Dict] = None,
                    kind: str = "journal") -> Dict:
    """Score a PubMed / CrossRef record against the reference.

    level 'strict'    title, first author, year, volume and first page all
                      match exactly -> may ADD and CORRECT DOI / issue
    level 'confident' score >= 85% on title, first author, year, journal and
                      volume (book: title, author, year, publisher) and no
                      conflict -> may only ADD what is missing (pages, issue,
                      DOI)
    A conflict (different year, first author, volume or first page) always
    rejects the record: it is a different work."""
    out = {"verified": False, "level": None, "score": 0.0, "doi": None, "issue": None,
           "volume": None, "fpage": None, "lpage": None, "page": None, "kind": kind, "reason": ""}
    if not cr:
        out["reason"] = "no database record"
        return out
    out["doi"] = _clean_doi(cr.get("DOI") or cr.get("doi") or "") or None
    db_type = (cr.get("type") or "").lower()
    allowed = {"journal": JOURNAL_TYPES, "book": BOOK_TYPES, "chapter": CHAPTER_TYPES}[kind]
    if db_type not in allowed and not (kind != "journal" and db_type == ""):
        out["reason"] = f"database record is '{db_type or 'unknown'}', not a {kind}"
        return out
    src = _src_fields(raw_text, meta)
    raw_f = _fold(raw_text)
    db_title = _first(cr.get("title"))
    if kind == "chapter":
        db_title = db_title or _first(cr.get("container-title"))
    t_contained = bool(db_title) and len(_fold(db_title)) >= 12 and _fold(db_title) in raw_f
    title_sim = 1.0 if t_contained else _ratio(db_title, src["title"])
    # gates
    authors = cr.get("author") or cr.get("editor") or []
    fam = ""
    if authors:
        a0 = authors[0]
        fam = (a0.get("family") or a0.get("name") or "") if isinstance(a0, dict) else str(a0).split("|")[0]
    author_ok = bool(fam) and _fold(fam) in _fold(raw_text[:120])
    years = set()
    for k in ("published-print", "published-online", "issued", "created", "published"):
        v = cr.get(k)
        dp = v.get("date-parts") if isinstance(v, dict) else None
        if dp and dp[0] and dp[0][0]:
            years.add(str(dp[0][0]))
    if cr.get("year"):
        years.add(str(cr.get("year")))
    src_years = set(re.findall(r"\((\d{4})", raw_text))
    year_ok = bool(years & src_years)
    if not author_ok:
        out["reason"] = "first author differs"; return out
    if not year_ok:
        out["reason"] = "year differs"; return out
    if title_sim < 0.80:
        out["reason"] = f"title differs ({title_sim:.0%})"; return out
    vol = str(cr.get("volume") or "").strip()
    page = str(cr.get("page") or "").strip()
    fpage = re.split(r"[-–]", page)[0].strip() if page else ""
    lpage = re.split(r"[-–]", page)[1].strip() if page and re.search(r"[-–]", page) else ""
    if src["volume"] and vol and src["volume"] != vol:
        out["reason"] = f"volume differs ({src['volume']} vs {vol})"; return out
    if src["fpage"] and fpage and src["fpage"].lstrip("0") != fpage.lstrip("0"):
        out["reason"] = f"first page differs ({src['fpage']} vs {fpage})"; return out
    # score
    if kind == "journal":
        db_j = _first(cr.get("container-title"))
        short_j = _first(cr.get("short-container-title"))
        j_sim = max(_ratio(db_j, src["journal"]), _ratio(short_j, src["journal"]),
                    1.0 if db_j and _fold(db_j) in raw_f else 0.0)
        vol_sc = 1.0 if (vol and src["volume"] == vol) else 0.0
        score = 0.35 * title_sim + 0.20 + 0.15 + 0.15 * j_sim + 0.15 * vol_sc
    else:
        pub = _first(cr.get("publisher"))
        p_sim = max(_ratio(pub, src["publisher"]), 1.0 if pub and _fold(pub) in raw_f else 0.0)
        score = 0.45 * title_sim + 0.25 + 0.15 + 0.15 * p_sim
    out["score"] = round(score, 3)
    strict = (kind == "journal" and t_contained and vol and src["volume"] == vol
              and fpage and src["fpage"] and src["fpage"].lstrip("0") == fpage.lstrip("0"))
    issue = str(cr.get("issue") or "").strip()
    out.update(volume=vol or None, fpage=fpage or None, lpage=lpage or None, page=page or None,
               issue=issue if re.fullmatch(r"[\w][\w\-–/ ]{0,14}", issue or "") else None)
    if strict:
        out.update(verified=True, level="strict", reason="exact match")
    elif score >= CONFIDENT:
        out.update(verified=True, level="confident", reason=f"{score:.0%} match")
    else:
        out["reason"] = f"match only {score:.0%} (needs 85%)"
    return out


_JOURNAL_PATTERN = re.compile(r"\b\d+\s*(?:\(\s*[\w\-–‑/ ]{1,15}\))?\s*,\s*[A-Za-z]?\d+\s*[-–‑]\s*[A-Za-z]?\d+")


def second_chance_lookup(raw_text: str, meta: Optional[Dict] = None, kind: str = "journal") -> Tuple[Optional[Dict], Dict]:
    """Re-check PubMed / CrossRef candidates with verify_db_match when the
    general search found nothing usable (e.g. the database stores a shorter
    title, or the page numbers are missing in the source)."""
    miss = {"verified": False, "level": None, "score": 0.0, "doi": None, "issue": None, "volume": None,
            "fpage": None, "lpage": None, "page": None, "kind": kind, "reason": "no database record"}
    try:
        import ReferencesStructing as R
        src = _src_fields(raw_text, meta)
        title = src["title"]
        if not title:
            p = R.parse_apa_reference_raw(raw_text)
            title = _first(p.get("title"))
        if not title:
            return None, miss
        year = (re.search(r"\((\d{4})", raw_text) or [None, None])[1]
        cands: List[Dict] = []
        if kind == "journal":
            try:
                for pid in R.pubmed_search_ids(title, src["journal"] or None, year, max_results=4):
                    root = R.pubmed_fetch_xml(pid)
                    item = R.pubmed_parse_article_from_xml(root) if root is not None else None
                    if item:
                        c = R.pubmed_to_crossref_like(item)
                        c["type"] = "journal-article"
                        cands.append(c)
            except Exception:
                pass
            cands += R.crossref_search(title, src["journal"] or None, year, rows=R.CROSSREF_ROWS) or []
        else:
            cands += R.crossref_search(title, None, year, rows=R.CROSSREF_ROWS) or []
        best, best_m = None, miss
        for c in cands:
            m = verify_db_match(raw_text, c, meta, kind)
            if m["verified"] and (best is None or (m["level"] == "strict") or m["score"] > best_m["score"]):
                best, best_m = c, m
                if m["level"] == "strict":
                    break
            elif not best_m.get("verified") and m["score"] > best_m.get("score", 0):
                best_m = m
        return best, best_m
    except Exception as exc:
        logger.debug(f"second-chance lookup failed: {exc}")
    return None, miss


def check_db_doi(raw_text: str, cr: Optional[Dict]) -> Tuple[Optional[str], Optional[str]]:
    """Backward-compatible wrapper: (verified_doi, unverified_candidate)."""
    m = verify_db_match(raw_text, cr)
    if not m["doi"] or re.search(r"10\.\d{4,9}/", raw_text):
        return None, None
    return (m["doi"], None) if m["verified"] else (None, m["doi"])


def _en_dash(v: str) -> str:
    return re.sub(r"(?<=\w)-(?=\w)", "\u2013", v)


def _forced_db_edits(raw: str, m: Dict) -> List[Tuple[int, int, str, Optional[str], str]]:
    """Edits from a verified database match: (start, end, new_text, style, reason).

    confident match: only ADD what is missing (issue, pages, DOI)
    strict match:    may also CORRECT a different issue or DOI"""
    edits = []
    if not m or not m.get("verified"):
        return edits
    strict = m.get("level") == "strict"
    vol, issue, doi = m.get("volume"), m.get("issue"), m.get("doi")
    tag = "exact match" if strict else f"{m.get('score', 0):.0%} match"
    if m.get("kind") == "journal" and vol:
        # volume(issue) block: after the year, before any URL/DOI
        yr = re.search(r"\(\d{4}[a-z]?[^)]*\)", raw)
        lo = yr.end() if yr else 0
        # never look inside the URL / DOI
        url = re.search(r"https?://|www\.|doi:|\b10\.\d{4,9}/", raw[lo:], re.I)
        hi = lo + url.start() if url else len(raw)
        # the volume follows the journal name: ", 44(3)" — first such place
        vm = re.search(r"(?<=,)\s*(" + re.escape(vol) + r")(?:\s*\(([^)]*)\))?(?=\s*[,.:;]|\s*$)",
                       raw[lo:hi])
        if vm:
            vs, ve = lo + vm.start(1), lo + vm.end()
            g1s = lo + vm.start(2) if vm.group(2) is not None else None
            g1e = lo + vm.end(2) if vm.group(2) is not None else None
            after = raw[ve:]
            has_pages = bool(re.match(r"\s*[,:]\s*(?:Article\s+|Art\.\s*|pp?\.\s*)?[A-Za-z]?\d+", after, re.I))
            add: List[Tuple[str, Optional[str]]] = []
            why: List[str] = []
            if issue:
                new_issue = _en_dash(issue)
                if vm.group(2) is not None:
                    cur = vm.group(2).strip()
                    if strict and cur.replace("\u2013", "-").replace(" ", "").lower() != issue.replace("\u2013", "-").replace(" ", "").lower():
                        edits.append((g1s, g1e, new_issue, "bib_issue",
                                      f"issue corrected from database ({tag}): '{cur}' -> '{new_issue}'"))
                else:
                    add += [("(", None), (new_issue, "bib_issue"), (")", None)]
                    why.append(f"issue added ({new_issue})")
            if not has_pages and m.get("fpage"):
                # an article number (no last page, 5+ digits) is "Article 101316" in APA 7
                lead = ", Article " if (not m.get("lpage") and re.fullmatch(r"e?\d{5,}", m["fpage"])) else ", "
                add += [(lead, None), (m["fpage"], "bib_fpage")]
                if m.get("lpage"):
                    add += [("\u2013", None), (m["lpage"], "bib_lpage")]
                why.append(f"pages added ({m['fpage']}" + (f"\u2013{m['lpage']}" if m.get("lpage") else "") + ")")
            if add:
                edits.append((ve, ve, add, None, " and ".join(why) + f" from database ({tag})"))
    # DOI
    if doi:
        dm = re.search(r"10\.\d{4,9}/[^\s]+?(?=[.,;]?\s*$|\s)", raw)
        if dm:
            if strict and dm.group(0).lower() != doi.lower():
                edits.append((dm.start(), dm.end(), doi, "bib_doi",
                              f"DOI corrected from database (exact match): '{dm.group(0)}' -> '{doi}'"))
        elif not re.search(r"https?://|www\.", raw):
            body = raw.rstrip()
            lead = " " if body.endswith(".") else ". "
            edits.append((len(body), len(body), [(lead, None), (f"https://doi.org/{doi}", "bib_doi")], None,
                          f"DOI added from database ({tag}): {doi}"))
    return edits


def _apply_forced(chunks: List[Chunk], edits) -> List[Chunk]:
    """Overlay database edits on the planned chunks (original-text positions).

    edit = (start, end, parts, style, reason); parts is a string or a list of
    (text, style). start == end means a pure insertion."""
    for start, end, new, style, _ in sorted(edits, key=lambda e: -e[0]):
        parts = new if isinstance(new, list) else [(new, style)]
        ins = [Chunk(t, st, "ins", start) for t, st in parts if t]
        out: List[Chunk] = []
        placed = False
        for c in chunks:
            if c.kind == "ins":
                out.append(c)
                continue
            a, b = c.src, c.src + len(c.text)
            if start == end:                                   # insertion
                if not placed and a < start < b:
                    out.append(Chunk(c.text[:start - a], c.style, c.kind, a))
                    out.extend(ins); placed = True
                    out.append(Chunk(c.text[start - a:], c.style, c.kind, start))
                    continue
                if not placed and a >= start:
                    out.extend(ins); placed = True
                out.append(c)
                continue
            if b <= start or a >= end:                          # outside the span
                if not placed and a >= end:
                    out.extend(ins); placed = True
                out.append(c)
                continue
            if a < start:
                out.append(Chunk(c.text[:start - a], c.style, c.kind, a))
            mid_a, mid_b = max(a, start), min(b, end)
            if mid_b > mid_a:
                out.append(Chunk(c.text[mid_a - a:mid_b - a], c.style, "del", mid_a))
            if not placed and mid_b == end:
                out.extend(ins); placed = True
            if b > end:
                out.append(Chunk(c.text[end - a:], c.style, c.kind, end))
        if not placed:
            out.extend(ins)
        chunks = out
    return chunks


# ─────────────────────────────────────────────────────────────────────────────
# Change planning
# ─────────────────────────────────────────────────────────────────────────────

class _Planner:
    def __init__(self, raw: str, segments, tier: str, vocab: Set[str],
                 verified_doi: Optional[str], ref_type: str = ""):
        self.raw = raw
        self.tier = tier
        self.vocab = vocab
        self.verified_doi = verified_doi
        self.ref_type = (ref_type or "").lower()
        resolved = resolve_inline_italic(segments)
        self.resolved = resolved
        self.new_text = "".join(t for t, _, _ in resolved)
        self.new_style: List[Optional[str]] = []
        for t, s, _ in resolved:
            self.new_style.extend([s] * len(t))
        self.o_tok = _tokens(raw)
        self.n_tok = _tokens(self.new_text)
        self.o_pos = self._positions(self.o_tok)
        self.n_pos = self._positions(self.n_tok)
        self.accepted: List[str] = []
        self.rejected: List[str] = []
        self.unsure_case: List[str] = []
        self.sentence_case_ok = False

    @staticmethod
    def _positions(toks):
        pos, p = [], 0
        for t in toks:
            pos.append(p)
            p += len(t)
        return pos

    def _n_style(self, j: int) -> Optional[str]:
        start = self.n_pos[j]
        tok = self.n_tok[j]
        for k in range(len(tok)):
            s = self.new_style[start + k] if start + k < len(self.new_style) else None
            if s:
                return s
        return None

    # ── title-case analysis on the ORIGINAL title tokens ───────────────────
    def _title_info(self, o_styles: List[Optional[str]]):
        """Return (is_title_case, first_word_idx_set) for original tokens."""
        title_idx = [i for i, s in enumerate(o_styles) if s in TITLE_STYLES]
        if not title_idx:
            return False, set()
        starts: Set[int] = set()
        prev_mark = True
        considered = caps = 0
        for i in range(title_idx[0], title_idx[-1] + 1):
            tok = self.o_tok[i]
            if o_styles[i] not in TITLE_STYLES and not tok.isspace() and tok not in ".,;:?!\u2014\"'“”‘’()":
                prev_mark = True
                continue
            if tok in _SUBTITLE_MARKS:
                prev_mark = True
                continue
            if tok[0].isalpha():
                if prev_mark:
                    starts.add(i)
                elif tok.lower() not in _SMALL_WORDS and len(tok) > 3 and not tok.isupper():
                    considered += 1
                    if tok[0].isupper():
                        caps += 1
                prev_mark = False
        is_tc = considered >= 2 and caps / considered >= 0.75
        return is_tc, starts

    # ── single-token change rules ──────────────────────────────────────────
    def _pair_ok(self, i: int, o: str, n: str, style: Optional[str],
                 is_title_case: bool, starts: Set[int]) -> Optional[str]:
        """Return a reason string if o -> n is a certain fix, else None."""
        if self.tier != "A":
            return None
        prev_o = self.o_tok[i - 1] if i > 0 else ""
        next_o = self.o_tok[i + 1] if i + 1 < len(self.o_tok) else ""
        # hyphen -> en dash between digits
        if o in ("-", "\u2010", "\u2011") and n == "\u2013" and prev_o.isdigit() and next_o.isdigit():
            return "en dash in number range"
        # straight -> curly quotes
        if o == '"' and n in ("\u201c", "\u201d"):
            return "curly quotes"
        if o == "'" and n in ("\u2018", "\u2019"):
            return "curly apostrophe/quote"
        # several spaces -> one
        if o.isspace() and n == " " and set(o) == {" "} and len(o) > 1:
            return "double space"
        # case-only change
        if o != n and o.lower() == n.lower() and o.isalpha():
            if style in TITLE_STYLES:
                if n[0].isupper() and o[0].islower() and n[1:] == o[1:] and i in starts:
                    return "capital at start of title/subtitle"
                if (n[0].islower() and o[0].isupper() and n[1:] == o[1:]
                        and is_title_case and i not in starts and not o.isupper()):
                    if self.sentence_case_ok:
                        return "sentence case (whole title verified)"
                    return None
            if style == "bib_year" and n.lower() in _ENGLISH_MONTHS and o[0].islower() and n[0].isupper():
                return "month capitalised"
            return None
        # French month -> English month (date only)
        if style == "bib_year" and o.lower() in _FRENCH_MONTHS and n == _FRENCH_MONTHS[o.lower()]:
            return "month name in English"
        return None

    def _engine_fix(self, i: int, tok: str, o_styles) -> Optional[Tuple[str, str]]:
        """Certain fixes the engine makes on its own (Tier A): curly quotes."""
        if self.tier != "A":
            return None
        if tok == '"':
            prev = self.o_tok[i - 1] if i > 0 else ""
            opening = (not prev) or prev.isspace() or prev in "([{\u2014"
            return ("\u201c" if opening else "\u201d"), "curly quotes"
        if tok == "'":
            prev = self.o_tok[i - 1] if i > 0 else ""
            nxt = self.o_tok[i + 1] if i + 1 < len(self.o_tok) else ""
            if prev and prev[-1].isalnum():
                return "\u2019", "curly apostrophe"
            if (not prev or prev.isspace() or prev in "([{") and nxt[:1].isalnum():
                return "\u2018", "curly quote"
        return None

    def plan(self) -> List[Chunk]:
        sm = difflib.SequenceMatcher(None, self.o_tok, self.n_tok, autojunk=False)
        ops = sm.get_opcodes()

        # 1) style for every original token
        o_styles: List[Optional[str]] = [None] * len(self.o_tok)
        for tag, i1, i2, j1, j2 in ops:
            if tag == "equal":
                for k in range(i2 - i1):
                    o_styles[i1 + k] = self._n_style(j1 + k)
            elif tag == "replace":
                if i2 - i1 == j2 - j1:
                    for k in range(i2 - i1):
                        o_styles[i1 + k] = self._n_style(j1 + k)
                else:
                    word_styles = {self._n_style(j) for j in range(j1, j2) if self.n_tok[j][0].isalnum()}
                    word_styles.discard(None)
                    if len(word_styles) == 1:
                        st = word_styles.pop()
                        # only as far as the texts agree (ignoring case): the
                        # original may carry extra words the proposal dropped
                        o_txt = _norm_match("".join(self.o_tok[i1:i2]))
                        n_txt = _norm_match("".join(self.n_tok[j1:j2]))
                        common = 0
                        while common < min(len(o_txt), len(n_txt)) and o_txt[common] == n_txt[common]:
                            common += 1
                        limit = None
                        if common >= len(n_txt.rstrip(" .")) and common < len(o_txt):
                            limit = self.o_pos[i1] + common
                        for k in range(i1, i2):
                            if limit is not None and self.o_pos[k] + len(self.o_tok[k]) > limit:
                                break
                            o_styles[k] = st
        # colour what the diff could not place (case/spacing differences,
        # publisher dropped or shortened by the proposal, URLs with spaces)
        self._improve_tags(o_styles)
        # gap fill: unstyled tokens between two tokens of the same style,
        # as long as the gap does not end a sentence (". ")
        self._fill_gaps(o_styles)
        is_tc, starts = self._title_info(o_styles)
        self.sentence_case_ok = is_tc and self._title_all_certain(ops, o_styles, starts)

        # 2) decide each change
        chunks: List[Chunk] = []

        def keep(i, style=None):
            chunks.append(Chunk(self.o_tok[i], o_styles[i] if style is None else style,
                                "keep", self.o_pos[i]))

        def change(i, new, style, reason):
            chunks.append(Chunk(self.o_tok[i], style, "del", self.o_pos[i]))
            chunks.append(Chunk(new, style, "ins", self.o_pos[i]))
            self.accepted.append(f"{reason}: '{self.o_tok[i]}' -> '{new}'")

        def keep_or_engine(i):
            fx = self._engine_fix(i, self.o_tok[i], o_styles)
            if fx:
                change(i, fx[0], o_styles[i], fx[1])
            else:
                keep(i)

        for tag, i1, i2, j1, j2 in ops:
            if tag == "equal":
                for i in range(i1, i2):
                    keep_or_engine(i)
            elif tag == "replace" and i2 - i1 == j2 - j1:
                for k in range(i2 - i1):
                    i, j = i1 + k, j1 + k
                    o, n = self.o_tok[i], self.n_tok[j]
                    if o == n:
                        keep_or_engine(i)
                        continue
                    reason = self._pair_ok(i, o, n, o_styles[i], is_tc, starts)
                    if reason:
                        change(i, n, o_styles[i], reason)
                    else:
                        self.rejected.append(f"'{o}' -> '{n}'")
                        keep_or_engine(i)
            elif tag == "delete":
                for i in range(i1, i2):
                    o = self.o_tok[i]
                    prev_o = self.o_tok[i - 1] if i > 0 else ""
                    next_o = self.o_tok[i + 1] if i + 1 < len(self.o_tok) else ""
                    if (self.tier == "A" and o == "." and i2 - i1 == 1
                            and (prev_o == "." or next_o == ".") and "..." not in self.raw):
                        chunks.append(Chunk(o, o_styles[i], "del", self.o_pos[i]))
                        self.accepted.append("duplicate period removed")
                    else:
                        self.rejected.append(f"delete '{o}'")
                        keep_or_engine(i)
            elif tag == "insert":
                ins = "".join(self.n_tok[j1:j2])
                if self._doi_insert_ok(ins, i1):
                    src = self.o_pos[i1 - 1] if i1 > 0 else 0
                    m = re.search(r"https://doi\.org/\S+", ins)
                    pre = ins[:m.start()]
                    if pre:
                        chunks.append(Chunk(pre, None, "ins", src))
                    chunks.append(Chunk(m.group(0), "bib_doi", "ins", src))
                    self.accepted.append(f"verified DOI added: {self.verified_doi}")
                else:
                    if ins.strip():
                        self.rejected.append(f"insert '{ins.strip()[:60]}'")
            else:  # replace with different lengths -> keep original
                self.rejected.append(
                    f"'{''.join(self.o_tok[i1:i2])[:60]}' -> '{''.join(self.n_tok[j1:j2])[:60]}'")
                for i in range(i1, i2):
                    keep_or_engine(i)
        return _merge(chunks)

    def _title_all_certain(self, ops, o_styles, starts) -> bool:
        """All-or-nothing sentence case: every capitalised word of the title
        (except the first word of title/subtitle) must be settled —
        lowercased by the proposal with evidence, or kept capitalised with
        evidence of being a proper noun. Otherwise nothing is changed."""
        if self.tier != "A":
            return False
        proposal: Dict[int, str] = {}
        for tag, i1, i2, j1, j2 in ops:
            if tag == "equal" or (tag == "replace" and i2 - i1 == j2 - j1):
                for k in range(i2 - i1):
                    proposal[i1 + k] = self.n_tok[j1 + k]
        unsure: List[str] = []
        for i, tok in enumerate(self.o_tok):
            if o_styles[i] not in TITLE_STYLES or i in starts:
                continue
            if not (tok[:1].isupper() and tok.isalpha()) or tok.isupper() or len(tok) == 1:
                continue
            low = tok.lower()
            new = proposal.get(i)
            if new is None:
                unsure.append(tok)                    # proposal rewrote this part
            elif new == low:
                if low in _SMALL_WORDS:
                    continue
                if _seen_lower(tok, self.vocab) and not _is_proper_noun(tok):
                    continue
                unsure.append(tok)
            elif new == tok:
                if _is_proper_noun(tok) or (_seen_proper(tok, self.vocab) and not _seen_lower(tok, self.vocab)):
                    continue                           # proper noun, stays capitalised
                unsure.append(tok)
            else:
                unsure.append(tok)
        if unsure:
            self.unsure_case.extend(unsure)
            return False
        return True

    # ── colouring improvements (styles only, never text) ───────────────────
    def _span_tokens(self, a: int, b: int) -> Optional[Tuple[int, int]]:
        """Token range covering raw[a:b] exactly, or None if not aligned."""
        ta = tb = None
        for i, p in enumerate(self.o_pos):
            if p == a:
                ta = i
            if p + len(self.o_tok[i]) == b:
                tb = i
                break
        if ta is None or tb is None or tb < ta:
            return None
        return ta, tb

    def _is_stop(self, k: int) -> bool:
        """'.' that ends a sentence (followed by space or end)."""
        if self.o_tok[k] != ".":
            return False
        nxt = self.o_tok[k + 1] if k + 1 < len(self.o_tok) else ""
        return nxt == "" or nxt.isspace()

    def _improve_tags(self, o_styles):
        n = len(self.o_tok)
        if not n:
            return
        raw_n = _norm_match(self.raw)
        # 1) anchor: place each proposal segment where it occurs (case /
        #    quote / dash insensitive) in the original, if it is unique there
        merged: List[Tuple[str, Optional[str]]] = []
        for t, s, _ in self.resolved:
            if merged and merged[-1][1] == s:
                merged[-1] = (merged[-1][0] + t, s)
            else:
                merged.append((t, s))
        for text, st in merged:
            if not st:
                continue
            key = text.strip()
            if st not in ("bib_url", "bib_doi"):
                key = key.rstrip(".").strip()
            key_n = _norm_match(key)
            if len(key_n) < 3:
                continue
            a = raw_n.find(key_n)
            if a < 0 or raw_n.find(key_n, a + 1) >= 0:
                continue
            rng = self._span_tokens(a, a + len(key_n))
            if not rng:
                continue
            ta, tb = rng
            if any(o_styles[k] not in (None, st) for k in range(ta, tb + 1)):
                continue
            for k in range(ta, tb + 1):
                o_styles[k] = st
        # 1b) author group read from the original text (mixed "Surname, I."
        #     and "First M. Surname" forms, "…" before the last author)
        author_org = self._tag_authors(o_styles)
        # 2) URL / DOI: tag the whole address, also when the source has a
        #    space inside it ("https://www.site.org/ path/page")
        u0 = next((k for k in range(n) if o_styles[k] in ("bib_url", "bib_doi")), None)
        if u0 is None:
            m = re.search(r"(?:https?://|www\.)\S+", self.raw)
            if m:
                rng = self._span_tokens(m.start(), m.start() + len(m.group(0).rstrip(".,;")))
                if rng and all(o_styles[k] is None for k in range(rng[0], rng[1] + 1)):
                    st = "bib_doi" if "doi.org/" in m.group(0).lower() else "bib_url"
                    for k in range(rng[0], rng[1] + 1):
                        o_styles[k] = st
                    u0 = rng[0]
        # a stray "." / "," before the address is not part of it
        while (u0 is not None and u0 + 1 < n and
               (self.o_tok[u0].isspace() or (self.o_tok[u0] in ".,;:" and (
                   self.o_tok[u0 + 1].isspace() or o_styles[u0 + 1] != o_styles[u0])))):
            o_styles[u0] = None
            u0 = next((k for k in range(u0 + 1, n) if o_styles[k] in ("bib_url", "bib_doi")), None)
        if u0 is not None:
            st = o_styles[u0]
            k = u0 - 1
            while k >= 0 and o_styles[k] is None and not self.o_tok[k].isspace():
                o_styles[k] = st
                k -= 1
            k = u0
            while k < n:
                t = self.o_tok[k]
                if o_styles[k] not in (None, st):
                    break
                if t.isspace():
                    # continue only if the next piece looks like part of an address
                    piece = ""
                    m2 = k + 1
                    while m2 < n and not self.o_tok[m2].isspace():
                        piece += self.o_tok[m2]
                        m2 += 1
                    if not (piece and re.search(r"[/_=?%#~]|\w\.\w|\w-\w", piece)
                            and not piece.startswith(("(", "[")) and o_styles[k + 1] in (None, st)):
                        break
                    for q in range(k, m2):
                        o_styles[q] = st
                    k = m2
                    continue
                if o_styles[k] is None:
                    rest = "".join(self.o_tok[k:]).strip()
                    if rest.strip(".,;") == "":
                        break                       # trailing period stays untagged
                    o_styles[k] = st
                k += 1
        # 3) publisher / site / institution: extend over the rest of the
        #    name the proposal shortened ("Hachette" -> "Hachette UK")
        k = 0
        while k < n:
            st = o_styles[k]
            if st not in _SOURCE_STYLES:
                k += 1
                continue
            j = k
            while j + 1 < n and o_styles[j + 1] == st:
                j += 1
            # "The National Academies Press" when only "National ..." is tagged
            if (k >= 2 and self.o_tok[k - 1].isspace() and self.o_tok[k - 2] in ("The", "the")
                    and o_styles[k - 1] is None and o_styles[k - 2] is None):
                o_styles[k - 2] = o_styles[k - 1] = st
            m = j + 1
            words, ok = 0, False
            while m < n and o_styles[m] is None:
                t = self.o_tok[m]
                if self._is_stop(m) or t in ",;:([" or re.match(r"https?|www", t):
                    ok = True
                    break
                if t[0].isalnum():
                    words += 1
                    if words > 5 or t.isdigit():
                        break
                m += 1
            else:
                ok = True                        # reached a styled token / the end
            if ok and words and m > j + 1:
                for q in range(j + 1, m):
                    o_styles[q] = st
            k = m if m > k else k + 1
        t_idx = [k for k in range(n) if o_styles[k] in TITLE_STYLES]
        org_key = _org_key(author_org) if author_org else ""
        # 4a) organization author repeated after the title -> publisher
        if org_key and t_idx and self.ref_type not in _JOURNAL_LIKE:
            k = t_idx[-1] + 1
            while k < n:
                st = o_styles[k]
                if st in _SOURCE_STYLES:
                    j = k
                    while j + 1 < n and o_styles[j + 1] == st:
                        j += 1
                    if _org_key("".join(self.o_tok[k:j + 1])) == org_key:
                        for q in range(k, j + 1):
                            o_styles[q] = "bib_publisher"
                    k = j + 1
                else:
                    k += 1
        # 4) tagging-only types: the source part the proposal dropped
        #    (often a publisher that repeats the author) gets its style
        if self.ref_type in _JOURNAL_LIKE or any(s in _SOURCE_STYLES for s in o_styles):
            return
        if not t_idx:
            return
        end = next((k for k in range(t_idx[-1] + 1, n) if o_styles[k] in ("bib_url", "bib_doi")), n)
        style = _FALLBACK_SOURCE.get(self.ref_type, "bib_publisher")
        if not style:
            return
        k = t_idx[-1] + 1
        while k < end:
            # one sentence piece: k .. stop
            q = k
            while q < end and not self._is_stop(q):
                q += 1
            toks = list(range(k, q))
            while toks and not self.o_tok[toks[0]][0].isalnum() and self.o_tok[toks[0]] not in "([":
                toks.pop(0)
            while toks and not self.o_tok[toks[-1]][0].isalnum() and self.o_tok[toks[-1]] not in ")]":
                toks.pop()
            # "(p. 2) Association of ..." -> drop the leftover of a bracket
            closers = [x for x, i in enumerate(toks) if self.o_tok[i] in ")]"]
            if closers and not any(self.o_tok[i] in "([" for i in toks[:closers[-1]]):
                toks = toks[closers[-1] + 1:]
                while toks and not self.o_tok[toks[0]][0].isalnum():
                    toks.pop(0)
            text = "".join(self.o_tok[i] for i in toks)
            piece_style = "bib_publisher" if org_key and _org_key(text) == org_key else style
            if (toks and all(o_styles[i] is None for i in toks)
                    and re.search(r"[A-Za-z]", text)
                    and not re.match(r"(?i)(retrieved|available|accessed|in\b|original|published|reprinted|cited|\(|\[)", text)
                    and not re.search(r"\b(1[5-9]|20)\d{2}\b|https?://|www\.", text)
                    and len(text.split()) <= 12):
                for i in toks:
                    o_styles[i] = piece_style
                return
            k = q + 1

    def _tag_authors(self, o_styles) -> str:
        """Tag surnames / given names of the author group straight from the
        original text. Only when every name in the group is recognised;
        otherwise the proposal's tags stay. Returns the organization name
        when the author is an organization, else ''."""
        m = re.search(r"\(\s*(?:\d{4}|n\.\s?d\.)", self.raw)
        if not m or m.start() > 1200:
            return ""
        region = self.raw[:m.start()]
        pieces: List[Tuple[int, int]] = []
        last = 0
        for sep in re.finditer(r"\s*(?:,|&|\.\.\.|…|\band\b)\s*", region):
            if sep.start() > last:
                pieces.append((last, sep.start()))
            last = sep.end()
        if last < len(region):
            pieces.append((last, len(region)))
        spans = []
        for a, b in pieces:
            t = region[a:b]
            a += len(t) - len(t.lstrip())
            t = t.strip()
            b = a + len(t)
            if t:
                spans.append((a, b, t))
        if not spans:
            return ""
        out: List[Tuple[int, int, str]] = []
        i = 0
        ok = True
        if len(spans) > 1:   # final "Sylvia." -> "Sylvia" (initials keep their period)
            a, b, t = spans[-1]
            if not _initials(t) and t.endswith("."):
                t = t.rstrip(". ")
                spans[-1] = (a, a + len(t), t)
        while i < len(spans):
            a, b, t = spans[i]
            if re.fullmatch(r"et\s+al\.?", t):
                i += 1
                continue
            if _surnameish(t) and i + 1 < len(spans) and _initials(spans[i + 1][2]):
                a2, b2, t2 = spans[i + 1]
                out += [(a, b, "bib_surname"), (a2, b2, "bib_fname")]
                i += 2
                continue
            d = _direct_name(t)
            if d is not None:
                out += [(a, a + d[0], "bib_fname"), (a + d[1], b, "bib_surname")]
                i += 1
                continue
            ok = False
            break
        if not ok:
            if len(spans) == 1:                     # organization author
                a, b, t = spans[0]
                t2 = t.rstrip(". ")
                rng = self._span_tokens(a, a + len(t2))
                if rng and all(o_styles[k] in (None, "bib_organization", "bib_surname")
                               for k in range(rng[0], rng[1] + 1)):
                    # several words, no initials anywhere -> organization
                    # ("Gates Foundation", "Health Canada" tagged as a surname)
                    if len(t2.split()) >= 2 or all(o_styles[k] is None for k in range(rng[0], rng[1] + 1)):
                        for k in range(rng[0], rng[1] + 1):
                            o_styles[k] = "bib_organization"
                return t2
            return ""
        plan = []
        for a, b, st in out:
            t = self.raw[a:b]
            if st == "bib_fname":
                t = t.rstrip()
            else:
                t = t.rstrip(". ") if not re.search(r"\b(?:Jr|Sr)\.$", t) else t
            rng = self._span_tokens(a, a + len(t))
            if not rng:
                return ""
            plan.append((rng, st))
        lo = plan[0][0][0]
        hi = plan[-1][0][1]
        # punctuation after the last name up to "(year" keeps no name colour
        k = hi + 1
        while k < len(self.o_tok) and self.o_pos[k] < m.start():
            if o_styles[k] in _NAME_STYLES and not self.o_tok[k][0].isalnum():
                o_styles[k] = None
            k += 1
        if any(o_styles[k] not in (None, "bib_surname", "bib_fname", "bib_organization")
               for k in range(lo, hi + 1)):
            return ""
        for k in range(lo, hi + 1):
            o_styles[k] = None
        for (ta, tb), st in plan:
            for k in range(ta, tb + 1):
                o_styles[k] = st
        return ""

    def _fill_gaps(self, o_styles):
        n = len(o_styles)
        i = 0
        while i < n:
            if o_styles[i] is None:
                j = i
                while j < n and o_styles[j] is None:
                    j += 1
                left = o_styles[i - 1] if i > 0 else None
                right = o_styles[j] if j < n else None
                gap = "".join(self.o_tok[i:j])
                name_sep = left in _NAME_STYLES and re.search(r"[,&]|\band\b", gap)
                if left and left == right and not name_sep and not re.search(r"[.?!]\s", gap) and len(gap) < 120:
                    for k in range(i, j):
                        o_styles[k] = left
                i = j
            else:
                i += 1
        # whitespace at the edge of a styled span stays unstyled
        for k in range(n):
            if self.o_tok[k].isspace():
                left = o_styles[k - 1] if k > 0 else None
                right = o_styles[k + 1] if k + 1 < n else None
                if left != right:
                    o_styles[k] = None

    def _doi_insert_ok(self, ins: str, at: int) -> bool:
        if self.tier != "A" or not self.verified_doi:
            return False
        if at != len(self.o_tok) and "".join(self.o_tok[at:]).strip(" .") != "":
            return False  # only at the end of the reference
        m = re.fullmatch(r"\.?\s*(https://doi\.org/(\S+?))\.?\s*", ins)
        return bool(m) and m.group(2).lower() == self.verified_doi.lower()


def _merge(chunks: List[Chunk]) -> List[Chunk]:
    out: List[Chunk] = []
    for c in chunks:
        if (out and out[-1].kind == c.kind and out[-1].style == c.style
                and c.kind != "ins" and out[-1].src + len(out[-1].text) == c.src):
            out[-1] = Chunk(out[-1].text + c.text, c.style, c.kind, out[-1].src)
        else:
            out.append(c)
    return out


def plan_value_add(raw_text: str, segments, meta: Dict, ref_type: str,
                   vocab: Set[str], verified_doi: Optional[str] = None,
                   ai_ok: bool = True, color_only: bool = False,
                   db_match: Optional[Dict] = None) -> ValueAddResult:
    """db_match: result of verify_db_match(). For a Tier A journal with an
    exact PubMed/CrossRef match, the DOI and issue number are added or
    corrected from the database."""
    if color_only:
        tier, reason = "B", "Step 4 colour only (no text edits)"
    else:
        tier, reason = classify_tier(raw_text, meta or {}, ref_type, ai_ok=ai_ok)
    _kind_ok = {"journal": "journal", "book": "book", "edited_book": "book", "book_chapter": "chapter"}
    use_db = bool(db_match and db_match.get("verified") and tier == "A"
                  and _kind_ok.get((ref_type or "").lower()) == db_match.get("kind"))
    planner = _Planner(raw_text, segments or [], tier, vocab,
                       None if (use_db or tier != "A") else verified_doi, ref_type=ref_type)
    chunks = planner.plan()
    accepted = list(planner.accepted)
    if use_db:
        edits = _forced_db_edits(raw_text, db_match)
        # safety: nothing may be inserted inside an address (only a DOI fix)
        addr = [(a.start(), a.end()) for a in re.finditer(r"(?:https?://|www\.|doi:\s*|\b10\.\d{4,9}/)\S+", raw_text, re.I)]
        edits = [e for e in edits if e[4].startswith("DOI corrected")
                 or not any(a < e[0] < b or (e[0] == e[1] and a < e[0] < b) for a, b in addr)]
        if edits:
            chunks = _merge(_apply_forced(chunks, edits))
            accepted += [e[4] for e in edits]
    res = ValueAddResult(tier=tier, tier_reason=reason, chunks=chunks,
                         accepted=accepted, rejected=planner.rejected)
    if planner.unsure_case:
        uniq = list(dict.fromkeys(planner.unsure_case))
        res.comments.append(
            "Title is in Title Case — not changed to sentence case because these words could not be "
            "confirmed as common words or proper nouns: " + ", ".join(uniq[:12]))
    return res


# ─────────────────────────────────────────────────────────────────────────────
# Fallback tagging when there is no AI result
# ─────────────────────────────────────────────────────────────────────────────

_FALLBACK_RE = re.compile(
    r"^(?P<auth>.+?)\s*\((?P<date>(?:\d{4}[a-z]?|n\.d\.)[^)]*)\)\.?\s*(?P<rest>.*)$", re.S)


def fallback_segments(raw_text: str, italic_words: frozenset = frozenset()) -> List[Tuple[str, Optional[str]]]:
    """Simple local APA tagger used when the AI call failed (tagging only)."""
    m = _FALLBACK_RE.match(raw_text)
    if not m:
        return []
    segs: List[Tuple[str, Optional[str]]] = []
    auth = raw_text[:m.end("auth")]
    people = list(re.finditer(r"([^\s,&][^,&]*?),\s*((?:[A-Z][a-z]?\.(?:\s|-)?)+)", auth))
    if people:
        last = 0
        for pm in people:
            segs.append((auth[last:pm.start(1)], None))
            segs.append((pm.group(1), "bib_surname"))
            segs.append((auth[pm.end(1):pm.start(2)], None))
            segs.append((pm.group(2).rstrip(), "bib_fname"))
            last = pm.start(2) + len(pm.group(2).rstrip())
        segs.append((auth[last:], None))
    else:
        core = auth.rstrip(". ")
        segs.append((core, "bib_organization"))
        segs.append((auth[len(core):], None))
    segs.append((raw_text[m.end("auth"):m.start("date")], None))
    segs.append((m.group("date"), "bib_year"))
    rest_start = m.start("rest")
    segs.append((raw_text[m.end("date"):rest_start], None))
    rest = m.group("rest")
    url_m = re.search(r"(https?://\S+|doi:\s*\S+)\s*$", rest)
    body = rest[:url_m.start()] if url_m else rest
    tm = re.search(r"(?<=[.?!])\s+(?=[A-Z0-9“\"‘'])", body)
    def _tag(text, style):
        core = text.strip()
        core = core[:-1] if core.endswith(".") else core
        a = text.find(core) if core else len(text)
        segs.append((text[:a], None))
        segs.append((core, style))
        segs.append((text[a + len(core):], None))

    if tm:
        _tag(body[:tm.start()], "bib_title")
        _tag(body[tm.start():], "bib_publisher")
    else:
        _tag(body, "bib_title")
    if url_m:
        url = url_m.group(1)
        segs.append((url, "bib_doi" if "doi" in url.lower() else "bib_url"))
        segs.append((rest[url_m.end(1):], None))
    return [(t, s) for t, s in segs if t]


# ─────────────────────────────────────────────────────────────────────────────
# Writing: colour over the ORIGINAL runs, tracked changes for accepted fixes
# ─────────────────────────────────────────────────────────────────────────────

_SKIP_IF_PRESENT = (
    "w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:fldSimple", "w:sdt", "w:smartTag",
    "w:customXml", "w:fldChar", "w:instrText", "w:drawing", "w:pict", "w:object",
    "w:footnoteReference", "w:endnoteReference", "w:sym", "w:softHyphen",
)
_RUN_TEXT_TAGS = {qn("w:t"): None, qn("w:tab"): "w:tab", qn("w:br"): "w:br",
                  qn("w:cr"): "w:cr", qn("w:noBreakHyphen"): "w:noBreakHyphen",
                  qn("w:ptab"): "w:ptab"}
_RUN_IGNORABLE = {qn("w:rPr"), qn("w:lastRenderedPageBreak")}


class _Unsafe(Exception):
    pass


def _char_sources(para):
    """Per character of para.text: (rPr element, hyperlink element, special element).

    `special` is the run child that produced the character when it is not plain
    text (tab, break, non-breaking hyphen) so it can be written back exactly.
    Runs that only hold a comment reference are returned separately.
    Raises _Unsafe for run content that cannot be rebuilt."""
    from docx.text.run import Run
    from docx.text.hyperlink import Hyperlink
    chars: List[Tuple[Optional[object], Optional[object], Optional[object]]] = []
    text = ""
    comment_runs = []
    anchors: List[Tuple[int, object, object]] = []   # (position, run rPr, element) e.g. page break
    for item in para.iter_inner_content():
        if isinstance(item, Run):
            runs, hl = [item], None
        elif isinstance(item, Hyperlink):
            runs, hl = item.runs, item._hyperlink
        else:
            continue
        for r in runs:
            kids = [e for e in r._r if e.tag not in _RUN_IGNORABLE]
            if any(e.tag == qn("w:commentReference") for e in kids):
                if len(kids) != 1:
                    raise _Unsafe("comment reference mixed with text")
                comment_runs.append(copy.deepcopy(r._r))
                continue
            rpr = r._r.rPr
            for e in kids:
                if e.tag not in _RUN_TEXT_TAGS:
                    raise _Unsafe(e.tag)
                s = str(e)
                if e.tag != qn("w:t") and len(s) == 0:
                    anchors.append((len(text), rpr, e))      # page/column break: no text
                    continue
                if e.tag != qn("w:t") and len(s) != 1:
                    raise _Unsafe(f"{e.tag} with text {s!r}")
                special = None if e.tag == qn("w:t") else e
                chars.extend([(rpr, hl, special)] * len(s))
                text += s
    for pos, _, _ in anchors:
        if pos not in (0, len(text)):
            raise _Unsafe("page/column break inside the reference text")
    return text, chars, comment_runs, anchors


def _new_rpr(rpr_src, style_id: Optional[str], keep_style: bool):
    rpr = copy.deepcopy(rpr_src) if rpr_src is not None else None
    if keep_style:
        return rpr
    if rpr is not None:
        old = rpr.find(qn("w:rStyle"))
        if old is not None and (style_id or (old.get(qn("w:val")) or "").lower().startswith("bib")):
            rpr.remove(old)
    if style_id:
        if rpr is None:
            rpr = OxmlElement("w:rPr")
        rs = OxmlElement("w:rStyle")
        rs.set(qn("w:val"), style_id)
        rpr.insert(0, rs)
    return rpr


def _make_run(text: str, rpr, deleted: bool, specials: Optional[List[object]] = None):
    """Build a w:r. `specials[k]` (if not None) is written instead of text[k]."""
    r = OxmlElement("w:r")
    if rpr is not None and len(rpr):
        r.append(rpr)
    buf = ""

    def flush():
        nonlocal buf
        if buf:
            t = OxmlElement("w:delText" if deleted else "w:t")
            t.text = buf
            t.set(qn("xml:space"), "preserve")
            r.append(t)
            buf = ""

    for k, ch in enumerate(text):
        sp = specials[k] if specials else None
        if sp is not None:
            flush()
            if k == 0 or specials[k - 1] is not sp:   # one element may give 1 char
                r.append(copy.deepcopy(sp))
        elif ch == "\t":
            flush(); r.append(OxmlElement("w:tab"))
        elif ch == "\n":
            flush(); r.append(OxmlElement("w:br"))
        else:
            buf += ch
    flush()
    return r


def write_value_add(para, doc, raw_text: str, chunks: List[Chunk]) -> Tuple[bool, str]:
    """Rewrite the paragraph: original text and formatting kept, character
    styles added, accepted fixes as tracked changes.

    Returns (done, reason). When it cannot be done safely the paragraph is left
    untouched and done is False."""
    p = para._p
    for tag in _SKIP_IF_PRESENT:
        if p.find(".//" + qn(tag)) is not None:
            return False, f"paragraph contains {tag}"
    try:
        full, sources, comment_runs, anchors = _char_sources(para)
    except _Unsafe as exc:
        return False, f"paragraph contains {exc}"
    base = full.find(raw_text)
    if base < 0 or len(sources) != len(full):
        return False, "paragraph text could not be aligned"

    from datetime import datetime, timezone
    import random
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    style_ids: Dict[str, str] = {}

    def sid(style: Optional[str]) -> Optional[str]:
        if not style:
            return None
        if style not in style_ids:
            try:
                from ReferenceConversion import _ensure_style
                st = _ensure_style(doc, doc.styles, style)
                style_ids[style] = getattr(st, "style_id", None) or style
            except Exception:
                style_ids[style] = style
        return style_ids[style]

    def tracked(kind: str, run):
        w = OxmlElement("w:" + kind)
        w.set(qn("w:id"), str(random.randint(1, 2_000_000_000)))
        w.set(qn("w:author"), AUTHOR_NAME)
        w.set(qn("w:date"), now)
        w.append(run)
        return w

    # pieces: (text, style, kind, start index in `full`)
    pieces: List[Tuple[str, Optional[str], str, int]] = []
    if base > 0:
        pieces.append((full[:base], None, "raw", 0))
    for c in chunks:
        pieces.append((c.text, c.style, c.kind, base + c.src))
    tail = base + len(raw_text)
    if tail < len(full):
        pieces.append((full[tail:], None, "raw", tail))

    # sanity: kept/deleted text must equal the original exactly
    rebuilt = "".join(t for t, _, k, _ in pieces if k != "ins")
    if rebuilt != full:
        return False, "internal check failed (kept text differs from original)"

    out = []
    for text, style, kind, src in pieces:
        if kind == "ins":
            rpr_src = sources[src][0] if 0 <= src < len(sources) else None
            out.append((None, tracked("ins", _make_run(text, _new_rpr(rpr_src, sid(style), False), False))))
            continue
        k = 0
        while k < len(text):
            rpr_src, hl, _ = sources[src + k]
            e = k + 1
            while e < len(text) and sources[src + e][0] is rpr_src and sources[src + e][1] is hl:
                e += 1
            specials = [sources[src + x][2] for x in range(k, e)]
            rpr = _new_rpr(rpr_src, sid(style), keep_style=(kind == "raw"))
            run = _make_run(full[src + k:src + e], rpr, kind == "del", specials)
            if kind == "del":
                out.append((None, tracked("del", run)))
            else:
                out.append((hl, run))
            k = e

    # replace old content (runs, hyperlinks, proofing marks); keep pPr,
    # bookmarks and comment ranges
    for child in list(p):
        if child.tag in (qn("w:r"), qn("w:hyperlink"), qn("w:proofErr")):
            p.remove(child)
    cur_src, cur_new = None, None
    for hl, el in out:
        if hl is None:
            cur_src = cur_new = None
            p.append(el)
            continue
        if cur_src is not hl:
            cur_new = OxmlElement("w:hyperlink")
            for a, v in hl.attrib.items():
                cur_new.set(a, v)
            p.append(cur_new)
            cur_src = hl
        cur_new.append(el)
    def anchor_run(rpr, el):
        r = OxmlElement("w:r")
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        r.append(copy.deepcopy(el))
        return r

    first_content = next((c for c in p if c.tag in (qn("w:r"), qn("w:hyperlink"), qn("w:ins"), qn("w:del"))), None)
    for pos, rpr, el in anchors:
        if pos == 0 and len(full) > 0 and first_content is not None:
            first_content.addprevious(anchor_run(rpr, el))
        else:
            p.append(anchor_run(rpr, el))
    for cr in comment_runs:
        p.append(cr)
    return True, "ok"


# ─────────────────────────────────────────────────────────────────────────────
# List-level checks (flag only — never changed by the tool)
# ─────────────────────────────────────────────────────────────────────────────

def _author_part(text: str) -> str:
    m = re.match(r"^(.*?)\s*\((?:\d{4}|n\.d\.)", text)
    return (m.group(1) if m else text[:40]).strip()


def _sort_key(text: str) -> str:
    a = _fold(_author_part(text))
    a = re.sub(r"^(the|a|an)\s+", "", a)   # APA ignores a leading article
    return re.sub(r"\s+", " ", a)


def list_level_comments(ref_texts: List[str]) -> Dict[int, List[str]]:
    """Year-suffix and alphabetical-order checks. Returns {index: [comments]}."""
    out: Dict[int, List[str]] = {}
    groups: Dict[Tuple[str, str], List[int]] = {}
    for i, t in enumerate(ref_texts):
        m = re.search(r"\((\d{4})([a-z])?[,)]", t)
        if m:
            groups.setdefault((_fold(_author_part(t)), m.group(1)), []).append(i)
    for i, t in enumerate(ref_texts):
        m = re.search(r"\((\d{4})([a-z])[,)]", t)
        if not m:
            continue
        same = groups.get((_fold(_author_part(t)), m.group(1)), [])
        if len(same) < 2:
            out.setdefault(i, []).append(
                f"Year suffix '{m.group(1)}{m.group(2)}': no other {m.group(1)} entry has exactly the "
                f"same authors. APA uses a/b only for identical author lists — check whether the "
                f"suffix should be removed (the in-text citations would need the same change).")
    # Alphabetical order: keep the longest run of entries that is already in
    # order and flag only the others (one misplaced entry = one comment).
    keys = [_sort_key(t) for t in ref_texts]
    in_order = _longest_sorted_run(keys)
    kept = sorted(in_order)
    import bisect
    for i, k in enumerate(keys):
        if i in in_order:
            continue
        kept_keys = [keys[j] for j in kept]
        pos = bisect.bisect_right(kept_keys, k)
        if pos > 0:
            where = f"should come after “{_author_part(ref_texts[kept[pos - 1]])[:60]}”"
        else:
            where = f"should come before “{_author_part(ref_texts[kept[0]])[:60]}”"
        out.setdefault(i, []).append(f"Alphabetical order: this entry {where}.")
    return out


def _longest_sorted_run(keys: List[str]) -> Set[int]:
    """Indices of the longest non-decreasing subsequence of keys."""
    import bisect
    tails, tails_idx, prev = [], [], [-1] * len(keys)
    for i, k in enumerate(keys):
        pos = bisect.bisect_right(tails, k)
        if pos == len(tails):
            tails.append(k); tails_idx.append(i)
        else:
            tails[pos] = k; tails_idx[pos] = i
        prev[i] = tails_idx[pos - 1] if pos > 0 else -1
    res, i = set(), (tails_idx[-1] if tails_idx else -1)
    while i >= 0:
        res.add(i); i = prev[i]
    return res
