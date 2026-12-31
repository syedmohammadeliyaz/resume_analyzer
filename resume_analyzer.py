#!/usr/bin/env python3
"""Resume ATS Analyzer - all-in-one resume scoring, ATS simulation and AI panel.

What it does
------------
1.  Select a resume (PDF / DOCX / TXT) via file picker or path prompt.
2.  Local ATS simulation - the checks the free "resume scanner" sites run:
      parseability, sections, contact info, tables/images/text boxes,
      multi-column layout, fonts, bullets, dates, page/word counts.
3.  Layout & alignment analysis (PDF word coordinates / DOCX paragraph
      properties): inconsistent bullet indents, irregular line spacing,
      narrow margins, multi-column detection, mixed paragraph alignment.
4.  Content hygiene - first-person pronouns, cliches, weak bullet openers,
      unquantified achievements, mixed date formats.
5.  Keyword tally - match the resume against job descriptions: paste JDs
      and/or load jobs_*.json exports produced by the job aggregator.
      Document-frequency-weighted coverage score + matched/missing tables.
6.  AI panel - any combination of Claude, OpenAI, Gemini and Ollama (local),
      each with live model selection. Every model scores the resume
      independently (strict ATS + recruiter persona); results are aggregated.
7.  Ultimate score + consolidated insights, improvements, bullet rewrites.
8.  Writes a Markdown report + full JSON to ./resume_analysis/.

Dependencies
------------
    pip install requests pdfplumber python-docx

    Claude / OpenAI / Gemini need an API key (entered at runtime, visible).
    Ollama needs a local server (https://ollama.com), default port 11434.

Run
---
    python resume_analyzer.py
"""

from __future__ import annotations

import json
import os
import re
import sys
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

try:
    import requests
except ImportError:
    print("The 'requests' package is required:  pip install requests")
    raise SystemExit(1)

if os.name == "nt":
    os.system("")  # enable ANSI escape processing in legacy Windows consoles


# =============================================================================
# Terminal helpers
# =============================================================================

RESET = "\033[0m"
BOLD = "\033[1m"
DIM = "\033[2m"
CYAN = "\033[36m"
GREEN = "\033[32m"
YELLOW = "\033[33m"
RED = "\033[31m"
BLUE = "\033[34m"
MAGENTA = "\033[35m"


def _tty() -> bool:
    return sys.stdout.isatty()


def color(text: str, code: str) -> str:
    return f"{code}{text}{RESET}" if _tty() else text


def ask(prompt: str, default: str = "") -> str:
    suffix = f" [{default}]" if default else ""
    answer = input(f"{prompt}{suffix}: ").strip()
    return answer or default


def ask_yes_no(prompt: str, default: bool = True) -> bool:
    d = "Y/n" if default else "y/N"
    answer = input(f"{prompt} [{d}]: ").strip().lower()
    if not answer:
        return default
    return answer in {"y", "yes"}


def ask_int(prompt: str, default: int, minimum: int = 1, maximum: int = 50) -> int:
    raw = input(f"{prompt} [{default}]: ").strip()
    if not raw:
        return default
    try:
        value = int(raw)
    except ValueError:
        return default
    return max(minimum, min(maximum, value))


def ask_block(prompt: str) -> str:
    print(f"{prompt} (finish with a line containing only END):")
    lines: list[str] = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip() == "END":
            break
        lines.append(line)
    return "\n".join(lines).strip()


class AnalyzerError(Exception):
    """Friendly, user-facing error."""


# =============================================================================
# Constants - checks, lexicon, regexes
# =============================================================================

BULLET_CHARS = "\u2022\u25cf\u25aa\u25e6\u2023\u00b7\u2219\u25cb\u25a0\u2756\u27a2\u00bb-\u2013\u2014*>"

SECTION_PATTERNS = {
    "summary": r"^(professional\s+|career\s+|executive\s+)?(summary|objective|profile|about(\s+me)?)\b",
    "experience": r"^(work\s+|professional\s+|employment\s+|relevant\s+)?(experience|history)\b",
    "education": r"^educat(ion|ional)\b|^academic",
    "skills": r"^(technical\s+|core\s+|key\s+|it\s+)?(skills?|competenc(y|ies)|expertise|proficienc)",
    "projects": r"^(personal\s+|key\s+|academic\s+|notable\s+)?projects?\b",
    "certifications": r"^(certification|certificate|license|training|course)s?\b",
}

CLICHES = [
    "team player", "hard-working", "hardworking", "go-getter", "self-starter",
    "results-driven", "results oriented", "detail-oriented", "detail oriented",
    "think outside the box", "synergy", "dynamic professional", "passionate",
    "proactive", "fast learner", "quick learner", "proven track record",
    "excellent communication skills", "go-to person",
]

WEAK_STARTS = [
    "responsible for", "worked on", "helped", "assisted with", "involved in",
    "tasked with", "duties included", "participated in", "was part of",
]

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
PHONE_CAND_RE = re.compile(r"(?<!\d)(\+?\d[\d\s().\-]{7,}\d)(?!\d)")
DATE_MONTH_RE = re.compile(
    r"\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s+\d{4}\b", re.I)
DATE_NUM_RE = re.compile(r"\b(0?[1-9]|1[0-2])[/-]\d{4}\b")
EMOJI_RE = re.compile(
    "[\U0001F300-\U0001FAFF\U00002600-\U000027BF\U0001F000-\U0001F02F\u2b00-\u2bff]")

STOPWORDS = set("""a an the and or but if then else for of on in to from by with
without as at is are was were be been being this that these those it its their
his her your our you we they i me my he she them us about into over under
between within across per via more most other such not no can could should
would may might will shall do does did done have has had having than which who
whom whose what when where why how all any both each few many some own same so
too very just don now up down out off again further once here there when an
also like get got make made take need needs""".split())

GENERIC_TERMS = set("""experience experiences team teams work working skills
skill ability abilities knowledge strong good excellent including include
required requirement requirements preferred responsibilities responsible role
roles candidate candidates years year plus etc job jobs description company
opportunity opportunities understanding environment tools tool new high level
support across based using within related relevant various well time day week
month ensure ensuring help helping must looking join apply position growth
career benefits salary location degree bachelor bachelors master masters
equivalent minimum maximum least able provide providing develop developing
development build building maintain maintaining manage managing management
perform performing verbal interpersonal communication communications written
solutions solution services service client clients customer customers business
technology technologies technical engineer engineering candidate ideal hands
hands-on familiarity exposure proficiency""".split())

TECH_LEXICON = (
    # security disciplines
    "penetration testing", "vulnerability assessment", "vulnerability management",
    "red team", "red teaming", "blue team", "purple team", "offensive security",
    "application security", "web application security", "api security",
    "mobile application security", "network security", "cloud security",
    "container security", "wireless security", "iot security", "ot security",
    "security architecture", "security operations", "threat hunting",
    "threat intelligence", "threat modeling", "incident response",
    "digital forensics", "malware analysis", "reverse engineering",
    "exploit development", "social engineering", "phishing simulation",
    "security awareness", "risk assessment", "risk management", "devsecops",
    "secure code review", "source code review", "bug bounty", "ctf",
    "configuration review", "hardening", "attack surface",
    # tools
    "burp suite", "metasploit", "nmap", "nessus", "qualys", "openvas",
    "wireshark", "kali linux", "cobalt strike", "bloodhound", "mimikatz",
    "sqlmap", "nikto", "acunetix", "checkmarx", "fortify", "sonarqube",
    "splunk", "qradar", "sentinel", "crowdstrike", "carbon black", "mobsf",
    "frida", "ghidra", "ida pro", "postman", "nuclei", "ffuf", "hashcat",
    "john the ripper", "responder", "impacket", "empire", "shodan",
    # frameworks / standards
    "owasp", "owasp top 10", "mitre att&ck", "nist", "iso 27001", "pci dss",
    "hipaa", "gdpr", "soc 2", "cis benchmarks", "osstmm", "ptes", "cvss",
    "cve", "cwe", "sans top 25", "zero trust",
    # certifications
    "oscp", "oswe", "osep", "oswa", "ceh", "cissp", "crtp", "crte", "cpent",
    "ewptx", "ejpt", "comptia security+", "comptia pentest+", "gpen", "gwapt",
    "cisa", "cism", "ccna", "crest",
    # attacks / vulns / AD
    "sql injection", "cross-site scripting", "xss", "csrf", "ssrf", "xxe",
    "rce", "privilege escalation", "buffer overflow", "deserialization",
    "idor", "broken access control", "command injection", "path traversal",
    "race condition", "active directory", "kerberos", "kerberoasting", "ldap",
    "lateral movement", "persistence", "c2", "adversary emulation",
    # tech stack
    "python", "bash", "powershell", "golang", "java", "javascript",
    "typescript", "c++", "c#", "ruby", "php", "perl", "sql", "rust",
    "node.js", "react", "django", "flask", "rest api", "graphql", "grpc",
    "linux", "windows", "windows server", "macos", "android", "ios",
    "aws", "azure", "gcp", "google cloud", "kubernetes", "docker",
    "terraform", "ansible", "jenkins", "ci/cd", "git", "github actions",
    "gitlab", "vmware", "virtualization", "firewall", "ids", "ips", "waf",
    "vpn", "dns", "tcp/ip", "http", "tls", "ssl", "oauth", "saml", "jwt",
    "siem", "soar", "edr", "xdr", "dlp", "iam", "mfa", "encryption",
    "cryptography", "pki", "scada", "api testing", "selenium", "burp",
    # general professional
    "project management", "stakeholder management", "client communication",
    "report writing", "technical documentation", "team leadership",
    "mentoring", "agile", "scrum", "kanban", "jira", "confluence",
    "presentation", "training", "cross-functional", "pre-sales",
)

_KW_PATTERNS: dict[str, re.Pattern] = {}


def kw_pattern(kw: str) -> re.Pattern:
    pat = _KW_PATTERNS.get(kw)
    if pat is None:
        escaped = re.escape(kw).replace(r"\ ", r"[\s/\-]+")
        pat = re.compile(r"(?<![A-Za-z0-9])" + escaped + r"(?![A-Za-z0-9])", re.I)
        _KW_PATTERNS[kw] = pat
    return pat


TOKEN_RE = re.compile(r"[a-zA-Z][a-zA-Z0-9+#./&'\-]*")


def tokenize(text: str) -> list[str]:
    out = []
    for tok in TOKEN_RE.findall(text.lower()):
        tok = tok.strip(".-'/&")
        if len(tok) >= 2:
            out.append(tok)
    return out


def find_phone(text: str) -> str | None:
    for match in PHONE_CAND_RE.finditer(text):
        digits = re.sub(r"\D", "", match.group(1))
        if 10 <= len(digits) <= 14:
            return match.group(1).strip()
    return None


# =============================================================================
# Resume parsing (PDF / DOCX / TXT)
# =============================================================================

def words_to_lines(words: list[dict]) -> list[dict]:
    """Group pdfplumber words into visual lines (by vertical position)."""
    buckets: dict[int, list[dict]] = {}
    for w in words:
        try:
            key = int(round(float(w["top"]) / 3.0))
        except (KeyError, TypeError, ValueError):
            continue
        buckets.setdefault(key, []).append(w)
    lines: list[dict] = []
    for key in sorted(buckets):
        ws = sorted(buckets[key], key=lambda w: w["x0"])
        lines.append({
            "top": min(float(w["top"]) for w in ws),
            "x0": float(ws[0]["x0"]),
            "x1": max(float(w["x1"]) for w in ws),
            "text": " ".join(str(w.get("text", "")) for w in ws),
        })
    return lines


def parse_pdf(path: Path) -> dict:
    try:
        import pdfplumber
    except ImportError:
        raise AnalyzerError("pdfplumber is required for PDF resumes:  pip install pdfplumber")
    try:
        pdf = pdfplumber.open(str(path))
    except Exception as exc:  # noqa: BLE001
        raise AnalyzerError(f"Could not open PDF: {exc}")

    pages: list[dict] = []
    fonts: set[str] = set()
    tables = 0
    images = 0
    texts: list[str] = []
    with pdf:
        for page in pdf.pages:
            try:
                words = page.extract_words(extra_attrs=["fontname", "size"]) or []
            except Exception:  # noqa: BLE001
                words = []
            try:
                texts.append(page.extract_text() or "")
            except Exception:  # noqa: BLE001
                texts.append("")
            for ch in (page.chars or [])[:3000]:
                fn = (ch.get("fontname") or "").split("+")[-1]
                if fn:
                    fonts.add(fn)
            try:
                tables += len(page.find_tables())
            except Exception:  # noqa: BLE001
                pass
            images += len(page.images or [])
            pages.append({
                "width": float(page.width),
                "height": float(page.height),
                "lines": words_to_lines(words),
            })

    return {
        "kind": "pdf",
        "text": "\n".join(texts),
        "pages": pages,
        "page_count": len(pages),
        "page_estimated": False,
        "fonts": fonts,
        "tables": tables,
        "images": images,
        "textboxes": None,        # not detectable in PDF
        "multi_column": None,     # computed from layout
        "header_contact": None,   # not detectable in PDF
        "alignment_mix": None,
        "docx_indents": None,
        "header_text": "",
    }


def parse_docx(path: Path) -> dict:
    try:
        from docx import Document
        from docx.oxml.ns import qn
    except ImportError:
        raise AnalyzerError("python-docx is required for DOCX resumes:  pip install python-docx")
    try:
        doc = Document(str(path))
    except Exception as exc:  # noqa: BLE001
        raise AnalyzerError(f"Could not open DOCX: {exc}")

    para_texts = [p.text for p in doc.paragraphs]
    cell_texts: list[str] = []
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                if cell.text.strip():
                    cell_texts.append(cell.text)
    text = "\n".join(para_texts + cell_texts)

    body = doc.element.body
    textboxes = len(body.findall(".//" + qn("w:txbxContent")))
    drawings = len(body.findall(".//" + qn("w:drawing")))

    fonts: set[str] = set()
    runs_seen = 0
    for p in doc.paragraphs:
        for r in p.runs:
            runs_seen += 1
            if r.font.name:
                fonts.add(r.font.name)
            if runs_seen > 2500:
                break
        if runs_seen > 2500:
            break
    try:
        base = doc.styles["Normal"].font.name
        if base:
            fonts.add(base)
    except Exception:  # noqa: BLE001
        pass

    cols = 1
    header_bits: list[str] = []
    footer_bits: list[str] = []
    for s in doc.sections:
        try:
            c = s._sectPr.find(qn("w:cols"))
            if c is not None:
                cols = max(cols, int(c.get(qn("w:num")) or 1))
        except Exception:  # noqa: BLE001
            pass
        try:
            header_bits += [p.text for p in s.header.paragraphs]
        except Exception:  # noqa: BLE001
            pass
        try:
            footer_bits += [p.text for p in s.footer.paragraphs]
        except Exception:  # noqa: BLE001
            pass
    hdr = " ".join(header_bits + footer_bits).strip()

    aligns: Counter = Counter()
    indents: Counter = Counter()
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        a = p.alignment
        name = str(a).split(" ")[0] if a is not None else "LEFT"
        aligns[name.replace("WD_PARAGRAPH_ALIGNMENT.", "").replace("(", "")] += 1
        style = (p.style.name or "") if p.style is not None else ""
        if t[:1] in BULLET_CHARS or "list" in style.lower():
            li = p.paragraph_format.left_indent
            try:
                pts = int(round(li.pt / 6.0) * 6) if li is not None else 0
            except Exception:  # noqa: BLE001
                pts = 0
            indents[pts] += 1

    wc = len(re.findall(r"[A-Za-z0-9]+", text))
    est_pages = max(1, int(round(wc / 450.0)) or 1)

    return {
        "kind": "docx",
        "text": text,
        "pages": [],
        "page_count": est_pages,
        "page_estimated": True,
        "fonts": fonts,
        "tables": len(doc.tables),
        "images": drawings,
        "textboxes": textboxes,
        "multi_column": cols > 1,
        "header_contact": bool(EMAIL_RE.search(hdr) or find_phone(hdr)),
        "alignment_mix": aligns,
        "docx_indents": indents,
        "header_text": hdr,
    }


def parse_txt(path: Path) -> dict:
    try:
        text = path.read_text(encoding="utf-8", errors="replace")
    except Exception as exc:  # noqa: BLE001
        raise AnalyzerError(f"Could not read file: {exc}")
    wc = len(re.findall(r"[A-Za-z0-9]+", text))
    return {
        "kind": "txt",
        "text": text,
        "pages": [],
        "page_count": max(1, int(round(wc / 450.0)) or 1),
        "page_estimated": True,
        "fonts": set(),
        "tables": 0,
        "images": 0,
        "textboxes": None,
        "multi_column": None,
        "header_contact": None,
        "alignment_mix": None,
        "docx_indents": None,
        "header_text": "",
    }


def parse_resume(path: Path) -> dict:
    ext = path.suffix.lower()
    if ext == ".pdf":
        parsed = parse_pdf(path)
    elif ext == ".docx":
        parsed = parse_docx(path)
    elif ext in {".txt", ".md"}:
        parsed = parse_txt(path)
    else:
        raise AnalyzerError(f"Unsupported file type: {ext} (use PDF, DOCX or TXT)")
    parsed["path"] = path
    parsed["ext"] = ext
    parsed["size"] = path.stat().st_size
    parsed["lines"] = [ln.rstrip() for ln in parsed["text"].splitlines()]
    parsed["word_count"] = len(re.findall(r"[A-Za-z0-9]+", parsed["text"]))
    return parsed


# =============================================================================
# Keyword engine - extraction from JDs + tally against the resume
# =============================================================================

def extract_keywords(docs: list[str]) -> list[tuple[str, int]]:
    """Return [(keyword, document_frequency)] across the given JD texts."""
    low_docs = [d.lower() for d in docs]
    hits: dict[str, int] = {}

    for kw in TECH_LEXICON:
        pat = kw_pattern(kw)
        df = sum(1 for d in low_docs if pat.search(d))
        if df:
            hits[kw] = df

    n = len(docs)
    min_df = 1 if n == 1 else (2 if n < 8 else max(2, int(round(0.25 * n))))
    df_counter: Counter = Counter()
    for d in low_docs:
        toks = tokenize(d)
        grams: set[str] = set()
        for t in toks:
            if (len(t) >= 3 and t not in STOPWORDS and t not in GENERIC_TERMS
                    and not t.isdigit()):
                grams.add(t)
        for i in range(len(toks) - 1):
            a, b = toks[i], toks[i + 1]
            if a in STOPWORDS or b in STOPWORDS:
                continue
            if a in GENERIC_TERMS or b in GENERIC_TERMS:
                continue
            if len(a) < 3 or len(b) < 3:
                continue
            grams.add(f"{a} {b}")
        df_counter.update(grams)

    lex_tokens: set[str] = set()
    for kw in hits:
        lex_tokens.update(kw.split())

    for gram, df in df_counter.items():
        if df < min_df or gram in hits:
            continue
        if " " not in gram and gram in lex_tokens:
            continue  # single token already covered by a matched phrase
        contained = False
        for kw in hits:
            if gram != kw and re.search(r"(?<!\S)" + re.escape(gram) + r"(?!\S)", kw):
                contained = True
                break
        if contained:
            continue
        hits[gram] = max(hits.get(gram, 0), df)

    ranked = sorted(hits.items(), key=lambda x: (-x[1], x[0]))
    return ranked[:60]


def match_keywords(resume_text: str, keywords: list[tuple[str, int]]) -> dict:
    low = resume_text.lower()
    considered = keywords[:40]
    matched: list[tuple[str, int, int]] = []
    missing: list[tuple[str, int]] = []
    total_df = sum(df for _, df in considered) or 1
    got = 0
    for kw, df in considered:
        cnt = len(kw_pattern(kw).findall(low))
        if cnt:
            matched.append((kw, df, cnt))
            got += df
        else:
            missing.append((kw, df))
    score = round(100.0 * got / total_df, 1)
    return {
        "matched": matched,
        "missing": missing,
        "score": score,
        "considered": len(considered),
        "total_extracted": len(keywords),
    }

# =============================================================================
# Layout / alignment analysis
# =============================================================================

def find_sections(lines: list[str]) -> dict[str, int]:
    """Locate section headings; returns {section_name: line_index}."""
    found: dict[str, int] = {}
    for idx, raw in enumerate(lines):
        t = raw.strip().rstrip(":").strip()
        if not t or len(t) > 48:
            continue
        low = t.lower()
        for name, pat in SECTION_PATTERNS.items():
            if name not in found and re.match(pat, low, re.I):
                found[name] = idx
    return found


def _pdf_layout(parsed: dict) -> dict:
    """Geometry analysis of PDF pages: columns, bullet indents, spacing, margins."""
    multi_col_pages = 0
    indent_levels: set[int] = set()
    gap_irregular = 0
    gap_total = 0
    left_margins: list[float] = []

    for pg in parsed.get("pages") or []:
        lines = pg.get("lines") or []
        if not lines:
            continue
        width = float(pg.get("width") or 612.0)
        starts = [ln["x0"] for ln in lines]
        left_margins.append(min(starts))

        # Multi-column: a tight cluster of line-starts beyond half the width.
        right = [x for x in starts if x > width * 0.5]
        if len(right) >= 8 and len(right) >= 0.25 * len(lines):
            if (max(right) - min(right)) < width * 0.12:
                multi_col_pages += 1

        # Bullet indentation levels (snapped to a 4pt grid).
        for ln in lines:
            t = ln["text"].lstrip()
            if t[:1] in BULLET_CHARS and len(t) > 2:
                indent_levels.add(int(round(ln["x0"] / 4.0) * 4))

        # Line-gap regularity (section breaks > 2.2x median are ignored).
        tops = sorted(ln["top"] for ln in lines)
        gaps = [b - a for a, b in zip(tops, tops[1:]) if (b - a) > 1.0]
        if len(gaps) >= 6:
            med = sorted(gaps)[len(gaps) // 2]
            if med > 0:
                for g in gaps:
                    if g > med * 2.2:
                        continue
                    gap_total += 1
                    if g < med * 0.6 or g > med * 1.35:
                        gap_irregular += 1

    return {
        "multi_col_pages": multi_col_pages,
        "indent_levels": len(indent_levels),
        "gap_irregular_frac": round(gap_irregular / gap_total, 3) if gap_total else 0.0,
        "median_left": (sorted(left_margins)[len(left_margins) // 2]
                        if left_margins else None),
    }


# =============================================================================
# Local ATS simulation - deterministic checks (score out of 100)
# =============================================================================

CATEGORY_ORDER = ["Parseability", "Structure", "Contact", "ATS formatting",
                  "Length & layout", "Content hygiene"]


def run_local_checks(parsed: dict) -> dict:
    checks: list[dict] = []

    def _chk(cid: str, category: str, label: str, earned: float, mx: float,
             detail: str, fix: str | None = None) -> None:
        earned = max(0.0, min(float(earned), float(mx)))
        if mx == 0:
            status = "INFO"
        elif earned >= mx:
            status = "PASS"
        elif earned <= 0:
            status = "FAIL"
        else:
            status = "WARN"
        checks.append({"id": cid, "category": category, "label": label,
                       "status": status, "earned": earned, "max": float(mx),
                       "detail": detail, "fix": fix})

    kind = parsed["kind"]
    text = parsed["text"]
    lines = parsed["lines"]
    wc = parsed["word_count"]
    layout = _pdf_layout(parsed) if kind == "pdf" else None

    # ------------------------------------------------ Parseability (20)
    if wc >= 120:
        _chk("extract", "Parseability", "Text extraction", 12, 12,
             f"{wc} words extracted cleanly")
    elif kind == "pdf":
        _chk("extract", "Parseability", "Text extraction", 0, 12,
             f"only {wc} words extracted - likely a scanned/image PDF",
             "Re-export the resume as a text-based PDF (not a scan/image); "
             "ATS systems cannot read pictures of text.")
    else:
        _chk("extract", "Parseability", "Text extraction", 4, 12,
             f"only {wc} words found - file is nearly empty",
             "Add substantive content; the parser found almost no text.")

    size_mb = parsed["size"] / (1024 * 1024)
    if size_mb <= 2.0:
        _chk("size", "Parseability", "File size", 3, 3, f"{size_mb:.2f} MB")
    else:
        _chk("size", "Parseability", "File size", 1, 3,
             f"{size_mb:.2f} MB (over 2 MB)",
             "Compress embedded images or re-export; some ATS portals reject files over 2 MB.")

    pc = parsed["page_count"]
    est = " (estimated)" if parsed["page_estimated"] else ""
    if pc <= 2:
        _chk("pages", "Parseability", "Page count", 5, 5, f"{pc} page(s){est}")
    elif pc == 3:
        _chk("pages", "Parseability", "Page count", 2, 5, f"{pc} pages{est} - long",
             "Trim to 1-2 pages; keep the most recent / most relevant roles.")
    else:
        _chk("pages", "Parseability", "Page count", 0, 5, f"{pc} pages{est} - far too long",
             "Cut the resume to 2 pages maximum; recruiters skim, ATS ranks density.")

    # ------------------------------------------------ Structure (20)
    secs = find_sections(lines)
    for name, weight in (("experience", 5), ("education", 4), ("skills", 5),
                         ("summary", 2), ("certifications", 2), ("projects", 2)):
        if name in secs:
            _chk(f"sec_{name}", "Structure", f"{name.title()} section", weight, weight,
                 f"found (line {secs[name] + 1})")
        else:
            _chk(f"sec_{name}", "Structure", f"{name.title()} section", 0, weight,
                 "no clearly-labelled heading found",
                 f"Add a standalone '{name.title()}' heading - ATS parsers map content by "
                 "canonical section names.")

    # ------------------------------------------------ Contact (10)
    email = EMAIL_RE.search(text)
    _chk("email", "Contact", "Email address", 4 if email else 0, 4,
         email.group(0) if email else "not found",
         None if email else "Add a professional email address near the top of page 1.")
    phone = find_phone(text)
    _chk("phone", "Contact", "Phone number", 3 if phone else 0, 3,
         phone if phone else "not found",
         None if phone else "Add a phone number with country code (e.g. +91 ...).")
    low_all = text.lower()
    has_link = ("linkedin.com" in low_all) or ("github.com" in low_all)
    _chk("links", "Contact", "LinkedIn / GitHub", 3 if has_link else 0, 3,
         "found" if has_link else "no profile links found",
         None if has_link else "Add your LinkedIn (and GitHub, for technical roles) URL.")

    # ------------------------------------------------ ATS formatting (25)
    tbl = parsed["tables"]
    if kind == "txt" or tbl == 0:
        _chk("tables", "ATS formatting", "Tables", 5, 5, "none detected")
    elif tbl == 1:
        _chk("tables", "ATS formatting", "Tables", 2, 5, "1 table detected",
             "Replace the table with plain text + bullet points; many ATS parsers "
             "read tables out of order or drop them entirely.")
    else:
        _chk("tables", "ATS formatting", "Tables", 0, 5, f"{tbl} tables detected",
             "Remove tables; rebuild the layout with headings, bullets and tab stops.")

    img = parsed["images"]
    _chk("images", "ATS formatting", "Images / graphics", 3 if img == 0 else 0, 3,
         "none detected" if img == 0 else f"{img} image/drawing element(s)",
         None if img == 0 else
         "Remove photos, icons, charts and logos - ATS systems skip them and they "
         "inflate file size.")

    tb = parsed["textboxes"]
    if tb is None:
        _chk("textboxes", "ATS formatting", "Text boxes", 3, 3,
             "not detectable for this file type - assumed clean")
    elif tb == 0:
        _chk("textboxes", "ATS formatting", "Text boxes", 3, 3, "none detected")
    else:
        _chk("textboxes", "ATS formatting", "Text boxes", 0, 3,
             f"{tb} text box(es) detected",
             "Move all content out of text boxes into the document body - most ATS "
             "parsers never see text-box content.")

    if kind == "pdf":
        mc = layout["multi_col_pages"] if layout else 0
        if mc == 0:
            _chk("columns", "ATS formatting", "Single-column layout", 6, 6,
                 "single column detected")
        else:
            _chk("columns", "ATS formatting", "Single-column layout", 0, 6,
                 f"multi-column layout on {mc} page(s)",
                 "Switch to a single-column layout; columns get read in the wrong "
                 "order by most ATS parsers.")
    elif kind == "docx":
        if parsed["multi_column"]:
            _chk("columns", "ATS formatting", "Single-column layout", 0, 6,
                 "multi-column section formatting detected",
                 "Set the document to a single column (Layout > Columns > One).")
        else:
            _chk("columns", "ATS formatting", "Single-column layout", 6, 6,
                 "single column")
    else:
        _chk("columns", "ATS formatting", "Single-column layout", 6, 6, "plain text")

    fonts = parsed["fonts"]
    nf = len(fonts)
    if nf == 0:
        _chk("fonts", "ATS formatting", "Font consistency", 3, 3, "n/a for this file type")
    elif nf <= 3:
        _chk("fonts", "ATS formatting", "Font consistency", 3, 3,
             f"{nf} font(s): " + ", ".join(sorted(fonts)[:3]))
    elif nf == 4:
        _chk("fonts", "ATS formatting", "Font consistency", 1, 3, "4 fonts in use",
             "Reduce to 1-2 fonts (one for headings, one for body).")
    else:
        _chk("fonts", "ATS formatting", "Font consistency", 0, 3, f"{nf} fonts in use",
             "Reduce to 1-2 standard fonts (Calibri, Arial, Georgia...).")

    glyphs = set()
    for ln in lines:
        t = ln.lstrip()
        if t[:1] in BULLET_CHARS and len(t) > 2:
            glyphs.add(t[0])
    ng = len(glyphs)
    if ng <= 2:
        _chk("bullets", "ATS formatting", "Bullet consistency", 3, 3,
             f"{ng} bullet style(s)" if ng else "no bulleted lines found")
    elif ng == 3:
        _chk("bullets", "ATS formatting", "Bullet consistency", 1, 3,
             "3 different bullet glyphs", "Standardise on one bullet character throughout.")
    else:
        _chk("bullets", "ATS formatting", "Bullet consistency", 0, 3,
             f"{ng} different bullet glyphs", "Standardise on one bullet character throughout.")

    hc = parsed["header_contact"]
    if hc:
        _chk("hdrcontact", "ATS formatting", "Contact info placement", 0, 2,
             "contact details found in header/footer",
             "Move contact details from the header/footer into the document body - "
             "many ATS parsers skip headers and footers.")
    else:
        _chk("hdrcontact", "ATS formatting", "Contact info placement", 2, 2,
             "clean" if hc is False else "not detectable for this file type - assumed clean")

    # ------------------------------------------------ Length & layout (10)
    if 350 <= wc <= 900:
        _chk("words", "Length & layout", "Word count", 5, 5, f"{wc} words")
    elif 250 <= wc < 350 or 900 < wc <= 1100:
        _chk("words", "Length & layout", "Word count", 3, 5, f"{wc} words",
             "Aim for 350-900 words; add measurable detail or trim filler.")
    else:
        _chk("words", "Length & layout", "Word count", 0, 5, f"{wc} words",
             "Aim for 350-900 words.")

    if kind == "pdf" and layout:
        frac = layout["gap_irregular_frac"]
        if frac >= 0.30:
            _chk("spacing", "Length & layout", "Line spacing", 0, 2,
                 f"{int(frac * 100)}% of line gaps are irregular",
                 "Use consistent paragraph/line spacing; mixed gaps usually mean "
                 "manual blank lines or stray formatting.")
        else:
            _chk("spacing", "Length & layout", "Line spacing", 2, 2, "consistent")
        ml = layout["median_left"]
        if ml is None or ml >= 28:
            _chk("margins", "Length & layout", "Margins", 2, 2,
                 "ok" if ml is None else f"left margin ~{int(ml)}pt")
        elif ml >= 20:
            _chk("margins", "Length & layout", "Margins", 1, 2,
                 f"narrow left margin (~{int(ml)}pt)",
                 "Keep margins at 0.5 inch (36pt) or wider.")
        else:
            _chk("margins", "Length & layout", "Margins", 0, 2,
                 f"very narrow left margin (~{int(ml)}pt)",
                 "Keep margins at 0.5 inch (36pt) or wider.")
        il = layout["indent_levels"]
        _chk("indent", "Length & layout", "Bullet alignment", 1 if il <= 3 else 0, 1,
             f"{il} indent level(s)" if il else "no bullets",
             None if il <= 3 else
             "Align bullets to at most 2-3 consistent indent levels; ragged indents "
             "read as alignment errors.")
    elif kind == "docx":
        _chk("spacing", "Length & layout", "Line spacing", 2, 2,
             "not measurable for DOCX - assumed ok")
        _chk("margins", "Length & layout", "Margins", 2, 2,
             "not measured for DOCX - assumed ok")
        ind = parsed["docx_indents"] or Counter()
        il = len(ind)
        _chk("indent", "Length & layout", "Bullet alignment", 1 if il <= 3 else 0, 1,
             f"{il} indent level(s)" if il else "no bullets",
             None if il <= 3 else
             "Align list items to at most 2-3 consistent indent levels.")
    else:
        _chk("spacing", "Length & layout", "Line spacing", 2, 2, "plain text")
        _chk("margins", "Length & layout", "Margins", 2, 2, "plain text")
        _chk("indent", "Length & layout", "Bullet alignment", 1, 1, "plain text")

    # ------------------------------------------------ Content hygiene (15)
    m_dates = len(DATE_MONTH_RE.findall(text))
    n_dates = len(DATE_NUM_RE.findall(text))
    if m_dates >= 2 and n_dates >= 2:
        _chk("dates", "Content hygiene", "Date format", 1, 3,
             f"mixed formats ('Mon YYYY' x{m_dates}, 'MM/YYYY' x{n_dates})",
             "Pick one date format (recommended: 'Mon YYYY - Mon YYYY') and use it "
             "for every role.")
    elif m_dates + n_dates == 0:
        _chk("dates", "Content hygiene", "Date format", 1, 3, "no role dates found",
             "Add start/end dates to every role ('Mon YYYY - Mon YYYY').")
    else:
        _chk("dates", "Content hygiene", "Date format", 3, 3, "consistent")

    pron_text = EMAIL_RE.sub(" ", text)
    pron = len(re.findall(r"\b(I|me|my|mine)\b", pron_text))
    if pron == 0:
        _chk("pronouns", "Content hygiene", "First-person pronouns", 3, 3, "none")
    elif pron <= 2:
        _chk("pronouns", "Content hygiene", "First-person pronouns", 1, 3,
             f"{pron} found", "Drop 'I/me/my' - resume bullets are written in implied "
             "first person ('Led...', not 'I led...').")
    else:
        _chk("pronouns", "Content hygiene", "First-person pronouns", 0, 3,
             f"{pron} found", "Drop 'I/me/my' - resume bullets are written in implied "
             "first person ('Led...', not 'I led...').")

    cl_hits = [c for c in CLICHES if c in low_all]
    if not cl_hits:
        _chk("cliches", "Content hygiene", "Cliches / buzzwords", 3, 3, "none")
    elif len(cl_hits) <= 2:
        _chk("cliches", "Content hygiene", "Cliches / buzzwords", 1, 3,
             ", ".join(cl_hits[:3]),
             "Replace buzzwords (" + ", ".join(cl_hits[:3]) + ") with concrete, "
             "evidence-backed statements.")
    else:
        _chk("cliches", "Content hygiene", "Cliches / buzzwords", 0, 3,
             ", ".join(cl_hits[:4]) + "...",
             "Replace buzzwords with concrete, evidence-backed statements.")

    bullets = [ln.lstrip()[1:].strip() for ln in lines
               if ln.lstrip()[:1] in BULLET_CHARS and len(ln.strip()) > 2]
    quant = [b for b in bullets if re.search(r"\d|%|\$|\u20b9|\u20ac|\u00a3", b)]
    if len(bullets) < 5:
        _chk("quant", "Content hygiene", "Quantified bullets", 3, 3,
             f"only {len(bullets)} bullet(s) found - not assessed")
    else:
        frac = len(quant) / len(bullets)
        if frac >= 0.25:
            _chk("quant", "Content hygiene", "Quantified bullets", 3, 3,
                 f"{len(quant)}/{len(bullets)} bullets carry numbers")
        elif quant:
            _chk("quant", "Content hygiene", "Quantified bullets", 1, 3,
                 f"only {len(quant)}/{len(bullets)} bullets carry numbers",
                 "Quantify impact: counts, %, time saved, assets covered, CVSS range, "
                 "findings per engagement...")
        else:
            _chk("quant", "Content hygiene", "Quantified bullets", 0, 3,
                 "no quantified bullets",
                 "Quantify impact: counts, %, time saved, assets covered, CVSS range, "
                 "findings per engagement...")

    weak = [b for b in bullets if any(b.lower().startswith(w) for w in WEAK_STARTS)]
    if not weak:
        _chk("verbs", "Content hygiene", "Strong action verbs", 3, 3, "ok")
    elif len(weak) <= 2:
        _chk("verbs", "Content hygiene", "Strong action verbs", 1, 3,
             f"{len(weak)} weak opener(s) e.g. \"{weak[0][:60]}\"",
             "Rewrite weak openers ('Responsible for', 'Worked on'...) with strong "
             "verbs: Led, Built, Executed, Identified, Automated...")
    else:
        _chk("verbs", "Content hygiene", "Strong action verbs", 0, 3,
             f"{len(weak)} weak openers",
             "Rewrite weak openers ('Responsible for', 'Worked on'...) with strong "
             "verbs: Led, Built, Executed, Identified, Automated...")

    # ------------------------------------------------ INFO (0 pts)
    emo = len(EMOJI_RE.findall(text))
    if emo:
        _chk("emoji", "Content hygiene", "Emoji / symbols", 0, 0,
             f"{emo} emoji-range character(s) found",
             "Remove emoji and decorative symbols - they corrupt text in many ATS "
             "parsers.")
    fname = parsed["path"].name
    if re.search(r"[\s()]", fname) or "resume" not in fname.lower():
        _chk("filename", "Parseability", "Filename", 0, 0,
             f"'{fname}'",
             "Rename to FirstnameLastname_Role_Resume.pdf (no spaces/brackets).")

    # ------------------------------------------------ totals
    cats: dict[str, dict] = {c: {"earned": 0.0, "max": 0.0} for c in CATEGORY_ORDER}
    for c in checks:
        cats[c["category"]]["earned"] += c["earned"]
        cats[c["category"]]["max"] += c["max"]
    score = round(sum(v["earned"] for v in cats.values()))

    return {"score": score, "categories": cats, "checks": checks, "layout": layout}


# =============================================================================
# AI providers - pure `requests`, no SDKs
# =============================================================================

ANTHROPIC_API = "https://api.anthropic.com/v1"
OPENAI_API = "https://api.openai.com/v1"
GEMINI_API = "https://generativelanguage.googleapis.com/v1beta"

DEFAULT_MODELS = {
    "claude": "claude-sonnet-4-6",
    "openai": "gpt-4o-mini",
    "gemini": "gemini-2.5-flash",
    "ollama": "llama3.1",
}


def _get(url: str, headers: dict | None = None, timeout=20) -> dict:
    r = requests.get(url, headers=headers or {}, timeout=timeout)
    if r.status_code >= 400:
        raise RuntimeError(f"HTTP {r.status_code}: {r.text[:300]}")
    return r.json()


def _post(url: str, body: dict, headers: dict | None = None, timeout=(10, 180)) -> dict:
    r = requests.post(url, json=body, headers=headers or {}, timeout=timeout)
    if r.status_code >= 400:
        raise RuntimeError(f"HTTP {r.status_code}: {r.text[:300]}")
    return r.json()


class ClaudeProvider:
    name = "claude"
    label = "Claude"

    def __init__(self, api_key: str, model: str):
        self.api_key = api_key
        self.model = model

    def _headers(self) -> dict:
        return {"x-api-key": self.api_key, "anthropic-version": "2023-06-01",
                "content-type": "application/json"}

    def list_models(self) -> list[str]:
        data = _get(f"{ANTHROPIC_API}/models?limit=50", headers=self._headers())
        return [m["id"] for m in data.get("data", [])]

    def complete(self, system: str, user: str) -> str:
        body = {"model": self.model, "max_tokens": 2200, "temperature": 0.2,
                "system": system,
                "messages": [{"role": "user", "content": user}]}
        data = _post(f"{ANTHROPIC_API}/messages", body, headers=self._headers())
        return "".join(b.get("text", "") for b in data.get("content", [])
                       if b.get("type") == "text")


class OpenAIProvider:
    name = "openai"
    label = "OpenAI"

    def __init__(self, api_key: str, model: str):
        self.api_key = api_key
        self.model = model

    def _headers(self) -> dict:
        return {"Authorization": f"Bearer {self.api_key}",
                "Content-Type": "application/json"}

    def list_models(self) -> list[str]:
        data = _get(f"{OPENAI_API}/models", headers=self._headers())
        ids = [m["id"] for m in data.get("data", [])]
        keep = [i for i in ids if i.startswith(("gpt", "o1", "o3", "o4", "chatgpt"))]
        return sorted(keep, reverse=True)

    def complete(self, system: str, user: str) -> str:
        msgs = [{"role": "system", "content": system},
                {"role": "user", "content": user}]
        body = {"model": self.model, "messages": msgs, "temperature": 0.2,
                "response_format": {"type": "json_object"}}
        try:
            data = _post(f"{OPENAI_API}/chat/completions", body, headers=self._headers())
        except RuntimeError as exc:
            if "HTTP 400" not in str(exc):
                raise
            # Some models reject temperature / response_format - retry minimal.
            data = _post(f"{OPENAI_API}/chat/completions",
                         {"model": self.model, "messages": msgs},
                         headers=self._headers())
        return data["choices"][0]["message"]["content"] or ""


class GeminiProvider:
    name = "gemini"
    label = "Gemini"

    def __init__(self, api_key: str, model: str):
        self.api_key = api_key
        self.model = model

    def list_models(self) -> list[str]:
        data = _get(f"{GEMINI_API}/models?key={self.api_key}&pageSize=100")
        out = []
        for m in data.get("models", []):
            name = (m.get("name") or "").split("/")[-1]
            if "gemini" in name and "generateContent" in (
                    m.get("supportedGenerationMethods") or []):
                out.append(name)
        return out

    def complete(self, system: str, user: str) -> str:
        url = f"{GEMINI_API}/models/{self.model}:generateContent?key={self.api_key}"
        body = {
            "systemInstruction": {"parts": [{"text": system}]},
            "contents": [{"role": "user", "parts": [{"text": user}]}],
            "generationConfig": {"temperature": 0.2, "maxOutputTokens": 2400,
                                 "responseMimeType": "application/json"},
        }
        try:
            data = _post(url, body)
        except RuntimeError as exc:
            if "HTTP 400" not in str(exc):
                raise
            body["generationConfig"].pop("responseMimeType", None)
            data = _post(url, body)
        cands = data.get("candidates") or []
        if not cands:
            raise RuntimeError(f"empty response: {json.dumps(data)[:200]}")
        parts = cands[0].get("content", {}).get("parts", [])
        return "".join(p.get("text", "") for p in parts)


class OllamaProvider:
    name = "ollama"
    label = "Ollama"

    def __init__(self, host: str, model: str):
        self.host = host.rstrip("/")
        self.model = model

    def list_models(self) -> list[str]:
        data = _get(f"{self.host}/api/tags", timeout=(5, 15))
        return [m["name"] for m in data.get("models", [])]

    def complete(self, system: str, user: str) -> str:
        body = {"model": self.model, "stream": False, "format": "json",
                "options": {"temperature": 0.2, "num_ctx": 8192},
                "messages": [{"role": "system", "content": system},
                             {"role": "user", "content": user}]}
        try:
            data = _post(f"{self.host}/api/chat", body, timeout=(10, 600))
            return data.get("message", {}).get("content", "")
        except RuntimeError as exc:
            if "HTTP 404" not in str(exc):
                raise
            body2 = {"model": self.model, "stream": False, "format": "json",
                     "system": system, "prompt": user,
                     "options": {"temperature": 0.2, "num_ctx": 8192}}
            data = _post(f"{self.host}/api/generate", body2, timeout=(10, 600))
            return data.get("response", "")


# =============================================================================
# AI evaluation - prompt, parsing, panel, aggregation
# =============================================================================

EVAL_SYSTEM = (
    "You are a strict applicant-tracking-system (ATS) evaluator and a senior "
    "technical recruiter. You score resumes harshly but fairly, with no flattery. "
    "Respond with a single valid JSON object only - no markdown, no code fences, "
    "no commentary before or after the JSON."
)

EVAL_SCHEMA = """Respond with exactly this JSON shape:
{
  "ats_score": <int 0-100, machine-parseability + structure>,
  "content_score": <int 0-100, writing quality + impact + evidence>,
  "keyword_score": <int 0-100, fit vs the target role / keywords>,
  "overall_score": <int 0-100, hire-readiness for the target role>,
  "verdict": "<one blunt sentence>",
  "strengths": ["<max 5 short strings>"],
  "weaknesses": ["<max 5 short strings>"],
  "improvements": ["<max 8 specific, actionable edits>"],
  "missing_keywords": ["<max 12 keywords/skills the resume should add>"],
  "bullet_rewrites": [{"before": "<original line>", "after": "<stronger quantified rewrite>"}]
}
bullet_rewrites: max 3 items, pick the weakest real bullets from the resume."""


def build_eval_user(parsed: dict, local: dict, kwres: dict | None,
                    target_role: str) -> str:
    resume_text = parsed["text"][:12000]
    truncated = " [TRUNCATED]" if len(parsed["text"]) > 12000 else ""

    findings = []
    for c in local["checks"]:
        if c["status"] in ("FAIL", "WARN"):
            findings.append(f"- [{c['category']}] {c['label']}: {c['detail']}")
    digest = "\n".join(findings)[:1500] or "- none"

    kw_block = "No job descriptions were provided."
    if kwres:
        matched = ", ".join(f"{k} (df {df}, x{c})" for k, df, c in kwres["matched"][:25])
        missing = ", ".join(f"{k} (df {df})" for k, df in kwres["missing"][:25])
        kw_block = (
            f"Keyword tally vs {kwres['considered']} top terms from the job corpus "
            f"(coverage {kwres['score']}%):\n"
            f"MATCHED: {matched or '-'}\n"
            f"MISSING: {missing or '-'}"
        )

    return (
        f"TARGET ROLE: {target_role or 'not specified'}\n\n"
        f"RESUME TEXT{truncated}:\n\"\"\"\n{resume_text}\n\"\"\"\n\n"
        f"AUTOMATED CHECK FINDINGS (deterministic scan):\n{digest}\n\n"
        f"KEYWORD ANALYSIS:\n{kw_block}\n\n"
        f"{EVAL_SCHEMA}"
    )


def parse_json_loose(raw: str) -> dict:
    raw = (raw or "").strip()
    if raw.startswith("```"):
        raw = re.sub(r"^```[a-zA-Z]*\s*", "", raw)
        raw = re.sub(r"\s*```\s*$", "", raw)
    try:
        return json.loads(raw)
    except Exception:  # noqa: BLE001
        pass
    a, b = raw.find("{"), raw.rfind("}")
    if a != -1 and b > a:
        return json.loads(raw[a:b + 1])
    raise ValueError("no JSON object found in model output")


def _clamp_int(v, default: int = 0) -> int:
    try:
        return max(0, min(100, int(round(float(v)))))
    except (TypeError, ValueError):
        return default


def _str_list(v, cap: int) -> list[str]:
    if not isinstance(v, list):
        return []
    out = [str(x).strip() for x in v if str(x).strip()]
    return out[:cap]


def coerce_result(data: dict) -> dict:
    subs = {}
    for key in ("ats_score", "content_score", "keyword_score"):
        subs[key] = _clamp_int(data.get(key), 0) if data.get(key) is not None else None
    overall = data.get("overall_score")
    if overall is None:
        present = [v for v in subs.values() if v is not None]
        overall = round(sum(present) / len(present)) if present else 0
    rewrites = []
    for item in (data.get("bullet_rewrites") or [])[:3]:
        if isinstance(item, dict) and item.get("before") and item.get("after"):
            rewrites.append({"before": str(item["before"]).strip()[:300],
                             "after": str(item["after"]).strip()[:300]})
    return {
        "ats_score": subs["ats_score"] if subs["ats_score"] is not None else 0,
        "content_score": subs["content_score"] if subs["content_score"] is not None else 0,
        "keyword_score": subs["keyword_score"] if subs["keyword_score"] is not None else 0,
        "overall_score": _clamp_int(overall),
        "verdict": str(data.get("verdict", "")).strip()[:300],
        "strengths": _str_list(data.get("strengths"), 5),
        "weaknesses": _str_list(data.get("weaknesses"), 5),
        "improvements": _str_list(data.get("improvements"), 8),
        "missing_keywords": _str_list(data.get("missing_keywords"), 12),
        "bullet_rewrites": rewrites,
    }


def evaluate_with(prov, system: str, user: str) -> dict:
    t0 = time.time()
    try:
        raw = prov.complete(system, user)
        data = parse_json_loose(raw)
        if not isinstance(data, dict):
            raise ValueError("model returned non-object JSON")
        return {"provider": prov.label, "model": prov.model, "ok": True,
                "result": coerce_result(data),
                "latency": round(time.time() - t0, 1)}
    except Exception as exc:  # noqa: BLE001
        return {"provider": prov.label, "model": prov.model, "ok": False,
                "error": str(exc)[:240], "latency": round(time.time() - t0, 1)}


def run_panel(providers: list, system: str, user: str) -> list[dict]:
    results: list[dict] = []
    if not providers:
        return results
    print(color(f"\n  Running {len(providers)} model(s) in parallel...", DIM))
    with ThreadPoolExecutor(max_workers=len(providers)) as pool:
        futs = {pool.submit(evaluate_with, p, system, user): p for p in providers}
        for fut in as_completed(futs):
            res = fut.result()
            tag = f"{res['provider']} ({res['model']})"
            if res["ok"]:
                sc = res["result"]["overall_score"]
                print(f"  {color('OK', GREEN)}  {tag}  "
                      f"score {sc}/100  {color(str(res['latency']) + 's', DIM)}")
            else:
                print(f"  {color('FAIL', RED)}  {tag}  "
                      f"{color(res['error'], DIM)}")
            results.append(res)
    results.sort(key=lambda r: r["provider"])
    return results


def aggregate(local_score: float, kw_score: float | None,
              panel: list[dict]) -> dict:
    scores = [r["result"]["overall_score"] for r in panel if r["ok"]]
    ai_avg = round(sum(scores) / len(scores), 1) if scores else None
    spread = (max(scores) - min(scores)) if len(scores) >= 2 else 0

    if ai_avg is not None and kw_score is not None:
        ult = 0.35 * local_score + 0.25 * kw_score + 0.40 * ai_avg
        blend = "35% local ATS + 25% keywords + 40% AI panel"
    elif ai_avg is not None:
        ult = 0.45 * local_score + 0.55 * ai_avg
        blend = "45% local ATS + 55% AI panel"
    elif kw_score is not None:
        ult = 0.60 * local_score + 0.40 * kw_score
        blend = "60% local ATS + 40% keywords"
    else:
        ult = float(local_score)
        blend = "local ATS checks only"

    return {"ai_avg": ai_avg, "ai_spread": spread, "ai_scores": scores,
            "ultimate": round(ult, 1), "blend": blend}


def merged_improvements(checks: list[dict], panel: list[dict]) -> list[str]:
    out: list[str] = []
    seen: set[str] = set()

    def _add(s: str) -> None:
        s = " ".join(str(s).split())
        if not s:
            return
        key = re.sub(r"[^a-z0-9 ]", "", s.lower())[:64]
        if key in seen:
            return
        seen.add(key)
        out.append(s)

    for c in checks:
        if c["status"] in ("FAIL", "WARN", "INFO") and c.get("fix"):
            _add(c["fix"])
    lists = [r["result"]["improvements"] for r in panel if r["ok"]]
    width = max((len(li) for li in lists), default=0)
    for i in range(width):
        for li in lists:
            if i < len(li):
                _add(li[i])
    return out[:14]


def extra_ai_keywords(panel: list[dict], kwres: dict | None) -> list[str]:
    have: set[str] = set()
    if kwres:
        have |= {k.lower() for k, _df, _c in kwres["matched"]}
        have |= {k.lower() for k, _df in kwres["missing"]}
    out: list[str] = []
    seen: set[str] = set()
    for r in panel:
        if not r["ok"]:
            continue
        for k in r["result"]["missing_keywords"]:
            kl = str(k).strip().lower()
            if kl and kl not in have and kl not in seen:
                seen.add(kl)
                out.append(str(k).strip())
    return out[:15]

# =============================================================================
# Display
# =============================================================================

STATUS_ICON = {"PASS": ("\u2713", GREEN), "WARN": ("!", YELLOW),
               "FAIL": ("\u2717", RED), "INFO": ("i", BLUE)}


def _bar(score, width: int = 10) -> str:
    if not isinstance(score, (int, float)):
        return ""
    filled = int(round(score / 100.0 * width))
    filled = max(0, min(width, filled))
    bar = "\u2588" * filled + "\u2591" * (width - filled)
    code = GREEN if score >= 70 else (YELLOW if score >= 45 else RED)
    return color(f"{bar} {int(round(score))}", code)


def display_local(local: dict) -> None:
    print()
    print(color("=" * 70, BLUE))
    print(color(" Local ATS simulation", BOLD))
    print(color(" (the checks the free resume-scanner sites run, computed offline)", DIM))
    print(color("=" * 70, BLUE))
    print(f"\n  ATS score  {_bar(local['score'])} / 100\n")

    for cat in CATEGORY_ORDER:
        cv = local["categories"][cat]
        if cv["max"] <= 0:
            continue
        pct = 100.0 * cv["earned"] / cv["max"]
        label = color(f"{cat:<17}", BOLD)
        frac = color(f"{int(round(cv['earned']))}/{int(cv['max'])}", DIM)
        print(f"  {label} {_bar(pct)}   {frac}")
    print()
    for cat in CATEGORY_ORDER:
        rows = [c for c in local["checks"] if c["category"] == cat]
        if not rows:
            continue
        for c in rows:
            icon, code = STATUS_ICON[c["status"]]
            print(f"   {color(icon, code)} {c['label']}: {color(c['detail'], DIM)}")


def display_keywords(kwres: dict) -> None:
    print()
    print(color("-" * 70, BLUE))
    print(color(" Keyword match vs job postings", BOLD))
    print(color("-" * 70, BLUE))
    cov_note = color(f"(top {kwres['considered']} terms from "
                     f"{kwres['total_extracted']} extracted)", DIM)
    print(f"\n  Coverage  {_bar(kwres['score'])} / 100   {cov_note}\n")

    matched = kwres["matched"][:18]
    missing = kwres["missing"][:18]
    if matched:
        print(color("  Matched:", GREEN))
        line = "   " + "  ".join(color(k, GREEN) for k, _df, _c in matched)
        print(line)
    if missing:
        print(color("\n  Missing (top by frequency in the postings):", RED))
        line = "   " + "  ".join(color(k, RED) for k, _df in missing)
        print(line)


def display_panel(panel: list[dict]) -> None:
    ok = [r for r in panel if r["ok"]]
    if not ok:
        return
    print()
    print(color("-" * 70, BLUE))
    print(color(" AI evaluation panel", BOLD))
    print(color("-" * 70, BLUE))
    for r in ok:
        res = r["result"]
        head = color(f"  {r['provider']}", BOLD + CYAN)
        print(f"\n{head}  {color('(' + r['model'] + ')', DIM)}")
        print(f"     overall {_bar(res['overall_score'])}    "
              f"ATS {res['ats_score']}  content {res['content_score']}  "
              f"keywords {res['keyword_score']}")
        if res["verdict"]:
            print(f"     {color(res['verdict'], DIM)}")
        for s in res["strengths"][:3]:
            print(f"     {color('+', GREEN)} {s}")
        for w in res["weaknesses"][:3]:
            print(f"     {color('-', RED)} {w}")


def display_summary(agg: dict, improvements: list[str], add_keywords: list[str],
                    rewrites: list[dict]) -> None:
    print()
    print(color("=" * 70, MAGENTA))
    print(color(f"  ULTIMATE SCORE   {_bar(agg['ultimate'])} / 100", BOLD))
    print(color(f"  {agg['blend']}", DIM))
    if agg["ai_avg"] is not None:
        spread_note = ""
        if agg["ai_spread"] >= 20:
            spread_note = color(f"   (panel disagreement: {agg['ai_spread']} pts)", YELLOW)
        print(color(f"  AI panel average: {agg['ai_avg']}/100", DIM) + spread_note)
    print(color("=" * 70, MAGENTA))

    if improvements:
        print(color("\n  Top improvements", BOLD))
        for i, imp in enumerate(improvements, start=1):
            print(f"   {color(f'{i:>2}.', CYAN)} {imp}")

    if add_keywords:
        print(color("\n  Extra keywords the AI panel suggests adding", BOLD))
        print("   " + "  ".join(color(k, YELLOW) for k in add_keywords))

    if rewrites:
        print(color("\n  Suggested bullet rewrites", BOLD))
        for rw in rewrites:
            print(f"   {color('before', RED)}: {rw['before']}")
            print(f"   {color('after ', GREEN)}: {rw['after']}\n")


# =============================================================================
# Report writing
# =============================================================================

def collect_rewrites(panel: list[dict]) -> list[dict]:
    out: list[dict] = []
    seen: set[str] = set()
    for r in panel:
        if not r["ok"]:
            continue
        for rw in r["result"]["bullet_rewrites"]:
            key = re.sub(r"[^a-z0-9]", "", rw["before"].lower())[:50]
            if key and key not in seen:
                seen.add(key)
                out.append(rw)
    return out[:5]


def write_report(parsed: dict, local: dict, kwres: dict | None,
                 panel: list[dict], agg: dict, improvements: list[str],
                 add_keywords: list[str], rewrites: list[dict],
                 target_role: str, out_dir: Path) -> list[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    md_path = out_dir / f"resume_analysis_{stamp}.md"
    json_path = out_dir / f"resume_analysis_{stamp}.json"

    L: list[str] = []
    L.append(f"# Resume Analysis - {parsed['path'].name}")
    L.append("")
    L.append(f"_Generated {datetime.now().strftime('%Y-%m-%d %H:%M')}_  ")
    if target_role:
        L.append(f"Target role: **{target_role}**  ")
    L.append("")
    L.append(f"## Ultimate score: {agg['ultimate']}/100")
    L.append("")
    L.append(f"- Blend: {agg['blend']}")
    L.append(f"- Local ATS score: {local['score']}/100")
    if kwres:
        L.append(f"- Keyword coverage: {kwres['score']}/100")
    if agg["ai_avg"] is not None:
        L.append(f"- AI panel average: {agg['ai_avg']}/100 "
                 f"(spread {agg['ai_spread']} pts across {len(agg['ai_scores'])} models)")
    L.append("")

    L.append("## Local ATS simulation")
    L.append("")
    L.append("| Category | Score |")
    L.append("|---|---|")
    for cat in CATEGORY_ORDER:
        cv = local["categories"][cat]
        if cv["max"] <= 0:
            continue
        L.append(f"| {cat} | {int(round(cv['earned']))}/{int(cv['max'])} |")
    L.append("")
    L.append("| Check | Status | Detail |")
    L.append("|---|---|---|")
    for c in local["checks"]:
        L.append(f"| {c['label']} | {c['status']} | {c['detail'].replace('|', '/')} |")
    L.append("")

    if kwres:
        L.append("## Keyword match")
        L.append("")
        L.append(f"Coverage **{kwres['score']}%** over the top {kwres['considered']} "
                 f"terms extracted from the job postings.")
        L.append("")
        if kwres["matched"]:
            L.append("**Matched:** " + ", ".join(k for k, _d, _c in kwres["matched"]))
            L.append("")
        if kwres["missing"]:
            L.append("**Missing:** " + ", ".join(k for k, _d in kwres["missing"]))
            L.append("")

    ok = [r for r in panel if r["ok"]]
    if ok:
        L.append("## AI evaluation panel")
        L.append("")
        for r in ok:
            res = r["result"]
            L.append(f"### {r['provider']} ({r['model']})")
            L.append("")
            L.append(f"- Overall **{res['overall_score']}/100** "
                     f"(ATS {res['ats_score']}, content {res['content_score']}, "
                     f"keywords {res['keyword_score']})")
            if res["verdict"]:
                L.append(f"- Verdict: {res['verdict']}")
            if res["strengths"]:
                L.append("- Strengths:")
                for s in res["strengths"]:
                    L.append(f"  - {s}")
            if res["weaknesses"]:
                L.append("- Weaknesses:")
                for w in res["weaknesses"]:
                    L.append(f"  - {w}")
            L.append("")
    failed = [r for r in panel if not r["ok"]]
    if failed:
        L.append("_Models that failed to return a result: "
                 + ", ".join(f"{r['provider']} ({r['error']})" for r in failed) + "_")
        L.append("")

    if improvements:
        L.append("## Consolidated action plan")
        L.append("")
        for i, imp in enumerate(improvements, start=1):
            L.append(f"{i}. {imp}")
        L.append("")

    if add_keywords:
        L.append("## Keywords to add")
        L.append("")
        L.append(", ".join(add_keywords))
        L.append("")
        existing = ""
        if kwres and kwres["matched"]:
            existing = ", ".join(k for k, _d, _c in kwres["matched"][:10]) + ", "
        L.append("Suggested skills line: `" + existing + ", ".join(add_keywords) + "`")
        L.append("")

    if rewrites:
        L.append("## Bullet rewrites")
        L.append("")
        for rw in rewrites:
            L.append(f"- **Before:** {rw['before']}")
            L.append(f"  **After:** {rw['after']}")
        L.append("")

    md_path.write_text("\n".join(L), encoding="utf-8")

    payload = {
        "generated": datetime.now().isoformat(timespec="seconds"),
        "file": str(parsed["path"]),
        "kind": parsed["kind"],
        "target_role": target_role,
        "word_count": parsed["word_count"],
        "page_count": parsed["page_count"],
        "local": {
            "score": local["score"],
            "categories": {k: {"earned": v["earned"], "max": v["max"]}
                           for k, v in local["categories"].items()},
            "checks": local["checks"],
            "layout": local["layout"],
        },
        "keywords": None if not kwres else {
            "score": kwres["score"],
            "considered": kwres["considered"],
            "total_extracted": kwres["total_extracted"],
            "matched": [{"keyword": k, "df": d, "count": c}
                        for k, d, c in kwres["matched"]],
            "missing": [{"keyword": k, "df": d} for k, d in kwres["missing"]],
        },
        "panel": panel,
        "aggregate": agg,
        "improvements": improvements,
        "add_keywords": add_keywords,
        "bullet_rewrites": rewrites,
        "resume_text": parsed["text"][:20000],
    }
    json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False),
                         encoding="utf-8")
    return [md_path, json_path]


# =============================================================================
# Interactive selection
# =============================================================================

def select_resume() -> Path | None:
    start = Path.cwd()
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.update()
        picked = filedialog.askopenfilename(
            title="Select your resume",
            initialdir=str(start),
            filetypes=[("Resumes", "*.pdf *.docx *.txt *.md"),
                       ("PDF", "*.pdf"), ("Word", "*.docx"),
                       ("Text", "*.txt *.md"), ("All files", "*.*")],
        )
        root.destroy()
        if picked:
            return Path(picked)
    except Exception:  # noqa: BLE001
        pass

    cands = sorted(
        (p for p in start.glob("*")
         if p.suffix.lower() in {".pdf", ".docx", ".txt", ".md"}
         and not p.name.startswith("~$")),
        key=lambda p: p.stat().st_mtime, reverse=True,
    )
    if cands:
        print(color("\nResume files in this folder:", BOLD))
        for i, p in enumerate(cands[:15], start=1):
            print(f"  {i}. {p.name}")
        ans = ask("Pick a number or type a path").strip()
        if ans.isdigit() and 1 <= int(ans) <= min(15, len(cands)):
            return cands[int(ans) - 1]
        if ans:
            return Path(ans).expanduser()
        return None

    ans = ask("Type the path to your resume (PDF/DOCX/TXT)").strip()
    return Path(ans).expanduser() if ans else None


def find_job_dbs() -> list[Path]:
    found: list[Path] = []
    for base in (Path.cwd() / "job_results", Path.cwd()):
        if base.is_dir():
            found += list(base.glob("jobs_*.json"))
    uniq = sorted(set(found), key=lambda p: p.stat().st_mtime, reverse=True)
    return uniq[:10]


def load_job_descriptions(path: Path, limit: int) -> list[str]:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception as exc:  # noqa: BLE001
        print(color(f"  ! could not read {path.name}: {exc}", YELLOW))
        return []
    rows = data if isinstance(data, list) else data.get("jobs", [])
    out: list[str] = []
    for job in rows:
        if not isinstance(job, dict):
            continue
        parts = [job.get("title", ""), job.get("description", "")]
        blob = "\n".join(p for p in parts if p).strip()
        if len(blob) >= 80:
            out.append(blob)
        if len(out) >= limit:
            break
    return out


def gather_job_docs() -> tuple[list[str], str]:
    dbs = find_job_dbs()
    docs: list[str] = []

    print(color("\nKeyword matching against job postings", BOLD))
    print("  1. Load from a jobs_*.json export (from the job aggregator)")
    print("  2. Paste job description(s) manually")
    print("  3. Both")
    print("  4. Skip keyword matching")
    default = "1" if dbs else "2"
    choice = ask("Choose", default)

    if choice in {"1", "3"}:
        if not dbs:
            print(color("  No jobs_*.json files found in ./job_results or here.", YELLOW))
        else:
            print(color("\n  Found job exports:", BOLD))
            for i, p in enumerate(dbs, start=1):
                where = p.parent.name if p.parent != Path.cwd() else "."
                print(f"    {i}. {p.name}  {color('(' + where + ')', DIM)}")
            ans = ask("  Pick a number", "1")
            idx = int(ans) - 1 if ans.isdigit() and 1 <= int(ans) <= len(dbs) else 0
            avail = len(load_job_descriptions(dbs[idx], 10_000))
            if avail:
                n = ask_int(f"  How many of the {avail} postings to use?",
                            min(30, avail), 1, avail)
                docs += load_job_descriptions(dbs[idx], n)
                print(color(f"  + loaded {len(docs)} postings", DIM))
            else:
                print(color("  No usable descriptions in that file.", YELLOW))

    if choice in {"2", "3"}:
        while True:
            jd = ask_block("\n  Paste a job description (end with a line: END)")
            if jd.strip():
                docs.append(jd.strip())
                print(color(f"  + added ({len(jd.split())} words)", DIM))
            if not ask_yes_no("  Add another?", False):
                break

    target_role = ask("\nTarget role / job title (for AI context, optional)", "")
    return docs, target_role


PROVIDER_TABLE = [
    ("1", "claude", "Claude (Anthropic API key)"),
    ("2", "openai", "OpenAI (API key)"),
    ("3", "gemini", "Gemini (Google AI API key)"),
    ("4", "ollama", "Ollama (local, no key)"),
]


def pick_model(prov) -> str:
    default = DEFAULT_MODELS[prov.name]
    print(color(f"\n  {prov.label}: fetching available models...", DIM))
    try:
        models = prov.list_models()
    except Exception as exc:  # noqa: BLE001
        print(color(f"  ! could not list models ({str(exc)[:80]}); "
                    f"enter one manually.", YELLOW))
        models = []
    if models:
        if default not in models:
            models = [default] + models
        shown = models[:25]
        print(color(f"  {prov.label} models:", BOLD))
        for i, m in enumerate(shown, start=1):
            tag = color("  (default)", DIM) if m == default else ""
            print(f"    {i}. {m}{tag}")
        ans = ask("  Pick a number or type a model id", default)
        if ans.isdigit() and 1 <= int(ans) <= len(shown):
            return shown[int(ans) - 1]
        return ans or default
    return ask(f"  {prov.label} model id", default)


def choose_providers() -> list:
    print(color("\nAI evaluation panel", BOLD))
    print(color("  Pick any combination - each model scores the resume independently.", DIM))
    for num, _key, label in PROVIDER_TABLE:
        print(f"  {num}. {label}")
    print("  (Enter to skip AI and run deterministic-only)")
    raw = ask("Choose (comma-separated, e.g. 1,2)", "")
    if not raw.strip():
        return []
    picked = {p.strip() for p in raw.split(",") if p.strip()}
    providers: list = []
    for num, key, _label in PROVIDER_TABLE:
        if num not in picked and key not in picked:
            continue
        if key == "ollama":
            host = ask("  Ollama host", "http://localhost:11434")
            prov = OllamaProvider(host, DEFAULT_MODELS["ollama"])
            prov.model = pick_model(prov)
            providers.append(prov)
        else:
            api_key = ask(f"  {key.title()} API key")
            if not api_key:
                print(color(f"  ! no key entered for {key}; skipping.", YELLOW))
                continue
            cls = {"claude": ClaudeProvider, "openai": OpenAIProvider,
                   "gemini": GeminiProvider}[key]
            prov = cls(api_key, DEFAULT_MODELS[key])
            prov.model = pick_model(prov)
            providers.append(prov)
    return providers


# =============================================================================
# Main
# =============================================================================

def _banner(text: str) -> None:
    print(color("\n" + "=" * 70, CYAN))
    print(color(f"  {text}", BOLD + CYAN))
    print(color("=" * 70, CYAN))


def main() -> int:
    print(color("\nResume ATS Analyzer", BOLD + CYAN))
    print(color("Local ATS simulation + keyword match + multi-model AI panel", DIM))
    print(color("Note: the public 'free ATS score' sites (Jobscan, Resume Worded, "
                "Enhancv...) have no\nopen API and block automation, so this runs the "
                "same checks locally instead.", DIM))

    # ── Phase 1 - resume ─────────────────────────────────────────────────
    _banner("Phase 1  -  Select resume")
    resume_path = select_resume()
    if not resume_path:
        print(color("No resume selected. Exiting.", YELLOW))
        return 0
    resume_path = resume_path.expanduser()
    if not resume_path.is_absolute():
        resume_path = (Path.cwd() / resume_path).resolve()
    if not resume_path.exists():
        print(color(f"File not found: {resume_path}", RED))
        return 1
    print(color(f"  Selected: {resume_path.name}", GREEN))

    try:
        parsed = parse_resume(resume_path)
    except AnalyzerError as exc:
        print(color(f"  {exc}", RED))
        return 1
    print(color(f"  Parsed {parsed['kind'].upper()}: {parsed['word_count']} words, "
                f"{parsed['page_count']} page(s)"
                f"{' (estimated)' if parsed['page_estimated'] else ''}", DIM))

    # ── Phase 2 - local checks ───────────────────────────────────────────
    _banner("Phase 2  -  Local ATS + formatting checks")
    local = run_local_checks(parsed)
    display_local(local)

    # ── Phase 3 - keywords ───────────────────────────────────────────────
    _banner("Phase 3  -  Keyword targeting")
    job_docs, target_role = gather_job_docs()
    kwres = None
    if job_docs:
        keywords = extract_keywords(job_docs)
        kwres = match_keywords(parsed["text"], keywords)
        display_keywords(kwres)
    else:
        print(color("  Skipped keyword matching.", DIM))

    # ── Phase 4 - AI panel ───────────────────────────────────────────────
    _banner("Phase 4  -  AI evaluation panel")
    providers = choose_providers()
    panel: list[dict] = []
    if providers:
        system = EVAL_SYSTEM
        user = build_eval_user(parsed, local, kwres, target_role)
        panel = run_panel(providers, system, user)
        display_panel(panel)
    else:
        print(color("  Running deterministic-only (no AI panel).", DIM))

    # ── Phase 5 - aggregate ──────────────────────────────────────────────
    kw_score = kwres["score"] if kwres else None
    agg = aggregate(local["score"], kw_score, panel)
    improvements = merged_improvements(local["checks"], panel)
    add_keywords = extra_ai_keywords(panel, kwres)
    rewrites = collect_rewrites(panel)

    # ── Phase 6 - output ─────────────────────────────────────────────────
    display_summary(agg, improvements, add_keywords, rewrites)
    paths = write_report(parsed, local, kwres, panel, agg, improvements,
                         add_keywords, rewrites, target_role,
                         Path.cwd() / "resume_analysis")
    print(color("\nSaved:", BOLD))
    for p in paths:
        print(f"  {p}")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        print(color("\nInterrupted.", YELLOW))
        raise SystemExit(130)
