#!/usr/bin/env python3
"""
Research Summarizer
-------------------
Reads a spreadsheet of article links (CSV, XLSX, or a Google Sheets CSV export URL),
pulls the text of each article, and writes structured, student-friendly summaries:

    Article Title -> Main Idea -> Supporting Points -> Key Takeaways

Outputs (in ./output by default):
    summaries.docx  - Word file; upload to Google Drive and it opens as a Google Doc
    summaries.md    - Markdown (renders nicely on GitHub)
    summaries.json  - machine-readable copy

Summarization modes
    * AI mode    - used automatically when ANTHROPIC_API_KEY or OPENAI_API_KEY is set.
    * Local mode - a built-in extractive summarizer; nothing leaves your machine.
                   Force it with --local-only (recommended for sensitive material).
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import math
import os
import re
import sys
from collections import Counter
from dataclasses import asdict, dataclass, field
from datetime import date
from pathlib import Path

import requests
from bs4 import BeautifulSoup

USER_AGENT = "Mozilla/5.0 (research-summarizer; educational use)"
MAX_BULLET_WORDS = 32
MAX_CHARS_TO_AI = 12000

STOPWORDS = set("""
a about above after again against all also am an and any are as at be because been before being below
between both but by can could did do does doing down during each few for from further had has have having
he her here hers herself him himself his how i if in into is it its itself just me more most my myself no
nor not now of off on once only or other our ours ourselves out over own same she should so some such than
that the their theirs them themselves then there these they this those through to too under until up very
was we were what when where which while who whom why will with would you your yours yourself yourselves
said says one two new many much may might must however also like even still yet within without per
""".split())

EVIDENCE_CUES = re.compile(
    r"\b(\d+(\.\d+)?\s?%|percent|study|studies|survey|data|research|researchers|found|"
    r"finds|evidence|measured|experiment|trial|according|report(ed)?|analysis|results?|"
    r"increase[ds]?|decrease[ds]?|compared|sample|participants)\b|\d{2,}",
    re.I,
)
CONCLUSION_CUES = re.compile(
    r"\b(therefore|thus|in conclusion|overall|suggests?|implies?|means|as a result|"
    r"should|need to|must|recommend(s|ed)?|the takeaway|ultimately|in short|key lesson|"
    r"policymakers|students can|readers should)\b",
    re.I,
)
SENSITIVE_PATTERNS = [
    (re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+"), "[email removed]"),
    (re.compile(r"\+?\d[\d\s().-]{8,}\d"), "[number removed]"),
]


# --------------------------------------------------------------------------- data model
@dataclass
class Summary:
    title: str
    url: str
    main_idea: str = ""
    supporting_points: list[str] = field(default_factory=list)
    key_takeaways: list[str] = field(default_factory=list)
    mode: str = "local"
    error: str = ""


# --------------------------------------------------------------------------- input
def load_rows(source: str) -> list[dict]:
    """Load rows from a local .csv/.xlsx file or a CSV URL (e.g. Google Sheets export)."""
    if source.startswith(("http://", "https://")):
        resp = requests.get(source, headers={"User-Agent": USER_AGENT}, timeout=30)
        resp.raise_for_status()
        return _normalize(list(csv.DictReader(io.StringIO(resp.text))))

    path = Path(source)
    if not path.exists():
        sys.exit(f"Input file not found: {path}")
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook

        ws = load_workbook(path, read_only=True, data_only=True).active
        rows = list(ws.iter_rows(values_only=True))
        headers = [str(h or "").strip() for h in rows[0]]
        data = [dict(zip(headers, ["" if v is None else str(v) for v in r])) for r in rows[1:]]
        return _normalize(data)
    with path.open(newline="", encoding="utf-8-sig") as f:
        return _normalize(list(csv.DictReader(f)))


def _normalize(rows: list[dict]) -> list[dict]:
    """Lower-case headers and drop empty rows. Needs a 'url' or 'local_file' column."""
    out = []
    for r in rows:
        r = {str(k).strip().lower(): (v or "").strip() for k, v in r.items() if k}
        if r.get("url") or r.get("local_file"):
            out.append(r)
    if not out:
        sys.exit("No usable rows. The sheet needs a 'url' column (optional: 'title', 'local_file').")
    return out


def fetch_article(row: dict, base_dir: Path) -> tuple[str, str]:
    """Return (title, text) for a row, from local_file if given, otherwise from the URL."""
    title = row.get("title", "")
    if row.get("local_file"):
        text = (base_dir / row["local_file"]).read_text(encoding="utf-8")
        if not title:
            title = text.strip().splitlines()[0][:120]
        return title, text

    resp = requests.get(row["url"], headers={"User-Agent": USER_AGENT}, timeout=30)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header", "aside", "form", "noscript"]):
        tag.decompose()
    container = soup.find("article") or soup.find("main") or soup.body or soup
    paragraphs = [p.get_text(" ", strip=True) for p in container.find_all("p")]
    text = "\n\n".join(p for p in paragraphs if len(p.split()) > 6)
    if not title:
        h1 = soup.find("h1")
        title = (h1.get_text(strip=True) if h1 else (soup.title.string if soup.title else row["url"])) or row["url"]
    if len(text.split()) < 60:
        raise ValueError("Could not extract enough article text (page may be paywalled or script-rendered).")
    return title.strip(), text


# --------------------------------------------------------------------------- local summarizer
def split_sentences(text: str) -> list[str]:
    """Split into sentences paragraph by paragraph, skipping headings and questions."""
    text = re.sub(r"\[\d+\]", "", text)  # wiki-style citation markers
    sentences = []
    for para in re.split(r"\n\s*\n|\r\n\s*\r\n", text):
        para = re.sub(r"\s+", " ", para).strip()
        if not para or not para.endswith((".", "!", "?", '"', "”")):
            continue  # headings / captions have no closing punctuation
        for p in re.split(r"(?<=[.!?])\s+(?=[A-Z0-9\"“])", para):
            p = p.strip()
            if 6 <= len(p.split()) <= 60 and not p.endswith("?"):
                sentences.append(p)
    return sentences


def shorten(sentence: str, limit: int = MAX_BULLET_WORDS) -> str:
    words = sentence.split()
    if len(words) <= limit:
        return sentence
    return " ".join(words[:limit]).rstrip(",;:") + "…"


def local_summary(title: str, url: str, text: str) -> Summary:
    sentences = split_sentences(text)
    if not sentences:
        return Summary(title, url, error="No readable sentences found.")

    words = [w for w in re.findall(r"[a-z']+", text.lower()) if w not in STOPWORDS and len(w) > 2]
    freq = Counter(words)
    top = max(freq.values()) if freq else 1
    n = len(sentences)

    def score(i: int, s: str) -> float:
        toks = [w for w in re.findall(r"[a-z']+", s.lower()) if w in freq]
        base = sum(freq[w] / top for w in toks) / math.sqrt(len(s.split()) or 1)
        position = 1.25 if i < max(2, n * 0.15) else 1.0
        return base * position

    scored = sorted(((score(i, s), i, s) for i, s in enumerate(sentences)), reverse=True)
    used: set[int] = set()

    # Main idea: best sentence from the opening third (articles usually state the thesis early).
    opening = [t for t in scored if t[1] < max(3, n // 3)] or scored
    main_idx = opening[0][1]
    used.add(main_idx)

    def pick(pred, k: int) -> list[str]:
        chosen = []
        for _, i, s in scored:
            if i in used or not pred(i, s):
                continue
            chosen.append((i, s))
            used.add(i)
            if len(chosen) == k:
                break
        return [shorten(s) for _, s in sorted(chosen)]

    # Takeaways first, so conclusion-style sentences aren't spent as supporting points.
    takeaways = pick(lambda i, s: bool(CONCLUSION_CUES.search(s)) and i > n * 0.4, 2)
    if len(takeaways) < 2:
        takeaways += pick(lambda i, s: i >= n * 0.6, 2 - len(takeaways))
    support = pick(lambda i, s: bool(EVIDENCE_CUES.search(s)), 3)
    if len(support) < 3:
        support += pick(lambda i, s: True, 3 - len(support))

    return Summary(title, url, shorten(sentences[main_idx], 40), support, takeaways, mode="local")


# --------------------------------------------------------------------------- AI summarizer
AI_PROMPT = """You summarize reading material for a college student.
Return ONLY valid JSON with exactly these keys:
  "main_idea": one sentence (max 35 words) stating the article's central argument,
  "supporting_points": 3 bullet strings with the key evidence/arguments (max 25 words each, keep numbers),
  "key_takeaways": 2 bullet strings with conclusions or implications (max 25 words each).
Use plain, student-friendly language. Do not invent facts that are not in the article.

ARTICLE TITLE: {title}
ARTICLE TEXT:
{text}"""


def redact(text: str) -> str:
    for pattern, repl in SENSITIVE_PATTERNS:
        text = pattern.sub(repl, text)
    return text


def ai_summary(title: str, url: str, text: str) -> Summary:
    prompt = AI_PROMPT.format(title=title, text=redact(text)[:MAX_CHARS_TO_AI])
    if os.getenv("ANTHROPIC_API_KEY"):
        resp = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={
                "x-api-key": os.environ["ANTHROPIC_API_KEY"],
                "anthropic-version": "2023-06-01",
                "content-type": "application/json",
            },
            json={
                "model": os.getenv("ANTHROPIC_MODEL", "claude-haiku-5-5"),
                "max_tokens": 800,
                "messages": [{"role": "user", "content": prompt}],
            },
            timeout=90,
        )
        resp.raise_for_status()
        raw, mode = resp.json()["content"][0]["text"], "ai-anthropic"
    else:
        resp = requests.post(
            "https://api.openai.com/v1/chat/completions",
            headers={"Authorization": f"Bearer {os.environ['OPENAI_API_KEY']}"},
            json={
                "model": os.getenv("OPENAI_MODEL", "gpt-4o-mini"),
                "response_format": {"type": "json_object"},
                "messages": [{"role": "user", "content": prompt}],
            },
            timeout=90,
        )
        resp.raise_for_status()
        raw, mode = resp.json()["choices"][0]["message"]["content"], "ai-openai"

    data = json.loads(raw[raw.find("{"): raw.rfind("}") + 1])
    return Summary(
        title, url,
        main_idea=str(data["main_idea"]).strip(),
        supporting_points=[str(p).strip() for p in data["supporting_points"]][:3],
        key_takeaways=[str(p).strip() for p in data["key_takeaways"]][:2],
        mode=mode,
    )


# --------------------------------------------------------------------------- export
def write_markdown(summaries: list[Summary], path: Path, heading: str) -> None:
    lines = [f"# {heading}", f"_Generated {date.today():%B %d, %Y} · {len(summaries)} articles_", ""]
    for i, s in enumerate(summaries, 1):
        lines.append(f"## {i}. {s.title}")
        if s.url:
            lines.append(f"Source: {s.url}")
        lines.append("")
        if s.error:
            lines += [f"> ⚠️ Could not summarize: {s.error}", ""]
            continue
        lines += ["**Main Idea**", f"- {s.main_idea}", "", "**Supporting Points**"]
        lines += [f"- {p}" for p in s.supporting_points]
        lines += ["", "**Key Takeaways**"]
        lines += [f"- {p}" for p in s.key_takeaways]
        lines.append("")
    path.write_text("\n".join(lines), encoding="utf-8")


def write_docx(summaries: list[Summary], path: Path, heading: str) -> None:
    from docx import Document
    from docx.shared import Pt, RGBColor

    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)
    doc.add_heading(heading, level=0)
    meta = doc.add_paragraph(f"Generated {date.today():%B %d, %Y} · {len(summaries)} articles")
    meta.runs[0].font.color.rgb = RGBColor(0x6B, 0x72, 0x80)

    for i, s in enumerate(summaries, 1):
        doc.add_heading(f"{i}. {s.title}", level=1)
        if s.url:
            doc.add_paragraph(s.url).runs[0].font.color.rgb = RGBColor(0x1F, 0x5F, 0xBF)
        if s.error:
            doc.add_paragraph(f"Could not summarize: {s.error}")
            continue
        for label, items in (
            ("Main Idea", [s.main_idea]),
            ("Supporting Points", s.supporting_points),
            ("Key Takeaways", s.key_takeaways),
        ):
            doc.add_paragraph().add_run(label).bold = True
            for item in items:
                doc.add_paragraph(item, style="List Bullet")
    doc.save(path)


# --------------------------------------------------------------------------- main
def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Summarize a spreadsheet of article links.")
    ap.add_argument("--input", default="data/articles.csv",
                    help="CSV/XLSX path, or a Google Sheets CSV export URL")
    ap.add_argument("--output", default="output", help="folder for the summary files")
    ap.add_argument("--title", default="Weekly Reading Summaries", help="document heading")
    ap.add_argument("--local-only", action="store_true",
                    help="never send text to an AI service (use for sensitive material)")
    args = ap.parse_args(argv)

    use_ai = not args.local_only and bool(os.getenv("ANTHROPIC_API_KEY") or os.getenv("OPENAI_API_KEY"))
    base_dir = Path(args.input).parent if not args.input.startswith("http") else Path(".")
    out_dir = Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)

    rows = load_rows(args.input)
    print(f"Loaded {len(rows)} articles · mode: {'AI' if use_ai else 'local (offline)'}")

    summaries: list[Summary] = []
    for n, row in enumerate(rows, 1):
        label = row.get("title") or row.get("url")
        try:
            title, text = fetch_article(row, base_dir)
            try:
                s = ai_summary(title, row.get("url", ""), text) if use_ai else local_summary(title, row.get("url", ""), text)
            except Exception as e:  # AI failure -> fall back so the run still finishes
                print(f"   AI summary failed ({e}); using local summarizer")
                s = local_summary(title, row.get("url", ""), text)
            print(f"[{n}/{len(rows)}] ✓ {title}")
        except Exception as e:
            s = Summary(label, row.get("url", ""), error=str(e))
            print(f"[{n}/{len(rows)}] ✗ {label}: {e}")
        summaries.append(s)

    write_markdown(summaries, out_dir / "summaries.md", args.title)
    write_docx(summaries, out_dir / "summaries.docx", args.title)
    (out_dir / "summaries.json").write_text(
        json.dumps([asdict(s) for s in summaries], indent=2, ensure_ascii=False), encoding="utf-8")

    ok = sum(1 for s in summaries if not s.error)
    print(f"Done: {ok}/{len(summaries)} summarized → {out_dir}/summaries.docx, .md, .json")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
