#!/usr/bin/env python3
"""
word-md-comment  –  extract Word comments/tracked changes and append as a
review section to the Markdown source (which is never modified).

Usage:
    python marginalia.py review.docx source.md
    python marginalia.py review.docx source.md -o annotated.md --threshold 70 -v

Requirements:
    pip install lxml "thefuzz[speedup]" PyYAML
"""

from __future__ import annotations

import argparse
import re
import sys
import zipfile
from dataclasses import dataclass
from datetime import date as _date
from pathlib import Path
from typing import Optional

try:
    import yaml
except ImportError:
    sys.exit("Missing dependency: pip install PyYAML")

try:
    from lxml import etree
except ImportError:
    sys.exit("Missing dependency: pip install lxml")

try:
    from thefuzz import fuzz
except ImportError:
    sys.exit("Missing dependency: pip install 'thefuzz[speedup]'")


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


# ── Data classes ──────────────────────────────────────────────────────────────


@dataclass
class Comment:
    id: str
    author: str
    date: str
    body: str
    anchor: str   # visible text in docx the comment is anchored to


@dataclass
class Change:
    kind: str     # "insert" | "delete" | "substitute"
    author: str
    date: str
    old: str      # deleted/replaced text  (empty for pure insert)
    new: str      # inserted/replacement text (empty for pure delete)
    context: str  # visible paragraph text from docx (for matching)


@dataclass
class Paragraph:
    index: int
    start: int    # character offset in the full md string (unused for output, kept for API stability)
    end: int
    original: str
    normalized: str


# ── DOCX parsing ──────────────────────────────────────────────────────────────


def _run_text(run: etree._Element) -> str:
    parts = []
    for child in run:
        tag = etree.QName(child).localname
        if tag == "t":
            parts.append(child.text or "")
        elif tag == "br":
            parts.append("\n")
    return "".join(parts)


def parse_docx(path: Path) -> tuple[list[Comment], list[Change]]:
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())

        # ── comments.xml ──
        cbodies: dict[str, tuple[str, str, str]] = {}  # id → (author, date, body)
        if "word/comments.xml" in names:
            with zf.open("word/comments.xml") as fh:
                croot = etree.parse(fh).getroot()
            for c in croot.findall(f"{{{W}}}comment"):
                cid    = c.get(f"{{{W}}}id", "")
                author = c.get(f"{{{W}}}author", "Unknown")
                date   = (c.get(f"{{{W}}}date") or "")[:10]
                body   = "".join(t.text or "" for t in c.iter(f"{{{W}}}t")).strip()
                cbodies[cid] = (author, date, body)

        # ── document.xml ──
        with zf.open("word/document.xml") as fh:
            droot = etree.parse(fh).getroot()

    body_elem = droot.find(f".//{{{W}}}body")
    comments: list[Comment] = []
    changes:  list[Change]  = []

    # active[cid] accumulates text between commentRangeStart / commentRangeEnd;
    # persists across paragraphs to handle multi-paragraph anchors.
    active: dict[str, list[str]] = {}

    for para in body_elem.iter(f"{{{W}}}p"):
        para_vis:      list[str]    = []
        local_changes: list[Change] = []
        pending_del:   Optional[Change] = None

        def _flush() -> None:
            nonlocal pending_del
            if pending_del:
                local_changes.append(pending_del)
                pending_del = None

        for child in para:
            tag = etree.QName(child).localname

            if tag == "pPr":
                continue

            elif tag == "commentRangeStart":
                cid = child.get(f"{{{W}}}id", "")
                active[cid] = []

            elif tag == "commentRangeEnd":
                cid = child.get(f"{{{W}}}id", "")
                if cid in active and cid in cbodies:
                    anchor = "".join(active.pop(cid)).strip()
                    author, date, body = cbodies[cid]
                    comments.append(Comment(cid, author, date, body, anchor))
                else:
                    active.pop(cid, None)

            elif tag == "r":
                _flush()
                rt = _run_text(child)
                para_vis.append(rt)
                for buf in active.values():
                    buf.append(rt)

            elif tag == "ins":
                author   = child.get(f"{{{W}}}author", "")
                date     = (child.get(f"{{{W}}}date") or "")[:10]
                ins_text = "".join(_run_text(r) for r in child.findall(f"{{{W}}}r"))
                para_vis.append(ins_text)
                for buf in active.values():
                    buf.append(ins_text)
                if ins_text.strip():
                    if pending_del and pending_del.author == author:
                        # Adjacent del+ins by same author → substitution
                        pending_del.kind = "substitute"
                        pending_del.new  = ins_text
                        local_changes.append(pending_del)
                        pending_del = None
                    else:
                        _flush()
                        local_changes.append(
                            Change("insert", author, date, "", ins_text, "")
                        )
                else:
                    _flush()

            elif tag == "del":
                _flush()
                author   = child.get(f"{{{W}}}author", "")
                date     = (child.get(f"{{{W}}}date") or "")[:10]
                del_text = "".join(
                    (dt.text or "")
                    for r in child.findall(f"{{{W}}}r")
                    for dt in r.findall(f"{{{W}}}delText")
                )
                if del_text.strip():
                    pending_del = Change("delete", author, date, del_text, "", "")

            elif tag == "hyperlink":
                _flush()
                for r in child.findall(f".//{{{W}}}r"):
                    rt = _run_text(r)
                    para_vis.append(rt)
                    for buf in active.values():
                        buf.append(rt)

        _flush()

        ctx = "".join(para_vis)
        for ch in local_changes:
            ch.context = ctx
        changes.extend(local_changes)

    return comments, changes


# ── Markdown utilities ────────────────────────────────────────────────────────


def parse_frontmatter(md: str) -> dict:
    if not md.startswith("---"):
        return {}
    end = md.find("\n---", 3)
    if end == -1:
        return {}
    try:
        return yaml.safe_load(md[3:end]) or {}
    except yaml.YAMLError:
        return {}


def build_acronym_map(fm: dict) -> dict[str, tuple[str, str]]:
    """Return {KEY: (short, long)} from the frontmatter `acronyms` block."""
    result: dict[str, tuple[str, str]] = {}
    acros = fm.get("acronyms", {})
    if not isinstance(acros, dict):
        return result
    for key, val in acros.items():
        if isinstance(val, dict):
            result[str(key)] = (
                str(val.get("short", key)),
                str(val.get("long",  key)),
            )
    return result


def normalize(text: str, acronyms: dict[str, tuple[str, str]]) -> str:
    """Strip Markdown/Pandoc syntax to approximate the docx plain-text output."""

    # pandoc-acro: +KEY → short form
    for key, (short, _long) in acronyms.items():
        text = re.sub(rf"\+{re.escape(key)}\b", short, text)

    # pandoc-crossref: ([Figure @fig:x]a) / [@tbl:x] etc.
    text = re.sub(
        r"\(?\[?\s*[Ff]igure\s+@[\w:-]+\](\w*)\)?",
        lambda m: f"Figure X{m.group(1)}", text,
    )
    text = re.sub(
        r"\(?\[?\s*[Tt]able\s+@[\w:-]+\](\w*)\)?",
        lambda m: f"Table X{m.group(1)}", text,
    )
    text = re.sub(
        r"\(?\[?\s*[Ee]q(?:uation)?\s*@[\w:-]+\](\w*)\)?",
        lambda m: f"Equation X{m.group(1)}", text,
    )
    text = re.sub(r"\[@[^\]]+\]", "", text)   # remaining crossrefs and citations
    text = re.sub(r"\{#[\w:-]+\}", "", text)   # anchor labels

    # Markdown formatting
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text, flags=re.DOTALL)
    text = re.sub(r"\*(.+?)\*",     r"\1", text, flags=re.DOTALL)
    text = re.sub(r"__(.+?)__",     r"\1", text, flags=re.DOTALL)
    text = re.sub(r"_(.+?)_",       r"\1", text, flags=re.DOTALL)
    text = re.sub(r"^#{1,6}\s+", "", text, flags=re.MULTILINE)
    text = re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", text)
    text = re.sub(r"!\[[^\]]*\]\([^)]+\)", "", text)

    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def frontmatter_end(md: str) -> int:
    if not md.startswith("---"):
        return 0
    close = md.find("\n---", 3)
    if close == -1:
        return 0
    nl = md.find("\n", close + 1)
    return (nl + 1) if nl != -1 else close + 4


def split_paragraphs(md: str, acronyms: dict) -> list[Paragraph]:
    body_start = frontmatter_end(md)
    body = md[body_start:]
    paras: list[Paragraph] = []

    prev = 0
    for m in re.finditer(r"\n{2,}", body):
        chunk = body[prev:m.start()]
        if chunk.strip():
            paras.append(Paragraph(
                index=len(paras),
                start=body_start + prev,
                end=body_start + m.start(),
                original=chunk,
                normalized=normalize(chunk, acronyms),
            ))
        prev = m.end()

    chunk = body[prev:]
    if chunk.strip():
        paras.append(Paragraph(
            index=len(paras),
            start=body_start + prev,
            end=body_start + len(body),
            original=chunk,
            normalized=normalize(chunk, acronyms),
        ))

    return paras


# ── Fuzzy matching ────────────────────────────────────────────────────────────


def best_paragraph(
    query: str,
    paras: list[Paragraph],
    threshold: int,
) -> tuple[Optional[Paragraph], int]:
    """Return the best-matching paragraph and its score, or (None, score) if below threshold."""
    if not query.strip():
        return None, 0
    q = query.lower()
    best_p, best_s = None, 0
    for p in paras:
        if len(p.normalized) < 5:
            continue
        # partial_ratio scores the best substring match — ideal when the anchor
        # is a phrase within a longer paragraph.
        s = fuzz.partial_ratio(q, p.normalized.lower())
        if s > best_s:
            best_s, best_p = s, p
    return (best_p, best_s) if best_s >= threshold else (None, best_s)


# ── Rendering ─────────────────────────────────────────────────────────────────


def _para_locator(para: Paragraph) -> str:
    """One-line display label for a matched paragraph."""
    text = re.sub(r"^#{1,6}\s+", "", para.original.strip())
    text = text.replace("\n", " ")
    snip = text[:72] + ("…" if len(text) > 72 else "")
    return f"¶{para.index + 1} — \"{snip}\""


def _snip(text: str, limit: int = 80) -> str:
    text = text.strip()
    return text[:limit] + ("…" if len(text) > limit else "")


def render_annotations(
    comments:  list[Comment],
    changes:   list[Change],
    paras:     list[Paragraph],
    threshold: int,
    docx_name: str,
    verbose:   bool,
) -> str:
    """
    Match every comment and tracked change to its best paragraph and return
    a Markdown string for the review section.  The source document is never
    touched; this string is simply appended after a separator.
    """
    lines: list[str] = []
    unmatched: list[str] = []

    c_count = 0
    ch_count = 0

    lines.append(f"\n\n---\n")
    lines.append(f"## Review annotations\n")
    lines.append(
        f"*Source: `{docx_name}` · {_date.today()} · match threshold {threshold}%*\n"
    )

    # ── Comments ──────────────────────────────────────────────────────────────
    comment_blocks: list[str] = []

    for c in comments:
        para, score = best_paragraph(c.anchor, paras, threshold)

        if verbose:
            status = f"para {para.index + 1}" if para else "UNMATCHED"
            print(f"  comment @{c.author} ({score}%) → {status}: {c.body[:60]}")

        if para is None:
            unmatched.append(
                f"**[?C] Comment** — @{c.author}"
                + (f", {c.date}" if c.date else "")
                + f" (score {score}%)\n"
                f"Anchor: \"{_snip(c.anchor)}\"\n\n"
                f"{c.body}"
            )
            continue

        c_count += 1
        block = (
            f"**[C{c_count}]** @{c.author}"
            + (f" · {c.date}" if c.date else "")
            + f" · {score}%\n\n"
            f"> {_para_locator(para)}\n"
        )
        if c.anchor:
            block += f"> Anchor: \"{_snip(c.anchor)}\"\n"
        block += f"\n{c.body}"
        comment_blocks.append(block)

    if comment_blocks:
        lines.append("\n### Comments\n")
        lines.append("\n\n---\n\n".join(comment_blocks))

    # ── Tracked changes ───────────────────────────────────────────────────────
    change_blocks: list[str] = []

    for ch in changes:
        # Context (the full visible paragraph from docx) is the best match signal;
        # the changed text itself is the fallback when context is empty.
        query = ch.context if ch.context.strip() else (ch.old or ch.new)
        para, score = best_paragraph(query, paras, threshold)

        if verbose:
            status = f"para {para.index + 1}" if para else "UNMATCHED"
            detail = f"{ch.old!r:.40} → {ch.new!r:.40}" if ch.kind == "substitute" else repr(ch.old or ch.new)[:60]
            print(f"  {ch.kind} @{ch.author} ({score}%) → {status}: {detail}")

        kind_label = {"insert": "Insert", "delete": "Delete", "substitute": "Substitute"}[ch.kind]

        if ch.kind == "delete":
            change_display = f"~~{ch.old.strip()}~~"
        elif ch.kind == "insert":
            change_display = f"**{ch.new.strip()}** *(insert)*"
        else:
            change_display = f"~~{ch.old.strip()}~~ → **{ch.new.strip()}**"

        if para is None:
            unmatched.append(
                f"**[?{kind_label[0]}] {kind_label}** — @{ch.author}"
                + (f", {ch.date}" if ch.date else "")
                + f" (score {score}%)\n\n"
                f"{change_display}"
            )
            continue

        ch_count += 1
        block = (
            f"**[{kind_label[0]}{ch_count}]** @{ch.author}"
            + (f" · {ch.date}" if ch.date else "")
            + f" · {score}% · *{ch.kind}*\n\n"
            f"> {_para_locator(para)}\n\n"
            f"{change_display}"
        )
        change_blocks.append(block)

    if change_blocks:
        lines.append("\n\n### Tracked changes\n")
        lines.append("\n\n---\n\n".join(change_blocks))

    # ── Unmatched ─────────────────────────────────────────────────────────────
    if unmatched:
        lines.append(f"\n\n### Unmatched (below {threshold}%)\n")
        lines.append("\n\n---\n\n".join(unmatched))

    return "\n".join(lines) + "\n"


# ── Processing ────────────────────────────────────────────────────────────────


def process(
    docx_path: Path,
    md_path:   Path,
    out_path:  Path,
    threshold: int,
    verbose:   bool,
) -> None:
    md       = md_path.read_text(encoding="utf-8")
    fm       = parse_frontmatter(md)
    acronyms = build_acronym_map(fm)
    paras    = split_paragraphs(md, acronyms)

    comments, changes = parse_docx(docx_path)

    if verbose:
        print(f"Parsed {len(comments)} comment(s), {len(changes)} tracked change(s).")
        print(f"Markdown: {len(paras)} paragraph(s) available for matching.")

    section = render_annotations(
        comments, changes, paras, threshold, docx_path.name, verbose
    )

    # The source markdown is passed through unchanged; annotations follow the separator.
    out_path.write_text(md.rstrip() + section, encoding="utf-8")
    print(f"Written → {out_path}")


# ── CLI ───────────────────────────────────────────────────────────────────────


def main() -> None:
    ap = argparse.ArgumentParser(
        description="Extract Word comments/tracked changes and append as a "
                    "review section to the Markdown source (source is never modified)."
    )
    ap.add_argument("docx",     type=Path, help=".docx file with comments / tracked changes")
    ap.add_argument("markdown", type=Path, help="source .md file")
    ap.add_argument(
        "-o", "--output", type=Path, default=None,
        help="output .md path (default: <source>_annotated.md)",
    )
    ap.add_argument(
        "--threshold", type=int, default=70,
        help="minimum fuzzy-match score 0–100 (default: 70)",
    )
    ap.add_argument("-v", "--verbose", action="store_true")
    args = ap.parse_args()

    if not args.docx.exists():
        sys.exit(f"File not found: {args.docx}")
    if not args.markdown.exists():
        sys.exit(f"File not found: {args.markdown}")

    out = args.output or args.markdown.with_stem(args.markdown.stem + "_annotated")
    process(args.docx, args.markdown, out, args.threshold, args.verbose)


if __name__ == "__main__":
    main()
