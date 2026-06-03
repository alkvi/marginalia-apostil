#!/usr/bin/env python3
"""
apostil.py — carry unresolved review annotations back into a .docx file.

Annotations still present in the _annotated.md file are treated as unresolved.
Delete a block from that file to mark it resolved before running this script.

Usage:
    python apostil.py annotated.md new.docx [-o commented.docx] [-v]

Workflow:
    panrun manuscript.md → manuscript_v2.docx
    python apostil.py manuscript_annotated.md manuscript_v2.docx

Requirements:
    pip install lxml "thefuzz[speedup]"
"""

from __future__ import annotations

import argparse
import copy
import re
import sys
import zipfile
from dataclasses import dataclass
from datetime import date as _date
from io import BytesIO
from pathlib import Path
from typing import Optional

try:
    from lxml import etree
except ImportError:
    sys.exit("Missing dependency: pip install lxml")

try:
    from thefuzz import fuzz
except ImportError:
    sys.exit("Missing dependency: pip install 'thefuzz[speedup]'")


W            = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS       = "http://www.w3.org/XML/1998/namespace"
REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
CT_COMMENTS  = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
CT_NS        = "http://schemas.openxmlformats.org/package/2006/content-types"


# ── Annotation dataclass ──────────────────────────────────────────────────────


@dataclass
class Annotation:
    kind:   str    # "comment" | "delete" | "insert" | "substitute"
    author: str
    date:   str    # ISO date string or ""
    anchor: str    # text to find in the new docx; determines where to place the annotation
    body:   str    # text of the Word comment to inject
    old:    str = ""
    new:    str = ""


# ── Parsing the _annotated.md review section ──────────────────────────────────


# **[C1]** @Author · 2024-06-01 · 94% [· *kind*]
_MATCHED_HDR = re.compile(
    r'\*\*\[([A-Z?]+\d*)\]\*\*\s+@([^·\n]+?)(?:\s*·\s*(\d{4}-\d{2}-\d{2}))?\s*·\s*\d+%'
    r'(?:\s*·\s*\*([^*\n]+)\*)?'
)
# **[?C] Comment** — @Author[, date]   (text like " Comment" may follow the ] inside the **)
_UNMATCHED_HDR = re.compile(
    r'\*\*\[\?[A-Z][^\]]*\][^\*]*\*\*\s+[—\-]+\s+@([^,\n(]+)(?:,\s*(\d{4}-\d{2}-\d{2}))?'
)
_ANCHOR_RE  = re.compile(r'^>\s*Anchor:\s*"([^"]*)"', re.MULTILINE)
_DELETE_RE  = re.compile(r'~~([^~]+)~~(?!\s*→)')
_INSERT_RE  = re.compile(r'\*\*([^*]+)\*\*\s*\*\(insert\)\*')
_SUBST_RE   = re.compile(r'~~([^~]+)~~\s*→\s*\*\*([^*]+)\*\*')
_PARA_QUOTE = re.compile(r'^>\s*¶\d+\s*[—\-]+\s*"([^"…\n]{10,})', re.MULTILINE)


def parse_annotations(md: str) -> list[Annotation]:
    """Extract all annotation blocks remaining in the ## Review annotations section."""
    m = re.search(r'^## Review annotations\s*$', md, re.MULTILINE)
    if not m:
        return []

    section = md[m.start():]
    # Split by horizontal rules; skip the very first block (the section header itself)
    blocks = re.split(r'\n---\n', section)[1:]

    result: list[Annotation] = []
    for raw in blocks:
        block = raw.strip()
        if not block:
            continue
        # A block may start with a ### sub-heading — strip it and keep the rest
        block = re.sub(r'^#{1,6}[^\n]*\n', '', block, count=1).strip()
        if not block:
            continue
        ann = _parse_block(block)
        if ann:
            result.append(ann)
    return result


def _parse_block(block: str) -> Optional[Annotation]:
    hdr = _MATCHED_HDR.search(block)
    if hdr:
        ann_id  = hdr.group(1)
        author  = hdr.group(2).strip()
        date    = (hdr.group(3) or "").strip()
        kind_kw = (hdr.group(4) or "").strip().lower()
        rest    = block[hdr.end():].strip()
        return _build(ann_id, author, date, kind_kw, rest)

    hdr = _UNMATCHED_HDR.search(block)
    if hdr:
        author = hdr.group(1).strip()
        date   = (hdr.group(2) or "").strip()
        raw_id = re.search(r'\[\?([A-Z])', block)
        ann_id = raw_id.group(1) if raw_id else "C"
        rest   = block[hdr.end():].strip()
        return _build(ann_id, author, date, "", rest)

    return None


def _build(ann_id: str, author: str, date: str, kind_kw: str, rest: str) -> Optional[Annotation]:
    prefix = ann_id.lstrip("?").rstrip("0123456789").upper()

    if kind_kw in ("delete", "deletion") or prefix == "D":
        kind = "delete"
    elif kind_kw in ("insert", "insertion") or prefix == "I":
        kind = "insert"
    elif kind_kw in ("substitute", "substitution") or prefix == "S":
        kind = "substitute"
    else:
        kind = "comment"

    # Anchor: explicit > Anchor: "..." line takes priority
    anchor = ""
    m = _ANCHOR_RE.search(rest)
    if m:
        anchor = m.group(1).strip()

    # Strip blockquote lines to isolate the body
    body_lines = [ln for ln in rest.splitlines() if not ln.startswith(">")]
    body = "\n".join(body_lines).strip()

    old = new = ""

    if kind == "substitute":
        m = _SUBST_RE.search(body)
        if m:
            old, new = m.group(1).strip(), m.group(2).strip()
        if not anchor:
            anchor = old
        body = f'[Suggested change: "{old}" → "{new}"]'

    elif kind == "delete":
        m = _DELETE_RE.search(body)
        if m:
            old = m.group(1).strip()
        if not anchor:
            anchor = old
        body = f'[Suggested deletion: "{old}"]'

    elif kind == "insert":
        m = _INSERT_RE.search(body)
        if m:
            new = m.group(1).strip()
        # For inserts the anchor is context: fall back to paragraph quote
        if not anchor:
            mq = _PARA_QUOTE.search(rest)
            if mq:
                anchor = mq.group(1).strip()
        if not anchor:
            anchor = new
        body = f'[Suggested insertion: "{new}"]'

    if not anchor and not body:
        return None

    # Fall back to paragraph quote as anchor if we still have nothing
    if not anchor:
        mq = _PARA_QUOTE.search(rest)
        if mq:
            anchor = mq.group(1).strip()

    return Annotation(kind=kind, author=author, date=date,
                      anchor=anchor, body=body, old=old, new=new)


# ── Docx paragraph/run model ──────────────────────────────────────────────────


@dataclass
class DocxRun:
    elem:       etree._Element
    text:       str
    para_start: int   # position of this run's first character in the paragraph text
    para_end:   int   # position one past the last character


@dataclass
class DocxParagraph:
    index: int
    elem:  etree._Element
    text:  str            # concatenated visible text of all runs
    runs:  list[DocxRun]


def extract_paragraphs(doc_root: etree._Element) -> list[DocxParagraph]:
    body = doc_root.find(f".//{{{W}}}body")
    paras: list[DocxParagraph] = []

    for para_elem in body.iter(f"{{{W}}}p"):
        runs: list[DocxRun] = []
        pos = 0

        for child in para_elem:
            tag = etree.QName(child).localname
            if tag == "r":
                _collect_run(child, runs, pos)
                pos = runs[-1].para_end if runs else pos
            elif tag in ("ins", "hyperlink"):
                for r in child.findall(f".//{{{W}}}r"):
                    _collect_run(r, runs, pos)
                    pos = runs[-1].para_end if runs else pos

        full_text = "".join(r.text for r in runs)
        if full_text.strip():
            paras.append(DocxParagraph(len(paras), para_elem, full_text, runs))

    return paras


def _collect_run(run_elem: etree._Element, runs: list[DocxRun], pos: int) -> None:
    text = "".join(
        (child.text or "")
        for child in run_elem
        if etree.QName(child).localname == "t"
    )
    if text:
        runs.append(DocxRun(run_elem, text, pos, pos + len(text)))


# ── Fuzzy matching ────────────────────────────────────────────────────────────


def best_paragraph(
    anchor: str, paras: list[DocxParagraph], threshold: int
) -> tuple[Optional[DocxParagraph], int]:
    if not anchor.strip():
        return None, 0
    q = anchor.lower()
    best_p, best_s = None, 0
    for p in paras:
        if len(p.text) < 4:
            continue
        s = fuzz.partial_ratio(q, p.text.lower())
        if s > best_s:
            best_s, best_p = s, p
    return (best_p, best_s) if best_s >= threshold else (None, best_s)


def find_span(anchor: str, para: DocxParagraph) -> Optional[tuple[int, int]]:
    """Literal / case-insensitive search for anchor in para.text."""
    if not anchor:
        return None
    i = para.text.find(anchor)
    if i != -1:
        return i, i + len(anchor)
    i = para.text.lower().find(anchor.lower())
    if i != -1:
        return i, i + len(anchor)
    return None


# ── Run splitting ─────────────────────────────────────────────────────────────


def _set_space_preserve(t_elem: etree._Element) -> None:
    text = t_elem.text or ""
    if text != text.strip():
        t_elem.set(f"{{{XML_NS}}}space", "preserve")


def _split_run(run: DocxRun, local_pos: int) -> tuple[etree._Element, etree._Element]:
    """Split run.elem at local_pos within its text. Returns (before_elem, after_elem)."""
    before = copy.deepcopy(run.elem)
    after  = copy.deepcopy(run.elem)

    for t in before.iter(f"{{{W}}}t"):
        t.text = run.text[:local_pos]
        _set_space_preserve(t)
        break
    for t in after.iter(f"{{{W}}}t"):
        t.text = run.text[local_pos:]
        _set_space_preserve(t)
        break

    return before, after


def _elem_index(parent: etree._Element, child: etree._Element) -> int:
    for i, c in enumerate(parent):
        if c is child:
            return i
    raise ValueError("child not found in parent")


def _resolve_anchor_runs(
    para: DocxParagraph,
    span_start: int,
    span_end: int,
) -> tuple[list[DocxRun], etree._Element]:
    """
    Split runs at span boundaries so that exactly the runs covering
    [span_start, span_end) are returned as 'anchor_runs'.

    Mutates para.elem and para.runs in place.
    Returns (anchor_runs, para.elem).
    """
    p = para.elem

    # Find runs that overlap with the span
    first_idx = last_idx = None
    for i, run in enumerate(para.runs):
        if run.para_end > span_start and run.para_start < span_end:
            if first_idx is None:
                first_idx = i
            last_idx = i

    if first_idx is None:
        return [], p

    # Split the first run if the span starts mid-run
    first = para.runs[first_idx]
    if span_start > first.para_start:
        local = span_start - first.para_start
        before_elem, after_elem = _split_run(first, local)

        idx = _elem_index(p, first.elem)
        p.remove(first.elem)
        p.insert(idx, after_elem)
        p.insert(idx, before_elem)

        before_run = DocxRun(before_elem, first.text[:local], first.para_start, span_start)
        after_run  = DocxRun(after_elem,  first.text[local:], span_start, first.para_end)
        para.runs[first_idx:first_idx+1] = [before_run, after_run]
        first_idx += 1
        if last_idx >= first_idx - 1:
            last_idx += 1

    # Split the last run if the span ends mid-run
    last = para.runs[last_idx]
    if span_end < last.para_end:
        local = span_end - last.para_start
        before_elem, after_elem = _split_run(last, local)

        idx = _elem_index(p, last.elem)
        p.remove(last.elem)
        p.insert(idx, after_elem)
        p.insert(idx, before_elem)

        before_run = DocxRun(before_elem, last.text[:local], last.para_start, span_end)
        after_run  = DocxRun(after_elem,  last.text[local:], span_end, last.para_end)
        para.runs[last_idx:last_idx+1] = [before_run, after_run]

    return para.runs[first_idx : last_idx + 1], p


# ── Word XML element constructors ─────────────────────────────────────────────


def _comment_range_start(cid: int) -> etree._Element:
    e = etree.Element(f"{{{W}}}commentRangeStart")
    e.set(f"{{{W}}}id", str(cid))
    return e


def _comment_range_end(cid: int) -> etree._Element:
    e = etree.Element(f"{{{W}}}commentRangeEnd")
    e.set(f"{{{W}}}id", str(cid))
    return e


def _comment_ref_run(cid: int) -> etree._Element:
    r = etree.Element(f"{{{W}}}r")
    rpr = etree.SubElement(r, f"{{{W}}}rPr")
    style = etree.SubElement(rpr, f"{{{W}}}rStyle")
    style.set(f"{{{W}}}val", "CommentReference")
    ref = etree.SubElement(r, f"{{{W}}}commentReference")
    ref.set(f"{{{W}}}id", str(cid))
    return r


def _comment_elem(cid: int, author: str, date: str, body: str) -> etree._Element:
    date_str = date if date else _date.today().isoformat()
    c = etree.Element(f"{{{W}}}comment")
    c.set(f"{{{W}}}id", str(cid))
    c.set(f"{{{W}}}author", author)
    c.set(f"{{{W}}}date", f"{date_str}T00:00:00Z")
    p = etree.SubElement(c, f"{{{W}}}p")
    r = etree.SubElement(p, f"{{{W}}}r")
    t = etree.SubElement(r, f"{{{W}}}t")
    t.text = body
    _set_space_preserve(t)
    return c


# ── Comment injection ─────────────────────────────────────────────────────────


def inject_comment(
    para:       DocxParagraph,
    span:       Optional[tuple[int, int]],
    ann:        Annotation,
    comment_id: int,
) -> None:
    """
    Wrap the anchor span in para with Word comment markers.
    If no span, place a point comment at the end of the paragraph.
    Mutates para.elem in place.
    """
    p = para.elem

    if span is None:
        # Point comment: no text to anchor — insert markers at paragraph end
        p.append(_comment_range_start(comment_id))
        p.append(_comment_range_end(comment_id))
        p.append(_comment_ref_run(comment_id))
        return

    anchor_runs, _ = _resolve_anchor_runs(para, span[0], span[1])

    if not anchor_runs:
        p.append(_comment_range_start(comment_id))
        p.append(_comment_range_end(comment_id))
        p.append(_comment_ref_run(comment_id))
        return

    first_run_elem = anchor_runs[0].elem
    last_run_elem  = anchor_runs[-1].elem

    idx = _elem_index(p, first_run_elem)
    p.insert(idx, _comment_range_start(comment_id))

    idx = _elem_index(p, last_run_elem)
    p.insert(idx + 1, _comment_ref_run(comment_id))
    p.insert(idx + 1, _comment_range_end(comment_id))


# ── Docx zip manipulation ─────────────────────────────────────────────────────


def _load_or_create_comments(zf: zipfile.ZipFile) -> tuple[etree._Element, int]:
    """Return (comments_root_elem, next_free_id)."""
    if "word/comments.xml" in zf.namelist():
        root = etree.fromstring(zf.read("word/comments.xml"))
        existing_ids = [
            int(c.get(f"{{{W}}}id", -1))
            for c in root.findall(f"{{{W}}}comment")
        ]
        next_id = max(existing_ids, default=-1) + 1
    else:
        root = etree.Element(f"{{{W}}}comments", nsmap={"w": W})
        next_id = 0
    return root, next_id


def _update_rels(rels_bytes: bytes) -> bytes:
    root = etree.fromstring(rels_bytes)
    for rel in root:
        if rel.get("Type") == REL_COMMENTS:
            return rels_bytes  # already present

    existing_ids = {rel.get("Id", "") for rel in root}
    rid = "rComments"
    n = 1
    while rid in existing_ids:
        rid = f"rComments{n}"
        n += 1

    rel = etree.SubElement(root, "Relationship")
    rel.set("Id", rid)
    rel.set("Type", REL_COMMENTS)
    rel.set("Target", "comments.xml")

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _update_content_types(ct_bytes: bytes) -> bytes:
    root = etree.fromstring(ct_bytes)
    for override in root:
        if "comments" in override.get("PartName", "").lower():
            return ct_bytes  # already present

    override = etree.SubElement(root, f"{{{CT_NS}}}Override")
    override.set("PartName", "/word/comments.xml")
    override.set("ContentType", CT_COMMENTS)

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def write_docx(
    src_path:      Path,
    dst_path:      Path,
    doc_root:      etree._Element,
    comments_root: etree._Element,
) -> None:
    """Write a new docx based on src_path with updated document.xml and comments.xml."""
    buf = BytesIO()
    with zipfile.ZipFile(src_path, "r") as zin, \
         zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:

        src_names = set(zin.namelist())
        wrote_comments = False

        for item in zin.infolist():
            name = item.filename
            if name == "word/document.xml":
                data = etree.tostring(
                    doc_root, xml_declaration=True, encoding="UTF-8", standalone=True
                )
            elif name == "word/comments.xml":
                data = etree.tostring(
                    comments_root, xml_declaration=True, encoding="UTF-8", standalone=True
                )
                wrote_comments = True
            elif name == "word/_rels/document.xml.rels":
                data = _update_rels(zin.read(name))
            elif name == "[Content_Types].xml":
                data = _update_content_types(zin.read(name))
            else:
                data = zin.read(name)
            zout.writestr(item, data)

        if not wrote_comments:
            zout.writestr(
                "word/comments.xml",
                etree.tostring(
                    comments_root, xml_declaration=True, encoding="UTF-8", standalone=True
                ),
            )

    dst_path.write_bytes(buf.getvalue())


# ── Main processing ───────────────────────────────────────────────────────────


def process(
    annotated_md: Path,
    docx_path:    Path,
    out_path:     Path,
    threshold:    int,
    verbose:      bool,
) -> None:
    md = annotated_md.read_text(encoding="utf-8")
    annotations = parse_annotations(md)

    if not annotations:
        print("No annotations found in the review section — nothing to inject.")
        return

    if verbose:
        print(f"Found {len(annotations)} annotation(s) to carry forward.")

    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_root      = etree.fromstring(zf.read("word/document.xml"))
        comments_root, next_id = _load_or_create_comments(zf)

    paras = extract_paragraphs(doc_root)

    if verbose:
        print(f"Docx has {len(paras)} matchable paragraph(s).")

    injected  = 0
    unmatched = 0

    for ann in annotations:
        para, score = best_paragraph(ann.anchor, paras, threshold)

        if para is None:
            print(f"  UNMATCHED ({score}%) @{ann.author} [{ann.kind}]: {ann.anchor[:60]!r}")
            unmatched += 1
            continue

        span = find_span(ann.anchor, para)

        if verbose:
            status = f"span {span}" if span else "para-end"
            print(
                f"  ({score}%) @{ann.author} [{ann.kind}] → ¶{para.index+1} {status}: "
                f"{ann.anchor[:50]!r}"
            )

        inject_comment(para, span, ann, next_id)
        comments_root.append(_comment_elem(next_id, ann.author, ann.date, ann.body))
        next_id += 1
        injected += 1

    write_docx(docx_path, out_path, doc_root, comments_root)
    print(f"Written → {out_path}")
    print(f"{injected} annotation(s) injected, {unmatched} unmatched.")


# ── CLI ───────────────────────────────────────────────────────────────────────


def main() -> None:
    ap = argparse.ArgumentParser(
        description="Inject unresolved review annotations from an _annotated.md "
                    "file into a new .docx as Word comments."
    )
    ap.add_argument("annotated_md", type=Path,
                    help="_annotated.md file produced by marginalia.py")
    ap.add_argument("docx", type=Path,
                    help="freshly-generated .docx to inject comments into")
    ap.add_argument("-o", "--output", type=Path, default=None,
                    help="output .docx path (default: <docx>_commented.docx)")
    ap.add_argument("--threshold", type=int, default=70,
                    help="minimum fuzzy-match score 0–100 (default: 70)")
    ap.add_argument("-v", "--verbose", action="store_true")
    args = ap.parse_args()

    if not args.annotated_md.exists():
        sys.exit(f"File not found: {args.annotated_md}")
    if not args.docx.exists():
        sys.exit(f"File not found: {args.docx}")

    out = args.output or args.docx.with_stem(args.docx.stem + "_commented")
    process(args.annotated_md, args.docx, out, args.threshold, args.verbose)


if __name__ == "__main__":
    main()
