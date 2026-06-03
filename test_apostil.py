"""
Tests for apostil.py.
Builds synthetic .docx files in memory, runs the injector, inspects the output XML.
"""
import io
import textwrap
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from apostil import (
    Annotation,
    DocxParagraph,
    DocxRun,
    _build,
    _resolve_anchor_runs,
    _split_run,
    extract_paragraphs,
    find_span,
    inject_comment,
    best_paragraph,
    parse_annotations,
    process,
)

W   = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"


# ── Docx builder helpers ──────────────────────────────────────────────────────


def _wrap_doc(body_xml: str) -> bytes:
    xml = (
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<w:document xmlns:w="{W}"><w:body>{body_xml}</w:body></w:document>'
    )
    return xml.encode()


def _para(*texts: str) -> str:
    runs = "".join(
        f'<w:r><w:t xml:space="preserve">{t}</w:t></w:r>' for t in texts
    )
    return f"<w:p>{runs}</w:p>"


def _make_docx(doc_xml: str, comments_xml: str = "") -> bytes:
    CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
    REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            f'<?xml version="1.0"?>'
            f'<Types xmlns="{CT_NS}">'
            f'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            f'<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            f"</Types>",
        )
        zf.writestr(
            "word/_rels/document.xml.rels",
            f'<?xml version="1.0"?>'
            f'<Relationships xmlns="{REL_NS}">'
            f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            f"</Relationships>",
        )
        zf.writestr(
            "word/document.xml",
            f'<?xml version="1.0" encoding="UTF-8"?>'
            f'<w:document xmlns:w="{W}"><w:body>{doc_xml}</w:body></w:document>',
        )
        if comments_xml:
            zf.writestr(
                "word/comments.xml",
                f'<?xml version="1.0" encoding="UTF-8"?>'
                f'<w:comments xmlns:w="{W}">{comments_xml}</w:comments>',
            )
    return buf.getvalue()


def _read_xml(docx_bytes: bytes, member: str) -> etree._Element:
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as zf:
        return etree.fromstring(zf.read(member))


def _text_of(elem: etree._Element) -> str:
    return "".join(t.text or "" for t in elem.iter(f"{{{W}}}t"))


# ── parse_annotations ─────────────────────────────────────────────────────────


def test_parse_comment_annotation():
    md = textwrap.dedent("""\
        Some source text.

        ---

        ## Review annotations

        *Source: `review.docx` · 2026-06-03 · match threshold 70%*

        ---

        ### Comments

        ---

        **[C1]** @Alice · 2024-06-01 · 94%

        > ¶12 — "Patients with resting-state networks were assessed…"
        > Anchor: "resting-state networks"

        Consider rephrasing.
    """)
    anns = parse_annotations(md)
    assert len(anns) == 1
    a = anns[0]
    assert a.kind == "comment"
    assert a.author == "Alice"
    assert a.date == "2024-06-01"
    assert a.anchor == "resting-state networks"
    assert "Consider rephrasing" in a.body


def test_parse_delete_annotation():
    md = textwrap.dedent("""\
        Source.

        ---

        ## Review annotations

        *Source: `r.docx` · 2026-06-03 · match threshold 70%*

        ---

        ### Tracked changes

        ---

        **[D1]** @Bob · 2024-06-01 · 87% · *delete*

        > ¶7 — "The results were very significant…"

        ~~very~~
    """)
    anns = parse_annotations(md)
    assert len(anns) == 1
    a = anns[0]
    assert a.kind == "delete"
    assert a.author == "Bob"
    assert a.old == "very"
    assert "Suggested deletion" in a.body
    assert a.anchor == "very"


def test_parse_substitute_annotation():
    md = textwrap.dedent("""\
        Source.

        ---

        ## Review annotations

        *x*

        ---

        **[S1]** @Carol · 2024-06-01 · 91% · *substitute*

        > ¶5 — "All patients showed significant improvement…"

        ~~patients~~ → **participants**
    """)
    anns = parse_annotations(md)
    assert len(anns) == 1
    a = anns[0]
    assert a.kind == "substitute"
    assert a.old == "patients"
    assert a.new == "participants"
    assert a.anchor == "patients"


def test_parse_multiple_annotations():
    md = textwrap.dedent("""\
        Source.

        ---

        ## Review annotations

        *x*

        ---

        **[C1]** @Alice · 2024-06-01 · 94%

        > ¶1 — "First paragraph text."
        > Anchor: "First paragraph"

        Comment one.

        ---

        **[D1]** @Bob · 2024-06-01 · 87% · *delete*

        > ¶2 — "Second paragraph text."

        ~~very~~
    """)
    anns = parse_annotations(md)
    assert len(anns) == 2
    assert anns[0].kind == "comment"
    assert anns[1].kind == "delete"


def test_parse_unmatched_annotation():
    md = textwrap.dedent("""\
        Source.

        ---

        ## Review annotations

        *x*

        ---

        ### Unmatched (below 70%)

        ---

        **[?C] Comment** — @Eve, 2024-06-01 (score 45%)
        Anchor: "something unmatched"

        This is the comment.
    """)
    anns = parse_annotations(md)
    assert len(anns) == 1
    assert anns[0].author == "Eve"
    assert "This is the comment" in anns[0].body


def test_parse_empty_section():
    md = "Just source text without any review section.\n"
    assert parse_annotations(md) == []


# ── extract_paragraphs ────────────────────────────────────────────────────────


def test_extract_single_run_paragraph():
    doc_xml = _para("Hello world")
    root = etree.fromstring(_wrap_doc(doc_xml))
    paras = extract_paragraphs(root)
    assert len(paras) == 1
    assert paras[0].text == "Hello world"
    assert len(paras[0].runs) == 1


def test_extract_multi_run_paragraph():
    doc_xml = _para("Hello ", "world", " here")
    root = etree.fromstring(_wrap_doc(doc_xml))
    paras = extract_paragraphs(root)
    assert paras[0].text == "Hello world here"
    assert len(paras[0].runs) == 3
    assert paras[0].runs[0].para_start == 0
    assert paras[0].runs[0].para_end == 6
    assert paras[0].runs[1].para_start == 6
    assert paras[0].runs[1].para_end == 11


def test_extract_multiple_paragraphs():
    doc_xml = _para("First paragraph.") + _para("Second paragraph.")
    root = etree.fromstring(_wrap_doc(doc_xml))
    paras = extract_paragraphs(root)
    assert len(paras) == 2
    assert paras[0].text == "First paragraph."
    assert paras[1].text == "Second paragraph."
    assert paras[1].index == 1


# ── find_span ─────────────────────────────────────────────────────────────────


def test_find_span_exact():
    para = DocxParagraph(0, None, "Patients with resting-state networks.", [])
    assert find_span("resting-state", para) == (14, 27)


def test_find_span_case_insensitive():
    para = DocxParagraph(0, None, "Patients with Resting-State Networks.", [])
    assert find_span("resting-state", para) == (14, 27)


def test_find_span_missing():
    para = DocxParagraph(0, None, "Something else entirely.", [])
    assert find_span("resting-state", para) is None


# ── _split_run ────────────────────────────────────────────────────────────────


def test_split_run_mid_text():
    elem = etree.fromstring(f'<w:r xmlns:w="{W}"><w:t xml:space="preserve">Hello world</w:t></w:r>')
    run = DocxRun(elem, "Hello world", 0, 11)
    before, after = _split_run(run, 5)
    assert _text_of(before) == "Hello"
    assert _text_of(after) == " world"


def test_split_run_preserves_space_attribute():
    elem = etree.fromstring(f'<w:r xmlns:w="{W}"><w:t xml:space="preserve"> leading space</w:t></w:r>')
    run = DocxRun(elem, " leading space", 0, 14)
    before, after = _split_run(run, 0)
    # before gets "", after gets " leading space" — space-preserve on after
    after_t = after.find(f"{{{W}}}t")
    assert after_t.get(f"{{{XML_NS}}}space") == "preserve"


# ── _resolve_anchor_runs ──────────────────────────────────────────────────────


def test_resolve_single_run_exact():
    """Anchor matches a single run exactly — no splitting needed."""
    doc_xml = _para("Hello ", "world", " bye")
    root = etree.fromstring(_wrap_doc(doc_xml))
    paras = extract_paragraphs(root)
    para = paras[0]
    # "world" is at positions 6-11
    anchor_runs, _ = _resolve_anchor_runs(para, 6, 11)
    assert len(anchor_runs) == 1
    assert anchor_runs[0].text == "world"


def test_resolve_splits_first_run():
    """Anchor starts mid-run; first run should be split."""
    doc_xml = _para("Hello world bye")
    root = etree.fromstring(_wrap_doc(doc_xml))
    paras = extract_paragraphs(root)
    para = paras[0]
    # Anchor "world" at (6, 11) in a single run "Hello world bye"
    anchor_runs, _ = _resolve_anchor_runs(para, 6, 11)
    assert len(anchor_runs) == 1
    assert anchor_runs[0].text == "world"
    # Three runs now: "Hello ", "world", " bye"
    assert len(para.runs) == 3


def test_resolve_splits_last_run():
    """Anchor ends mid-run; last run should be split."""
    doc_xml = _para("Prefix ", "anchor-end rest")
    root = etree.fromstring(_wrap_doc(doc_xml))
    paras = extract_paragraphs(root)
    para = paras[0]
    # "anchor-end" at (7, 17)
    anchor_runs, _ = _resolve_anchor_runs(para, 7, 17)
    assert len(anchor_runs) == 1
    assert anchor_runs[0].text == "anchor-end"


def test_resolve_multi_run_anchor():
    """Anchor spans two runs."""
    doc_xml = _para("The quick ", "brown fox")
    root = etree.fromstring(_wrap_doc(doc_xml))
    paras = extract_paragraphs(root)
    para = paras[0]
    # "quick brown" at (4, 15) spans both runs
    anchor_runs, _ = _resolve_anchor_runs(para, 4, 15)
    assert len(anchor_runs) == 2
    combined = "".join(r.text for r in anchor_runs)
    assert combined == "quick brown"


# ── inject_comment ────────────────────────────────────────────────────────────


def _para_elem(*texts: str) -> etree._Element:
    """Build a <w:p> element with one run per text."""
    p = etree.Element(f"{{{W}}}p")
    for t in texts:
        r = etree.SubElement(p, f"{{{W}}}r")
        t_elem = etree.SubElement(r, f"{{{W}}}t")
        t_elem.text = t
        t_elem.set(f"{{{XML_NS}}}space", "preserve")
    return p


def _make_para_with_elem(*texts: str) -> DocxParagraph:
    p_elem = _para_elem(*texts)
    full = "".join(texts)
    runs = []
    pos = 0
    for r in p_elem.findall(f"{{{W}}}r"):
        t = r.find(f"{{{W}}}t").text or ""
        runs.append(DocxRun(r, t, pos, pos + len(t)))
        pos += len(t)
    return DocxParagraph(0, p_elem, full, runs)


def _tags(elem: etree._Element) -> list[str]:
    return [etree.QName(c).localname for c in elem]


def test_inject_comment_with_anchor():
    ann = Annotation("comment", "Alice", "2024-06-01", "world", "Nice word.")
    para = _make_para_with_elem("Hello world bye")
    span = find_span("world", para)
    inject_comment(para, span, ann, comment_id=0)

    tags = _tags(para.elem)
    assert "commentRangeStart" in tags
    assert "commentRangeEnd"   in tags
    assert "r" in tags

    # The commentRangeStart must come before the anchor text
    start_idx = tags.index("commentRangeStart")
    end_idx   = tags.index("commentRangeEnd")
    assert start_idx < end_idx

    # Check comment id
    start_elem = para.elem.find(f"{{{W}}}commentRangeStart")
    assert start_elem.get(f"{{{W}}}id") == "0"


def test_inject_comment_no_span():
    """When anchor can't be found, a point comment is placed at paragraph end."""
    ann = Annotation("comment", "Bob", "2024-06-01", "nothere", "A comment.")
    para = _make_para_with_elem("Some text here.")
    inject_comment(para, None, ann, comment_id=1)

    tags = _tags(para.elem)
    assert "commentRangeStart" in tags
    assert "commentRangeEnd"   in tags


def test_inject_preserves_surrounding_text():
    ann = Annotation("comment", "Alice", "2024-06-01", "world", "Nice word.")
    para = _make_para_with_elem("Hello world bye")
    span = find_span("world", para)
    inject_comment(para, span, ann, comment_id=0)

    # All original text should still be present in the paragraph
    all_t = "".join(t.text or "" for t in para.elem.iter(f"{{{W}}}t"))
    assert "Hello " in all_t
    assert "world"  in all_t
    assert "bye"    in all_t


# ── Full pipeline ─────────────────────────────────────────────────────────────


def test_full_pipeline_comment_injected(tmp_path):
    """End-to-end: comment with matching anchor → appears in output docx XML."""
    annotated_md = textwrap.dedent("""\
        Patients with resting-state networks were assessed.

        ---

        ## Review annotations

        *Source: `r.docx` · 2026-06-03 · match threshold 70%*

        ---

        **[C1]** @Alice · 2024-06-01 · 94%

        > ¶1 — "Patients with resting-state networks…"
        > Anchor: "resting-state"

        Consider rephrasing.
    """)
    md_path = tmp_path / "annotated.md"
    md_path.write_text(annotated_md)

    docx_bytes = _make_docx(_para("Patients with resting-state networks were assessed."))
    docx_path = tmp_path / "new.docx"
    docx_path.write_bytes(docx_bytes)
    out_path = tmp_path / "out.docx"

    process(md_path, docx_path, out_path, threshold=60, verbose=False)

    assert out_path.exists()

    # Check comments.xml was created and has our comment
    with zipfile.ZipFile(out_path) as zf:
        assert "word/comments.xml" in zf.namelist()
        comments_root = etree.fromstring(zf.read("word/comments.xml"))

    comments = comments_root.findall(f"{{{W}}}comment")
    assert len(comments) == 1
    assert comments[0].get(f"{{{W}}}author") == "Alice"
    body_text = "".join(t.text or "" for t in comments[0].iter(f"{{{W}}}t"))
    assert "Consider rephrasing" in body_text


def test_full_pipeline_comment_range_in_document(tmp_path):
    """The injected comment markers appear in document.xml around the anchor."""
    annotated_md = textwrap.dedent("""\
        Results were significant.

        ---

        ## Review annotations

        *x*

        ---

        **[C1]** @Bob · 2024-06-01 · 90%

        > ¶1 — "Results were significant."
        > Anchor: "significant"

        Needs a citation.
    """)
    md_path = tmp_path / "annotated.md"
    md_path.write_text(annotated_md)

    docx_path = tmp_path / "new.docx"
    docx_path.write_bytes(_make_docx(_para("Results were significant.")))
    out_path = tmp_path / "out.docx"

    process(md_path, docx_path, out_path, threshold=60, verbose=False)

    with zipfile.ZipFile(out_path) as zf:
        doc_root = etree.fromstring(zf.read("word/document.xml"))

    # document.xml must contain commentRangeStart and commentRangeEnd
    starts = doc_root.findall(f".//{{{W}}}commentRangeStart")
    ends   = doc_root.findall(f".//{{{W}}}commentRangeEnd")
    assert len(starts) == 1
    assert len(ends)   == 1
    # The text "significant" must still exist in the document
    all_text = "".join(t.text or "" for t in doc_root.iter(f"{{{W}}}t"))
    assert "significant" in all_text


def test_full_pipeline_rels_updated(tmp_path):
    """The comments relationship is added to document.xml.rels."""
    annotated_md = textwrap.dedent("""\
        Text.

        ---

        ## Review annotations

        *x*

        ---

        **[C1]** @Alice · 2024-06-01 · 90%

        > ¶1 — "Text."
        > Anchor: "Text"

        A comment.
    """)
    md_path = tmp_path / "annotated.md"
    md_path.write_text(annotated_md)

    docx_path = tmp_path / "new.docx"
    docx_path.write_bytes(_make_docx(_para("Text.")))
    out_path = tmp_path / "out.docx"

    process(md_path, docx_path, out_path, threshold=60, verbose=False)

    REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
    with zipfile.ZipFile(out_path) as zf:
        rels_root = etree.fromstring(zf.read("word/_rels/document.xml.rels"))

    types = [rel.get("Type") for rel in rels_root]
    assert REL_COMMENTS in types


def test_full_pipeline_delete_becomes_comment(tmp_path):
    """Tracked deletion is injected as a Word comment with a [Suggested deletion] label."""
    annotated_md = textwrap.dedent("""\
        Data was very significant.

        ---

        ## Review annotations

        *x*

        ---

        **[D1]** @Bob · 2024-06-01 · 87% · *delete*

        > ¶1 — "Data was very significant."

        ~~very~~
    """)
    md_path = tmp_path / "annotated.md"
    md_path.write_text(annotated_md)

    docx_path = tmp_path / "new.docx"
    docx_path.write_bytes(_make_docx(_para("Data was very significant.")))
    out_path = tmp_path / "out.docx"

    process(md_path, docx_path, out_path, threshold=60, verbose=False)

    with zipfile.ZipFile(out_path) as zf:
        comments_root = etree.fromstring(zf.read("word/comments.xml"))

    comments = comments_root.findall(f"{{{W}}}comment")
    assert len(comments) == 1
    body = "".join(t.text or "" for t in comments[0].iter(f"{{{W}}}t"))
    assert "Suggested deletion" in body
    assert "very" in body


def test_full_pipeline_no_annotations(tmp_path):
    """If the review section is absent or empty, nothing is injected."""
    md_path = tmp_path / "annotated.md"
    md_path.write_text("Just source text, no review section.\n")

    docx_path = tmp_path / "new.docx"
    docx_path.write_bytes(_make_docx(_para("Some content.")))
    out_path = tmp_path / "out.docx"

    process(md_path, docx_path, out_path, threshold=60, verbose=False)
    # No output docx should be created (process returns early)
    assert not out_path.exists()


def test_full_pipeline_existing_comments_preserved(tmp_path):
    """Existing comments in the docx are preserved; new ones are added with higher IDs."""
    existing_comment = (
        f'<w:comment xmlns:w="{W}" w:id="0" w:author="Existing" w:date="2024-01-01T00:00:00Z">'
        f'<w:p><w:r><w:t>Existing comment.</w:t></w:r></w:p>'
        f"</w:comment>"
    )
    annotated_md = textwrap.dedent("""\
        Text here.

        ---

        ## Review annotations

        *x*

        ---

        **[C1]** @Alice · 2024-06-01 · 90%

        > ¶1 — "Text here."
        > Anchor: "Text"

        New comment.
    """)
    md_path = tmp_path / "annotated.md"
    md_path.write_text(annotated_md)

    docx_path = tmp_path / "new.docx"
    docx_path.write_bytes(_make_docx(_para("Text here."), existing_comment))
    out_path = tmp_path / "out.docx"

    process(md_path, docx_path, out_path, threshold=60, verbose=False)

    with zipfile.ZipFile(out_path) as zf:
        comments_root = etree.fromstring(zf.read("word/comments.xml"))

    comments = comments_root.findall(f"{{{W}}}comment")
    assert len(comments) == 2
    ids = {int(c.get(f"{{{W}}}id")) for c in comments}
    assert 0 in ids  # existing
    assert 1 in ids  # new (next after 0)
