"""
Smoke tests — build minimal synthetic .docx files in memory and verify parsing
and annotation rendering without needing a real Word document.
"""
import io
import textwrap
import zipfile
from pathlib import Path

import pytest

from marginalia import (
    Change,
    Comment,
    Paragraph,
    build_acronym_map,
    best_paragraph,
    normalize,
    parse_docx,
    parse_frontmatter,
    render_annotations,
    split_paragraphs,
)

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# ── Minimal docx builder ──────────────────────────────────────────────────────


def _content_types() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )


def _wrap_document(inner: str) -> str:
    return (
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<w:document xmlns:w="{W}">'
        f"<w:body>{inner}</w:body>"
        f"</w:document>"
    )


def _wrap_comments(inner: str) -> str:
    return (
        f'<?xml version="1.0" encoding="UTF-8"?>'
        f'<w:comments xmlns:w="{W}">{inner}</w:comments>'
    )


def _docx_bytes(document_xml: str, comments_xml: str = "") -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("[Content_Types].xml", _content_types())
        zf.writestr("word/document.xml", _wrap_document(document_xml))
        if comments_xml:
            zf.writestr("word/comments.xml", _wrap_comments(comments_xml))
    return buf.getvalue()


def _save_docx(document_xml: str, comments_xml: str = "") -> Path:
    p = Path("/tmp/_smoke_test.docx")
    p.write_bytes(_docx_bytes(document_xml, comments_xml))
    return p


def _comment_body(cid: str, author: str, text: str) -> str:
    return (
        f'<w:comment w:id="{cid}" w:author="{author}" w:date="2024-06-01T00:00:00Z">'
        f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>'
        f"</w:comment>"
    )


def _para_with_comment(before: str, anchor: str, after: str, cid: str) -> str:
    return (
        f"<w:p>"
        f'<w:r><w:t xml:space="preserve">{before}</w:t></w:r>'
        f'<w:commentRangeStart w:id="{cid}"/>'
        f'<w:r><w:t xml:space="preserve">{anchor}</w:t></w:r>'
        f'<w:commentRangeEnd w:id="{cid}"/>'
        f'<w:r><w:t xml:space="preserve">{after}</w:t></w:r>'
        f"</w:p>"
    )


def _para_with_delete(before: str, deleted: str, after: str, did: str, author: str) -> str:
    return (
        f"<w:p>"
        f'<w:r><w:t xml:space="preserve">{before}</w:t></w:r>'
        f'<w:del w:id="{did}" w:author="{author}" w:date="2024-06-01T00:00:00Z">'
        f'<w:r><w:delText xml:space="preserve">{deleted}</w:delText></w:r>'
        f"</w:del>"
        f'<w:r><w:t xml:space="preserve">{after}</w:t></w:r>'
        f"</w:p>"
    )


def _para_with_insert(before: str, inserted: str, after: str, iid: str, author: str) -> str:
    return (
        f"<w:p>"
        f'<w:r><w:t xml:space="preserve">{before}</w:t></w:r>'
        f'<w:ins w:id="{iid}" w:author="{author}" w:date="2024-06-01T00:00:00Z">'
        f'<w:r><w:t xml:space="preserve">{inserted}</w:t></w:r>'
        f"</w:ins>"
        f'<w:r><w:t xml:space="preserve">{after}</w:t></w:r>'
        f"</w:p>"
    )


def _para_with_substitute(
    before: str, old: str, new: str, after: str,
    did: str, iid: str, author: str,
) -> str:
    return (
        f"<w:p>"
        f'<w:r><w:t xml:space="preserve">{before}</w:t></w:r>'
        f'<w:del w:id="{did}" w:author="{author}" w:date="2024-06-01T00:00:00Z">'
        f'<w:r><w:delText xml:space="preserve">{old}</w:delText></w:r>'
        f"</w:del>"
        f'<w:ins w:id="{iid}" w:author="{author}" w:date="2024-06-01T00:00:00Z">'
        f'<w:r><w:t xml:space="preserve">{new}</w:t></w:r>'
        f"</w:ins>"
        f'<w:r><w:t xml:space="preserve">{after}</w:t></w:r>'
        f"</w:p>"
    )


# ── DOCX parsing ──────────────────────────────────────────────────────────────


def test_comment_extraction():
    doc = _para_with_comment("Patients with ", "resting-state", " were included.", "1")
    cmt = _comment_body("1", "Alice", "Consider rephrasing.")
    path = _save_docx(doc, cmt)

    comments, changes = parse_docx(path)
    assert len(comments) == 1
    assert comments[0].author == "Alice"
    assert comments[0].anchor == "resting-state"
    assert comments[0].body == "Consider rephrasing."
    assert len(changes) == 0


def test_delete_extraction():
    doc = _para_with_delete("Data was ", "very ", "significant.", "1", "Bob")
    path = _save_docx(doc)

    _, changes = parse_docx(path)
    assert len(changes) == 1
    assert changes[0].kind == "delete"
    assert changes[0].author == "Bob"
    assert changes[0].old == "very "


def test_insert_extraction():
    doc = _para_with_insert("Results were ", "highly ", "significant.", "1", "Carol")
    path = _save_docx(doc)

    _, changes = parse_docx(path)
    assert len(changes) == 1
    assert changes[0].kind == "insert"
    assert changes[0].new == "highly "


def test_substitute_extraction():
    doc = _para_with_substitute(
        "The ", "patients", "participants", " showed", "1", "2", "Dave"
    )
    path = _save_docx(doc)

    _, changes = parse_docx(path)
    assert len(changes) == 1
    ch = changes[0]
    assert ch.kind == "substitute"
    assert ch.old == "patients"
    assert ch.new == "participants"


# ── Normalization ─────────────────────────────────────────────────────────────


def test_normalize_strips_acronym():
    acronyms = {
        "PD":    ("PD",    "Parkinson's disease"),
        "fNIRS": ("fNIRS", "functional near-infrared spectroscopy"),
    }
    result = normalize("Patients with +PD were scanned using +fNIRS.", acronyms)
    assert "+PD" not in result
    assert "PD" in result
    assert "fNIRS" in result


def test_normalize_strips_citations():
    result = normalize("As shown [@biswal1995; @damoiseaux2006], networks exist.", {})
    assert "@" not in result
    assert "networks exist" in result


def test_normalize_strips_crossref():
    result = normalize("See ([Figure @fig:rs-montage]) for details.", {})
    assert "@fig" not in result
    assert "Figure X" in result


def test_normalize_strips_crossref_with_suffix():
    result = normalize("As in ([Figure @fig:eigenvector-diff]b).", {})
    assert "Figure Xb" in result


def test_normalize_strips_markdown_formatting():
    result = normalize("The **bold** and *italic* terms.", {})
    assert "**" not in result
    assert "bold" in result
    assert "italic" in result


# ── Frontmatter ───────────────────────────────────────────────────────────────


def test_frontmatter_acronym_parsing():
    md = textwrap.dedent("""\
        ---
        acronyms:
          PD:
            short: PD
            long: Parkinson's disease
          fNIRS:
            short: fNIRS
            long: functional near-infrared spectroscopy
        ---

        Body text here.
    """)
    fm = parse_frontmatter(md)
    acros = build_acronym_map(fm)
    assert "PD" in acros
    assert acros["PD"] == ("PD", "Parkinson's disease")
    assert "fNIRS" in acros


def test_split_paragraphs_skips_frontmatter():
    md = textwrap.dedent("""\
        ---
        title: test
        ---

        First paragraph.

        Second paragraph.
    """)
    paras = split_paragraphs(md, {})
    texts = [p.original.strip() for p in paras]
    assert not any("title: test" in t for t in texts)
    assert any("First paragraph" in t for t in texts)
    assert any("Second paragraph" in t for t in texts)


# ── Fuzzy matching ────────────────────────────────────────────────────────────


def test_best_paragraph_finds_match():
    paras = [
        Paragraph(0, 0, 30, "Resting-state networks.", "Resting-state networks."),
        Paragraph(1, 32, 60, "Motor function was assessed.", "Motor function was assessed."),
    ]
    p, score = best_paragraph("resting-state", paras, threshold=60)
    assert p is not None
    assert p.index == 0
    assert score >= 60


def test_best_paragraph_below_threshold_returns_none():
    paras = [
        Paragraph(0, 0, 30, "Something completely different.", "Something completely different."),
    ]
    p, score = best_paragraph("resting-state fNIRS connectivity", paras, threshold=95)
    assert p is None


def test_best_paragraph_picks_closest():
    paras = [
        Paragraph(0, 0, 40, "fNIRS measures oxygenation.", "fNIRS measures oxygenation."),
        Paragraph(1, 42, 90, "Resting-state networks show connectivity.", "Resting-state networks show connectivity."),
    ]
    p, _ = best_paragraph("resting-state networks", paras, threshold=50)
    assert p is not None
    assert p.index == 1


# ── render_annotations ────────────────────────────────────────────────────────


def test_render_comment_appears_in_section():
    comments = [Comment("1", "Alice", "2024-06-01", "Consider rephrasing.", "resting-state")]
    paras = [
        Paragraph(0, 0, 40, "Patients with resting-state networks.", "Patients with resting-state networks."),
    ]
    out = render_annotations(comments, [], paras, threshold=60, docx_name="test.docx", verbose=False)

    assert "Review annotations" in out
    assert "@Alice" in out
    assert "Consider rephrasing." in out
    assert "¶1" in out
    assert "resting-state" in out


def test_render_delete_appears_in_section():
    changes = [Change("delete", "Bob", "2024-06-01", "very ", "", "Results were very significant.")]
    paras = [
        Paragraph(0, 0, 40, "Results were very significant.", "Results were very significant."),
    ]
    out = render_annotations([], changes, paras, threshold=60, docx_name="test.docx", verbose=False)

    assert "Delete" in out or "delete" in out
    assert "~~very" in out
    assert "¶1" in out


def test_render_substitute_appears_in_section():
    changes = [Change("substitute", "Carol", "2024-06-01", "patients", "participants", "All patients showed improvement.")]
    paras = [
        Paragraph(0, 0, 40, "All patients showed improvement.", "All patients showed improvement."),
    ]
    out = render_annotations([], changes, paras, threshold=60, docx_name="test.docx", verbose=False)

    assert "~~patients~~" in out
    assert "participants" in out


def test_render_insert_appears_in_section():
    changes = [Change("insert", "Dave", "2024-06-01", "", "however, ", "Results indicate that.")]
    paras = [
        Paragraph(0, 0, 30, "Results indicate that.", "Results indicate that."),
    ]
    out = render_annotations([], changes, paras, threshold=60, docx_name="test.docx", verbose=False)

    assert "however" in out
    assert "insert" in out


def test_unmatched_annotations_section():
    comments = [Comment("1", "Eve", "2024-06-01", "No match.", "xyzzy irrelevant phrase abcde")]
    paras = [
        Paragraph(0, 0, 40, "A neuroscience paragraph about fNIRS.", "A neuroscience paragraph about fNIRS."),
    ]
    out = render_annotations(comments, [], paras, threshold=95, docx_name="test.docx", verbose=False)

    assert "Unmatched" in out
    assert "No match." in out


def test_source_markdown_unchanged(tmp_path):
    """The source .md must be passed through byte-for-byte before the separator."""
    doc = _para_with_comment("Patients with ", "resting-state", " networks.", "1")
    cmt = _comment_body("1", "Alice", "Use RS instead.")
    docx_path = tmp_path / "review.docx"
    docx_path.write_bytes(_docx_bytes(doc, cmt))

    source = "---\ntitle: test\n---\n\nPatients with resting-state networks.\n"
    md_path = tmp_path / "source.md"
    md_path.write_text(source)
    out_path = tmp_path / "out.md"

    from marginalia import process
    process(docx_path, md_path, out_path, threshold=60, verbose=False)

    result = out_path.read_text()
    # The original content must be present and unmodified
    assert result.startswith(source.rstrip())
    # The separator and section must follow
    assert "---" in result
    assert "Review annotations" in result
    # No CriticMarkup in the source portion
    source_portion = result[: len(source)]
    assert "{>>" not in source_portion
    assert "{--" not in source_portion


def test_full_pipeline_comment_and_delete(tmp_path):
    """End-to-end: comment + deletion both appear in the review section."""
    doc = (
        _para_with_comment("Results show ", "resting-state", " connectivity.", "1")
        + _para_with_delete("Data was ", "very ", "significant.", "2", "Bob")
    )
    cmt = _comment_body("1", "Alice", "Clarify this claim.")
    docx_path = tmp_path / "review.docx"
    docx_path.write_bytes(_docx_bytes(doc, cmt))

    md = "Results show resting-state connectivity.\n\nData was very significant.\n"
    md_path = tmp_path / "source.md"
    md_path.write_text(md)
    out_path = tmp_path / "out.md"

    from marginalia import process
    process(docx_path, md_path, out_path, threshold=60, verbose=False)

    result = out_path.read_text()
    assert "Clarify this claim." in result
    assert "~~very" in result
    assert "Review annotations" in result
    # Source is unchanged
    assert result.startswith(md.rstrip())
