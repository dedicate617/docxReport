import pytest
from pathlib import Path
from docx import Document
from src.MindReport.docx_renderer import DocxRenderer, datetimefmt

def test_datetimefmt_filter():
    assert datetimefmt("2026-10-17 12:34:56", "%Y/%m/%d") == "2026/10/17"
    assert datetimefmt("invalid-date", "%Y") == "invalid-date"

def test_docx_renderer_basic_substitution(tmp_path):
    # Create empty docx with placeholder
    tpl_file = tmp_path / "test_tpl.docx"
    doc = Document()
    doc.add_paragraph("Hello {{ Variables.User }}!")
    doc.save(str(tpl_file))

    out_file = tmp_path / "out.docx"
    DocxRenderer.render(str(tpl_file), {"Variables": {"User": "Alice"}}, str(out_file))

    out_doc = Document(str(out_file))
    assert "Hello Alice!" in out_doc.paragraphs[0].text


def test_null_attribute_is_jinja_undefined():
    from src.MindReport.context_builder import LazyRowProxy
    proxy = LazyRowProxy(["A", "B"], ["1", None])
    assert proxy.A == "1"
    with pytest.raises(AttributeError):
        proxy.B


def test_null_union_message_selects_value_branch(tmp_path):
    from src.MindReport.context_builder import ContextBuilder
    payload = {
        "Variables": {},
        "Tables": {"T": {"Columns": ["RecordTime", "TE201", "TE203", "Message"], "Rows": [
            ["2026-10-17 08:00:00", "-45.0", None, None],
            ["2026-10-17 08:02:00", None, None, "log text"],
        ]}},
    }
    ctx = ContextBuilder.build_template_context(payload)
    tpl = tmp_path / "t.docx"
    doc = Document()
    doc.add_paragraph(
        "{% for r in T %}{% if r.Message is defined %}MSG:{{r.Message}}"
        "{% else %}VAL:{{r.TE201}}[{{r.TE203}}]{% endif %}|{% endfor %}"
    )
    doc.save(str(tpl))
    out = tmp_path / "o.docx"
    DocxRenderer.render(str(tpl), ctx, str(out))
    text = Document(str(out)).paragraphs[0].text
    assert "VAL:-45.0[]" in text          # value row: numeric branch, null renders blank
    assert "MSG:log text" in text         # log row: message branch
    assert "None" not in text
