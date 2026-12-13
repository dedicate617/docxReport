import io
import zipfile
from pathlib import Path

import pytest
from lxml import etree
from openpyxl import load_workbook
from docx import Document
from docx.enum.shape import WD_INLINE_SHAPE

from src.MindReport.chart_updater import (
    ChartUpdater, _to_float, _resolve_header, _extend_range, _segment_labels,
)

NS = {
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
FIXTURE = Path(__file__).resolve().parent.parent / 'data' / 'lyo_chart_template.docx'

COLUMNS = [
    "RecordTime", "VacuumSetpoint", "ShelfTemp", "TE201", "TE202",
    "TE101", "TE102", "TE103", "TE104", "TE105", "TE106", "TE107",
    "TE108", "TE109", "TE110", "Message",
]


def _payload():
    rows = []
    for i in range(15):
        t = "2026-10-17 08:%02d:00" % i
        rows.append([
            t, "0.08", "-45.0", "", "1.5",
            str(-45 + 0.3 * i), str(-45 + 0.25 * i),
            "", "", "", "", "", "", "", "", None,
        ])
        if i in (2, 10):
            rows.append([t] + [None] * 14 + ["log message"])
    return {"LYO1_LYO_ProcessValue": {"Columns": COLUMNS, "Rows": rows}}


def _charts(doc):
    out = []
    for sh in doc.inline_shapes:
        if sh.type != WD_INLINE_SHAPE.CHART:
            continue
        gdt = etree.fromstring(sh._inline.graphic.graphicData.xml.encode('utf-8'))
        rid = gdt.xpath('./c:chart/@r:id', namespaces=NS)[0]
        out.append((rid, doc.part.related_parts[rid]))
    return out


def _tree(part):
    return etree.fromstring(part.blob)


def _sers(tree):
    return tree.xpath('.//c:plotArea/c:lineChart/c:ser | .//c:plotArea/c:barChart/c:ser', namespaces=NS)


def _tx_name(ser):
    v = ser.find('c:tx/c:strRef/c:strCache/c:pt/c:v', NS)
    return v.text if v is not None else ''


def _ser_by_col(tree, col):
    for ser in _sers(tree):
        if _tx_name(ser).endswith('.' + col):
            return ser
    return None


# ---------- unit tests ----------

def test_to_float():
    assert _to_float(None) is None
    assert _to_float('') is None
    assert _to_float('  ') is None
    assert _to_float('-45.0') == -45.0
    assert _to_float('0.08') == 0.08
    assert _to_float('abc') is None
    assert _to_float(3) == 3.0


def test_resolve_header_case_insensitive_and_miss():
    tables = {"T": {"Columns": ["RecordTime", "V1"], "Rows": []}}
    assert _resolve_header(tables, 't.recordtime') == (tables["T"], 0)
    assert _resolve_header(tables, 'T.V1') == (tables["T"], 1)
    assert _resolve_header(tables, 'T.Nope') is None
    assert _resolve_header(tables, 'X.V1') is None
    assert _resolve_header(tables, 'noDot') is None
    assert _resolve_header(tables, None) is None


def test_extend_range():
    el = etree.Element('{%s}f' % NS['c'])
    el.text = 'Sheet1!$A$2:$A$5'
    _extend_range(el, 15)
    assert el.text == 'Sheet1!$A$2:$A$16'


def test_segment_labels():
    labels = ["t%d" % i for i in range(15)]
    out = _segment_labels(labels, 10)
    visible = [i for i, v in enumerate(out) if v != '']
    assert visible == [0, 2, 4, 6, 8, 10, 12, 14]
    assert out[0] == 't0' and out[14] == 't14'
    assert _segment_labels(labels, 0) == labels
    assert _segment_labels(["only"], 10) == ["only"]


# ---------- integration tests ----------

@pytest.mark.skipif(not FIXTURE.exists(), reason="chart fixture missing")
def test_chart1_and_chart2_updated():
    doc = Document(str(FIXTURE))
    charts = _charts(doc)
    before = {rid: part.blob for rid, part in charts}
    ChartUpdater.update_charts(doc, _payload())

    by_name = {}
    for rid, part in charts:
        tree = _tree(part)
        names = [_tx_name(s) for s in _sers(tree)]
        key = 'chart1' if any(n.endswith('.VacuumSetpoint') for n in names) else 'chart2'
        by_name[key] = (rid, part, tree)

    # ---- chart1: 4 series across two lineCharts ----
    rid1, part1, t1 = by_name['chart1']
    sers1 = _sers(t1)
    assert len(sers1) == 4
    for ser in sers1:
        cat = ser.find('c:cat/c:strRef', NS)
        assert cat.find('c:f', NS).text.endswith('$A$16')
        cache = cat.find('c:strCache', NS)
        assert cache.find('c:ptCount', NS).get('val') == '15'
        pts = cache.findall('c:pt', NS)
        assert [p.get('idx') for p in pts] == [str(i) for i in range(15)]
        vals = [p.find('c:v', NS).text or '' for p in pts]
        assert vals[0] == '2026-10-17 08:00:00'
        visible = [i for i, v in enumerate(vals) if v != '']
        assert visible == [0, 2, 4, 6, 8, 10, 12, 14]

    vac = _ser_by_col(t1, 'VacuumSetpoint')
    vf = vac.find('c:val/c:numRef/c:f', NS)
    assert vf.text.endswith('$B$16')
    nc = vac.find('c:val/c:numRef/c:numCache', NS)
    assert nc.find('c:ptCount', NS).get('val') == '15'
    vpts = nc.findall('c:pt', NS)
    assert len(vpts) == 15
    assert vpts[0].find('c:v', NS).text == '0.08'

    te201 = _ser_by_col(t1, 'TE201')
    nc201 = te201.find('c:val/c:numRef/c:numCache', NS)
    assert nc201.find('c:ptCount', NS).get('val') == '15'
    assert nc201.findall('c:pt', NS) == []

    # ---- chart2: TE101 values, TE103-TE110 empty ----
    rid2, part2, t2 = by_name['chart2']
    assert len(_sers(t2)) == 10
    te101 = _ser_by_col(t2, 'TE101')
    pts101 = te101.find('c:val/c:numRef/c:numCache', NS).findall('c:pt', NS)
    assert [p.find('c:v', NS).text for p in pts101] == [str(-45 + 0.3 * i) for i in range(15)]
    for col in ['TE103', 'TE104', 'TE105', 'TE106', 'TE107', 'TE108', 'TE109', 'TE110']:
        ncx = _ser_by_col(t2, col).find('c:val/c:numRef/c:numCache', NS)
        assert ncx.find('c:ptCount', NS).get('val') == '15'
        assert ncx.findall('c:pt', NS) == []

    # ---- embedded workbook1 ----
    emb1 = [e for e in part1.related_parts.values() if str(e.partname).endswith('.xlsx')][0]
    ws = load_workbook(io.BytesIO(emb1.blob)).worksheets[0]
    assert ws['A2'].value == '2026-10-17 08:00:00'
    assert ws['B2'].value == 0.08
    assert ws['A16'].value == '2026-10-17 08:14:00'
    assert ws['A17'].value is None
    times = [ws.cell(row=r, column=1).value for r in range(2, 17)]
    assert len(set(times)) == 15

    # ---- axis styles / series colors untouched ----
    for rid, part in charts:
        tb = etree.fromstring(before[rid])
        ta = _tree(part)
        ax_b = [etree.tostring(a) for a in tb.xpath('//c:plotArea/c:dateAx | //c:plotArea/c:valAx | //c:plotArea/c:catAx', namespaces=NS)]
        ax_a = [etree.tostring(a) for a in ta.xpath('//c:plotArea/c:dateAx | //c:plotArea/c:valAx | //c:plotArea/c:catAx', namespaces=NS)]
        assert ax_b == ax_a
        sb, sa = _sers(tb), _sers(ta)
        assert len(sb) == len(sa)
        for x, y in zip(sb, sa):
            for tag in ('c:spPr', 'c:marker', 'c:smooth'):
                ex, ey = x.find(tag, NS), y.find(tag, NS)
                bx = etree.tostring(ex) if ex is not None else b''
                by = etree.tostring(ey) if ey is not None else b''
                assert bx == by


@pytest.mark.skipif(not FIXTURE.exists(), reason="chart fixture missing")
def test_persistence_through_save(tmp_path):
    doc = Document(str(FIXTURE))
    ChartUpdater.update_charts(doc, _payload())
    out = tmp_path / 'saved.docx'
    doc.save(str(out))
    with zipfile.ZipFile(str(out)) as z:
        xml = z.read('word/charts/chart1.xml')
    assert b'val="15"' in xml


@pytest.mark.skipif(not FIXTURE.exists(), reason="chart fixture missing")
def test_unmatched_table_leaves_blob_unchanged():
    doc = Document(str(FIXTURE))
    charts = _charts(doc)
    before = {rid: part.blob for rid, part in charts}
    ChartUpdater.update_charts(doc, {"NoSuchTable": {"Columns": ["RecordTime"], "Rows": [["x"]]}})
    for rid, part in charts:
        assert part.blob == before[rid]