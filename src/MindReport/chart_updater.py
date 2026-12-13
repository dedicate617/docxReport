import io
import math
import re
import logging
from typing import Optional, List, Dict, Any, Tuple

from lxml import etree
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string
from docx.enum.shape import WD_INLINE_SHAPE

logger = logging.getLogger(__name__)

NS = {
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
}
_C = NS['c']
_CELL_RE = re.compile(r'\$?([A-Za-z]+)\$?(\d+)')


def _parse_segment(docPr) -> int:
    descr = docPr.get('descr', '') or ''
    for line in descr.splitlines():
        kv = line.split('=', 1)
        if len(kv) == 2 and kv[0].strip().lower() == 'segment':
            try:
                return int(kv[1].strip())
            except ValueError:
                return 0
    return 0


def _to_float(v) -> Optional[float]:
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip()
        if s == '':
            return None
        try:
            return float(s)
        except ValueError:
            return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def _find_table(raw_tables: dict, name: str):
    if not name:
        return None
    target = name.lower()
    for k, v in raw_tables.items():
        if k.lower() == target:
            return v
    return None


def _col_index(columns: list, name: str) -> Optional[int]:
    if not name:
        return None
    target = name.lower()
    for i, c in enumerate(columns):
        if str(c).lower() == target:
            return i
    return None


def _resolve_header(raw_tables: dict, header) -> Optional[Tuple[dict, int]]:
    if not header or not isinstance(header, str) or '.' not in header:
        return None
    table_name, col_name = header.split('.', 1)
    table = _find_table(raw_tables, table_name.strip())
    if table is None:
        return None
    columns = table.get('Columns') or table.get('columns') or []
    idx = _col_index(columns, col_name.strip())
    if idx is None:
        return None
    return table, idx


def _filter_rows(table: dict, cat_idx: int) -> List[list]:
    columns = table.get('Columns') or table.get('columns') or []
    rows = table.get('Rows') or table.get('rows') or []
    lower = [str(c).lower() for c in columns]
    msg_idx = lower.index('message') if 'message' in lower else None
    out = []
    for row in rows:
        if msg_idx is not None:
            mv = row[msg_idx] if msg_idx < len(row) else None
            if mv is not None and str(mv).strip() != '':
                continue
        cv = row[cat_idx] if cat_idx < len(row) else None
        if cv is None or str(cv).strip() == '':
            continue
        out.append(row)
    return out


def _sheet_name(f_text: str) -> Optional[str]:
    if '!' in f_text:
        return f_text.split('!', 1)[0].strip().strip("'")
    return None


def _first_cell(f_text: str) -> Tuple[Optional[str], Optional[int]]:
    part = f_text.split('!', 1)[1] if '!' in f_text else f_text
    first = part.split(':', 1)[0]
    m = _CELL_RE.search(first)
    if not m:
        return None, None
    return m.group(1).upper(), int(m.group(2))


def _col_letter(f_text: str) -> Optional[str]:
    col, _ = _first_cell(f_text)
    return col


def _extend_range(f_elem, n: int):
    txt = f_elem.text or ''
    if '$' not in txt:
        return
    f_elem.text = txt[:txt.rindex('$') + 1] + str(n + 1)


def _segment_labels(labels: List[str], segment: int) -> List[str]:
    n = len(labels)
    if segment <= 0 or n == 0:
        return list(labels)
    interval = int(math.ceil(n / float(segment)))
    if interval <= 0:
        interval = 1
    out = []
    for i, lab in enumerate(labels):
        if i % interval != 0 and i < n - 1:
            out.append('')
        else:
            out.append(lab)
    return out


def _rewrite_str_cache(strRef, labels: List[str], segment: int):
    n = len(labels)
    f = strRef.find('c:f', NS)
    if f is not None:
        _extend_range(f, n)
    cache = strRef.find('c:strCache', NS)
    if cache is None:
        cache = etree.SubElement(strRef, '{%s}strCache' % _C)
    for pt in cache.findall('c:pt', NS):
        cache.remove(pt)
    pc = cache.find('c:ptCount', NS)
    if pc is None:
        pc = etree.SubElement(cache, '{%s}ptCount' % _C)
    pc.set('val', str(n))
    for i, lab in enumerate(_segment_labels(labels, segment)):
        pt = etree.SubElement(cache, '{%s}pt' % _C)
        pt.set('idx', str(i))
        v = etree.SubElement(pt, '{%s}v' % _C)
        v.text = lab if lab is not None else ''


def _rewrite_num_cache(numRef, values: List[Optional[float]]):
    n = len(values)
    f = numRef.find('c:f', NS)
    if f is not None:
        _extend_range(f, n)
    cache = numRef.find('c:numCache', NS)
    if cache is None:
        cache = etree.SubElement(numRef, '{%s}numCache' % _C)
    for pt in cache.findall('c:pt', NS):
        cache.remove(pt)
    pc = cache.find('c:ptCount', NS)
    if pc is None:
        pc = etree.SubElement(cache, '{%s}ptCount' % _C)
    pc.set('val', str(n))
    for i, val in enumerate(values):
        if val is None:
            continue
        pt = etree.SubElement(cache, '{%s}pt' % _C)
        pt.set('idx', str(i))
        v = etree.SubElement(pt, '{%s}v' % _C)
        v.text = str(val)


def _write_workbook(ws, cat_letter: str, cat_values: List[str],
                    series_by_letter: Dict[str, List[Optional[float]]], n: int):
    # Overwrite in place and blank stale rows. Do NOT delete_rows: restructuring
    # the sheet breaks LibreOffice's chart import, which relies on the original
    # workbook layout/dimension.
    max_row = ws.max_row
    max_col = ws.max_column
    cat_ci = column_index_from_string(cat_letter)
    for i in range(n):
        ws.cell(row=i + 2, column=cat_ci).value = cat_values[i]
    for letter, vals in series_by_letter.items():
        ci = column_index_from_string(letter)
        for i in range(n):
            ws.cell(row=i + 2, column=ci).value = vals[i] if i < len(vals) else None
    for r in range(n + 2, max_row + 1):
        for c in range(1, max_col + 1):
            ws.cell(row=r, column=c).value = None


class ChartUpdater:
    @staticmethod
    def update_charts(docx_obj, raw_tables: dict):
        if not raw_tables:
            return
        for shape in getattr(docx_obj, 'inline_shapes', []):
            if shape.type != WD_INLINE_SHAPE.CHART:
                continue
            try:
                ChartUpdater._update_one(docx_obj, shape, raw_tables)
            except Exception as ex:
                logger.warning("ChartUpdater skipped a chart: %s", ex)

    @staticmethod
    def _update_one(docx_obj, shape, raw_tables: dict):
        segment = _parse_segment(shape._inline.docPr)
        gd = shape._inline.graphic.graphicData
        gdt = etree.fromstring(gd.xml.encode('utf-8'))
        rids = gdt.xpath('./c:chart/@r:id', namespaces=NS)
        if not rids:
            return
        chart_part = docx_obj.part.related_parts.get(rids[0])
        if chart_part is None:
            return
        tree = etree.fromstring(chart_part.blob)
        sers = tree.xpath(
            './/c:plotArea/c:lineChart/c:ser | .//c:plotArea/c:barChart/c:ser',
            namespaces=NS)
        if not sers:
            return

        modified = False
        for emb_rid, emb in chart_part.related_parts.items():
            if not str(emb.partname).endswith(('.xlsx', '.xls')):
                continue
            wb = load_workbook(filename=io.BytesIO(emb.blob))

            cat_ref = sers[0].find('c:cat/c:strRef', NS)
            if cat_ref is None:
                continue
            cat_f = cat_ref.find('c:f', NS)
            if cat_f is None or not cat_f.text:
                continue
            cat_letter = _col_letter(cat_f.text)
            if not cat_letter:
                continue
            sheet = _sheet_name(cat_f.text)
            ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb.worksheets[0]
            resolved = _resolve_header(raw_tables, ws['%s1' % cat_letter].value)
            if resolved is None:
                continue
            table, cat_idx = resolved
            rows = _filter_rows(table, cat_idx)
            n = len(rows)
            if n == 0:
                continue
            cat_values = [str(r[cat_idx]) if cat_idx < len(r) else '' for r in rows]

            series_by_letter: Dict[str, List[Optional[float]]] = {}
            for ser in sers:
                s_cat = ser.find('c:cat/c:strRef', NS)
                if s_cat is not None:
                    _rewrite_str_cache(s_cat, cat_values, segment)

                val_ref = ser.find('c:val/c:numRef', NS)
                if val_ref is None:
                    continue
                vf = val_ref.find('c:f', NS)
                val_letter = _col_letter(vf.text) if vf is not None and vf.text else None

                values = None
                tx_f = ser.find('c:tx/c:strRef/c:f', NS)
                if tx_f is not None and tx_f.text:
                    t_col, t_row = _first_cell(tx_f.text)
                    t_sheet = _sheet_name(tx_f.text)
                    tws = wb[t_sheet] if t_sheet and t_sheet in wb.sheetnames else ws
                    if t_col:
                        hdr = tws['%s%d' % (t_col, t_row or 1)].value
                        res = _resolve_header(raw_tables, hdr)
                        if res is not None:
                            _, cidx = res
                            values = [_to_float(r[cidx]) if cidx < len(r) else None for r in rows]

                if values is not None:
                    _rewrite_num_cache(val_ref, values)
                    if val_letter:
                        series_by_letter[val_letter] = values
                elif val_letter:
                    series_by_letter[val_letter] = [None] * n

            _write_workbook(ws, cat_letter, cat_values, series_by_letter, n)
            buf = io.BytesIO()
            wb.save(buf)
            emb._blob = buf.getvalue()
            modified = True

        if modified:
            chart_part._blob = etree.tostring(
                tree, xml_declaration=True, encoding='UTF-8', standalone=True)