#!/usr/bin/env python3
"""
Build the hierarchy workbook from the product_dim and characteristics extracts.

Usage:
    python build_workbook.py PRODUCT_DIM.txt CHARACTERISTICS.txt [-o OUTPUT.xlsx]

Output sheets
  product_dim       raw extract at B2; row 3 holds VLOOKUP formulas that turn the
                    column codes into readable names (via Characteristics)
  Characteristics   drop-in of the characteristics file at B2
  Hierarchy Chars   real Excel pivot: hierarchy_number / hierarchy_level / hierarchy_level_name
  Hierarchy         real Excel pivot: product_id + the hierarchy level columns,
                    Count of product_id, sorted by count descending
  prompt            static analysis prompts for an AI agent (see PROMPT_ROWS)

The pivots are native Excel PivotTables (with a saved cache), so they can be
refreshed / changed in Excel like ones made by hand.

Requires: openpyxl  (pip install openpyxl)
"""
import argparse
import csv
import re
import sys
import zipfile
from collections import Counter, OrderedDict
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# Columns holding numbers rather than text.
NUMERIC_COLUMNS = {"product_id", "hierarchy_number", "hierarchy_level"}
# Columns that are not characteristics: the row-3 header just repeats the code.
PASSTHROUGH_COLUMNS = {"product_id", "hierarchy_number", "hierarchy_level", "hierarchy_level_name"}

START_ROW, START_COL = 2, 2  # product_dim and Characteristics both start at B2
PIVOT_ROW, PIVOT_COL = 3, 2  # pivots start at B3

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
CT_BASE = "application/vnd.openxmlformats-officedocument.spreadsheetml."

HEADER_FONT = Font(bold=True)
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")

# Static "prompt" sheet, so an AI agent given the workbook has the analysis requests with it.
# One row per line, from B2. Prompt 1 refers to its own body as B6:B14: keep that in step.
# Styles: "h" = prompt heading, "b" = bold, "i" = note, None = plain.
PROMPT_SHEET_TITLE = "prompt"
PROMPT_ROWS = [
    ("Prompt 1", "h"),
    ("Prompt Log - request used to create 'Duplicate IDs' and 'Duplicate Analysis'", "b"),
    ("Reconstructed from the content of the two sheets (the original wording was not saved), then "
     "simplified. No characteristic names are hardcoded. Copy B6:B14 into Copilot to re-run.", "i"),
    ("Prompt (copy all rows below)", "b"),
    # B6:B14
    ("In product_dim, some product_ids appear more than once, so the Hierarchy pivot shows counts "
     "above 1. Explain why, and tell me which characteristics I need to add to the pivot rows so that "
     "every count becomes 1.", None),
    ("", None),
    ("Create two new sheets, without changing any existing sheet:", None),
    ("", None),
    ("1. Duplicate IDs - one row per duplicated product_id, showing how many rows it has, which "
     "characteristics differ between those rows, and the fewest characteristics that separate them.", None),
    ("", None),
    ("2. Duplicate Analysis - the headline numbers (pivot rows with count > 1, rows involved, extra rows "
     "to remove), a short plain-language conclusion, how much each characteristic helps, and the smallest "
     "set of characteristics that makes every count 1 (list equivalent options if there is more than one).",
     None),
    ("", None),
    ("Rules: detect the characteristics from the product_dim headers and the Characteristics sheet - do "
     "not assume any names. Treat the hierarchy columns as already in the pivot. Mention that the numbers "
     "are a snapshot to re-run if the data changes. Keep the formatting simple and consistent.", None),
    # end of B6:B14
    ("", None),
    ("Prompt 2", "h"),
    ("the values in column PRDC_LNG_DSC", None),
    ("of the product sheet are a combination of some of the other column's values. the combination is the "
     "same for all lines. tell me which columns are concatenated to create the values for", None),
    ("PRDC_LNG_DSC", None),
    ("----------------", None),
    (". display the respective characteristic names from the characteristic file. there may be omissions. "
     "if you do not find a value in a place where you would expect it based on other lines, assume it is "
     "an omission.", None),
]


# --------------------------------------------------------------------------- input

def read_pipe_file(path):
    raw = Path(path).read_bytes()
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    rows = list(csv.reader(text.splitlines(), delimiter="|"))
    rows = [r for r in rows if any(c.strip() for c in r)]
    return rows[0], rows[1:]


def convert(col, value):
    if value == "":
        return None
    if col in NUMERIC_COLUMNS and re.fullmatch(r"-?\d+", value.strip()):
        return int(value)
    return value


# ------------------------------------------------------------------ pivot helpers

def sort_key(v):
    """Excel's default item order: numbers, then text (case-insensitive), blanks last."""
    if v is None:
        return (2, 0, "")
    if isinstance(v, (int, float)):
        return (0, v, "")
    return (1, 0, v.lower())


class CacheField:
    def __init__(self, name, values):
        self.name = name
        self.items = list(OrderedDict.fromkeys(values))  # first-seen order, like Excel
        self.index = {v: i for i, v in enumerate(self.items)}

    def shared_items_xml(self, as_axis):
        nums = [v for v in self.items if isinstance(v, (int, float))]
        strs = [v for v in self.items if isinstance(v, str)]
        blank = None in self.index
        attrs = []
        if nums and not strs:
            if not blank:
                attrs.append('containsSemiMixedTypes="0"')
            attrs.append('containsString="0"')
        if nums and strs:
            attrs.append('containsMixedTypes="1"')
        if nums:
            attrs.append('containsNumber="1"')
            if all(isinstance(v, int) for v in nums):
                attrs.append('containsInteger="1"')
            attrs.append(f'minValue="{min(nums)}" maxValue="{max(nums)}"')
        if blank:
            attrs.append('containsBlank="1"')
        if any(len(s) > 255 for s in strs):
            attrs.append('longText="1"')
        if not as_axis:
            # Field not used in the pivot: values are stored inline in the records.
            return f"<sharedItems {' '.join(attrs)}/>"
        attrs.append(f'count="{len(self.items)}"')
        body = "".join(item_xml(v) for v in self.items)
        return f"<sharedItems {' '.join(attrs)}>{body}</sharedItems>"


def item_xml(v):
    if v is None:
        return "<m/>"
    if isinstance(v, (int, float)):
        return f'<n v="{v}"/>'
    return f'<s v="{escape(v, {chr(34): "&quot;"})}"/>'


def build_cache(names, records, axis_fields, source_ref, sheet):
    """Return (definition_xml, records_xml, fields)."""
    fields = [CacheField(n, [r[i] for r in records]) for i, n in enumerate(names)]
    cf = "".join(
        f'<cacheField name="{escape(f.name, {chr(34): "&quot;"})}" numFmtId="0">'
        f"{f.shared_items_xml(i in axis_fields)}</cacheField>"
        for i, f in enumerate(fields)
    )
    definition = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<pivotCacheDefinition xmlns="{NS_MAIN}" xmlns:r="{NS_REL}" r:id="rId1" '
        f'createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{len(records)}">'
        f'<cacheSource type="worksheet"><worksheetSource ref="{source_ref}" sheet="{escape(sheet)}"/></cacheSource>'
        f'<cacheFields count="{len(fields)}">{cf}</cacheFields></pivotCacheDefinition>'
    )
    rec_rows = []
    for r in records:
        cells = []
        for i, v in enumerate(r):
            cells.append(f'<x v="{fields[i].index[v]}"/>' if i in axis_fields else item_xml(v))
        rec_rows.append("<r>" + "".join(cells) + "</r>")
    records_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<pivotCacheRecords xmlns="{NS_MAIN}" xmlns:r="{NS_REL}" count="{len(records)}">'
        + "".join(rec_rows) + "</pivotCacheRecords>"
    )
    return definition, records_xml, fields


def build_pivot_table(name, cache_id, fields, records, row_fields, count_field=None):
    """Tabular pivot with the given row fields; optional 'Count of <field>' sorted descending.

    Returns (pivot_xml, rendered_rows, n_cols) where rendered_rows are the cell values
    Excel would display, so the sheet also shows the result before any refresh.
    """
    # Distinct row combinations with their record counts.
    combos = Counter(tuple(r[f] for f in row_fields) for r in records)

    # Order of items inside each row field.
    order = {}
    for f in row_fields:
        vals = list(OrderedDict.fromkeys(c[row_fields.index(f)] for c in combos))
        if count_field is not None and f == row_fields[0]:
            totals = Counter()
            for c, n in combos.items():
                totals[c[0]] += n
            vals.sort(key=lambda v: (-totals[v], sort_key(v)))
        else:
            vals.sort(key=sort_key)
        order[f] = vals
    pos = {f: {v: i for i, v in enumerate(order[f])} for f in row_fields}
    rows = sorted(combos, key=lambda c: tuple(pos[f][c[k]] for k, f in enumerate(row_fields)))

    # pivotFields
    pf = []
    for i, fld in enumerate(fields):
        if i in row_fields:
            attrs = 'axis="axisRow"'
            if count_field == i:
                attrs += ' dataField="1"'
            attrs += ' compact="0" outline="0" showAll="0"'
            if count_field is not None and i == row_fields[0]:
                attrs += ' sortType="descending"'
            attrs += ' defaultSubtotal="0"'
            items = "".join(f'<item x="{fld.index[v]}"/>' for v in order[i])
            inner = f'<items count="{len(order[i])}">{items}</items>'
            if count_field is not None and i == row_fields[0]:
                inner += ('<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0">'
                          '<references count="1"><reference field="4294967294" count="1" selected="0">'
                          '<x v="0"/></reference></references></pivotArea></autoSortScope>')
            pf.append(f"<pivotField {attrs}>{inner}</pivotField>")
        elif count_field == i:
            pf.append('<pivotField dataField="1" compact="0" outline="0" showAll="0"/>')
        else:
            pf.append('<pivotField compact="0" outline="0" showAll="0"/>')

    # rowItems (tabular: r = number of leading fields repeated from the previous row)
    ri, rendered, prev = [], [], None
    for c in rows:
        r = 0
        if prev is not None:
            while r < len(c) - 1 and c[r] == prev[r]:
                r += 1
        xs = "".join("<x/>" if pos[f][c[k]] == 0 else f'<x v="{pos[f][c[k]]}"/>'
                     for k, f in enumerate(row_fields) if k >= r)
        ri.append(f'<i r="{r}">{xs}</i>' if r else f"<i>{xs}</i>")
        shown = [None] * r + ["(blank)" if v is None else v for v in c[r:]]
        if count_field is not None:
            shown.append(combos[c])
        rendered.append(shown)
        prev = c
    ri.append('<i t="grand"><x/></i>')
    grand = ["Grand Total"] + [None] * (len(row_fields) - 1)
    if count_field is not None:
        grand.append(len(records))
    rendered.append(grand)

    header = [fields[f].name for f in row_fields]
    if count_field is not None:
        header.append(f"Count of {fields[count_field].name}")
    rendered.insert(0, header)

    n_cols = len(header)
    first_col = get_column_letter(PIVOT_COL)
    last_col = get_column_letter(PIVOT_COL + n_cols - 1)
    ref = f"{first_col}{PIVOT_ROW}:{last_col}{PIVOT_ROW + len(rendered) - 1}"

    data_fields = ""
    if count_field is not None:
        data_fields = (f'<dataFields count="1"><dataField name="Count of {escape(fields[count_field].name)}" '
                       f'fld="{count_field}" subtotal="count" baseField="0" baseItem="0"/></dataFields>')

    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<pivotTableDefinition xmlns="{NS_MAIN}" name="{name}" cacheId="{cache_id}" '
        'applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" '
        'applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" '
        'minRefreshableVersion="3" itemPrintTitles="1" createdVersion="6" indent="0" compact="0" '
        'compactData="0" multipleFieldFilters="0">'
        f'<location ref="{ref}" firstHeaderRow="1" firstDataRow="1" firstDataCol="{len(row_fields)}"/>'
        f'<pivotFields count="{len(fields)}">{"".join(pf)}</pivotFields>'
        f'<rowFields count="{len(row_fields)}">' + "".join('<field x="%d"/>' % f for f in row_fields) + "</rowFields>"
        f'<rowItems count="{len(ri)}">{"".join(ri)}</rowItems>'
        '<colItems count="1"><i/></colItems>'
        f"{data_fields}"
        '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" '
        'showRowStripes="0" showColStripes="0" showLastColumn="1"/>'
        "</pivotTableDefinition>"
    )
    return xml, rendered


# ------------------------------------------------------------------ zip injection

def inject_pivots(xlsx_path, pivots):
    """pivots: list of dicts {sheet_index (1-based), cache_def, cache_records, table}."""
    src = zipfile.ZipFile(xlsx_path)
    files = {n: src.read(n) for n in src.namelist()}
    src.close()

    ct = files["[Content_Types].xml"].decode()
    wb = files["xl/workbook.xml"].decode()
    wb_rels = files["xl/_rels/workbook.xml.rels"].decode()

    cache_tags = []
    for n, p in enumerate(pivots, start=1):
        cache_id = p["cache_id"]
        files[f"xl/pivotCache/pivotCacheDefinition{n}.xml"] = p["cache_def"].encode()
        files[f"xl/pivotCache/pivotCacheRecords{n}.xml"] = p["cache_records"].encode()
        files[f"xl/pivotCache/_rels/pivotCacheDefinition{n}.xml.rels"] = rels_xml(
            [("rId1", "pivotCacheRecords", f"pivotCacheRecords{n}.xml")])
        files[f"xl/pivotTables/pivotTable{n}.xml"] = p["table"].encode()
        files[f"xl/pivotTables/_rels/pivotTable{n}.xml.rels"] = rels_xml(
            [("rId1", "pivotCacheDefinition", f"../pivotCache/pivotCacheDefinition{n}.xml")])

        rid = f"rIdPivotCache{n}"
        wb_rels = wb_rels.replace(
            "</Relationships>",
            f'<Relationship Id="{rid}" Type="{REL_BASE}pivotCacheDefinition" '
            f'Target="pivotCache/pivotCacheDefinition{n}.xml"/></Relationships>')
        cache_tags.append(f'<pivotCache cacheId="{cache_id}" r:id="{rid}"/>')

        # Link the pivot table to its sheet.
        sheet_rels_name = f"xl/worksheets/_rels/sheet{p['sheet_index']}.xml.rels"
        rel = (f'<Relationship Id="rIdPivotTable{n}" Type="{REL_BASE}pivotTable" '
               f'Target="../pivotTables/pivotTable{n}.xml"/>')
        if sheet_rels_name in files:
            files[sheet_rels_name] = files[sheet_rels_name].decode().replace(
                "</Relationships>", rel + "</Relationships>").encode()
        else:
            files[sheet_rels_name] = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f"{rel}</Relationships>").encode()

        ct = ct.replace("</Types>",
                        f'<Override PartName="/xl/pivotCache/pivotCacheDefinition{n}.xml" '
                        f'ContentType="{CT_BASE}pivotCacheDefinition+xml"/>'
                        f'<Override PartName="/xl/pivotCache/pivotCacheRecords{n}.xml" '
                        f'ContentType="{CT_BASE}pivotCacheRecords+xml"/>'
                        f'<Override PartName="/xl/pivotTables/pivotTable{n}.xml" '
                        f'ContentType="{CT_BASE}pivotTable+xml"/></Types>')

    # <pivotCaches> goes after calcPr (schema order: ... definedNames, calcPr, ..., pivotCaches).
    block = f"<pivotCaches>{''.join(cache_tags)}</pivotCaches>"
    for pattern in (r"<calcPr[^>]*/>", r"</calcPr>", r"</definedNames>", r"</sheets>"):
        m = re.search(pattern, wb)
        if m:
            break
    wb = wb[:m.end()] + block + wb[m.end():]
    wb_tag_start = wb.find("<workbook")
    if 'xmlns:r="' not in wb[wb_tag_start:wb.find(">", wb_tag_start)]:
        wb = wb.replace("<workbook ", f'<workbook xmlns:r="{NS_REL}" ', 1)

    files["[Content_Types].xml"] = ct.encode()
    files["xl/workbook.xml"] = wb.encode()
    files["xl/_rels/workbook.xml.rels"] = wb_rels.encode()

    with zipfile.ZipFile(xlsx_path, "w", zipfile.ZIP_DEFLATED) as out:
        # [Content_Types].xml first, as Excel expects
        out.writestr("[Content_Types].xml", files.pop("[Content_Types].xml"))
        for name, data in files.items():
            out.writestr(name, data)


def rels_xml(rels):
    body = "".join(f'<Relationship Id="{i}" Type="{REL_BASE}{t}" Target="{tg}"/>' for i, t, tg in rels)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f"{body}</Relationships>").encode()


# --------------------------------------------------------------------------- main

def style_header(ws, row, col_from, col_to):
    for c in range(col_from, col_to + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL


def add_prompt_sheet(wb):
    ws = wb.create_sheet(PROMPT_SHEET_TITLE)
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 120
    fonts = {"h": Font(bold=True, size=13), "b": Font(bold=True), "i": Font(italic=True, color="5C6577")}
    for i, (text, style) in enumerate(PROMPT_ROWS):
        if not text:
            continue
        # data_type "s" keeps lines such as "----------------" as plain text.
        cell = ws.cell(row=START_ROW + i, column=2)
        cell.value = text
        cell.data_type = "s"
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        if style:
            cell.font = fonts[style]
    return ws


def unique_names(names):
    seen, out = Counter(), []
    for n in names:
        seen[n] += 1
        out.append(n if seen[n] == 1 else f"{n} {seen[n]}")
    return out


class BuildError(Exception):
    """Input problem that should be shown to the user as a plain message."""


def default_output_name(product_dim):
    return Path(product_dim).stem.replace("_product_dim", "") + ".xlsx"


def build(product_dim, characteristics, output):
    """Build the workbook at `output`. Returns summary lines; raises BuildError on bad input."""
    p_header, p_rows = read_pipe_file(product_dim)
    c_header, c_rows = read_pipe_file(characteristics)

    n_cols = len(p_header)
    bad = [i for i, r in enumerate(p_rows, start=2) if len(r) != n_cols]
    if bad:
        raise BuildError(f"product_dim: {len(bad)} row(s) do not have {n_cols} columns (first: line {bad[0]})")
    records = [[convert(p_header[i], v) for i, v in enumerate(r)] for r in p_rows]

    char_map = {r[0]: r[2] for r in c_rows if len(r) >= 3}
    readable = unique_names([
        h if (h in PASSTHROUGH_COLUMNS or h not in char_map) else char_map[h] for h in p_header])

    wb = Workbook()

    # ---- product_dim
    ws = wb.active
    ws.title = "product_dim"
    c_first = START_ROW + 1  # first data row in Characteristics
    c_last = START_ROW + len(c_rows)
    c_range = (f"Characteristics!${get_column_letter(START_COL)}${c_first}:"
               f"${get_column_letter(START_COL + 2)}${c_last}")
    for j, h in enumerate(p_header):
        col = START_COL + j
        ws.cell(row=START_ROW, column=col, value=h)
        ref = f"{get_column_letter(col)}{START_ROW}"
        if h in PASSTHROUGH_COLUMNS or h not in char_map:
            ws.cell(row=START_ROW + 1, column=col, value=f"=+{ref}")
        else:
            ws.cell(row=START_ROW + 1, column=col, value=f"=VLOOKUP({ref},{c_range},3,0)")
    for i, rec in enumerate(records):
        for j, v in enumerate(rec):
            if v is not None:
                ws.cell(row=START_ROW + 2 + i, column=START_COL + j, value=v)
    last_col = START_COL + n_cols - 1
    last_row = START_ROW + 1 + len(records)
    style_header(ws, START_ROW + 1, START_COL, last_col)
    ws.freeze_panes = ws.cell(row=START_ROW + 2, column=START_COL + 1)
    ws.auto_filter.ref = f"{get_column_letter(START_COL)}{START_ROW + 1}:{get_column_letter(last_col)}{last_row}"
    for j in range(n_cols):
        ws.column_dimensions[get_column_letter(START_COL + j)].width = 22
    if "PRDC_LNG_DSC" in p_header:
        ws.column_dimensions[get_column_letter(START_COL + p_header.index("PRDC_LNG_DSC"))].width = 60

    # ---- Characteristics (drop-in)
    wc = wb.create_sheet("Characteristics")
    for i, row in enumerate([c_header] + c_rows):
        for j, v in enumerate(row):
            wc.cell(row=START_ROW + i, column=START_COL + j, value=v)
    style_header(wc, START_ROW, START_COL, START_COL + len(c_header) - 1)
    for j, w in enumerate((30, 12, 45)):
        wc.column_dimensions[get_column_letter(START_COL + j)].width = w

    # ---- Pivot sources
    first_letter = get_column_letter(START_COL)
    last_letter = get_column_letter(last_col)
    idx = {h: i for i, h in enumerate(p_header)}
    for need in ("product_id", "hierarchy_number", "hierarchy_level", "hierarchy_level_name"):
        if need not in idx:
            raise BuildError(f"product_dim is missing column '{need}'")

    # Hierarchy level columns: hierarchy_level_name per level, matched to a column by name.
    level_names = {}
    for r in records:
        lvl, nm = r[idx["hierarchy_level"]], r[idx["hierarchy_level_name"]]
        if lvl is not None and nm:
            level_names.setdefault(lvl, nm)
    level_cols = []
    for lvl in sorted(level_names, key=sort_key):
        nm = level_names[lvl]
        matches = [i for i, n in enumerate(readable) if n == nm]
        if not matches:
            raise BuildError(f"No product_dim column whose characteristic name is '{nm}' (level {lvl})")
        level_cols.append(matches[0])

    # Pivot 1: Hierarchy Chars (raw headers, row 2)
    ax1 = [idx["hierarchy_number"], idx["hierarchy_level"], idx["hierarchy_level_name"]]
    def1, rec1, f1 = build_cache(p_header, records, set(ax1),
                                 f"{first_letter}{START_ROW}:{last_letter}{last_row}", "product_dim")
    tbl1, rend1 = build_pivot_table("HierarchyChars", 1, f1, records, ax1)

    # Pivot 2: Hierarchy (readable headers, row 3), Count of product_id
    ax2 = [idx["product_id"]] + level_cols
    def2, rec2, f2 = build_cache(readable, records, set(ax2),
                                 f"{first_letter}{START_ROW + 1}:{last_letter}{last_row}", "product_dim")
    tbl2, rend2 = build_pivot_table("Hierarchy", 2, f2, records, ax2, count_field=idx["product_id"])

    for title, rendered in (("Hierarchy Chars", rend1), ("Hierarchy", rend2)):
        wp = wb.create_sheet(title)
        for i, row in enumerate(rendered):
            for j, v in enumerate(row):
                if v is not None:
                    wp.cell(row=PIVOT_ROW + i, column=PIVOT_COL + j, value=v)
        for j in range(len(rendered[0])):
            wp.column_dimensions[get_column_letter(PIVOT_COL + j)].width = 22 if j else 16
        if title == "Hierarchy":
            wp.column_dimensions[get_column_letter(PIVOT_COL + len(rendered[0]) - 2)].width = 60

    add_prompt_sheet(wb)

    wb.save(output)
    inject_pivots(output, [
        dict(sheet_index=3, cache_id=1, cache_def=def1, cache_records=rec1, table=tbl1),
        dict(sheet_index=4, cache_id=2, cache_def=def2, cache_records=rec2, table=tbl2),
    ])

    dup = sum(1 for row in rend2[1:-1] if isinstance(row[-1], int) and row[-1] > 1)
    return [
        f"product_dim: {len(records)} rows x {n_cols} columns",
        "Hierarchy levels: " + ", ".join(f"{l}={level_names[l]}" for l in sorted(level_names, key=sort_key)),
        f"Hierarchy pivot: {len(rend2) - 2} rows, {dup} with count > 1",
    ]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("product_dim", help="product_dim file (pipe-delimited)")
    ap.add_argument("characteristics", help="characteristics_ref file (pipe-delimited)")
    ap.add_argument("-o", "--output", help="output .xlsx (default: next to product_dim file)")
    args = ap.parse_args()

    output = Path(args.output) if args.output else Path(args.product_dim).with_name(
        default_output_name(args.product_dim))
    try:
        summary = build(args.product_dim, args.characteristics, output)
    except BuildError as e:
        sys.exit(str(e))
    print(f"Wrote {output}")
    for line in summary:
        print("  " + line)


if __name__ == "__main__":
    main()
