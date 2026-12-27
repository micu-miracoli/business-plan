"""Minimal .xlsx writer (standard library only): values, live formulas, a few styles."""
import re
import zipfile
from xml.sax.saxutils import escape

FMTS = {"text": 0, "money": 3, "money2": 4, "pct": 10, "int": 3, "num": 4, "ratio": 164}
KINDS = ["normal", "bold", "head", "input", "title", "note"]
_STYLES = [(k, f) for k in KINDS for f in FMTS]


def col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def clean(s):
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", str(s))


class Sheet:
    def __init__(self, name, widths=None, freeze=None):
        self.name, self.widths, self.freeze, self.cells = name, widths or {}, freeze, {}

    def put(self, r, c, value=None, fmt="text", kind="normal", formula=None):
        self.cells[(r, c)] = (value, fmt, kind, formula)
        return f"{self.name}!${col(c)}${r}"

    def row(self, r, values, kind="normal", fmt="text", start=1):
        for i, v in enumerate(values):
            self.put(r, start + i, v, fmt if isinstance(v, (int, float)) else "text", kind)

    def xml(self):
        out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews>'
               '<sheetView workbookViewId="0" showGridLines="0">']
        if self.freeze:
            r, c = self.freeze
            out.append(f'<pane xSplit="{c-1}" ySplit="{r-1}" topLeftCell="{col(c)}{r}" '
                       'activePane="bottomRight" state="frozen"/>')
        out.append("</sheetView></sheetViews>")
        if self.widths:
            out.append("<cols>" + "".join(
                f'<col min="{a}" max="{b}" width="{w}" customWidth="1"/>'
                for (a, b), w in sorted(self.widths.items())) + "</cols>")
        out.append("<sheetData>")
        rows = {}
        for (r, c), cell in self.cells.items():
            rows.setdefault(r, []).append((c, cell))
        for r in sorted(rows):
            out.append(f'<row r="{r}">')
            for c, (v, fmt, kind, formula) in sorted(rows[r], key=lambda x: x[0]):
                ref, s = f"{col(c)}{r}", _STYLES.index((kind, fmt))
                if formula is not None:
                    val = f"<v>{v!r}</v>" if isinstance(v, (int, float)) else ""
                    out.append(f'<c r="{ref}" s="{s}"><f>{escape(formula)}</f>{val}</c>')
                elif isinstance(v, bool) or v is None or isinstance(v, str):
                    text = "" if v is None else escape(clean(v))
                    out.append(f'<c r="{ref}" s="{s}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>')
                else:
                    out.append(f'<c r="{ref}" s="{s}"><v>{v!r}</v></c>')
            out.append("</row>")
        out.append("</sheetData></worksheet>")
        return "".join(out)


def styles_xml():
    fonts = {"normal": "", "bold": "<b/>", "head": '<b/>|<color rgb="FFFFFFFF"/>',
             "input": '|<color rgb="FF0000FF"/>', "title": "<b/>", "note": '<i/>|<color rgb="FF666666"/>'}
    f = []
    for k in KINDS:
        flag, _, colour = fonts[k].partition("|")
        f.append(f'<font>{flag}<sz val="{15 if k == "title" else 10}"/>{colour}<name val="Calibri"/></font>')
    fills = ('<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/>'
             '</fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3A5F"/></patternFill></fill></fills>')
    xfs = "".join(
        f'<xf numFmtId="{FMTS[fm]}" fontId="{KINDS.index(k)}" fillId="{2 if k == "head" else 0}" borderId="0" xfId="0" '
        'applyNumberFormat="1" applyFont="1" applyFill="1"/>' for k, fm in _STYLES)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.00&quot;x&quot;"/></numFmts>'
            f'<fonts count="{len(f)}">{"".join(f)}</fonts>{fills}'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            f'<cellXfs count="{len(_STYLES)}">{xfs}</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')


def write(path, sheets):
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    pkg = "http://schemas.openxmlformats.org/package/2006"
    ct = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    h = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    n = len(sheets)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", h + f'<Types xmlns="{pkg}/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   f'<Override PartName="/xl/workbook.xml" ContentType="{ct}.sheet.main+xml"/>'
                   f'<Override PartName="/xl/styles.xml" ContentType="{ct}.styles+xml"/>'
                   + "".join(f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType="{ct}.worksheet+xml"/>'
                             for i in range(n)) + "</Types>")
        z.writestr("_rels/.rels", h + f'<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" '
                   f'Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", h + f'<workbook xmlns="{main}" xmlns:r="{rel}"><sheets>'
                   + "".join(f'<sheet name="{escape(s.name)}" sheetId="{i+1}" r:id="rId{i+1}"/>'
                             for i, s in enumerate(sheets))
                   + '</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", h + f'<Relationships xmlns="{pkg}/relationships">'
                   + "".join(f'<Relationship Id="rId{i+1}" Type="{rel}/worksheet" Target="worksheets/sheet{i+1}.xml"/>'
                             for i in range(n))
                   + f'<Relationship Id="rId{n+1}" Type="{rel}/styles" Target="styles.xml"/></Relationships>')
        z.writestr("xl/styles.xml", styles_xml())
        for i, s in enumerate(sheets):
            z.writestr(f"xl/worksheets/sheet{i+1}.xml", s.xml())
