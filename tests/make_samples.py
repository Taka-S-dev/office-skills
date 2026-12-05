"""Generate sample office files for testing office2md.py."""
import io
import sys
from pathlib import Path

out = Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)

# --- xlsx ---
import openpyxl
from openpyxl.comments import Comment
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "売上"
ws.append(["商品", "単価", "数量", "小計"])
for i, (n, p, q) in enumerate([("りんご", 120, 10), ("みかん", 80, 25), ("ぶどう|高級", 600, 3)], start=2):
    ws.append([n, p, q, f"=B{i}*C{i}"])
ws["A6"] = "合計"; ws["D6"] = "=SUM(D2:D4)"
ws["A1"].comment = Comment("商品名は正式名称で", "reviewer")
ws.merge_cells("F1:G1"); ws["F1"] = "備考\n改行あり"
ws2 = wb.create_sheet("hidden_memo"); ws2.sheet_state = "hidden"; ws2["A1"] = "秘密のメモ"
wsf = wb.create_sheet("申請書")          # form-like layout: label cells with values to the right / below
wsf["B2"] = "申請日："; wsf["C2"] = "2026/10/01"
wsf["B3"] = "対象機種"; wsf.merge_cells("B3:C3"); wsf["D3"] = "XYZ-100"
wsf["B5"] = "氏名"; wsf["C5"] = "所属"          # sibling labels in one row
wsf["B6"] = "山田"; wsf["C6"] = "品質保証部"
wsf["B8"] = "備考"; wsf["B9"] = "特になし"       # value below the label
wsf["E2"] = "合計"; wsf["F2"] = "=SUM(F3:F4)"; wsf["F3"] = 1; wsf["F4"] = 2
# display formats and hidden cells: what the screen shows vs what is stored
import datetime
wsf["C2"] = datetime.datetime(2026, 10, 1); wsf["C2"].number_format = "yyyy/mm/dd"
wsf["E5"] = "達成率"; wsf["F5"] = 0.15; wsf["F5"].number_format = "0%"
wsf["E6"] = "金額"; wsf["F6"] = 1234.5; wsf["F6"].number_format = "#,##0.0"
wsf["E7"] = "時刻"; wsf["F7"] = datetime.datetime(2026, 10, 1, 9, 5); wsf["F7"].number_format = "h:mm"
wsf["E9"] = "内部メモ"; wsf["F9"] = "非表示の値"
wsf.row_dimensions[9].hidden = True
wsf["H2"] = "隠し列"; wsf.column_dimensions["H"].hidden = True
ws3 = wb.create_sheet("big")
for r in range(300):
    ws3.append([r, r * 2])
wb.save(out / "sample.xlsx")


def inject_textbox(xlsx: Path, text: str, name: str = "注記") -> None:
    """Add a text box to sheet1 by writing the drawing parts directly into the package.

    openpyxl cannot create shapes, but the reader must handle them, so the fixture builds the
    same XML Excel would. Element order inside <worksheet> matters: <drawing> goes before
    <legacyDrawing> (which openpyxl adds for cell comments)."""
    import re
    import shutil
    import zipfile
    DRAWING = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
<xdr:to><xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="{name}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ja-JP"/><a:t>{text}</a:t></a:r></a:p></xdr:txBody></xdr:sp>
<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"""
    REL = ('<Relationship Id="rIdDrw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
           'Target="../drawings/drawing1.xml"/>')
    tmp = xlsx.with_suffix(".tmp")
    with zipfile.ZipFile(xlsx) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        names = zin.namelist()
        for n in names:
            data = zin.read(n)
            if n == "[Content_Types].xml":
                data = data.replace(b"</Types>", b'<Override PartName="/xl/drawings/drawing1.xml" '
                                    b'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
            elif n == "xl/worksheets/sheet1.xml":
                tag = b'<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdDrw1"/>'
                if b"<legacyDrawing" in data:
                    data = data.replace(b"<legacyDrawing", tag + b"<legacyDrawing", 1)
                else:
                    data = re.sub(rb"</worksheet>", tag + b"</worksheet>", data, count=1)
            elif n == "xl/worksheets/_rels/sheet1.xml.rels":
                data = data.replace(b"</Relationships>", REL.encode() + b"</Relationships>")
            zout.writestr(n, data)
        if "xl/worksheets/_rels/sheet1.xml.rels" not in names:
            zout.writestr("xl/worksheets/_rels/sheet1.xml.rels",
                          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                          + REL + "</Relationships>")
        zout.writestr("xl/drawings/drawing1.xml", DRAWING)
    shutil.move(tmp, xlsx)


inject_textbox(out / "sample.xlsx", "修正済み: 単価は税抜")


def inject_parts(pkg: Path, parts: dict[str, str], rels: dict[str, str], content_types: list[tuple[str, str]]) -> None:
    """Add parts, relationship entries and content-type overrides to an OOXML package."""
    import shutil
    import zipfile
    tmp = pkg.with_suffix(".tmp")
    with zipfile.ZipFile(pkg) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        names = zin.namelist()
        for n in names:
            data = zin.read(n)
            if n == "[Content_Types].xml":
                adds = "".join(f'<Override PartName="/{p}" ContentType="{c}"/>' for p, c in content_types)
                data = data.replace(b"</Types>", adds.encode() + b"</Types>")
            elif n in rels:
                data = data.replace(b"</Relationships>", rels[n].encode() + b"</Relationships>")
            zout.writestr(n, data)
        for n, body in rels.items():
            if n not in names:
                zout.writestr(n, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                              '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                              + body + "</Relationships>")
        for n, body in parts.items():
            zout.writestr(n, body)
    shutil.move(tmp, pkg)


# --- shared.xlsx: what Excel writes that a cell edit must keep working: a formula filled down
# (stored once and shared), a table, a calculation chain ---
import re
import zipfile
from openpyxl.worksheet.table import Table
sw = openpyxl.Workbook(); sws = sw.active; sws.title = "明細"
sws.append(["商品", "単価", "税込"])
for i, (n, p) in enumerate([("りんご", 100), ("みかん", 200), ("ぶどう", 300)], start=2):
    sws.append([n, p, f"=B{i}*1.1"])
sws["A6"] = "合計"; sws["C6"] = "=SUM(C2:C4)"
sws.merge_cells("E1:F1"); sws["E1"] = "備考"
sws.add_table(Table(displayName="明細表", ref="A1:C4"))
sw.save(out / "shared.xlsx")
with zipfile.ZipFile(out / "shared.xlsx") as z:
    files = {n: z.read(n) for n in z.namelist()}
sheet = files["xl/worksheets/sheet1.xml"].decode()
sheet = re.sub(r"<f>B2\*1\.1</f>", '<f t="shared" ref="C2:C4" si="0">B2*1.1</f>', sheet)
sheet = re.sub(r"<f>B[34]\*1\.1</f>", '<f t="shared" si="0"/>', sheet)
files["xl/worksheets/sheet1.xml"] = sheet.encode()
with zipfile.ZipFile(out / "shared.xlsx", "w", zipfile.ZIP_DEFLATED) as z:
    for n, b in files.items():
        z.writestr(n, b)
inject_parts(out / "shared.xlsx",
    parts={"xl/calcChain.xml": '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                               '<c r="C2" i="1"/><c r="C3"/><c r="C4"/><c r="C6"/></calcChain>'},
    rels={"xl/_rels/workbook.xml.rels": '<Relationship Id="rIdCC" Type="http://schemas.openxmlformats.org/'
                                        'officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>'},
    content_types=[("xl/calcChain.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml")])

# --- review fixtures: tracked changes and comments (kept separate so Excel/Word never open them) ---
import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pptx import Presentation
rd = docx.Document()
rd.add_paragraph("レビュー対象の文書")
p = rd.add_paragraph("変更前の文 ")
ins = OxmlElement("w:ins"); ins.set(qn("w:id"), "1"); ins.set(qn("w:author"), "reviewer"); ins.set(qn("w:date"), "2026-10-18T09:00:00Z")
r = OxmlElement("w:r"); t = OxmlElement("w:t"); t.text = "追加された文"; r.append(t); ins.append(r); p._p.append(ins)
dl = OxmlElement("w:del"); dl.set(qn("w:id"), "2"); dl.set(qn("w:author"), "reviewer"); dl.set(qn("w:date"), "2026-10-18T09:05:00Z")
r2 = OxmlElement("w:r"); dt = OxmlElement("w:delText"); dt.text = "削除された文"; r2.append(dt); dl.append(r2); p._p.append(dl)
p3 = rd.add_paragraph("この数値は要確認です。")
rd.add_comment(runs=p3.runs, text="出典を追記してください", author="reviewer", initials="rv")
rd.save(out / "review.docx")
# a table with a header spanning two columns and groups spanning rows, as Word stores them
md_ = docx.Document()
mt = md_.add_table(rows=4, cols=4)
for (r, c), v in {(0, 0): "区分", (0, 1): "項目", (0, 3): "備考", (1, 1): "名称", (1, 2): "桁数",
                  (2, 0): "基本", (2, 1): "受注番号", (2, 2): "10", (2, 3): "必須",
                  (3, 1): "受注日", (3, 2): "8", (3, 3): "任意"}.items():
    mt.cell(r, c).text = v
mt.cell(0, 1).merge(mt.cell(0, 2))
mt.cell(0, 0).merge(mt.cell(1, 0))
mt.cell(2, 0).merge(mt.cell(3, 0))
md_.save(out / "merged.docx")

TCNS = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
rw = openpyxl.Workbook(); rws = rw.active; rws.title = "メイン"; rws["B2"] = 120; rws["C2"] = "メモ"
rws["C2"].comment = Comment("旧式のメモ", "taro")
rw.save(out / "review.xlsx")
inject_parts(out / "review.xlsx",
    parts={
        "xl/persons/person.xml": f'<personList xmlns="{TCNS}"><person displayName="reviewer" id="{{P1}}" userId="reviewer" providerId="None"/></personList>',
        "xl/threadedComments/threadedComment1.xml":
            f'<ThreadedComments xmlns="{TCNS}">'
            '<threadedComment ref="B2" dT="2026-10-18T09:00:00.00" personId="{P1}" id="{C1}"><text>単価を確認</text></threadedComment>'
            '<threadedComment ref="B2" dT="2026-10-18T10:00:00.00" personId="{P1}" id="{C2}" parentId="{C1}"><text>確認済み</text></threadedComment>'
            '</ThreadedComments>',
    },
    rels={
        "xl/worksheets/_rels/sheet1.xml.rels": '<Relationship Id="rIdTc1" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>',
        "xl/_rels/workbook.xml.rels": '<Relationship Id="rIdPer1" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/>',
    },
    content_types=[("xl/persons/person.xml", "application/vnd.ms-excel.person+xml"),
                   ("xl/threadedComments/threadedComment1.xml", "application/vnd.ms-excel.threadedcomments+xml")])

PNS = "http://schemas.openxmlformats.org/presentationml/2006/main"
rp = Presentation(); rs = rp.slides.add_slide(rp.slide_layouts[5]); rs.shapes.title.text = "レビュー対象"
rp.save(out / "review.pptx")
inject_parts(out / "review.pptx",
    parts={
        "ppt/commentAuthors.xml": f'<p:cmAuthorLst xmlns:p="{PNS}"><p:cmAuthor id="0" name="reviewer" initials="rv" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>',
        "ppt/comments/comment1.xml": f'<p:cmLst xmlns:p="{PNS}"><p:cm authorId="0" dt="2026-10-18T09:00:00" idx="1"><p:pos x="10" y="10"/><p:text>タイトルを見直す</p:text></p:cm></p:cmLst>',
    },
    rels={
        "ppt/slides/_rels/slide1.xml.rels": '<Relationship Id="rIdCm1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/>',
        "ppt/_rels/presentation.xml.rels": '<Relationship Id="rIdCa1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors" Target="commentAuthors.xml"/>',
    },
    content_types=[("ppt/commentAuthors.xml", "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"),
                   ("ppt/comments/comment1.xml", "application/vnd.openxmlformats-officedocument.presentationml.comments+xml")])

# --- docx ---
import docx
d = docx.Document()
d.add_heading("報告書タイトル", 0)
d.add_heading("1. 概要", 1)
d.add_paragraph("これは概要の段落です。")
d.add_heading("1.1 詳細", 2)
d.add_paragraph("箇条書き その1", style="List Bullet")
d.add_paragraph("箇条書き その2", style="List Bullet")
t = d.add_table(rows=2, cols=2)
t.cell(0, 0).text = "項目"; t.cell(0, 1).text = "値"
t.cell(1, 0).text = "A"; t.cell(1, 1).text = "100"
d.sections[0].header.paragraphs[0].text = "社外秘"
d.save(out / "sample.docx")

# --- spec.docx: what a real specification contains and a plain walk loses ---
# auto-numbered headings (numbering.xml), nested lists, a footnote, a figure with alt text,
# a floating text box, an equation, and a table-of-contents field.
import struct as _struct
import zlib as _zlib
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part

sd = docx.Document()
numbering = sd.part.numbering_part.element
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
abstract = parse_xml(
    f'<w:abstractNum {nsdecls("w")} w:abstractNumId="900">'
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="第%1章"/></w:lvl>'
    '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>'
    '<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2.%3"/></w:lvl>'
    '</w:abstractNum>')
num = parse_xml(f'<w:num {nsdecls("w")} w:numId="900"><w:abstractNumId w:val="900"/></w:num>')
# abstractNum elements must precede num elements in numbering.xml
first_num = numbering.find(qn("w:num"))
(first_num.addprevious(abstract) if first_num is not None else numbering.append(abstract))
numbering.append(num)


def numbered(paragraph, ilvl: int, num_id: int = 900):
    pPr = paragraph._p.get_or_add_pPr()
    np_ = OxmlElement("w:numPr")
    il = OxmlElement("w:ilvl"); il.set(qn("w:val"), str(ilvl))
    ni = OxmlElement("w:numId"); ni.set(qn("w:val"), str(num_id))
    np_.append(il); np_.append(ni); pPr.append(np_)


sd.add_heading("注文処理仕様書", 0)
toc = parse_xml(
    f'<w:sdt {nsdecls("w")}><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/></w:docPartObj></w:sdtPr>'
    '<w:sdtContent><w:p><w:r><w:t>第1章 概要 ....... 1</w:t></w:r></w:p><w:p><w:r><w:t>1.1 目的 ....... 1</w:t></w:r></w:p>'
    '<w:p><w:r><w:t>第2章 データ形式 ....... 2</w:t></w:r></w:p></w:sdtContent></w:sdt>')
sd.paragraphs[-1]._p.addnext(toc)          # right after the title, where Word puts it
h = sd.add_heading("概要", 1); numbered(h, 0)
h = sd.add_heading("目的", 2); numbered(h, 1)
p = sd.add_paragraph("本書は注文データの形式を定める。")
# footnote reference in the paragraph, note body in a footnotes part
r = p.add_run(); fr = OxmlElement("w:footnoteReference"); fr.set(qn("w:id"), "1"); r._r.append(fr)
footnotes_xml = (
    f'<w:footnotes {nsdecls("w")}>'
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
    '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
    '<w:footnote w:id="1"><w:p><w:r><w:t>旧版（第2版）の形式は対象外。</w:t></w:r></w:p></w:footnote></w:footnotes>')
fn_part = Part(PackURI("/word/footnotes.xml"),
               "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
               footnotes_xml.encode("utf-8"), sd.part.package)
sd.part.relate_to(fn_part, RT.FOOTNOTES)
p = sd.add_paragraph("関連文書: ")
rid = sd.part.relate_to("https://example.com/spec/order-api-v3", RT.HYPERLINK, is_external=True)
hl = OxmlElement("w:hyperlink"); hl.set(qn("r:id"), rid)
hr = OxmlElement("w:r"); ht = OxmlElement("w:t"); ht.text = "注文 API 仕様 v3"; hr.append(ht); hl.append(hr)
p._p.append(hl)
h = sd.add_heading("用語", 2); numbered(h, 1)
sd.add_paragraph("必須項目", style="List Bullet")
sd.add_paragraph("任意項目", style="List Bullet")
q = sd.add_paragraph("省略可能な拡張項目", style="List Bullet 2")
h = sd.add_heading("データ形式", 1); numbered(h, 0)
h = sd.add_heading("見出し部", 2); numbered(h, 1)
h = sd.add_heading("件数項目", 3); numbered(h, 2)
sd.add_paragraph("合計金額は次式で求める。")
eq = parse_xml('<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
               '<m:oMath><m:r><m:t>T = P + N × 4</m:t></m:r></m:oMath></m:oMathPara>')
sd.add_paragraph()._p.append(eq)
pb = sd.add_paragraph("在庫が無い場合は"); rb = pb.add_run("30日以内に入荷"); rb.bold = True; pb.add_run("を通知する。")
sd.add_paragraph("手順は以下の順に行う。")
sd.add_paragraph("注文を受け付ける", style="List Number")
sd.add_paragraph("在庫を確認する", style="List Number")
sd.add_paragraph("出荷を指示する", style="List Number")
h = sd.add_heading("明細部", 2); numbered(h, 1)
# a 1x1 PNG, inline figure with alt text, plus a caption
png = (b"\x89PNG\r\n\x1a\n" + _struct.pack(">I", 13) + b"IHDR" + _struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0))
png = png[:8] + png[8:] + _struct.pack(">I", _zlib.crc32(png[12:]) & 0xffffffff)
raw = _zlib.compress(b"\x00\xff\x00\x00")
png += _struct.pack(">I", len(raw)) + b"IDAT" + raw + _struct.pack(">I", _zlib.crc32(b"IDAT" + raw) & 0xffffffff)
png += _struct.pack(">I", 0) + b"IEND" + _struct.pack(">I", _zlib.crc32(b"IEND") & 0xffffffff)
(out / "fig.png").write_bytes(png)
sd.add_picture(str(out / "fig.png"))
docpr = sd.element.body.findall(".//" + qn("wp:docPr"))[-1]
docpr.set("descr", "データの全体構成図")
sd.add_paragraph("図 1 データの構成", style="Caption")
tb = parse_xml(
    f'<w:p {nsdecls("w")} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:v="urn:schemas-microsoft-com:vml">'
    '<w:r><w:t>明細部は見出し部の直後に続く。</w:t></w:r>'
    '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><wp:docPr id="7" name="注記"/>'
    '<wps:wsp><wps:txbx><w:txbxContent><w:p><w:r><w:t>注記: 改訂時は見出し部も見直すこと</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp>'
    '</wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent><w:p><w:r><w:t>注記: 改訂時は見出し部も見直すこと</w:t></w:r></w:p>'
    '</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>')
sd.paragraphs[-1]._p.addnext(tb)           # keeps sectPr last, as Word requires
sd.save(out / "spec.docx")
(out / "fig.png").unlink()

# --- diagram.xlsx: what Excel "drawing paper" specifications contain ---------------------
# a sequence diagram drawn with boxes, dashed lifelines and arrows (labels in text boxes and in a
# cell), a flowchart with glued connectors, a record layout with merged cells and input rules,
# and a chart with a picture.
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference as ChartRef

dw = openpyxl.Workbook()
seq_ws = dw.active; seq_ws.title = "シーケンス"
seq_ws["G9"] = "在庫照会"                                   # a message label written in a cell
flow_ws = dw.create_sheet("フロー")
pk = dw.create_sheet("レイアウト")
pk["A2"] = "桁"
for i in range(8):
    pk.cell(row=2, column=2 + i, value=i)
pk["A3"] = 0; pk["B3"] = "区分"; pk.merge_cells("B3:E3"); pk["F3"] = "店舗"; pk.merge_cells("F3:I3")
pk["A4"] = 1; pk["B4"] = "日付"; pk.merge_cells("B4:I4")
pk["A5"] = "2-3"; pk["B5"] = "金額"; pk.merge_cells("B5:I5")
pk["K2"] = "要否"; pk["L2"] = "版"
for v, r in (("必須", 3), ("任意", 4), ("必須", 5)):
    pk.cell(row=r, column=11, value=v)
pk["N2"] = 1; pk["N3"] = 2; pk["N4"] = 3
dv1 = DataValidation(type="list", formula1='"必須,任意"', allow_blank=True); dv1.add("K3:K5"); pk.add_data_validation(dv1)
dv2 = DataValidation(type="list", formula1="=$N$2:$N$4"); dv2.add("L3:L5"); pk.add_data_validation(dv2)
gr = dw.create_sheet("グラフ")
for row in (("月", "売上"), ("1月", 120), ("2月", 80), ("3月", 150)):
    gr.append(row)
bc = BarChart(); bc.title = "月別売上"
bc.add_data(ChartRef(gr, min_col=2, min_row=1, max_row=4), titles_from_data=True)
bc.set_categories(ChartRef(gr, min_col=1, min_row=2, max_row=4))
gr.add_chart(bc, "D2")
try:
    from PIL import Image as _PIL
    from openpyxl.drawing.image import Image as XLImage
    _PIL.new("RGB", (40, 20), (200, 30, 30)).save(out / "_pic.png")
    pic = XLImage(str(out / "_pic.png")); gr.add_image(pic, "D18")
except ImportError:
    pass
dw.save(out / "diagram.xlsx")
if (out / "_pic.png").exists():
    (out / "_pic.png").unlink()

XDR = ('xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
       'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"')


def _anchor(c1, r1, c2, r2, body):
    return (f"<xdr:twoCellAnchor><xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r1}</xdr:row>"
            f"<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{c2}</xdr:col><xdr:colOff>0</xdr:colOff>"
            f"<xdr:row>{r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{body}<xdr:clientData/></xdr:twoCellAnchor>")


def _box(sid, name, text, prst="rect", txbox=False):
    tb = ' txBox="1"' if txbox else ""
    return (f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{sid}" name="{name}"/><xdr:cNvSpPr{tb}/></xdr:nvSpPr>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom></xdr:spPr>'
            f'<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ja-JP"/><a:t>{text}</a:t></a:r></a:p></xdr:txBody></xdr:sp>')


def _line(sid, name, flip_h=False, head=False, tail=False, dash=False, st=None, en=None):
    flip = ' flipH="1"' if flip_h else ""
    glue = (f'<a:stCxn id="{st}" idx="2"/>' if st else "") + (f'<a:endCxn id="{en}" idx="0"/>' if en else "")
    ln = ('<a:solidFill><a:srgbClr val="000000"/></a:solidFill>' + ('<a:prstDash val="dash"/>' if dash else "")
          + ('<a:headEnd type="triangle"/>' if head else "") + ('<a:tailEnd type="triangle"/>' if tail else ""))
    return (f'<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="{sid}" name="{name}"/><xdr:cNvCxnSpPr>{glue}</xdr:cNvCxnSpPr></xdr:nvCxnSpPr>'
            f'<xdr:spPr><a:xfrm{flip}><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>'
            f'<a:ln w="9525">{ln}</a:ln></xdr:spPr></xdr:cxnSp>')


seq_xml = "".join([
    _anchor(1, 1, 3, 3, _box(2, "ブラウザ", "ブラウザ")), _anchor(5, 1, 7, 3, _box(3, "APIサーバ", "APIサーバ")),
    _anchor(9, 1, 11, 3, _box(4, "DB", "DB")),
    _anchor(2, 3, 2, 18, _line(5, "生存線 ブラウザ", dash=True)), _anchor(6, 3, 6, 18, _line(6, "生存線 APIサーバ", dash=True)),
    _anchor(10, 3, 10, 18, _line(7, "生存線 DB", dash=True)),
    _anchor(2, 6, 6, 6, _line(8, "矢印 1", tail=True)), _anchor(3, 4, 5, 6, _box(9, "ラベル 1", "注文登録", txbox=True)),
    _anchor(6, 9, 10, 9, _line(10, "矢印 2", tail=True)),
    _anchor(6, 12, 10, 12, _line(11, "矢印 3", head=True)), _anchor(7, 10, 9, 11, _box(12, "ラベル 3", "在庫数", txbox=True)),
    _anchor(2, 15, 6, 15, _line(13, "矢印 4", flip_h=True, tail=True)), _anchor(3, 13, 5, 14, _box(14, "ラベル 4", "登録完了", txbox=True)),
])
flow_xml = "".join([
    _anchor(1, 1, 4, 3, _box(2, "開始", "開始")), _anchor(1, 5, 4, 8, _box(3, "判定", "判定", prst="diamond")),
    _anchor(1, 10, 4, 12, _box(4, "終了", "終了")), _anchor(5, 5, 8, 8, _box(7, "差戻し", "差戻し")),
    _anchor(2, 3, 2, 5, _line(5, "コネクタ 開始-判定", tail=True, st=2, en=3)),
    _anchor(2, 8, 2, 10, _line(6, "コネクタ 判定-終了", tail=True, st=3, en=4)),
    _anchor(4, 6, 5, 6, _line(8, "矢印 判定-差戻し", tail=True)),
])


def inject_drawing(xlsx: Path, sheet_xml: str, name: str, body: str) -> None:
    """Add a drawing part with the given anchors to one worksheet of an existing package."""
    import shutil
    import zipfile
    rels_name = sheet_xml.replace("worksheets/", "worksheets/_rels/") + ".rels"
    rel = (f'<Relationship Id="rIdInj{name}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
           f'Target="../drawings/{name}.xml"/>')
    drawing = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr {XDR}>{body}</xdr:wsDr>'
    tmp = xlsx.with_suffix(".tmp")
    with zipfile.ZipFile(xlsx) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        names = zin.namelist()
        for n in names:
            data = zin.read(n)
            if n == "[Content_Types].xml":
                data = data.replace(b"</Types>", f'<Override PartName="/xl/drawings/{name}.xml" '
                                    'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'.encode())
            elif n == sheet_xml:
                tag = f'<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdInj{name}"/>'.encode()
                data = data.replace(b"</worksheet>", tag + b"</worksheet>", 1)
            elif n == rels_name:
                data = data.replace(b"</Relationships>", rel.encode() + b"</Relationships>")
            zout.writestr(n, data)
        if rels_name not in names:
            zout.writestr(rels_name, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                          + rel + "</Relationships>")
        zout.writestr(f"xl/drawings/{name}.xml", drawing)
    shutil.move(tmp, xlsx)


inject_drawing(out / "diagram.xlsx", "xl/worksheets/sheet1.xml", "drawing91", seq_xml)
inject_drawing(out / "diagram.xlsx", "xl/worksheets/sheet2.xml", "drawing92", flow_xml)


# --- seq_rich.xlsx: the rest of UML sequence notation ------------------------------------
# activation bar, self message drawn as three separate lines, alt frame with a tag box, an else
# separator and [conditions], dashed replies, and a note. Shapes have outlines so the rendered
# sheet shows them.
def _rect(sid, name, text="", fill=None, a_from=None):
    fill_xml = '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>' if fill == "white" else "<a:noFill/>"
    body = (f'<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ja-JP" sz="900"/><a:t>{text}</a:t></a:r></a:p></xdr:txBody>'
            if text else "")
    return (f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{sid}" name="{name}"/><xdr:cNvSpPr/></xdr:nvSpPr>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f'{fill_xml}<a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></xdr:spPr>{body}</xdr:sp>')


def _anchor_off(c1, o1, r1, c2, o2, r2, body):
    return (f"<xdr:twoCellAnchor><xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>{o1}</xdr:colOff><xdr:row>{r1}</xdr:row>"
            f"<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{c2}</xdr:col><xdr:colOff>{o2}</xdr:colOff>"
            f"<xdr:row>{r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{body}<xdr:clientData/></xdr:twoCellAnchor>")


COL = 609600                     # default column width in EMU (64 px)
rw = openpyxl.Workbook(); rw.active.title = "シーケンス2"; rw.save(out / "seq_rich.xlsx")
rich_xml = "".join([
    _anchor(1, 1, 3, 3, _rect(2, "ブラウザ", "ブラウザ")), _anchor(5, 1, 7, 3, _rect(3, "APIサーバ", "APIサーバ")),
    _anchor(9, 1, 11, 3, _rect(4, "DB", "DB")),
    _anchor(2, 3, 2, 22, _line(5, "生存線 1", dash=True)), _anchor(6, 3, 6, 22, _line(6, "生存線 2", dash=True)),
    _anchor(10, 3, 10, 22, _line(7, "生存線 3", dash=True)),
    _anchor_off(5, int(COL * 0.85), 5, 6, int(COL * 0.15), 20, _rect(8, "活性区間", fill="white")),
    _anchor(2, 5, 6, 5, _line(9, "矢印 注文登録", tail=True)), _anchor(3, 3, 5, 5, _box(10, "ラベル 注文登録", "注文登録", txbox=True)),
    _anchor(6, 7, 7, 7, _line(11, "自己 1")), _anchor(7, 7, 7, 8, _line(12, "自己 2")),
    _anchor(6, 8, 7, 8, _line(13, "自己 3", flip_h=True, tail=True)), _anchor(7, 6, 9, 7, _box(14, "ラベル 検証", "検証", txbox=True)),
    _anchor(1, 9, 11, 16, _rect(15, "枠")), _anchor(1, 9, 3, 10, _box(16, "枠タグ", "alt [在庫あり]", txbox=True)),
    _anchor(6, 11, 10, 11, _line(17, "矢印 引当", tail=True)), _anchor(7, 10, 9, 11, _box(18, "ラベル 引当", "引当", txbox=True)),
    _anchor(1, 13, 11, 13, _line(19, "else 区切り", dash=True)), _anchor(1, 13, 3, 14, _box(20, "else 条件", "[在庫なし]", txbox=True)),
    _anchor(2, 15, 6, 15, _line(21, "戻り 在庫切れ", flip_h=True, tail=True, dash=True)),
    _anchor(3, 14, 5, 15, _box(22, "ラベル 在庫切れ", "在庫切れ通知", txbox=True)),
    _anchor(9, 17, 12, 18, _box(23, "ノート", "読み取り専用", txbox=True)),
    _anchor(2, 20, 6, 20, _line(24, "戻り 注文番号", flip_h=True, tail=True, dash=True)),
    _anchor(3, 18, 5, 19, _box(25, "ラベル 注文番号", "注文番号", txbox=True)),
])
inject_drawing(out / "seq_rich.xlsx", "xl/worksheets/sheet1.xml", "drawing93", rich_xml)

# --- pptx ---
from pptx import Presentation
from pptx.util import Inches
prs = Presentation()
s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = "第1章 はじめに"
s.placeholders[1].text_frame.text = "ポイント1"
p = s.placeholders[1].text_frame.add_paragraph(); p.text = "サブポイント"; p.level = 1
s.notes_slide.notes_text_frame.text = "ここは発表者ノート"
s2 = prs.slides.add_slide(prs.slide_layouts[5])
s2.shapes.title.text = "表のスライド"
tbl = s2.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(4), Inches(1)).table
tbl.cell(0, 0).text = "x"; tbl.cell(0, 1).text = "y"; tbl.cell(1, 0).text = "1"; tbl.cell(1, 1).text = "2"
prs.save(out / "sample.pptx")

# a deck for pptx_check / pptx_edit: text spilling over a picture, a label on a photo, text off
# the slide, two lines of text drawn over each other, and a chart slide to copy
from PIL import Image as _PILImage
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
_PILImage.new("RGB", (400, 200), (200, 80, 80)).save(out / "red.png")
_PILImage.new("RGB", (300, 300), (40, 120, 200)).save(out / "blue.png")
lp = Presentation()
s = lp.slides.add_slide(lp.slide_layouts[5]); s.shapes.title.text = "売上の推移"
tb = s.shapes.add_textbox(Inches(1), Inches(1.6), Inches(4), Inches(0.8)); tb.name = "Body"
tb.text_frame.word_wrap = True; tb.text_frame.text = "長い説明文がここに入ります。" * 10
pic = s.shapes.add_picture(str(out / "red.png"), Inches(1), Inches(3), Inches(4), Inches(2)); pic.name = "Chart"
pic.click_action.hyperlink.address = "https://example.com/"
s.notes_slide.notes_text_frame.text = "発表メモ"
s = lp.slides.add_slide(lp.slide_layouts[6])
s.shapes.add_picture(str(out / "red.png"), Inches(1), Inches(1), Inches(4), Inches(2)).name = "Photo"
lb = s.shapes.add_textbox(Inches(1.2), Inches(1.2), Inches(1.5), Inches(0.5)); lb.name = "Label"; lb.text_frame.text = "ここ"
bx = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6), Inches(1), Inches(3), Inches(1)); bx.name = "Box"
bx.text_frame.text = "手順1"
s = lp.slides.add_slide(lp.slide_layouts[6])
nt = s.shapes.add_textbox(Inches(9.2), Inches(1), Inches(3), Inches(0.5)); nt.name = "Note"
nt.text_frame.word_wrap = False; nt.text_frame.text = "右にはみ出す注記の文"
lt = s.shapes.add_textbox(Inches(1), Inches(3), Inches(3), Inches(0.6)); lt.name = "Left"; lt.text_frame.text = "左に置いた長い説明の文"
rt = s.shapes.add_textbox(Inches(1.4), Inches(3.05), Inches(3), Inches(0.6)); rt.name = "Right"; rt.text_frame.text = "重なる右の文"
fa = s.shapes.add_textbox(Inches(1), Inches(5), Inches(3), Inches(0.6)); fa.name = "Apart1"; fa.text_frame.text = "左の文"
fb = s.shapes.add_textbox(Inches(2.5), Inches(5.2), Inches(3), Inches(0.6)); fb.name = "Apart2"; fb.text_frame.text = "右の文"
s = lp.slides.add_slide(lp.slide_layouts[1]); s.shapes.title.text = "グラフ"
cd = CategoryChartData(); cd.categories = ["1月", "2月"]; cd.add_series("売上", (1, 2))
s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5.2), Inches(2), Inches(4), Inches(3), cd)
s.placeholders[1].text = "既存の本文"
lp.save(out / "layout.pptx")

# anim.pptx: animations as PowerPoint writes them. A fade on the body and on the picture, and a
# click trigger: pressing "ボタン" makes "答え" appear. Removing an animated shape and leaving
# its animation makes PowerPoint refuse the file.
from lxml import etree as _et
ap = Presentation()
s = ap.slides.add_slide(ap.slide_layouts[1]); s.shapes.title.text = "アニメ"
s.placeholders[1].text = "本文の一行目"; s.placeholders[1].name = "本文"
s.shapes.add_picture(str(out / "red.png"), Inches(6), Inches(4), Inches(2), Inches(1)).name = "写真"
bt = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(6), Inches(1.2), Inches(0.5)); bt.name = "ボタン"; bt.text_frame.text = "押す"
an = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2), Inches(6), Inches(1.2), Inches(0.5)); an.name = "答え"; an.text_frame.text = "答え"
_ids = {sh.name: sh.shape_id for sh in s.shapes}
_cid = iter(range(3, 100))


def _fade(spid, click=True):
    a, b, c, d, e = (next(_cid) for _ in range(5))
    tgt = f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
    return (f'<p:par><p:cTn id="{a}" fill="hold"><p:stCondLst><p:cond delay="{"indefinite" if click else 0}"/></p:stCondLst><p:childTnLst>'
            f'<p:par><p:cTn id="{b}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            f'<p:par><p:cTn id="{c}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">'
            f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            f'<p:set><p:cBhvr><p:cTn id="{d}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>{tgt}'
            f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
            f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{e}" dur="500"/>{tgt}</p:cBhvr></p:animEffect>'
            f'</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>')


_btn = f'<p:tgtEl><p:spTgt spid="{_ids["ボタン"]}"/></p:tgtEl>'
_timing = ('<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tnLst><p:par>'
           '<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
           '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
           + _fade(_ids["本文"]) + _fade(_ids["写真"]) +
           '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
           '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
           f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="{next(_cid)}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">'
           f'<p:stCondLst><p:cond evt="onClick" delay="0">{_btn}</p:cond></p:stCondLst>'
           '<p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>' + _fade(_ids["答え"], click=False) +
           f'</p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0">{_btn}</p:cond></p:nextCondLst></p:seq>'
           '</p:childTnLst></p:cTn></p:par></p:tnLst>'
           f'<p:bldLst><p:bldP spid="{_ids["本文"]}" grpId="0"/><p:bldP spid="{_ids["答え"]}" grpId="0" animBg="1"/></p:bldLst></p:timing>')
s._element.append(_et.fromstring(_timing))
ap.save(out / "anim.pptx")

# --- eml (mail kept in a folder, with an attachment) ---
from email.message import EmailMessage
for n, (subj, date, body) in enumerate([
        ("月次報告の確認依頼", "Mon, 06 Oct 2026 09:00:00 +0900", "添付の月次報告を確認してください。\n合計が前月と合いません。"),
        ("Re: 月次報告の確認依頼", "Tue, 07 Oct 2026 18:30:00 +0900", "評価シートの No.11 はメインの No.12 と不一致です。\n修正版を金曜までに送ります。"),
        ("Re: Re: 月次報告の確認依頼", "Fri, 10 Oct 2026 11:15:00 +0900", "修正版を添付します。D6 の数式を D2:D5 に広げました。")], start=1):
    em = EmailMessage()
    em["Subject"] = subj; em["From"] = "山田 <yamada@example.com>"; em["To"] = "reviewer@example.com"
    em["Cc"] = "team@example.com"; em["Date"] = date
    em.set_content(body)
    if n == 3:
        em.add_attachment((out / "sample.xlsx").read_bytes(), maintype="application",
                          subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename="月次報告_修正版.xlsx")
    (out / f"mail{n}.eml").write_bytes(bytes(em))

# --- archives: a zip with Japanese names and a nested 7z, attached to a 4th mail ---
import zipfile
import py7zr
with py7zr.SevenZipFile(out / "inner.7z", "w") as z7:
    z7.writestr("7z の中のメモ".encode("utf-8"), "内側/メモ.txt")
with zipfile.ZipFile(out / "添付資料.zip", "w", zipfile.ZIP_DEFLATED) as zf:
    zf.write(out / "sample.docx", "資料/報告書.docx")
    zf.write(out / "inner.7z", "inner.7z")
(out / "inner.7z").unlink()
em = EmailMessage()
em["Subject"] = "Re: Re: Re: 月次報告の確認依頼"; em["From"] = "山田 <yamada@example.com>"; em["To"] = "reviewer@example.com"
em["Date"] = "Sat, 11 Oct 2026 08:00:00 +0900"
em.set_content("関連資料を圧縮して添付します。")
em.add_attachment((out / "添付資料.zip").read_bytes(), maintype="application", subtype="zip", filename="添付資料.zip")
(out / "mail4.eml").write_bytes(bytes(em))

# --- objects.*: content a plain reader drops (SmartArt, legacy shapes, chart sheets) --------
# SmartArt (same data part in all three formats), legacy VML text box, chart sheet, printed
# header, struck-through cells and runs, repeated values and sentences, an embedded object.
DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
DGM_DATA_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"
DGM_DATA_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData"


def _dgm_pt(mid, text="", typ=None):
    t = f' type="{typ}"' if typ else ""
    body = f"<a:p><a:r><a:t>{text}</a:t></a:r></a:p>" if text else "<a:p/>"
    return f'<dgm:pt modelId="{mid}"{t}><dgm:prSet/><dgm:spPr/><dgm:t><a:bodyPr/><a:lstStyle/>{body}</dgm:t></dgm:pt>'


def _dgm_cxn(mid, src, dst, order, typ=None):
    t = f' type="{typ}"' if typ else ""
    return f'<dgm:cxn modelId="{mid}"{t} srcId="{src}" destId="{dst}" srcOrd="{order}" destOrd="0"/>'


# document node 0; 受付, 審査 (with child 書類確認), 承認; a presentation point that must not show up
SMARTART_DATA = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:dataModel xmlns:dgm="{DGM_NS}" xmlns:a="{A_NS}">'
                 "<dgm:ptLst>" + _dgm_pt(0, typ="doc") + _dgm_pt(4, "承認") + _dgm_pt(1, "受付") + _dgm_pt(2, "審査")
                 + _dgm_pt(3, "書類確認") + _dgm_pt(9, "表示用", typ="pres") + "</dgm:ptLst><dgm:cxnLst>"
                 + _dgm_cxn(10, 0, 4, 2) + _dgm_cxn(11, 0, 1, 0) + _dgm_cxn(12, 0, 2, 1) + _dgm_cxn(13, 2, 3, 0)
                 + _dgm_cxn(14, 1, 9, 0, typ="presOf") + "</dgm:cxnLst><dgm:bg/><dgm:whole/></dgm:dataModel>")


def _smartart_frame(prefix, rid, sid=40, name="図表 1"):
    return (f'<{prefix}:graphicFrame macro=""><{prefix}:nvGraphicFramePr><{prefix}:cNvPr id="{sid}" name="{name}"/>'
            f'<{prefix}:cNvGraphicFramePr/></{prefix}:nvGraphicFramePr><{prefix}:xfrm><a:off x="0" y="0"/>'
            f'<a:ext cx="3000000" cy="1500000"/></{prefix}:xfrm><a:graphic><a:graphicData uri="{DGM_NS}">'
            f'<dgm:relIds xmlns:dgm="{DGM_NS}" xmlns:r="{R_NS}" r:dm="{rid}" r:lo="" r:qs="" r:cs=""/>'
            f'</a:graphicData></a:graphic></{prefix}:graphicFrame>')


from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font
ow = openpyxl.Workbook()
ws = ow.active
ws.title = "部品"
for row in [["品名", "数量", "状態"], ["ボルト", 2, "○"], ["ナット", 5, "未定"], ["ワッシャ", "旧品番", "未定"]]:
    ws.append(row)
ws["B4"].font = Font(strike=True)
ws.oddHeader.center.text = "文書番号 DOC-001 第2版"
# a negative shown in brackets, a unit written into the format, a cell with one word struck, and
# the page fields of a printed footer
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
ws.append(["割引", -1200, CellRichText([TextBlock(InlineFont(strike=True), "旧単価"), " 新単価"])])
ws["B5"].number_format = "#,##0;(#,##0)"
ws.append(["件数", 5])
ws["B6"].number_format = '0"件"'
ws.oddFooter.right.text = "&P / &N ページ"
cs = ow.create_chartsheet("グラフ専用")
bar = BarChart()
bar.title = "数量の推移"
bar.add_data(Reference(ws, min_col=2, min_row=1, max_row=3), titles_from_data=True)
cs.add_chart(bar)
ow.save(out / "objects.xlsx")
inject_drawing(out / "objects.xlsx", "xl/worksheets/sheet1.xml", "drawing94",
               _anchor(5, 1, 9, 8, _smartart_frame("xdr", "rIdDgm")))
VML = ('<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
       'xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s1025" type="#_x0000_t202">'
       '<v:textbox><div><font>旧形式の注記: 単位は mm</font></div></v:textbox>'
       '<x:ClientData ObjectType="Text"><x:Anchor>1, 0, 6, 0, 3, 0, 8, 0</x:Anchor></x:ClientData></v:shape></xml>')
inject_parts(out / "objects.xlsx",
             {"xl/diagrams/data1.xml": SMARTART_DATA, "xl/drawings/vmlDrawing9.vml": VML},
             {"xl/drawings/_rels/drawing94.xml.rels": f'<Relationship Id="rIdDgm" Type="{DGM_DATA_REL}" Target="../diagrams/data1.xml"/>',
              "xl/worksheets/_rels/sheet1.xml.rels": '<Relationship Id="rIdVml" Type="http://schemas.openxmlformats.org/'
              'officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing9.vml"/>'},
             [("xl/diagrams/data1.xml", DGM_DATA_TYPE),
              ("xl/drawings/vmlDrawing9.vml", "application/vnd.openxmlformats-officedocument.vmlDrawing")])

od = docx.Document()
od.add_heading("通常時の動作", level=1)
od.add_paragraph("応答がない場合は三回まで再送する。")
od.add_paragraph("送信の前に状態を確認する。")
p = od.add_paragraph("改訂: ")
struck_run = p.add_run("旧仕様では再送しない。")
struck_run.font.strike = True
od.add_heading("異常時の動作", level=1)
od.add_paragraph("応答がない場合は三回まで再送する。")
od.add_paragraph("終了要求の後は再送しない。")
from docx.opc.part import Part as DocxPart
from docx.opc.packuri import PackURI as DocxURI
from docx.oxml import parse_xml
dpart = DocxPart(DocxURI("/word/diagrams/data1.xml"), DGM_DATA_TYPE, SMARTART_DATA.encode("utf-8"), od.part.package)
drid = od.part.relate_to(dpart, DGM_DATA_REL)
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
sp = od.add_paragraph()
sp._p.append(parse_xml(
    f'<w:r xmlns:w="{W_NS}" xmlns:wp="{WP_NS}" xmlns:a="{A_NS}"><w:drawing><wp:inline><wp:extent cx="3000000" cy="1500000"/>'
    f'<wp:docPr id="50" name="図表 1"/><a:graphic><a:graphicData uri="{DGM_NS}"><dgm:relIds xmlns:dgm="{DGM_NS}" '
    f'xmlns:r="{R_NS}" r:dm="{drid}" r:lo="" r:qs="" r:cs=""/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'))
op = od.add_paragraph()
op._p.append(parse_xml(
    f'<w:r xmlns:w="{W_NS}" xmlns:o="urn:schemas-microsoft-com:office:office"><w:object>'
    '<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025" DrawAspect="Icon" ObjectID="_1"/>'
    "</w:object></w:r>"))
od.save(out / "objects.docx")

from pptx.opc.package import Part as PptxPart
from pptx.opc.packuri import PackURI as PptxURI
from pptx.oxml import parse_xml as pptx_parse
op_prs = Presentation()
sl = op_prs.slides.add_slide(op_prs.slide_layouts[5])
sl.shapes.title.text = "承認の流れ"
ppart = PptxPart(PptxURI("/ppt/diagrams/data1.xml"), DGM_DATA_TYPE, op_prs.part.package, SMARTART_DATA.encode("utf-8"))
prid = sl.part.relate_to(ppart, DGM_DATA_REL)
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
sl.shapes._spTree.append(pptx_parse(_smartart_frame("p", prid).replace(
    "<p:graphicFrame", f'<p:graphicFrame xmlns:p="{P_NS}" xmlns:a="{A_NS}"', 1).replace(' macro=""', "", 1)))
# the drawing PowerPoint shows until it lays the SmartArt out again: the same text, split into
# runs differently ("受" + "付"), as PowerPoint often stores it
DSP_NS = "http://schemas.microsoft.com/office/drawing/2008/diagram"
dsp_xml = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dsp:drawing xmlns:dsp="{DSP_NS}" xmlns:a="{A_NS}">'
           '<dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>'
           + "".join(f'<dsp:sp modelId="{{0000000{k}-0000-0000-0000-000000000000}}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/>'
                     f'<dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr/><dsp:txBody><a:bodyPr/><a:lstStyle/><a:p>{runs}</a:p></dsp:txBody></dsp:sp>'
                     for k, runs in enumerate(["<a:r><a:t>受</a:t></a:r><a:r><a:t>付</a:t></a:r>", "<a:r><a:t>審査</a:t></a:r>"]))
           + "</dsp:spTree></dsp:drawing>")
dpart2 = PptxPart(PptxURI("/ppt/diagrams/drawing1.xml"), "application/vnd.ms-office.drawingml.diagramDrawing+xml",
                  op_prs.part.package, dsp_xml.encode("utf-8"))
sl.part.relate_to(dpart2, "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing")
(out / "fig2.png").write_bytes(png)
pic = sl.shapes.add_picture(str(out / "fig2.png"), Inches(5), Inches(4))
pic._element.nvPicPr.cNvPr.set("descr", "承認フローの図")
(out / "fig2.png").unlink()
op_prs.save(out / "objects.pptx")

# --- plan.xml: Microsoft Project XML (what Project and MPXJ write for a .mpp) ---------------
def _ptask(uid, name, level, outline, start, finish, dur_h, pct=0, summary=0, milestone=0, critical=0,
           preds=(), base_finish=None, deadline=None, notes=None, custom=None):
    links = "".join(f"<PredecessorLink><PredecessorUID>{u}</PredecessorUID><Type>{t}</Type><LinkLag>{lag}</LinkLag>"
                    "<LagFormat>7</LagFormat></PredecessorLink>" for u, t, lag in preds)
    base = f"<Baseline><Number>0</Number><Start>{start}</Start><Finish>{base_finish}</Finish></Baseline>" if base_finish else ""
    extra = (f"<Deadline>{deadline}</Deadline>" if deadline else "") + (f"<Notes>{notes}</Notes>" if notes else "")
    ext = (f"<ExtendedAttribute><FieldID>188743731</FieldID><Value>{custom}</Value></ExtendedAttribute>" if custom else "")
    return (f"<Task><UID>{uid}</UID><ID>{uid}</ID><Name>{name}</Name><OutlineNumber>{outline}</OutlineNumber>"
            f"<OutlineLevel>{level}</OutlineLevel><Start>{start}</Start><Finish>{finish}</Finish>"
            f"<Duration>PT{dur_h}H0M0S</Duration><PercentComplete>{pct}</PercentComplete><Summary>{summary}</Summary>"
            f"<Milestone>{milestone}</Milestone><Critical>{critical}</Critical>{extra}{links}{base}{ext}</Task>")


plan = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Project xmlns="http://schemas.microsoft.com/project">'
        "<Name>plan.xml</Name><Title>受注システム更新</Title><Manager>山田</Manager><StartDate>2026-10-01T08:00:00</StartDate>"
        "<FinishDate>2026-11-30T17:00:00</FinishDate><StatusDate>2026-11-06T17:00:00</StatusDate><MinutesPerDay>480</MinutesPerDay>"
        "<ExtendedAttributes><ExtendedAttribute><FieldID>188743731</FieldID><FieldName>Text1</FieldName><Alias>担当部署</Alias>"
        "</ExtendedAttribute></ExtendedAttributes><Tasks>"
        "<Task><UID>0</UID><ID>0</ID><Name>受注システム更新</Name><OutlineLevel>0</OutlineLevel><Summary>1</Summary>"
        "<Work>PT400H0M0S</Work><ActualWork>PT150H0M0S</ActualWork><RemainingWork>PT250H0M0S</RemainingWork>"
        "<BCWS>800</BCWS><BCWP>600</BCWP><ACWP>700</ACWP></Task>"
        + _ptask(1, "設計", 1, "1", "2026-10-01T08:00:00", "2026-10-20T17:00:00", 112, pct=100, summary=1)
        + _ptask(2, "基本設計", 2, "1.1", "2026-10-01T08:00:00", "2026-10-09T17:00:00", 56, pct=100, custom="開発部")
        + _ptask(3, "詳細設計", 2, "1.2", "2026-10-12T08:00:00", "2026-10-20T17:00:00", 56, pct=100, preds=[(2, 1, 0)])
        + _ptask(4, "実装", 1, "2", "2026-10-21T08:00:00", "2026-11-30T17:00:00", 232, pct=30, summary=1)
        + _ptask(5, "画面の実装", 2, "2.1", "2026-10-21T08:00:00", "2026-11-05T17:00:00", 96, pct=60, critical=1,
                 preds=[(3, 1, 0)], base_finish="2026-10-30T17:00:00", deadline="2026-11-02T17:00:00",
                 notes="外部の画面部品の納品待ち。", custom="開発部")
        + _ptask(6, "帳票の実装", 2, "2.2", "2026-10-23T08:00:00", "2026-11-20T17:00:00", 160, pct=10, preds=[(5, 3, 9600)])
        + _ptask(7, "受入判定", 2, "2.3", "2026-11-30T17:00:00", "2026-11-30T17:00:00", 0, milestone=1, critical=1,
                 preds=[(6, 1, 0)])
        # a task outside the logic: no links, a typed-in start date, two days of slack, not started
        + "<Task><UID>8</UID><ID>8</ID><Name>外部調整</Name><OutlineNumber>2.4</OutlineNumber><OutlineLevel>2</OutlineLevel>"
        "<Start>2026-10-26T08:00:00</Start><Finish>2026-10-28T17:00:00</Finish><Duration>PT24H0M0S</Duration>"
        "<PercentComplete>0</PercentComplete><Summary>0</Summary><Milestone>0</Milestone><Critical>0</Critical>"
        "<ConstraintType>2</ConstraintType><ConstraintDate>2026-10-26T08:00:00</ConstraintDate>"
        "<TotalSlack>9600</TotalSlack></Task>"
        + "</Tasks><Resources><Resource><UID>0</UID><Name></Name></Resource><Resource><UID>1</UID><Name>佐藤</Name>"
        "<Type>1</Type><OverAllocated>1</OverAllocated><RemainingWork>PT40H0M0S</RemainingWork></Resource><Resource><UID>2</UID><Name>鈴木</Name><Type>1</Type></Resource></Resources>"
        "<Assignments><Assignment><TaskUID>5</TaskUID><ResourceUID>1</ResourceUID><Units>1</Units></Assignment>"
        "<Assignment><TaskUID>6</TaskUID><ResourceUID>2</ResourceUID><Units>0.5</Units></Assignment></Assignments></Project>")
(out / "plan.xml").write_text(plan, encoding="utf-8")
(out / "plan.mpp").write_bytes(b"not a real project file")

# --- history/: four saved copies of one plan, file names carry the date ---------------------
def _plan(status, tasks, finish):
    st = f"<StatusDate>{status}T17:00:00</StatusDate>" if status else ""
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Project xmlns="http://schemas.microsoft.com/project">'
            f"<Title>受注システム更新</Title><StartDate>2026-10-01T08:00:00</StartDate><FinishDate>{finish}T17:00:00</FinishDate>"
            f"{st}<MinutesPerDay>480</MinutesPerDay><Tasks>" + "".join(tasks) + "</Tasks></Project>")


def _hist(status, design_name, p3, p5, f5, f6, p6, milestone, extra=False):
    tasks = [_ptask(1, "設計", 1, "1", "2026-10-01T08:00:00", "2026-10-20T17:00:00", 112, summary=1),
             _ptask(2, design_name, 2, "1.1", "2026-10-01T08:00:00", "2026-10-09T17:00:00", 56, pct=100),
             _ptask(3, "詳細設計", 2, "1.2", "2026-10-12T08:00:00", "2026-10-20T17:00:00", 56, pct=p3, preds=[(2, 1, 0)]),
             _ptask(4, "実装", 1, "2", "2026-10-21T08:00:00", f"{milestone}T17:00:00", 200, summary=1),
             _ptask(5, "画面の実装", 2, "2.1", "2026-10-21T08:00:00", f"{f5}T17:00:00", 80, pct=p5, preds=[(3, 1, 0)],
                    custom="開発部")]
    if f6:
        tasks.append(_ptask(6, "帳票の実装", 2, "2.2", "2026-10-23T08:00:00", f"{f6}T17:00:00", 120, pct=p6))
    if extra:
        tasks.append(_ptask(8, "移行リハーサル", 2, "2.3", "2026-11-16T08:00:00", "2026-11-25T17:00:00", 64))
    tasks.append(_ptask(7, "受入判定", 2, "2.9", f"{milestone}T17:00:00", f"{milestone}T17:00:00", 0, milestone=1))
    return _plan(status, tasks, milestone).replace("<Tasks>", "<ExtendedAttributes><ExtendedAttribute><FieldID>188743731"
                                                  "</FieldID><Alias>担当部署</Alias></ExtendedAttribute></ExtendedAttributes><Tasks>", 1)


(out / "history").mkdir(exist_ok=True)
(out / "history" / "計画_20261009.xml").write_text(
    _hist("2026-10-09", "基本設計", 20, 0, "2026-10-30", None, 0, "2026-11-20"), encoding="utf-8")
# status date left at the previous report: should be flagged
(out / "history" / "計画_20261023.xml").write_text(
    _hist("2026-10-09", "基本設計", 100, 30, "2026-11-02", "2026-11-18", 0, "2026-11-27"), encoding="utf-8")
(out / "history" / "計画_20261106.xml").write_text(
    _hist("2026-11-06", "基本設計（改）", 100, 60, "2026-11-05", "2026-11-20", 10, "2026-11-30", extra=True), encoding="utf-8")
# no status date: ordered by the file name; nothing moved, so progress stalled
(out / "history" / "計画_20261113.xml").write_text(
    _hist(None, "基本設計（改）", 100, 60, "2026-11-05", "2026-11-20", 10, "2026-11-30", extra=True), encoding="utf-8")


# --- flow.vsdx: a Visio business flow with two lanes -------------------------------------------
# glued sequence flows, a dashed message line whose ends are only near its shapes, a decision
# label written as a separate text box, a data object riding on the message, an annotation.
VNS = "http://schemas.microsoft.com/office/visio/2012/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _vcells(**kv):
    return "".join(f'<Cell N="{k}" V="{v}"/>' for k, v in kv.items())


def _vshape(sid, text="", master=None, **cells):
    m = f' Master="{master}"' if master else ""
    t = f"<Text>{text}</Text>" if text else ""
    return f'<Shape ID="{sid}" Type="Shape"{m}>{_vcells(**cells)}{t}</Shape>'


def _vline(sid, master, x1, y1, x2, y2, text="", dashed=False):
    extra = {"LinePattern": 2} if dashed else {}
    return _vshape(sid, text, master, BeginX=x1, BeginY=y1, EndX=x2, EndY=y2, PinX=(x1 + x2) / 2,
                   PinY=(y1 + y2) / 2, Width=abs(x2 - x1) or 0.1, Height=abs(y2 - y1) or 0.1, **extra)


page = "".join([
    _vshape(1, "窓口", 1, PinX=2, PinY=4, Width=3, Height=8),            # lane: left column
    _vshape(2, "審査課", 1, PinX=6, PinY=4, Width=3, Height=8),          # lane: right column
    _vshape(10, "", 2, PinX=2, PinY=7, Width=0.5, Height=0.5),            # start event
    _vshape(11, "申請受付", 3, PinX=2, PinY=5.5, Width=1.5, Height=0.8),
    _vshape(12, "", 4, PinX=2, PinY=3.5, Width=0.8, Height=0.8),         # gateway
    _vshape(13, "受理通知", 3, PinX=2, PinY=1.5, Width=1.5, Height=0.8),
    _vshape(14, "内容審査", 3, PinX=6, PinY=3.5, Width=1.5, Height=0.8),
    _vshape(15, "申請書", 6, PinX=4, PinY=6.2, Width=0.5, Height=0.6),   # data object
    _vshape(16, "受理の場合", None, PinX=2.4, PinY=2.6, Width=0.9, Height=0.3),
    _vshape(17, "書類の不備は電話で確認する", None, PinX=0.6, PinY=5.5, Width=1.0, Height=0.5),
    _vline(20, 5, 2, 6.75, 2, 5.9),                        # start -> 申請受付 (glued)
    _vline(21, 5, 2, 5.1, 2, 3.9),                         # 申請受付 -> gateway (glued)
    _vline(22, 5, 2, 3.1, 2, 1.9),                         # gateway -> 受理通知 (glued, label nearby)
    _vline(23, 7, 2.8, 5.4, 5.2, 3.6, dashed=True),        # 申請受付 -> 内容審査, not glued
    _vline(24, 8, 4, 5.9, 4, 4.5, dashed=True),            # 申請書 rides on line 23
    _vline(25, 8, 1.12, 5.5, 1.25, 5.5, dashed=True),      # annotation -> 申請受付, not glued
])
connects = "".join(f'<Connect FromSheet="{a}" FromCell="{c}" ToSheet="{b}"/>' for a, c, b in [
    (20, "BeginX", 10), (20, "EndX", 11), (21, "BeginX", 11), (21, "EndX", 12), (22, "BeginX", 12),
    (22, "EndX", 13), (24, "BeginX", 15), (24, "EndX", 23)])
masters = "".join(f'<Master ID="{i}" NameU="{n}"/>' for i, n in [
    (1, "Pool / Lane"), (2, "Start Event"), (3, "Task"), (4, "Gateway"), (5, "Sequence Flow"),
    (6, "Data Object"), (7, "Message Flow"), (8, "Association")])
with zipfile.ZipFile(out / "flow.vsdx", "w", zipfile.ZIP_DEFLATED) as vz:
    vz.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8"?><Types '
                'xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
    vz.writestr("visio/masters/masters.xml", f'<Masters xmlns="{VNS}">{masters}</Masters>')
    vz.writestr("visio/pages/pages.xml", f'<Pages xmlns="{VNS}" xmlns:r="{RNS}"><Page ID="0" NameU="申請"><Rel '
                'r:id="rId1"/></Page></Pages>')
    vz.writestr("visio/pages/_rels/pages.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/'
                'package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/'
                '2010/relationships/page" Target="page1.xml"/></Relationships>')
    vz.writestr("visio/pages/page1.xml", f'<PageContents xmlns="{VNS}"><Shapes>{page}</Shapes>'
                f"<Connects>{connects}</Connects></PageContents>")

# --- nested.docx: a table inside a table cell --------------------------------------------------
nd = docx.Document()
outer = nd.add_table(rows=1, cols=2)
outer.cell(0, 0).text = "申請者"
inner = outer.cell(0, 1).add_table(rows=2, cols=2)
inner.cell(0, 0).text = "氏名"; inner.cell(0, 1).text = "山田"
inner.cell(1, 0).text = "対象者との続柄"; inner.cell(1, 1).text = "本人"
nd.save(out / "nested.docx")

# --- ruby.docx: furigana as Word stores it (w:ruby with w:rt and w:rubyBase) ------------------
rb = docx.Document()
rp = rb.add_paragraph("SNS等を通じた")
rp._p.append(parse_xml(
    f'<w:r xmlns:w="{W_NS}"><w:ruby><w:rubyPr><w:rubyAlign w:val="distributeSpace"/></w:rubyPr>'
    '<w:rt><w:r><w:t>ひぼう</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>誹謗</w:t></w:r></w:rubyBase></w:ruby></w:r>'))
rp.add_run("中傷への対策を進める。")
rb.save(out / "ruby.docx")

# --- shapes.docx: Word layouts that must be read as laid out ---------------------------------
# a "（１）" subsection typed in body style, a line break inside a paragraph, a one-column framed
# box, a table whose first row is a title spanning it with an empty spacer column, a text box in
# a cell, a Kangxi radical typed for the ideograph, and footnotes whose ids are not 1 and 2
sd = docx.Document()
sd.add_heading("対象業務", level=2)
sd.add_paragraph("（１）申請の受付")
lb = sd.add_paragraph("一行目の文")
lb.add_run().add_break()
lb.add_run("二行目の文")
sd.add_paragraph("（２）審査の流れ")
sd.add_paragraph("審査は窓口で行う。")
sd.add_paragraph("（１）概要について")         # a summary list of subsections: stays paragraphs
sd.add_paragraph("（２）詳細について")
for part, rows in ((1, (("項目", "内容"), ("期限", "月末"))), (2, (("項目", "内容"), ("提出先", "窓口")))):
    tb = sd.add_table(rows=2, cols=2)       # one table broken over a page, the header repeated
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            tb.cell(r, c).text = v
    if part == 1:
        sd.add_paragraph("")
sd.add_heading("③ 第三の施策", level=4)        # ④ typed bold in body style is its sibling
sd.add_paragraph("本文。")
sd.add_paragraph().add_run("④ 第四の施策").bold = True
sd.add_paragraph("本文。")
sd.add_paragraph().add_run("ア 小項目の見出し").bold = True     # bold sub-heading below the last level
sd.add_paragraph("表1-1　要件の一覧")                         # a caption typed as text
req = sd.add_table(rows=2, cols=1)
req.cell(0, 0).text = "一つ目の要件"
req.cell(1, 0).text = "二つ目の要件"
sd.add_paragraph("本文。")
ctl = sd.add_table(rows=1, cols=2)           # an answer cell wrapped in a content control, as forms do
ctl.cell(0, 0).text = "回答欄"
tc = ctl.rows[0]._tr.tc_lst[1]
tc.getparent().replace(tc, parse_xml(
    f'<w:sdt xmlns:w="{W_NS}"><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent>'
    '<w:tc><w:tcPr/><w:sdt><w:sdtContent><w:p><w:r><w:t>ここに入力してください</w:t></w:r></w:p>'
    '</w:sdtContent></w:sdt></w:tc></w:sdtContent></w:sdt>'))
ctl._tbl.tblPr.append(parse_xml(f'<w:tblCaption xmlns:w="{W_NS}" w:val="回答の表"/>'))
sd.add_paragraph("次の表。")
lay = sd.add_table(rows=2, cols=2)           # no style, no borders: a layout, row 1 is data
lay.style = None
for r, row in enumerate((("①開放", "③安全"), ("②公平", "④浸透"))):
    for c, v in enumerate(row):
        lay.cell(r, c).text = v
box = sd.add_table(rows=1, cols=1)
box.cell(0, 0).text = "留意事項"
box.cell(0, 0).add_paragraph("箱の中の二行目")
grid = sd.add_table(rows=3, cols=3)
title = grid.cell(0, 0).merge(grid.cell(0, 2))
title.text = "申請日"
grid.cell(1, 0).text = "氏名"; grid.cell(1, 2).text = "山田"
grid.cell(2, 0).text = "住所"; grid.cell(2, 2).text = "東京都"
cellbox = sd.add_table(rows=1, cols=2)
cellbox.cell(0, 0).text = "備考"
cellbox.cell(0, 1).paragraphs[0]._p.append(parse_xml(
    f'<w:r xmlns:w="{W_NS}" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:drawing><wp:inline>'
    '<wp:extent cx="900000" cy="300000"/><wp:docPr id="7" name="Text Box 7"/><a:graphic>'
    '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>'
    '<wps:txbx><w:txbxContent><w:p><w:r><w:t>枠内の注記</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
    '</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'))
sd.add_heading("第七段の見出し", level=7)      # below the six levels Markdown has
note = sd.add_paragraph("地⽅の制度")
for nid in ("5", "9"):
    note._p.append(parse_xml(f'<w:r xmlns:w="{W_NS}"><w:footnoteReference w:id="{nid}"/></w:r>'))
sd.save(out / "shapes.docx")
import zipfile
with zipfile.ZipFile(out / "shapes.docx", "a") as z:
    z.writestr("word/footnotes.xml",
               f'<w:footnotes xmlns:w="{W_NS}">'
               '<w:footnote w:id="5"><w:p><w:r><w:t>最初の注</w:t></w:r></w:p></w:footnote>'
               '<w:footnote w:id="9"><w:p><w:r><w:t>二番目の注</w:t></w:r></w:p></w:footnote></w:footnotes>')

# --- drawings.docx: figures drawn with shapes, which have no picture in the file ----------------
# a canvas holding two labelled boxes and a connector, a shape with no text, a lone text box (read
# as a text box, not a figure), and a VML line as older Word saved it
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
DRAW_NS = (f'xmlns:w="{W_NS}" xmlns:wps="{WPS}" '
           'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" '
           'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
           'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
           'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"')


def wsp(sid, x, y, cx, cy, geom="rect", text=None, connector=False):
    nv = "<wps:cNvCnPr/>" if connector else "<wps:cNvSpPr/>"
    body = (f'<wps:txbx><w:txbxContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
            if text else "")
    return (f'<wps:wsp><wps:cNvPr id="{sid}" name="Shape {sid}"/>{nv}<wps:spPr><a:xfrm><a:off x="{x}" y="{y}"/>'
            f'<a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill><a:ln w="12700"><a:solidFill>'
            f'<a:srgbClr val="2F528F"/></a:solidFill></a:ln></wps:spPr>{body}<wps:bodyPr/></wps:wsp>')


def inline(did, uri, inner, cx=3600000, cy=900000):
    return (f'<w:r {DRAW_NS}><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
            f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>'
            f'<wp:docPr id="{did}" name="Drawing {did}"/><wp:cNvGraphicFramePr/><a:graphic>'
            f'<a:graphicData uri="{uri}">{inner}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')


dd = docx.Document()
dd.add_heading("処理の流れ", level=1)
dd.add_paragraph("図1 受付から審査まで")
dd.add_paragraph()._p.append(parse_xml(inline(
    11, "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    '<wpc:wpc><wpc:bg/><wpc:whole/>' + wsp(1, 0, 0, 1080000, 540000, text="受付")
    + wsp(2, 2520000, 0, 1080000, 540000, text="審査")
    + wsp(3, 1080000, 270000, 1440000, 0, geom="straightConnector1", connector=True) + '</wpc:wpc>')))
dd.add_paragraph("図2 印だけの図")
dd.add_paragraph()._p.append(parse_xml(inline(12, WPS, wsp(4, 0, 0, 720000, 720000, geom="ellipse"),
                                              cx=720000, cy=720000)))
dd.add_paragraph()._p.append(parse_xml(inline(13, WPS, wsp(5, 0, 0, 1800000, 360000, text="単独の注記"),
                                              cx=1800000, cy=360000)))
dd.add_paragraph("図3 古い形式の線")
dd.add_paragraph()._p.append(parse_xml(
    f'<w:r {DRAW_NS}><w:pict><v:line from="0,0" to="100pt,0" strokeweight="1pt"/></w:pict></w:r>'))
# neither is a figure: the horizontal rule older Word wrote, and a text box shaped as storage
dd.add_paragraph()._p.append(parse_xml(
    f'<w:r {DRAW_NS}><w:pict><v:rect style="width:0;height:1.5pt" o:hralign="center" o:hrstd="t" o:hr="t"/>'
    '</w:pict></w:r>'))
dd.add_paragraph()._p.append(parse_xml(inline(14, WPS, wsp(6, 0, 0, 900000, 540000, geom="flowChartOnlineStorage",
                                                       text="DB"), cx=900000, cy=540000)))
dd.add_paragraph("本文の終わり。")
dd.save(out / "drawings.docx")

# --- inline.docx: run formatting, header boxes and tables, spaced labels, a figure in a caption ---
idoc = docx.Document()
ip = idoc.add_paragraph("通常の文 ")
ip.add_run("斜体の語").italic = True
ip.add_run("と")
ip.add_run("下線の語").underline = True
ip.add_run("と")
for piece in ("削除", "した語"):                 # one phrase Word split into two struck runs
    ip.add_run(piece).font.strike = True
idoc.add_paragraph("申 請 書")
idoc.add_paragraph("*1 本書は*2を参照")          # typed note marks, not emphasis
qp = idoc.add_paragraph("これは")
qp.add_run("「重要」").italic = True          # emphasis beside brackets: written as a tag
qp.add_run("です。")
fp = idoc.add_paragraph("面積は10 m")             # raised, lowered, bold and highlighted runs
fp.add_run("2").font.superscript = True
fp.add_run("、水はH")
fp.add_run("2").font.subscript = True
fp.add_run("Oで、")
fp.add_run("必須").bold = True
fp.add_run("の欄と")
fp.add_run("要確認").font.highlight_color = docx.enum.text.WD_COLOR_INDEX.YELLOW
fp.add_run("の欄。")
bp = idoc.add_paragraph()                       # bold as a whole: a bold line, not bold inside one
for piece in ("全体が太字の", "短い行"):
    bp.add_run(piece).bold = True
lt = idoc.add_table(rows=1, cols=3)
lt.cell(0, 0).text = "補 装 具"
lt.cell(0, 1).text = "車いす"
lt.cell(0, 2).text = "男　女"                   # options to circle: kept apart
hdr = idoc.sections[0].header
hdr.paragraphs[0].text = "見出しの行"
ht = hdr.add_table(rows=1, cols=2, width=docx.shared.Cm(10))
ht.cell(0, 0).text = "文書番号"
ht.cell(0, 1).text = "A-001"
hdr.paragraphs[0]._p.append(parse_xml(inline(21, WPS, wsp(7, 0, 0, 900000, 300000, text="社外秘"),
                                             cx=900000, cy=300000)))
cap = idoc.add_paragraph()
cap.add_run().add_picture(io.BytesIO(png))
cap.add_run("図1 構成の説明")
idoc.save(out / "inline.docx")

# --- numbering.docx: two nums of one list (the second restarts it), kana numbers, bold labels ---
from docx.oxml import parse_xml as _px                                   # noqa: E402
ndoc = docx.Document()
W_DECL = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
numbering = ndoc.part.numbering_part.element
for k, (aid, fmt, text) in enumerate([("90", "decimal", "[%1]"), ("91", "aiueoFullWidth", "%1"), ("92", "aiueo", "%1)")]):
    numbering.insert(k, _px(f'<w:abstractNum {W_DECL} w:abstractNumId="{aid}"><w:lvl w:ilvl="0"><w:start w:val="1"/>'
                            f'<w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/></w:lvl></w:abstractNum>'))
numbering.append(_px(f'<w:num {W_DECL} w:numId="901"><w:abstractNumId w:val="90"/></w:num>'))
numbering.append(_px(f'<w:num {W_DECL} w:numId="902"><w:abstractNumId w:val="90"/>'
                     '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>'))
numbering.append(_px(f'<w:num {W_DECL} w:numId="903"><w:abstractNumId w:val="91"/></w:num>'))
numbering.append(_px(f'<w:num {W_DECL} w:numId="904"><w:abstractNumId w:val="92"/></w:num>'))


def numbered(text, nid):
    para = ndoc.add_paragraph(text)
    para._p.get_or_add_pPr().append(_px(f'<w:numPr {W_DECL}><w:ilvl w:val="0"/><w:numId w:val="{nid}"/></w:numPr>'))


for text, nid in [("一番目の項目", 901), ("二番目の項目", 901), ("三番目の項目", 901),
                  ("振り直した項目", 902), ("続きの項目", 901), ("カナの一つ目", 903), ("カナの二つ目", 903),
                  ("半角カナの項目", 904)]:
    numbered(text, nid)
sp = ndoc.add_paragraph()                       # "（１）" typed bold: still a subsection heading
sp.add_run("（１）").bold = True
sp.add_run("概要について")
cp = ndoc.add_paragraph()                       # a caption typed with its number in bold
cp.add_run("表1").bold = True
cp.add_run(" 一覧の説明")
ct = ndoc.add_table(rows=2, cols=1)
ct.cell(0, 0).text = "区分の名前"
ct.cell(1, 0).text = "区分の値"
# a clause list as legal templates build it: the styles carry the numbering, the levels name
# styles (lvl/pStyle), which Word does not use for a style that sets no level, a style may set
# only its level and inherit the list, and the definition sits behind a list style
# (numStyleLink -> styleLink)
numbering.insert(3, _px(
    f'<w:abstractNum {W_DECL} w:abstractNumId="93"><w:styleLink w:val="ClauseList"/>'
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Clause1"/><w:lvlText w:val="%1."/></w:lvl>'
    '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Clause2"/><w:lvlText w:val="%1.%2"/></w:lvl>'
    '<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%3)"/></w:lvl></w:abstractNum>'))
numbering.insert(4, _px(f'<w:abstractNum {W_DECL} w:abstractNumId="94"><w:numStyleLink w:val="ClauseList"/></w:abstractNum>'))
numbering.append(_px(f'<w:num {W_DECL} w:numId="905"><w:abstractNumId w:val="94"/></w:num>'))
numbering.append(_px(f'<w:num {W_DECL} w:numId="906"><w:abstractNumId w:val="93"/>'
                     '<w:lvlOverride w:ilvl="1"><w:startOverride w:val="1"/></w:lvlOverride>'
                     '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>'))
styles = ndoc.styles.element
for sid, based, numpr in (("Clause1", None, '<w:numId w:val="905"/>'), ("Clause2", "Clause1", ""),
                          ("Clause3", "Clause1", '<w:ilvl w:val="2"/>')):
    styles.append(_px(f'<w:style {W_DECL} w:type="paragraph" w:styleId="{sid}"><w:name w:val="{sid}"/>'
                      + (f'<w:basedOn w:val="{based}"/>' if based else "")
                      + (f'<w:pPr><w:numPr>{numpr}</w:numPr></w:pPr>' if numpr else "") + '</w:style>'))
for text, sid in (("Definitions", "Clause1"), ("Obligations", "Clause1"), ("The first duty", "Clause2"),
                  ("The second duty", "Clause2"), ("an inherited item", "Clause3")):
    ndoc.add_paragraph(text, style=sid)
# names the definition directly, not through the list style: a list of its own, so it reads 1.1
numbered("A sub clause started again", 906)
nested = ndoc.paragraphs[-1]._p.pPr.numPr
nested.ilvl.val = 1
ndoc.save(out / "numbering.docx")

# emf.docx (Windows only: the metafile is drawn with GDI): a picture saved as EMF, which most
# Markdown viewers cannot show
if sys.platform == "win32":
    import ctypes
    from ctypes import wintypes
    gdi = ctypes.windll.gdi32
    gdi.CreateEnhMetaFileW.restype = wintypes.HDC
    gdi.CreateEnhMetaFileW.argtypes = [wintypes.HDC, wintypes.LPCWSTR, ctypes.c_void_p, wintypes.LPCWSTR]
    gdi.Rectangle.argtypes = [wintypes.HDC] + [ctypes.c_int] * 4
    gdi.CloseEnhMetaFile.restype = wintypes.HANDLE
    gdi.CloseEnhMetaFile.argtypes = [wintypes.HDC]
    gdi.DeleteEnhMetaFile.argtypes = [wintypes.HANDLE]
    emf_path = out / "box.emf.tmp"
    dc = gdi.CreateEnhMetaFileW(None, str(emf_path), None, None)
    gdi.Rectangle(dc, 10, 10, 300, 200)
    gdi.DeleteEnhMetaFile(gdi.CloseEnhMetaFile(dc))
    ed = docx.Document()
    ed.add_paragraph("図1 メタファイルの図")
    ed.add_picture(io.BytesIO(png))              # then its bytes and type become the metafile's
    pic = [p for p in ed.part.package.parts if str(p.partname).startswith("/word/media/")][0]
    pic._blob = emf_path.read_bytes()
    pic._content_type = "image/x-emf"
    pic.partname = PackURI("/word/media/image1.emf")
    emf_path.unlink()
    ed.save(out / "emf.docx")

# --- csv ---
(out / "sample.csv").write_text("名前,年齢\n太郎,30\n花子,25\n", encoding="cp932")
print("samples written to", out)
