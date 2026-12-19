#!/usr/bin/env python3
"""Generates OfficeViewer stress-test files and measures Android scroll jank via dumpsys gfxinfo framestats."""

from __future__ import annotations

import argparse
import math
import os
import re
import struct
import subprocess
import sys
import time
import zipfile
import zlib
from pathlib import Path

PACKAGE = "com.officeviewer.sample"
ACTIVITY = f"{PACKAGE}/.MainActivity"
DEVICE_DIR = "/data/local/tmp/office_bench"


def make_png(w: int, h: int, seed: int) -> bytes:
    """Builds a deterministic RGB PNG with a gradient + diagonal stripes so it's realistic to decode."""
    def chunk(ctype: bytes, data: bytes) -> bytes:
        return struct.pack(">I4s", len(data), ctype) + data + struct.pack(">I", zlib.crc32(ctype + data) & 0xFFFFFFFF)

    rows = bytearray()
    r0 = (seed * 53) % 200 + 30
    g0 = (seed * 97) % 200 + 30
    b0 = (seed * 131) % 200 + 30
    for y in range(h):
        rows.append(0)
        dy = (y * 255) // max(1, h - 1)
        for x in range(w):
            stripe = 40 if ((x + y + seed * 17) // 16) % 2 == 0 else 0
            rows.append((r0 + (x * 120) // max(1, w) + stripe) & 0xFF)
            rows.append((g0 + dy // 2) & 0xFF)
            rows.append((b0 + stripe) & 0xFF)
    ihdr = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(bytes(rows), 3)) + chunk(b"IEND", b"")


def chart_xml(title: str, seed: int) -> str:
    vals1 = [((seed * 7 + i * 19) % 85) + 15 for i in range(6)]
    vals2 = [((seed * 11 + i * 23) % 70) + 10 for i in range(6)]
    cats = "".join(f'<c:pt idx="{i}"><c:v>Q{i+1}</c:v></c:pt>' for i in range(6))
    p1 = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(vals1))
    p2 = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(vals2))
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{title}</a:t></a:r></a:p></c:rich></c:tx></c:title>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/><c:grouping val="clustered"/>
        <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Doanh thu</c:v></c:tx>
          <c:spPr><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></c:spPr>
          <c:cat><c:strLit><c:ptCount val="6"/>{cats}</c:strLit></c:cat>
          <c:val><c:numLit><c:ptCount val="6"/>{p1}</c:numLit></c:val>
        </c:ser>
        <c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>Chi phí</c:v></c:tx>
          <c:spPr><a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill></c:spPr>
          <c:cat><c:strLit><c:ptCount val="6"/>{cats}</c:strLit></c:cat>
          <c:val><c:numLit><c:ptCount val="6"/>{p2}</c:numLit></c:val>
        </c:ser>
        <c:axId val="1"/><c:axId val="2"/>
      </c:barChart>
      <c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>
      <c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/></c:legend>
  </c:chart>
</c:chartSpace>"""


def generate_word(path: Path, sections: int = 55) -> None:
    """Builds a ~60-page DOCX with headings, paragraphs, bordered tables, 8 PNGs, 6 charts, header/footer & comments."""
    n_imgs = 8
    n_charts = 6
    body = []
    comments = []
    cid = 0
    docpr_id = 1

    for s in range(sections):
        if s > 0:
            body.append('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
        body.append(
            f'<w:p><w:pPr><w:spacing w:before="120" w:after="120"/></w:pPr>'
            f'<w:r><w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="32"/></w:rPr>'
            f'<w:t>Chương {s + 1}: Báo cáo hiệu năng hiển thị tài liệu Word dài</w:t></w:r></w:p>'
        )
        for p in range(4):
            c_start = c_end = c_ref = ""
            if p == 1 and s % 3 == 0:
                c_start = f'<w:commentRangeStart w:id="{cid}"/>'
                c_end = f'<w:commentRangeEnd w:id="{cid}"/>'
                c_ref = f'<w:r><w:commentReference w:id="{cid}"/></w:r>'
                comments.append(
                    f'<w:comment w:id="{cid}" w:author="QA Bot" w:date="2026-12-19T10:00:00Z">'
                    f'<w:p><w:r><w:t>Kiểm tra hiển thị đoạn {p+1} chương {s+1}.</w:t></w:r></w:p></w:comment>'
                )
                cid += 1
            body.append(
                f'<w:p><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr>'
                f'<w:r><w:t xml:space="preserve">Đoạn {p + 1} của trang {s + 1}: </w:t></w:r>'
                f'{c_start}<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Nội dung tiếng Việt có dấu đầy đủ</w:t></w:r>{c_end}{c_ref}'
                f'<w:r><w:t xml:space="preserve"> dùng để kiểm chứng tốc độ đo chữ, vẽ khung hình và bộ nhớ khi người dùng cuộn nhanh liên tục qua hàng chục trang văn bản phức tạp có bảng biểu, ảnh bitmap và biểu đồ nhúng.</w:t></w:r></w:p>'
            )
        # Styled 4x4 table on every page
        rows = []
        for r in range(5):
            cells = []
            for c in range(4):
                shd = '<w:shd w:val="clear" w:fill="D9E2F3"/>' if r == 0 else (
                    '<w:shd w:val="clear" w:fill="F7F9FC"/>' if r % 2 == 0 else ''
                )
                bold = '<w:b/>' if r == 0 else ''
                txt = f'Cột {c + 1}' if r == 0 else f'Mục {s + 1}.{r}.{c + 1} · {(s + 1) * (r + 1) * 1250:,}'
                cells.append(
                    f'<w:tc><w:tcPr><w:tcW w:w="2250" w:type="dxa"/>{shd}</w:tcPr>'
                    f'<w:p><w:r><w:rPr>{bold}<w:sz w:val="20"/></w:rPr><w:t>{txt}</w:t></w:r></w:p></w:tc>'
                )
            rows.append(f'<w:tr>{"".join(cells)}</w:tr>')
        body.append(
            '<w:tbl><w:tblPr><w:tblBorders>'
            '<w:top w:val="single" w:sz="4" w:color="BFBFBF"/>'
            '<w:bottom w:val="single" w:sz="4" w:color="BFBFBF"/>'
            '<w:left w:val="single" w:sz="4" w:color="BFBFBF"/>'
            '<w:right w:val="single" w:sz="4" w:color="BFBFBF"/>'
            '<w:insideH w:val="dashed" w:sz="4" w:color="D0D0D0"/>'
            '<w:insideV w:val="single" w:sz="4" w:color="D0D0D0"/>'
            '</w:tblBorders></w:tblPr>'
            '<w:tblGrid><w:gridCol w:w="2250"/><w:gridCol w:w="2250"/><w:gridCol w:w="2250"/><w:gridCol w:w="2250"/></w:tblGrid>'
            f'{"".join(rows)}</w:tbl>'
        )
        # Embed image on every 2nd page, chart on every 3rd page
        if s % 2 == 0:
            rid = f"rIdImg{(s // 2) % n_imgs + 1}"
            cx, cy = 4200000, 2100000
            body.append(
                f'<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
                f'<wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{docpr_id}" name="Pic{docpr_id}"/>'
                f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                f'<pic:blipFill><a:blip r:embed="{rid}"/></pic:blipFill>'
                f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm></pic:spPr>'
                f'</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
            )
            docpr_id += 1
        if s % 3 == 1:
            rid = f"rIdChart{(s // 3) % n_charts + 1}"
            cx, cy = 4800000, 2400000
            body.append(
                f'<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
                f'<wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{docpr_id}" name="Chart{docpr_id}"/>'
                f'<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                f'<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="{rid}"/>'
                f'</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
            )
            docpr_id += 1

    sect_pr = (
        '<w:sectPr>'
        '<w:headerReference w:type="default" r:id="rIdHdr"/>'
        '<w:footerReference w:type="default" r:id="rIdFtr"/>'
        '<w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567"/>'
        '</w:sectPr>'
    )
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<w:body>{"".join(body)}{sect_pr}</w:body></w:document>'
    )
    rels = [
        '<Relationship Id="rIdHdr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
        '<Relationship Id="rIdFtr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
        '<Relationship Id="rIdCmt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>',
    ]
    ct_overrides = [
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
        '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>',
        '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>',
    ]
    for i in range(1, n_imgs + 1):
        rels.append(f'<Relationship Id="rIdImg{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image{i}.png"/>')
    for i in range(1, n_charts + 1):
        rels.append(f'<Relationship Id="rIdChart{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart{i}.xml"/>')
        ct_overrides.append(f'<Override PartName="/word/charts/chart{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/>'
            f'{"".join(ct_overrides)}</Types>',
        )
        z.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
            '</Relationships>',
        )
        z.writestr(
            "word/_rels/document.xml.rels",
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(rels)}</Relationships>',
        )
        z.writestr("word/document.xml", document_xml)
        z.writestr(
            "word/header1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:p><w:r><w:rPr><w:color w:val="666666"/><w:sz w:val="18"/></w:rPr><w:t>OfficeViewer Stress Benchmark — Word 60 trang</w:t></w:r></w:p></w:hdr>',
        )
        z.writestr(
            "word/footer1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:p><w:pPr><w:jc w:val="right"/></w:pPr>'
            '<w:r><w:t xml:space="preserve">Trang </w:t></w:r>'
            '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
            '<w:r><w:t xml:space="preserve"> / </w:t></w:r>'
            '<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>60</w:t></w:r></w:fldSimple></w:p></w:ftr>',
        )
        z.writestr(
            "word/comments.xml",
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{"".join(comments)}</w:comments>',
        )
        for i in range(1, n_imgs + 1):
            z.writestr(f"word/media/image{i}.png", make_png(640, 320, i))
        for i in range(1, n_charts + 1):
            z.writestr(f"word/charts/chart{i}.xml", chart_xml(f"Biểu đồ Word #{i}", i))


def generate_excel(path: Path, num_rows: int = 50_000) -> None:
    """Builds a 50k-row x 12-col XLSX with freeze panes, borders, fills, 200 merges, 200 comments, data bars & 4 charts."""
    cols = "ABCDEFGHIJKL"
    headers = ["Mã", "Khu vực", "Sản phẩm", "Danh mục", "Ngày", "SL", "Đơn giá", "Doanh thu", "Chi phí", "Lợi nhuận", "Tỷ lệ", "Ghi chú"]
    regions = ["Miền Bắc", "Miền Trung", "Miền Nam", "Xuất khẩu"]
    cats = ["Văn phòng phẩm", "Thiết bị", "Phụ kiện", "Phần mềm"]

    styles_xml = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="#,##0"/>
    <numFmt numFmtId="165" formatCode="0.0%"/>
  </numFmts>
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF2F6FC"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/></border>
    <border>
      <left style="thin"><color rgb="FFD0D7DE"/></left>
      <right style="thin"><color rgb="FFD0D7DE"/></right>
      <top style="dashed"><color rgb="FFD0D7DE"/></top>
      <bottom style="thin"><color rgb="FFD0D7DE"/></bottom>
    </border>
  </borders>
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFill="1" applyBorder="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="165" fontId="0" fillId="3" borderId="1" applyNumberFormat="1" applyFill="1" applyBorder="1"/>
  </cellXfs>
</styleSheet>"""

    merges = []
    comments = []
    sheet_parts = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheetViews><sheetView tabSelected="1" workbookViewId="0">'
        '<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>'
        '</sheetView></sheetViews>'
        '<cols>'
        '<col min="1" max="1" width="10" customWidth="1"/>'
        '<col min="2" max="4" width="16" customWidth="1"/>'
        '<col min="5" max="5" width="12" customWidth="1"/>'
        '<col min="6" max="11" width="13" customWidth="1"/>'
        '<col min="12" max="12" width="24" customWidth="1"/>'
        '</cols><sheetData>'
    ]
    # Row 1: merged banner
    merges.append("A1:L1")
    sheet_parts.append(
        '<row r="1" ht="24" customHeight="1">'
        '<c r="A1" s="1" t="inlineStr"><is><t>BÁO CÁO DỮ LIỆU STRESS BENCHMARK 50.000 DÒNG</t></is></c>'
        '</row>'
    )
    # Row 2: header row
    hcells = "".join(f'<c r="{cols[i]}2" s="1" t="inlineStr"><is><t>{h}</t></is></c>' for i, h in enumerate(headers))
    sheet_parts.append(f'<row r="2" ht="20" customHeight="1">{hcells}</row>')

    # Data rows 3..num_rows
    for r in range(3, num_rows + 1):
        if r % 250 == 0 and len(merges) < 200:
            merges.append(f"B{r}:D{r}")
            sheet_parts.append(
                f'<row r="{r}">'
                f'<c r="A{r}" s="3" t="inlineStr"><is><t>G{r}</t></is></c>'
                f'<c r="B{r}" s="3" t="inlineStr"><is><t>Nhóm tổng hợp dòng {r}</t></is></c>'
                f'<c r="H{r}" s="4"><v>{r * 1000}</v></c>'
                f'<c r="J{r}" s="4"><v>{r * 350}</v></c>'
                f'</row>'
            )
            continue
        alt = r % 2 == 0
        st_txt = 3 if alt else 2
        qty = (r % 97) + 1
        price = ((r * 37) % 900 + 100) * 1000
        rev = qty * price
        cost = int(rev * 0.68)
        prof = rev - cost
        ratio = prof / rev
        sheet_parts.append(
            f'<row r="{r}">'
            f'<c r="A{r}" s="{st_txt}" t="inlineStr"><is><t>SP{r:05d}</t></is></c>'
            f'<c r="B{r}" s="{st_txt}" t="inlineStr"><is><t>{regions[r % 4]}</t></is></c>'
            f'<c r="C{r}" s="{st_txt}" t="inlineStr"><is><t>Hàng hoá số {r}</t></is></c>'
            f'<c r="D{r}" s="{st_txt}" t="inlineStr"><is><t>{cats[r % 4]}</t></is></c>'
            f'<c r="E{r}" s="{st_txt}" t="inlineStr"><is><t>{(r % 28) + 1:02d}/{(r % 12) + 1:02d}/2026</t></is></c>'
            f'<c r="F{r}" s="4"><v>{qty}</v></c>'
            f'<c r="G{r}" s="4"><v>{price}</v></c>'
            f'<c r="H{r}" s="4"><v>{rev}</v></c>'
            f'<c r="I{r}" s="4"><v>{cost}</v></c>'
            f'<c r="J{r}" s="4"><v>{prof}</v></c>'
            f'<c r="K{r}" s="5"><v>{ratio:.4f}</v></c>'
            f'<c r="L{r}" s="{st_txt}" t="inlineStr"><is><t>Ghi chú dài cho dòng {r} để thử tràn chữ</t></is></c>'
            f'</row>'
        )
        if r % 240 == 5 and len(comments) < 200:
            comments.append(
                f'<comment ref="H{r}" authorId="0"><text><r><t>Kiểm tra doanh thu dòng {r}</t></r></text></comment>'
            )

    sheet_parts.append("</sheetData>")
    sheet_parts.append(
        f'<mergeCells count="{len(merges)}">' + "".join(f'<mergeCell ref="{m}"/>' for m in merges) + "</mergeCells>"
    )
    # Gradient data bar on H3:H50000 and color scale on J3:J50000
    sheet_parts.append(
        f'<conditionalFormatting sqref="H3:H{num_rows}">'
        '<cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>'
        '</conditionalFormatting>'
        f'<conditionalFormatting sqref="J3:J{num_rows}">'
        '<cfRule type="colorScale" priority="2"><colorScale>'
        '<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>'
        '<color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/>'
        '</colorScale></cfRule></conditionalFormatting>'
        '<drawing r:id="rIdDraw"/>'
        '</worksheet>'
    )

    anchors = []
    draw_rels = []
    ct_charts = []
    for i in range(4):
        r0 = 4 + i * 25
        anchors.append(
            f'<xdr:twoCellAnchor>'
            f'<xdr:from><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'
            f'<xdr:to><xdr:col>17</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r0 + 18}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
            f'<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="{i+2}" name="Chart {i+1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
            f'<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            f'<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdC{i+1}"/>'
            f'</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>'
        )
        draw_rels.append(f'<Relationship Id="rIdC{i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{i+1}.xml"/>')
        ct_charts.append(f'<Override PartName="/xl/charts/chart{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            '<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>'
            '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
            f'{"".join(ct_charts)}</Types>',
        )
        z.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>',
        )
        z.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Stress50k" sheetId="1" r:id="rId1"/></sheets></workbook>',
        )
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '</Relationships>',
        )
        z.writestr("xl/styles.xml", styles_xml)
        z.writestr("xl/worksheets/sheet1.xml", "".join(sheet_parts))
        z.writestr(
            "xl/worksheets/_rels/sheet1.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rIdCmt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>'
            '<Relationship Id="rIdDraw" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'
            '</Relationships>',
        )
        z.writestr(
            "xl/comments1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<authors><author>QA Bot</author></authors>'
            f'<commentList>{"".join(comments)}</commentList></comments>',
        )
        z.writestr(
            "xl/drawings/drawing1.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'{"".join(anchors)}</xdr:wsDr>',
        )
        z.writestr(
            "xl/drawings/_rels/drawing1.xml.rels",
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(draw_rels)}</Relationships>',
        )
        for i in range(1, 5):
            z.writestr(f"xl/charts/chart{i}.xml", chart_xml(f"Biểu đồ Excel #{i}", i + 10))


def generate_ppt(path: Path, num_slides: int = 45) -> None:
    """Builds a 45-slide PPTX with shapes, tables, 12 distinct PNGs, 6 charts, and speaker notes."""
    n_imgs = 12
    n_charts = 6
    pres_rels = []
    sld_ids = []
    ct_overrides = [
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
    ]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for i in range(1, n_imgs + 1):
            z.writestr(f"ppt/media/image{i}.png", make_png(640, 360, i + 20))
        for i in range(1, n_charts + 1):
            z.writestr(f"ppt/charts/chart{i}.xml", chart_xml(f"Biểu đồ Slide #{i}", i + 30))
            ct_overrides.append(f'<Override PartName="/ppt/charts/chart{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')

        for idx in range(1, num_slides + 1):
            pres_rels.append(f'<Relationship Id="rIdS{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{idx}.xml"/>')
            sld_ids.append(f'<p:sldId id="{255 + idx}" r:id="rIdS{idx}"/>')
            ct_overrides.append(f'<Override PartName="/ppt/slides/slide{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')
            ct_overrides.append(f'<Override PartName="/ppt/notesSlides/notesSlide{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>')

            s_rels = [
                f'<Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{idx}.xml"/>'
            ]
            img_idx = ((idx - 1) % n_imgs) + 1
            s_rels.append(f'<Relationship Id="rIdI" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image{img_idx}.png"/>')

            shapes = [
                # Title banner
                f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr><a:xfrm><a:off x="457200" y="274320"/><a:ext cx="8229600" cy="762000"/></a:xfrm>'
                f'<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></p:spPr>'
                f'<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="vi-VN" sz="2400" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>'
                f'<a:t>Slide {idx} / {num_slides} — Kiểm thử độ mượt cuộn PowerPoint</a:t></a:r></a:p></p:txBody></p:sp>',
                # Left bullet card
                f'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr><a:xfrm><a:off x="457200" y="1219200"/><a:ext cx="3800000" cy="3600000"/></a:xfrm>'
                f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="F5F7FA"/></a:solidFill>'
                f'<a:ln w="12700"><a:solidFill><a:srgbClr val="D0D7DE"/></a:solidFill></a:ln></p:spPr>'
                f'<p:txBody><a:bodyPr/><a:lstStyle/>'
                + "".join(
                    f'<a:p><a:pPr marL="228600" indent="-228600"><a:buChar char="•"/></a:pPr>'
                    f'<a:r><a:rPr sz="1400"><a:solidFill><a:srgbClr val="222222"/></a:solidFill></a:rPr>'
                    f'<a:t>Ý chính {b} của slide {idx}: đo dựng SlideScene và vẽ vector khi cuộn nhanh.</a:t></a:r></a:p>'
                    for b in range(1, 6)
                )
                + '</p:txBody></p:sp>',
            ]

            if idx % 3 == 0:
                ch_idx = ((idx // 3 - 1) % n_charts) + 1
                s_rels.append(f'<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{ch_idx}.xml"/>')
                shapes.append(
                    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                    '<p:xfrm><a:off x="4480000" y="1219200"/><a:ext cx="4200000" cy="3600000"/></p:xfrm>'
                    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                    '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdC"/>'
                    '</a:graphicData></a:graphic></p:graphicFrame>'
                )
            elif idx % 3 == 1:
                shapes.append(
                    '<p:pic><p:nvPicPr><p:cNvPr id="4" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
                    '<p:blipFill><a:blip r:embed="rIdI"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                    '<p:spPr><a:xfrm><a:off x="4480000" y="1219200"/><a:ext cx="4200000" cy="2400000"/></a:xfrm>'
                    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
                )
                # Plus 3 decorative chevron shapes underneath
                for k in range(3):
                    shapes.append(
                        f'<p:sp><p:nvSpPr><p:cNvPr id="{10+k}" name="Step{k}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                        f'<p:spPr><a:xfrm><a:off x="{4480000 + k * 1420000}" y="3820000"/><a:ext cx="1320000" cy="950000"/></a:xfrm>'
                        f'<a:prstGeom prst="chevron"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>'
                        f'<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1200" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>Bước {k+1}</a:t></a:r></a:p></p:txBody></p:sp>'
                    )
            else:
                # 4x3 table on right
                trows = "".join(
                    '<a:tr h="700000">'
                    + "".join(
                        f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1200"><a:solidFill><a:srgbClr val="111111"/></a:solidFill></a:rPr>'
                        f'<a:t>S{idx} R{r}C{c}</a:t></a:r></a:p></a:txBody>'
                        f'<a:tcPr><a:solidFill><a:srgbClr val="{"D9E2F3" if r == 0 else "FFFFFF"}"/></a:solidFill></a:tcPr></a:tc>'
                        for c in range(3)
                    )
                    + '</a:tr>'
                    for r in range(5)
                )
                shapes.append(
                    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                    '<p:xfrm><a:off x="4480000" y="1219200"/><a:ext cx="4200000" cy="3500000"/></p:xfrm>'
                    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
                    '<a:tbl><a:tblGrid><a:gridCol w="1400000"/><a:gridCol w="1400000"/><a:gridCol w="1400000"/></a:tblGrid>'
                    f'{trows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
                )

            slide_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:cSld><p:spTree>'
                '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                f'{"".join(shapes)}</p:spTree></p:cSld></p:sld>'
            )
            notes_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
                '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:spPr/>'
                f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Ghi chú thuyết trình cho slide {idx}.</a:t></a:r></a:p></p:txBody></p:sp>'
                '</p:spTree></p:cSld></p:notes>'
            )
            z.writestr(f"ppt/slides/slide{idx}.xml", slide_xml)
            z.writestr(
                f"ppt/slides/_rels/slide{idx}.xml.rels",
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(s_rels)}</Relationships>',
            )
            z.writestr(f"ppt/notesSlides/notesSlide{idx}.xml", notes_xml)

        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="png" ContentType="image/png"/>'
            f'{"".join(ct_overrides)}</Types>',
        )
        z.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            '</Relationships>',
        )
        z.writestr(
            "ppt/presentation.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentation xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
            f'<p:sldIdLst>{"".join(sld_ids)}</p:sldIdLst>'
            '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
        )
        z.writestr(
            "ppt/_rels/presentation.xml.rels",
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(pres_rels)}</Relationships>',
        )


def adb(serial: str | None, *args: str, check: bool = True) -> str:
    cmd = ["adb"] + (["-s", serial] if serial else []) + list(args)
    res = subprocess.run(cmd, capture_output=True, text=True, check=check)
    return res.stdout


def parse_framestats(raw: str) -> dict:
    """Parses dumpsys gfxinfo framestats (both summary header and per-frame nanosecond CSV)."""
    total_ms: list[float] = []
    ui_ms: list[float] = []
    rt_ms: list[float] = []
    in_csv = False
    header_idx: dict[str, int] = {}

    for line in raw.splitlines():
        s = line.strip()
        if s == "---PROFILEDATA---":
            in_csv = not in_csv
            header_idx = {}
            continue
        if not in_csv or not s:
            continue
        cols = [c for c in s.split(",") if c != ""]
        if not header_idx:
            header_idx = {name: i for i, name in enumerate(cols)}
            continue
        if len(cols) < 14:
            continue
        try:
            flags = int(cols[header_idx.get("Flags", 0)])
            if flags != 0:
                continue
            intended = int(cols[header_idx.get("IntendedVsync", 1)])
            sync_start = int(cols[header_idx.get("SyncStart", 10)])
            completed = int(cols[header_idx.get("FrameCompleted", 13)])
        except (ValueError, IndexError):
            continue
        if completed <= intended or intended <= 0:
            continue
        dt = (completed - intended) / 1e6
        if dt > 5000:
            continue
        total_ms.append(dt)
        if sync_start >= intended:
            ui_ms.append((sync_start - intended) / 1e6)
        if completed >= sync_start > 0:
            rt_ms.append((completed - sync_start) / 1e6)

    def pct(arr: list[float], p: float) -> float:
        if not arr:
            return 0.0
        s = sorted(arr)
        k = min(len(s) - 1, max(0, math.ceil(p / 100.0 * len(s)) - 1))
        return s[k]

    summary_jank = re.search(r"Janky frames:\s*(\d+)\s*\(([\d.]+)%\)", raw)
    summary_total = re.search(r"Total frames rendered:\s*(\d+)", raw)
    n = len(total_ms)
    over16 = sum(1 for x in total_ms if x > 16.67)
    over33 = sum(1 for x in total_ms if x > 33.33)
    return {
        "frames": n,
        "summary_total": int(summary_total.group(1)) if summary_total else n,
        "summary_jank": int(summary_jank.group(1)) if summary_jank else over16,
        "summary_jank_pct": float(summary_jank.group(2)) if summary_jank else (100.0 * over16 / n if n else 0.0),
        "p50": pct(total_ms, 50),
        "p90": pct(total_ms, 90),
        "p95": pct(total_ms, 95),
        "p99": pct(total_ms, 99),
        "max": max(total_ms) if total_ms else 0.0,
        "ui_p95": pct(ui_ms, 95),
        "rt_p95": pct(rt_ms, 95),
        "over16": over16,
        "over16_pct": (100.0 * over16 / n) if n else 0.0,
        "over33": over33,
    }


def open_file(serial: str | None, name: str, wait_sec: float) -> None:
    adb(serial, "shell", "am", "force-stop", PACKAGE)
    time.sleep(0.4)
    adb(serial, "shell", "am", "start", "-a", "android.intent.action.VIEW", "-d", f"file://{DEVICE_DIR}/{name}", "-n", ACTIVITY)
    time.sleep(wait_sec)


def run_scenario(serial: str | None, name: str, file_name: str, wait_sec: float, gestures: list[tuple[str, ...]]) -> dict:
    open_file(serial, file_name, wait_sec)
    # Warm up 1 small touch then reset gfxinfo so we measure pure scroll/zoom frames, not app launch.
    adb(serial, "shell", "dumpsys", "gfxinfo", PACKAGE, "reset")
    time.sleep(0.2)
    for g in gestures:
        if g[0] == "swipe":
            adb(serial, "shell", "input", "swipe", *g[1:])
            time.sleep(0.35)
        elif g[0] == "doubletap":
            adb(serial, "shell", "input", "tap", g[1], g[2])
            time.sleep(0.08)
            adb(serial, "shell", "input", "tap", g[1], g[2])
            time.sleep(0.5)
        elif g[0] == "sleep":
            time.sleep(float(g[1]))
    time.sleep(0.6)
    raw = adb(serial, "shell", "dumpsys", "gfxinfo", PACKAGE, "framestats")
    stats = parse_framestats(raw)
    stats["scenario"] = name
    return stats


def main() -> None:
    ap = argparse.ArgumentParser(description="OfficeViewer scroll jank benchmark harness")
    ap.add_argument("--out-dir", default="build/scroll-bench", help="Directory for generated stress fixtures")
    ap.add_argument("--generate-only", action="store_true", help="Only generate stress fixtures without running adb")
    ap.add_argument("--serial", default=None, help="adb device serial (e.g. emulator-5554)")
    ap.add_argument("--skip-install", action="store_true", help="Skip ./gradlew :sample:installRelease")
    ap.add_argument("--report", default=None, help="Write Markdown report to this path")
    args = ap.parse_args()

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    word_path = out_dir / "stress_word.docx"
    excel_path = out_dir / "stress_excel.xlsx"
    ppt_path = out_dir / "stress_ppt.pptx"

    print("Generating stress fixtures...", flush=True)
    generate_word(word_path)
    generate_excel(excel_path)
    generate_ppt(ppt_path)
    for p in (word_path, excel_path, ppt_path):
        print(f"  {p} ({p.stat().st_size / 1024:.1f} KB)", flush=True)
    if args.generate_only:
        return

    if not args.skip_install:
        print("Building & installing :sample:installRelease...", flush=True)
        subprocess.run(["./gradlew", ":sample:installRelease"], check=True)

    adb(args.serial, "shell", f"mkdir -p {DEVICE_DIR}")
    for p in (word_path, excel_path, ppt_path):
        adb(args.serial, "push", str(p), f"{DEVICE_DIR}/{p.name}")
        adb(args.serial, "shell", "chmod", "644", f"{DEVICE_DIR}/{p.name}")

    device_model = adb(args.serial, "shell", "getprop", "ro.product.model").strip()
    api_level = adb(args.serial, "shell", "getprop", "ro.build.version.sdk").strip()
    refresh = adb(args.serial, "shell", "dumpsys", "display").splitlines()
    fps_line = next((l.strip() for l in refresh if "renderFrameRate" in l or "RefreshRate" in l), "60Hz")

    scenarios = [
        (
            "word_fling (60p, tables+imgs+charts)",
            word_path.name,
            5.0,
            [("swipe", "540", "1950", "540", "350", "120")] * 10
            + [("swipe", "540", "400", "540", "1950", "120")] * 6,
        ),
        (
            "word_zoom_pan (double-tap + pan)",
            word_path.name,
            5.0,
            [
                ("doubletap", "540", "1000"),
                ("swipe", "800", "1400", "250", "900", "160"),
                ("swipe", "250", "1500", "800", "700", "160"),
                ("swipe", "540", "1800", "540", "500", "140"),
                ("doubletap", "540", "1000"),
                ("doubletap", "540", "1000"),
                ("swipe", "540", "1800", "540", "500", "140"),
                ("doubletap", "540", "1000"),
            ],
        ),
        (
            "excel_fling_vertical (50k rows, freeze+bars+merges)",
            excel_path.name,
            6.0,
            [("swipe", "540", "1900", "540", "350", "110")] * 10
            + [("swipe", "540", "450", "540", "1900", "110")] * 6,
        ),
        (
            "excel_fling_diagonal (wide cols+charts)",
            excel_path.name,
            6.0,
            [
                ("swipe", "900", "1700", "150", "700", "130"),
                ("swipe", "900", "1700", "150", "700", "130"),
                ("swipe", "900", "1500", "150", "1500", "130"),
                ("swipe", "200", "800", "900", "1700", "130"),
                ("swipe", "200", "1500", "900", "1500", "130"),
            ] * 2,
        ),
        (
            "ppt_fling (45 slides, imgs+charts+tables)",
            ppt_path.name,
            4.0,
            [("swipe", "540", "1950", "540", "350", "110")] * 10
            + [("swipe", "540", "400", "540", "1950", "110")] * 8,
        ),
    ]

    results = []
    for label, fname, wait_s, gestures in scenarios:
        print(f"Running {label}...", flush=True)
        r = run_scenario(args.serial, label, fname, wait_s, gestures)
        results.append(r)

    lines = [
        "# Scroll Jank Benchmark Results",
        "",
        f"- **Device:** `{device_model}` (API {api_level})",
        f"- **Build:** `:sample:installRelease` (non-debuggable release APK)",
        f"- **Date:** {time.strftime('%Y-%m-%d %H:%M:%S')}",
        f"- **Display:** `{fps_line[:100]}`",
        "",
        "| Scenario | Frames | Janky (gfxinfo) | >16.6ms (CSV) | >33.3ms | P50 (ms) | P90 (ms) | P95 (ms) | P99 (ms) | Max (ms) | UI P95 (ms) | RT P95 (ms) |",
        "|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|",
    ]
    for r in results:
        lines.append(
            f"| {r['scenario']} | {r['summary_total']} ({r['frames']}) | "
            f"{r['summary_jank']} ({r['summary_jank_pct']:.1f}%) | "
            f"{r['over16']} ({r['over16_pct']:.1f}%) | {r['over33']} | "
            f"{r['p50']:.1f} | {r['p90']:.1f} | {r['p95']:.1f} | {r['p99']:.1f} | "
            f"{r['max']:.1f} | {r['ui_p95']:.1f} | {r['rt_p95']:.1f} |"
        )
    report = "\n".join(lines) + "\n"
    print("\n" + report)
    if args.report:
        rp = Path(args.report)
        rp.parent.mkdir(parents=True, exist_ok=True)
        rp.write_text(report, encoding="utf-8")
        print(f"Saved report to {rp}")


if __name__ == "__main__":
    main()
