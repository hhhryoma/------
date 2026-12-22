# -*- coding: utf-8 -*-
"""テスト用のファイルを生成する（生成物はリポジトリに含めるので、通常は実行不要）

    python make_fixtures.py

必要なもの: openpyxl、xlsxwriter、LibreOffice（soffice）。
LibreOffice を通すのは、Excel と同じく共有文字列テーブル（sharedStrings.xml）や
スタイル付きの日付を持つ xlsx にするため（openpyxl は文字列をインラインで書く）。
"""
import datetime
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

import openpyxl
from openpyxl.comments import Comment

HERE = os.path.dirname(os.path.abspath(__file__))
GREP = os.path.join(HERE, "grep")
PDF = os.path.join(HERE, "pdf")
REVIEW = os.path.join(HERE, "review")
REPO = os.path.dirname(os.path.dirname(HERE))


def soffice_convert(src, fmt, outdir):
    subprocess.run(["soffice", "--headless", "--convert-to", fmt, "--outdir", outdir, src],
                   check=True, capture_output=True, timeout=300)


def rewrite_zip(path, files):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in files.items():
            z.writestr(n, b)


def read_zip(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


DRAWING = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
<xdr:twoCellAnchor><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="テキスト ボックス 1"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>注意：</a:t></a:r><a:r><a:t>TODO 図形内</a:t></a:r></a:p><a:p><a:r><a:t>2行目</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>
<mc:AlternateContent><mc:Choice Requires="a14"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Button 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>TODO実行</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Choice>
<mc:Fallback><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Button 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>TODO実行</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></mc:Fallback></mc:AlternateContent>
</xdr:wsDr>"""


def make_grep_fixtures(tmp):
    """Search-Excel.ps1 用。期待値は tests/Search-Excel.Tests.ps1 を参照"""
    shutil.rmtree(GREP, ignore_errors=True)
    os.makedirs(os.path.join(GREP, "sub"))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "顧客一覧"
    ws["A1"] = "顧客ID"; ws["B1"] = "会社名"; ws["C1"] = "登録日"; ws["D1"] = "時刻"; ws["E1"] = "金額"
    ws["A2"] = "C-001"; ws["B2"] = "(株)山田商事"
    ws["C2"] = datetime.date(2026, 10, 16); ws["C2"].number_format = "yyyy/m/d"
    ws["D2"] = datetime.time(13, 0); ws["D2"].number_format = "h:mm"
    ws["E2"] = 0.1 + 0.2
    ws["A3"] = "C-002"; ws["B3"] = "ＡＢＣ株式会社"
    ws["C3"] = datetime.datetime(2026, 1, 2, 9, 30); ws["C3"].number_format = '[$-411]ggge"年"m"月"d"日" h:mm'
    ws["E3"] = "=SUM(E2,1)"
    ws["B4"] = "複数行\nの文字列 TODO"
    ws["B5"] = True
    ws["E5"] = "=VLOOKUP(A2,顧客一覧!A:B,2,FALSE)"
    ws["A2"].comment = Comment("要確認：住所が古い", "山田")
    ws["F1"] = 12345678901
    hidden = wb.create_sheet("作業用")
    hidden.sheet_state = "hidden"
    hidden["A1"] = "隠しTODO"
    big = wb.create_sheet("Sheet3")
    for r in range(1, 2001):
        big.cell(row=r, column=1, value="行{0}".format(r))
        big.cell(row=r, column=2, value=r * 1.5)
        big.cell(row=r, column=3, value="=B{0}*2".format(r))
    big["A2000"] = "最終行TODO"
    base = os.path.join(tmp, "base.xlsx")
    wb.save(base)

    soffice_convert(base, "xlsx", os.path.join(tmp, "lo"))
    files = read_zip(os.path.join(tmp, "lo", "base.xlsx"))

    # ふりがな（rPh）付きの共有文字列にする
    sst = files["xl/sharedStrings.xml"].decode()
    sst = sst.replace('<t xml:space="preserve">会社名</t>',
                      '<r><t>会社</t></r><r><t>名</t></r><rPh sb="0" eb="2"><t>カイシャメイフリガナ</t></rPh><phoneticPr fontId="1"/>', 1)
    assert "カイシャ" in sst
    files["xl/sharedStrings.xml"] = sst.encode()

    # 図形（mc:Fallback に同じ図形が重複して入る形）を追加する
    files["xl/drawings/drawing99.xml"] = DRAWING.encode()
    rels_name = "xl/worksheets/_rels/sheet1.xml.rels"
    rels = files[rels_name].decode().replace("\n</Relationships>", "</Relationships>")
    rels = rels.replace("</Relationships>", '<Relationship Id="rIdD99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="/xl/drawings/drawing99.xml"/></Relationships>')
    files[rels_name] = rels.encode()
    sheet = files["xl/worksheets/sheet1.xml"].decode()
    sheet = re.sub(r"(<legacyDrawing)", r'<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdD99"/>\1', sheet)
    assert "rIdD99" in sheet
    files["xl/worksheets/sheet1.xml"] = sheet.encode()
    ct = files["[Content_Types].xml"].decode().replace("</Types>", '<Override PartName="/xl/drawings/drawing99.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
    files["[Content_Types].xml"] = ct.encode()

    sample = os.path.join(GREP, "sample.xlsx")
    rewrite_zip(sample, files)

    shutil.copy(sample, os.path.join(GREP, "~$sample.xlsx"))                 # Excel の一時ファイル（対象外）
    shutil.copy(sample, os.path.join(GREP, "sub", "disguised.xls"))          # 中身は xlsx の .xls
    with open(os.path.join(GREP, "sub", "encrypted.xlsx"), "wb") as f:      # 暗号化 xlsx と同じ先頭（OLE）
        f.write(bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 600)
    with open(os.path.join(GREP, "sub", "broken.xlsx"), "wb") as f:         # 壊れた ZIP
        f.write(b"PK\x03\x04garbage")

    # インライン文字列・r 属性なし・_x000D_ エスケープ
    inline = os.path.join(GREP, "sub", "inline.xlsx")
    wb2 = openpyxl.Workbook(); wb2.active.title = "inline"; wb2.save(inline)
    files = read_zip(inline)
    files["xl/worksheets/sheet1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
        '<row><c t="inlineStr"><is><t>インライン_x000D_TODO</t></is></c><c t="inlineStr"><is><t>二列目</t></is></c></row>'
        '<row><c><v>3</v></c><c t="inlineStr"><is><t>B2のTODO</t></is></c></row>'
        '</sheetData></worksheet>').encode()
    rewrite_zip(inline, files)

    # シート名に ' を含む・制御文字（_x0001_）を含むセル
    wb3 = openpyxl.Workbook(); ws3 = wb3.active; ws3.title = "O'Brien 表 1"
    ws3["C5"] = 'TODO <&> "quote" _x0001_ctrl'
    wb3.save(os.path.join(GREP, "sub", "quote.xlsx"))

    # 本物の .xls（Excel が無い環境では読めないことの確認用）
    wb4 = openpyxl.Workbook(); wb4.active["A1"] = "旧形式TODO"
    legacy_src = os.path.join(tmp, "legacy.xlsx"); wb4.save(legacy_src)
    soffice_convert(legacy_src, "xls", os.path.join(GREP, "sub"))


def make_pdf(path, sizes):
    """sizes の各要素（幅, 高さ: pt）を 1 ページとする最小限の PDF を書く"""
    objs = []
    kids = " ".join("{0} 0 R".format(3 + i) for i in range(len(sizes)))
    objs.append("<< /Type /Catalog /Pages 2 0 R >>")
    objs.append("<< /Type /Pages /Kids [{0}] /Count {1} >>".format(kids, len(sizes)))
    for w, h in sizes:
        objs.append("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {0} {1}] >>".format(w, h))
    out = bytearray(b"%PDF-1.4\n")
    offsets = []
    for i, o in enumerate(objs, start=1):
        offsets.append(len(out))
        out += "{0} 0 obj\n{1}\nendobj\n".format(i, o).encode()
    xref = len(out)
    out += "xref\n0 {0}\n0000000000 65535 f \n".format(len(objs) + 1).encode()
    for off in offsets:
        out += "{0:010d} 00000 n \n".format(off).encode()
    out += "trailer\n<< /Size {0} /Root 1 0 R >>\nstartxref\n{1}\n%%EOF\n".format(len(objs) + 1, xref).encode()
    with open(path, "wb") as f:
        f.write(out)


def make_pdf_fixtures():
    """Export-ExcelToPdf.ps1 -CountOnly 用"""
    shutil.rmtree(PDF, ignore_errors=True)
    os.makedirs(PDF)
    a4 = (595, 842)
    make_pdf(os.path.join(PDF, "a4x3.pdf"), [a4, a4, a4])
    make_pdf(os.path.join(PDF, "mixed.pdf"), [a4, (842, 595), (100, 100)])   # 3 ページ目だけ極端に小さい
    with open(os.path.join(PDF, "broken.pdf"), "wb") as f:
        f.write(b"%PDF-1.4\nthis is not a pdf\n")


def make_review_fixtures():
    """Invoke-DesignReview.ps1 用。同梱の観点表に誤りを入れた観点表を作る"""
    shutil.rmtree(REVIEW, ignore_errors=True)
    os.makedirs(REVIEW)
    src = os.path.join(REPO, "tools", "review-checklists", "詳細設計レビュー観点.xlsx")
    wb = openpyxl.load_workbook(src)
    ws = wb.active
    # 確かめ方・ツールの確認（I・J 列）と、ツールだけで確かめる C04（5 行目）の無い、前からの書式の観点表にする
    # （確かめ方・ツールの確認のチェックは、テストの中で作る CSV の観点表で確かめる）
    assert ws["A5"].value == "C04"
    ws.delete_rows(5)
    ws.delete_cols(9, 2)
    ws.data_validations.dataValidation = [dv for dv in ws.data_validations.dataValidation if not str(dv.sqref).startswith("I")]
    ws.auto_filter.ref = "A1:H%d" % ws.max_row
    # 列: A観点ID B分類 C観点 D判定基準 E重要度 F対象設計書 G参照設計書 H有効
    ws["A3"] = "s01"                                   # 5 行目の S01 と大文字小文字違いの重複
    ws["C4"] = None                                    # 観点が空欄
    ws["D6"] = None                                    # 判定基準が空欄
    ws["D7"] = "初期値が適切に設定されている（例: 必要に応じて「なし」）"  # あいまい（例の中は対象外）
    ws["E8"] = "最高"                                  # 重要度
    ws["H9"] = "はい"                                  # 有効の値
    ws["A10"] = "S 08"                                 # 空白入りの ID
    ws["F11"] = "*存在しない設計書*"                  # 当たらないパターン
    ws["G12"] = "*存在しない参照*"
    ws["D13"] = "A | B のどちらかが記載"               # 区切り文字
    ws["A14"] = "S01"; ws["H14"] = "×"                 # 無効な行の重複はエラーにしない
    wb.save(os.path.join(REVIEW, "broken-checklist.xlsx"))


DELIVERABLE = os.path.join(HERE, "deliverable")


def add_parts(path, parts, content_types):
    """xlsx に任意のパーツを足す（parts: 名前 → 中身、content_types: 追加する Override / Default 要素）"""
    files = read_zip(path)
    for name, body in parts.items():
        if name in files and name.endswith(".rels") and body.startswith("+"):
            files[name] = files[name].decode().replace("</Relationships>", body[1:] + "</Relationships>").encode()
        else:
            files[name] = body.encode() if isinstance(body, str) else body
    ct = files["[Content_Types].xml"].decode()
    files["[Content_Types].xml"] = ct.replace("</Types>", "".join(content_types) + "</Types>").encode()
    rewrite_zip(path, files)


def make_deliverable_fixtures(tmp):
    """Test-ExcelDeliverable.ps1 用。good.xlsx は指摘なし、bad.xlsx は各チェックに 1 つ以上引っかかる"""
    shutil.rmtree(DELIVERABLE, ignore_errors=True)
    os.makedirs(DELIVERABLE)

    # ---- 指摘なし: A1 選択・倍率 100%・先頭シート表示・見出し固定のシート（スクロール領域の左上を選択）
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "表紙"; ws["A1"] = "提出用"
    ws2 = wb.create_sheet("一覧"); ws2["A1"] = "No"; ws2["A2"] = 1
    ws2.freeze_panes = "A2"
    ws2.sheet_view.selection[0].activeCell = "A2"; ws2.sheet_view.selection[0].sqref = "A2"
    wb.properties.creator = None
    wb.properties.lastModifiedBy = None
    wb.save(os.path.join(DELIVERABLE, "good.xlsx"))

    # ---- 指摘あり
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "表紙"
    ws["A1"] = "提出用"
    ws["C5"] = "TODO: 数値を確認"
    ws["B2"] = "#REF!"                                    # エラー値
    ws["D1"] = "メモ付き"
    ws["D1"].comment = Comment("社内向けの注意", "山田")
    ws.sheet_view.selection[0].activeCell = "C5"; ws.sheet_view.selection[0].sqref = "C5"
    ws.sheet_view.topLeftCell = "B3"
    ws.sheet_view.zoomScale = 85
    ws.row_dimensions[8].hidden = True
    ws["A10"] = "資料"
    ws["A10"].hyperlink = "file:///C:/Users/yamada/Desktop/memo.xlsx"
    ws2 = wb.create_sheet("詳細")
    ws2["A1"] = "詳細"
    ws2.sheet_view.view = "pageBreakPreview"
    ws3 = wb.create_sheet("作業用"); ws3.sheet_state = "hidden"
    ws4 = wb.create_sheet("隠し"); ws4.sheet_state = "veryHidden"
    wb.active = 1                                          # 2 枚目が表示された状態
    ws.sheet_view.tabSelected = True                       # 1 枚目も選択 → 作業グループ
    ws2.sheet_view.tabSelected = True
    from openpyxl.workbook.defined_name import DefinedName
    wb.defined_names["壊れた名前"] = DefinedName("壊れた名前", attr_text="#REF!")
    wb.properties.creator = "山田 太郎"
    wb.properties.lastModifiedBy = "佐藤 花子"
    bad = os.path.join(DELIVERABLE, "bad.xlsx")
    wb.save(bad)
    # 外部リンク（他ブックの参照）と会社名のプロパティを足す
    files = read_zip(bad)
    app = files["docProps/app.xml"].decode()
    app = app.replace("</Properties>", "<Company>株式会社サンプル</Company></Properties>")
    files["docProps/app.xml"] = app.encode()
    rewrite_zip(bad, files)
    add_parts(bad, {
        "xl/externalLinks/externalLink1.xml":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames></externalBook></externalLink>',
        "xl/externalLinks/_rels/externalLink1.xml.rels":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///\\\\fileserver\\share\\原価表.xlsx" TargetMode="External"/></Relationships>',
        "xl/_rels/workbook.xml.rels":
            '+<Relationship Id="rIdX1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>',
    }, ['<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>'])

    # ---- マクロ付き（中身は空の vbaProject.bin）
    wb = openpyxl.Workbook(); wb.active["A1"] = "マクロ"
    wb.properties.creator = None
    macro = os.path.join(DELIVERABLE, "macro.xlsm")
    wb.save(macro)
    add_parts(macro, {"xl/vbaProject.bin": b"\0" * 16},
              ['<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'])

    # ---- 読めないファイル
    shutil.copy(os.path.join(GREP, "sub", "encrypted.xlsx"), os.path.join(DELIVERABLE, "encrypted.xlsx"))
    shutil.copy(os.path.join(GREP, "sub", "legacy.xls"), os.path.join(DELIVERABLE, "legacy.xls"))


VIEW = os.path.join(HERE, "view")


def make_view_fixtures():
    """Reset-ExcelView.ps1 用。見出し（1 行目・A 列）を固定したまま、下へスクロールして D60 を選択した状態"""
    shutil.rmtree(VIEW, ignore_errors=True)
    os.makedirs(VIEW)
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = "一覧"
    for r in range(1, 101):
        ws.cell(row=r, column=1, value=r)
        ws.cell(row=r, column=4, value="値{0}".format(r))
    ws.freeze_panes = "B2"
    wb.properties.creator = None
    path = os.path.join(VIEW, "frozen.xlsx")
    wb.save(path)
    files = read_zip(path)
    sheet = files["xl/worksheets/sheet1.xml"].decode()
    sheet = sheet.replace('topLeftCell="B2" activePane="bottomRight"', 'topLeftCell="B50" activePane="bottomRight"')
    sheet = sheet.replace('<selection pane="bottomRight" activeCell="A1" sqref="A1"/>', '<selection pane="bottomRight" activeCell="D60" sqref="D60"/>')
    sheet = sheet.replace('<selection pane="topRight"/>', '<selection pane="topRight" activeCell="D1" sqref="D1"/>')
    assert 'B50' in sheet and 'D60' in sheet
    files["xl/worksheets/sheet1.xml"] = sheet.encode()
    rewrite_zip(path, files)


COMPARE = os.path.join(HERE, "compare")


def make_compare_fixtures():
    """Compare-Excel.ps1 用。v1 → v2 で、桁数の変更・行の挿入と削除・数式の変更・コメントの追加・
    シートの追加と削除・ファイルの追加と削除を起こす"""
    shutil.rmtree(COMPARE, ignore_errors=True)
    os.makedirs(os.path.join(COMPARE, "v1")); os.makedirs(os.path.join(COMPARE, "v2"))

    def book(path, rows, extra_sheet=None, formula="=SUM(C2:C4)", comment=None):
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "項目定義"
        for r, row in enumerate(rows, start=1):
            for c, v in enumerate(row, start=1):
                ws.cell(row=r, column=c, value=v)
        ws.cell(row=len(rows) + 1, column=3, value=formula)
        if comment:
            ws["B2"].comment = Comment(comment, "x")
        if extra_sheet:
            wb.create_sheet(extra_sheet)["A1"] = "{0}の内容".format(extra_sheet)
        wb.properties.creator = None
        wb.save(path)

    old_rows = [["No", "項目名", "桁数"], [1, "受注番号", 12], [2, "顧客コード", 8], [3, "顧客名", 100], [4, "備考", 500]]
    new_rows = [["No", "項目名", "桁数"], [1, "受注番号", 12], [2, "顧客コード", 10], [2.5, "顧客区分", 1], [3, "顧客名", 100]]
    v1 = os.path.join(COMPARE, "v1"); v2 = os.path.join(COMPARE, "v2")
    book(os.path.join(v1, "項目定義.xlsx"), old_rows, extra_sheet="旧メモ")
    book(os.path.join(v2, "項目定義.xlsx"), new_rows, extra_sheet="変更履歴", formula="=SUM(C2:C5)", comment="桁数を見直し")
    book(os.path.join(v1, "同じ.xlsx"), old_rows); book(os.path.join(v2, "同じ.xlsx"), old_rows)
    book(os.path.join(v1, "削除された.xlsx"), old_rows)
    book(os.path.join(v2, "追加された.xlsx"), new_rows)


def make_compare_format_fixtures(tmp):
    """Compare-Excel.ps1 -CompareFormat 用（compare/format）。old → new で、先頭に 1 行挿入したうえで
    太字・塗りつぶし・部分書式・取り消し線を変える。期待値は tests/Compare-Excel.Tests.ps1 を参照。
    openpyxl は文字列をセルに直接（inlineStr）書くので、LibreOffice で共有文字列にした版も sst に作る"""
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.styles import Color, Font, PatternFill

    out = os.path.join(COMPARE, "format")
    os.makedirs(out, exist_ok=True)
    red = InlineFont(color="FFFF0000")
    rows = [["No", "項目名", "説明"], [1, "受注番号", "受注を一意に識別する番号"], [2, "受注日", "受注を受け付けた日付"],
            [3, "顧客名", None], [4, "顧客区分", None], [5, "備考", "自由記述"], [6, "更新者", "最終更新者"], [7, "更新日時", "最終更新日時"]]

    def book(path, new):
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "画面項目"
        data = [list(r) for r in rows]
        if new:
            data.insert(1, [0, "受注ID", "新規に追加した項目"])
        for r, row in enumerate(data, start=1):
            for c, v in enumerate(row, start=1):
                ws.cell(row=r, column=c, value=v)
        off = 1 if new else 0
        for c in range(1, 4):
            ws.cell(row=1, column=c).font = Font(bold=True)
            ws.cell(row=1, column=c).fill = PatternFill("solid", fgColor="FFD9D9D9")
        if new:
            ws.cell(row=2 + off, column=2).font = Font(bold=True)                   # 太字にした
        else:
            for c in range(1, 4):
                ws.cell(row=3, column=c).fill = PatternFill("solid", fgColor="FFFFFF00")   # 塗りつぶしをやめた
        # 部分書式: 旧は「正式名称」だけ赤、新は書式なし（文字は同じ）
        ws.cell(row=4 + off, column=3).value = "顧客の正式名称" if new else CellRichText("顧客の", TextBlock(red, "正式名称"))
        # 文字も部分書式も変えた（部分書式の差分は出さず、値の差分だけになる）
        ws.cell(row=5 + off, column=3).value = (CellRichText(TextBlock(red, "個人・法人・団体"), "の区分") if new
                                                else CellRichText(TextBlock(red, "個人・法人"), "の区分"))
        if not new:
            ws.cell(row=6, column=2).font = Font(color=Color(theme=1))              # テキスト1 は自動と同じ扱い
        if new:
            for r in (7 + off, 8 + off):
                ws.cell(row=r, column=3).font = Font(strike=True)                 # 取り消し線を付けた
        wb.properties.creator = None
        wb.save(path)

    book(os.path.join(out, "old.xlsx"), False)
    book(os.path.join(out, "new.xlsx"), True)
    sst = os.path.join(out, "sst")
    os.makedirs(sst, exist_ok=True)
    for name in ("old.xlsx", "new.xlsx"):
        soffice_convert(os.path.join(out, name), "xlsx", tmp)
        shutil.move(os.path.join(tmp, name), os.path.join(sst, name))


REPLACE = os.path.join(HERE, "replace")


def make_replace_fixtures(tmp):
    """Replace-Excel.ps1 用（replace）。期待値は tests/Replace-Excel.Tests.ps1 を参照。
    shared.xlsx: LibreOffice で共有文字列にしたブック。表紙と本文で同じ文字列「受注管理システム」を共有し、ふりがなを付ける
    table.xlsx: openpyxl のブック（文字列はセルに直接）。テーブルの見出し・数式・コメントを持つ"""
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.worksheet.table import Table

    shutil.rmtree(REPLACE, ignore_errors=True)
    os.makedirs(REPLACE)

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "表紙"
    ws["A1"] = "受注管理システム 基本設計書"; ws["A2"] = "受注管理システム"; ws["A3"] = "第1.0版"
    body = wb.create_sheet("本文")
    body["A1"] = "受注管理システム"
    body["B1"] = CellRichText("顧客の", TextBlock(InlineFont(color="FFFF0000"), "正式名称"))
    body["C1"] = "変更しない"
    src = os.path.join(tmp, "shared.xlsx")
    wb.properties.creator = None
    wb.save(src)
    out = os.path.join(tmp, "out")
    os.makedirs(out, exist_ok=True)
    soffice_convert(src, "xlsx", out)
    path = os.path.join(REPLACE, "shared.xlsx")
    files = read_zip(os.path.join(out, "shared.xlsx"))
    sst = files["xl/sharedStrings.xml"].decode()
    target = '<si><t xml:space="preserve">受注管理システム</t></si>'
    assert target in sst, sst[:500]
    # ふりがな（Excel で日本語を入力すると付く）
    sst = sst.replace(target, '<si><t xml:space="preserve">受注管理システム</t><rPh sb="0" eb="2"><t>ジュチュウ</t></rPh><phoneticPr fontId="1"/></si>')
    files["xl/sharedStrings.xml"] = sst.encode()
    rewrite_zip(path, files)

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "一覧"
    ws.append(["TODO列", "数量", "合計"])
    ws.append(["TODO値", 1, "=SUM(B2:B3)"])
    ws.append(["その他", 2, None])
    ws.add_table(Table(displayName="T_LIST", ref="A1:C3"))
    ws["A2"].comment = Comment("TODO: 確認", "x")
    wb.properties.creator = None
    wb.save(os.path.join(REPLACE, "table.xlsx"))


TERMS = os.path.join(HERE, "terms")


def make_terms_fixtures():
    """Test-ExcelTerms.ps1 と Replace-Excel.ps1 -ListPath 用（terms）。期待値は tests/Test-ExcelTerms.Tests.ps1 を参照"""
    shutil.rmtree(TERMS, ignore_errors=True)
    os.makedirs(TERMS)

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "機能"
    ws["A1"] = "ユーザー管理"; ws["A2"] = "ユーザ登録"; ws["A3"] = "サーバー構成"; ws["A4"] = "ＩＤで検索"
    ws["A5"] = "ﾕｰｻﾞｰ一覧"; ws["A6"] = "インターフェース仕様"; ws["A7"] = "Id は対象外（大文字・小文字の違い）"
    wb.properties.creator = None
    wb.save(os.path.join(TERMS, "a.xlsx"))

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "画面"
    ws["A1"] = "ユーザーIDを入力"; ws["A2"] = "サーバに接続"; ws["A3"] = "インタフェース"
    ws["A4"] = "変更出来る"; ws["A5"] = "削除できる"; ws["A6"] = "Id"
    wb.properties.creator = None
    wb.save(os.path.join(TERMS, "b.xlsx"))

    with open(os.path.join(TERMS, "用語集.csv"), "w", encoding="utf-8-sig", newline="") as f:
        f.write("正しい表記,揺れ,備考\r\nユーザー,ユーザ,外来語の長音\r\nできる,出来る/出来ます,ひらがなで書く\r\n")


PRINT = os.path.join(HERE, "print")


def make_print_fixtures():
    """Test-ExcelDeliverable.ps1 の印刷・版数のチェック用（print）。期待値は tests/Test-ExcelDeliverable.Tests.ps1 を参照"""
    from openpyxl.worksheet.properties import PageSetupProperties

    shutil.rmtree(PRINT, ignore_errors=True)
    os.makedirs(PRINT)

    # wide.xlsx: 横に広い表（A4 縦で約 5 ページ）、1 ページに収める設定のシート、印刷範囲の外にデータがあるシート
    wb = openpyxl.Workbook()
    wide = wb.active; wide.title = "一覧"
    fit = wb.create_sheet("収める")
    area = wb.create_sheet("範囲")
    for ws in (wide, fit):
        for c in range(1, 21):
            ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = 20
            ws.cell(row=1, column=c, value="列{0}".format(c))
        ws.page_setup.paperSize = 9
        ws.page_setup.orientation = "portrait"
    fit.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    fit.page_setup.fitToWidth = 1
    fit.page_setup.fitToHeight = 0
    wide.oddHeader.center.text = "TODO 社内用"
    wide.oddFooter.left.text = "&Z&F"
    fit.oddFooter.center.text = "&P / &N"
    for r in range(1, 11):
        for c in range(1, 4):
            area.cell(row=r, column=c, value=r * c)
    area["E20"] = "メモ"
    area.print_area = "A1:C10"
    area.page_setup.paperSize = 9
    area.page_setup.orientation = "landscape"
    wb.properties.creator = None
    wb.save(os.path.join(PRINT, "wide.xlsx"))

    def versioned(path, cover, history_header, history):
        wb = openpyxl.Workbook()
        ws = wb.active; ws.title = "表紙"
        for ref, value in cover.items():
            ws[ref] = value
        h = wb.create_sheet("改訂履歴")
        h["A1"] = "改訂履歴"
        for c, v in enumerate(history_header, start=1):
            h.cell(row=3, column=c, value=v)
        for r, row in enumerate(history, start=4):
            for c, v in enumerate(row, start=1):
                h.cell(row=r, column=c, value=v)
        wb.properties.creator = None
        wb.save(path)

    # 表紙の版数・更新日と、改訂履歴の最後の行、ファイル名の版数がそろっていない。版数が前の行より小さい行もある
    versioned(os.path.join(PRINT, "仕様書_v1.2.xlsx"),
              {"B2": "仕様書", "B5": "版数", "D5": "1.0", "B6": "最終更新日", "D6": datetime.date(2026, 10, 1)},
              ["版数", "改訂日", "内容"],
              [["1.0", datetime.date(2026, 10, 1), "新規作成"], ["1.2", datetime.date(2026, 10, 5), "見直し"], ["1.1", datetime.date(2026, 10, 12), "修正"]])
    # 改訂履歴のシートの上部（帳票のヘッダ）にも「版数」「更新日」がある。表の見出しは 3 行目
    path = os.path.join(PRINT, "帳票ヘッダ付き.xlsx")
    versioned(path, {"B5": "版数", "D5": "1.1", "B6": "更新日", "D6": datetime.date(2026, 10, 12)},
              ["版数", "改訂日", "内容"], [["1.0", datetime.date(2026, 10, 1), "新規作成"], ["1.1", datetime.date(2026, 10, 12), "修正"]])
    wb = openpyxl.load_workbook(path)
    h = wb["改訂履歴"]
    h["E1"] = "版数"; h["F1"] = "1.1"; h["G1"] = "更新日"; h["H1"] = datetime.date(2026, 10, 12)
    wb.properties.creator = None
    wb.save(path)
    # そろっている（表紙は「第1.1版」の形、日付は文字、改訂履歴の版数は Ver.1.1 の形）
    versioned(os.path.join(PRINT, "仕様書_第1.1版.xlsx"),
              {"B2": "仕様書", "B3": "第1.1版", "B6": "更新日", "D6": "2026年10月12日"},
              ["版", "日付", "内容"],
              [["Ver.1.0", "2026/10/1", "新規作成"], ["Ver.1.1", "2026/10/12", "修正"]])


SIZE = os.path.join(HERE, "size")


def make_size_fixtures():
    """Measure-DesignSize.ps1 用（size）。期待値は tests/Measure-DesignSize.Tests.ps1 を参照"""
    shutil.rmtree(SIZE, ignore_errors=True)
    os.makedirs(SIZE)

    def header(ws, labels):
        # 帳票のヘッダ（見出しと値の組）を 1 行目に置く
        c = 1
        for label, value in labels:
            ws.cell(row=1, column=c, value=label); ws.cell(row=1, column=c + 1, value=value)
            c += 3

    def table(ws, top, title, headers, rows):
        ws.cell(row=top, column=1, value="■ " + title)
        for i, h in enumerate(headers, start=1):
            ws.cell(row=top + 1, column=i, value=h)
        for r, row in enumerate(rows, start=top + 2):
            for i, v in enumerate(row, start=1):
                ws.cell(row=r, column=i, value=v)

    def save(wb, name):
        wb.properties.creator = None
        wb.save(os.path.join(SIZE, name))

    # 画面: 項目 3・イベント 3（EV02 は登録あり＝外部入力、EV03 は参照だけ＝外部照会、EV01 はテーブルなし）
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "画面項目定義"
    header(ws, [("画面ID", "S01"), ("画面名", "ログイン")])
    table(ws, 3, "画面項目定義", ["No", "項目名", "項目ID"], [[1, "ユーザーID", "userId"], [2, "パスワード", "password"], [3, "ログインボタン", "login"]])
    ev = wb.create_sheet("イベント定義")
    header(ev, [("画面ID", "S01"), ("画面名", "ログイン")])
    table(ev, 3, "イベント定義", ["イベントID", "イベント名", "使用テーブル"],
          [["EV01", "初期表示", None], ["EV02", "ログイン", "M_USER(R)、T_LOGIN_LOG(C)"], ["EV03", "ユーザー検索", "M_USER（R）"]])
    table(ev, 10, "補足", ["メモ"], [["次の節は数えない"]])
    save(wb, "画面設計書_S01_ログイン.xlsx")

    # 画面: 項目定義の見出しが崩れていて数えられない。イベント定義は見出しだけで 0 件
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "画面項目定義"
    header(ws, [("画面ID", "S02"), ("画面名", "壊れた画面")])
    table(ws, 3, "画面項目定義", ["No", "項目"], [[1, "何か"]])
    ev = wb.create_sheet("イベント定義")
    table(ev, 3, "イベント定義", ["イベントID", "イベント名", "使用テーブル"], [])
    save(wb, "画面設計書_S02_壊れ.xlsx")

    # テーブル: M_USER はカラム 25（普通）、T_LOGIN_LOG はカラム 3（簡易）
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "M_USER"
    header(ws, [("テーブルID", "M_USER"), ("テーブル名", "ユーザーマスタ")])
    table(ws, 3, "カラム定義", ["No", "論理名", "物理名", "データ型"], [[i, "項目{0}".format(i), "COL_{0}".format(i), "CHAR"] for i in range(1, 26)])
    ws = wb.create_sheet("T_LOGIN_LOG")
    header(ws, [("テーブルID", "T_LOGIN_LOG"), ("テーブル名", "ログイン履歴")])
    table(ws, 3, "カラム定義", ["No", "論理名", "物理名", "データ型"], [[1, "ユーザーID", "USER_ID", "CHAR"], [2, "日時", "LOGIN_AT", "TIMESTAMP"], [3, "結果", "RESULT", "CHAR"]])
    save(wb, "テーブル定義書.xlsx")

    # IF: 受信（外部入力）。帳票: 外部出力
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "IF概要"
    header(ws, [("IF ID", "IF01"), ("IF名", "ユーザー連携")])
    ws["A3"] = "送受信区分"; ws["B3"] = "受信"
    rec = wb.create_sheet("レコード定義")
    table(rec, 3, "レコード定義", ["No", "項目名", "項目ID"], [[1, "ユーザーID", "USER_ID"], [2, "氏名", "NAME"]])
    save(wb, "IF定義書_IF01.xlsx")

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "帳票項目"
    header(ws, [("帳票ID", "R01"), ("帳票名", "ログイン履歴一覧")])
    table(ws, 3, "帳票項目", ["No", "項目名"], [[i, "項目{0}".format(i)] for i in range(1, 5)])
    save(wb, "帳票設計書_R01.xlsx")


ESTIMATE = os.path.join(HERE, "estimate")


def make_estimate_fixtures(tmp):
    """Test-ExcelEstimate.ps1 用（estimate）。期待値は tests/Test-ExcelEstimate.Tests.ps1 を参照。
    openpyxl で作ったもの（数式の計算結果なし）と、LibreOffice で開いて保存し直したもの（共有文字列・共有数式・計算結果あり）"""
    shutil.rmtree(ESTIMATE, ignore_errors=True)
    os.makedirs(os.path.join(ESTIMATE, "lo"))

    def build(path):
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "見積"
        ws.append(["No", "作業", "担当", "工数（人日）", "単価", "金額"])
        rows = [(1, "要件定義", "SE", 5, 50000), (2, "基本設計", "SE", 10, 50000), (3, "詳細設計", "PG", 15, 40000),
                (4, "製造", "SE", 20, 45000), (5, "単体テスト", "PG", 10, 40000), (6, "結合テスト", "PG", 8, 40000)]
        for i, (no, task, role, days, price) in enumerate(rows, start=2):
            ws.append([no, task, role, days, price, "=D{0}*E{0}".format(i)])
        ws["F6"] = 900000             # 数式の列に数値を直接入力（上下は =D*E）
        ws["F4"] = "=D4*E3"           # 上下と違う計算（単価の行がずれている）
        ws["D7"] = "8"                # 工数が文字列（SUM に含まれない）
        ws["B8"] = "総合テスト"; ws["C8"] = "PG"; ws["D8"] = 12; ws["E8"] = 40000; ws["F8"] = "=D8*E8"
        ws["B9"] = "小計"; ws["D9"] = "=SUM(D2:D7)"; ws["F9"] = "=SUM(F2:F8)"   # 工数の小計は 8 行目を入れ忘れ
        ws["B10"] = "合計"; ws["F10"] = 4000000                               # 合計が数値
        ws["B11"] = "人月"; ws["D11"] = "=D9/20"
        ws["B12"] = "消費税"; ws["F12"] = "=ROUNDDOWN(F9*0.1,0)"
        detail = wb.create_sheet("内訳")
        detail.append(["区分", "工数（人日）", "人月", "金額"])
        detail.append(["設計", 30, "=B2/21", "=ROUND(C2*1000000,-3)"])   # 人月の換算が 21 日、端数処理は ROUND
        detail.append(["製造", 20, "=B3/20", "=ROUNDDOWN(C3*1000000,-3)"])
        wb.properties.creator = None
        wb.save(path)

    src = os.path.join(ESTIMATE, "見積書.xlsx")
    build(src)

    # 共有数式（Excel が数式をコピーしたときの保存形式）: C2 が元の数式で、C3・C5 はその写し。C4 だけ違う計算、合計は C5 を入れ忘れ
    shared = os.path.join(ESTIMATE, "共有数式.xlsx")
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "明細"
    ws.append(["数量", "単価", "金額"])
    for i, (q, p) in enumerate([(1, 100), (2, 200), (3, 300), (4, 400)], start=2):
        ws.append([q, p, "=A{0}*B{0}".format(i)])
    ws["C6"] = "=SUM(C2:C4)"
    wb.properties.creator = None
    wb.save(shared)
    files = read_zip(shared)
    sheet = files["xl/worksheets/sheet1.xml"].decode()
    sheet = sheet.replace("<f>A2*B2</f>", '<f t="shared" ref="C2:C5" si="0">A2*B2</f>')
    sheet = sheet.replace("<f>A3*B3</f>", '<f t="shared" si="0"/>')
    sheet = sheet.replace("<f>A4*B4</f>", "<f>A4*B3</f>")
    sheet = sheet.replace("<f>A5*B5</f>", '<f t="shared" si="0"/>')
    assert sheet.count('si="0"') == 3, sheet
    files["xl/worksheets/sheet1.xml"] = sheet.encode()
    rewrite_zip(shared, files)
    soffice_convert(src, "xlsx", tmp)
    shutil.move(os.path.join(tmp, "見積書.xlsx"), os.path.join(ESTIMATE, "lo", "見積書.xlsx"))


CONSISTENCY = os.path.join(HERE, "consistency")


def make_consistency_fixtures():
    """Test-DesignConsistency.ps1 用（consistency）。docs/design-sample の写しに、参照の食い違いを入れたもの。
    期待値は tests/Test-DesignConsistency.Tests.ps1 を参照"""
    sample = os.path.join(REPO, "docs", "design-sample")
    shutil.rmtree(CONSISTENCY, ignore_errors=True)
    os.makedirs(CONSISTENCY)
    for name in sorted(os.listdir(sample)):
        if name.endswith(".xlsx"):
            shutil.copy(os.path.join(sample, name), CONSISTENCY)
    # ヘッダの ID を直し忘れた画面設計書の写し（ファイル名は SCR004 だが、中身は SCR001 のまま）
    shutil.copy(os.path.join(sample, "DD02_画面設計書_SCR001_受注一覧.xlsx"),
                os.path.join(CONSISTENCY, "DD02_画面設計書_SCR004_出荷状況照会.xlsx"))

    def edit(name, changes):
        path = os.path.join(CONSISTENCY, name)
        wb = openpyxl.load_workbook(path)
        for sheet, cell, value in changes:
            wb[sheet][cell] = value
        wb.save(path)

    edit("DD02_画面設計書_SCR001_受注一覧.xlsx", [
        ("画面項目定義", "AS6", "T_ORDERX.ORDER_NO"),     # テーブルが無い
        ("画面項目定義", "AK9", "半角英数（E0099）"),      # メッセージが無い
    ])
    edit("DD02_画面設計書_SCR002_受注登録.xlsx", [
        ("画面項目定義", "AS11", "T_ORDER.DELIVERY_TIME"),  # カラムが無い（正しくは DELIVERY_TIME_KBN）
        ("画面項目定義", "BA9", "コード定義 C009"),         # コード区分が無い
        ("画面項目定義", "AS6", "T_ORDER.order_date"),      # 大文字・小文字が違う
    ])
    edit("DD02_画面設計書_SCR003_受注詳細.xlsx", [
        ("画面項目定義", "S2", "SCR002"),                   # このシートだけ画面 ID が違う
        ("イベント定義", "AM7", "T_ORDERS(R,U)"),           # テーブルが無い
    ])
    edit("DD06_IF定義書_IF001_出荷指示データ.xlsx", [
        ("レコード定義", "AG6", "Ｔ_ORDER.ORDER_NO"),       # 全角が混じっている
    ])
    edit("DD05_メッセージ一覧.xlsx", [
        ("メッセージ一覧", "A22", "E0001"),                 # 同じ ID を 2 回定義
        ("メッセージ一覧", "G22", "エラー"),
        ("メッセージ一覧", "K22", "{0}を入力してください。"),
    ])
    edit("DD01_画面一覧.xlsx", [
        ("画面一覧", "H8", "受注照会"),                     # 画面設計書の画面名（受注詳細）と違う
        ("画面一覧", "A9", 4), ("画面一覧", "C9", "SCR004"), ("画面一覧", "H9", "出荷状況照会"),  # 設計書の無い画面
        ("画面遷移", "Z7", "SCR002"),                       # SCR001 → SCR003 の遷移が一覧から漏れた
        # 画面設計書に無い遷移（SCR003 → SCR002）
        ("画面遷移", "A12", 7), ("画面遷移", "C12", "SCR003"), ("画面遷移", "I12", "受注詳細"),
        ("画面遷移", "Q12", "複製"), ("画面遷移", "Z12", "SCR002"), ("画面遷移", "AF12", "受注登録"),
    ])
    edit("DD03_テーブル定義書.xlsx", [
        ("テーブル一覧", "C9", None), ("テーブル一覧", "L9", None),  # T_ORDER_DETAIL が一覧から漏れた
    ])


FORMULA = os.path.join(HERE, "formula")


def make_formula_fixtures():
    """Search-Excel.ps1 / Replace-Excel.ps1 の、共有数式・ヘッダー／フッター・名前の定義・入力規則用（formula）。
    期待値は tests/Search-Excel.Tests.ps1・tests/Replace-Excel.Tests.ps1 を参照"""
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.workbook.defined_name import DefinedName
    shutil.rmtree(FORMULA, ignore_errors=True)
    os.makedirs(FORMULA)
    path = os.path.join(FORMULA, "明細.xlsx")

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "明細"
    ws.append(["数量", "単価", "金額", "累計", "判定", "状態", "担当", None, "税率", 0.1])
    for i, (q, p) in enumerate([(1, 100), (2, 200), (3, 300), (4, 400), (5, 500)], start=2):
        ws.append([q, p, "=ROUND(A{0}*B{0}*(1+税率),0)".format(i), "=SUM($C$2:C{0})".format(i),
                   '=IF(A{0}>3,"A2以上",\'集計 A1\'!$B$1)'.format(i)])
    ws["A8"] = "件数"; ws["B8"] = "=COUNTA(B:B)"; ws["C8"] = "=COUNTA(C:C)"
    ws["A10"] = "=SUM(2:2)"; ws["A11"] = "=SUM(3:3)"
    dv = DataValidation(type="list", formula1='"未着手,対応中,完了"', allow_blank=True, showInputMessage=True, showErrorMessage=True,
                        promptTitle="状態", prompt="未着手・対応中・完了から選んでください", errorTitle="入力エラー", error="リストから選んでください")
    ws.add_data_validation(dv); dv.add("F2:F6")
    other = wb.create_sheet("集計 A1")
    for r, name in enumerate(["山田", "佐藤", "鈴木"], start=1):
        other.cell(row=r, column=1, value=name)
    other["B1"] = "対象外"
    wb.defined_names["税率"] = DefinedName("税率", attr_text="明細!$J$1")
    ws.defined_names["対象"] = DefinedName("対象", attr_text="明細!$A$2:$A$6")
    ws.defined_names["_xlnm.Print_Area"] = DefinedName("_xlnm.Print_Area", attr_text="明細!$A$1:$G$11")
    ws.defined_names["_xlnm._FilterDatabase"] = DefinedName("_xlnm._FilterDatabase", attr_text="明細!$A$1:$G$6", hidden=True)
    wb.properties.creator = None
    wb.save(path)

    files = read_zip(path)
    sheet = files["xl/worksheets/sheet1.xml"].decode()
    # 共有数式（Excel が数式をコピーしたときの保存形式）: 先頭のセルにだけ数式があり、写しのセルには数式が無い
    def share(cells, si):
        nonlocal sheet
        first = True
        for cell in cells:
            m = re.search(r'<c r="{0}"><f>(.*?)</f>'.format(cell), sheet)
            assert m, cell
            if first:
                new = '<c r="{0}"><f t="shared" ref="{1}:{2}" si="{3}">{4}</f>'.format(cell, cells[0], cells[-1], si, m.group(1))
                first = False
            else:
                new = '<c r="{0}"><f t="shared" si="{1}"/>'.format(cell, si)
            sheet = sheet[:m.start()] + new + sheet[m.end():]
    share(["C2", "C3", "C4", "C5", "C6"], 0)
    share(["D2", "D3", "D4", "D5", "D6"], 1)
    share(["E2", "E3", "E4", "E5", "E6"], 2)
    share(["B8", "C8"], 3)
    share(["A10", "A11"], 4)
    assert sheet.count('t="shared"') == 19, sheet
    # ヘッダー・フッター（文字の途中で書式を変えたもの、ページ番号などの項目、文字の &）
    header = ('<headerFooter><oddHeader>&amp;L&amp;"ＭＳ ゴシック,太字"受注管理&amp;"ＭＳ ゴシック,標準"システム&amp;R&amp;D</oddHeader>'
              '<oddFooter>&amp;C&amp;P / &amp;N&amp;R株式会社A&amp;&amp;B</oddFooter></headerFooter>')
    sheet = re.sub(r'(<pageMargins [^>]*/>)', lambda m: m.group(1) + header, sheet)
    # 別のシートを参照するリスト（Excel 2010 以降の拡張部分 x14 に保存される）
    ext = ('<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
           '<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
           '<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1">'
           "<x14:formula1><xm:f>'集計 A1'!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>G2:G6</xm:sqref>"
           '</x14:dataValidation></x14:dataValidations></ext></extLst>')
    sheet = sheet.replace("</worksheet>", ext + "</worksheet>")
    assert "<headerFooter>" in sheet and "x14:dataValidation " in sheet
    files["xl/worksheets/sheet1.xml"] = sheet.encode()
    rewrite_zip(path, files)


def make_merge_fixtures():
    """Merge-Excel.ps1 用の 2 つのブック（pip install xlsxwriter が必要）。シート名・テーブル名・名前の定義は同じで、中身と書式が違う。

    B は標準のフォント・テーマの色も違い、外部参照・ピボットテーブル・スレッド形式のコメント・セルの中の画像の印を足してある
    """
    import struct
    import zlib
    import xlsxwriter

    out = os.path.join(HERE, "merge")
    shutil.rmtree(out, ignore_errors=True)
    os.makedirs(out)
    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    def png(rgb):
        raw = b"".join(b"\0" + bytes(rgb) * 40 for _ in range(30))

        def chunk(kind, data):
            return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
        return io.BytesIO(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 40, 30, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))

    def book(name, k, font, rgb):
        wb = xlsxwriter.Workbook(os.path.join(out, name), {"default_format_properties": {"font_name": font, "font_size": 11}})
        cover, table, quote, master = [wb.add_worksheet(n) for n in ("表紙", "一覧 表", "it's", "マスタ")]
        master.hide()
        fill = wb.add_format({"bg_color": "#FF0000" if k == 1 else "#00AA00", "font_color": "white", "bold": True, "border": 1})
        number = wb.add_format({"num_format": '"¥"#,##0;[Red]-#,##0' if k == 1 else '#,##0.000"個"'})
        cover.write("A1", "ブック%dの表紙" % k, fill)
        cover.write("B2", 1234.5 * k, number)
        for cell, formula, value in [
                ("C1", "='一覧 表'!B2*2", 20 * k), ("C2", "=SUM('表紙:it''s'!B2)", 1), ("C3", "='it''s'!A1&\"表紙!A1\"", "文字%d表紙!A1" % k),
                ("C4", "=税率*100", 10 * k), ("C5", "=SUM(売上[金額])", 60 * k), ("C6", '=INDIRECT("マスタ!A1")', "東京"),
                ("C7", "=INDIRECT(\"'\"&A20&\"'!A1\")", "X"), ("C8", '=HYPERLINK("#表紙!A1","先頭へ")', "先頭へ"), ("C9", '=CELL("filename",A1)', "[x]表紙")]:
            cover.write_formula(cell, formula, None, value)
        cover.write_dynamic_array_formula("E1:E3", "=UNIQUE(マスタ!A1:A3)", None, "東京")
        cover.write_rich_string("A5", "通常", fill, "赤文字", "終わり")
        cover.write_url("A7", "internal:'一覧 表'!B2", string="一覧へ")
        cover.write_url("A8", "external:other.xlsx#Sheet1!A1", string="外部")
        cover.write_url("A9", "https://example.com/", string="web")
        cover.write_comment("A1", "コメント%d" % k, {"author": "山田"})
        cover.insert_image("G2", "a.png", {"image_data": png(rgb)})
        cover.insert_textbox("G8", "文字", {"textlink": "='一覧 表'!$A$2"})
        cover.insert_textbox("G14", "リンク", {"url": "internal:マスタ!A1"})
        cover.insert_button("G20", {"macro": "Foo", "caption": "実行"})
        cover.insert_checkbox("F1", True)
        cover.set_header("&L&F&C&12&A&R&D")
        cover.print_area("A1:H30")
        table.add_table("A1:D4", {"name": "売上", "style": "Table Style Medium 9", "data": [["りんご", 10 * k, 1, 0], ["みかん", 20 * k, 2, 0], ["もも", 30 * k, 3, 0]],
                                  "columns": [{"header": "名前"}, {"header": "金額", "format": number}, {"header": "数"}, {"header": "計", "formula": "=[@金額]*[@数]+マスタ!$B$1"}]})
        table.conditional_format("B2:B4", {"type": "cell", "criteria": ">", "value": "=マスタ!$B$1", "format": fill})
        table.conditional_format("C2:C4", {"type": "data_bar", "data_bar_2010": True})
        table.data_validation("A10", {"validate": "list", "source": "=マスタ!$A$1:$A$3"})
        table.data_validation("A11", {"validate": "list", "source": "=地域"})
        table.add_sparkline("F2", {"range": "'一覧 表'!B2:C2"})
        table.write_comment("B2", "2つめ")
        chart = wb.add_chart({"type": "column"})
        chart.add_series({"name": "='一覧 表'!$B$1", "categories": "='一覧 表'!$A$2:$A$4", "values": "='一覧 表'!$B$2:$B$4"})
        table.insert_chart("H2", chart)
        chart = wb.add_chart({"type": "line"})
        chart.add_series({"name": "=マスタ!$A$1", "values": "=マスタ!$B$1:$B$3"})
        wb.add_chartsheet("グラフ").set_chart(chart)
        quote.write("A1", "文字%d" % k)
        quote.write("B2", 1)
        quote.autofilter("A1:B3")
        quote.set_column("A:A", 20, fill)
        for i, (n, v) in enumerate([("東京", 5), ("大阪", 6), ("福岡", 7)]):
            master.write(i, 0, n)
            master.write(i, 1, v * k)
        wb.define_name("税率", "=0.%d" % k)
        wb.define_name("地域", "=マスタ!$A$1:$A$3")
        wb.define_name("共通", "=100")
        wb.close()

    book("A.xlsx", 1, "游ゴシック", (255, 0, 0))
    book("B.xlsx", 2, "Calibri", (0, 128, 0))

    files = read_zip(os.path.join(out, "B.xlsx"))

    def change(name, old, new):
        text = files[name].decode("utf-8")
        assert old in text, (name, old)
        files[name] = text.replace(old, new, 1).encode("utf-8")

    def relation(rid, kind, target):
        return '<Relationship Id="%s" Type="%s" Target="%s"/>' % (rid, kind if "://" in kind else rel_ns + "/" + kind, target)

    person = "{11111111-1111-1111-1111-111111111111}"
    threaded = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
    office2017 = "http://schemas.microsoft.com/office/2017/10/relationships/"
    change("xl/workbook.xml", "<definedNames>", '<externalReferences><externalReference r:id="rId90"/></externalReferences><definedNames>')
    change("xl/workbook.xml", "</workbook>", '<pivotCaches><pivotCache cacheId="7" r:id="rId91"/></pivotCaches></workbook>')
    change("xl/_rels/workbook.xml.rels", "</Relationships>", relation("rId90", "externalLink", "externalLinks/externalLink1.xml") + relation("rId91", "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml")
           + relation("rId92", office2017 + "person", "persons/person.xml") + "</Relationships>")
    sheet_type = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    change("[Content_Types].xml", "</Types>", "".join('<Override PartName="/xl/%s" ContentType="%s"/>' % x for x in [
        ("externalLinks/externalLink1.xml", sheet_type + "externalLink+xml"), ("pivotCache/pivotCacheDefinition1.xml", sheet_type + "pivotCacheDefinition+xml"),
        ("pivotTables/pivotTable1.xml", sheet_type + "pivotTable+xml"), ("persons/person.xml", "application/vnd.ms-excel.person+xml"),
        ("threadedComments/threadedComment1.xml", "application/vnd.ms-excel.threadedcomments+xml")]) + "</Types>")
    change("xl/worksheets/sheet3.xml", "</sheetData>", '<row r="5"><c r="A5"><f>[1]Data!$A$1+\'[1]My Sheet\'!B2</f><v>5</v></c><c r="B5"><f>GETPIVOTDATA("x",$A$1)</f><v>9</v></c>'
           '<c r="D5" t="e" vm="1"><v>#VALUE!</v></c></row></sheetData>')
    files["xl/worksheets/_rels/sheet3.xml.rels"] = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + relation("rId70", "pivotTable", "../pivotTables/pivotTable1.xml")
                                                    + relation("rId71", office2017 + "threadedComment", "../threadedComments/threadedComment1.xml") + "</Relationships>").encode("utf-8")
    text = files["xl/theme/theme1.xml"].decode("utf-8")
    files["xl/theme/theme1.xml"] = re.sub(r'(<a:accent1><a:srgbClr val=")[0-9A-F]{6}', r"\g<1>156082", text).encode("utf-8")
    change("xl/styles.xml", '<fgColor rgb="FF00AA00"/>', '<fgColor theme="4" tint="0.4"/>')
    change("xl/drawings/drawing1.xml", '<a:schemeClr val="lt1"/>', '<a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr>')
    for name, text in {
            "xl/externalLinks/externalLink1.xml": '<externalLink xmlns="%s" xmlns:r="%s"><externalBook r:id="rId1"><sheetNames><sheetName val="Data"/><sheetName val="My Sheet"/></sheetNames></externalBook></externalLink>' % (main_ns, rel_ns),
            "xl/externalLinks/_rels/externalLink1.xml.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="%s/externalLinkPath" Target="other%%20book.xlsx" TargetMode="External"/></Relationships>' % rel_ns,
            "xl/pivotCache/pivotCacheDefinition1.xml": '<pivotCacheDefinition xmlns="%s"><cacheSource type="worksheet"><worksheetSource ref="A1:B2" sheet="マスタ"/></cacheSource><cacheFields count="0"/></pivotCacheDefinition>' % main_ns,
            "xl/pivotTables/pivotTable1.xml": '<pivotTableDefinition xmlns="%s" name="p" cacheId="7" dataCaption="x"><location ref="A1" firstHeaderRow="0" firstDataRow="0" firstDataCol="0"/></pivotTableDefinition>' % main_ns,
            "xl/persons/person.xml": '<personList xmlns="%s"><person displayName="山田" id="%s" userId="a" providerId="None"/></personList>' % (threaded, person),
            "xl/threadedComments/threadedComment1.xml": '<ThreadedComments xmlns="%s"><threadedComment ref="A1" dT="2026-01-01T00:00:00.00" personId="%s" id="{22222222-1111-1111-1111-111111111111}"><text>確認</text></threadedComment></ThreadedComments>' % (threaded, person)}.items():
        files[name] = text.encode("utf-8")
    rewrite_zip(os.path.join(out, "B.xlsx"), files)


def main():
    tmp = tempfile.mkdtemp()
    try:
        make_grep_fixtures(tmp)
        make_pdf_fixtures()
        make_review_fixtures()
        make_deliverable_fixtures(tmp)
        make_view_fixtures()
        make_compare_fixtures()
        make_compare_format_fixtures(tmp)
        make_replace_fixtures(tmp)
        make_estimate_fixtures(tmp)
        make_terms_fixtures()
        make_print_fixtures()
        make_size_fixtures()
        make_consistency_fixtures()
        make_formula_fixtures()
        make_merge_fixtures()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    print("fixtures written to", HERE)


if __name__ == "__main__":
    sys.exit(main())
