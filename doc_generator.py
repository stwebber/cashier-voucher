# -*- coding: utf-8 -*-
"""憑證黏存單 Word 產製核心：以原範本 docx 為底填入欄位，版面與原表一致。"""
import os
import sys
from decimal import Decimal, InvalidOperation

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt
except ImportError:  # 缺套件時 GUI 仍可開啟，產出時再給清楚提示
    Document = None

# 打包 exe（PyInstaller）時範本在解壓資源目錄 _MEIPASS 裡
BASE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
TEMPLATE = os.path.join(BASE_DIR, "templates", "template.docx")
# GitHub 上範本以 base64 文字檔保存（templates/template.docx.b64），
# clone 下來若缺 template.docx，產出前自動還原，不需手動處理。
TEMPLATE_B64 = TEMPLATE + ".b64"


def _ensure_template():
    if os.path.isfile(TEMPLATE) or not os.path.isfile(TEMPLATE_B64):
        return
    import base64

    with open(TEMPLATE_B64, "r", encoding="ascii") as fh:
        data = base64.b64decode(fh.read())
    os.makedirs(os.path.dirname(TEMPLATE), exist_ok=True)
    with open(TEMPLATE, "wb") as fh:
        fh.write(data)

# 金額欄位：百萬 十萬 萬 仟 百 十 元 角 分（表格第 2~10 欄）
AMOUNT_UNITS = ["百萬", "十萬", "萬", "仟", "百", "十", "元", "角", "分"]

_DIGITS = "零壹貳參肆伍陸柒捌玖"
_SMALL = ["", "拾", "佰", "仟"]
_BIG = ["", "萬", "億", "兆"]


def parse_amount(text):
    """把使用者輸入（可含逗號、$）轉成 Decimal，失敗回傳 None。"""
    if text is None:
        return None
    s = str(text).replace(",", "").replace("$", "").replace("，", "").strip()
    if not s:
        return None
    try:
        value = Decimal(s)
    except InvalidOperation:
        return None
    if value < 0 or value >= Decimal("10000000"):  # 百萬位上限
        return None
    return value.quantize(Decimal("0.01"))


def amount_cells(value):
    """金額拆成 9 格：$ 緊貼最高位數字左邊，角分為零時填「-」。"""
    cents = int((value * 100).to_integral_value())
    digits = f"{cents:09d}"  # 百萬..元(7) 角分(2)
    cells = list(digits)
    # 整數部分去前導零，但元位至少保留一位
    first = 6
    for i in range(7):
        if digits[i] != "0":
            first = i
            break
    for i in range(first):
        cells[i] = ""
    if first > 0:
        cells[first - 1] = "$"
    else:  # 百萬位已有數字，$ 與數字同格
        cells[0] = "$" + cells[0]
    # 角、分為零填「-」（比照範例）
    if digits[7] == "0":
        cells[7] = "-"
    if digits[8] == "0":
        cells[8] = "-"
    return cells


def amount_to_chinese(value):
    """中文大寫金額，例如 323091 -> 參拾貳萬參仟零玖拾壹元整。"""
    cents = int((value * 100).to_integral_value())
    integer, frac = divmod(cents, 100)
    if integer == 0:
        text = "零"
    else:
        groups = []
        n = integer
        while n:
            groups.append(n % 10000)
            n //= 10000
        parts = []
        for gi in range(len(groups) - 1, -1, -1):
            g = groups[gi]
            if g == 0:
                if parts and not parts[-1].endswith("零"):
                    parts.append("零")
                continue
            seg = ""
            zero_pending = False
            for pos in range(3, -1, -1):
                d = (g // (10 ** pos)) % 10
                if d == 0:
                    if seg:
                        zero_pending = True
                else:
                    if zero_pending:
                        seg += "零"
                        zero_pending = False
                    seg += _DIGITS[d] + _SMALL[pos]
            parts.append(seg + _BIG[gi])
        text = "".join(parts).rstrip("零")
    text += "元"
    jiao, fen = divmod(frac, 10)
    if frac == 0:
        text += "整"
    else:
        if jiao:
            text += _DIGITS[jiao] + "角"
        if fen:
            text += _DIGITS[fen] + "分"
    return text


def _set_cell(cell, text, size=12, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(str(text))
    run.font.name = "標楷體"
    run.font.size = Pt(size)
    run.bold = bold
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = run._element.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), "標楷體")


def generate(data, output_path):
    """data: voucher_no, subject, amount(Decimal), purpose, voucher_word_no,
    include_chinese(bool)。產出 docx 到 output_path，回傳路徑。"""
    if Document is None:
        raise RuntimeError(
            "缺少 python-docx 套件，無法產出 Word。\n"
            "請關閉程式後重新雙擊 start.bat（會自動安裝），"
            "或手動執行：pip install python-docx"
        )
    _ensure_template()
    if not os.path.isfile(TEMPLATE):
        raise FileNotFoundError(
            f"找不到範本檔：{TEMPLATE}\n"
            "請確認 templates 資料夾與程式放在同一層，"
            "且 zip 已完整解壓縮（不要直接在壓縮檔裡執行）。"
        )
    doc = Document(TEMPLATE)
    table = doc.tables[0]
    row = table.rows[2]
    _set_cell(row.cells[0], data.get("voucher_no", ""))
    _set_cell(row.cells[1], data.get("subject", ""))
    cells = amount_cells(data["amount"])
    for i, value in enumerate(cells):
        _set_cell(row.cells[2 + i], value, size=14)
    purpose = data.get("purpose", "")
    if data.get("include_chinese"):
        purpose = (purpose + "\n" if purpose else "") + "金額大寫：" + amount_to_chinese(data["amount"])
    _set_cell(row.cells[11], purpose)

    # 傳票號數段落（右對齊）：支字第__號，保留原段落格式只換文字
    for p in doc.paragraphs:
        if p.text.startswith("傳票號數"):
            no = str(data.get("voucher_word_no", "")).strip()
            p.text = ""
            run = p.add_run(f"傳票號數：支字    {no}    號 " if no else "傳票號數：支字          號 ")
            run.font.name = "標楷體"
            rpr = run._element.get_or_add_rPr()
            rfonts = rpr.find(qn("w:rFonts"))
            if rfonts is None:
                rfonts = run._element.makeelement(qn("w:rFonts"), {})
                rpr.append(rfonts)
            rfonts.set(qn("w:eastAsia"), "標楷體")
            break

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    return output_path


# ---------- 自訂表單（使用者新增表單種類） ----------
# 範本 docx 裡用 {{欄位名}} 當佔位符，程式自動偵測欄位，產出時換成填寫內容。
import re as _re

_PLACEHOLDER = _re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")


def _iter_paragraphs(doc):
    for p in doc.paragraphs:
        yield p
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p


def extract_placeholders(template_path):
    """掃描範本 docx，回傳 {{欄位名}} 欄位清單（依出現順序、去重）。"""
    if Document is None:
        raise RuntimeError("缺少 python-docx 套件，無法讀取範本。請重新雙擊 start.bat 自動安裝。")
    doc = Document(template_path)
    fields = []
    for p in _iter_paragraphs(doc):
        for name in _PLACEHOLDER.findall(p.text):
            name = name.strip()
            if name and name not in fields:
                fields.append(name)
    return fields


def extract_text_lines(template_path):
    """抽範本文字行（段落＋表格列），供即時預覽呈現。"""
    if Document is None:
        return []
    try:
        doc = Document(template_path)
    except Exception:
        return []
    lines = []
    for p in doc.paragraphs:
        if p.text.strip():
            lines.append(p.text)
    for table in doc.tables:
        for row in table.rows:
            cells = [c.text.strip() for c in row.cells]
            if any(cells):
                lines.append("　｜　".join(cells))
    return lines


def _replace_in_paragraph(paragraph, values):
    if "{{" not in paragraph.text:
        return
    new_text = _PLACEHOLDER.sub(
        lambda m: str(values.get(m.group(1).strip(), "")), paragraph.text)
    if new_text == paragraph.text:
        return
    # 保留第一段 run 的格式，其餘清空（佔位符可能被 Word 拆成多個 run）
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(new_text)


def generate_custom(template_path, values, output_path):
    """自訂表單產出：把範本裡的 {{欄位名}} 換成填寫內容。"""
    if Document is None:
        raise RuntimeError(
            "缺少 python-docx 套件，無法產出 Word。\n"
            "請關閉程式後重新雙擊 start.bat（會自動安裝），"
            "或手動執行：pip install python-docx"
        )
    if not os.path.isfile(template_path):
        raise FileNotFoundError(f"找不到表單範本檔：{template_path}")
    doc = Document(template_path)
    for p in _iter_paragraphs(doc):
        _replace_in_paragraph(p, values)
    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    return output_path
