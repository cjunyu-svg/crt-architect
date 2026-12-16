#!/usr/bin/env python3
"""
CRT-Architect Word (.docx) Educational Psychology & Native Math (OMML) Exporter
===============================================================================
Cross-platform CLI & helper module for OpenAI Codex CLI, Claude Code, and Gemini.
Converts a structured JSON lesson package (generated during Stages 1-7) into a
ready-to-print Microsoft Word (.docx) document featuring:
1. Cognitive Load Theory visual chunking & WCAG >= 4.5:1 high-contrast headers.
2. Independent page breaks for Student Inquiry Worksheets & 3-Tier Assessments.
3. Zero raw LaTeX leakage: automatic conversion of fractions (\frac{a}{b} or
   [[frac:num:den]]) into native Word OpenXML Math (OMML <m:oMath><m:f>),
   superscripts (^{...}), subscripts (_{...}), and pure Unicode math symbols
   (×, ÷, ±, ≤, ≥, ≠, ≈, △, ∠, °, ⊥, ∥, ≅, π, √).

Usage (CLI in Codex / Bash):
  python3 scripts/export_crt_docx.py --input lesson_data.json --output output_lesson.docx
  python3 scripts/export_crt_docx.py --demo --output demo_crt_lesson.docx
"""

import argparse
import json
import os
import re
import sys
from xml.sax.saxutils import escape

import docx
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor

MATH_NS = (
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
)

PRIMARY_COLOR = "1B4F72"  # Deep Ocean Blue (WCAG > 7:1 with white text)
ACCENT_COLOR = "1E5631"   # Forest Green
ALT_ROW_COLOR = "F2F7FA"  # Soft Light Blue-Gray tint
TEXT_DARK = RGBColor(0x22, 0x22, 0x22)


def make_omml_fraction(numerator: str, denominator: str, whole: str = "") -> str:
    """Build native Word OpenXML Math (OMML) vertical fraction (with optional mixed number)."""
    numerator, denominator, whole = escape(numerator), escape(denominator), escape(whole)
    whole_xml = (
        f'<m:r><m:rPr><m:nor/></m:rPr>'
        f'<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="22"/></w:rPr>'
        f'<m:t>{whole}</m:t></m:r>'
        if whole
        else ""
    )
    return f"""
    <m:oMath {MATH_NS}>
      {whole_xml}
      <m:f>
        <m:fPr><m:type m:val="bar"/></m:fPr>
        <m:num><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="22"/></w:rPr><m:t>{numerator}</m:t></m:r></m:num>
        <m:den><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="22"/></w:rPr><m:t>{denominator}</m:t></m:r></m:den>
      </m:f>
    </m:oMath>
    """


def add_rich_math_runs(
    paragraph,
    text: str,
    font_size_pt: float = 11.0,
    bold_default: bool = False,
    color_rgb: RGBColor = TEXT_DARK,
):
    """
    Parse text containing:
    - **bold** segments
    - [[frac:whole:num:den]] or [[frac:num:den]] or \\frac{num}{den} -> Native OMML vertical fraction
    - ^{...} -> superscript run
    - _{...} -> subscript run
    and append cleanly formatted runs/OMML to a python-docx paragraph with zero raw LaTeX leakage.
    """
    if not text:
        return
    # Normalize any residual LaTeX tokens into pure Unicode or [[frac:...]]
    text = (
        text.replace(r"\times", "×")
        .replace(r"\div", "÷")
        .replace(r"\pm", "±")
        .replace(r"\leq", "≤")
        .replace(r"\geq", "≥")
        .replace(r"\neq", "≠")
        .replace(r"\approx", "≈")
        .replace(r"\pi", "π")
        .replace(r"\triangle", "△")
        .replace(r"\angle", "∠")
        .replace(r"\circ", "°")
    )
    text = re.sub(r"\\frac\{([^{}]+)\}\{([^{}]+)\}", r"[[frac:\1:\2]]", text)
    text = text.replace("$", "")

    bold_parts = re.split(r"(\*\*.*?\*\*)", text)
    for b_part in bold_parts:
        if not b_part:
            continue
        is_bold = bold_default
        if b_part.startswith("**") and b_part.endswith("**"):
            is_bold = True
            b_part = b_part[2:-2]

        tokens = re.split(r"(\[\[frac:[^\]]+\]\]|\^\{[^{}]+\}|_\{[^{}]+\})", b_part)
        for tok in tokens:
            if not tok:
                continue
            if tok.startswith("[[frac:") and tok.endswith("]]"):
                inner = tok[7:-2].split(":")
                if len(inner) == 3:
                    omml = parse_xml(make_omml_fraction(inner[1], inner[2], inner[0]))
                else:
                    omml = parse_xml(make_omml_fraction(inner[0], inner[1]))
                paragraph._p.append(omml)
            elif tok.startswith("^{") and tok.endswith("}"):
                r = paragraph.add_run(tok[2:-1])
                r.font.size = Pt(font_size_pt)
                r.font.bold = is_bold
                r.font.superscript = True
                r.font.color.rgb = color_rgb
            elif tok.startswith("_{") and tok.endswith("}"):
                r = paragraph.add_run(tok[2:-1])
                r.font.size = Pt(font_size_pt)
                r.font.bold = is_bold
                r.font.subscript = True
                r.font.color.rgb = color_rgb
            else:
                r = paragraph.add_run(tok)
                r.font.size = Pt(font_size_pt)
                r.font.bold = is_bold
                r.font.color.rgb = color_rgb


def add_table_spacer(doc):
    """Insert a compact 6pt separating paragraph between adjacent tables so they never fuse."""
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)


def add_styled_table(doc, headers: list[str], rows_data: list[list[str]], header_hex: str = PRIMARY_COLOR):
    """Create an educational-psychology compliant table (>= 10pt font floor, repeating headers, cantSplit)."""
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Header row
    hdr_row = table.rows[0]
    hdr_trPr = hdr_row._tr.get_or_add_trPr()
    hdr_trPr.append(parse_xml(r"<w:tblHeader {}/>".format(nsdecls("w"))))

    for idx, h_text in enumerate(headers):
        cell = hdr_row.cells[idx]
        cell.text = ""
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        shd = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls("w"), header_hex))
        cell._tc.get_or_add_tcPr().append(shd)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        add_rich_math_runs(p, h_text, font_size_pt=10.5, bold_default=True, color_rgb=RGBColor(0xFF, 0xFF, 0xFF))

    # Data rows
    for r_idx, r_vals in enumerate(rows_data):
        row = table.add_row()
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(r"<w:cantSplit {}/>".format(nsdecls("w"))))
        for c_idx, val in enumerate(r_vals):
            cell = row.cells[c_idx]
            cell.text = ""
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if r_idx % 2 == 1:
                shd = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls("w"), ALT_ROW_COLOR))
                cell._tc.get_or_add_tcPr().append(shd)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            add_rich_math_runs(p, str(val), font_size_pt=10.5, bold_default=False, color_rgb=TEXT_DARK)

    add_table_spacer(doc)
    return table


def add_section_heading(doc, text: str, level: int = 1):
    """Add a keep_with_next heading with clear typographic hierarchy."""
    p = doc.add_paragraph()
    p.paragraph_format.keep_with_next = True
    if level == 1:
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        add_rich_math_runs(p, text, font_size_pt=15.0, bold_default=True, color_rgb=RGBColor(0x1B, 0x4F, 0x72))
    else:
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        add_rich_math_runs(p, text, font_size_pt=13.0, bold_default=True, color_rgb=RGBColor(0x1E, 0x56, 0x31))
    return p


def build_crt_docx(data: dict, output_path: str):
    """Build the 7-in-1 CRT lesson package .docx from a dictionary specification."""
    doc = docx.Document()
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Calibri"
    style_normal.font.size = Pt(11)
    style_normal.font.color.rgb = TEXT_DARK

    # Title
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(12)
    add_rich_math_runs(
        title_p,
        data.get("title", "🧰 文化回應課程協作 (CRT-Architect) 完整教學包"),
        font_size_pt=20.0,
        bold_default=True,
        color_rgb=RGBColor(0x1B, 0x4F, 0x72),
    )

    # 1. Metadata Overview Table
    add_section_heading(doc, "壹、單元基本資料與課程核心定位", level=1)
    meta_rows = data.get("metadata_rows", [])
    if meta_rows:
        add_styled_table(doc, ["項目", "內容與 108 課綱／Banks／TSEL 對接說明"], meta_rows)

    # 2. Material Analysis & Misconceptions
    add_section_heading(doc, "貳、教材深層解析、迷思防範與知識地圖", level=1)
    analysis_rows = data.get("material_analysis_rows", [])
    if analysis_rows:
        add_styled_table(doc, ["分析面向", "具體拆解與教學設計對策"], analysis_rows)

    # 3. Progressive Lesson Activities
    add_section_heading(doc, "參、文化回應教學活動細部展開", level=1)
    activities = data.get("activities", [])
    if activities:
        add_styled_table(
            doc,
            ["節次與階段 (時間)", "🗣️ 教師提問鷹架與教學步驟", "🙋 預設學生回應與 UDL／TSEL 檢核"],
            activities,
        )

    # 4. Textbook Alignment Table
    textbook_rows = data.get("textbook_alignment_rows", [])
    if textbook_rows:
        add_section_heading(doc, "肆、📐 【教案 vs. 課本各節各題】結構對接檢核表", level=1)
        add_styled_table(
            doc,
            ["節數/教案主題", "課本對應節數與題號", "原題核心概念與布題", "🌺 文化回應轉化設計", "採用的探究策略"],
            textbook_rows,
            header_hex=ACCENT_COLOR,
        )

    # 5. Student Inquiry Worksheet (Independent Page Break)
    doc.add_page_break()
    add_section_heading(doc, "伍、📝 學生用探究學習單（可直接影印發放）", level=1)
    info_p = doc.add_paragraph()
    info_p.paragraph_format.space_after = Pt(8)
    add_rich_math_runs(
        info_p,
        "**班級：**＿＿＿＿　**座號：**＿＿＿＿　**姓名（或族名）：**＿＿＿＿＿＿＿＿＿＿＿＿",
        font_size_pt=12.0,
    )
    ws_intro = data.get("worksheet_intro", "")
    if ws_intro:
        wp = doc.add_paragraph()
        wp.paragraph_format.space_after = Pt(8)
        add_rich_math_runs(wp, ws_intro, font_size_pt=11.5)

    ws_rows = data.get("worksheet_table_rows", [])
    ws_headers = data.get("worksheet_table_headers", ["探究向度與思考鷹架", "我的觀察、算式與發現（可畫圖或列式）"])
    if ws_rows:
        add_styled_table(doc, ws_headers, ws_rows, header_hex=ACCENT_COLOR)

    # 6. 3-Tier Assessment & Rubrics (Independent Page Break)
    doc.add_page_break()
    add_section_heading(doc, "陸、🎯 三階層素養測驗與多元評量規準 (Rubrics)", level=1)
    quiz_items = data.get("three_tier_quiz", [])
    for q_item in quiz_items:
        qp = doc.add_paragraph()
        qp.paragraph_format.space_before = Pt(4)
        qp.paragraph_format.space_after = Pt(6)
        add_rich_math_runs(qp, q_item, font_size_pt=11.5)

    rubrics_rows = data.get("rubrics_rows", [])
    if rubrics_rows:
        add_section_heading(doc, "多元評量規準 (Rubrics)", level=2)
        add_styled_table(
            doc,
            ["評量向度", "⭐⭐⭐⭐⭐ 優異 (達標典範)", "⭐⭐⭐ 達標 (基礎穩固)", "⭐ 待加強 (需鷹架支持)"],
            rubrics_rows,
        )

    # 7. Audit Dashboard & Teacher Self-Reflection
    audit_rows = data.get("audit_rows", [])
    if audit_rows:
        add_section_heading(doc, "柒、🔍 備課健檢六大維度星級報告與教師反思", level=1)
        add_styled_table(
            doc,
            ["備課健檢維度", "星級與燈號", "現況亮點與文化敏感度／TSEL 檢核"],
            audit_rows,
        )

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    if os.path.exists(output_path):
        raise FileExistsError(f"Output already exists; choose a new filename: {output_path}")
    doc.save(output_path)
    print(f"Successfully generated CRT-Architect Word package: {os.path.abspath(output_path)}")


def get_demo_data() -> dict:
    """Return a sample Hualien Grade 4 Math + Truku Weaving CRT lesson package for testing."""
    return {
        "title": "花蓮縣國小四年級數學 × 太魯閣族傳統織布 (Tminun) 文化回應教學包",
        "metadata_rows": [
            ["縣市學校與年級", "花蓮縣秀林鄉國小四年級（學習階段 II）"],
            ["學科領域與單元", "數學領域：同分母分數的加減與等值分數（結合藝術與原住民族教育）"],
            ["文化資產錨點", "太魯閣族 (Truku) 傳統經緯織布 (**Tminun**) 菱形紋「祖靈之眼 (**Doriq Utux**)」色線配比"],
            ["108 課綱指標", "學習表現：**n-II-6** 理解同分母分數的加、減、整數倍的意義、計算與應用\n學習內容：**N-4-5** 同分母分數、**NC-4-5-1 同分母分數的加減計算**"],
            ["Banks 與 TSEL 定位", "Banks **Level 3 轉型模式**（從織布經緯幾何結構理解分數等分割）× TSEL **自我覺察與社會覺察**"],
        ],
        "material_analysis_rows": [
            ["大／中／次概念拆解", "• **大概念**：整體（單位 1）的等分割與部分合成\n• **中概念**：同分母真分數與假分數的合成、分解與帶分數互換\n• **次概念**：透過織布色線條數（如 8 條經線中的 [[frac:3:8]] 紅線與 [[frac:4:8]] 黑線）進行同分母加法"],
            ["潛在迷思概念 (高→低)", "1. **分子分母同時相加迷思**：誤以為 [[frac:3:8]] ＋ [[frac:4:8]] ＝ [[frac:7:16]]（忽略分母代表等分割單位大小不變）\n2. **單位 1 邊界模糊**：在帶分數 [[frac:1:3:8]] 與假分數 [[frac:11:8]] 轉換時混淆整匹布段與單一圖紋"],
            ["知識地圖座標", "• **前置概念**：三年級單位分數（**NC-3-2-1**）\n• **目前概念**：四年級同分母分數加減與帶分數互換（**NC-4-5-1**）\n• **延伸概念**：五年級異分母分數通分與約分"],
            ["專屬教學法與探究策略", "**數學 KNKLA 模式** ＋ 策略 **1: 1-2-4-All**、策略 **12: 弗瑞爾模型 (Frayer Model)**"],
        ],
        "activities": [
            [
                "第 1 節：引起動機 (5分鐘)",
                "**🗣️ 提問鷹架**：「觀察部落織女奶奶織出的菱形祖靈之眼織帶，如果把一整條寬度平分成 8 等份經線區，紅色占了 3 等份、黑色占了 4 等份，紅線和黑線合起來占了整條織帶的幾分之幾？」",
                "**🙋 預設回應**：學生能指出 1 等份是 [[frac:1:8]]，3 個 [[frac:1:8]] 加 4 個 [[frac:1:8]] 是 7 個 [[frac:1:8]]，也就是 [[frac:7:8]]。\n**🌺 文化安全檢核**：強調太魯閣族織女的精密數學智慧（資產模式）。",
            ],
            [
                "第 1 節：發展活動 (28分鐘)",
                "**🗣️ 1-2-4-All 與弗瑞爾模型探究**：\n請小組使用 8 等份色紙條操作：為什麼 [[frac:3:8]] ＋ [[frac:4:8]] 的分母維持 8，而不是 8 ＋ 8 ＝ 16？將結論填入學習單的弗瑞爾四宮格中。",
                "**🙋 預設回應**：因為每一條色線的寬度還是整條織帶的 [[frac:1:8]]，單位沒有變小！\n**🛠️ UDL 支持**：提供視覺色帶（Visual）、口語配對解釋（Auditory）與紙條拼貼（Kinesthetic）。",
            ],
            [
                "第 1 節：綜合統整 (7分鐘)",
                "**🗣️ 總結提問**：「如果織完 1 整條還多出 [[frac:5:8]] 條，用帶分數與假分數該怎麼紀錄？」",
                "**🙋 預設回應**：帶分數記為 [[frac:1:5:8]] 條，因為 1 ＝ [[frac:8:8]]，所以假分數是 [[frac:8:8]] ＋ [[frac:5:8]] ＝ [[frac:13:8]] 條。",
            ],
        ],
        "textbook_alignment_rows": [
            ["第 1 節：織帶上的分數", "第 5 單元 5-1 節 第 1-2 題", "披薩與彩帶的平分（如 [[frac:2:8]] ＋ [[frac:5:8]]）", "轉化為太魯閣族菱形紋織帶紅、黑、白三色經線配比計算", "1: 1-2-4-All\n12: 弗瑞爾模型"],
        ],
        "worksheet_intro": "🌺 **文化小導讀**：太魯閣族的傳統織布（**Tminun**）非常講究對稱與比例！織女在排經線時，每一組圖紋都像精準的數學密碼。讓我們一起用分數解開「祖靈之眼」的配比秘密吧！",
        "worksheet_table_headers": ["弗瑞爾模型 (Frayer Model) 思考象限", "我的數學推理與部落織布紀錄"],
        "worksheet_table_rows": [
            ["**1. 核心定義（用自己的話說）**\n🔍 同分母分數相加時，什麼變了？什麼不變？", "當我們計算 [[frac:3:8]] ＋ [[frac:4:8]] 時：\n• 分母（8）代表：＿＿＿＿＿＿＿＿＿＿＿＿\n• 分子（3＋4＝7）代表：＿＿＿＿＿＿＿＿＿＿"],
            ["**2. 關鍵數學特徵與算式**\n✏️ 請算出紅線 [[frac:3:8]] 條、黑線 [[frac:4:8]] 條與白線 [[frac:1:8]] 條合起來是多少？", "列式：[[frac:3:8]] ＋ [[frac:4:8]] ＋ [[frac:1:8]] ＝ ＿＿＿＿ ＝ （　　）整條"],
            ["**3. 部落生活中的正例**\n🌺 請畫出一條平分成 8 等份的對稱菱形紋色帶：", "（請在此格塗色標示紅線 [[frac:3:8]]、黑線 [[frac:4:8]]、白線 [[frac:1:8]]）\n\n＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿＿"],
            ["**4. 容易搞混的非例（迷思防範）**\n⚠️ 巴萬算成 [[frac:3:8]] ＋ [[frac:4:8]] ＝ [[frac:7:16]]，請寫出給他的溫馨提醒：", "我想溫柔地告訴巴萬：\n「因為每一格還是整條織帶的 [[frac:1:8]]，所以分母＿＿＿＿＿＿＿＿！」"],
        ],
        "three_tier_quiz": [
            "**【第一階層：學科＋同文化情境】** 太魯閣族工藝師準備織兩條書籤，第一條用了 [[frac:5:10]] 綑紅麻線，第二條用了 [[frac:7:10]] 綑紅麻線，兩條共用了幾綑紅麻線？（請同時以假分數與帶分數作答）\n👉 **解答**：[[frac:5:10]] ＋ [[frac:7:10]] ＝ [[frac:12:10]] ＝ [[frac:1:2:10]]（綑）。",
            "**【第二階層：學科＋跨文化遷移情境】** 阿美族馬太鞍部落建置巴拉告（**Palakaw**）三層生態魚礁，底層空心竹筒占整體深度的 [[frac:4:12]]，中層九芎樹枝占 [[frac:5:12]]，底層與中層合起來占整體深度的幾分之幾？剩下頂層水生植物占幾分之幾？\n👉 **解答**：底層＋中層 ＝ [[frac:4:12]] ＋ [[frac:5:12]] ＝ [[frac:9:12]]；頂層 ＝ 1 － [[frac:9:12]] ＝ [[frac:3:12]]。",
            "**【第三階層：文化意涵與多觀點思辨】** 為什麼太魯閣族織布與阿美族巴拉告魚礁都特別重視「精準的比例與結構」？這對我們保護山林與溪流有什麼啟發？",
        ],
        "rubrics_rows": [
            ["同分母分數概念與運算", "能精準計算同分母加減與帶分數互換，並清楚說明分母不變之原理", "能正確計算同分母分數加減，偶爾在帶分數轉換需提示", "能透過色紙條操作點算單位分數個數"],
            ["文化回應與 TSEL 合作", "能深入欣賞太魯閣族織布數學智慧，並在小組討論中主動傾聽同儕", "能理解織布配比情境並參與配對討論", "能在教師引導下完成學習單塗色與基本分享"],
        ],
        "audit_rows": [
            ["1. 教案研讀與轉化", "⭐⭐⭐⭐⭐ ✅ (達標)", "完整標註 n-II-6 與 NC-4-5-1，落實 KNKLA 模式與迷思排序"],
            ["2. 學習單與評量設計", "⭐⭐⭐⭐⭐ ✅ (達標)", "採用弗瑞爾模型四宮格與三階層素養測驗，數學分數以原生 OMML 直式排版"],
            ["3. 教具整備與 UDL", "⭐⭐⭐⭐⭐ ✅ (達標)", "結合色紙條操作（動覺）、圖紋觀察（視覺）與 1-2-4-All 對話（聽覺）"],
        ],
    }


def main():
    parser = argparse.ArgumentParser(description="Export CRT-Architect lesson package to Word (.docx)")
    parser.add_argument("--input", "-i", help="Path to input JSON file containing lesson package data")
    parser.add_argument("--output", "-o", required=True, help="Output .docx file path")
    parser.add_argument("--demo", action="store_true", help="Generate a demo Grade 4 Math + Truku Weaving .docx")
    args = parser.parse_args()

    if args.demo:
        data = get_demo_data()
    elif args.input:
        with open(args.input, "r", encoding="utf-8") as f:
            data = json.load(f)
    else:
        print("Error: Provide either --input <json_file> or --demo", file=sys.stderr)
        sys.exit(1)

    build_crt_docx(data, args.output)


if __name__ == "__main__":
    main()
