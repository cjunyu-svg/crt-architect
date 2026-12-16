# 教育心理學與純正數學排版 Word (.docx) 終極匯出規範 (Educational Psychology & Math Typography Word Export Guide)

本指南規定「🧰 文化回應課程協作 v2.4.22 (CRT-Architect)」在將討論與選擇過程產出之資料（教材解析、四段式教案、課本各節各題對接表、三階層素養測驗、多元評量規準、備課健檢報告與學生探究學習單）存成 **Microsoft Word (`.docx`) 正式文件** 時，必須嚴格遵守的**教育心理學排版原則**與**純正數學符號渲染規範**。

## 一、 教育心理學視覺與認知負荷排版原則 (Educational Psychology Layout Standards)

為了讓第一線教師下載 `.docx` 後「零修改即可直接列印發放或投影授課」，排版必須符合認知負荷理論 (Cognitive Load Theory) 與通用學習設計 (UDL)：

1. **降低外在認知負荷 (Reducing Extraneous Cognitive Load)**：
   * **視覺分塊 (Visual Chunking)**：嚴禁超過 5 行的密集文字牆。每個教學步驟必須拆分為「🎯 活動目標與時間」、「🗣️ 教師關鍵提問鷹架（粗體色塊或縮排標示）」、「🙋 預設學生回應與迷思支撐」、「🌺 文化回應與 TSEL 檢核點」四個清晰視覺層次。
   * **色覺無障礙與高對比主題色**：採用溫暖專業的「山海文化配色」——主標題與表頭採用深海藍（`#1B4F72`）或山林墨綠（`#1E5631`）配純白粗體字（WCAG 對比度 > 7:1）；偶數列採用極淺米白／淺青底色（`#F2F7FA` 或 `#F4F8F5`），內文採用深炭黑（`#222222`）。
   * **字體與字級底線 (Strict Font Floor)**：
     * 標題：`20–22pt` 粗體；章節 H1：`15–16pt` 粗體；小節 H2：`13pt` 粗體（皆設定 `keep_with_next = True` 防止孤行標題）。
     * 教案與學習單內文：嚴格 `11pt`–`12pt`（國小低中年級學習單題幹建議 `12pt`），行距 `1.15–1.25`。
     * 表格儲存格內文：嚴格 `>= 10pt`（絕對禁止出現 `8pt`、`9pt` 微小字體），儲存格上下留白 `space_before = Pt(4)`、`space_after = Pt(4)`。
2. **增進生發認知負荷與鷹架支持 (Promoting Germane Cognitive Load & Scaffolding)**：
   * **學生探究學習單獨立分頁 (`doc.add_page_break()`)**：在進入「學生用探究學習單」與「三階層素養測驗卷」前強制插入分頁符號，讓教師可直接抽出該頁影印發給學生。
   * **結構化思考框架表格**：將所選的探究策略（如 `12: 弗瑞爾模型` 四宮格、`16: 同理心地圖` 四象限、`14: 交叉比對表`）繪製為帶清楚邊框與作答引導句（Sentence Starters，如：「🔍 我觀察到的共同特徵是：＿＿＿＿＿＿＿＿」）的雙欄或四宮格表格，並預留充裕手寫高度。
   * **相鄰表格防黏合保護**：在 `python-docx` 中，每兩個 `doc.add_table()` 之間必須插入一個高度 `Pt(6)` 的分隔段落，防止 Word 將兩個表格自動合併變形。

## 二、 純正數學與科學符號排版規範 (Strict Math & Scientific Typography Rules)

教師與學生在閱讀數學、自然科學教案與學習單時，**絕對不可在 Word 文件中看到任何原始 LaTeX 代碼（嚴禁出現 `$...$`、`$$...$$`、`\frac{a}{b}`、`\times`、`\div`、`\sqrt{x}`、`\cdot`、`^2`、`_1` 等未編譯字串）**！必須全面透過以下兩種方式在 `python-docx` 中精準排版：

### 1. 標準算式與幾何／代數符號：使用純正 Unicode 數學符號 + Run 上下標
* **四則運算與關係符號**：
  * 乘號一律使用 `×` (`\u00d7`)，嚴禁用 `*` 或 `x` 或 `\times`。
  * 除號一律使用 `÷` (`\u00f7`)，嚴禁用 `/`（除非表示橫式分數或單位如 `km/h`）或 `\div`。
  * 等價與不等關係：`＝` 或 `=`、`≠` (`\u2260`)、`≈` (`\u2248`)、`≤` (`\u2264`)、`≥` (`\u2265`)、`±` (`\u00b1`)、`∞` (`\u221e`)、`∝` (`\u221d`)。
  * 幾何與角度符號：`△`（三角形，如 `△ABC`）、`∠`（角，如 `∠A = 90°`）、`°`（度，`90°`、`30°C`）、`⊥`（垂直）、`∥`（平行）、`≅`（全等）、`∼`（相似）、`π`（圓周率）、`√`（根號，如 `√2`、`√(a² + b²)`）。
  * 集合與邏輯符號：`∈`、`∉`、`⊂`、`⊆`、`∪`、`∩`、`∅`、`⇒`、`⇔`、`∴`（所以）、`∵`（因為）。
* **次方（上標）與足碼／化學式（下標）**：
  * 必須透過 `python-docx` 的 `run.font.superscript = True` 與 `run.font.subscript = True` 精準渲染（例如面積單位 `cm²`、體積 `m³`、畢氏定理 `a² + b² = c²`、二氧化碳 `CO₂`、水 `H₂O`），或在單純平方／立方時使用純正上標字元搭配清晰字型，但優先使用下列輔助函式自動解析上下標與直式分數。

### 2. 直式分數与複雜方程式：使用 OpenXML 原生數學公式 (OMML `m:oMath`) 與自動排版輔助函式

在國小至高中的分數教學（如 **NC-3-2-1 認識分數**、分數加減乘除、比例式）中，學生需要看到標準的**上下直式分數 $\frac{a}{b}$** 與**帶分數 $c\frac{a}{b}$**。在生成 `.docx` 腳本時，請直接嵌入以下經過驗證的 `add_formatted_math_text()` 與 `append_omml_fraction()` 輔助函式：

```python
import re
import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Pt, RGBColor

MATH_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'

def make_omml_fraction(numerator: str, denominator: str, whole: str = "") -> str:
    """Build native Word OpenXML Math (OMML) vertical fraction (with optional mixed whole number)."""
    whole_xml = f'<m:r><m:rPr><m:nor/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="22"/></w:rPr><m:t>{whole}</m:t></m:r>' if whole else ""
    return f'''
    <m:oMath {MATH_NS}>
      {whole_xml}
      <m:f>
        <m:fPr><m:type m:val="bar"/></m:fPr>
        <m:num><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="22"/></w:rPr><m:t>{numerator}</m:t></m:r></m:num>
        <m:den><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="22"/></w:rPr><m:t>{denominator}</m:t></m:r></m:den>
      </m:f>
    </m:oMath>
    '''

def add_rich_math_paragraph_or_runs(paragraph, text: str, font_size_pt: float = 11.0, bold_default: bool = False):
    """
    Parse text containing:
    - **bold** segments
    - [[frac:whole:num:den]] or [[frac:num:den]] -> Native OMML vertical fraction
    - ^{...} or ^2 -> superscript run
    - _{...} or _2 -> subscript run
    and append cleanly formatted runs/OMML to a python-docx paragraph with zero raw LaTeX leakage.
    """
    # Normalize any residual LaTeX tokens just in case
    text = text.replace(r"\times", "×").replace(r"\div", "÷").replace(r"\pm", "±")
    text = text.replace(r"\leq", "≤").replace(r"\geq", "≥").replace(r"\neq", "≠").replace(r"\approx", "≈")
    text = re.sub(r"\\frac\{([^{}]+)\}\{([^{}]+)\}", r"[[frac:\1:\2]]", text)
    text = text.replace("$", "")

    # Split by bold markers **...**
    bold_parts = re.split(r"(\*\*.*?\*\*)", text)
    for b_part in bold_parts:
        if not b_part:
            continue
        is_bold = bold_default
        if b_part.startswith("**") and b_part.endswith("**"):
            is_bold = True
            b_part = b_part[2:-2]

        # Split by fraction/sup/sub tokens: [[frac:...]], ^{...}, _{...}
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
            elif tok.startswith("_{") and tok.endswith("}"):
                r = paragraph.add_run(tok[2:-1])
                r.font.size = Pt(font_size_pt)
                r.font.bold = is_bold
                r.font.subscript = True
            else:
                r = paragraph.add_run(tok)
                r.font.size = Pt(font_size_pt)
                r.font.bold = is_bold
```

## 三、 完整 Word 教學包標準章節結構（7 合 1 可直接使用模板）

當教師確認完成教案討論或點選「📥 產出專業排版 Word (.docx) 完整教案與學習單」時，請在沙盒環境 (`artifacts/file_generation/ttl=63d/intermediate/build_crt_docx.py`) 建立腳本並輸出至 `artifacts/file_generation/ttl=63d/output/[年級]_[學科]_[文化資產]_文化回應完整教學包.docx`，文件須包含以下可直接使用的完整結構：

1. **【單元基本資料與課程核心定位表】**（包含：縣市學校與年級、學科領域與單元名稱、預計節數、在地文化資產錨點、108 課綱核心素養／學習表現／學習內容 NC 編碼、19 項議題與 SDGs 對接、Banks 多元文化層次與 TSEL 五大素養連結）。
2. **【壹、教材深層解析與知識地圖】**（包含：大／中／次概念拆解、知識地圖座標［前置→目前→延伸］、潛在迷思概念機率排序與破除策略、專屬教學模式與 20 種探究策略媒合）。
3. **【貳、文化回應教學活動細部設計】**（依節數分節呈現：引起動機、發展活動、綜合統整；每步驟標註時間分配、**🗣️ 教師提問引導語**、**🙋 預設學生回應**、**🛠️ UDL 視聽動多元支持與評量檢核**）。
4. **【參、📐 教案 vs. 課本各節各題結構對接檢核表】**（5 欄標準表格：節數/教案主題｜課本對應節數與題號｜原題核心概念與布題｜🌺 文化回應轉化設計｜採用的探究策略）。
5. **【肆、📝 學生用探究學習單（獨立分頁，可直接影印發放）】**（包含：班級／座號／姓名／族名欄、溫暖文化情境導讀、呼應探究策略之視覺化作答表格［如四宮格／同理心地圖／比對矩陣］、起手式句型鷹架、純正直式分數與數學符號布題）。
6. **【伍、🎯 三階層素養測驗題本與多元評量規準 (Rubrics)（獨立分頁）】**（包含：第一階層［同文化情境題］、第二階層［跨文化遷移題］、第三階層［文化思辨與行動題］、教師解答與解析，以及優異／達標／待加強三等級 Rubrics 評量表）。
7. **【陸、🔍 備課健檢六大維度星級報告與教師自我反思清單】**（包含：六大維度星級燈號查核表、TSEL 環境升級包配置與課前／課後文化敏感度自我檢核表）。
