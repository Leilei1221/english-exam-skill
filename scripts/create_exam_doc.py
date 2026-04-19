#!/usr/bin/env python3
"""
create_exam_doc.py
根據 JSON 格式考卷資料，產生考卷相關 Word 文件（B4 尺寸）。

產出文件：
  題目卷       — 永遠生成
  答案及解析卷  — 永遠生成（教師用，紅字標示答案與解析）
  答案卷       — 可選，加上 --answer-sheet 旗標或 metadata.generate_answer_sheet=true

答案分配：A/B/C/D 各約 25%，選項隨機洗牌。
填空題：每個單字對應一個獨立格子，格子較寬。

用法：
  python3 create_exam_doc.py < exam_data.json
  python3 create_exam_doc.py '{ ...JSON... }'
  python3 create_exam_doc.py '{ ...JSON... }' --answer-sheet
"""
from __future__ import annotations

import copy
import json
import os
import random
import re
import sys
from pathlib import Path

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("缺少 python-docx，請執行：pip3 install python-docx", file=sys.stderr)
    sys.exit(1)

ASSETS_DIR = Path(__file__).parent.parent / "assets"
TEMPLATE_PATH = ASSETS_DIR / "考卷範本.docx"
DESKTOP = Path.home() / "Desktop"

# B4 (ISO 216): 250mm × 353mm
B4_WIDTH  = Cm(25.0)
B4_HEIGHT = Cm(35.3)
# 邊距：左2.5 右2.0 上2.0 下2.0 → 可用寬度 20.5cm
MARGIN_LEFT   = Cm(2.5)
MARGIN_RIGHT  = Cm(2.0)
MARGIN_TOP    = Cm(2.0)
MARGIN_BOTTOM = Cm(2.0)
USABLE_WIDTH_CM = 20.5  # 25.0 - 2.5 - 2.0

# 選擇題 A/B/C/D 標籤
MC_LABELS = ['A', 'B', 'C', 'D']
# 視為選擇題的 subsection 類型
MC_TYPES = ("mc", "dialogue", "cloze", "reading", "literacy")

# 填空格：每個單字用 12 個全形底線，單字間用 3 個全形空格隔開
BLANK_BOX = "＿" * 12
BLANK_SEP = "　　　"
CIRCLE_NUMS = ["①", "②", "③", "④", "⑤", "⑥"]

RED = RGBColor(0xC0, 0x00, 0x00)


# ═══════════════════════════════════════════
# 答案分配平衡（A/B/C/D 各約 25%，選項洗牌）
# ═══════════════════════════════════════════

def balance_answer_distribution(data: dict) -> dict:
    """
    對所有 MC 題目重新洗牌選項，使最終答案 A/B/C/D 各佔約 25%。
    同時更新 data["answers"] 以對應新選項順序。
    非選擇題答案（填空、重組、翻譯）不受影響。
    """
    data = copy.deepcopy(data)
    answers = list(data.get("answers", []))

    # 蒐集 MC 題目位置與題號
    mc_refs: list[tuple[int, int, int, int]] = []  # (section_i, subsec_i, q_i, flat_q_num)
    q_num = 1
    for si, section in enumerate(data.get("sections", [])):
        for ssi, subsec in enumerate(section.get("subsections", [])):
            qtype = subsec.get("type", "mc")
            for qi, q in enumerate(subsec.get("questions", [])):
                if qtype in MC_TYPES:
                    mc_refs.append((si, ssi, qi, q_num))
                q_num += 1

    n = len(mc_refs)
    if n == 0:
        return data

    # 建立平衡的目標位置序列（每個位置各 n//4 次，餘數補到前幾個）
    target_positions: list[int] = []
    for pos in range(4):
        cnt = n // 4 + (1 if pos < n % 4 else 0)
        target_positions.extend([pos] * cnt)
    random.shuffle(target_positions)

    for (si, ssi, qi, q_num_i), target_pos in zip(mc_refs, target_positions):
        q = data["sections"][si]["subsections"][ssi]["questions"][qi]
        options = q.get("options", [])
        if len(options) < 4:
            continue

        ans_str = answers[q_num_i - 1] if q_num_i - 1 < len(answers) else "A"
        if ans_str not in MC_LABELS:
            continue  # 非 MC 答案，跳過

        current_pos = MC_LABELS.index(ans_str)
        if current_pos >= len(options):
            continue

        correct_opt = options[current_pos]
        others = [opt for i, opt in enumerate(options) if i != current_pos]
        random.shuffle(others)

        new_opts = others[:target_pos] + [correct_opt] + others[target_pos:]
        q["options"] = new_opts
        answers[q_num_i - 1] = MC_LABELS[target_pos]

    data["answers"] = answers
    return data


# ═══════════════════════════════════════════
# 工具函式
# ═══════════════════════════════════════════

def add_run(paragraph, text: str, bold=False, size_pt=12,
            color: RGBColor | None = None, underline=False):
    r = paragraph.add_run(text)
    r.bold = bold
    r.underline = underline
    r.font.size = Pt(size_pt)
    if color:
        r.font.color.rgb = color
    return r


def set_cell_width(cell, width_cm: float):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcW = tcPr.find(qn('w:tcW'))
    if tcW is None:
        tcW = OxmlElement('w:tcW')
        tcPr.append(tcW)
    tcW.set(qn('w:w'), str(int(width_cm * 567)))
    tcW.set(qn('w:type'), 'dxa')


def set_row_min_height(row, height_cm: float):
    tr = row._tr
    trPr = tr.get_or_add_trPr()
    trHeight = OxmlElement('w:trHeight')
    trHeight.set(qn('w:val'), str(int(height_cm * 567)))
    trHeight.set(qn('w:hRule'), 'atLeast')
    trPr.append(trHeight)


def set_cell_valign_center(cell):
    from docx.enum.table import WD_ALIGN_VERTICAL as _VA
    cell.vertical_alignment = _VA.CENTER


def remove_table_borders(table):
    """移除表格所有框線（用於選項無框排版）"""
    tbl = table._tbl
    tblPr = tbl.find(qn('w:tblPr'))
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)
    # 移除舊的 tblBorders（若存在）
    for old in tblPr.findall(qn('w:tblBorders')):
        tblPr.remove(old)
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'none')
        border.set(qn('w:sz'), '0')
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), 'auto')
        tblBorders.append(border)
    tblPr.append(tblBorders)


# B4 可用寬度 20.5cm，選項四欄定位點（每欄 ~5.1cm）
OPT_TABS_CM = [5.125, 10.25, 15.375]

def set_tab_stops(paragraph, positions_cm):
    """在段落設置左對齊定位點"""
    pPr = paragraph._p.get_or_add_pPr()
    for existing in pPr.findall(qn('w:tabs')):
        pPr.remove(existing)
    tabs_el = OxmlElement('w:tabs')
    for pos in positions_cm:
        tab = OxmlElement('w:tab')
        tab.set(qn('w:val'), 'left')
        tab.set(qn('w:pos'), str(int(pos * 567)))
        tabs_el.append(tab)
    pPr.append(tabs_el)


def word_count(s: str) -> int:
    """計算字串中的英文單字數（以空格分隔）"""
    return max(1, len(s.strip().split())) if s.strip() else 1


def fill_boxes_text(answer: str) -> str:
    """根據答案單字數，生成填空格文字（無圈號），用於答案卷獨立列"""
    n = word_count(answer)
    SINGLE = "_" * 14
    if n == 1:
        return "_" * 16
    return "   ".join([SINGLE] * n)


def inject_fill_boxes(stem: str, answer: str) -> str:
    """將題幹中的連續底線（_+）替換為獨立填空格（無圈號），嵌入句中。
    使用 ASCII 底線避免全形底線在 Word 中產生連接線（紫線）問題。
    例：answer='look for'(2字) → ______________   ______________
    """
    n = word_count(answer) if answer else 1
    SINGLE = "_" * 14  # ASCII 底線，不用全形（全形會產生連接線）
    if n == 1:
        inline = "_" * 16
    else:
        inline = "   ".join([SINGLE] * n)  # 3個空格分隔，視覺上明顯分開
    return re.sub(r'_+', inline, stem, count=1)


def set_page_b4(doc: Document):
    sec = doc.sections[0]
    sec.page_width    = B4_WIDTH
    sec.page_height   = B4_HEIGHT
    sec.left_margin   = MARGIN_LEFT
    sec.right_margin  = MARGIN_RIGHT
    sec.top_margin    = MARGIN_TOP
    sec.bottom_margin = MARGIN_BOTTOM


# ═══════════════════════════════════════════
# 表頭
# ═══════════════════════════════════════════

def build_header(doc: Document, meta: dict, label: str = ""):
    """
    第一行（置中）：學校 學年度 學期 考試 科目 [label]
    表格 2×4：
      row0: [命題教師：XXX] | [題目卷N頁 … 合併col1~3]
      row1: [適用班級：XXX] | [班級：] | [座號：] | [姓名：]
    """
    school      = meta.get("school", "國立玉里高級中學")
    year        = meta.get("year", "")
    semester    = meta.get("semester", "")
    exam        = meta.get("exam", "")
    subject     = meta.get("subject", "英文")
    teacher     = meta.get("teacher", "")
    class_scope = meta.get("class_scope", "")
    total_pages = meta.get("total_pages", 4)

    # ── 第一行
    p0 = doc.add_paragraph()
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(0)
    p0.paragraph_format.space_after  = Pt(6)
    header_text = f"{school}　{year}　{semester}　{exam}　科目：{subject}"
    if label:
        header_text += f"　{label}"
    add_run(p0, header_text, size_pt=12)

    # ── 表格 2×4
    # B4 可用寬度 20.5cm：col0=8.2cm(40%), col1~3=4.1cm each
    LEFT_W  = USABLE_WIDTH_CM * 0.40          # 8.2cm
    RIGHT_W = USABLE_WIDTH_CM * 0.60 / 3      # 4.1cm

    table = doc.add_table(rows=2, cols=4)
    table.style = 'Table Grid'

    # row0
    row0 = table.rows[0]
    row0.cells[0].text = f"命題教師：{teacher}"
    pages_text = f"題目卷 {total_pages} 頁　答案卷 0 張　答案卡 0 張"
    merged = row0.cells[1].merge(row0.cells[2]).merge(row0.cells[3])
    merged.text = pages_text

    # row1
    row1 = table.rows[1]
    row1.cells[0].text = f"適用班級：{class_scope}"
    row1.cells[1].text = "班級："
    row1.cells[2].text = "座號："
    row1.cells[3].text = "姓名："

    # 欄寬、列高、字體
    for row in table.rows:
        set_row_min_height(row, 1.0)
        for i, cell in enumerate(row.cells):
            set_cell_width(cell, LEFT_W if i == 0 else RIGHT_W)
            set_cell_valign_center(cell)
            for p in cell.paragraphs:
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after  = Pt(3)
                for r in p.runs:
                    r.font.size = Pt(12)

    doc.add_paragraph()  # 空行


# ═══════════════════════════════════════════
# 大題 / 小題 標題
# ═══════════════════════════════════════════

def add_section_title(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(2)
    add_run(p, title, size_pt=12)
    return p


def add_instruction(doc: Document, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(2)
    add_run(p, text, size_pt=11)


# ═══════════════════════════════════════════
# 選擇題（mc / dialogue / reading / literacy）
# ═══════════════════════════════════════════

ANSWER_BOX      = "（　 　）"
ANSWER_BOX_WIDE = "（　  　）"


def add_mc_question(doc, number, stem, options,
                    answer=None, explanation=None, show_answer=False):
    # 題幹行：答案括號 + 題號 + 題幹
    p_stem = doc.add_paragraph()
    p_stem.paragraph_format.space_before = Pt(1)
    p_stem.paragraph_format.space_after  = Pt(0)

    if show_answer and answer:
        add_run(p_stem, f"（ {answer} ）", bold=True, size_pt=12, color=RED)
    else:
        add_run(p_stem, ANSWER_BOX, size_pt=12)
    add_run(p_stem, f"{number}. {stem}", size_pt=12)

    # 選項：根據選項長度自動選擇排版
    # 短選項（字彙）→ 1列4欄；長選項（對話/閱讀）→ 2列2欄，確保完整一列
    if options:
        labels = ['(A)', '(B)', '(C)', '(D)']
        max_opt_len = max((len(opt) for opt in options[:4]), default=0)
        use_two_col = max_opt_len > 18  # 長於18字元的選項用2欄

        if use_two_col:
            # 2列×2欄，每欄 10.25cm，長句子不會被截斷
            tbl = doc.add_table(rows=2, cols=2)
            remove_table_borders(tbl)
            col_w = USABLE_WIDTH_CM / 2  # 10.25cm
            for ri in range(2):
                row = tbl.rows[ri]
                for ci in range(2):
                    oi = ri * 2 + ci
                    if oi < len(options):
                        cell = row.cells[ci]
                        set_cell_width(cell, col_w)
                        set_cell_valign_center(cell)
                        p_opt = cell.paragraphs[0]
                        p_opt.paragraph_format.space_before = Pt(2) if ri == 0 else Pt(0)
                        p_opt.paragraph_format.space_after  = Pt(0) if ri == 0 else Pt(4)
                        add_run(p_opt, f"{labels[oi]} {options[oi]}", size_pt=12)
        else:
            # 1列×4欄，每欄 5.125cm，字彙題短選項全在同一列
            tbl = doc.add_table(rows=1, cols=4)
            remove_table_borders(tbl)
            col_w = USABLE_WIDTH_CM / 4  # 5.125cm
            row = tbl.rows[0]
            for ci, (lbl, opt) in enumerate(zip(labels, options[:4])):
                cell = row.cells[ci]
                set_cell_width(cell, col_w)
                set_cell_valign_center(cell)
                p_opt = cell.paragraphs[0]
                p_opt.paragraph_format.space_before = Pt(2)
                p_opt.paragraph_format.space_after  = Pt(4)
                add_run(p_opt, f"{lbl} {opt}", size_pt=12)

    # 解析
    if show_answer and explanation:
        p_exp = doc.add_paragraph()
        p_exp.paragraph_format.space_before = Pt(0)
        p_exp.paragraph_format.space_after  = Pt(3)
        add_run(p_exp, f"　　【解析】{explanation}", bold=True, size_pt=11, color=RED)


# ═══════════════════════════════════════════
# 綜合測驗（cloze）
# ═══════════════════════════════════════════

def add_cloze_passage(doc, passage):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(2)
    add_run(p, f"\u3000\u3000{passage}", size_pt=12)


def add_cloze_question(doc, number, options,
                       answer=None, explanation=None, show_answer=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(1)

    if show_answer and answer:
        add_run(p, f"（ {answer} ）", bold=True, size_pt=12, color=RED)
    else:
        add_run(p, ANSWER_BOX_WIDE, size_pt=12)
    add_run(p, f"{number}. ", size_pt=12)

    labels = ['(A)', '(B)', '(C)', '(D)']
    opt_parts = [f"{lbl} {opt}" for lbl, opt in zip(labels, options[:4])]
    set_tab_stops(p, OPT_TABS_CM)
    add_run(p, "\t".join(opt_parts), size_pt=12)

    if show_answer and explanation:
        p_exp = doc.add_paragraph()
        p_exp.paragraph_format.space_before = Pt(0)
        p_exp.paragraph_format.space_after  = Pt(3)
        add_run(p_exp, f"　　【解析】{explanation}", bold=True, size_pt=11, color=RED)


# ═══════════════════════════════════════════
# 填空題（每個單字一格，格子較大）
# ═══════════════════════════════════════════

def add_fill_question(doc, number, stem,
                      answer=None, explanation=None, show_answer=False):
    """
    格式（題目卷）：格子嵌入句中，___ 替換為 ①＿＿ ②＿＿
    格式（答案卷）：顯示原題幹 + 【答案】紅字
    """
    p_stem = doc.add_paragraph()
    p_stem.paragraph_format.space_before = Pt(3)
    p_stem.paragraph_format.space_after  = Pt(6)

    if show_answer and answer:
        # 答案卷：顯示題號+原始題幹，再接答案
        add_run(p_stem, f"{number}. {stem}", size_pt=12)
        p_ans = doc.add_paragraph()
        p_ans.paragraph_format.space_before = Pt(0)
        p_ans.paragraph_format.space_after  = Pt(3)
        add_run(p_ans, f"　　【答案】{answer}", bold=True, size_pt=12, color=RED)
    else:
        # 題目卷：將底線替換為圈號格子，直接嵌入句中
        modified_stem = inject_fill_boxes(stem, answer or "")
        add_run(p_stem, f"{number}. {modified_stem}", size_pt=12)

    if show_answer and explanation:
        p_exp = doc.add_paragraph()
        p_exp.paragraph_format.space_after = Pt(3)
        add_run(p_exp, f"　　【解析】{explanation}", bold=True, size_pt=11, color=RED)


# ═══════════════════════════════════════════
# 句子重組
# ═══════════════════════════════════════════

def add_rearrange_question(doc, number, scrambled,
                           answer=None, explanation=None, show_answer=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(0)
    add_run(p, f"{number}. {scrambled}", size_pt=12)

    p2 = doc.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after  = Pt(2)

    if show_answer and answer:
        add_run(p2, f"→ {answer}", bold=True, size_pt=12, color=RED)
    else:
        add_run(p2, "→ " + "　" * 32, size_pt=12)

    if show_answer and explanation:
        p_exp = doc.add_paragraph()
        p_exp.paragraph_format.space_after = Pt(3)
        add_run(p_exp, f"　　【解析】{explanation}", bold=True, size_pt=11, color=RED)


# ═══════════════════════════════════════════
# 中翻英
# ═══════════════════════════════════════════

def add_translation_question(doc, number, stem,
                              answer=None, explanation=None, show_answer=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after  = Pt(2)
    add_run(p, f"{number}. {stem}", size_pt=12)

    for i in range(2):
        p_ans = doc.add_paragraph()
        p_ans.paragraph_format.space_before = Pt(4)
        p_ans.paragraph_format.space_after  = Pt(6)
        if show_answer and answer and i == 0:
            add_run(p_ans, answer, bold=True, size_pt=12, color=RED)
        else:
            add_run(p_ans, "_" * 72, size_pt=12)

    if show_answer and explanation:
        p_exp = doc.add_paragraph()
        p_exp.paragraph_format.space_after = Pt(4)
        add_run(p_exp, f"　　【解析】{explanation}", bold=True, size_pt=11, color=RED)


# ═══════════════════════════════════════════
# 主考卷建立（題目卷 / 答案及解析卷）
# ═══════════════════════════════════════════

def build_document(data: dict, show_answer: bool,
                   template_doc=None) -> Document:
    doc = Document()
    set_page_b4(doc)

    # 嘗試沿用範本的 Normal 字體
    if template_doc:
        try:
            src_font = template_doc.styles['Normal'].font.name
            if src_font:
                doc.styles['Normal'].font.name = src_font
        except Exception:
            pass

    meta = data.get("metadata", {})

    if show_answer:
        p_notice = doc.add_paragraph()
        p_notice.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_run(p_notice, "★ 答案及解析卷（教師用，請勿發給學生）★",
                bold=True, size_pt=13, color=RED)

    build_header(doc, meta)

    q_num = 1
    answers_flat = data.get("answers", [])
    explanations_flat = data.get("explanations", [])

    def get_ans(n):
        return str(answers_flat[n - 1]) if 0 <= n - 1 < len(answers_flat) else ""

    def get_exp(n):
        return str(explanations_flat[n - 1]) if 0 <= n - 1 < len(explanations_flat) else ""

    for section_data in data.get("sections", []):
        add_section_title(doc, section_data.get("title", ""))

        for subsec in section_data.get("subsections", []):
            qtype = subsec.get("type", "mc")

            if subsec.get("subtitle"):
                add_section_title(doc, subsec["subtitle"])
            if subsec.get("instruction"):
                add_instruction(doc, subsec["instruction"])

            if qtype in ("mc", "dialogue", "reading", "literacy"):
                if subsec.get("passage"):
                    add_cloze_passage(doc, subsec["passage"])
                for q in subsec.get("questions", []):
                    add_mc_question(doc, q_num, q.get("stem", ""),
                                    q.get("options", []),
                                    answer=get_ans(q_num),
                                    explanation=get_exp(q_num),
                                    show_answer=show_answer)
                    q_num += 1

            elif qtype == "cloze":
                if subsec.get("passage"):
                    add_cloze_passage(doc, subsec["passage"])
                for q in subsec.get("questions", []):
                    add_cloze_question(doc, q_num, q.get("options", []),
                                       answer=get_ans(q_num),
                                       explanation=get_exp(q_num),
                                       show_answer=show_answer)
                    q_num += 1

            elif qtype == "fill":
                for q in subsec.get("questions", []):
                    add_fill_question(doc, q_num, q.get("stem", ""),
                                      answer=get_ans(q_num),
                                      explanation=get_exp(q_num),
                                      show_answer=show_answer)
                    q_num += 1

            elif qtype == "rearrange":
                for q in subsec.get("questions", []):
                    add_rearrange_question(doc, q_num, q.get("scrambled", ""),
                                           answer=get_ans(q_num),
                                           explanation=get_exp(q_num),
                                           show_answer=show_answer)
                    q_num += 1

            elif qtype == "translation":
                for q in subsec.get("questions", []):
                    add_translation_question(doc, q_num, q.get("stem", ""),
                                             answer=get_ans(q_num),
                                             explanation=get_exp(q_num),
                                             show_answer=show_answer)
                    q_num += 1

    if not show_answer:
        # 「試題結束」放在頁尾，每一頁底端都會顯示
        footer = doc.sections[0].footer
        p_footer = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p_footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_footer.clear()
        add_run(p_footer, "—— 試題結束，請確認作答完整 ——", size_pt=11)

    return doc


# ═══════════════════════════════════════════
# 學生答案卷（可選，B4 一張為目標）
# ═══════════════════════════════════════════

def build_answer_sheet_doc(data: dict, template_doc=None) -> Document:
    """
    學生作答用答案卷：
    - 表頭同題目卷
    - 選擇題：5欄表格，每格 題號 + 填寫空格
    - 填空題：每題顯示與題目卷相同的填空格（每單字一格）
    - 句子重組 / 中翻英：留作答空間
    """
    doc = Document()
    set_page_b4(doc)

    meta = data.get("metadata", {})
    build_header(doc, meta, label="（學生答案卷）")

    answers_flat = data.get("answers", [])

    def get_ans(n):
        return str(answers_flat[n - 1]) if 0 <= n - 1 < len(answers_flat) else ""

    # 蒐集各題型資訊
    mc_nums: list[int] = []
    fill_qs: list[tuple[int, str]] = []   # (題號, 答案)
    rearrange_nums: list[int] = []
    translation_nums: list[int] = []

    q_num = 1
    for section_data in data.get("sections", []):
        for subsec in section_data.get("subsections", []):
            qtype = subsec.get("type", "mc")
            for q in subsec.get("questions", []):
                if qtype in MC_TYPES:
                    mc_nums.append(q_num)
                elif qtype == "fill":
                    fill_qs.append((q_num, get_ans(q_num)))
                elif qtype == "rearrange":
                    rearrange_nums.append(q_num)
                elif qtype == "translation":
                    translation_nums.append(q_num)
                q_num += 1

    # ── 一、選擇題
    if mc_nums:
        total_mc = len(mc_nums)
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after  = Pt(3)
        add_run(p, f"一、選擇題　第 {mc_nums[0]}–{mc_nums[-1]} 題"
                   f"（共 {total_mc} 題，每格請填寫 A、B、C 或 D）", size_pt=12)

        COLS = 5
        rows_needed = (total_mc + COLS - 1) // COLS
        tbl = doc.add_table(rows=rows_needed, cols=COLS)
        tbl.style = 'Table Grid'

        col_w = USABLE_WIDTH_CM / COLS  # 4.1cm

        for ri in range(rows_needed):
            row = tbl.rows[ri]
            set_row_min_height(row, 2.0)   # 加高，避免字跡較大時打結
            for ci in range(COLS):
                cell = row.cells[ci]
                set_cell_width(cell, col_w)
                set_cell_valign_center(cell)
                idx = ri * COLS + ci
                if idx < total_mc:
                    q_no = mc_nums[idx]
                    p_cell = cell.paragraphs[0]
                    p_cell.alignment = WD_ALIGN_PARAGRAPH.LEFT  # 靠左對齊
                    p_cell.paragraph_format.space_before = Pt(2)
                    p_cell.paragraph_format.space_after  = Pt(2)
                    # 格式：只顯示題號，格子本身就是作答空間
                    add_run(p_cell, f"{q_no}.", size_pt=12)

        doc.add_paragraph()

    # ── 二、非選擇題
    non_mc = fill_qs or rearrange_nums or translation_nums
    if non_mc:
        p2 = doc.add_paragraph()
        p2.paragraph_format.space_before = Pt(6)
        p2.paragraph_format.space_after  = Pt(2)
        add_run(p2, "二、非選擇題", bold=True, size_pt=12)

    sub_idx = 1  # 小題序號 （一）（二）（三）
    sub_labels = ["（一）", "（二）", "（三）"]

    # 填空
    if fill_qs:
        lbl = sub_labels[sub_idx - 1]; sub_idx += 1
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(3)
        pt.paragraph_format.space_after  = Pt(2)
        add_run(pt, f"{lbl}填空　第 {fill_qs[0][0]}–{fill_qs[-1][0]} 題", size_pt=12)

        for fnum, fans in fill_qs:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after  = Pt(5)
            boxes = fill_boxes_text(fans) if fans else BLANK_BOX
            add_run(p, f"{fnum}.　{boxes}", size_pt=12)

    # 句子重組
    if rearrange_nums:
        lbl = sub_labels[sub_idx - 1]; sub_idx += 1
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(4)
        pt.paragraph_format.space_after  = Pt(2)
        add_run(pt, f"{lbl}句子重組　第 {rearrange_nums[0]}–{rearrange_nums[-1]} 題", size_pt=12)

        for rnum in rearrange_nums:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after  = Pt(7)
            add_run(p, f"{rnum}.　→　" + "＿" * 30, size_pt=12)

    # 中翻英
    if translation_nums:
        lbl = sub_labels[sub_idx - 1]; sub_idx += 1
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(4)
        pt.paragraph_format.space_after  = Pt(2)
        add_run(pt, f"{lbl}中翻英　第 {translation_nums[0]}–{translation_nums[-1]} 題", size_pt=12)

        for tnum in translation_nums:
            for line in range(2):
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after  = Pt(3)
                prefix = f"{tnum}.　" if line == 0 else "　　"
                add_run(p, prefix + "_" * 68, size_pt=12)

    return doc


# ═══════════════════════════════════════════
# 主程式
# ═══════════════════════════════════════════

def main():
    generate_answer_sheet = "--answer-sheet" in sys.argv
    args = [a for a in sys.argv[1:] if not a.startswith("--")]

    if args:
        raw = args[0]
    else:
        raw = sys.stdin.read()

    try:
        data = json.loads(raw)
    except json.JSONDecodeError as e:
        print(f"JSON 解析失敗：{e}", file=sys.stderr)
        sys.exit(1)

    # 平衡答案分配（選項隨機洗牌）
    data = balance_answer_distribution(data)

    # 嘗試載入範本（沿用字體）
    template_doc = None
    if TEMPLATE_PATH.exists():
        try:
            template_doc = Document(str(TEMPLATE_PATH))
            print(f"已載入範本：{TEMPLATE_PATH}", file=sys.stderr)
        except Exception as e:
            print(f"載入範本失敗（使用預設格式）：{e}", file=sys.stderr)

    meta = data.get("metadata", {})
    year        = meta.get("year", "")
    semester    = meta.get("semester", "")
    class_name  = meta.get("class", "")
    exam        = meta.get("exam", "")
    subject     = meta.get("subject", "英文")
    prefix      = f"{year}{semester}{class_name}{exam}{subject}"

    q_path = DESKTOP / f"{prefix}題目卷.docx"
    a_path = DESKTOP / f"{prefix}答案及解析卷.docx"
    s_path = DESKTOP / f"{prefix}答案卷.docx"

    print("正在生成題目卷...", file=sys.stderr)
    q_doc = build_document(data, show_answer=False, template_doc=template_doc)
    q_doc.save(str(q_path))
    print(f"題目卷已儲存：{q_path}")

    print("正在生成答案及解析卷...", file=sys.stderr)
    a_doc = build_document(data, show_answer=True, template_doc=template_doc)
    a_doc.save(str(a_path))
    print(f"答案及解析卷已儲存：{a_path}")

    if generate_answer_sheet or meta.get("generate_answer_sheet", False):
        print("正在生成學生答案卷...", file=sys.stderr)
        s_doc = build_answer_sheet_doc(data, template_doc=template_doc)
        s_doc.save(str(s_path))
        print(f"學生答案卷已儲存：{s_path}")

    print("✅ 完成", file=sys.stderr)


if __name__ == "__main__":
    main()
