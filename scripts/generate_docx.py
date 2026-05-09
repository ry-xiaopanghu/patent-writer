#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
按通用"中国发明专利技术交底书"模板格式生成 .docx
用法: python3 generate_docx.py --output <path> --content <json_file>

content JSON 结构（按模板字段，旧字段保留向后兼容）：
{
  "title": "发明名称",
  "case_number": "",
  "writer_name": "", "writer_email": "", "writer_phone": "",
  "patent_engineer_name": "",
  "patent_engineer_email": "",
  "patent_engineer_phone": "",

  "easy_to_verify": "是" | "否",
  "verify_methods": "...",
  "verify_difficulties": "",

  "abbreviations": [{"zh":"...", "en":"..."}],

  "tech_field_description": "...",
  "tech_field_industry_status": "...",

  "prior_art_exists": "是",
  "prior_art_solutions": [{"name":"...","description":"...","drawbacks":"..."}],
  "prior_art_solved_drawbacks": "...",
  "competitor_info": "",
  "prior_art_references": ["..."],
  "earlier_patents": "",

  "scenario_description": "...",
  "scenario_diagram_mermaid": "...",

  "tech_problems": ["...", "..."],

  "tech_type": "method",
  "method_steps_detail": "...",
  "method_flowchart_mermaid": "...",
  "method_key_steps": "...",
  "method_alternatives": "",
  "method_multi_device": "",
  "method_formulas": "",
  "method_terminology_notes": "",

  "effects": ["...", "..."],

  "claims": [...],
  "abstract": "...",
  "references": [...],

  "extra_diagrams": [
    {"caption": "图N 说明", "mermaid": "..."}
  ]
}
"""

import argparse
import json
import os
import sys
import subprocess
import tempfile
import struct
from pathlib import Path
from datetime import datetime

try:
    from docx import Document
    from docx.shared import Pt, RGBColor, Cm, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.enum.style import WD_STYLE_TYPE
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    subprocess.run([sys.executable, "-m", "pip", "install", "python-docx", "-q"], check=True)
    from docx import Document
    from docx.shared import Pt, RGBColor, Cm, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement


# ─────────────────────────────────────────────────────────────────
# 样式工具
# ─────────────────────────────────────────────────────────────────

SONGTI = '宋体'
HEITI = '黑体'

def set_run_font(run, name=SONGTI, size=12, bold=False, color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)
    # 中文字体需要单独设 eastAsia
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), name)
    rFonts.set(qn('w:ascii'), name)
    rFonts.set(qn('w:hAnsi'), name)


def set_cell_bg(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color)
    tcPr.append(shd)


def add_h1(doc, text):
    """章节大标题：黑体小三 16pt 加粗，段前 18pt 段后 12pt"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18)
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(text)
    set_run_font(run, name=HEITI, size=16, bold=True)
    return p


def add_h2(doc, text):
    """二级标题：黑体四号 14pt 加粗，段前 12pt 段后 6pt"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(text)
    set_run_font(run, name=HEITI, size=14, bold=True)
    return p


def add_question(doc, text):
    """问题行：宋体 12pt 加粗（模拟模板的"1、xxxx？"问题样式）"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(text)
    set_run_font(run, name=SONGTI, size=12, bold=True)
    return p


def add_answer(doc, text):
    """回答正文：宋体 12pt，首行缩进 2 字符，1.5 倍行距，段后 6pt"""
    if not text:
        text = '（待填写）'
    for para_text in str(text).strip().split('\n'):
        if not para_text.strip():
            continue
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0.74)  # 2 个汉字宽度
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(para_text)
        set_run_font(run, name=SONGTI, size=12)


def add_hint(doc, text):
    """提示语：宋体 10.5pt 灰色斜体（模板里的"提示：..."）"""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    set_run_font(run, name=SONGTI, size=10.5, color=(120, 120, 120))
    run.italic = True


def add_bullet(doc, items):
    """无序列表"""
    for item in items:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.74)
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run('• ' + str(item))
        set_run_font(run, name=SONGTI, size=12)


def add_numbered(doc, items):
    """有序列表"""
    for i, item in enumerate(items, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.74)
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(f'{i}. {str(item)}')
        set_run_font(run, name=SONGTI, size=12)


def insert_figure(doc, image_path, caption='', max_width_cm=14, max_height_cm=18):
    """插入图：自适应宽高比，独立居中段落，避免被文字段落挤压。"""
    try:
        with open(image_path, 'rb') as f:
            data = f.read()
        if data[:8] == b'\x89PNG\r\n\x1a\n':
            w_px, h_px = struct.unpack('>II', data[16:24])
        else:
            w_px, h_px = max_width_cm * 100, max_height_cm * 100
    except Exception:
        w_px, h_px = max_width_cm * 100, max_height_cm * 100

    aspect = w_px / h_px if h_px else 1.0
    if aspect >= 1.0:
        target_w = max_width_cm
        target_h = target_w / aspect
        if target_h > max_height_cm:
            target_h = max_height_cm
            target_w = target_h * aspect
    else:
        target_h = max_height_cm
        target_w = target_h * aspect
        if target_w > max_width_cm:
            target_w = max_width_cm
            target_h = target_w / aspect

    pic_para = doc.add_paragraph()
    pic_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_para.paragraph_format.space_before = Pt(8)
    pic_para.paragraph_format.space_after = Pt(4)
    run = pic_para.add_run()
    run.add_picture(image_path, width=Cm(target_w), height=Cm(target_h))

    if caption:
        cap = doc.add_paragraph(caption)
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap.paragraph_format.space_after = Pt(12)
        for r in cap.runs:
            set_run_font(r, name=SONGTI, size=10.5)


# ─────────────────────────────────────────────────────────────────
# Mermaid 渲染（mmdc → mermaid.ink → kroki.io 三级回退）
# ─────────────────────────────────────────────────────────────────

def try_render_mermaid(mermaid_code, output_path):
    """将 Mermaid 渲染为 PNG。优先本地 mmdc，失败回退在线 mermaid.ink/kroki.io。"""
    # 1) 本地 mmdc
    try:
        with tempfile.NamedTemporaryFile(mode='w', suffix='.mmd', delete=False, encoding='utf-8') as f:
            f.write(mermaid_code)
            mmd_path = f.name
        result = subprocess.run(
            ['mmdc', '-i', mmd_path, '-o', output_path, '-b', 'white'],
            capture_output=True, timeout=30
        )
        os.unlink(mmd_path)
        if result.returncode == 0 and Path(output_path).exists():
            return output_path
    except (FileNotFoundError, subprocess.TimeoutExpired):
        pass

    # 2) mermaid.ink
    try:
        import urllib.request, base64
        encoded = base64.urlsafe_b64encode(mermaid_code.encode('utf-8')).decode('ascii')
        url = f"https://mermaid.ink/img/{encoded}?type=png&bgColor=white"
        req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = resp.read()
            if resp.headers.get('content-type', '').startswith('image/'):
                with open(output_path, 'wb') as f:
                    f.write(data)
                return output_path
    except Exception:
        pass

    # 3) kroki.io
    try:
        import urllib.request, zlib, base64
        compressed = zlib.compress(mermaid_code.encode('utf-8'), 9)
        encoded = base64.urlsafe_b64encode(compressed).decode('ascii')
        url = f"https://kroki.io/mermaid/png/{encoded}"
        req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = resp.read()
            if resp.headers.get('content-type', '').startswith('image/'):
                with open(output_path, 'wb') as f:
                    f.write(data)
                return output_path
    except Exception:
        pass

    return None


def render_and_insert_diagram(doc, mermaid_code, caption, output_dir, slug):
    """渲染并插入一张 mermaid 图。失败则插入源码占位。"""
    if not mermaid_code:
        return
    img_path = os.path.join(output_dir, f"{slug}.png")
    rendered = try_render_mermaid(mermaid_code, img_path)
    if rendered:
        insert_figure(doc, rendered, caption=caption)
    else:
        add_answer(doc, f'{caption}（自动渲染失败，Mermaid源码如下）：')
        p = doc.add_paragraph(mermaid_code)
        p.paragraph_format.left_indent = Cm(0.5)
        for r in p.runs:
            set_run_font(r, name='Courier New', size=10)


# ─────────────────────────────────────────────────────────────────
# 主生成函数
# ─────────────────────────────────────────────────────────────────

def generate_docx(content: dict, output_path: str):
    doc = Document()

    # 页面设置
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(3)
    section.right_margin = Cm(2.5)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)

    # 默认 Normal 样式
    style = doc.styles['Normal']
    style.font.name = SONGTI
    style.font.size = Pt(12)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), SONGTI)

    output_path = os.path.expanduser(output_path)
    output_dir = os.path.dirname(output_path)
    os.makedirs(output_dir, exist_ok=True)
    slug_base = Path(output_path).stem

    # ─── 封面大标题 ───
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(36)
    p.paragraph_format.space_after = Pt(24)
    run = p.add_run('技 术 交 底 书')
    set_run_font(run, name=HEITI, size=26, bold=True)

    # 内部案号
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run(f'内部案号：{content.get("case_number", "")}')
    set_run_font(run, name=SONGTI, size=12)

    # ─── 封面信息表 ───
    table = doc.add_table(rows=4, cols=4)
    table.style = 'Table Grid'
    cells = [
        ('发明名称', content.get('title', ''), '', ''),
        ('撰写人', content.get('writer_name', ''), 'E-mail', content.get('writer_email', '')),
        ('撰写人电话', content.get('writer_phone', ''), '', ''),
        ('专利工程师', content.get('patent_engineer_name', ''),
         'E-mail', content.get('patent_engineer_email', '')),
    ]
    for i, (k1, v1, k2, v2) in enumerate(cells):
        row = table.rows[i]
        row.cells[0].text = ''
        row.cells[2].text = ''
        # 写入并设置字体
        for cell, text, bold in [
            (row.cells[0], k1, True),
            (row.cells[1], v1, False),
            (row.cells[2], k2, True),
            (row.cells[3], v2, False),
        ]:
            cell.paragraphs[0].text = ''
            run = cell.paragraphs[0].add_run(str(text))
            set_run_font(run, name=SONGTI, size=11, bold=bold)
            if bold:
                set_cell_bg(cell, 'F2F2F2')
        # 第1行 (发明名称)、第3行 (撰写人电话) 合并 v1 跨3列
        if i == 0:
            row.cells[1].merge(row.cells[3])
        if i == 2:
            row.cells[1].merge(row.cells[3])

    doc.add_paragraph()

    # ─── 0. 可专利性自检 ───
    add_h1(doc, '可专利性自检')
    add_question(doc, '1、本专利技术方案如果被友商在产品上使用，能否验证到该专利方案被实施？')
    verify = content.get('easy_to_verify', '')
    if verify == '是' or verify == '容易验证':
        add_answer(doc, '☑ 容易验证   ☐ 不容易验证')
        add_question(doc, '如果可以验证，有哪些措施可以进行检测？')
        add_answer(doc, content.get('verify_methods', ''))
    else:
        add_answer(doc, '☐ 容易验证   ☑ 不容易验证')
        add_question(doc, '请补充取证难点：')
        add_answer(doc, content.get('verify_difficulties', ''))

    # 缩略语表
    if content.get('abbreviations'):
        add_question(doc, '采用的中英文缩略语对照：')
        abbr_table = doc.add_table(rows=1 + len(content['abbreviations']), cols=2)
        abbr_table.style = 'Table Grid'
        hdr = abbr_table.rows[0]
        for i, h in enumerate(['中文/缩写', '英文全称/解释']):
            hdr.cells[i].text = ''
            run = hdr.cells[i].paragraphs[0].add_run(h)
            set_run_font(run, name=HEITI, size=11, bold=True)
            set_cell_bg(hdr.cells[i], 'F2F2F2')
        for i, ab in enumerate(content['abbreviations'], 1):
            row = abbr_table.rows[i]
            row.cells[0].text = ''
            row.cells[1].text = ''
            r0 = row.cells[0].paragraphs[0].add_run(ab.get('zh', ''))
            r1 = row.cells[1].paragraphs[0].add_run(ab.get('en', ''))
            set_run_font(r0, name=SONGTI, size=11)
            set_run_font(r1, name=SONGTI, size=11)
        doc.add_paragraph()

    # ─── 1. 背景技术内容 ───
    add_h1(doc, '一、背景技术内容')

    # 1.1 技术领域
    add_h2(doc, '1.1  技术领域')
    add_question(doc, '1、本技术方案所属的技术领域是哪个？是否还可以扩展到其他技术领域？')
    add_answer(doc, content.get('tech_field_description', ''))
    add_question(doc, '2、请对该技术领域的发展状况进行简要介绍：')
    add_answer(doc, content.get('tech_field_industry_status', ''))

    # 1.2 现有技术方案情况
    add_h2(doc, '1.2  现有技术方案情况')
    add_question(doc, '1、是否存在与本技术方案接近或相似的现有技术？')
    add_answer(doc, '存在' if content.get('prior_art_exists') in ('是', True, 'yes') else '不存在')
    add_question(doc, '2、相似的现有技术方案具体描述：')
    prior = content.get('prior_art_solutions', [])
    if prior:
        for i, sol in enumerate(prior, 1):
            add_answer(doc, f'方案{i}：{sol.get("name", "")}')
            add_answer(doc, sol.get('description', ''))
            if sol.get('drawbacks'):
                add_answer(doc, f'存在的缺陷：{sol["drawbacks"]}')
    add_question(doc, '3、本技术方案解决了上述现有技术的哪些缺点或不足？')
    add_answer(doc, content.get('prior_art_solved_drawbacks', ''))
    add_question(doc, '4、竞争对手对应产品的品牌、型号及预计公开时间：')
    add_answer(doc, content.get('competitor_info', '无'))
    add_question(doc, '5、相关现有技术的公开文献出处与链接：')
    refs = content.get('prior_art_references', [])
    if refs:
        add_numbered(doc, refs)
    else:
        add_answer(doc, '无')

    # 1.3 在先专利
    add_h2(doc, '1.3  在先专利情况')
    add_question(doc, '在提出本技术方案之前，是否申请过与本技术方案相关的在先专利？')
    add_answer(doc, content.get('earlier_patents', '无'))

    # ─── 2. 本发明技术方案的详细内容 ───
    add_h1(doc, '二、本发明技术方案的详细内容')

    # 2.1 应用场景
    add_h2(doc, '2.1  应用场景')
    add_question(doc, '本技术方案应用在怎样的实际场景下？请结合场景图进行描述。')
    add_answer(doc, content.get('scenario_description', ''))
    if content.get('scenario_diagram_mermaid'):
        render_and_insert_diagram(
            doc, content['scenario_diagram_mermaid'],
            '图1  本发明技术方案应用场景示意图',
            output_dir, f'{slug_base}_fig1_scenario'
        )

    # 2.2 技术问题
    add_h2(doc, '2.2  本发明解决的技术问题')
    add_question(doc, '本技术方案要解决的技术问题（与1.2中现有技术的缺点对应）：')
    problems = content.get('tech_problems') or content.get('problems') or []
    if problems:
        add_numbered(doc, problems)
    else:
        add_answer(doc, '（待填写）')

    # 2.3 完整内容（方法&流程类）
    add_h2(doc, '2.3  本发明技术方案的完整内容')
    add_answer(doc, '本发明属于方法&流程类技术方案，按模板"第一部分"要求填写如下：')

    # a. 步骤详细描述
    add_question(doc, 'a. 各步骤按执行逻辑顺序的详细描述：')
    add_answer(doc, content.get('method_steps_detail') or content.get('solution', ''))

    # 主流程图
    main_flow = content.get('method_flowchart_mermaid') or content.get('flowchart_mermaid', '')
    if main_flow:
        render_and_insert_diagram(
            doc, main_flow,
            '图2  本发明技术方案总体流程图',
            output_dir, f'{slug_base}_fig2_flowchart'
        )

    # 额外图
    for idx, dg in enumerate(content.get('extra_diagrams', []), start=3):
        if dg.get('mermaid'):
            cap = dg.get('caption', f'图{idx}  补充示意图')
            render_and_insert_diagram(
                doc, dg['mermaid'], cap, output_dir, f'{slug_base}_fig{idx}'
            )

    # c. 关键步骤
    add_question(doc, 'c. 关键步骤（解决技术问题必不可少的、与现有技术不同的步骤）：')
    add_answer(doc, content.get('method_key_steps', ''))

    # d. 替代方案
    if content.get('method_alternatives'):
        add_question(doc, 'd. 多套可解决该技术问题的方法流程及最优方案：')
        add_answer(doc, content['method_alternatives'])

    # e. 多设备交互
    if content.get('method_multi_device'):
        add_question(doc, 'e. 多设备交互流程描述：')
        add_answer(doc, content['method_multi_device'])

    # f. 公式
    if content.get('method_formulas'):
        add_question(doc, 'f. 涉及的公式及参数含义：')
        add_answer(doc, content['method_formulas'])

    # g. 术语注释
    if content.get('method_terminology_notes'):
        add_question(doc, 'g. 术语前后一致性与自创概念的解释：')
        add_answer(doc, content['method_terminology_notes'])

    # 2.4 有益效果
    add_h2(doc, '2.4  本发明技术方案带来的有益效果')
    add_question(doc, '本技术方案与现有技术相比的有益效果（逐条列举）：')
    effects = content.get('effects', [])
    if effects:
        add_numbered(doc, effects)

    # ─── 附：权利要求建议 ───
    if content.get('claims'):
        add_h1(doc, '附一、权利要求建议（提交专利工程师参考）')
        add_hint(doc, '提示：以下权利要求为发明人初拟版本，最终以专利工程师改写后的版本为准。两段式格式：前序部分 + "其特征在于" + 特征部分。')
        for i, claim in enumerate(content['claims'], 1):
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(8)
            p.paragraph_format.first_line_indent = Cm(0)
            r_num = p.add_run(f'权利要求 {i}. ')
            set_run_font(r_num, name=HEITI, size=12, bold=True)
            r_body = p.add_run(claim)
            set_run_font(r_body, name=SONGTI, size=12)

    # ─── 附：摘要 ───
    if content.get('abstract'):
        add_h1(doc, '附二、摘要')
        add_answer(doc, content['abstract'])

    # ─── 附：参考文献 ───
    if content.get('references'):
        add_h1(doc, '附三、参考文献')
        add_numbered(doc, content['references'])

    # ─── 附：15分钟校稿清单 ───
    add_h1(doc, '附四、提交前自查清单')
    default_checklist = [
        '流程图中参数名称是否前后一致？',
        '控制/算法类：关键参数阈值和范围是否都写了？',
        '涉及公式：每个参数的含义是否都解释了？',
        '现有技术的缺陷与本方案的效果是否一一对应？',
        '背景技术中是否有本方案内容混入？',
        '非中文技术名词是否有中文注释（Transformer、Attention 等）？',
        '独立权利要求是否为最宽保护范围且能与现有技术区分？',
        '提案系统的必填字段（提案名称/关键词/核心创新点/发明人比例等）是否填写完整？',
    ]
    checklist = content.get('checklist', default_checklist)
    for item in checklist:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run('☐  ' + str(item))
        set_run_font(run, name=SONGTI, size=12)

    # 保存
    doc.save(output_path)
    print(f'✅ 已生成：{output_path}')
    return output_path


def main():
    parser = argparse.ArgumentParser(description='按"中国发明专利技术交底书"模板格式生成 .docx')
    parser.add_argument('--output', required=True, help='输出文件路径')
    parser.add_argument('--content', required=True, help='内容 JSON 文件路径')
    args = parser.parse_args()

    content_path = os.path.expanduser(args.content)
    with open(content_path, 'r', encoding='utf-8') as f:
        content = json.load(f)

    generate_docx(content, args.output)


if __name__ == '__main__':
    main()
