#!/usr/bin/env python3
"""
产品市场分析报告生成器
生成 Word (.docx)、PDF 和 PPT (.pptx) 三种格式的报告

用法：
    python generate_report.py --title "AI写作工具" --content report_content.md --output ./output

依赖：
    pip install python-docx reportlab python-pptx markdown
"""

import argparse
import os
import sys
from datetime import datetime
from pathlib import Path


def check_dependencies():
    """检查必要依赖是否安装"""
    missing = []
    try:
        import docx
    except ImportError:
        missing.append("python-docx")
    try:
        import pptx
    except ImportError:
        missing.append("python-pptx")
    try:
        import reportlab
    except ImportError:
        missing.append("reportlab")

    if missing:
        print(f"[ERROR] 缺少依赖，请先安装：pip install {' '.join(missing)}")
        return False
    return True


def generate_docx(title: str, content: str, output_path: str) -> str:
    """生成 Word 文档"""
    from docx import Document
    from docx.shared import Inches, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = Document()

    # 设置页面边距
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1.2)
    section.right_margin = Inches(1.2)

    # 封面
    doc.add_heading(f'{title}\n市场分析报告', 0)
    p = doc.add_paragraph('产品立项评估')
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph(datetime.now().strftime('%Y年%m月'))
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_page_break()

    # 解析 Markdown 内容并写入
    lines = content.split('\n')
    for line in lines:
        line = line.rstrip()
        if line.startswith('# '):
            doc.add_heading(line[2:], level=1)
        elif line.startswith('## '):
            doc.add_heading(line[3:], level=2)
        elif line.startswith('### '):
            doc.add_heading(line[4:], level=3)
        elif line.startswith('#### '):
            doc.add_heading(line[5:], level=4)
        elif line.startswith('- ') or line.startswith('* '):
            doc.add_paragraph(line[2:], style='List Bullet')
        elif line.startswith('> '):
            p = doc.add_paragraph(line[2:])
            p.style = 'Quote'
        elif line.strip() == '---':
            doc.add_paragraph('─' * 50)
        elif line.strip():
            doc.add_paragraph(line)

    doc.save(output_path)
    print(f"[OK] Word 文档已生成：{output_path}")
    return output_path


def generate_pdf_from_docx(docx_path: str, pdf_path: str) -> str:
    """将 Word 文档转换为 PDF（需要 LibreOffice 或使用 reportlab 直接生成）"""
    # 方法1：尝试使用 LibreOffice 转换
    import subprocess
    output_dir = str(Path(pdf_path).parent)
    result = subprocess.run(
        ['soffice', '--headless', '--convert-to', 'pdf', '--outdir', output_dir, docx_path],
        capture_output=True, text=True
    )
    if result.returncode == 0:
        # LibreOffice 生成的文件名与 docx 同名
        generated = Path(docx_path).with_suffix('.pdf')
        if generated != Path(pdf_path):
            generated.rename(pdf_path)
        print(f"[OK] PDF 已生成（LibreOffice）：{pdf_path}")
        return pdf_path

    # 方法2：使用 reportlab 直接生成简版 PDF
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import cm
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak
        from reportlab.lib.enums import TA_CENTER, TA_LEFT
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont

        # 尝试注册中文字体
        font_paths = [
            'C:/Windows/Fonts/msyh.ttc',   # 微软雅黑
            'C:/Windows/Fonts/simsun.ttc',  # 宋体
            '/System/Library/Fonts/PingFang.ttc',  # macOS
            '/usr/share/fonts/truetype/wqy/wqy-microhei.ttc',  # Linux
        ]
        font_registered = False
        for fp in font_paths:
            if os.path.exists(fp):
                try:
                    pdfmetrics.registerFont(TTFont('ChineseFont', fp))
                    font_registered = True
                    break
                except Exception:
                    continue

        font_name = 'ChineseFont' if font_registered else 'Helvetica'

        doc = SimpleDocTemplate(pdf_path, pagesize=A4,
                                leftMargin=2*cm, rightMargin=2*cm,
                                topMargin=2*cm, bottomMargin=2*cm)
        styles = getSampleStyleSheet()
        title_style = ParagraphStyle('Title', fontName=font_name, fontSize=20,
                                     alignment=TA_CENTER, spaceAfter=20)
        h1_style = ParagraphStyle('H1', fontName=font_name, fontSize=16,
                                  spaceBefore=15, spaceAfter=8)
        h2_style = ParagraphStyle('H2', fontName=font_name, fontSize=13,
                                  spaceBefore=10, spaceAfter=6)
        body_style = ParagraphStyle('Body', fontName=font_name, fontSize=10,
                                    leading=16, spaceAfter=6)

        story = []
        # 读取 docx 内容（简化处理）
        from docx import Document as DocxDoc
        d = DocxDoc(docx_path)
        for para in d.paragraphs:
            text = para.text.strip()
            if not text:
                story.append(Spacer(1, 6))
                continue
            style_name = para.style.name
            if 'Heading 1' in style_name:
                story.append(Paragraph(text, h1_style))
            elif 'Heading 2' in style_name:
                story.append(Paragraph(text, h2_style))
            else:
                story.append(Paragraph(text, body_style))

        doc.build(story)
        print(f"[OK] PDF 已生成（reportlab）：{pdf_path}")
        return pdf_path

    except Exception as e:
        print(f"[WARN] PDF 生成失败：{e}")
        print(f"[INFO] 请手动将 {docx_path} 转换为 PDF，或安装 LibreOffice")
        return None


def generate_pptx(title: str, content: str, output_path: str) -> str:
    """生成 PPT 演示文稿（精简版）"""
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    # 颜色主题
    DARK_BLUE = RGBColor(0x1A, 0x37, 0x6C)
    ACCENT_BLUE = RGBColor(0x2E, 0x75, 0xB6)
    LIGHT_GRAY = RGBColor(0xF2, 0xF2, 0xF2)
    WHITE = RGBColor(0xFF, 0xFF, 0xFF)
    TEXT_DARK = RGBColor(0x26, 0x26, 0x26)

    def add_slide(layout_idx=6):
        layout = prs.slide_layouts[layout_idx]
        return prs.slides.add_slide(layout)

    def set_bg_color(slide, color):
        from pptx.oxml.ns import qn
        from lxml import etree
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = color

    def add_text_box(slide, text, left, top, width, height,
                     font_size=18, bold=False, color=None, align=PP_ALIGN.LEFT):
        txBox = slide.shapes.add_textbox(
            Inches(left), Inches(top), Inches(width), Inches(height))
        tf = txBox.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size = Pt(font_size)
        run.font.bold = bold
        if color:
            run.font.color.rgb = color
        return txBox

    # 解析内容，提取各章节
    sections = {}
    current_section = None
    current_content = []

    for line in content.split('\n'):
        line = line.rstrip()
        if line.startswith('# ') and not line.startswith('## '):
            if current_section:
                sections[current_section] = '\n'.join(current_content)
            current_section = line[2:]
            current_content = []
        elif current_section:
            current_content.append(line)

    if current_section:
        sections[current_section] = '\n'.join(current_content)

    # 幻灯片1：封面
    slide = add_slide()
    set_bg_color(slide, DARK_BLUE)
    add_text_box(slide, title, 1, 1.5, 11, 1.5,
                 font_size=40, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, '市场分析报告 · 产品立项评估', 1, 3.2, 11, 0.8,
                 font_size=22, color=RGBColor(0xBD, 0xD7, 0xEE), align=PP_ALIGN.CENTER)
    add_text_box(slide, datetime.now().strftime('%Y年%m月'), 1, 6.2, 11, 0.6,
                 font_size=14, color=RGBColor(0x9D, 0xC3, 0xE6), align=PP_ALIGN.CENTER)

    # 幻灯片2：目录
    slide = add_slide()
    set_bg_color(slide, WHITE)
    add_text_box(slide, '目录', 0.5, 0.3, 12, 0.8,
                 font_size=28, bold=True, color=DARK_BLUE)

    toc_items = [
        '01  市场概况与规模',
        '02  竞争格局分析',
        '03  用户分析',
        '04  SWOT 分析',
        '05  商业模式',
        '06  政策与趋势',
        '07  立项建议',
    ]
    for i, item in enumerate(toc_items):
        add_text_box(slide, item, 1.5, 1.3 + i * 0.75, 10, 0.6,
                     font_size=16, color=TEXT_DARK)

    # 为每个主要章节生成幻灯片
    for section_title, section_content in sections.items():
        # 章节标题页
        slide = add_slide()
        set_bg_color(slide, ACCENT_BLUE)
        add_text_box(slide, section_title, 1, 2.5, 11, 1.5,
                     font_size=32, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

        # 内容页（提取要点）
        slide = add_slide()
        set_bg_color(slide, WHITE)
        add_text_box(slide, section_title, 0.5, 0.2, 12, 0.7,
                     font_size=24, bold=True, color=DARK_BLUE)

        # 提取要点
        bullet_points = []
        for line in section_content.split('\n'):
            line = line.strip()
            if line.startswith('- ') or line.startswith('* '):
                bullet_points.append('• ' + line[2:])
            elif line.startswith('**') and line.endswith('**'):
                bullet_points.append(line.strip('*'))
            elif line and not line.startswith('#') and not line.startswith('|'):
                if len(line) > 10:
                    bullet_points.append(line[:100])

        content_text = '\n'.join(bullet_points[:8])  # 最多8个要点
        if content_text:
            add_text_box(slide, content_text, 0.8, 1.2, 11.5, 5.5,
                         font_size=14, color=TEXT_DARK)

    # 最后一页：立项建议总结
    slide = add_slide()
    set_bg_color(slide, DARK_BLUE)
    add_text_box(slide, '立项建议', 1, 1, 11, 1,
                 font_size=32, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_text_box(slide, '详见完整报告', 1, 5.5, 11, 0.8,
                 font_size=16, color=RGBColor(0x9D, 0xC3, 0xE6), align=PP_ALIGN.CENTER)

    prs.save(output_path)
    print(f"[OK] PPT 已生成：{output_path}")
    return output_path


def main():
    parser = argparse.ArgumentParser(description='生成市场分析报告（Word + PDF + PPT）')
    parser.add_argument('--title', required=True, help='产品/市场名称')
    parser.add_argument('--content', required=True, help='报告内容文件路径（Markdown格式）')
    parser.add_argument('--output', default='.', help='输出目录（默认当前目录）')
    args = parser.parse_args()

    if not check_dependencies():
        sys.exit(1)

    # 读取内容
    content_path = Path(args.content)
    if not content_path.exists():
        print(f"[ERROR] 内容文件不存在：{args.content}")
        sys.exit(1)

    content = content_path.read_text(encoding='utf-8')

    # 准备输出目录
    output_dir = Path(args.output)
    output_dir.mkdir(parents=True, exist_ok=True)

    date_str = datetime.now().strftime('%Y%m%d')
    safe_title = args.title.replace('/', '_').replace('\\', '_').replace(' ', '_')
    base_name = f"{safe_title}_市场分析报告_{date_str}"

    docx_path = str(output_dir / f"{base_name}.docx")
    pdf_path = str(output_dir / f"{base_name}.pdf")
    pptx_path = str(output_dir / f"{base_name}.pptx")

    print(f"\n开始生成《{args.title}》市场分析报告...\n")

    # 生成 Word
    generate_docx(args.title, content, docx_path)

    # 生成 PDF
    generate_pdf_from_docx(docx_path, pdf_path)

    # 生成 PPT
    generate_pptx(args.title, content, pptx_path)

    print(f"\n✅ 报告生成完成！")
    print(f"   📄 Word: {docx_path}")
    print(f"   📋 PDF:  {pdf_path}")
    print(f"   📊 PPT:  {pptx_path}")


if __name__ == '__main__':
    main()
