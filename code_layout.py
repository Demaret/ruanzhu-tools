"""
code_layout.py — 软著源代码整理工具
自动提取前30页 + 后30页，生成60页带页码PDF

符合版权局2026年3月15日起新规要求：
- 去除空行后取前1500行 + 后1500行（共3000行）
- 60页 × 50行，含页眉（软件名称 + 页码）

用法:
    python code_layout.py <代码文件> [--name 软件名称]

示例:
    python code_layout.py myapp.txt --name "企业管理系统"
    python code_layout.py source.docx --name "在线教育平台"

支持格式: .txt  .docx
输出: <软件名称>_源代码_60页.pdf

依赖: pip install reportlab python-docx
"""

import argparse
import io
import os
import re
import sys


LINES_PER_PAGE = 50
FRONT_LINES    = 1500
BACK_LINES     = 1500
TOTAL_LINES    = FRONT_LINES + BACK_LINES   # 3000
TOTAL_PAGES    = 60


# ── 文件解析 ─────────────────────────────────────────────────────────────────

def _extract_lines(path: str) -> list[str]:
    ext = path.rsplit('.', 1)[-1].lower()

    if ext == 'txt':
        raw = open(path, 'rb').read()
        for enc in ('utf-8', 'gbk', 'gb2312', 'utf-16'):
            try:
                content = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            content = raw.decode('utf-8', errors='replace')
        lines = content.splitlines()

    elif ext == 'docx':
        try:
            from docx import Document
        except ImportError:
            sys.exit("缺少依赖: pip install python-docx")
        doc = Document(path)
        lines = [p.text for p in doc.paragraphs]
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    lines += [p.text for p in cell.paragraphs]

    else:
        sys.exit(f"不支持的格式「.{ext}」，请上传 .txt 或 .docx")

    return [line for line in lines if line.strip()]


# ── PDF 生成 ──────────────────────────────────────────────────────────────────

def _find_cjk_font() -> str | None:
    candidates = [
        '/usr/share/fonts/truetype/wqy/wqy-microhei.ttc',
        '/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc',
        '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
        '/usr/share/fonts/opentype/noto/NotoSansSC-Regular.otf',
        '/usr/share/fonts/truetype/arphic/uming.ttc',
        # macOS
        '/System/Library/Fonts/PingFang.ttc',
        '/Library/Fonts/Arial Unicode.ttf',
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return None


def _generate_pdf(pages: list[tuple[int, list[str]]], software_name: str) -> io.BytesIO:
    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.units import mm
        from reportlab.pdfgen import canvas
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
    except ImportError:
        sys.exit("缺少依赖: pip install reportlab")

    PAGE_W, PAGE_H = A4
    ML, MR, MT, MB = 18*mm, 18*mm, 20*mm, 16*mm

    font_body   = 'Courier'
    font_header = 'Helvetica'

    cjk_path = _find_cjk_font()
    if cjk_path:
        try:
            pdfmetrics.registerFont(TTFont('CJK', cjk_path))
            font_header = 'CJK'
        except Exception:
            pass

    FONT_CODE_SIZE   = 6.5
    FONT_HEADER_SIZE = 8
    LINE_H           = 9

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)

    for page_num, page_lines in pages:
        c.setFont(font_header, FONT_HEADER_SIZE)
        c.drawString(ML, PAGE_H - MT + 6*mm, f"{software_name}  源代码文件")
        c.drawRightString(PAGE_W - MR, PAGE_H - MT + 6*mm,
                          f"第 {page_num} 页 / 共 {TOTAL_PAGES} 页")
        c.setLineWidth(0.5)
        c.line(ML, PAGE_H - MT + 4*mm, PAGE_W - MR, PAGE_H - MT + 4*mm)

        c.setFont(font_body, FONT_CODE_SIZE)
        y = PAGE_H - MT

        for i, line in enumerate(page_lines):
            global_ln = (page_num - 1) * LINES_PER_PAGE + i + 1
            content   = line.rstrip()
            if len(content) > 115:
                content = content[:114] + '…'
            full_text = f"{global_ln:4d}  {content}"

            has_cjk = any('\u4e00' <= ch <= '\u9fff' for ch in full_text)
            c.setFont('CJK' if (has_cjk and cjk_path) else font_body, FONT_CODE_SIZE)
            c.drawString(ML, y, full_text)
            y -= LINE_H

        c.setLineWidth(0.3)
        c.line(ML, MB - 2*mm, PAGE_W - MR, MB - 2*mm)
        c.setFont(font_header, 7)
        c.drawCentredString(PAGE_W / 2, MB - 6*mm, f"— {page_num} —")
        section_label = "前30页（第1~1500行）" if page_num <= 30 else "后30页（第1501~3000行）"
        c.setFont(font_header, 6)
        c.drawString(ML, MB - 6*mm, section_label)

        c.showPage()

    c.save()
    buf.seek(0)
    return buf


# ── 入口 ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description='软著源代码整理 — 生成60页PDF（符合版权局2026年新规）'
    )
    parser.add_argument('file', help='源代码文件路径（.txt 或 .docx）')
    parser.add_argument('--name', default='', help='软件名称（用于PDF页眉，可选）')
    parser.add_argument('--out',  default='', help='输出PDF路径（可选，默认当前目录）')
    args = parser.parse_args()

    if not os.path.isfile(args.file):
        sys.exit(f"文件不存在: {args.file}")

    software_name = args.name.strip() or os.path.splitext(os.path.basename(args.file))[0]

    print(f"正在解析文件: {args.file}")
    lines = _extract_lines(args.file)
    total = len(lines)
    print(f"有效代码行数（去除空行）: {total}")

    if total < TOTAL_LINES:
        sys.exit(
            f"\n❌ 行数不足（当前 {total} 行，需要至少 {TOTAL_LINES} 行）\n"
            f"   还需补充约 {TOTAL_LINES - total} 行代码后重新运行。\n\n"
            f"   提示：成权软著 (copyauth.com) 可为您AI生成符合要求的完整源代码 →"
        )

    front = lines[:FRONT_LINES]
    back  = lines[-BACK_LINES:]
    page_data = []
    for p in range(30):
        page_data.append((p + 1,  front[p * LINES_PER_PAGE:(p+1) * LINES_PER_PAGE]))
    for p in range(30):
        page_data.append((p + 31, back[p  * LINES_PER_PAGE:(p+1) * LINES_PER_PAGE]))

    print("正在生成PDF…")
    pdf_buf = _generate_pdf(page_data, software_name)

    safe_name = re.sub(r'[^\w\u4e00-\u9fff\-]', '_', software_name)[:30]
    out_name  = args.out or f"{safe_name}_源代码_60页.pdf"
    with open(out_name, 'wb') as f:
        f.write(pdf_buf.read())

    print(f"\n✅ 已生成: {out_name}")
    print(f"   共 {TOTAL_PAGES} 页，前30页（行1-1500）+ 后30页（行1501-3000）\n")
    print("━" * 60)
    print("需要 AI 全自动生成全套软著材料（源代码+说明书+申请表）？")
    print("→ 成权软著 copyauth.com  |  30分钟出件，通过率92%")
    print("━" * 60)


if __name__ == '__main__':
    main()
