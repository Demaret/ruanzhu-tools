"""
doc_template.py — 软著说明书模板生成工具
一键生成版权局过审《软件说明书》DOCX（符合2026年3月15日新规）

用法:
    python doc_template.py --name 软件名称 [--owner 著作权人] [--ver 版本号]

示例:
    python doc_template.py --name "企业客户关系管理系统"
    python doc_template.py --name "在线教育平台" --owner "某某科技有限公司" --ver V2.0

输出: <软件名称>_软件说明书模板.docx

依赖: pip install python-docx
"""

import argparse
import io
import os
import re
import sys
from datetime import date


# ── 工具函数 ──────────────────────────────────────────────────────────────────

def _p(doc, text, style=None, bold=False, size=None,
       space_before=None, space_after=None, alignment=None):
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    para = doc.add_paragraph(style=style)
    run  = para.add_run(text)
    if bold:  run.bold = True
    if size:  run.font.size = Pt(size)
    if space_before is not None:
        para.paragraph_format.space_before = Pt(space_before)
    if space_after is not None:
        para.paragraph_format.space_after = Pt(space_after)
    if alignment == 'center':
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif alignment == 'right':
        para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    return para


def _heading(doc, text, level):
    from docx.shared import RGBColor
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)
    return h


def _table_2col(doc, rows_data, col_widths=(2.5, 10)):
    import lxml.etree as etree
    from docx.oxml.ns import qn
    table = doc.add_table(rows=len(rows_data), cols=2)
    table.style = 'Table Grid'
    for i, (label, value) in enumerate(rows_data):
        row = table.rows[i]
        row.cells[0].text = label
        row.cells[1].text = value
        for j, w in enumerate(col_widths):
            row.cells[j].width = int(w * 914400)
        tc   = row.cells[0]._tc
        tcPr = tc.get_or_add_tcPr()
        shd  = etree.SubElement(tcPr, qn('w:shd'))
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:color'), 'auto')
        shd.set(qn('w:fill'), 'F2F4F6')
    return table


# ── 文档生成 ──────────────────────────────────────────────────────────────────

def generate_doc_template(software_name: str, version: str, copyright_owner: str) -> io.BytesIO:
    try:
        from docx import Document
        from docx.shared import Pt, Inches
        from docx.oxml.ns import qn
    except ImportError:
        sys.exit("缺少依赖: pip install python-docx")

    doc = Document()

    section = doc.sections[0]
    section.page_height   = Inches(11.69)
    section.page_width    = Inches(8.27)
    section.left_margin   = Inches(1.1)
    section.right_margin  = Inches(1.1)
    section.top_margin    = Inches(1.0)
    section.bottom_margin = Inches(1.0)

    style = doc.styles['Normal']
    style.font.name = '宋体'
    style.font.size = Pt(11)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    today = date.today().strftime('%Y年%m月%d日')
    year  = date.today().year

    # ── 封面 ──
    for _ in range(4): doc.add_paragraph()
    _p(doc, software_name,       bold=True, size=24, alignment='center', space_after=6)
    _p(doc, f"版本号：{version}", size=14,   alignment='center', space_after=4)
    _p(doc, '软件说明书',         bold=True, size=20, alignment='center', space_after=6)
    for _ in range(6): doc.add_paragraph()
    _p(doc, f"著作权人：{copyright_owner}",          size=12, alignment='center', space_after=3)
    _p(doc, f"文档版本：{version}",                  size=12, alignment='center', space_after=3)
    _p(doc, f"编制日期：{today}",                    size=12, alignment='center', space_after=3)
    _p(doc, f"版权所有 © {year}  {copyright_owner}  保留所有权利",
       size=10, alignment='center', space_after=0)
    doc.add_page_break()

    # ── 版本历史 ──
    _heading(doc, '版本修订记录', 1)
    _table_2col(doc, [
        ('版本',  '修订内容'),
        (version, f'初始版本，完成{software_name}核心功能开发及文档编写'),
    ], col_widths=(1.5, 9.5))
    doc.add_paragraph()
    doc.add_page_break()

    # ── 第一章 引言 ──
    _heading(doc, '第一章  引言', 1)
    _heading(doc, '1.1 编写目的', 2)
    _p(doc, f'本文档是{software_name}（以下简称"本软件"）的软件说明书，'
            f'用于向版权局提交软件著作权登记申请。'
            f'本说明书详细描述了软件的功能设计、操作方法、运行环境及技术实现，'
            f'供版权审核人员、使用者及维护人员参考。', space_after=6)

    _heading(doc, '1.2 背景', 2)
    _table_2col(doc, [
        ('软件名称', software_name),
        ('版本号',   version),
        ('著作权人', copyright_owner),
        ('开发语言', '【请填写：如 Python / Java / JavaScript 等】'),
        ('软件类型', '【请填写：如 Web应用 / 桌面软件 / 移动App / 小程序 等】'),
        ('适用范围', '【请填写：如 企业内部管理 / 面向公众服务 等】'),
    ])
    doc.add_paragraph()

    _heading(doc, '1.3 定义与缩略语', 2)
    _p(doc, '表 1-1  术语定义', space_after=3)
    _table_2col(doc, [
        ('术语/缩略语', '说明'),
        ('【术语1】',   '【含义说明】'),
        ('【术语2】',   '【含义说明】'),
        ('API',         'Application Programming Interface，应用程序编程接口'),
        ('DB',          'Database，数据库'),
    ])
    doc.add_paragraph()
    doc.add_page_break()

    # ── 第二章 软件概述 ──
    _heading(doc, '第二章  软件概述', 1)
    _heading(doc, '2.1 软件功能总览', 2)
    _p(doc, f"{software_name}是一款【请填写：面向XX用户群体、解决XX核心问题】的软件系统。"
            f"软件主要提供以下核心功能模块：", space_after=4)
    for item in [
        '【功能模块1】：【一句话描述该模块的主要作用】',
        '【功能模块2】：【一句话描述该模块的主要作用】',
        '【功能模块3】：【一句话描述该模块的主要作用】',
        '【功能模块4（如有）】：【一句话描述该模块的主要作用】',
    ]:
        doc.add_paragraph(style='List Bullet').add_run(item)
    doc.add_paragraph()

    _heading(doc, '2.2 系统架构', 2)
    _p(doc, f"本软件采用【请填写：如 B/S / C/S / 单机 等】架构，整体分为以下层次：", space_after=4)
    _table_2col(doc, [
        ('层次',       '说明'),
        ('表示层',     '【负责用户界面展示与交互，使用的技术框架】'),
        ('业务逻辑层', '【核心业务处理，使用的技术框架】'),
        ('数据访问层', '【数据持久化，使用的数据库及ORM框架】'),
        ('基础设施',   '【服务器、操作系统、云服务等】'),
    ])
    doc.add_paragraph()
    _p(doc, '【可在此处粘贴或绘制系统架构图】', alignment='center', space_after=6)

    _heading(doc, '2.3 主要技术特点', 2)
    _p(doc, f"{software_name}在技术实现上具有以下主要特点：", space_after=4)
    for item in [
        '【技术特点1，如：采用微服务架构，各功能模块解耦，支持横向扩展】',
        '【技术特点2，如：前后端分离设计，接口遵循RESTful规范】',
        '【技术特点3，如：采用缓存机制，显著提升高并发场景下的响应性能】',
    ]:
        doc.add_paragraph(style='List Bullet').add_run(item)
    doc.add_paragraph()
    doc.add_page_break()

    # ── 第三章 功能说明 ──
    _heading(doc, '第三章  功能说明', 1)
    _p(doc, f"本章对{software_name}的各功能模块进行详细说明。", space_after=6)
    for mod_idx in range(1, 5):
        _heading(doc, f'3.{mod_idx} 【功能模块{mod_idx}名称】', 2)
        _p(doc, f'3.{mod_idx}.1 功能概述', bold=True, space_after=2)
        _p(doc, '【描述该模块的功能定位与用途，2~4句话】', space_after=4)
        _p(doc, f'3.{mod_idx}.2 处理流程', bold=True, space_after=2)
        for step in ['步骤1：用户【操作描述】', '步骤2：系统【处理描述】', '步骤3：系统返回【结果描述】']:
            doc.add_paragraph(style='List Number').add_run(step)
        doc.add_paragraph()
        _p(doc, f'3.{mod_idx}.3 输入与输出', bold=True, space_after=2)
        _table_2col(doc, [
            ('输入', '【描述输入参数、表单字段或触发条件】'),
            ('处理', '【核心逻辑描述】'),
            ('输出', '【描述返回结果或界面变化】'),
        ])
        doc.add_paragraph()
    doc.add_page_break()

    # ── 第四章 用户界面 ──
    _heading(doc, '第四章  用户界面说明', 1)
    _p(doc, f"{software_name}的用户界面遵循简洁、易用的设计原则。", space_after=6)
    for i, (name, desc) in enumerate([
        ('登录 / 注册界面',  '用户通过邮箱/手机号注册并登录系统，支持【密码登录/验证码登录等】'),
        ('主界面 / 首页',    '展示软件核心功能入口及数据概览，包含【导航栏、功能卡片、数据统计】等区域'),
        ('【核心功能界面1】', '【描述该界面的布局、主要元素及交互逻辑】'),
        ('【核心功能界面2】', '【描述该界面的布局、主要元素及交互逻辑】'),
        ('个人中心',         '用户查看和修改个人信息、账户设置及操作记录'),
    ], 1):
        _heading(doc, f'4.{i} {name}', 2)
        _p(doc, desc, space_after=4)
        _p(doc, '【在此处粘贴该界面截图，分辨率建议不低于1280×800】',
           alignment='center', space_after=6)
    doc.add_page_break()

    # ── 第五章 运行环境 ──
    _heading(doc, '第五章  运行环境', 1)
    _heading(doc, '5.1 硬件环境', 2)
    _table_2col(doc, [
        ('配置项',   '最低要求'),
        ('处理器',   '【如：Intel Core i3 或同等性能 ARM 处理器】'),
        ('内存',     '【如：4GB RAM，推荐 8GB 以上】'),
        ('存储空间', '【如：安装包 500MB，运行时数据另计】'),
        ('网络',     '【如：稳定的互联网连接，带宽不低于 10Mbps】'),
    ])
    doc.add_paragraph()
    _heading(doc, '5.2 软件环境', 2)
    _table_2col(doc, [
        ('环境类型', '说明'),
        ('操作系统', '【如：Windows 10+ / macOS 12+ / Linux Ubuntu 20.04+】'),
        ('浏览器',   '【如：Chrome 90+ / Edge 90+（如为Web应用）】'),
        ('运行时',   '【如：Node.js 18+ / Python 3.10+ / JDK 17+（如有）】'),
        ('数据库',   '【如：MySQL 8.0 / PostgreSQL 14（如有）】'),
    ])
    doc.add_paragraph()
    doc.add_page_break()

    # ── 第六章 安装与配置 ──
    _heading(doc, '第六章  安装与配置', 1)
    _heading(doc, '6.1 安装步骤', 2)
    for step in [
        '下载软件安装包（或从官网获取最新版本）',
        '确认运行环境已满足第五章的要求',
        '【安装步骤3：如双击安装程序 / 执行 pip install / docker pull 等】',
        '【安装步骤4：如配置数据库连接、环境变量等】',
        '启动软件，验证安装是否成功',
    ]:
        doc.add_paragraph(style='List Number').add_run(step)
    doc.add_paragraph()
    _heading(doc, '6.2 配置说明', 2)
    _table_2col(doc, [
        ('配置项',     '说明'),
        ('数据库连接', '在配置文件中填写数据库 Host / Port / 用户名 / 密码'),
        ('【配置项2】', '【说明】'),
    ])
    doc.add_paragraph()
    doc.add_page_break()

    # ── 第七章 操作说明 ──
    _heading(doc, '第七章  操作说明', 1)
    _p(doc, f"本章介绍{software_name}的日常操作方法，面向最终用户。", space_after=6)
    for i, (title, desc) in enumerate([
        ('登录与退出',    '打开软件，输入账号密码，点击【登录】按钮进入系统。操作完成后点击右上角头像，选择【退出登录】。'),
        ('【操作场景1】', '【步骤说明：描述用户在此场景下的完整操作流程，尽量具体到每个点击步骤】'),
        ('【操作场景2】', '【步骤说明】'),
        ('【操作场景3】', '【步骤说明】'),
        ('数据导出',      '在【对应功能页面】，点击【导出】按钮，选择导出格式（Excel/PDF等），等待生成后下载。'),
    ], 1):
        _heading(doc, f'7.{i} {title}', 2)
        _p(doc, desc, space_after=6)
    doc.add_page_break()

    # ── 第八章 常见问题 ──
    _heading(doc, '第八章  常见问题与错误处理', 1)
    _table_2col(doc, [
        ('问题描述',          '解决方案'),
        ('无法登录',          '请确认账号密码正确；如忘记密码，点击"忘记密码"重置'),
        ('页面加载缓慢',      '请检查网络连接；若服务器负载过高，稍后重试'),
        ('数据导出失败',      '请检查导出数据量是否过大，建议分批导出'),
        ('【常见问题4】',     '【解决方案4】'),
        ('遇到系统异常/报错', '请记录错误信息截图，联系管理员或技术支持'),
    ])
    doc.add_paragraph()
    _heading(doc, '8.1 技术支持', 2)
    _table_2col(doc, [
        ('联系方式', '说明'),
        ('邮件',     '【support@example.com】'),
        ('电话',     '【400-XXX-XXXX】'),
        ('在线工单', '【系统内"帮助中心"提交工单】'),
    ])
    doc.add_paragraph()
    doc.add_page_break()

    # ── 附录 ──
    _heading(doc, '附录A  接口说明（摘要）', 1)
    _p(doc, '本附录列出软件主要对外接口的摘要信息，完整接口文档另行提供。', space_after=6)
    _table_2col(doc, [
        ('接口名称',          '功能说明'),
        ('GET /api/xxx',      '【获取xxx数据】'),
        ('POST /api/yyy',     '【创建/更新yyy】'),
        ('DELETE /api/zzz',   '【删除zzz】'),
    ])
    doc.add_paragraph()

    _heading(doc, '附录B  数据字典（摘要）', 1)
    _p(doc, '本附录列出软件核心数据表的主要字段说明。', space_after=6)
    _table_2col(doc, [
        ('字段名',      '说明'),
        ('id',          '主键，自增整数'),
        ('created_at',  '创建时间，UTC时间戳'),
        ('【字段3】',   '【字段说明】'),
    ])
    doc.add_paragraph()

    _heading(doc, '附录C  填写指引', 1)
    _p(doc,
       f"填写本模板时，请将所有【】括号内的内容替换为{software_name}的实际描述。"
       "每章建议配合实际界面截图使用，以提高审核通过率。"
       "最终文档页数应不少于20页，内容需与提交的源代码功能保持一致。",
       space_after=6)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ── 入口 ──────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description='软著说明书模板生成 — 符合版权局2026年新规'
    )
    parser.add_argument('--name',  required=True, help='软件名称（必填）')
    parser.add_argument('--owner', default='【著作权人名称】', help='著作权人（可选）')
    parser.add_argument('--ver',   default='V1.0',            help='版本号（默认 V1.0）')
    parser.add_argument('--out',   default='',                help='输出路径（可选）')
    args = parser.parse_args()

    if len(args.name) > 100:
        sys.exit("软件名称不得超过100个字符")

    print(f"正在生成说明书模板: {args.name} {args.ver}")
    buf = generate_doc_template(args.name, args.ver, args.owner)

    safe_name = re.sub(r'[^\w\u4e00-\u9fff\-]', '_', args.name)[:30]
    out_name  = args.out or f"{safe_name}_软件说明书模板.docx"
    with open(out_name, 'wb') as f:
        f.write(buf.read())

    print(f"\n✅ 已生成: {out_name}")
    print("   用 Word 打开，将所有【】标记内容替换为实际描述即可\n")
    print("━" * 60)
    print("需要 AI 全自动生成全套软著材料（源代码+说明书+申请表）？")
    print("→ 成权软著 copyauth.com  |  30分钟出件，通过率92%")
    print("━" * 60)


if __name__ == '__main__':
    main()
