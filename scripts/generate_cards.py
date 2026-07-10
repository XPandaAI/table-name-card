"""
会议桌牌（桌签）批量生成脚本

根据人员名单生成 A4 横向 Word 文档，每页 1 个左右对称折叠的桌牌。
支持输入格式：.docx / .xlsx / .txt

用法：
    python generate_cards.py <输入文件路径> [输出文件路径] [选项]

选项：
    --font-size <点数>      字体大小，默认 42
    --font-name <字体名>    字体名称，默认 微软雅黑
    --no-bold               不加粗
    --margin-cm <厘米>      页边距，默认 1.0
    --help                  显示帮助
"""

import os
import sys
import argparse

from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ─── 数据读取 ──────────────────────────────────────────────────

def read_data(filepath):
    """从 .docx / .xlsx / .txt 读取名单，返回 [(人名, 职务), ...]"""
    ext = os.path.splitext(filepath)[1].lower()

    if ext == '.docx':
        return _read_docx(filepath)
    elif ext in ('.xlsx', '.xls'):
        return _read_xlsx(filepath)
    elif ext == '.txt':
        return _read_txt(filepath)
    else:
        raise ValueError(f"不支持的格式: {ext}，仅支持 .docx / .xlsx / .txt")


def _read_docx(filepath):
    import docx as d
    doc = d.Document(filepath)
    data = []

    # 先尝试从表格读取
    for table in doc.tables:
        for i, row in enumerate(table.rows):
            if i == 0:
                # 跳过表头
                continue
            cells = [cell.text.strip() for cell in row.cells]
            if len(cells) >= 2 and cells[0] and cells[1]:
                data.append((cells[0], cells[1]))
            elif len(cells) >= 1 and cells[0]:
                data.append((cells[0], cells[0]))
        if data:
            return data

    # 没有表格时从段落读取（每行一个人名\t职务）
    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        parts = text.split('\t')
        if len(parts) >= 2:
            data.append((parts[0].strip(), parts[1].strip()))
        else:
            data.append((parts[0].strip(), parts[0].strip()))
    return data


def _read_xlsx(filepath):
    import openpyxl
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    data = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue  # 跳过表头
        vals = [str(v).strip() if v is not None else '' for v in row]
        if len(vals) >= 2 and vals[0] and vals[1]:
            data.append((vals[0], vals[1]))
        elif len(vals) >= 1 and vals[0]:
            data.append((vals[0], vals[0]))
    wb.close()
    return data


def _read_txt(filepath):
    data = []
    with open(filepath, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            for sep in ('\t', ',', '，', '|'):
                if sep in line:
                    parts = line.split(sep, 1)
                    data.append((parts[0].strip(), parts[1].strip()))
                    break
            else:
                data.append((line, line))
    return data


# ─── 字体辅助 ──────────────────────────────────────────────────

def _set_run_font(run, font_name, font_size_pt, bold):
    """设置 run 的字体属性（含东亚字体）"""
    run.font.name = font_name
    run.font.size = Pt(font_size_pt)
    run.font.bold = bold
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)


# ─── 核心生成 ──────────────────────────────────────────────────

def generate_cards(data, output_path, font_size=42, font_name='微软雅黑',
                   bold=True, margin_cm=1.0):
    """
    生成桌牌 Word 文档

    参数:
        data:       [(正面文字, 反面文字), ...]
        output_path:   输出 .docx 路径
        font_size:  字体大小（点）
        font_name:  字体名称
        bold:       是否加粗
        margin_cm:  页边距（厘米）
    """
    usable_w = 29.7 - 2 * margin_cm
    usable_h = 21.0 - 2 * margin_cm
    cell_w = usable_w / 2
    cell_h = usable_h

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(29.7)
    sec.page_height = Cm(21.0)
    for attr in ('top', 'bottom', 'left', 'right'):
        setattr(sec, f'{attr}_margin', Cm(margin_cm))

    # 删除默认空白段落
    if doc.paragraphs:
        doc.paragraphs[0]._element.getparent().remove(
            doc.paragraphs[0]._element)

    for idx, (front_text, back_text) in enumerate(data):
        if idx > 0:
            doc.add_page_break()

        table = doc.add_table(rows=1, cols=2)
        table.style = 'Table Grid'
        table.autofit = False
        tblPr = table._tbl.tblPr

        # 表格宽度
        tw = OxmlElement('w:tblW')
        tw.set(qn('w:type'), 'dxa')
        tw.set(qn('w:w'), str(int(usable_w * 567)))
        tblPr.append(tw)

        # 行高
        row = table.rows[0]
        trPr = row._tr.get_or_add_trPr()
        th = OxmlElement('w:trHeight')
        th.set(qn('w:val'), str(int(cell_h * 567)))
        th.set(qn('w:hRule'), 'atLeast')
        trPr.append(th)

        # ─── 左侧（正面）：顺时针 +90° ───
        lc = row.cells[0]
        lc.width = Cm(cell_w)
        tcPr = lc._tc.get_or_add_tcPr()

        td = OxmlElement('w:textDirection')
        td.set(qn('w:val'), 'tbRl')  # 顺时针 90°
        tcPr.append(td)

        va = OxmlElement('w:vAlign')
        va.set(qn('w:val'), 'center')
        tcPr.append(va)

        for p in lc.paragraphs:
            p.clear()
        p = lc.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.0

        run = p.add_run(front_text)
        _set_run_font(run, font_name, font_size, bold)

        # ─── 右侧（反面）：逆时针 -90° ───
        rc = row.cells[1]
        rc.width = Cm(cell_w)
        tcPr = rc._tc.get_or_add_tcPr()

        td = OxmlElement('w:textDirection')
        td.set(qn('w:val'), 'btLr')  # 逆时针 90°
        tcPr.append(td)

        va = OxmlElement('w:vAlign')
        va.set(qn('w:val'), 'center')
        tcPr.append(va)

        for p in rc.paragraphs:
            p.clear()
        p = rc.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf = p.paragraph_format
        pf.space_before = Pt(0)
        pf.space_after = Pt(0)
        pf.line_spacing = 1.0

        run = p.add_run(back_text)
        _set_run_font(run, font_name, font_size, bold)

        # ─── 边框 ───
        borders = OxmlElement('w:tblBorders')
        for bn in ('top', 'bottom', 'left', 'right', 'insideH'):
            b = OxmlElement(f'w:{bn}')
            b.set(qn('w:val'), 'single')
            b.set(qn('w:sz'), '6')
            b.set(qn('w:space'), '0')
            b.set(qn('w:color'), '000000')
            borders.append(b)
        # 中心折线（虚线）
        iv = OxmlElement('w:insideV')
        iv.set(qn('w:val'), 'dashed')
        iv.set(qn('w:sz'), '6')
        iv.set(qn('w:space'), '0')
        iv.set(qn('w:color'), '000000')
        borders.append(iv)

        for eb in tblPr.findall(qn('w:tblBorders')):
            tblPr.remove(eb)
        tblPr.append(borders)

    doc.save(output_path)
    return output_path


# ─── CLI 入口 ──────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description='批量生成会议桌牌（桌签）Word 文档')
    parser.add_argument('input', help='输入文件路径（.docx / .xlsx / .txt）')
    parser.add_argument('output', nargs='?', default=None,
                        help='输出路径（默认同目录 + "_桌牌.docx"）')
    parser.add_argument('--font-size', type=float, default=42,
                        help='字体大小（点），默认 42')
    parser.add_argument('--font-name', default='微软雅黑',
                        help='字体名称，默认 微软雅黑')
    parser.add_argument('--no-bold', action='store_true',
                        help='不加粗')
    parser.add_argument('--margin-cm', type=float, default=1.0,
                        help='页边距（厘米），默认 1.0')

    args = parser.parse_args()

    if not os.path.exists(args.input):
        print(f'❌ 文件不存在: {args.input}')
        sys.exit(1)

    # 默认输出路径
    output = args.output
    if output is None:
        base, ext = os.path.splitext(args.input)
        output = f'{base}_桌牌.docx'

    # 读取数据
    try:
        data = read_data(args.input)
    except Exception as e:
        print(f'❌ 读取文件失败: {e}')
        sys.exit(1)

    if not data:
        print('❌ 未读取到任何人员数据')
        sys.exit(1)

    # 检测列数：只有 1 列时正反面相同
    has_two_cols = any(f != b for f, b in data)
    if not has_two_cols:
        print('📄 检测到 1 列数据，正反面将显示相同内容')

    print(f'📋 共 {len(data)} 条记录')

    # 生成
    try:
        generate_cards(
            data, output,
            font_size=args.font_size,
            font_name=args.font_name,
            bold=not args.no_bold,
            margin_cm=args.margin_cm,
        )
        print(f'✅ 生成成功: {output}')
        print(f'   共 {len(data)} 页，A4 横向，每页 1 个桌牌')
        print(f'   字体: {args.font_name} {args.font_size}pt{" 加粗" if not args.no_bold else ""}')
        print(f'   页边距: {args.margin_cm}cm')
    except Exception as e:
        print(f'❌ 生成失败: {e}')
        sys.exit(1)


if __name__ == '__main__':
    main()