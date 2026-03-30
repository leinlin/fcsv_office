#!/usr/bin/env python3
"""
fods_lxml.py  —  FODS 文件解析/导出/还原工具（基于 lxml）

用法：
  python fods_lxml.py parse   <input.fods>  [output.fcsv]
  python fods_lxml.py restore <input.fcsv>  <output.fods>
  python fods_lxml.py analyze <input.fods>

parse 输出（单文件 .fcsv）：
  文件头（以 ## 开头的注释行）：
    ## FODS-CSV v1
    ## sheet: <SheetName> rows: <行数>
    ## sheet: <SheetName> rows: <行数>
    ...
  各 sheet 数据（按声明顺序连续写入，无分隔符）
  每格字段：value  或  value|formula

restore：
  从 .fcsv 重建 .fods 文件
  · 所有 sheet 前3行写内置预设样式（第1行 #4472C4 深蓝，第2-3行 #D9E1F2 浅蓝）
  · 所有 sheet 冻结前3行
  · 列定义 / 行样式全部使用默认值

CSV 字段编码：
  · 仅有 value               → value
  · 有公式                   → value|formula
  · 有合并                   → value|formula|CxRy（colspan=x，rowspan=y，=1时省略）
                               例：colspan=2         → value||C2
                                   rowspan=3         → value||R3
                                   colspan=2,rowspan=3→ value||C2R3
  · covered 格（被合并遮盖） → ##COVERED##（特殊标记，无其他内容）
  · value/formula 中的 \\ 转义为 \\\\，| 转义为 \\|
  · 多段 text:p              → 段间用 \\x0b 拼接（存入 value 字段）
"""

from __future__ import annotations

import csv
import io
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

try:
    from lxml import etree as _etree
    _USE_LXML = True
except ImportError:
    import xml.etree.ElementTree as _etree  # type: ignore
    _USE_LXML = False

# ══════════════════════════════════════════════════════════════════════════════
# 命名空间 & QName 常量
# ══════════════════════════════════════════════════════════════════════════════

NS = {
    'office':  'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
    'table':   'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
    'text':    'urn:oasis:names:tc:opendocument:xmlns:text:1.0',
    'style':   'urn:oasis:names:tc:opendocument:xmlns:style:1.0',
    'fo':      'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
    'config':  'urn:oasis:names:tc:opendocument:xmlns:config:1.0',
    'calcext': 'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0',
    'number':  'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0',
    'meta':    'urn:oasis:names:tc:opendocument:xmlns:meta:1.0',
    'dc':      'http://purl.org/dc/elements/1.1/',
}

def qn(prefix: str, local: str) -> str:
    return f'{{{NS[prefix]}}}{local}'

TAG_SPREADSHEET  = qn('office', 'spreadsheet')
TAG_TABLE        = qn('table',  'table')
TAG_TABLE_ROW    = qn('table',  'table-row')
TAG_TABLE_CELL   = qn('table',  'table-cell')
TAG_COVERED_CELL = qn('table',  'covered-table-cell')
TAG_TABLE_COL    = qn('table',  'table-column')
TAG_TEXT_P       = qn('text',   'p')
TAG_ANNOTATION   = qn('office', 'annotation')

ATTR_TABLE_NAME  = qn('table',  'name')
ATTR_TABLE_STYLE = qn('table',  'style-name')
ATTR_ROW_REPEAT  = qn('table',  'number-rows-repeated')
ATTR_COL_REPEAT  = qn('table',  'number-columns-repeated')
ATTR_DEF_STYLE   = qn('table',  'default-cell-style-name')
ATTR_FORMULA     = qn('table',  'formula')
ATTR_COL_SPAN    = qn('table',  'number-columns-spanned')
ATTR_ROW_SPAN    = qn('table',  'number-rows-spanned')
ATTR_VTYPE       = qn('office', 'value-type')
ATTR_VALUE       = qn('office', 'value')
ATTR_CALCEXT_VT  = qn('calcext','value-type')

# ══════════════════════════════════════════════════════════════════════════════
# 预设样式常量（还原时硬编码注入）
# ══════════════════════════════════════════════════════════════════════════════

# 前三行样式
PRESET_ROW01_BG = '#000000'    # 第1-2行背景色（黑色）
PRESET_ROW01_FG = '#FFFFFF'    # 第1-2行前景色（白）
PRESET_ROW2_BG  = '#4F81BD'    # 第3行背景色（R79 G129 B189）
PRESET_ROW2_FG  = '#000000'    # 第3行前景色（黑）
FREEZE_ROWS     = 3           # 冻结前3行
STYLE_ROW0      = 'fcdf_row0'  # 第1行样式
STYLE_ROW1      = 'fcdf_row1'  # 第2行样式
STYLE_ROW2      = 'fcdf_row2'  # 第3行样式

# 列宽自适应参数（单位 cm）
COL_WIDTH_PER_CHAR = 0.22   # 每个字符宽度（中英混合取中间值）
COL_WIDTH_MIN      = 1.5    # 最小列宽
COL_WIDTH_MAX      = 8.0    # 最大列宽

MULTI_SEP    = '\x0b'        # 多段 text:p 的分隔符
COVERED_MARK = '##COVERED##' # covered 格在 CSV 中的标记

# ══════════════════════════════════════════════════════════════════════════════
# 数据模型
# ══════════════════════════════════════════════════════════════════════════════

@dataclass
class CellData:
    """单元格数据（不存样式）"""
    value:      str  = ''    # 文本内容；多段 text:p 用 MULTI_SEP 拼接
    formula:    str  = ''    # table:formula 原始值；无则空串
    comment:    str  = ''    # 批注内容
    col_span:   int  = 1     # number-columns-spanned，默认1（无合并）
    row_span:   int  = 1     # number-rows-spanned，默认1（无合并）
    is_covered: bool = False  # 是否为 covered-table-cell


@dataclass
class FodsDocument:
    """完整文档对象"""
    sheet_names: list = field(default_factory=list)  # list[str]，保持顺序
    sheet_data:  dict = field(default_factory=dict)  # {sheet_name: list[list[CellData]]}


# ══════════════════════════════════════════════════════════════════════════════
# CSV 字段编解码
# ══════════════════════════════════════════════════════════════════════════════

def _escape(s: str) -> str:
    """转义 value/formula 字段内的 \\ 和 |"""
    return s.replace('\\', '\\\\').replace('|', '\\|')


def _unescape(s: str) -> str:
    """反转义"""
    result = []
    i = 0
    while i < len(s):
        if s[i] == '\\' and i + 1 < len(s):
            nxt = s[i + 1]
            if nxt == '\\':
                result.append('\\')
                i += 2
                continue
            elif nxt == '|':
                result.append('|')
                i += 2
                continue
        result.append(s[i])
        i += 1
    return ''.join(result)


def _encode_field(value: str, formula: str, comment: str = '',
                  col_span: int = 1, row_span: int = 1,
                  is_covered: bool = False) -> str:
    """编码单个 CSV 字段"""
    if is_covered:
        return COVERED_MARK
    v = _escape(value)
    f = _escape(formula) if formula else ''
    c = _escape(comment) if comment else ''
    # span 段：只有超过1时才写
    span = ''
    if col_span > 1:
        span += f'C{col_span}'
    if row_span > 1:
        span += f'R{row_span}'
    # 组装：有 comment 或 span 时需要完整格式
    if span or c:
        return f'{v}|{f}|{c}|{span}'
    if f:
        return f'{v}|{f}'
    return v


_SPAN_RE = re.compile(r'^(?:C(\d+))?(?:R(\d+))?$')


def _decode_field(field_str: str) -> CellData:
    """解码 CSV 字段，返回 CellData"""
    if field_str == COVERED_MARK:
        return CellData(is_covered=True)
    # 按未转义的 | 分割（最多3次 → 4段：value|formula|comment|span）
    parts = re.split(r'(?<!\\)\|', field_str, maxsplit=3)
    v = _unescape(parts[0])
    f = _unescape(parts[1]) if len(parts) > 1 else ''
    c = _unescape(parts[2]) if len(parts) > 2 else ''
    col_span = 1
    row_span = 1
    if len(parts) > 3:
        m = _SPAN_RE.match(parts[3])
        if m:
            col_span = int(m.group(1)) if m.group(1) else 1
            row_span = int(m.group(2)) if m.group(2) else 1
    return CellData(value=v, formula=f, comment=c, col_span=col_span, row_span=row_span)


# ══════════════════════════════════════════════════════════════════════════════
# 解析
# ══════════════════════════════════════════════════════════════════════════════

def _itertext(elem) -> str:
    """递归收集元素及其所有子节点的文本（兼容 lxml 和标准库）"""
    parts = []
    if elem.text:
        parts.append(elem.text)
    for child in elem:
        parts.append(_itertext(child))
        if child.tail:
            parts.append(child.tail)
    return ''.join(parts)


def _extract_text(cell_elem) -> str:
    """提取单元格所有 text:p 的文本，多段用 MULTI_SEP 拼接（跳过批注）"""
    parts = []
    for child in cell_elem:
        if child.tag == TAG_TEXT_P:
            parts.append(_itertext(child))
    return MULTI_SEP.join(parts)


def _extract_comment(cell_elem) -> str:
    """提取单元格批注内容"""
    for anno in cell_elem.findall(TAG_ANNOTATION):
        parts = []
        for child in anno:
            if child.tag == TAG_TEXT_P:
                parts.append(_itertext(child))
        return MULTI_SEP.join(parts)
    return ''


def parse(fods_path: str) -> FodsDocument:
    """解析 .fods 文件，返回 FodsDocument 对象（样式全部丢弃）"""
    tree = _etree.parse(fods_path)
    root = tree.getroot()

    spreadsheet = root.find('.//' + TAG_SPREADSHEET)
    if spreadsheet is None:
        raise ValueError('未找到 office:spreadsheet 元素')

    doc = FodsDocument()

    for tbl in spreadsheet.findall(TAG_TABLE):
        sname = tbl.get(ATTR_TABLE_NAME, '')

        # ── 数据行 ───────────────────────────────────────────────────────
        rows_data: list[list[CellData]] = []

        for row_elem in tbl.findall(TAG_TABLE_ROW):
            row_repeat = int(row_elem.get(ATTR_ROW_REPEAT, '1'))

            # 判断是否为纯空行（无任何值/公式/子元素）
            is_empty_row = all(
                child.tag in (TAG_TABLE_CELL, TAG_COVERED_CELL)
                and len(child) == 0
                and not child.get(ATTR_FORMULA)
                for child in row_elem
            )
            if is_empty_row:
                for _ in range(row_repeat):
                    rows_data.append([])
                continue

            cells: list[CellData] = []

            for cell_elem in row_elem:
                tag = cell_elem.tag
                if tag not in (TAG_TABLE_CELL, TAG_COVERED_CELL):
                    continue

                col_repeat  = int(cell_elem.get(ATTR_COL_REPEAT, '1'))
                is_covered  = (tag == TAG_COVERED_CELL)

                if is_covered:
                    cd_obj = CellData(is_covered=True)
                    for _ in range(col_repeat):
                        cells.append(cd_obj)
                    continue

                formula  = cell_elem.get(ATTR_FORMULA, '')
                value    = _extract_text(cell_elem)
                comment  = _extract_comment(cell_elem)
                col_span = int(cell_elem.get(ATTR_COL_SPAN, '1'))
                row_span = int(cell_elem.get(ATTR_ROW_SPAN, '1'))

                cd_obj = CellData(value=value, formula=formula, comment=comment,
                                  col_span=col_span, row_span=row_span)
                for _ in range(col_repeat):
                    cells.append(cd_obj)

            # 去掉行末全空/covered 单元格
            while cells and cells[-1].is_covered:
                cells.pop()
            while cells and cells[-1].value == '' and cells[-1].formula == '' and not cells[-1].is_covered and cells[-1].col_span == 1 and cells[-1].row_span == 1:
                cells.pop()

            for _ in range(row_repeat):
                rows_data.append(cells)

        # 裁剪末尾全空行
        while rows_data and not rows_data[-1]:
            rows_data.pop()

        doc.sheet_names.append(sname)
        doc.sheet_data[sname] = rows_data

    return doc


# ══════════════════════════════════════════════════════════════════════════════
# 导出
# ══════════════════════════════════════════════════════════════════════════════

# .fcsv 头部标记
_FCSV_MAGIC   = '## FODS-CSV v1'
_FCSV_SHEET_RE = re.compile(r'^## sheet:\s*(.+?)\s+rows:\s*(\d+)\s*$')


def export(doc: FodsDocument, out_path: str):
    """
    导出为单一 .fcsv 文件。
    格式：
      ## FODS-CSV v1
      ## sheet: <name> rows: <n>
      ...（所有 sheet 声明）
      <sheet1 CSV 数据，共 n 行>
      <sheet2 CSV 数据，共 n 行>
      ...
    """
    buf = io.StringIO()

    # ── 头部 ─────────────────────────────────────────────────────────────
    buf.write(_FCSV_MAGIC + '\n')
    for sname in doc.sheet_names:
        rows = doc.sheet_data.get(sname, [])
        buf.write(f'## sheet: {sname} rows: {len(rows)}\n')

    # ── 各 sheet 数据（连续写入，依靠头部 rows 计数拆分）───────────────
    writer = csv.writer(buf, quoting=csv.QUOTE_MINIMAL, lineterminator='\n')
    for sname in doc.sheet_names:
        rows = doc.sheet_data.get(sname, [])
        ncols = max((len(r) for r in rows), default=0)
        print(f'  [{sname}] {len(rows)}行 × {ncols}列')
        for row in rows:
            if not row:
                writer.writerow([])
                continue
            csv_row = [_encode_field(c.value, c.formula, c.comment, c.col_span, c.row_span, c.is_covered)
                       for c in row]
            # 去掉行末空字段（但保留 covered 标记）
            while csv_row and csv_row[-1] == '':
                csv_row.pop()
            writer.writerow(csv_row)

    content = buf.getvalue()
    Path(out_path).write_text(content, encoding='utf-8')
    print(f'导出完成 → {out_path}  ({len(content.encode("utf-8")):,} 字节)')


# ══════════════════════════════════════════════════════════════════════════════
# 还原
# ══════════════════════════════════════════════════════════════════════════════

# ── 内置 fods 文档模板（preamble 部分）────────────────────────────────────────
_FODS_PREAMBLE_TMPL = '''\
<?xml version="1.0" encoding="UTF-8"?>

<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" \
xmlns:ooo="http://openoffice.org/2004/office" \
xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" \
xmlns:xlink="http://www.w3.org/1999/xlink" \
xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" \
xmlns:dc="http://purl.org/dc/elements/1.1/" \
xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" \
xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" \
xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" \
xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" \
xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" \
xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" \
xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" \
xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" \
xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" \
xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" \
xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" \
xmlns:tableooo="http://openoffice.org/2009/table" \
xmlns:css3t="http://www.w3.org/TR/css3-text/" \
xmlns:xsd="http://www.w3.org/2001/XMLSchema" \
xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" \
xmlns:xhtml="http://www.w3.org/1999/xhtml" \
xmlns:field="urn:openoffice:names:experimental:ooo-ms-interop:xmlns:field:1.0" \
xmlns:formx="urn:openoffice:names:experimental:ooxml-odf-interop:xmlns:form:1.0" \
xmlns:form="urn:oasis:names:tc:opendocument:xmlns:form:1.0" \
office:version="1.4" \
office:mimetype="application/vnd.oasis.opendocument.spreadsheet">
 <office:meta/>
 <office:settings>
  <config:config-item-set config:name="ooo:view-settings">
   <config:config-item config:name="VisibleAreaTop" config:type="int">0</config:config-item>
   <config:config-item config:name="VisibleAreaLeft" config:type="int">0</config:config-item>
   <config:config-item config:name="VisibleAreaWidth" config:type="int">34008</config:config-item>
   <config:config-item config:name="VisibleAreaHeight" config:type="int">517970</config:config-item>
   <config:config-item-map-indexed config:name="Views">
    <config:config-item-map-entry>
     <config:config-item config:name="ViewId" config:type="string">view1</config:config-item>
     <config:config-item-map-named config:name="Tables">
{sheet_view_configs}
     </config:config-item-map-named>
    </config:config-item-map-entry>
   </config:config-item-map-indexed>
  </config:config-item-set>
 </office:settings>
 <office:scripts/>
 <office:font-face-decls/>
 <office:styles>
  <style:default-style style:family="table-cell">
   <style:table-cell-properties style:vertical-align="top"/>
   <style:text-properties style:font-name="Calibri" fo:language="zh" fo:country="CN"/>
  </style:default-style>
  <style:style style:name="Default" style:family="table-cell"/>
 </office:styles>
 <office:automatic-styles>
  <style:style style:name="co1" style:family="table-column">
   <style:table-column-properties fo:break-before="auto" style:column-width="2.267cm"/>
  </style:style>
  <style:style style:name="ro1" style:family="table-row">
   <style:table-row-properties style:row-height="0.453cm" fo:break-before="auto" style:use-optimal-row-height="true"/>
  </style:style>
  <style:style style:name="ta1" style:family="table" style:master-page-name="PageStyle_5f_Guide">
   <style:table-properties table:display="true" style:writing-mode="lr-tb"/>
  </style:style>
  <style:style style:name="{style_row0}" style:family="table-cell" style:parent-style-name="Default">
   <style:table-cell-properties fo:background-color="{bg_row01}" style:text-align-source="fix"/>
   <style:paragraph-properties fo:text-align="center"/>
   <style:text-properties fo:color="{fg_row01}" fo:font-weight="bold"/>
  </style:style>
  <style:style style:name="{style_row1}" style:family="table-cell" style:parent-style-name="Default">
   <style:table-cell-properties fo:background-color="{bg_row01}" style:text-align-source="fix"/>
   <style:paragraph-properties fo:text-align="center"/>
   <style:text-properties fo:color="{fg_row01}" fo:font-weight="bold"/>
  </style:style>
  <style:style style:name="{style_row2}" style:family="table-cell" style:parent-style-name="Default">
   <style:table-cell-properties fo:background-color="{bg_row2}" style:text-align-source="fix"/>
   <style:paragraph-properties fo:text-align="center"/>
   <style:text-properties fo:color="{fg_row2}"/>
  </style:style>
{col_styles} </office:automatic-styles>
 <office:master-styles>
  <style:master-page style:name="PageStyle_5f_Guide" style:display-name="PageStyle_Guide" style:page-layout-name="Mpm1"/>
 </office:master-styles>
<office:body>
'''.format(
    style_row0  = STYLE_ROW0,
    style_row1  = STYLE_ROW1,
    style_row2  = STYLE_ROW2,
    bg_row01    = PRESET_ROW01_BG,
    fg_row01    = PRESET_ROW01_FG,
    bg_row2     = PRESET_ROW2_BG,
    fg_row2     = PRESET_ROW2_FG,
    sheet_view_configs = '{sheet_view_configs}',  # 占位，restore 时填充
    col_styles         = '{col_styles}',          # 占位，restore 时填充
)

_FODS_POSTAMBLE = '''\
</office:body>
</office:document>'''

_SHEET_VIEW_CONFIG_TMPL = '''\
      <config:config-item-map-entry config:name="{name}">
       <config:config-item config:name="CursorPositionX" config:type="int">0</config:config-item>
       <config:config-item config:name="CursorPositionY" config:type="int">0</config:config-item>
       <config:config-item config:name="ActiveSplitRange" config:type="short">2</config:config-item>
       <config:config-item config:name="PositionLeft" config:type="int">0</config:config-item>
       <config:config-item config:name="PositionRight" config:type="int">0</config:config-item>
       <config:config-item config:name="PositionTop" config:type="int">0</config:config-item>
       <config:config-item config:name="PositionBottom" config:type="int">{freeze}</config:config-item>
       <config:config-item config:name="ZoomType" config:type="short">0</config:config-item>
       <config:config-item config:name="ZoomValue" config:type="int">100</config:config-item>
       <config:config-item config:name="HorizontalSplitMode" config:type="short">0</config:config-item>
       <config:config-item config:name="VerticalSplitMode" config:type="short">2</config:config-item>
       <config:config-item config:name="VerticalSplitPosition" config:type="int">{freeze}</config:config-item>
      </config:config-item-map-entry>'''


def _xml_escape(s: str) -> str:
    return (s.replace('&', '&amp;')
             .replace('<', '&lt;')
             .replace('>', '&gt;')
             .replace('"', '&quot;'))


def _col_width_cm(text: str) -> float:
    """根据文字内容估算列宽（cm）：中文字符按2倍宽度计，限制在 [MIN, MAX] 内"""
    char_units = sum(2 if ord(c) > 0x7F else 1 for c in text)
    width = char_units * COL_WIDTH_PER_CHAR
    return max(COL_WIDTH_MIN, min(COL_WIDTH_MAX, width))


def _build_col_styles(sheet_col_widths: dict[str, list[float]]) -> str:
    """生成所有 sheet 的列样式 XML 片段（co_{sheet_idx}_{col_idx}）"""
    lines = []
    for sname, widths in sheet_col_widths.items():
        safe = re.sub(r'[^\w]', '_', sname)
        for ci, w in enumerate(widths):
            lines.append(
                f'  <style:style style:name="co_{safe}_{ci}" style:family="table-column">\n'
                f'   <style:table-column-properties fo:break-before="auto"'
                f' style:column-width="{w:.3f}cm"/>\n'
                f'  </style:style>'
            )
    return '\n'.join(lines) + '\n'


def restore(src_path: str, output_path: str):
    """从 .fcsv 文件还原 .fods 文件"""

    # ── 解析 .fcsv 头部 ───────────────────────────────────────────────────
    lines = Path(src_path).read_text(encoding='utf-8').splitlines(keepends=True)

    sheet_info: list[tuple[str, int]] = []   # [(name, row_count), ...]
    data_start = 0
    for i, line in enumerate(lines):
        if line.startswith('## FODS-CSV'):
            continue
        m = _FCSV_SHEET_RE.match(line.rstrip('\n'))
        if m:
            sheet_info.append((m.group(1), int(m.group(2))))
        else:
            data_start = i
            break

    if not sheet_info:
        raise ValueError('无法解析 .fcsv 头部，缺少 sheet 声明')

    # ── 解析 CSV 数据 ─────────────────────────────────────────────────────
    data_text = ''.join(lines[data_start:])
    reader = csv.reader(io.StringIO(data_text))
    all_rows = [row for row in reader]

    sheet_csv: dict[str, list[list[CellData]]] = {}
    pos = 0
    for sname, row_count in sheet_info:
        chunk = all_rows[pos: pos + row_count]
        pos  += row_count
        sheet_csv[sname] = [[_decode_field(cell) for cell in r] for r in chunk]

    sheet_names = [s for s, _ in sheet_info]

    # ── 计算各 sheet 每列宽度（基于前3行文字最大值 + 1字余量）────────────────
    sheet_col_widths: dict[str, list[float]] = {}
    for sname in sheet_names:
        rows = sheet_csv.get(sname, [])
        ncols = max((len(r) for r in rows), default=1)
        widths: list[float] = []
        for ci in range(ncols):
            max_units = 0
            for row in rows[:3]:
                if ci < len(row) and not row[ci].is_covered:
                    units = sum(2 if ord(c) > 0x7F else 1 for c in row[ci].value)
                    max_units = max(max_units, units)
            # 加1个全角字符（2单位）的余量
            width = (max_units + 2) * COL_WIDTH_PER_CHAR
            widths.append(max(COL_WIDTH_MIN, min(COL_WIDTH_MAX, width)))
        sheet_col_widths[sname] = widths

    # ── 生成 sheet view config 段 ─────────────────────────────────────────
    view_parts = [
        _SHEET_VIEW_CONFIG_TMPL.format(
            name   = _xml_escape(sname),
            freeze = FREEZE_ROWS,
        )
        for sname in sheet_names
    ]
    preamble = _FODS_PREAMBLE_TMPL.replace('{sheet_view_configs}', '\n'.join(view_parts))
    preamble = preamble.replace('{col_styles}', _build_col_styles(sheet_col_widths))

    # ── 构建 XML ─────────────────────────────────────────────────────────
    parts: list[str] = [preamble, '  <office:spreadsheet>\n']

    for sname in sheet_names:
        rows = sheet_csv.get(sname, [])

        # 推断列数
        ncols = max((len(r) for r in rows), default=1)

        parts.append(f'   <table:table table:name="{_xml_escape(sname)}" table:style-name="ta1">\n')
        parts.append('    <office:forms form:automatic-focus="false" form:apply-design-mode="false"/>\n')

        # 每列独立样式（基于第1行文字宽度自适应）
        safe = re.sub(r'[^\w]', '_', sname)
        widths = sheet_col_widths.get(sname, [])
        for ci in range(ncols):
            sty_name = f'co_{safe}_{ci}' if ci < len(widths) else 'co1'
            parts.append(
                f'    <table:table-column table:style-name="{sty_name}"'
                f' table:default-cell-style-name="Default"/>\n'
            )

        # 数据行
        for row_idx, row in enumerate(rows):
            parts.append(f'    <table:table-row table:style-name="ro1">\n')

            # 本行预设 cell 样式
            if row_idx == 0:
                preset_style: Optional[str] = STYLE_ROW0
            elif row_idx == 1:
                preset_style = STYLE_ROW1
            elif row_idx == 2:
                preset_style = STYLE_ROW2
            else:
                preset_style = None

            # 补齐到 ncols（用空 CellData 占位）
            _empty = CellData()
            padded: list[CellData] = list(row) + [_empty] * (ncols - len(row))

            col_idx = 0
            while col_idx < len(padded):
                cd = padded[col_idx]

                if cd.is_covered:
                    parts.append('     <table:covered-table-cell/>\n')
                    col_idx += 1
                    continue

                val     = cd.value
                formula = cd.formula

                # 连续空格合并 repeated（仅普通空格且无预设样式）
                repeat = 1
                if val == '' and formula == '' and preset_style is None and cd.col_span == 1 and cd.row_span == 1:
                    while (col_idx + repeat < len(padded)
                           and not padded[col_idx + repeat].is_covered
                           and padded[col_idx + repeat].value == ''
                           and padded[col_idx + repeat].formula == ''
                           and padded[col_idx + repeat].col_span == 1
                           and padded[col_idx + repeat].row_span == 1):
                        repeat += 1

                ap: list[str] = []
                if preset_style:
                    ap.append(f'table:style-name="{preset_style}"')
                if repeat > 1:
                    ap.append(f'table:number-columns-repeated="{repeat}"')
                if cd.col_span > 1:
                    ap.append(f'table:number-columns-spanned="{cd.col_span}"')
                if cd.row_span > 1:
                    ap.append(f'table:number-rows-spanned="{cd.row_span}"')
                if formula:
                    ap.append(f'table:formula="{_xml_escape(formula)}"')
                if val or formula:
                    ap.append('office:value-type="string"')
                    ap.append('calcext:value-type="string"')

                attrs_str = (' ' + ' '.join(ap)) if ap else ''

                # 批注
                comment = cd.comment

                if not val and not formula and not comment:
                    parts.append(f'     <table:table-cell{attrs_str}/>\n')
                else:
                    segs = val.split(MULTI_SEP)
                    parts.append(f'     <table:table-cell{attrs_str}>\n')
                    for seg in segs:
                        if seg == '':
                            parts.append('      <text:p/>\n')
                        else:
                            parts.append(f'      <text:p>{_xml_escape(seg)}</text:p>\n')
                    # 添加批注
                    if comment:
                        parts.append(f'      <office:annotation>\n')
                        for cseg in comment.split(MULTI_SEP):
                            if cseg == '':
                                parts.append(f'       <text:p/>\n')
                            else:
                                parts.append(f'       <text:p>{_xml_escape(cseg)}</text:p>\n')
                        parts.append(f'      </office:annotation>\n')
                    parts.append('     </table:table-cell>\n')

                col_idx += repeat

            parts.append('    </table:table-row>\n')

        parts.append('   </table:table>\n')

    parts.append('  </office:spreadsheet>\n')
    parts.append(_FODS_POSTAMBLE)

    result = ''.join(parts)
    Path(output_path).write_text(result, encoding='utf-8', newline='\n')
    print(f'已还原: {output_path}  ({len(result.encode("utf-8")):,} 字节)')


# ══════════════════════════════════════════════════════════════════════════════
# 分析
# ══════════════════════════════════════════════════════════════════════════════

def analyze(fods_path: str):
    from collections import Counter
    print(f'解析: {fods_path}')
    doc = parse(fods_path)
    print(f'原始大小: {Path(fods_path).stat().st_size:,} 字节\n')

    for sname in doc.sheet_names:
        rows  = doc.sheet_data[sname]
        ncols = max((len(r) for r in rows), default=0)

        all_vals = [c.value for r in rows for c in r if c.value]
        formulas = [c.formula for r in rows for c in r if c.formula]
        ctr = Counter(all_vals)

        multi_sep_count = sum(1 for v in all_vals if MULTI_SEP in v)
        empty_rows      = sum(1 for r in rows if not r)

        print(f'[{sname}] {len(rows)}行 × {ncols}列')
        print(f'  有值格: {len(all_vals)}, 唯一值: {len(ctr)}, 公式格: {len(formulas)}')
        print(f'  多段text:p单元格: {multi_sep_count}, 空行: {empty_rows}')
        print(f'  TOP5值: {[v[:30] for v, _ in ctr.most_common(5)]}')
        print()


# ══════════════════════════════════════════════════════════════════════════════
# CLI 入口
# ══════════════════════════════════════════════════════════════════════════════

if __name__ == '__main__':
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)

    cmd = sys.argv[1]

    if cmd == 'analyze':
        analyze(sys.argv[2])

    elif cmd == 'parse':
        fods_path = sys.argv[2]
        # 默认输出文件与输入同名，后缀改为 .fcsv
        out_path  = sys.argv[3] if len(sys.argv) > 3 else str(Path(fods_path).with_suffix('.fcsv'))
        print(f'解析: {fods_path}')
        doc = parse(fods_path)
        print(f'原始大小: {Path(fods_path).stat().st_size:,} 字节')
        export(doc, out_path)

    elif cmd == 'restore':
        restore(sys.argv[2], sys.argv[3])

    else:
        print(f'未知命令: {cmd}')
        sys.exit(1)
