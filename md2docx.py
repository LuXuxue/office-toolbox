#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""md2docx — 将 Markdown 转换为 Word (.docx) 的单文件独立脚本

用法:
    python md2docx.py path/to/file.md           转换单个文件
    python md2docx.py -d path/to/dir            转换目录下所有 .md
    python md2docx.py -n path/to/file.md        标题套用多级自动编号（含 8/9 级图表）

结果写在与 md 同一目录、文件名相同的 .docx 文件。与 docx2md 配套使用：
公式（$$…$$ / $…$）会写成可编辑的 Word 公式而非纯文本。

样式与 normalize_docx 一致：主题字体标题黑体/正文宋体、正文小四 1.5 倍
行距、标题 1 小三且段前不分页、8/9 级图表标题居中；页面为 A4；加 -n 时再给
标题套上多级自动编号。

依赖:
    pip install python-docx

"""

import sys
import re
import os
import argparse
import glob
import urllib.parse
from html.parser import HTMLParser
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.oxml.ns import qn
from docx.oxml.shape import CT_Inline
from docx.parts.image import ImagePart
from docx.shared import Emu, Inches, Mm, Pt, RGBColor
from docx.oxml import OxmlElement


def _split_table_row(line):
    """按未转义的 | 切分表格行，并把 \\| 还原为 |

    docx2md 会把单元格里的竖线转义成 \\|，直接 split('|') 会把这样的单元格
    切成两列，并丢掉后面各列的内容。
    """
    line = line.strip()
    if line.startswith('|'):
        line = line[1:]
    if line.endswith('|') and not line.endswith('\\|'):
        line = line[:-1]

    cells, cur, i = [], '', 0
    while i < len(line):
        c = line[i]
        if c == '\\' and i + 1 < len(line) and line[i + 1] == '|':
            cur += '|'
            i += 2
            continue
        if c == '|':
            cells.append(cur.strip())
            cur = ''
            i += 1
            continue
        cur += c
        i += 1
    cells.append(cur.strip())
    return cells


def _looks_like_math(tex):
    """判断 $…$ 里装的是不是公式

    docx2md 只会为公式输出 $…$，但正文里也可能出现「$100 和 $200」这类金额，
    不能一律当公式。用两条经验规则区分：含 LaTeX 命令/花括号，或整段没有空白。
    """
    if '\\' in tex or '{' in tex or '}' in tex:
        return True
    return not re.search(r'\s', tex)


# docx2md 会把正文里原样出现的 Markdown 记号转义成 \*、\_、\~ 等，
# 免得回转时被当成格式（1*2*3=6 曾经被读成斜体，星号整个消失）。
# 解析格式之前先把 \X 换成私用区占位符：占位符不是任何标记字符，不会被
# 星号/反引号/方括号的正则匹配到；写进 Word 时再还原成原字符。
# 反斜杠本身也要算，否则 C:\Users 往返后会变成 C:Users。
_ESCAPE_CHARS = '\\`*_~[]'
_ESCAPE_TO_PLACEHOLDER = {ch: chr(0xE000 + i)
                          for i, ch in enumerate(_ESCAPE_CHARS)}
_PLACEHOLDER_TO_ESCAPE = {v: k for k, v in _ESCAPE_TO_PLACEHOLDER.items()}
_ESCAPE_RE = re.compile(r'\\([\\`*_~\[\]])')


def _protect_escapes(text):
    """把 \\X 换成占位符，让 X 不参与 Markdown 格式解析"""
    if '\\' not in text:
        return text
    return _ESCAPE_RE.sub(lambda m: _ESCAPE_TO_PLACEHOLDER[m.group(1)], text)


def _restore_escapes(text, keep_backslash=False):
    r"""把占位符还原成字符

    keep_backslash 给代码段用：代码里的反斜杠是字面量，
    `a\*b` 应该原样写回 Word，而不是变成 `a*b`。
    """
    if not any(ch in text for ch in _PLACEHOLDER_TO_ESCAPE):
        return text
    out = []
    for c in text:
        ch = _PLACEHOLDER_TO_ESCAPE.get(c)
        if ch is None:
            out.append(c)
        else:
            out.append('\\' + ch if keep_backslash else ch)
    return ''.join(out)


def _add_formatted_text(para, text):
    """写入段落文本，识别行内公式与 markdown 行内格式"""
    if not text:
        return

    # $$…$$ 是块级公式（docx2md 对 oMathPara 的输出），$…$ 是行内公式；
    # 块级公式必须先匹配，否则 $$x$$ 会被拆成「$」+「$x$」+「$」
    for segment in re.split(r'(\$\$.+?\$\$|\$[^$\n]+\$)', text):
        if not segment:
            continue
        if segment.startswith('$$') and segment.endswith('$$') and len(segment) > 4:
            add_display_math(para, segment[2:-2])
            continue
        if len(segment) > 2 and segment[0] == '$' and segment[-1] == '$':
            body = segment[1:-1]
            if _looks_like_math(body):
                add_inline_math(para, body)
                continue
        _add_html_segment(para, segment)


def _add_html_segment(para, text):
    """写入公式以外的文本，识别 <br>、<sup>、<sub> 等行内 HTML 标签"""
    # 公式已经在上一步切走，这里只剩正文；先把手写的表格拍平成文字行
    text = _flatten_inline_tables(text)
    # 文本里的 \X 都是正文里的字面记号，先保护起来
    text = _protect_escapes(text)
    pos = 0
    for m in _HTML_INLINE_RE.finditer(text):
        if m.start() > pos:
            _add_text_segment(para, text[pos:m.start()])

        if m.group('code') is not None:
            # 代码段交给 _add_text_segment，里面的标签保持原样
            _add_text_segment(para, m.group('code'))
        elif m.group('br') is not None:
            para.add_run().add_break()
        elif m.group('sup') is not None:
            _add_html_styled(para, m.group('sup_t'), 'superscript')
        elif m.group('sub') is not None:
            _add_html_styled(para, m.group('sub_t'), 'subscript')
        elif m.group('b') is not None:
            _add_html_styled(para, m.group('b_t'), 'bold')
        elif m.group('i') is not None:
            _add_html_styled(para, m.group('i_t'), 'italic')
        elif m.group('u') is not None:
            _add_html_styled(para, m.group('u_t'), 'underline')
        # skip 分支不再输出任何内容

        pos = m.end()

    if pos < len(text):
        _add_text_segment(para, text[pos:])


def _add_html_styled(para, text, attr):
    """把一段 HTML 标签内的文字写上，并给新增的 run 套上对应格式

    标签里可能还有 **粗体**、$公式$ 或嵌套的 <sup>，所以先按正常流程写，
    再只给这段里新增的 run 加格式；w:hyperlink 里的 run 也要算进来。
    """
    from docx.text.run import Run
    # 用元素本身而不是 id()：lxml 的代理对象被回收后 id 会复用，比对会全部错位
    before = set(para._p.iter(qn('w:r')))
    _add_formatted_text(para, text)
    for r in para._p.iter(qn('w:r')):
        if r in before:
            continue
        run = Run(r, para)
        if attr == 'bold':
            run.bold = True
        elif attr == 'italic':
            run.italic = True
        elif attr == 'underline':
            run.font.underline = True
        elif attr == 'superscript':
            run.font.superscript = True
        elif attr == 'subscript':
            run.font.subscript = True


def _add_mono_run(para, text):
    """写入等宽字体 run（代码块与行内代码共用）"""
    run = para.add_run(_restore_escapes(text, keep_backslash=True))
    # font.name 只设 ascii/hAnsi，中文字符还要显式指定 eastAsia
    run.font.name = 'Consolas'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Consolas')
    return run


# 行内链接：地址允许一层成对括号（如维基百科的 Foo_(bar)），
# 否则 URL 会在第一个右括号处被截断，多出来的 ) 还会写进正文
_LINK_PATTERN = (r'\[(?P<link_t>.+?)\]'
                 r'\((?P<link_u>(?:[^()]|\([^()]*\))*)\)')

# 图片必须在链接之前匹配：否则 ![说明](a.png) 会先被链接规则吃掉，
# 只剩一个孤零零的 ! 写进正文
_IMAGE_PATTERN = (r'!\[(?P<img_alt>[^\]]*)\]'
                  r'\((?P<img_src>(?:[^()]|\([^()]*\))*)\)')

# 代码段、图片与链接按出现顺序匹配：`代码` 里的记号保持原样，
# 链接文字里的 `代码` 则在递归处理链接文字时识别
_INLINE_TOKEN_RE = re.compile(r'`[^`]+`|' + _IMAGE_PATTERN + r'|' + _LINK_PATTERN)

# pdf2md 的表格和正文里会夹带 HTML 行内标签。公式在 _add_formatted_text 里
# 已经先被切走，这里只处理公式之外的文本；代码段整体放过，避免 `a<br>b`
# 这种示例被当成真正的换行。
_HTML_INLINE_RE = re.compile(
    r'(?P<code>`[^`]*`)'
    r'|(?P<br><br\s*/?>)'
    r'|(?P<sup><sup\b[^>]*>(?P<sup_t>.*?)</sup\s*>)'
    r'|(?P<sub><sub\b[^>]*>(?P<sub_t>.*?)</sub\s*>)'
    r'|(?P<b><(?:b|strong)\b[^>]*>(?P<b_t>.*?)</(?:b|strong)\s*>)'
    r'|(?P<i><(?:i|em)\b[^>]*>(?P<i_t>.*?)</(?:i|em)\s*>)'
    r'|(?P<u><u\b[^>]*>(?P<u_t>.*?)</u\s*>)'
    # 其余已知标签直接丢掉（span/div/td…），只保留里面的文字；
    # 只认常见 HTML 标签名，避免把正文里的「a<b」误当成标签吞掉
    r'|(?P<skip></?(?:span|div|p|a|font|center|small|big|code|pre|s|del|'
    r'ins|mark|em|strong|b|i|u|td|th|tr|table|thead|tbody|tfoot|caption|'
    r'colgroup|col|ul|ol|li|blockquote|h[1-6])\b[^<>]*>)',
    re.IGNORECASE | re.DOTALL,
)


def _flatten_inline_tables(text):
    """把行内 <table>…</table> 拍平成 <br> 分隔的文字行

    docx2md 在外层 GFM 表格的单元格里用一行 HTML 表示嵌套表格（Markdown
    表格没法在单元格里放块级结构）。Word 里不再嵌真正的表格，所以这里按行
    拆开：行尾换行、单元格之间留空格，其余结构标签交给 _HTML_INLINE_RE 的
    skip 分支丢掉。代码段里的示例保持字面量。
    """
    if '<table' not in text.lower():
        return text
    parts = re.split(r'(`[^`]*`)', text)
    for i in range(0, len(parts), 2):
        if '<table' not in parts[i].lower():
            continue
        chunk = re.sub(r'</t[dh]\s*>', ' ', parts[i], flags=re.IGNORECASE)
        chunk = re.sub(r'</tr\s*>', '<br>', chunk, flags=re.IGNORECASE)
        chunk = re.sub(r'[ \t]*<br\s*/?>', '<br>', chunk, flags=re.IGNORECASE)
        chunk = re.sub(r'(?:<br\s*/?>\s*){2,}', '<br>', chunk, flags=re.IGNORECASE)
        # 最后一行的 </tr> 紧挨 </table>，别再留一行空行
        chunk = re.sub(r'(?:<br\s*/?>)+(?=\s*</table\s*>)', '', chunk,
                       flags=re.IGNORECASE)
        chunk = re.sub(r'(?:<br\s*/?>)+$', '', chunk, flags=re.IGNORECASE)
        parts[i] = chunk
    return ''.join(parts)


# 表格的开/闭标签：用来给内联 <table> 找配对的闭合标签
_INLINE_TABLE_TAG_RE = re.compile(r'</?table\b[^>]*>', re.IGNORECASE)


# 转换过程中的上下文：md 所在目录（解析相对图片路径）与版心宽度（大图缩放）
_BASE_DIR = None
_CONTENT_WIDTH = None

# Word 内置的超链接字符样式名与链接文字颜色
_HYPERLINK_STYLE_NAME = 'Hyperlink'
_LINK_COLOR = RGBColor(0x05, 0x63, 0xC1)


def _ensure_hyperlink_style(styles):
    """确保文档里有「Hyperlink」字符样式

    Word 自己插入的超链接用的就是这个字符样式（蓝色带下划线）。
    没有它的话链接只能靠直接格式变蓝，用户在 Word 里改样式时链接就跟不上了。
    """
    try:
        styles[_HYPERLINK_STYLE_NAME]
        return
    except KeyError:
        pass
    try:
        style = styles.add_style(_HYPERLINK_STYLE_NAME,
                                 WD_STYLE_TYPE.CHARACTER, builtin=True)
        style.font.color.rgb = _LINK_COLOR
        style.font.underline = True
    except Exception:
        # 样式建不出来也不影响链接本身，下面还有直接格式兜底
        pass


def _iter_runs(para):
    """段落里的所有 run（包括 w:hyperlink 里的）

    链接文字的 run 在 w:hyperlink 元素里，不是段落的直属子元素，
    只遍历 para.runs 会漏掉它们。
    """
    from docx.text.run import Run
    return [Run(r, para) for r in para._p.iter(qn('w:r'))]


def _add_hyperlink(para, url, write_text):
    """写入真正的超链接（w:hyperlink 元素 + 指向目标的关系）

    write_text 负责把链接文字写进段落（可以带粗体、斜体等格式），
    写完再把产生的 run 搬进 w:hyperlink，链接才是可点击的。
    """
    start = len(para.runs)
    write_text()
    link_runs = para.runs[start:]
    if not link_runs:
        return

    # 第一次写链接时才建样式，没有链接的文档不受影响
    _ensure_hyperlink_style(para.part.styles)

    hl = OxmlElement('w:hyperlink')
    hl.set(qn('w:history'), '1')
    if url.startswith('#'):
        # 文档内部的书签链接没有外部地址，只写锚点
        hl.set(qn('w:anchor'), url[1:])
    else:
        r_id = para.part.relate_to(url, RT.HYPERLINK, is_external=True)
        hl.set(qn('r:id'), r_id)

    # 先在链接文字原来的位置插进去，再把 run 搬进去，顺序才不会乱
    link_runs[0]._r.addprevious(hl)
    for run in link_runs:
        hl.append(run._r)
        run.font.color.rgb = _LINK_COLOR
        run.font.underline = True
        run.style = _HYPERLINK_STYLE_NAME


# WMF/EMF 是矢量图，python-docx 的 add_picture 依赖 PIL，识别不了会抛异常。
# 这里手动建图片部件（image/x-wmf / image/x-emf），拼 w:drawing 插入。
_METAFILE_CONTENT_TYPES = {
    'wmf': 'image/x-wmf',
    'emf': 'image/x-emf',
}


def _metafile_size_emu(blob):
    """从 WMF/EMF 文件头解析原生尺寸，返回 (宽EMU, 高EMU)；解析失败返回 (None, None)。

    依次尝试 EMF+（GDI+）、标准 EMF、可放置 WMF 三种头格式。
    有些真实文件头损坏（如 EMF+ 包围盒全 0），此时只能靠调用方兜底。
    """
    import struct

    def _ok(w_mm, h_mm):
        # 只信 0.1mm ~ 2000mm 范围，超出视为头不可信
        if 0.1 < w_mm < 2000 and 0.1 < h_mm < 2000:
            return int(w_mm * 360000), int(h_mm * 360000)
        return None, None

    if len(blob) < 44:
        return None, None
    try:
        # EMF+（GDI+）：首记录 iType=108，rglFrame 在偏移 24，单位 0.01mm
        if struct.unpack_from('<I', blob, 4)[0] == 108:
            fl, ft, fr, fb = struct.unpack_from('<4f', blob, 24)
            return _ok((fr - fl) / 100.0, (fb - ft) / 100.0)
        # 标准 EMF：Type=1, Size=88，rclFrame 在偏移 28，单位 1/8192 mm
        if struct.unpack_from('<2I', blob, 0) == (1, 88):
            fl, ft, fr, fb = struct.unpack_from('<4i', blob, 28)
            return _ok((fr - fl) / 8192.0, (fb - ft) / 8192.0)
        # 可放置 WMF：魔数 0x9AC6CDD7，bbox 在偏移 4..11（int16），单位 0.01mm
        if struct.unpack_from('<I', blob, 0)[0] == 0x9AC6CDD7:
            l, t, r, b = struct.unpack_from('<4h', blob, 4)
            return _ok((r - l) / 100.0, (b - t) / 100.0)
    except Exception:
        pass
    return None, None


def _insert_metafile(para, path, src):
    """插入 WMF/EMF 图片，绕过 python-docx 基于 PIL 的 add_picture。

    成功返回 True，失败返回 False（由调用方回退为原文）。
    """
    ext = os.path.splitext(path)[1].lower().lstrip('.')
    content_type = _METAFILE_CONTENT_TYPES.get(ext)
    if content_type is None:
        return False
    with open(path, 'rb') as f:
        blob = f.read()

    cx, cy = _metafile_size_emu(blob)
    if cx is None:
        # 头不可信时按版心宽 4:3 兜底，Word 里仍可手动调整
        cx = _CONTENT_WIDTH if _CONTENT_WIDTH else Emu(5400000)  # 15cm
        cy = int(cx * 3 / 4)
    cx, cy = int(cx), int(cy)

    # 生成不占用的部件号（沿用 python-docx 的 imageN.ext 命名）
    package = para.part.package
    used = {p.partname.idx for p in package.image_parts}
    n = 1
    while n in used:
        n += 1
    partname = PackURI('/word/media/image%d.%s' % (n, ext))
    # 注意：ImagePart 第 4 个参数是 image（Image 对象或 None），不是 package
    image_part = ImagePart(partname, content_type, blob)
    package.image_parts.append(image_part)
    r_id = para.part.relate_to(image_part, RT.IMAGE)

    shape_id = para.part.next_id
    filename = os.path.basename(path)
    inline = CT_Inline.new_pic_inline(shape_id, r_id, filename, cx, cy)
    run = para.add_run()
    run._r.add_drawing(inline)

    # 过宽时缩到版心宽内（与位图同逻辑）
    if _CONTENT_WIDTH and cx > _CONTENT_WIDTH:
        ratio = _CONTENT_WIDTH / cx
        cx2, cy2 = int(cx * ratio), int(cy * ratio)
        inline.extent.cx = cx2
        inline.extent.cy = cy2
        pic_spPr = inline.graphic.graphicData.pic.spPr
        pic_spPr.cx = cx2
        pic_spPr.cy = cy2
    return True


def _add_image_run(para, src, alt=''):
    """插入图片；找不到文件时把原始 Markdown 写成文字，绝不静默吞掉

    缩放策略：超过版心宽度就等比缩到版心宽，否则保持原始尺寸
    （小图标不该被放大，大图不该把版式撑破）。
    """
    raw = f'![{alt}]({src})'
    path = src
    if not os.path.isabs(path) and _BASE_DIR:
        path = os.path.join(_BASE_DIR, path)
    try:
        path = urllib.parse.unquote(path)
    except Exception:
        pass
    if not os.path.isfile(path):
        para.add_run(raw)
        print(f'警告: 图片不存在，按原文保留: {src}', file=sys.stderr)
        return
    # WMF/EMF 走自定义插入路径（add_picture 不支持）
    if os.path.splitext(path)[1].lower() in ('.wmf', '.emf'):
        if _insert_metafile(para, path, src):
            return
        # 失败则继续往下，add_picture 会抛异常并回退原文
    try:
        shape = para.add_run().add_picture(path)
    except Exception as e:
        # 其它 python-docx 不支持的格式，退回原文，别丢内容
        para.add_run(raw)
        print(f'警告: 图片插入失败 {src}: {e}', file=sys.stderr)
        return
    try:
        width, height = int(shape.width or 0), int(shape.height or 0)
        if _CONTENT_WIDTH and width > _CONTENT_WIDTH > 0:
            ratio = _CONTENT_WIDTH / width
            shape.height = int(height * ratio)
            shape.width = int(_CONTENT_WIDTH)
    except Exception:
        pass


def _add_text_segment(para, text):
    """写入非公式片段，处理行内代码、图片、链接与其余行内格式"""
    pos = 0
    for m in _INLINE_TOKEN_RE.finditer(text):
        if m.start() > pos:
            _add_formatted_runs(para, text[pos:m.start()])

        if m.group('img_src') is not None:
            _add_image_run(para, m.group('img_src'), m.group('img_alt'))
        elif m.group('link_t') is not None:
            # 链接文字内部可能还有 **粗体** / *斜体* / `代码` / <sup>
            link_t = m.group('link_t')
            link_u = m.group('link_u')
            _add_hyperlink(para, link_u,
                           lambda: _add_formatted_text(para, link_t))
        else:
            _add_mono_run(para, m.group(0)[1:-1])

        pos = m.end()

    if pos < len(text):
        _add_formatted_runs(para, text[pos:])


def _add_marked_runs(para, text, bold=False, italic=False, strike=False):
    """写入加粗/斜体/删除线的文字，里面的嵌套标记继续解析

    不能直接 add_run(内文)：`**带 <sup>2</sup> 的粗体**`、`**粗体里有 $x$**`
    这类写法会把标签或公式当字面量写进 Word。先按正常流程写一遍，再只给
    这段新增的 run 套格式（w:hyperlink 里的 run 也要算进来）。
    """
    from docx.text.run import Run
    before = set(para._p.iter(qn('w:r')))
    _add_formatted_text(para, text)
    for r in para._p.iter(qn('w:r')):
        if r in before:
            continue
        run = Run(r, para)
        if bold:
            run.bold = True
        if italic:
            run.italic = True
        if strike:
            run.font.strike = True


def _add_formatted_runs(para, text):
    """写入加粗、斜体、粗斜体、删除线与超链接格式"""
    pattern = re.compile(
        r'(?P<bi>\*\*\*(?P<bi_t>.+?)\*\*\*)'
        r'|(?P<b>\*\*(?P<b_t>.+?)\*\*)'
        r'|(?P<i>\*(?P<i_t>.+?)\*)'
        r'|(?P<st>~~(?P<st_t>.+?)~~)'
        r'|(?P<link>' + _LINK_PATTERN + r')'
    )

    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            para.add_run(_restore_escapes(text[pos:m.start()]))

        if m.group('bi'):
            _add_marked_runs(para, m.group('bi_t'), bold=True, italic=True)
        elif m.group('b'):
            _add_marked_runs(para, m.group('b_t'), bold=True)
        elif m.group('i'):
            _add_marked_runs(para, m.group('i_t'), italic=True)
        elif m.group('st'):
            _add_marked_runs(para, m.group('st_t'), strike=True)
        elif m.group('link'):
            # 链接文字内部可能还有 **粗体** / *斜体* / <sup>，先递归解析，
            # 再把产生的 run 搬进 w:hyperlink
            link_t = m.group('link_t')
            link_u = m.group('link_u')
            _add_hyperlink(para, link_u,
                           lambda: _add_formatted_text(para, link_t))

        pos = m.end()

    if pos < len(text):
        para.add_run(_restore_escapes(text[pos:]))


# ══════════════════════════════════════════════════════════════════
# HTML 表格（pdf2md 的输出）
#
# pdf2md 会把表格直接写成 <table><tr><td>…，并带 rowspan/colspan。
# 这里把它还原成真正的 Word 表格，合并单元格，单元格里的 <br>/<sup>/<sub>
# 继续交给行内解析处理。
# ══════════════════════════════════════════════════════════════════

class _HtmlCell:
    """一个 HTML 单元格：内容、跨行/跨列数与是否为表头"""
    __slots__ = ('text', 'rowspan', 'colspan', 'header')

    def __init__(self, text, rowspan=1, colspan=1, header=False):
        self.text = text
        self.rowspan = rowspan
        self.colspan = colspan
        self.header = header


class _HtmlTableParser(HTMLParser):
    """从 <table>…</table> 里取出各行、各单元格

    单元格内容保留行内标签的原文（<br>、<sup>、<sub>…），后面统一按
    行内 HTML 处理；convert_charrefs=True 会把 &lt; &gt; &amp; 还原成字符。
    嵌套表格不展开成外层行/单元格：内层 <table> 原样留在单元格文字里，
    由 _fill_table_cell 还原成真正的嵌套表格。
    """

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.rows = []
        self._depth = 0
        self._row = None
        self._cell = None
        self._parts = []

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        if tag == 'table':
            if self._depth >= 1 and self._cell is not None:
                # 内层 <table> 原样留在单元格文字里，_fill_table_cell 再把它
                # 还原成真正的嵌套表格；展开成外层行/单元格会截断外层结构
                self._parts.append(self.get_starttag_text() or '<table>')
            self._depth += 1
            return
        if self._depth == 0:
            return
        if self._depth > 1:
            # 内层表格的标签全部原样保留，内容与文字交给嵌套表格那条路径
            if self._cell is not None:
                self._parts.append(self.get_starttag_text() or '')
            return
        if tag == 'tr':
            self._end_row()
            self._row = []
            return
        if tag in ('td', 'th'):
            self._end_cell()
            if self._row is None:
                self._row = []
            attr_map = {k.lower(): v for k, v in attrs}
            self._cell = (
                _span(attr_map.get('rowspan')),
                _span(attr_map.get('colspan')),
                tag == 'th',
            )
            self._parts = []
            return
        if self._cell is not None:
            # 保留行内标签原文，别把 <br> 的换行语义提前丢掉
            self._parts.append(self.get_starttag_text() or '')

    def handle_startendtag(self, tag, attrs):
        tag = tag.lower()
        if not self._depth or self._cell is None:
            return
        self._parts.append(self.get_starttag_text() or '<%s/>' % tag)

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag == 'table':
            if self._depth:
                self._depth -= 1
            # 内层 </table> 同样原样保留（此时 depth 已回到外层及以上）
            if self._depth >= 1 and self._cell is not None:
                self._parts.append('</table>')
            return
        if self._depth == 0:
            return
        if self._depth > 1:
            # 内层表格的 td/tr 不能结束外层的单元格/行，标签原样保留
            if self._cell is not None:
                self._parts.append('</%s>' % tag)
            return
        if tag in ('td', 'th'):
            self._end_cell()
            return
        if tag == 'tr':
            self._end_row()
            return
        if self._cell is not None:
            self._parts.append('</%s>' % tag)

    def handle_data(self, data):
        if self._depth and self._cell is not None:
            self._parts.append(data)

    def _end_cell(self):
        if self._cell is None:
            return
        if self._row is None:
            self._row = []
        text = ''.join(self._parts)
        # HTML 里源码换行只是空白；<br> 已经在 parts 里，不会被压掉
        text = re.sub(r'[ \t\r\n\f\v]+', ' ', text).strip()
        text = text.replace('\xa0', ' ')
        # 嵌套表格会同时带来外层的 <br> 与内层的换行，合并掉重复的 <br>
        text = re.sub(r'\s*<br\s*/?>\s*', '<br>', text, flags=re.IGNORECASE)
        text = re.sub(r'(?:<br>)+', '<br>', text, flags=re.IGNORECASE)
        rowspan, colspan, header = self._cell
        self._row.append(_HtmlCell(text, rowspan, colspan, header))
        self._cell = None
        self._parts = []

    def _end_row(self):
        self._end_cell()
        if self._row:
            self.rows.append(self._row)
        self._row = None


def _span(value):
    """rowspan/colspan 属性值，最小为 1"""
    try:
        return max(int(value or '1'), 1)
    except (TypeError, ValueError):
        return 1


def _html_table_layout(rows):
    """按 rowspan/colspan 把单元格摆到网格里

    返回 (行数, 列数, [(行, 列, 单元格, 跨行数, 跨列数, 是否完整占据)]）。
    被上面行的 rowspan 占住的位置要跳过，后一行的单元格不能叠上去。
    """
    occupied = {}
    placements = []
    for r, row in enumerate(rows):
        c = 0
        for cell in row:
            while (r, c) in occupied:
                c += 1
            rs = min(cell.rowspan, len(rows) - r)
            cs = cell.colspan
            owned = True
            for dr in range(rs):
                for dc in range(cs):
                    key = (r + dr, c + dc)
                    if key in occupied:
                        # 表格本身不合法（跨行跨列互相压住）时不要吞掉别人的格子
                        owned = False
                        continue
                    occupied[key] = (r, c)
            placements.append((r, c, cell, rs, cs, owned))
            c += cs
    if not occupied:
        return 0, 0, []
    nrows = max(r for r, _ in occupied) + 1
    ncols = max(c for _, c in occupied) + 1
    return nrows, ncols, placements


def _set_table_cell_no_spacing(para):
    """表格内文字统一套「无间隔」样式（段前段后 0、单倍行距）

    docDefaults 默认带 10 磅段后间距，表格里一格一段会把每一行都撑高；
    模板里缺少 No Spacing 样式时退回直接格式，保证不留段间距。
    """
    try:
        para.style = 'No Spacing'
    except KeyError:
        fmt = para.paragraph_format
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        fmt.line_spacing = 1.0


def _split_inline_tables(text):
    """把文本拆成「普通文字」与「内联 <table>」片段

    docx2md 在外层 GFM 表格的单元格里用一行 HTML 表示嵌套表格。这里按出现
    顺序拆开（内层再嵌套也按配对计数），好让调用方在原位置插入真正的 Word
    表格；配不上闭合标签的 <table> 当作普通文字。
    """
    segments = []
    pos = 0
    for m in re.finditer(r'<table\b', text, re.IGNORECASE):
        if m.start() < pos:
            continue
        depth = 0
        end = None
        for t in _INLINE_TABLE_TAG_RE.finditer(text, m.start()):
            if t.group(0).startswith('</'):
                depth -= 1
                if depth == 0:
                    end = t.end()
                    break
            else:
                depth += 1
        if end is None:
            break
        if m.start() > pos:
            segments.append(('text', text[pos:m.start()]))
        segments.append(('table', text[m.start():end]))
        pos = end
    if pos < len(text):
        segments.append(('text', text[pos:]))
    return segments


def _fill_table_cell(cell, text, header=False):
    """把单元格内容写进已经合并好的 Word 单元格

    单元格里带内联 <table> 时（docx2md 对嵌套表格的输出），把它还原成真正
    的嵌套表格：OOXML 允许 w:tc 里再放 w:tbl，表格前后的文字各占一个段落。
    """
    # 合并单元格会把被合并格里的空段落一起带进来，只保留第一个
    for para in list(cell.paragraphs)[1:]:
        para._p.getparent().remove(para._p)
    para = cell.paragraphs[0]
    _set_table_cell_no_spacing(para)

    segments = _split_inline_tables(text) if text else []
    if any(kind == 'table' for kind, _ in segments):
        after_table = False
        for kind, chunk in segments:
            if kind == 'table':
                _add_html_table(cell, chunk, nested=True)
                # add_table 会在表格后面补一个空段落，后续文字写进这一段
                para = cell.paragraphs[-1]
                _set_table_cell_no_spacing(para)
                after_table = True
                continue
            chunk = chunk.strip()
            if after_table:
                # 表格后面的文字常以 <br> 开头（docx2md 的分段标记），
                # 表格本身已经换行了，别再留一行空白
                chunk = re.sub(r'^(?:<br\s*/?>)+', '', chunk,
                               flags=re.IGNORECASE).strip()
            if not chunk:
                continue
            # 表格前的文字常以 <br> 结尾（docx2md 用它分隔段落），
            # 直接在段落末尾留一个换行会多出一行空白
            chunk = re.sub(r'(?:<br\s*/?>)+$', '', chunk, flags=re.IGNORECASE)
            if not chunk:
                continue
            if para.runs or para._p.find(qn('w:hyperlink')) is not None:
                para = cell.add_paragraph()
                _set_table_cell_no_spacing(para)
            _add_formatted_text(para, chunk)
            after_table = False
    elif text:
        _add_formatted_text(para, text)

    if header:
        # 链接文字的 run 在 w:hyperlink 里，要走 _iter_runs
        for p in cell.paragraphs:
            for run in _iter_runs(p):
                run.bold = True


def _mark_header_row(table, index):
    """把第 index 行标成「重复标题行」（w:tblHeader）

    docx2md 回读时只认这个标记来判表头：GFM 表格的首行、HTML 表格里整行
    都是 <th> 的行都要打上。没有标记时它只能按内容猜，遇到合并表头（拍平
    后列覆盖不全）会猜错，往返一圈 <th> 就退化成 <td>。
    """
    trpr = table.rows[index]._tr.get_or_add_trPr()
    if trpr.find(qn('w:tblHeader')) is None:
        trpr.append(OxmlElement('w:tblHeader'))


def _fit_nested_table(table):
    """让嵌套表格撑满所在单元格

    python-docx 建表时把 tblW 写成固定值（单元格宽度未知时只有 1 英寸），
    嵌套表格会缩成窄条。改成 100% 宽度并交给 Word 自动排版，列宽按原
    gridCol 的比例分配。
    """
    tblW = table._tbl.tblPr.find(qn('w:tblW'))
    if tblW is not None:
        tblW.set(qn('w:type'), 'pct')
        tblW.set(qn('w:w'), '5000')
    table.autofit = True


def _add_html_table(container, html, nested=False):
    """把一段 HTML 表格写成 Word 表格；没有可识别的行时返回 None

    container 既可以是 Document，也可以是表格单元格：单元格里的表格就是
    嵌套表格，宽度按所在单元格处理。
    """
    parser = _HtmlTableParser()
    parser.feed(html)
    parser.close()
    rows = parser.rows
    if not rows:
        return None

    nrows, ncols, placements = _html_table_layout(rows)
    if not nrows or not ncols:
        return None

    table = container.add_table(rows=nrows, cols=ncols)
    table.style = 'Table Grid'
    if nested:
        _fit_nested_table(table)

    for r, c, cell, rs, cs, owned in placements:
        target = table.cell(r, c)
        if owned and (rs > 1 or cs > 1):
            target = target.merge(table.cell(r + rs - 1, c + cs - 1))
        _fill_table_cell(target, cell.text, cell.header)

    # 只有整行都是 <th> 的前导行才算表头，与 docx2md 输出 <th> 的规则一致
    for r in range(nrows):
        row_cells = [p[2] for p in placements if p[0] == r]
        if not row_cells or not all(cell.header for cell in row_cells):
            break
        _mark_header_row(table, r)
    return table


def _collect_html_table(lines, start):
    """从 start 行起收集到最外层 </table> 为止

    表格里允许嵌套 <table>，只看第一处 </table> 会把外层表格提前截断，
    后面的行就变成普通正文；这里按出现次数配对。
    """
    parts = []
    depth = 0
    i = start
    while i < len(lines):
        line = lines[i].rstrip('\n')
        parts.append(line)
        depth += len(re.findall(r'<table\b', line, re.IGNORECASE))
        depth -= len(re.findall(r'</table\s*>', line, re.IGNORECASE))
        if depth <= 0:
            return '\n'.join(parts), i + 1
        i += 1
    return None, start


# ══════════════════════════════════════════════════════════════════
# 样式格式（与 normalize_docx 一致）
#
# python-docx 的默认模板里 Heading 1 是蓝色大字、正文是五号单倍行距。
# 这里把主题字体、字号行距、标题 1 取消段前分页与图表标题居中统一成 normalize_docx
# 的设置，md → docx 出来的文档不必再跑一遍 normalize_docx 也是同样的版式。
# ══════════════════════════════════════════════════════════════════

# 字号（w:sz 以半磅为单位）：小四 = 12pt = 24，小三 = 15pt = 30，五号 = 10.5pt = 21
_SZ_XIAO4 = '24'
_SZ_XIAO3 = '30'
_SZ_WUHAO = '21'

# 行距（w:line 以 1/20 磅为单位）：单倍 = 240，1.5 倍 = 360
_LINE_1 = '240'
_LINE_1_5 = '360'

# 主题字体方案（中文环境：major 标题 / minor 正文，各分拉丁与中文）；
# 与 normalize_docx 的 _MAJOR_* / _MINOR_* 保持一致
_MAJOR_LATIN = 'Times New Roman'
_MAJOR_EA = '黑体'
_MINOR_LATIN = 'Times New Roman'
_MINOR_EA = '宋体'


def _find_style(doc, names, style_id):
    """按名称（本地化兜底）或 styleId 找样式"""
    for name in names:
        try:
            return doc.styles[name]
        except KeyError:
            continue
    for style in doc.styles:
        if style.style_id == style_id:
            return style
    return None


def _set_theme_rfonts(rpr, major):
    """让 rPr 的字体跟随主题（标题用 major，正文用 minor）"""
    # get_or_add_rFonts 会按 schema 把 w:rFonts 放在 w:rStyle 之后
    rfonts = rpr.get_or_add_rFonts()
    prefix = 'major' if major else 'minor'
    rfonts.set(qn('w:asciiTheme'), prefix + 'HAnsi')
    rfonts.set(qn('w:eastAsiaTheme'), prefix + 'EastAsia')
    rfonts.set(qn('w:hAnsiTheme'), prefix + 'HAnsi')
    rfonts.set(qn('w:cstheme'), prefix + 'Bidi')
    # 清掉可能硬编码的字体名，避免盖住主题引用
    for attr in ('w:ascii', 'w:eastAsia', 'w:hAnsi', 'w:cs'):
        if rfonts.get(qn(attr)) is not None:
            del rfonts.attrib[qn(attr)]


def _get_style_rpr(style):
    """取样式的 w:rPr，没有就建一个"""
    rpr = style.element.find(qn('w:rPr'))
    if rpr is None:
        rpr = OxmlElement('w:rPr')
        # rPr 是 w:style 的最后一个子元素
        style.element.append(rpr)
    return rpr


def _show_style_in_gallery(style):
    """去掉「使用前隐藏」标记，让样式一直显示在 Word 的样式库里

    w:semiHidden 表示样式面板里要等用过一次才出现，w:unhideWhenUsed 是配套的
    「用后取消隐藏」。Word 内置的 Heading 8/9 默认带这两个标记，而图表标题
    要用到它们，所以在 md→docx 时直接删掉。
    """
    el = style.element
    for tag in ('w:semiHidden', 'w:unhideWhenUsed'):
        node = el.find(qn(tag))
        if node is not None:
            el.remove(node)


def _disable_keep_with_next(style):
    """去掉样式的「与下段同页」（w:keepNext）

    Word 内置标题样式默认带 w:keepNext。Heading 8 用来放图题，图题在图片
    下方，再跟正文同页会把图片挤到下一页，所以这里单独取消。
    """
    ppr = style.element.find(qn('w:pPr'))
    if ppr is None:
        return
    keep_next = ppr.find(qn('w:keepNext'))
    if keep_next is not None:
        ppr.remove(keep_next)


def _set_style_format(style, sz, line, page_break=False, major=False,
                      bold=False, zero_spacing=False, no_italic=False,
                      center=False):
    """设置样式的字号、行距、段前分页、加粗、斜体、居中、段前段后间距与主题字体

    规则与 normalize_docx._set_style_format 完全一致。
    """
    rpr = _get_style_rpr(style)
    _set_theme_rfonts(rpr, major)

    # 加粗（w:b 无 val 属性即为 true）
    if bold:
        rpr.get_or_add_b()

    # 取消倾斜（w:i val=0）
    if no_italic:
        rpr.get_or_add_i().set(qn('w:val'), '0')

    # 字号：w:szCs 紧跟 w:sz，别用 append 打乱 rPr 的子元素顺序
    sz_el = rpr.get_or_add_sz()
    sz_el.set(qn('w:val'), sz)
    sz_cs = rpr.find(qn('w:szCs'))
    if sz_cs is None:
        sz_cs = OxmlElement('w:szCs')
        sz_el.addnext(sz_cs)
    sz_cs.set(qn('w:val'), sz)

    ppr = style.element.get_or_add_pPr()
    # 行距与段前段后间距
    spacing = ppr.get_or_add_spacing()
    spacing.set(qn('w:line'), line)
    spacing.set(qn('w:lineRule'), 'auto')
    if zero_spacing:
        spacing.set(qn('w:before'), '0')
        spacing.set(qn('w:after'), '0')

    # 居中对齐（center=True 设 center，center=False 移除 jc）
    if center:
        ppr.get_or_add_jc().set(qn('w:val'), 'center')
    else:
        jc = ppr.find(qn('w:jc'))
        if jc is not None:
            ppr.remove(jc)

    # 段前分页（get_or_add 会按 schema 插到 w:spacing 之前）
    if page_break:
        ppr.get_or_add_pageBreakBefore()
    else:
        pbb = ppr.find(qn('w:pageBreakBefore'))
        if pbb is not None:
            ppr.remove(pbb)


def _apply_style_formatting(doc):
    """按 normalize_docx 的规则设置正文与 1~9 级标题的样式

    - 正文：小四、1.5 倍行距
    - 标题 1：小三、1.5 倍行距、段前不分页、加粗、段前段后为 0
    - 标题 2~7：小四、1.5 倍行距、加粗、段前段后为 0
    - 标题 8~9：小四、1.5 倍行距、加粗、居中、段前段后为 0
    - 无间隔：五号、单倍行距
    """
    normal = _find_style(doc, ['Normal', '正文'], 'Normal')
    if normal is not None:
        # docDefaults 默认带 10 磅段后间距，正文统一改成段前段后 0
        _set_style_format(normal, _SZ_XIAO4, _LINE_1_5, page_break=False,
                          major=False, zero_spacing=True)

    h1 = _find_style(doc, ['Heading 1', '标题 1', '1级标题'], 'Heading1')
    if h1 is not None:
        # 标题 1 不再段前分页，与正文连续排版
        _set_style_format(h1, _SZ_XIAO3, _LINE_1_5, page_break=False,
                          major=True, bold=True, zero_spacing=True,
                          no_italic=True)

    for level in range(2, 8):
        style = _find_style(doc, [f'Heading {level}', f'标题 {level}',
                                  f'{level}级标题'], f'Heading{level}')
        if style is not None:
            _set_style_format(style, _SZ_XIAO4, _LINE_1_5, page_break=False,
                              major=True, bold=True, zero_spacing=True,
                              no_italic=True)

    for level in (8, 9):
        style = _find_style(doc, [f'Heading {level}', f'标题 {level}',
                                  f'{level}级标题'], f'Heading{level}')
        if style is not None:
            _set_style_format(style, _SZ_XIAO4, _LINE_1_5, page_break=False,
                              major=True, bold=True, zero_spacing=True,
                              no_italic=True, center=True)
            # 图表标题用的 8/9 级样式不能再「使用前隐藏」，否则样式库里找不到
            _show_style_in_gallery(style)
            if level == 8:
                # 图题在图片下方，取消「与下段同页」避免把图挤到下一页
                _disable_keep_with_next(style)

    no_spacing = _find_style(doc, ['No Spacing'], 'NoSpacing')
    if no_spacing is not None:
        _set_style_format(no_spacing, _SZ_WUHAO, _LINE_1, page_break=False,
                          major=False, no_italic=True)


def _link_default_fonts_to_theme(doc):
    """让默认字体跟随主题，字号行距与 normalize_docx 一致（小四、1.5 倍行距）"""
    styles_elem = doc.styles.element
    doc_defaults = styles_elem.find(qn('w:docDefaults'))
    if doc_defaults is None:
        doc_defaults = OxmlElement('w:docDefaults')
        styles_elem.insert(0, doc_defaults)

    rpr_default = doc_defaults.find(qn('w:rPrDefault'))
    if rpr_default is None:
        rpr_default = OxmlElement('w:rPrDefault')
        doc_defaults.append(rpr_default)

    rpr = rpr_default.find(qn('w:rPr'))
    if rpr is None:
        rpr = OxmlElement('w:rPr')
        rpr_default.append(rpr)

    ppr_default = doc_defaults.find(qn('w:pPrDefault'))
    if ppr_default is None:
        ppr_default = OxmlElement('w:pPrDefault')
        doc_defaults.append(ppr_default)
    ppr = ppr_default.find(qn('w:pPr'))
    if ppr is None:
        ppr = OxmlElement('w:pPr')
        ppr_default.append(ppr)
    spacing = ppr.get_or_add_spacing()
    spacing.set(qn('w:line'), _LINE_1_5)
    spacing.set(qn('w:lineRule'), 'auto')
    # docDefaults 自带 10 磅段后间距（w:after=200），这里清掉，避免正文继承
    spacing.set(qn('w:before'), '0')
    spacing.set(qn('w:after'), '0')

    _set_theme_rfonts(rpr, major=False)

    sz = rpr.find(qn('w:sz'))
    if sz is None:
        sz = OxmlElement('w:sz')
        rpr.append(sz)
    sz.set(qn('w:val'), _SZ_XIAO4)
    sz_cs = rpr.find(qn('w:szCs'))
    if sz_cs is None:
        sz_cs = OxmlElement('w:szCs')
        rpr.append(sz_cs)
    sz_cs.set(qn('w:val'), _SZ_XIAO4)

    lang = rpr.find(qn('w:lang'))
    if lang is None:
        lang = OxmlElement('w:lang')
        rpr.append(lang)
    lang.set(qn('w:val'), 'en-US')
    lang.set(qn('w:eastAsia'), 'zh-CN')
    lang.set(qn('w:bidi'), 'ar-SA')

    _config_theme(doc)


def _config_theme(doc):
    """把主题字体方案设为：标题=黑体/Times New Roman，正文=宋体/Times New Roman

    与 normalize_docx._config_theme 一致，同时保留 settings.xml 里的
    东亚语言设置（themeFontLang）。
    """
    _set_theme_font_lang(doc)

    theme_part = None
    for rel in doc.part.rels.values():
        if 'theme' in rel.reltype:
            theme_part = rel.target_part
            break
    if theme_part is None:
        return

    from lxml import etree
    root = etree.fromstring(theme_part.blob)
    font_scheme = root.find('.//' + qn('a:fontScheme'))
    if font_scheme is None:
        return

    major = font_scheme.find('.//' + qn('a:majorFont'))
    minor = font_scheme.find('.//' + qn('a:minorFont'))

    if major is not None:
        _set_theme_fonts(major, _MAJOR_LATIN, _MAJOR_EA)
    if minor is not None:
        _set_theme_fonts(minor, _MINOR_LATIN, _MINOR_EA)

    new_blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8',
                              standalone=True)
    theme_part._blob = new_blob


def _set_theme_fonts(node, latin_face, ea_face):
    """设置 fontScheme 中拉丁字体与中文（Hans）字体的字体名"""
    from lxml import etree
    latin = node.find(qn('a:latin'))
    if latin is None:
        latin = etree.SubElement(node, qn('a:latin'))
    latin.set('typeface', latin_face)

    for f in node.findall(qn('a:font')):
        if f.get('script') == 'Hans':
            f.set('typeface', ea_face)
            return
    hans = etree.SubElement(node, qn('a:font'))
    hans.set('script', 'Hans')
    hans.set('typeface', ea_face)


def _set_theme_font_lang(doc):
    """把 settings.xml 的 themeFontLang 东亚语言设为 zh-CN"""
    settings = doc.settings.element
    tfl = settings.find(qn('w:themeFontLang'))
    if tfl is None:
        tfl = OxmlElement('w:themeFontLang')
        math_pr = settings.find(qn('m:mathPr'))
        if math_pr is not None:
            math_pr.addnext(tfl)
        else:
            settings.append(tfl)
    tfl.set(qn('w:val'), 'en-US')
    tfl.set(qn('w:eastAsia'), 'zh-CN')


# ══════════════════════════════════════════════════════════════════
# LaTeX → OMML（公式）
#
# docx2md 把 Word 公式转成 LaTeX（块级 $$…$$、行内 $…$），这里再转回
# OMML，让 round-trip 后仍是可编辑的 Word 公式而不是纯文本。
# 只覆盖 docx2md 会输出的那部分语法；解析不了就退回原始文本，绝不丢内容。
# ══════════════════════════════════════════════════════════════════

MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'


def _mtag(name):
    return f'{{{MATH_NS}}}{name}'


_LATEX_SYMBOLS = {
    r'\times': '×', r'\cdot': '⋅', r'\div': '÷', r'\pm': '±', r'\mp': '∓',
    r'\leq': '≤', r'\le': '≤', r'\geq': '≥', r'\ge': '≥',
    r'\leqslant': '≤', r'\geqslant': '≥',
    r'\neq': '≠', r'\approx': '≈', r'\sim': '∼', r'\propto': '∝',
    r'\alpha': 'α', r'\beta': 'β', r'\gamma': 'γ', r'\delta': 'δ',
    r'\varepsilon': 'ε', r'\mu': 'μ', r'\sigma': 'σ', r'\tau': 'τ',
    r'\theta': 'θ', r'\lambda': 'λ', r'\xi': 'ξ', r'\pi': 'π',
    r'\rho': 'ρ', r'\psi': 'ψ', r'\phi': 'φ', r'\omega': 'ω',
    r'\eta': 'η', r'\nu': 'ν', r'\zeta': 'ζ', r'\kappa': 'κ',
    r'\Delta': 'Δ', r'\Omega': 'Ω', r'\Phi': 'Φ',
    r'\infty': '∞', r'\partial': '∂', r'\prime': '′', r'\circ': '°',
    r'\ldots': '…', r'\cdots': '⋯', r'\backslash': '\\',
    r'\lbrace': '{', r'\rbrace': '}', r'\{': '{', r'\}': '}',
    r'\,': ' ', r'\;': ' ', r'\ ': ' ', r'\quad': '　', r'\qquad': '　',
    r'\%': '%', r'\$': '$', r'\&': '&', r'\#': '#', r'\_': '_',
}
_LATEX_ACCENTS = {
    r'\hat': '̂', r'\bar': '̄', r'\tilde': '̃',
    r'\vec': '⃗', r'\dot': '̇', r'\ddot': '̈',
    r'\check': '̌', r'\breve': '̆',
}
_LATEX_NARY = {
    r'\sum': '∑', r'\prod': '∏', r'\coprod': '∐',
    r'\int': '∫', r'\iint': '∬', r'\iiint': '∭', r'\oint': '∮',
}
_LATEX_DELIMS = {
    '(': '(', '[': '[', '{': '{', '|': '|', '.': '',
    r'\langle': '⟨', r'\rangle': '⟩', r'\|': '‖',
}
_TEXT_STYLE_COMMANDS = {
    r'\text': 'nor', r'\mathrm': 'plain', r'\mathbf': 'bold',
    r'\mathit': None, r'\operatorname': 'plain', r'\textrm': 'nor',
    r'\textbf': 'bold',
}

_TOKEN_RE = re.compile(r"""
    (?P<cmd>\\[A-Za-z]+)
  | (?P<esc>\\.)
  | (?P<word>[A-Za-z]+)
  | (?P<num>\d+(?:\.\d+)?)
  | (?P<open>\{)   | (?P<close>\})
  | (?P<lbrack>\[) | (?P<rbrack>\])
  | (?P<sub>_)    | (?P<sup>\^)
  | (?P<amp>&)
  | (?P<other>.)
""", re.X)


class _LatexParser:
    """把 docx2md 生成的 LaTeX 子集解析成语法树"""

    def __init__(self, latex):
        self.tokens = [(m.lastgroup, m.group()) for m in _TOKEN_RE.finditer(latex)]
        # \limits / \nolimits 只影响上下限排在下标位还是正下方，而 OMML 的
        # naryPr/limLoc 一律写 undOvr（见 _to_omml 的 nary 分支），语义上等价。
        # 直接丢掉这两个 token：否则 \sum 的上下限循环会在 \limits 处 break，
        # 后面的 _{i=1} 找不到宿主基座，下标会被当成普通文字（\sum\limits i=1^{n}）。
        self.tokens = [t for t in self.tokens
                       if not (t[0] == 'cmd' and t[1] in (r'\limits', r'\nolimits'))]
        self.pos = 0
        self._drop_space = False

    def peek(self):
        return self.tokens[self.pos] if self.pos < len(self.tokens) else (None, None)

    def take(self):
        kind, val = self.peek()
        self.pos += 1
        return kind, val

    def parse(self):
        return self.parse_expr()

    def parse_expr(self, stop_at_rbrack=False):
        nodes = []
        while True:
            kind, val = self.peek()
            if kind is None or kind == 'close':
                break
            # 右方括号默认不是终止符：它只是公式里的普通定界符（[σ]、[0,1]、[kN·m]）。
            # 只有 \sqrt[3]{x} 这类「可选参数」场景才需要以 ] 收尾，由调用方传
            # stop_at_rbrack=True 显式要求，否则 ] 之后的内容会被整段丢掉。
            if stop_at_rbrack and kind == 'rbrack':
                break
            if kind == 'cmd' and val in (r'\right', r'\end'):
                break
            # 符号宏（\times \sigma …）后面紧跟的空格不必保留，
            # 否则再转回 LaTeX 时会出现多余空格；
            # 但空格后面跟着上/下标时必须留给 parse_scripted，否则会拆散「基+标」
            if (kind == 'other' and val == ' ' and self._drop_space
                    and not self._script_follows()):
                self.take()
                continue
            self._drop_space = False
            node = self.parse_scripted()
            if node is not None:
                nodes.append(node)
        return nodes

    def _script_follows(self) -> bool:
        """跳过空格后是否是上标/下标标记"""
        i = self.pos
        while i < len(self.tokens) and self.tokens[i] == ('other', ' '):
            i += 1
        return i < len(self.tokens) and self.tokens[i][0] in ('sub', 'sup')

    def parse_scripted(self):
        kind0, _ = self.peek()
        if kind0 in ('sub', 'sup'):
            # 行首的 ^{5} / _{i}：没有基座的上下标也要保留。docx2md 对空基座
            # 的上标就是这么输出的（图例编号「⁵—砾石层」），丢掉标记等于丢字
            base = ('group', [])
        else:
            base = self.parse_atom()
            if base is None:
                return None
        sub = sup = None
        while True:
            kind, val = self.peek()
            if kind == 'other' and val == ' ' and self._script_follows():
                self.take()  # 吃掉「基 空格 上标」中间的空格，保持关联
                continue
            if kind == 'sub':
                self.take()
                sub = self.parse_group()
            elif kind == 'sup':
                self.take()
                sup = self.parse_group()
            else:
                break
        if sub is None and sup is None:
            return base
        if sub is not None and sup is not None:
            return ('subsup', base, sub, sup)
        if sub is not None:
            return ('sub', base, sub)
        return ('sup', base, sup)

    def parse_group(self):
        kind, val = self.peek()
        if kind == 'open':
            self.take()
            nodes = self.parse_expr()
            if self.peek()[0] == 'close':
                self.take()
            return nodes
        node = self.parse_atom()
        return [node] if node is not None else []

    def parse_atom(self):
        kind, val = self.take()
        if kind is None or kind in ('close', 'sub', 'sup'):
            return None
        if kind == 'open':
            nodes = self.parse_expr()
            if self.peek()[0] == 'close':
                self.take()
            return ('group', nodes)
        if kind == 'cmd':
            return self.parse_command(val)
        if kind in ('lbrack', 'rbrack'):
            # 方括号在 OMML 里没有独立节点，写成普通文字即可（与 (a+b) 一致）；
            # 之前落到末尾的 return None，直接把 [ 和 ] 吃掉了
            return ('text', '[' if kind == 'lbrack' else ']', None)
        if kind == 'esc':
            return ('text', _LATEX_SYMBOLS.get(val, val[1:]), None)
        if kind == 'amp':
            return None
        if kind in ('word', 'num', 'other'):
            return ('text', val, None)
        return None

    def parse_command(self, name):
        if name == r'\frac':
            num = self.parse_group()
            den = self.parse_group()
            return ('frac', num, den)
        if name == r'\sqrt':
            deg = None
            if self.peek()[0] == 'lbrack':
                self.take()
                deg = self.parse_expr(stop_at_rbrack=True)
                if self.peek()[0] == 'rbrack':
                    self.take()
            return ('rad', deg, self.parse_group())
        if name == r'\left':
            beg = self._read_delim()
            body = self.parse_expr()
            end = ''
            if self.peek() == ('cmd', r'\right'):
                self.take()
                end = self._read_delim()
            return ('delim', beg, body, end)
        if name in _TEXT_STYLE_COMMANDS:
            style = _TEXT_STYLE_COMMANDS[name]
            return ('text', _plain_text(self.parse_group()), style)
        if name in _LATEX_ACCENTS:
            return ('acc', _LATEX_ACCENTS[name], self.parse_group())
        if name in (r'\overline', r'\underline'):
            pos = 'top' if name == r'\overline' else 'bot'
            return ('bar', pos, self.parse_group())
        if name in (r'\underbrace', r'\overbrace'):
            chr_ = '⏟' if name == r'\underbrace' else '⏞'
            body = self.parse_group()
            sub = None
            if self.peek()[0] == 'sub':
                self.take()
                sub = self.parse_group()
            return ('groupchr', chr_, body, sub)
        if name == r'\begin':
            return self.parse_env()
        if name in _LATEX_NARY:
            sub = sup = None
            while True:
                kind, val = self.peek()
                if kind == 'sub':
                    self.take()
                    sub = self.parse_group()
                elif kind == 'sup':
                    self.take()
                    sup = self.parse_group()
                else:
                    break
            return ('nary', _LATEX_NARY[name], sub, sup)
        if name in _LATEX_SYMBOLS:
            value = _LATEX_SYMBOLS[name]
            if value.strip():
                self._drop_space = True
            return ('text', value, None)
        # 未知命令：保留字母本身，尽量不丢内容
        return ('text', name[1:], None)

    def _read_delim(self):
        kind, val = self.take()
        if kind in ('other', 'esc', 'lbrack', 'rbrack'):
            return _LATEX_DELIMS.get(val, val)
        if kind == 'cmd':
            return _LATEX_DELIMS.get(val, val[1:])
        return ''

    def _read_env_name(self):
        """读取 {name} 形式的 begin/end 参数名"""
        if self.peek()[0] == 'open':
            self.take()
            kind, val = self.take()
            if self.peek()[0] == 'close':
                self.take()
            return val if kind == 'word' else ''
        kind, val = self.take()
        return val if kind == 'word' else ''

    def parse_env(self):
        env = self._read_env_name()
        # array 环境的列格式 {l} 是排版参数，不是单元格内容，跳过后再读行
        if (env or '').lower() == 'array' and self.peek()[0] == 'open':
            self.take()
            depth = 1
            while depth and self.peek()[0] is not None:
                kind, _ = self.take()
                if kind == 'open':
                    depth += 1
                elif kind == 'close':
                    depth -= 1
        # rows: 行 → 单元格 → 节点。& 分列、\\ 换行，两者都必须真的切分：
        # 之前 & 只是被 take() 丢掉，整行节点挤在一个列表里，_m_env 又把这个
        # 列表当成「单元格列表」遍历，于是每个节点变成一个空 <m:e/>，
        # 矩阵内容整块丢失（\begin{pmatrix}a&b\\c&d\end{pmatrix} 转出满天飞的空格子）
        rows, cur, cell = [], [], []
        while True:
            kind, val = self.peek()
            if kind is None:
                break
            if kind == 'cmd' and val == r'\end':
                self.take()
                self._read_env_name()
                break
            if kind == 'close':
                self.take()
                continue
            if kind == 'amp':
                self.take()
                cur.append(cell)
                cell = []
                continue
            if kind == 'esc' and val == '\\\\':
                self.take()
                cur.append(cell)
                cell = []
                rows.append(cur)
                cur = []
                continue
            node = self.parse_scripted()
            if node is not None:
                cell.append(node)
        cur.append(cell)
        # 末尾的 \\ 会多出一行只有一个空单元格，丢掉它，避免矩阵多出空行；
        # 单元格可能是「纯空白节点」（\end 前的空格被词法成文字节点），
        # 所以按纯空白判断，不能只看列表是否为空
        if rows and len(cur) == 1 and all(
                n[0] == 'text' and not n[1].strip() for n in cur[0]):
            return ('env', env, rows)
        rows.append(cur)
        return ('env', env, rows)


def _plain_text(nodes):
    """取出节点里的纯文本（用于 \\text / \\mathrm）"""
    out = []
    for node in nodes or []:
        if node is None:
            continue
        kind = node[0]
        if kind == 'text':
            out.append(node[1])
        elif kind == 'group':
            out.append(_plain_text(node[1]))
        elif kind == 'sub':
            out.append(_plain_text(node[1]))
        elif kind == 'sup':
            out.append(_plain_text(node[1]))
        elif kind == 'subsup':
            out.append(_plain_text(node[1]))
        elif kind == 'frac':
            out.append(_plain_text(node[1]))
            out.append(_plain_text(node[2]))
    return ''.join(out)


def _m_run(text, style=None):
    """<m:r>：公式里的文字"""
    from lxml import etree
    run = etree.Element(_mtag('r'))
    if style:
        rpr = etree.SubElement(run, _mtag('rPr'))
        if style == 'nor':
            etree.SubElement(rpr, _mtag('nor'))
        elif style == 'plain':
            sty = etree.SubElement(rpr, _mtag('sty'))
            sty.set(_mtag('val'), 'p')
        elif style == 'bold':
            sty = etree.SubElement(rpr, _mtag('sty'))
            sty.set(_mtag('val'), 'b')
    node = etree.SubElement(run, _mtag('t'))
    node.text = text
    return run


def _m_children(nodes):
    """把节点列表转成 OMML 元素列表"""
    out = []
    for node in nodes or []:
        if node is not None:
            out.extend(_m_node(node))
    return out


def _m_arg(tag, nodes):
    """<m:sub> / <m:sup> / <m:num> / <m:den> / <m:e> 等容器"""
    from lxml import etree
    arg = etree.Element(_mtag(tag))
    for child in _m_children(nodes):
        arg.append(child)
    return arg


def _m_wrap(tag, *args):
    """<m:f> / <m:sSub> … 由若干容器拼成的元素"""
    from lxml import etree
    el = etree.Element(_mtag(tag))
    for arg in args:
        el.append(arg)
    return el


def _m_node(node):
    from lxml import etree
    kind = node[0]

    if kind == 'text':
        return [_m_run(node[1], node[2])] if node[1] else []
    if kind == 'group':
        return _m_children(node[1])

    if kind == 'sub':
        return [_m_wrap('sSub', _m_arg('e', [node[1]]), _m_arg('sub', node[2]))]
    if kind == 'sup':
        return [_m_wrap('sSup', _m_arg('e', [node[1]]), _m_arg('sup', node[2]))]
    if kind == 'subsup':
        return [_m_wrap('sSubSup', _m_arg('e', [node[1]]),
                        _m_arg('sub', node[2]), _m_arg('sup', node[3]))]

    if kind == 'frac':
        return [_m_wrap('f', _m_arg('num', node[1]), _m_arg('den', node[2]))]

    if kind == 'rad':
        pr = etree.Element(_mtag('radPr'))
        hide = etree.SubElement(pr, _mtag('degHide'))
        hide.set(_mtag('val'), '0' if node[1] else '1')
        return [_m_wrap('rad', pr, _m_arg('deg', node[1]), _m_arg('e', node[2]))]

    if kind == 'delim':
        pr = etree.Element(_mtag('dPr'))
        beg = etree.SubElement(pr, _mtag('begChr'))
        beg.set(_mtag('val'), node[1])
        end = etree.SubElement(pr, _mtag('endChr'))
        end.set(_mtag('val'), node[3])
        return [_m_wrap('d', pr, _m_arg('e', node[2]))]

    if kind == 'nary':
        pr = etree.Element(_mtag('naryPr'))
        chr_ = etree.SubElement(pr, _mtag('chr'))
        chr_.set(_mtag('val'), node[1])
        lim = etree.SubElement(pr, _mtag('limLoc'))
        lim.set(_mtag('val'), 'undOvr')
        return [_m_wrap('nary', pr, _m_arg('sub', node[2]),
                        _m_arg('sup', node[3]), _m_arg('e', []))]

    if kind == 'acc':
        pr = etree.Element(_mtag('accPr'))
        chr_ = etree.SubElement(pr, _mtag('chr'))
        chr_.set(_mtag('val'), node[1])
        return [_m_wrap('acc', pr, _m_arg('e', node[2]))]

    if kind == 'bar':
        pr = etree.Element(_mtag('barPr'))
        pos = etree.SubElement(pr, _mtag('pos'))
        pos.set(_mtag('val'), node[1])
        return [_m_wrap('bar', pr, _m_arg('e', node[2]))]

    if kind == 'groupchr':
        pr = etree.Element(_mtag('groupChrPr'))
        chr_ = etree.SubElement(pr, _mtag('chr'))
        chr_.set(_mtag('val'), node[1])
        pos = etree.SubElement(pr, _mtag('pos'))
        pos.set(_mtag('val'), 'bot' if node[1] == '⏟' else 'top')
        return [_m_wrap('groupChr', pr, _m_arg('e', node[2]),
                        _m_arg('sub', node[3] or []))]

    if kind == 'env':
        return _m_env(node[1], node[2])

    return []


# 矩阵环境的定界符。Word 里矩阵本身不带括号，靠外层 m:d 画出来；
# 不包这一层，pmatrix 转出来就是个没有括号的裸矩阵，数学含义会变。
_MATRIX_DELIMS = {
    'matrix': ('', ''),
    'pmatrix': ('(', ')'),
    'bmatrix': ('[', ']'),
    'Bmatrix': ('{', '}'),
    'vmatrix': ('|', '|'),
    'Vmatrix': ('‖', '‖'),
}


def _m_env(env, rows):
    """matrix / bmatrix / aligned / array 等环境"""
    from lxml import etree
    if (env or '').lower().startswith(('align', 'array', 'cases')):
        # eqArr 只有「行」没有「列」：把 & 分出来的单元格按顺序拼回一行
        arr = etree.Element(_mtag('eqArr'))
        for row in rows:
            arr.append(_m_arg('e', [node for cell in row for node in cell]))
        return [arr]
    matrix = etree.Element(_mtag('m'))
    for row in rows:
        mr = etree.SubElement(matrix, _mtag('mr'))
        for cell in row:
            mr.append(_m_arg('e', cell))

    beg, end = _MATRIX_DELIMS.get(env or '', ('', ''))
    if not beg and not end:
        return [matrix]
    d = etree.Element(_mtag('d'))
    dpr = etree.SubElement(d, _mtag('dPr'))
    # dPr 子元素顺序：begChr → sepChr → endChr → grow → shp
    etree.SubElement(dpr, _mtag('begChr')).set(_mtag('val'), beg)
    etree.SubElement(dpr, _mtag('endChr')).set(_mtag('val'), end)
    etree.SubElement(d, _mtag('e')).append(matrix)
    return [d]


def latex_to_omml(latex):
    """LaTeX 片段 → <m:oMath> 元素；无法解析时返回 None"""
    from lxml import etree
    latex = (latex or '').strip()
    if not latex:
        return None
    try:
        nodes = _LatexParser(latex).parse()
        if not nodes:
            return None
        omath = etree.Element(_mtag('oMath'))
        for child in _m_children(nodes):
            omath.append(child)
        return omath
    except Exception:
        return None


def add_inline_math(para, latex):
    """把行内公式写成 Word 公式；失败则退回原始 LaTeX 文本"""
    omath = latex_to_omml(latex)
    if omath is None:
        para.add_run(f'${latex}$')
        return False
    para._p.append(omath)
    return True


def add_display_math(para, latex):
    """把块级公式写成独立成行的 Word 公式"""
    from lxml import etree
    body = latex_to_omml(latex)
    if body is None:
        para.add_run(f'$${latex}$$')
        return False
    wrapper = etree.Element(_mtag('oMathPara'))
    wrapper.append(body)
    para._p.append(wrapper)
    return True


def _find_list_number_abstract_id(num_part):
    """找到 List Number 样式所引用的 abstractNumId"""
    w = qn('w:abstractNum')
    for abstract in num_part.element.findall(w):
        for lvl in abstract.findall(qn('w:lvl')):
            pstyle_elem = lvl.find(qn('w:pStyle'))
            if pstyle_elem is not None and pstyle_elem.get(qn('w:val')) == 'ListNumber':
                return abstract.get(qn('w:abstractNumId'))
    return None


def _add_num_override(num_part, num_id, start=1, ilvl=0, lvl_text=None):
    """新建一个 w:num，用 lvlOverride 指定该组有序列表的起始号与编号格式

    start 取该组第一项在 Markdown 里写的数字，这样 `2. 3. 4.` 这种
    被段落打断的续编号列表能原样还原，而不是一律从 1 重排。

    lvl_text 用于还原公文习惯的 `1)` 写法（List Number 样式默认是 `1.`），
    传 `%1)` 这样的格式串，不传则沿用样式自带的 `%1.`。
    """
    from lxml import etree
    abstract_id = _find_list_number_abstract_id(num_part)
    if abstract_id is None:
        return None
    num_elem = etree.SubElement(num_part.element, qn('w:num'))
    num_elem.set(qn('w:numId'), str(num_id))
    abstract_ref = etree.SubElement(num_elem, qn('w:abstractNumId'))
    abstract_ref.set(qn('w:val'), abstract_id)
    override = etree.SubElement(num_elem, qn('w:lvlOverride'))
    override.set(qn('w:ilvl'), str(ilvl))
    start_override = etree.SubElement(override, qn('w:startOverride'))
    start_override.set(qn('w:val'), str(start))
    if lvl_text:
        # lvlOverride 里的 w:lvl 会整体覆盖该级定义，子元素顺序必须按 schema 排
        lvl = etree.SubElement(override, qn('w:lvl'))
        lvl.set(qn('w:ilvl'), str(ilvl))
        etree.SubElement(lvl, qn('w:start')).set(qn('w:val'), str(start))
        etree.SubElement(lvl, qn('w:numFmt')).set(qn('w:val'), 'decimal')
        etree.SubElement(lvl, qn('w:lvlText')).set(qn('w:val'), lvl_text)
        etree.SubElement(lvl, qn('w:lvlJc')).set(qn('w:val'), 'left')
    return num_id


# 标题里常见的手写序号：1.1.1 / 1.1 / 1、/ 1) / 一、/ （一）/ 第一章
# 只去掉行首那一段；「2024 年」这类多位数年份不会被误删
_HEADING_NUMBER_RE = re.compile(
    r'^\s*(?:'
    # 第一章 / 第 3 节 / 第一部分：序号后面常跟冒号，一并吃掉
    r'第\s*[0-9一二三四五六七八九十百]+\s*(?:部分|章|节|篇)\s*[:：、.．,，]?\s*'
    # （一） / (2)：整段带括号的序号，括号里只能是数字或中文数字
    r'|[（(]\s*[0-9一二三四五六七八九十]{1,3}\s*[）)]\s*'
    # 1.1.1 / 1.1.1.1：三段以上，即使紧跟文字也按序号处理
    r'|[0-9]{1,2}(?:[.．][0-9]{1,2}){2,}[.．、,，:：]?\s*'
    # 1.1 / 3.2：两段，后面必须跟标点或空白，2.4GHz 这类小数不算序号
    r'|[0-9]{1,2}[.．][0-9]{1,2}(?:[.．、,，:：]\s*|\s+)'
    # 1. / 1、/ 1) / 1）：单级序号；点号后面不是数字才算序号，
    # 否则 2.4GHz 会被截成 4GHz、1.1 会被截成 1
    r'|[0-9]{1,2}[.．](?![0-9])\s*'
    r'|[0-9]{1,2}[、)）]\s*'
    # 一、 / 二) / 三.：顿号与右括号不会出现在数字里，中文数字也不会当小数
    r'|[一二三四五六七八九十百]{1,3}[、)）.．]\s*'
    # 1 概述：单级裸数字，后面必须有空白。docx2md 回读 Word 的单级自动
    # 编号时写的就是「1 概述」，这条不能删
    r'|[0-9]{1,2}\s+'
    r')'
)

# docx2md 把 Word 的 6～9 级标题都压成 Markdown 的 ######。普通 ###### 仍按
# 第 6 级处理（自动编号只做到第 5 级，第 6 级保留原文序号）；图题、表题则
# 靠文字前缀分别还原成 normalize_docx 使用的第 8、9 级标题。
_FIGURE_TABLE_HEADING_LEVELS = (
    ('图', 8),
    ('表', 9),
)
_HEADING_NUMBER_MAX_LEVEL = 5

# 图/表标题开头的自动编号：图 1.6-1 / 表 3.1-1（normalize_docx 的
# lvlText 是「图 %1.%2-%8」「表 %1.%2-%9」）
_FIGURE_TABLE_NUMBER_RE = re.compile(
    r'^\s*[图表]\s*[0-9]+(?:[.．][0-9]+)*\s*[-－—]\s*[0-9]+\s*'
)


def _strip_heading_number(text):
    """去掉标题文字开头的手写序号（1.1.1、第一章 这类）

    序号改由标题样式的多级列表自动生成；文字里再留一份就会出现
    「1.1.1 1.1.1 概况」。只匹配行首，且带小数的序号要求点号后面不是
    数字（多段还要求跟标点或空白），所以「2.4GHz」「3.5英寸」「2024 年」
    这类标题原样保留。整个标题只有序号时保留原文，不产出空标题。
    """
    stripped = _HEADING_NUMBER_RE.sub('', text, count=1).strip()
    return stripped or text.strip()


def _strip_figure_table_number(text):
    """去掉图/表标题开头的自动编号（图 1.6-1 / 表 3.1-1）

    这类编号由图/表标题样式的多级列表生成；docx2md 回读时会把编号补进
    文本，再次转换时文字里再留一份就会出现「图 1.6-1 图 1.6-1 …」。
    整个标题只有编号时保留原文，不产出空标题。
    """
    stripped = _FIGURE_TABLE_NUMBER_RE.sub('', text, count=1).strip()
    return stripped or text.strip()


def _heading_style(doc, level):
    """取第 level 级标题样式：内置名优先，样式名被本地化时按 styleId 兜底"""
    for name in (f'Heading {level}', f'标题 {level}', f'{level}级标题'):
        try:
            style = doc.styles[name]
        except KeyError:
            continue
        if style.type == WD_STYLE_TYPE.PARAGRAPH:
            return style
    for style in doc.styles:
        if style.type != WD_STYLE_TYPE.PARAGRAPH:
            continue
        if style.style_id == f'Heading{level}':
            return style
    return None


def _apply_heading_numbering(doc):
    """给 Heading 1～5 与 8/9 样式套用同一个多级列表，序号交给 Word 自动生成

    与 normalize_docx 保持一致：1～5 级 lvlText 为 %1 / %1.%2 / … /
    %1.%2.%3.%4.%5；8 级是图号「图 %1.%2-%8」，9 级是表号
    「表 %1.%2-%9」，两者都随二级章节重置（w:lvlRestart=2）。用
    w:pStyle 把每个编号级别绑到对应的标题样式，编号写在样式上而不是
    段落上，用户在 Word 里新加的同级标题也会自动接上序号。

    第 6/7 级不参与：md 的 ###### 对应 Word 6～9 级，普通 ###### 无法确定
    是 6 还是 7 级，强行编号会让本来没有序号的标题冒出「1.1.1.1.1.1」。
    图题、表题分别映射到 8/9 级，所以它们可以安全地参与图表编号。
    """
    try:
        numbering = doc.part.numbering_part.element
    except Exception:
        print('警告: 文档没有编号定义部件，无法给标题套用多级列表',
              file=sys.stderr)
        return False

    # abstractNumId / numId 要避开正文有序列表已经占用的编号（它们从 10 起）
    used_abstract = {e.get(qn('w:abstractNumId'))
                     for e in numbering.findall(qn('w:abstractNum'))}
    used_num = {e.get(qn('w:numId'))
                for e in numbering.findall(qn('w:num'))}
    abstract_id = next((str(i) for i in range(900, 1000)
                        if str(i) not in used_abstract), None)
    num_id = next((str(i) for i in range(900, 1000)
                   if str(i) not in used_num), None)
    if abstract_id is None or num_id is None:
        print('警告: 编号定义已用满，无法给标题套用多级列表', file=sys.stderr)
        return False

    abstract = OxmlElement('w:abstractNum')
    abstract.set(qn('w:abstractNumId'), abstract_id)

    # 样式一次解析到底：缺某一级就停在那儿，不要让 lvlText 引用不存在的级别
    # （比如缺 3 级时 4 级的 %1.%2.%3.%4 里 %3 没有定义，Word 会显示异常）
    styles = {}
    for level in range(1, _HEADING_NUMBER_MAX_LEVEL + 1):
        style = _heading_style(doc, level)
        if style is None:
            break
        styles[level] = style
    if not styles:
        print('警告: 文档里没有可编号的标题样式，无法套用多级列表',
              file=sys.stderr)
        return False

    # 图/表号的 lvlText 引用 %1.%2，至少要有 1、2 级标题才挂得上
    if 1 in styles and 2 in styles:
        for level in (8, 9):
            style = _heading_style(doc, level)
            if style is not None:
                styles[level] = style

    # w:lvl 必须排在 multiLevelType 之后，这里按 schema 顺序逐个 append
    multi_type = OxmlElement('w:multiLevelType')
    multi_type.set(qn('w:val'), 'multilevel')
    abstract.append(multi_type)

    for level, style in styles.items():
        lvl = OxmlElement('w:lvl')
        lvl.set(qn('w:ilvl'), str(level - 1))
        start = OxmlElement('w:start')
        start.set(qn('w:val'), '1')
        lvl.append(start)
        fmt = OxmlElement('w:numFmt')
        fmt.set(qn('w:val'), 'decimal')
        lvl.append(fmt)
        if level in (8, 9):
            # 图/表号随二级章节重置，与 normalize_docx 一致
            restart = OxmlElement('w:lvlRestart')
            restart.set(qn('w:val'), '2')
            lvl.append(restart)
        pstyle = OxmlElement('w:pStyle')
        pstyle.set(qn('w:val'), style.style_id)
        lvl.append(pstyle)
        # 用空格而不是默认的制表符分隔序号与标题，标题不会跳到制表位
        suff = OxmlElement('w:suff')
        suff.set(qn('w:val'), 'space')
        lvl.append(suff)
        lvl_text = OxmlElement('w:lvlText')
        if level == 8:
            text = '图 %1.%2-%8'
        elif level == 9:
            text = '表 %1.%2-%9'
        else:
            text = '.'.join(f'%{n}' for n in range(1, level + 1))
        lvl_text.set(qn('w:val'), text)
        lvl.append(lvl_text)
        jc = OxmlElement('w:lvlJc')
        jc.set(qn('w:val'), 'left')
        lvl.append(jc)
        # 不写 w:ind：标题本身通常不缩进，让标题样式自己的缩进生效
        abstract.append(lvl)

    # schema 要求所有 w:abstractNum 排在 w:num 之前
    first_num = numbering.find(qn('w:num'))
    if first_num is not None:
        first_num.addprevious(abstract)
    else:
        numbering.append(abstract)

    num = OxmlElement('w:num')
    num.set(qn('w:numId'), num_id)
    abstract_ref = OxmlElement('w:abstractNumId')
    abstract_ref.set(qn('w:val'), abstract_id)
    num.append(abstract_ref)
    numbering.append(num)

    for level, style in styles.items():
        pPr = style.element.get_or_add_pPr()
        # get_or_add_numPr 会按 schema 把 w:numPr 插到正确位置
        numPr = pPr.get_or_add_numPr()
        numPr.get_or_add_ilvl().val = level - 1
        numPr.get_or_add_numId().val = int(num_id)
    return True


def _cancel_style_color_overrides(doc):
    """去掉 python-docx 内置样式里写死的颜色，让样式跟随主题"""
    for s in doc.styles:
        if s.type != 1:
            continue
        rpr = s.element.find(qn('w:rPr'))
        if rpr is None:
            continue
        color = rpr.find(qn('w:color'))
        if color is not None:
            rpr.remove(color)


def _set_bottom_border(para):
    """分隔线（`---`）写成段落下边框，docx2md 回读时还原成 `---`

    早先用 50 个下划线字符模拟，回程就变成一串下划线正文：既不可逆，
    又会被读文档的 AI 当成真实内容。
    """
    pPr = para._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), 'auto')
    pbdr.append(bottom)
    # pPr 子元素顺序由 schema 规定，w:pBdr 必须排在 shd / tabs / spacing 之前
    pPr.insert_element_before(
        pbdr,
        'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
        'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN',
        'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind',
        'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc',
        'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap',
        'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr',
        'w:pPrChange',
    )


def _quote_paragraph(doc):
    """引用块用 Quote 样式，docx2md 才能还原成 `> `

    早先版本直接用默认段落，样式信息在回程里彻底丢失，`>` 不可逆。
    模板里没有 Quote 样式时退回普通段落（内容不丢，只是回程无 `>`）。
    """
    for name in ('Quote', 'Intense Quote'):
        try:
            return doc.add_paragraph(style=name)
        except KeyError:
            continue
    return doc.add_paragraph()


def _set_list_indent(para, level):
    """按列表层级设置缩进（level 从 1 开始）

    List Bullet / List Number 样式默认只给一级缩进，嵌套层级必须显式设置，
    否则 1、2、3 级在 Word 里看起来完全一样。
    """
    fmt = para.paragraph_format
    fmt.left_indent = Inches(0.25 * level)
    fmt.first_line_indent = Inches(-0.25)


def convert(md_path, heading_numbering=False):
    """将单个 markdown 文件转换为同目录同名的 docx

    heading_numbering 为真时给标题样式套用多级自动编号，并去掉标题文字里
    已有的手写序号（1.1.1 之类）。
    """
    global _BASE_DIR, _CONTENT_WIDTH
    _BASE_DIR = os.path.dirname(os.path.abspath(md_path))
    with open(md_path, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    doc = Document()
    # python-docx 默认模板是 Letter，这里统一改成 A4（210×297 mm）
    sec = doc.sections[0]
    sec.page_width = Mm(210)
    sec.page_height = Mm(297)
    _link_default_fonts_to_theme(doc)
    # 正文小四 1.5 倍行距、标题黑体加粗、1 级段前不分页、图表标题居中：
    # 与 normalize_docx 的样式设置保持一致
    _apply_style_formatting(doc)
    _cancel_style_color_overrides(doc)
    # 编号没真正挂上时不要删标题里的序号，否则两边都没有序号
    numbering_applied = (_apply_heading_numbering(doc)
                         if heading_numbering else False)
    try:
        sec = doc.sections[0]
        _CONTENT_WIDTH = int(sec.page_width - sec.left_margin - sec.right_margin)
    except Exception:
        _CONTENT_WIDTH = None

    in_code_block = False
    code_content = []
    list_level = 0
    ol_next_num_id = 10
    ol_group_active = False
    ol_current_num_id = None
    # 各层最近一个编号（分隔符, 数字）：相隔的段落间没有空行也能看出「新组」
    ol_last_marker = {}

    i = 0
    while i < len(lines):
        line = lines[i].rstrip('\n')

        if in_code_block:
            if line.strip().startswith('```'):
                para = doc.add_paragraph()
                _add_mono_run(para, '\n'.join(code_content))
                in_code_block = False
                code_content = []
                ol_group_active = False
            else:
                code_content.append(line)
            i += 1
            continue

        if line.strip().startswith('```'):
            in_code_block = True
            code_content = []
            i += 1
            continue

        # pdf2md 有时会把表格包在 ```html 围栏里；先按表格处理，别写成代码块
        if line.strip().lower() in ('```html', '```htm'):
            j = i + 1
            parts = []
            while j < len(lines) and lines[j].strip() != '```':
                parts.append(lines[j].rstrip('\n'))
                j += 1
            block = '\n'.join(parts)
            if j < len(lines) and '<table' in block.lower():
                if _add_html_table(doc, block) is not None:
                    list_level = 0
                    ol_group_active = False
                    i = j + 1
                    continue

        if not line.strip():
            list_level = 0
            ol_group_active = False
            i += 1
            continue

        if re.match(r'^[\-\*_]{3,}\s*$', line.strip()):
            para = doc.add_paragraph()
            _set_bottom_border(para)
            ol_group_active = False
            i += 1
            continue

        # HTML 表格：pdf2md 直接输出 <table><tr><td>…，可能跨多行
        if re.match(r'^\s*<table\b', line, re.IGNORECASE):
            block, next_i = _collect_html_table(lines, i)
            if block is not None and _add_html_table(doc, block) is not None:
                list_level = 0
                ol_group_active = False
                i = next_i
                continue

        heading_match = re.match(r'^(#{1,6})\s+(.+)$', line)
        if heading_match:
            level = len(heading_match.group(1))
            text = heading_match.group(2).strip()
            # docx2md 把 6～9 级标题都写成 ######，图示/表题按文字前缀还原
            # 成 Word 的 8/9 级，普通 ###### 仍按 6 级处理
            doc_level = level
            if level == 6:
                for prefix, mapped_level in _FIGURE_TABLE_HEADING_LEVELS:
                    if text.startswith(prefix):
                        doc_level = mapped_level
                        break
            if numbering_applied:
                if level <= _HEADING_NUMBER_MAX_LEVEL:
                    text = _strip_heading_number(text)
                elif doc_level in (8, 9):
                    text = _strip_figure_table_number(text)
            para = doc.add_heading(level=doc_level)
            _add_formatted_text(para, text)
            list_level = 0
            ol_group_active = False
            i += 1
            continue

        # 块级公式 $$...$$：同一行写完，或者独占一行开头、后面再用 $$ 收尾
        stripped = line.strip()
        if stripped.startswith('$$') and not (len(stripped) > 2
                                              and stripped.endswith('$$')):
            first = stripped[2:].strip()
            parts = [first] if first else []
            j = i + 1
            closed = False
            while j < len(lines):
                s = lines[j].strip()
                if s == '$$':
                    closed = True
                    j += 1
                    break
                if s.endswith('$$') and not s.startswith('$$'):
                    parts.append(s[:-2].strip())
                    closed = True
                    j += 1
                    break
                parts.append(s)
                j += 1
            if closed:
                para = doc.add_paragraph()
                add_display_math(para, ' '.join(p for p in parts if p))
                list_level = 0
                ol_group_active = False
                i = j
                continue

        # 同一行写完的 $$...$$
        display_match = re.match(r'^\$\$(.+)\$\$\s*$', stripped)
        if display_match:
            para = doc.add_paragraph()
            add_display_math(para, display_match.group(1))
            list_level = 0
            ol_group_active = False
            i += 1
            continue

        bq_match = re.match(r'^>\s?(.*)$', line)
        if bq_match:
            # 逐行成段：docx2md 里每条引用就是一个独立段落（图注、条文引用），
            # 合并成一个段落会让往返不可逆（两条图注会粘成一段）
            para = _quote_paragraph(doc)
            _add_formatted_text(para, bq_match.group(1).strip())
            list_level = 0
            ol_group_active = False
            i += 1
            continue

        ul_match = re.match(r'^(\s*)([-*+])\s+(.+)$', line)
        if ul_match:
            # Tab 按 4 个空格算；Word 最多 9 级列表
            indent = len(ul_match.group(1).expandtabs(4))
            content = ul_match.group(3)
            new_level = min(indent // 2 + 1, 9)

            while list_level > new_level:
                list_level -= 1
            while list_level < new_level:
                list_level += 1

            para = doc.add_paragraph(style='List Bullet')
            _set_list_indent(para, new_level)
            _add_formatted_text(para, content)
            ol_group_active = False
            i += 1
            continue

        ol_match = re.match(r'^(\s*)(\d+)([.)])\s+(.+)$', line)
        if ol_match:
            # Tab 按 4 个空格算；Word 最多 9 级列表
            indent = len(ol_match.group(1).expandtabs(4))
            marker_num = int(ol_match.group(2))
            content = ol_match.group(4)
            new_level = min(indent // 2 + 1, 9)

            while list_level > new_level:
                list_level -= 1
            while list_level < new_level:
                list_level += 1

            if not ol_group_active:
                # 模板里没有 List Number 的编号定义时会失败，这时只能退回样式自带的编号
                # 起始号取本组第一项写的数字：被段落打断的续编号列表（2. 3. 4.）能原样还原
                # 分隔符是 `)` 时改写该级编号格式，公文里的「1) 2) 3)」才不会退化成「1. 2. 3.」
                sep = ol_match.group(3)
                lvl_text = f'%{new_level})' if sep == ')' else None
                ol_current_num_id = _add_num_override(doc.part.numbering_part,
                                                      ol_next_num_id,
                                                      start=marker_num,
                                                      ilvl=new_level - 1,
                                                      lvl_text=lvl_text)
                if ol_current_num_id is None:
                    print("警告: 文档里没有 List Number 的编号定义，"
                          "有序列表无法按原起始号编号", file=sys.stderr)
                ol_next_num_id += 1
                ol_group_active = True
            else:
                # 组没有断开（中间没有空行/段落）时也不能闭着眼续下去：
                # docx2md 在相邻段落之间不写空行，两个编号组背靠背时（2. 3. 接
                # 1) 2)）只能靠标记本身分辨。按 CommonMark 规则处理：
                # 同一列表里分隔符变化本来就会中断列表；同层序号回落也说明
                # 新组开始（Word 的同一组序号只会递增）。该层标记在当前组里
                # 首次出现（嵌套子列表开头）则仍属当前组，不另起。
                sep = ol_match.group(3)
                prev_marker = ol_last_marker.get(new_level)
                if (prev_marker is not None
                        and (prev_marker[0] != sep or marker_num <= prev_marker[1])):
                    lvl_text = f'%{new_level})' if sep == ')' else None
                    ol_current_num_id = _add_num_override(doc.part.numbering_part,
                                                          ol_next_num_id,
                                                          start=marker_num,
                                                          ilvl=new_level - 1,
                                                          lvl_text=lvl_text)
                    if ol_current_num_id is None:
                        print("警告: 文档里没有 List Number 的编号定义，"
                              "有序列表无法按原起始号编号", file=sys.stderr)
                    ol_next_num_id += 1
            ol_last_marker[new_level] = (sep, marker_num)

            para = doc.add_paragraph(style='List Number')
            _set_list_indent(para, new_level)
            if ol_current_num_id is not None:
                pPr = para._p.get_or_add_pPr()
                # 用 get_or_add_numPr 而不是 insert(0, …)：w:pPr 里 w:pStyle 必须排在
                # w:numPr 前面，直接插到最前面会写出不符合 OOXML 顺序的文档
                numPr = pPr.get_or_add_numPr()
                for child in list(numPr):
                    numPr.remove(child)
                ilvl = OxmlElement('w:ilvl')
                # 嵌套有序列表要用对应的编号级别，否则所有层级都会显示 1. 2. 3.
                ilvl.set(qn('w:val'), str(new_level - 1))
                numId_elem = OxmlElement('w:numId')
                numId_elem.set(qn('w:val'), str(ol_current_num_id))
                numPr.append(ilvl)
                numPr.append(numId_elem)
            _add_formatted_text(para, content)
            i += 1
            continue

        if '|' in line and i + 1 < len(lines) and re.match(r'^[\s|:\-]+$', lines[i + 1]):
            # 分隔行不一定带竖线（GFM 允许 `--- ---`），所以表头与分隔行单独吃掉；
            # 数据行按「非空且含竖线」收集，与 GFM 一致：紧跟表格的含竖线文本也算表行
            headers = _split_table_row(line.strip())
            i += 2
            rows = []
            while i < len(lines) and lines[i].strip() and '|' in lines[i]:
                rows.append(_split_table_row(lines[i].strip()))
                i += 1

            if headers:
                # 数据行比表头宽时不丢内容：把表头补空到最宽的一行
                num_cols = max([len(headers)] + [len(r) for r in rows])
                if any(len(r) > len(headers) for r in rows):
                    print("警告: 表格数据行的列数多于表头，已把表头补空以保留内容",
                          file=sys.stderr)
                headers = headers + [''] * (num_cols - len(headers))

                table = doc.add_table(rows=1 + len(rows), cols=num_cols)
                table.style = 'Table Grid'

                for j, h in enumerate(headers):
                    _fill_table_cell(table.rows[0].cells[j], h, header=True)

                for r_idx, row in enumerate(rows):
                    for c_idx, cell_text in enumerate(row):
                        if c_idx < num_cols:
                            _fill_table_cell(table.rows[r_idx + 1].cells[c_idx],
                                             cell_text)

                # 首行是表头：打上「重复标题行」，docx2md 回读时才能认成表头
                _mark_header_row(table, 0)

            list_level = 0
            ol_group_active = False
            continue

        para = doc.add_paragraph()
        _add_formatted_text(para, line.strip())
        ol_group_active = False
        i += 1

    out_path = os.path.splitext(md_path)[0] + '.docx'
    doc.save(out_path)
    print(f'已转换: {md_path} -> {out_path}')


def convert_dir(directory, heading_numbering=False):
    """转换指定目录下的所有 .md 文件"""
    md_files = sorted(glob.glob(os.path.join(directory, '*.md')))
    if not md_files:
        print(f'目录中没有 .md 文件: {directory}')
        return
    for md_path in md_files:
        convert(md_path, heading_numbering=heading_numbering)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(
        prog='md2docx',
        description='将 Markdown 文件转换为 Word (.docx)，输出同目录同名 .docx 文件')
    parser.add_argument('path', nargs='?',
                        help='.md 文件路径（与 -d 二选一）')
    parser.add_argument('-d', '--dir', action='store_true',
                        help='把 path 当作目录，转换其中所有 .md 文件')
    parser.add_argument('-n', '--heading-numbering', action='store_true',
                        help='给标题样式套用多级自动编号（1 / 1.1 / 1.1.1…，'
                             '8/9 级为图号/表号），并去掉标题文字里已有的序号；'
                             '普通 6 级标题不编号、保留原文序号')
    args = parser.parse_args()

    if not args.path:
        parser.print_help()
        sys.exit(1)

    if args.dir:
        if not os.path.isdir(args.path):
            print(f'错误: 目录不存在: {args.path}', file=sys.stderr)
            sys.exit(1)
        convert_dir(args.path, heading_numbering=args.heading_numbering)
    else:
        if not os.path.isfile(args.path):
            print(f'错误: 文件不存在: {args.path}', file=sys.stderr)
            sys.exit(1)
        convert(args.path, heading_numbering=args.heading_numbering)
