#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""docx2md — 将 Word (.docx) 文件转换为 Markdown 的单文件独立脚本

用法:
    python docx2md.py path/to/file.docx        转换单个文件
    python docx2md.py -d path/to/dir           转换目录下所有 .docx

转换结果写在与 docx 同一目录、文件名相同的 .md 文件。

支持: 多级标题、Word 自动编号、列表、表格（含合并单元格与多级表头）、
      超链接、加粗/斜体/删除线/上下标/下划线、文档属性与域、修订、OMML 公式（转 LaTeX）

依赖:
    pip install python-docx
    pip install Pillow   # 可选，WMF/EMF 矢量图栅格化成 PNG 用（Windows 上走 GDI）

"""

import argparse
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import NamedTuple, Optional

from docx import Document
from docx.oxml.ns import qn
from docx.styles import BabelFish
from docx.table import Table
from docx.text.paragraph import Paragraph


# ══════════════════════════════════════════════════════════════════
# Block 数据结构
# ══════════════════════════════════════════════════════════════════

@dataclass
class Block:
    """内容块，按文档顺序排列"""
    type: str  # "paragraph" / "table" / "html_table"
    text: str = ""
    headers: list = field(default_factory=list)
    rows: list = field(default_factory=list)
    html: str = ""  # html_table 的完整 <table>…</table> 文本
    numbered: bool = False  # 段落本身带编号（标题/列表），合并时不可与邻段粘连
    explicit_body: bool = False  # 显式声明为「正文」（outlineLvl >= 9），不可再按文字猜成标题


class InlineSeg(NamedTuple):
    """行内片段：文字 + 该片的格式

    vert 取 "sup"/"sub"（Word 的上标/下标，对应 md 里的 <sup>/<sub>）；
    underline 对应 <u>。这两项与加粗/斜体/删除线一样参与「相邻同格式合并」。
    """
    text: str
    bold: bool = False
    italic: bool = False
    strike: bool = False
    url: Optional[str] = None
    vert: str = ""
    underline: bool = False


# ══════════════════════════════════════════════════════════════════
# 图片导出
# ══════════════════════════════════════════════════════════════════
#
# docx 的图片存在包内 word/media/ 下，正文里只留一个 r:embed 关系 id。
# 早先版本遇到 w:drawing 只取文本框文字，图片整体消失且 md 里毫无痕迹，
# 读文档的 AI 会以为这一段本来就是空的。现在导出到 `<md名>_media/` 并
# 在原位写 `![](…/image1.png)`；convert() 无论 CLI 还是当库调用都会
# 配置输出目录，`<!-- image: image1.png -->` 注释只在绕过 convert()
# 直接调用 parse_docx/render 的场景出现，至少保留「此处有图」这个事实。
# WMF/EMF 是浏览器显示不了的矢量元文件（老式公式常存成这种），导出时栅格化
# 成同名 PNG，md 里也就引用 .png。优先交给 Word 渲染：Pillow/GDI 播放 MathType
# 公式时会因字体替换导致字形重叠错位，只有 Word 自己的排版和文档里一致。
_MEDIA = None
_CANVASES = None  # 画布 docPr id -> 整图 PNG 字节（由 _render_canvases 填）
_VML_NS = 'urn:schemas-microsoft-com:vml'
_CANVAS_NS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas'
_CANVAS_RASTER_DPI = 300

# 原图按物理尺寸存储，72 dpi 下往往只有几十像素宽，因此放大到可读
# 分辨率再栅格化，保证文字清晰。
_VECTOR_EXTS = {".wmf", ".emf"}
_WMF_RASTER_DPI = 300


class _MediaDir:
    """图片落盘器：懒建目录，同内容只写一次，重名时自动避让"""

    def __init__(self, directory: Path, rel_prefix: str):
        self.directory = directory
        self.rel_prefix = rel_prefix
        self.written = {}  # 文件名 -> 内容，用于去重与重名避让

    def save(self, name: str, blob: bytes) -> str:
        # 同名同内容直接复用；同名不同内容另起一个名字，避免相互覆盖
        if name in self.written:
            if self.written[name] == blob:
                return f"{self.rel_prefix}/{name}"
            stem, suffix = Path(name).stem, Path(name).suffix
            i = 2
            while f"{stem}-{i}{suffix}" in self.written:
                i += 1
            name = f"{stem}-{i}{suffix}"
        try:
            self.directory.mkdir(parents=True, exist_ok=True)
            (self.directory / name).write_bytes(blob)
            self.written[name] = blob
        except OSError as e:
            print(f"警告: 图片写入失败 {name}: {e}", file=sys.stderr)
            return ""
        return f"{self.rel_prefix}/{name}"


def _word_metafile_to_png(blob: bytes, name: str, size_pt=None):
    """用 Word 渲染 WMF/EMF 再栅格化成 PNG，返回 PNG 字节；不可用返回 None

    Pillow/GDI 播放老式 MathType 公式元文件时，Symbol 等字体替换会让字形重叠
    错位（公式内容与 Word 里看到的不一致）。Word 自己排版再导出 PDF，能逐字
    还原文档里的显示效果。size_pt 是文档里声明的显示尺寸 (宽pt, 高pt)，照它
    设置能保持和 Word 一样的视觉大小。需要 Windows + Word + pywin32 + PyMuPDF。
    """
    if sys.platform != "win32":
        return None
    tmpdir = None
    word = None
    try:
        import os
        import tempfile
        import pythoncom
        import win32com.client
        try:
            import pymupdf as fitz
        except ImportError:
            import fitz

        tmpdir = tempfile.mkdtemp(prefix="docx2md_wmf_")
        suffix = Path(name).suffix or ".wmf"
        src = os.path.join(tmpdir, "image" + suffix)
        pdf = os.path.join(tmpdir, "image.pdf")
        with open(src, "wb") as f:
            f.write(blob)

        pythoncom.CoInitialize()
        try:
            # DispatchEx 另起一个 Word 进程，Quit() 不会关掉用户已开的 Word
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Add()
            try:
                shape = doc.InlineShapes.AddPicture(src, False, True, doc.Content)
                if size_pt and size_pt[0] and size_pt[1]:
                    shape.Width, shape.Height = size_pt
                ps = doc.PageSetup
                ps.TopMargin = ps.BottomMargin = ps.LeftMargin = ps.RightMargin = 20
                doc.ExportAsFixedFormat(pdf, 17)  # wdExportFormatPDF
            finally:
                doc.Close(False)
        finally:
            if word is not None:
                word.Quit()
            pythoncom.CoUninitialize()

        pdfdoc = fitz.open(pdf)
        try:
            page = pdfdoc[0]
            # 取所有文字/图片/矢量块的并集做裁剪区，去掉页边空白
            rects = []
            for b in page.get_text("dict")["blocks"]:
                if b.get("type") == 1 and b.get("bbox"):
                    rects.append(fitz.Rect(b["bbox"]))
                for line in b.get("lines", []):
                    for span in line.get("spans", []):
                        rects.append(fitz.Rect(span["bbox"]))
            for d in page.get_drawings():  # 纯矢量元文件在 PDF 里没有文字块
                if d.get("rect"):
                    rects.append(fitz.Rect(d["rect"]))
            clip = rects[0] if rects else page.rect
            for r in rects[1:]:
                clip |= r
            clip = fitz.Rect(clip.x0 - 2, clip.y0 - 2, clip.x1 + 2, clip.y1 + 2)
            zoom = _WMF_RASTER_DPI / 72
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip, alpha=False)
            return pix.tobytes("png")
        finally:
            pdfdoc.close()
    except Exception as e:
        print(f"警告: Word 渲染矢量图失败 {name}: {e}", file=sys.stderr)
        return None
    finally:
        if tmpdir is not None:
            import shutil
            shutil.rmtree(tmpdir, ignore_errors=True)


def _render_canvases(docx_path: str) -> dict:
    """把文档里的 Word 绘图画布整体渲染成 PNG，返回 {docPr id: PNG 字节}

    画布里的图片和文字在 OOXML 里是并列的形状，逐个导出会把排版拆散。
    交给 Word 导出 PDF，再按画布在页面上的矩形裁剪，得到的整图与 Word 一致。
    没有画布、没有 Word 或渲染失败时返回空字典，调用方维持原来的逐个导出。
    """
    # 先扫 XML 快速判断有没有画布，没有就别启动 Word（动辄几秒）
    try:
        import zipfile
        with zipfile.ZipFile(docx_path) as z:
            has_canvas = False
            for n in z.namelist():
                if n.endswith('.xml') and n.startswith('word/'):
                    text = z.read(n).decode('utf-8', 'ignore')
                    if 'wordprocessingCanvas' in text or 'editas="canvas"' in text:
                        has_canvas = True
                        break
    except Exception:
        has_canvas = False
    if not has_canvas or sys.platform != "win32":
        return {}

    import os
    import re
    import shutil
    import tempfile
    import pythoncom
    import win32com.client
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz

    tmpdir = None
    word = None
    result = {}
    try:
        pythoncom.CoInitialize()
        try:
            # DispatchEx 另起一个 Word 进程，Quit() 不会关掉用户已开的 Word
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(os.path.abspath(docx_path), ReadOnly=True)
            try:
                boxes = []
                for i in range(1, doc.Shapes.Count + 1):
                    shp = doc.Shapes.Item(i)
                    if shp.Type != 20:  # msoCanvas：绘图画布
                        continue
                    m = re.search(r'(\d+)\s*$', shp.Name)
                    cid = int(m.group(1)) if m else i
                    # Left/Top 相对列/段落；Information(5)/(6) 给出锚点的页面坐标
                    x = (shp.Left if shp.RelativeHorizontalPosition == 1
                         else shp.Anchor.Information(5) + shp.Left)
                    y = (shp.Top if shp.RelativeVerticalPosition == 1
                         else shp.Anchor.Information(6) + shp.Top)
                    boxes.append((cid, shp.Anchor.Information(3),
                                  x, y, shp.Width, shp.Height))
                if not boxes:
                    return {}
                tmpdir = tempfile.mkdtemp(prefix="docx2md_canvas_")
                pdf = os.path.join(tmpdir, "doc.pdf")
                doc.ExportAsFixedFormat(pdf, 17)  # wdExportFormatPDF
            finally:
                doc.Close(False)
        finally:
            if word is not None:
                word.Quit()
            pythoncom.CoUninitialize()

        pdfdoc = fitz.open(pdf)
        try:
            zoom = _CANVAS_RASTER_DPI / 72
            for cid, pageno, x, y, w, h in boxes:
                page = pdfdoc[pageno - 1]
                clip = fitz.Rect(x, y, x + w, y + h) & page.rect
                if clip.is_empty:
                    continue
                pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom),
                                      clip=clip, alpha=False)
                result[cid] = pix.tobytes("png")
        finally:
            pdfdoc.close()
    except Exception as e:
        print(f"警告: 绘图画布渲染失败: {e}", file=sys.stderr)
        return {}
    finally:
        if tmpdir is not None:
            shutil.rmtree(tmpdir, ignore_errors=True)
    return result


def _rasterize_vector(blob: bytes, name: str, size_pt=None):
    """把 WMF/EMF 矢量元文件栅格化成 PNG，返回 (字节, 新文件名)；失败返回 None

    优先用 Word 渲染（和文档里显示一致），没有 Word 时退回 Pillow/GDI。
    两者都失败就返回 None，调用方退回写原始文件，不至于把转换流程弄崩。
    """
    png = _word_metafile_to_png(blob, name, size_pt)
    if png is None:
        try:
            import io
            from PIL import Image

            im = Image.open(io.BytesIO(blob))
            im.load(dpi=_WMF_RASTER_DPI)
            if im.mode not in ("RGB", "RGBA"):
                im = im.convert("RGBA" if "A" in im.getbands() else "RGB")
            buf = io.BytesIO()
            im.save(buf, format="PNG")
            png = buf.getvalue()
        except Exception as e:
            print(f"警告: 矢量图转 PNG 失败 {name}: {e}", file=sys.stderr)
            return None
    return png, str(Path(name).with_suffix(".png"))


def _media_ref(doc, rid: str, size_pt=None):
    """把一个图片关系 id 落成磁盘文件，返回 Markdown 里用的相对路径

    写盘失败或关系缺失时返回占位注释，调用方据此仍能在原文位置留下标记。
    WMF/EMF 会先栅格化成 PNG，否则 Markdown 查看器显示不了。
    size_pt 是文档声明的显示尺寸 (宽pt, 高pt)，传给 Word 渲染器保持原比例。
    """
    part = None
    try:
        part = doc.part.related_parts[rid]
    except (KeyError, AttributeError, TypeError):
        part = None
    name = ""
    blob = b""
    if part is not None:
        blob = getattr(part, "blob", b"") or b""
        partname = str(getattr(part, "partname", "") or "")
        name = partname.rsplit("/", 1)[-1]
    if not name:
        name = f"{rid}.png"
    if not blob:
        return f"<!-- image: {name} (missing) -->"
    # 矢量元文件浏览器显示不了，栅格化成 PNG；失败就退回原样写盘
    if Path(name).suffix.lower() in _VECTOR_EXTS:
        raster = _rasterize_vector(blob, name, size_pt)
        if raster is not None:
            blob, name = raster
    if _MEDIA is None:
        return f"<!-- image: {name} -->"
    rel = _MEDIA.save(name, blob)
    if not rel:
        return f"<!-- image: {name} (write failed) -->"
    return f"![]({rel})"


def _shape_size_pt(el):
    """从图片元素往上找声明的显示尺寸 (宽pt, 高pt)，找不到返回 (None, None)

    DrawingML 写在 wp:extent（EMU，1pt=12700EMU）；老式 VML 写在 v:shape 的
    style 里，形如 `width:161.25pt;height:33.2pt`。
    """
    while el is not None:
        if el.tag == qn('wp:extent'):
            cx, cy = el.get('cx'), el.get('cy')
            if cx and cy:
                return int(cx) / 12700, int(cy) / 12700
        style = el.get('style') or ''
        w = re.search(r'\bwidth:\s*([\d.]+)pt', style, re.I)
        h = re.search(r'\bheight:\s*([\d.]+)pt', style, re.I)
        if w or h:
            return (float(w.group(1)) if w else None,
                    float(h.group(1)) if h else None)
        el = el.getparent()
    return None, None


def _image_segments(node, doc=None) -> list:
    """drawing/pict 里的图片，转成行内片段（DrawingML 与老式 VML 两种写法）

    只收集当前 shape 自己的图片：文本框子树里的图片归 _textbox_segments 的
    run 递归处理，这里整体 iter 再取一遍的话，同一张图在 md 里会输出两三遍。
    """
    if doc is None:
        return []
    # 先算出文本箱子树里的图片元素，收集时跳过它们
    txbx_pics = set()
    for txbx in node.iter(qn('w:txbxContent')):
        txbx_pics.update(txbx.iter(qn('a:blip')))
        txbx_pics.update(txbx.iter(f'{{{_VML_NS}}}imagedata'))

    rids = []
    sizes = {}
    for el in node.iter(qn('a:blip')):
        if el in txbx_pics:
            continue
        rid = el.get(qn('r:embed')) or el.get(qn('r:link'))
        if rid:
            rids.append(rid)
            sizes[rid] = _shape_size_pt(el)
    for imagedata in node.iter(f'{{{_VML_NS}}}imagedata'):
        if imagedata in txbx_pics:
            continue
        rid = imagedata.get(qn('r:id'))
        if rid:
            rids.append(rid)
            sizes[rid] = _shape_size_pt(imagedata)

    segs = []
    seen = set()
    for rid in rids:
        if rid in seen:
            continue
        seen.add(rid)
        ref = _media_ref(doc, rid, sizes.get(rid))
        if ref:
            segs.append(InlineSeg(ref))
    return segs


def _canvas_image_segments(node, doc=None):
    """若 node 子树是 Word 绘图画布，返回预先渲染好的整图片段，否则 None

    画布在 mc:Choice 里是 wpc:wpc，里面的图片和文本框是并列的形状；
    有整图时直接替换掉它们，避免 md 里图片和文字被拆成好几段。
    """
    if _CANVASES is None or _MEDIA is None:
        return None
    is_canvas = False
    docpr_id = None
    for el in node.iter():
        if el.tag == f'{{{_CANVAS_NS}}}wpc':
            is_canvas = True
        if docpr_id is None and el.tag == qn('wp:docPr'):
            v = el.get('id') or ''
            if v.isdigit():
                docpr_id = int(v)
    if not is_canvas or docpr_id is None:
        return None
    png = _CANVASES.get(docpr_id)
    if png is None:
        return None
    rel = _MEDIA.save(f"canvas{docpr_id}.png", png)
    return [InlineSeg(f"![]({rel})")] if rel else None


def _drawing_segments(node, doc=None) -> list:
    """一段 w:drawing / w:pict 的全部可读内容：图片 + 文本框文字"""
    segs = _image_segments(node, doc)
    segs.extend(_textbox_segments(node, doc))
    return segs


def _drawing_text(node, doc=None) -> str:
    """表格单元格里用的扁平文本（图片会渲染成 Markdown 图片语法）"""
    return "".join(seg.text for seg in _drawing_segments(node, doc))


# ══════════════════════════════════════════════════════════════════
# 后处理
# ══════════════════════════════════════════════════════════════════

_BOOK_TITLE_RE = re.compile(r'《[^》]*》')


def _strip_cjk_gaps(text: str) -> str:
    text = re.sub(r'(?<=[\u4e00-\u9fff]) +(?=[\u4e00-\u9fff])', '', text)
    text = re.sub(r'(?<=[\u4e00-\u9fff])\u3000+(?=[\u4e00-\u9fff])', '', text)
    return text


def remove_cjk_spaces(text: str) -> str:
    """去除中文字符之间的空格（半角与全角）

    书名号里的空格是标题本身的一部分 ——「《交通工程土工合成材料 土工格栅》」
    去掉空格就把规范名改错了，所以整段跳过不处理。
    """
    out = []
    pos = 0
    for m in _BOOK_TITLE_RE.finditer(text):
        out.append(_strip_cjk_gaps(text[pos:m.start()]))
        out.append(m.group(0))
        pos = m.end()
    out.append(_strip_cjk_gaps(text[pos:]))
    return ''.join(out)


def merge_broken_paragraphs(blocks) -> list:
    """过滤无用行 + 合并断裂短行 + 去除中文间多余空格

    只合并「上一行以「1.」这类序号结尾 + 本行很短」的情况，即 Word 里被换行
    拆开的序号与标题；docx 段落不会被分页截断，不做跨页续行合并。
    """
    result = []
    for b in blocks:
        if b.type == "paragraph":
            text = b.text.strip()
            if re.match(r'^\d+$', text):
                continue
            if text in _ROMAN_PAGE_NUMERALS:
                continue
            if re.match(r'^[\.\s]{3,}$', text):
                continue

            b.text = cleaned = remove_cjk_spaces(text)

            # 标题/列表项是独立的结构行，不能与相邻段落粘连
            prev = result[-1] if result else None
            if (prev is not None and prev.type == "paragraph"
                    and not b.numbered and not prev.numbered
                    and not b.explicit_body and not prev.explicit_body
                    and len(cleaned) <= 6
                    and re.search(r'\d+\.\s*$', prev.text.strip())):
                prev.text += cleaned
                continue

            result.append(b)
        else:
            result.append(b)
    return result


_HEADING_NUM_RE = re.compile(r'^(\d+(?:\.\d+)+)\s+(\S.*?)\s*$')
# 把写在末尾的章节号搬到行首（「标题 4.1.2」→「4.1.2 标题」）。
# 序号前面必须真的有空白，否则「1.2.3」这种纯数字会在数字中间被拆开，正文被改乱
_HEADING_SWAP_RE = re.compile(r'^(.+?)\s+(\d+(?:\.\d+)+)$')
# 「标题 4.1.2」这种把序号写在后面的写法，标题部分只会是干净的短语；
# 出现句子成分（标点、句末小数、等号）说明是正文，不该把末尾的数字搬到行首
_HEADING_PROSE_RE = re.compile(r'[、，,；;：:。？！?!]|=＝|\d+\.\d+')
_HEADING_BAD_TAIL_RE = re.compile(r'[。？！?!.;；]\s*$')
_HEADING_BAD_INNER_RE = re.compile(r'。')
_HEADING_MAX_TITLE_LEN = 60


def _heading_level(num: str) -> int:
    return num.count('.') + 1


def _looks_like_heading_title(title: str) -> bool:
    if not title:
        return False
    if len(title) > _HEADING_MAX_TITLE_LEN:
        return False
    if _HEADING_BAD_TAIL_RE.search(title):
        return False
    if _HEADING_BAD_INNER_RE.search(title):
        return False
    return True


def fix_headings(blocks) -> list:
    """修复章节标题格式并添加 Markdown 标题级别前缀"""
    for b in blocks:
        if b.type != "paragraph":
            continue
        text = b.text.strip()
        if not text:
            continue
        # 自动编号的列表项还原后也是「1. 标题」的样子，与手写章节标题无法区分；
        # 真正的 Word 标题已带 # 前缀，两条正则都匹配不到，无需再处理
        if b.numbered or b.explicit_body or text.startswith('#'):
            continue

        m = _HEADING_SWAP_RE.match(text)
        # 「…计算得C值=0.885」这类正文以小数结尾，搬动后会被当成章节号，先排除
        if m and not _HEADING_PROSE_RE.search(m.group(1)):
            title = m.group(1).strip()
            num = m.group(2).strip()
            text = f"{num} {title}"
            b.text = text

        m = _HEADING_NUM_RE.match(text)
        if m:
            num = m.group(1)
            title = m.group(2).strip()
            level = _heading_level(num)
            if 2 <= level <= 6 and _looks_like_heading_title(title):
                b.text = f"{'#' * level} {num} {title}"

    return blocks


def headers_match(a, b) -> bool:
    a_clean = [h.strip().lower() for h in a if h.strip()]
    b_clean = [h.strip().lower() for h in b if h.strip()]
    return a_clean == b_clean


def merge_consecutive_tables(blocks) -> list:
    """合并跨页拆开的同一张表（后一段重复了与前一段相同的表头）

    只认表头完全一致。表头不同的相邻表格是各自独立的表（例如一份报告里
    连续排列的多张同版式表单），不能合并：合并会把后一张表的首行当成
    重复表头丢掉，整行内容就没了。
    """
    if len(blocks) < 2:
        return blocks

    result = []
    i = 0
    while i < len(blocks):
        current = blocks[i]
        if current.type != "table" or i + 1 >= len(blocks):
            result.append(current)
            i += 1
            continue

        nxt = blocks[i + 1]
        if nxt.type != "table":
            result.append(current)
            i += 1
            continue

        if headers_match(current.headers, nxt.headers):
            merged = Block(
                type="table",
                headers=current.headers,
                rows=current.rows + nxt.rows,
            )
            i += 2
            while (i < len(blocks) and blocks[i].type == "table"
                   and headers_match(current.headers, blocks[i].headers)):
                merged.rows += blocks[i].rows
                i += 1
            result.append(merged)
        else:
            result.append(current)
            i += 1
    return result


# ══════════════════════════════════════════════════════════════════
# 表格数据处理
# ══════════════════════════════════════════════════════════════════

_CODE_PATTERN = re.compile(r'[A-Za-z]{2}\d{3,}')
# 单元格内容形如 11km、100%、≥80、2.5：出现这类值就说明该行是数据行而不是表头
_VALUE_CELL_RE = re.compile(r'^[≈≥≤<>＜＞约近]?\s*\d[\d,. ]*\s*[^\d\s]{0,4}$')
# 序号列的表头：这一列下面排的是「1、2、一、二」这类序号，不是表头第二层
_SERIAL_HEADER_RE = re.compile(r'^(?:序号|序次|项次|编号|项目号|no\.?|#)$', re.IGNORECASE)
# 裸序号：阿拉伯数字或中文数字，允许结尾的「.」「、」
_ORDINAL_RE = re.compile(r'^(?:\d{1,3}|[一二三四五六七八九十百千]{1,4})[.、]?$')


def _cell_texts(row) -> list:
    """单元格文本规范化（换行折成空格、去空白）"""
    return [str(c or "").replace("\n", " ").strip() for c in row]


def _is_header_row(row) -> bool:
    """按内容猜测某行是不是表头（短文本、无数值）"""
    non_empty = [t for t in _cell_texts(row) if t]
    if not non_empty:
        return True
    for t in non_empty:
        if _CODE_PATTERN.match(t):
            return False
    if any(_VALUE_CELL_RE.match(t) for t in non_empty):
        return False
    if len(non_empty) >= 3:
        avg = sum(len(t) for t in non_empty) / len(non_empty)
        return avg <= 5
    return True


def _first_row_is_header(data) -> bool:
    """整张表都没识别出表头时的兜底判定

    表头文字可以很长（如「计算平均日污水量(m³/d)」），靠长度猜会漏判，
    这里改看结构：首行不含纯数字而下面含；若下面全是长文本，则比较长度。
    """
    if len(data) < 2:
        return False
    first = [t for t in _cell_texts(data[0]) if t]
    if not first or any(t.isdigit() for t in first):
        return False
    rest = [t for row in data[1:] for t in _cell_texts(row) if t]
    if any(t.isdigit() for t in rest):
        return True
    if not rest:
        return False
    avg_first = sum(len(t) for t in first) / len(first)
    avg_rest = sum(len(t) for t in rest) / len(rest)
    return avg_first * 1.5 < avg_rest


def _header_covers_data(header_rows, data_rows) -> bool:
    """判断表头块是否覆盖了数据行的全部列

    表单类表格（「工程名称 | 值」逐行排列）首列才是标签，右侧的值常由
    gridSpan 合并成多列，按文字猜表头时会把整段表单误并成一行表头。
    真正的表头应当给每个有数据的列一个标题，否则宁可当作无表头。
    """
    if not data_rows:
        return True

    def used_columns(rows):
        cols = set()
        for row in rows:
            for ci, cell in enumerate(row):
                if str(cell or "").strip():
                    cols.add(ci)
        return cols

    return used_columns(data_rows) <= used_columns(header_rows)


def _is_group_row(row, header_row) -> bool:
    """判断某行是不是紧贴表头的分组行（「一 | 商务」）

    序号列的表头写着「序号/编号/No.」时，该列下面排的是序号；表头的第二层
    不会在这一列写一个裸序号。其余格子留空、只有少数几格有字，也符合分组行
    的排版（整行合并的分组行走 HTML 路径，不会进到这里）。
    """
    if not row or not header_row:
        return False
    head_first = _cell_texts(header_row)[0]
    if not _SERIAL_HEADER_RE.match(head_first):
        return False
    cells = _cell_texts(row)
    if not _ORDINAL_RE.match(cells[0]):
        return False
    return "" in cells


def _trim_header_rows(data, count) -> int:
    """把贴着表头的「分组行」退回数据行

    答疑/报告类表格常用「一 | 商务」「二 | 设计」这样的分组行分隔章节。它
    贴着表头、不含数字、文字也短，按内容会被当成第二行表头：拍平后分组名
    被粘进表头（「序号 一」），分组行本身也从数据里消失。序号列（表头写着
    「序号/编号/No.」的那一列）下面出现裸序号，就说明这一行是数据分组，
    不是表头的第二层。返回真正属于表头的行数。
    """
    for ri in range(1, count):
        if _is_group_row(data[ri], data[0]):
            return ri
    return count


def _detect_header_count(data, header_flags=None) -> int:
    """推断表头行数

    优先用 Word 自己记录的「重复标题行」；没有标记才按内容猜，都判不出时兜底。
    """
    if header_flags and len(header_flags) == len(data):
        marked = 0
        for flag in header_flags:
            if not flag:
                break
            marked += 1
        if 0 < marked < len(data):
            return marked

    count = 0
    for row in data:
        if not _is_header_row(row):
            break
        count += 1
    if count:
        # 表头没覆盖到数据行的列，说明这是逐行排列的表单而不是表头
        if not _header_covers_data(data[:count], data[count:]):
            return 0
        # 分组行（「一 | 商务」）不是表头，见 _trim_header_rows
        count = _trim_header_rows(data, count)
        # 只有一行：按「无表头」处理（空表头 + 一行数据），
        # 否则会在拍平成表头后因没有数据行而丢掉整张表
        if len(data) == 1:
            return 0
        # 2 列及以下的「短文本」既可能是表头也可能是数据，靠长度分不开；
        # 只认首行，多级表头请依赖 Word 的 w:tblHeader 标记。
        # 所有行都被判成表头时同理：必须留下数据行，否则整表会被丢弃
        if max(len(r) for r in data) < 3 or count >= len(data):
            count = 1
        return count
    return 1 if _first_row_is_header(data) else 0


def process_table_data(data, header_flags=None):
    """处理表格数据：扁平化多级表头、压缩空列、清理换行"""
    if not data:
        return [], []

    data_start = _detect_header_count(data, header_flags)

    header_rows = data[:data_start]
    data_rows = data[data_start:]

    # _detect_header_count 永远不会返回 len(data)，data_rows 必定非空
    col_count = max(
        max((len(r) for r in data_rows), default=0),
        max((len(r) for r in header_rows), default=0),
    )
    col_has = [False] * col_count
    for row in list(header_rows) + list(data_rows):
        for ci in range(min(len(row), col_count)):
            if row[ci] and str(row[ci]).strip():
                col_has[ci] = True
    keep = [i for i in range(col_count) if col_has[i]]
    if not keep:
        return [], []

    trimmed_rows = []
    for row in data_rows:
        trimmed_rows.append([str(row[i] or "") if i < len(row) else "" for i in keep])

    trimmed_headers = []
    for row in header_rows:
        trimmed_headers.append([str(row[i] or "") if i < len(row) else "" for i in keep])

    def clean_cell(s: str) -> str:
        # 单元格里的段落/换行保留为 <br>：GFM 单元格不能跨行，md2docx 与
        # mdviewer 都认行内 <br>，折成空格会把分段内容粘成一行
        return remove_cjk_spaces(s.replace("\n", "<br>"))

    flat_headers = []
    for ci in range(len(keep)):
        parts = []
        for ri in range(len(trimmed_headers)):
            val = clean_cell(trimmed_headers[ri][ci]).strip()
            # 纵向合并的单元格会在多行表头里重复同一文字，拼接时只保留一次
            if val and (not parts or parts[-1] != val):
                parts.append(val)
        flat_headers.append(" ".join(parts))

    rows = [[clean_cell(c) for c in row] for row in trimmed_rows]

    flat_headers = _align_headers_to_data(flat_headers, rows)

    final_headers = []
    final_rows = [[] for _ in range(len(rows))]
    for ci in range(len(flat_headers)):
        h = flat_headers[ci]
        if h.strip():
            final_headers.append(h)
            for ri in range(len(rows)):
                final_rows[ri].append(rows[ri][ci])
        else:
            has_data = any(rows[ri][ci].strip() for ri in range(len(rows)))
            if has_data:
                final_headers.append(h)
                for ri in range(len(rows)):
                    final_rows[ri].append(rows[ri][ci])

    # 判不出表头时（表单类表格：首行是「姓名/性别/…」这种标签行，
    # 或整表都没有 w:tblHeader 标记），把首行数据提上来当表头。
    # 早先直接留空表头会造出一行 `|  |  |  |` 的假表头，既是噪音又占一行。
    # 只剩一行数据时不提升：提上去整表就没有数据行了，此时仍留空表头。
    if (final_headers and rows and len(final_rows) >= 2
            and all(not h.strip() for h in final_headers)):
        final_headers = list(final_rows[0])
        final_rows = final_rows[1:]

    return final_headers, final_rows


def _align_headers_to_data(headers, rows):
    """修正合并单元格造成的表头与数据列错位：有表头无数据的列并到相邻列"""
    if not headers or not rows:
        return headers
    n = len(headers)
    new_headers = list(headers)
    has_header = [bool(h.strip()) for h in headers]
    has_data = [
        any(ci < len(row) and str(row[ci]).strip() for row in rows)
        for ci in range(n)
    ]

    for ci in range(n):
        if has_header[ci] and not has_data[ci]:
            target = None
            if ci - 1 >= 0 and has_data[ci - 1] and not has_header[ci - 1]:
                target = ci - 1
            elif ci + 1 < n and has_data[ci + 1] and not has_header[ci + 1]:
                target = ci + 1
            if target is not None:
                moved = new_headers[ci].strip()
                existing = new_headers[target].strip()
                new_headers[target] = f"{moved} {existing}".strip() if existing else moved
                new_headers[ci] = ""
                has_header[ci] = False
                has_header[target] = True
    return new_headers


# ══════════════════════════════════════════════════════════════════
# Markdown 渲染
# ══════════════════════════════════════════════════════════════════

_BLANK_LINES_RE = re.compile(r"\n{3,}")
_DISPLAY_MATH_RE = re.compile(r"^\$\$[\s\S]+\$\$$")
_HEADING_LINE_RE = re.compile(r"^#{1,6}\s")


def render(blocks) -> str:
    """将 Block 对象列表渲染为 Markdown 字符串"""
    lines = []

    prev_was_table = False
    prev_was_separator = False
    for block in blocks:
        if block.type == "paragraph":
            text = block.text.strip()
            if not text:
                continue
            if prev_was_table or prev_was_separator:
                lines.append("")
            if text == "---":
                # 分隔线前后都要空行：`上文` 紧跟 `---` 在 GFM 里是
                # setext 二级标题（上文被标题化），不是分隔线
                if lines and lines[-1] != "":
                    lines.append("")
                lines.append(text)
                lines.append("")
                prev_was_separator = True
                prev_was_table = False
                continue
            if lines and lines[-1] != "" and _HEADING_LINE_RE.match(text):
                # 标题前留一个空行，正文段落不会被误读成标题的续行
                lines.append("")
            lines.append(text)
            if _DISPLAY_MATH_RE.match(text):
                # 块级公式后留空行，连续 $$ 块不会被合并成一个
                lines.append("")
            prev_was_separator = False
            prev_was_table = False
        else:
            if lines and lines[-1] != "":
                lines.append("")
            lines.extend(_render_table(block))
            prev_was_table = True

    # 折叠多余的空行，保证段落之间最多一个空行
    return _BLANK_LINES_RE.sub("\n\n", "\n".join(lines).strip())


def _render_table(block: Block):
    """将 Table Block 渲染为 GFM 表格或 HTML 表格

    有合并单元格的表格保留原始网格，用 <table>/<tr>/<td> 写出来（rowspan、
    colspan 才不会在拍平后丢失）；普通表格仍用 GFM，读起来更省事。
    """
    if block.html:
        return block.html.splitlines()
    if not block.headers and not block.rows:
        return []

    def escape(s: str) -> str:
        return s.replace("|", "\\|").replace("\n", "")

    result = []

    header_line = "| " + " | ".join(escape(h) for h in block.headers) + " |"
    result.append(header_line)

    separator = "| " + " | ".join("---" for _ in block.headers) + " |"
    result.append(separator)

    for row in block.rows:
        padded = list(row) + [""] * (len(block.headers) - len(row))
        data_line = "| " + " | ".join(escape(c) for c in padded) + " |"
        result.append(data_line)

    return result


# ══════════════════════════════════════════════════════════════════
# 自动编号
#
# Word 的自动编号不写在正文里，而是由 numbering.xml 定义、渲染时才显示，
# 直接抽 w:t 只能拿到「概述」而丢掉序号「1」。这里重建编号的计算逻辑。
# ══════════════════════════════════════════════════════════════════

_ROMAN_UNITS = ((1000, 'm'), (900, 'cm'), (500, 'd'), (400, 'cd'), (100, 'c'),
                (90, 'xc'), (50, 'l'), (40, 'xl'), (10, 'x'), (9, 'ix'),
                (5, 'v'), (4, 'iv'), (1, 'i'))
_CN_DIGITS = '零一二三四五六七八九'
_CIRCLED_DIGITS = '①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳'
_LEGAL_DIGITS = '零壹贰叁肆伍陆柒捌玖'

_BULLET_FORMATS = ('bullet', 'none')


def _to_roman(n: int) -> str:
    if n <= 0:
        return str(n)
    out = []
    for value, sym in _ROMAN_UNITS:
        while n >= value:
            out.append(sym)
            n -= value
    return "".join(out)


# 混在正文里的罗马数字页码。只收 1~50，避开 MIX、CIVIL 这类恰好由罗马数字
# 字母拼成的英文单词（它们也是合法的罗马数字，但被当成页码丢掉就丢内容了）
_ROMAN_PAGE_NUMERALS = frozenset(_to_roman(i).upper() for i in range(1, 51))


def _to_letter(n: int) -> str:
    """序号转字母：1→A，26→Z，27→AA"""
    if n <= 0:
        return str(n)
    out = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(ord('A') + rem))
    return "".join(reversed(out))


def _to_chinese(n: int) -> str:
    """阿拉伯数字转中文数字（chineseCounting 规则：10 写作「十」，11 写作「十一」）"""
    if n <= 0:
        return str(n)
    if n < 10:
        return _CN_DIGITS[n]
    if n < 20:
        return '十' + (_CN_DIGITS[n - 10] if n > 10 else '')
    if n < 100:
        rem = n % 10
        return _CN_DIGITS[n // 10] + '十' + (_CN_DIGITS[rem] if rem else '')
    if n < 1000:
        return _CN_DIGITS[n // 100] + '百' + _cn_tail(n % 100, _to_chinese, '一')
    if n < 10000:
        return _CN_DIGITS[n // 1000] + '千' + _cn_tail(n % 1000, _to_chinese, '一', True)
    return str(n)


def _cn_tail(rem: int, render, lead: str = '', zero_lead: bool = False) -> str:
    """千位/百位之后的部分：被跳过的位补「零」，小写 10~19 补前导「一」（大写「壹拾」自带）"""
    if rem == 0:
        return ''
    if rem < 10:
        return '零' + render(rem)
    zero = '零' if zero_lead and rem < 100 else ''
    text = render(rem)
    if lead and 10 <= rem < 20:
        text = lead + text
    return zero + text


def _to_chinese_legal(n: int) -> str:
    """大写中文数字（chineseLegalSimplified）"""
    if n <= 0:
        return str(n)
    if n < 10:
        return _LEGAL_DIGITS[n]
    if n < 100:
        rem = n % 10
        return _LEGAL_DIGITS[n // 10] + '拾' + (_LEGAL_DIGITS[rem] if rem else '')
    if n < 1000:
        return _LEGAL_DIGITS[n // 100] + '佰' + _cn_tail(n % 100, _to_chinese_legal)
    if n < 10000:
        return _LEGAL_DIGITS[n // 1000] + '仟' + _cn_tail(n % 1000, _to_chinese_legal, '', True)
    return str(n)


def _format_num_value(value: int, fmt: str) -> str:
    """按 w:numFmt 渲染单个级别的编号值"""
    fmt = (fmt or 'decimal').strip()
    if fmt == 'decimal':
        return str(value)
    if fmt == 'decimalZero':
        return str(value).zfill(2)
    if fmt == 'upperRoman':
        return _to_roman(value).upper()
    if fmt == 'lowerRoman':
        return _to_roman(value).lower()
    if fmt == 'upperLetter':
        return _to_letter(value).upper()
    if fmt == 'lowerLetter':
        return _to_letter(value).lower()
    if fmt == 'decimalFullWidth':
        return "".join(chr(ord(c) + 0xFEE0) for c in str(value))
    if fmt == 'decimalHalfWidth':
        return str(value)
    if fmt == 'chineseCounting' or fmt == 'chineseCountingThousand':
        return _to_chinese(value)
    if fmt == 'chineseLegalSimplified':
        return _to_chinese_legal(value)
    if fmt == 'ideographDigital':
        return _to_chinese(value)
    if fmt == 'decimalEnclosedCircle':
        if 1 <= value <= len(_CIRCLED_DIGITS):
            return _CIRCLED_DIGITS[value - 1]
        return f"({value})"
    if fmt == 'decimalEnclosedParen':
        return f"({value})"
    if fmt == 'decimalEnclosedFullstop':
        return f"{value}."
    if fmt == 'hex':
        return f"{value:X}"
    return str(value)


def _para_has_content(p_element) -> bool:
    """段落里是否有可见内容（文字、公式、图片、对象）

    只认真正的正文内容：书签、域代码、分页符、分节符都不算。
    """
    for t in p_element.iter(qn('w:t')):
        if (t.text or '').strip():
            return True
    for child in p_element.iter():
        if child.tag in (qn('w:drawing'), qn('w:pict'), qn('w:object'),
                         _m('oMath'), _m('oMathPara')):
            return True
    return False


# 段落样式查询缓存：python-docx 的 para.style 每次都按 styleId 在 styles.xml 里
# 做一次 xpath；若 w:pStyle 指向字符样式（如「-Char」）或没写 pStyle，还会退化成
# default_for() 遍历全部样式。这份文档 3105 个样式、18740 个段落，每段落又要查
# 五六次（标题/列表/引用/编号判断），累计十万次全表扫描，表现就是卡死。
# 同一份文档里同一个 styleId 的解析结果恒定，按 styleId 缓存即可把扫描降到十几次。
# parse_docx 开始时清空，避免跨文件串味。
_STYLE_CACHE = {}


def _para_style(para):
    """返回段落的 (styleId, 样式名)，语义与 para.style 一致，但结果按 styleId 缓存"""
    ppr = para._element.find(qn('w:pPr'))
    ps = ppr.find(qn('w:pStyle')) if ppr is not None else None
    sid = ps.get(qn('w:val')) if ps is not None else None
    if sid not in _STYLE_CACHE:
        try:
            style = para.style
            if style is None:
                _STYLE_CACHE[sid] = (None, None)
            else:
                style_id = getattr(style, 'style_id', None)
                if style_id is None:
                    el = getattr(style, '_element', None)
                    style_id = el.get(qn('w:styleId')) if el is not None else None
                _STYLE_CACHE[sid] = (style_id, getattr(style, 'name', None))
        except Exception:
            _STYLE_CACHE[sid] = (None, None)
    return _STYLE_CACHE[sid]


class NumberingResolver:
    """按文档顺序重建 Word 自动编号（numPr + numbering.xml）"""

    def __init__(self, doc=None):
        self._doc = doc
        self._abstracts = {}       # abstractNumId -> {ilvl: lvl定义}
        self._abstract_links = {}  # abstractNumId -> {styleLink, numStyleLink}
        self._num_map = {}         # numId -> abstractNumId
        self._start_override = {}  # (numId, ilvl) -> 起始值
        self._lvl_override = {}    # (numId, ilvl) -> lvl定义（lvlOverride 内联定义）
        self._pstyle_map = {}      # 样式名/styleId -> (numId, ilvl)
        self._counters = {}        # 编号定义 -> {ilvl: 当前值}
        self._context = {}         # (编号定义, ilvl) -> 上级编号快照，用于判断重号
        self._override_used = set()  # 已按 startOverride 重开过的 numId（Word 只重开一次）
        self._style_cache = {}     # styleId -> (numId, ilvl)
        self._def_cache = {}       # numId -> (编号定义, 级别定义)
        self._loaded = False

    # ── 加载 ────────────────────────────────────────────────────────
    def load(self) -> "NumberingResolver":
        if self._loaded:
            return self
        self._loaded = True
        if self._doc is None:
            return self
        numbering = None
        try:
            part = self._doc.part.numbering_part
            numbering = part.element if part is not None else None
        except Exception:
            numbering = None
        if numbering is None:
            return self

        for child in numbering:
            if child.tag == qn('w:abstractNum'):
                self._parse_abstract(child)
            elif child.tag == qn('w:num'):
                self._parse_num(child)

        # 「将级别链接到样式」：编号级别上的 w:pStyle
        num_ids = sorted(self._num_map,
                         key=lambda v: (_to_int(v) is None, _to_int(v) or 0))
        for num_id in num_ids:
            levels = self._levels(num_id)
            for ilvl in sorted(k for k in levels if isinstance(k, int)):
                style_ref = (levels[ilvl] or {}).get('pStyle')
                if not style_ref:
                    continue
                for key in self._pstyle_keys(style_ref):
                    self._pstyle_map.setdefault(key, (num_id, ilvl))
        return self

    def _pstyle_keys(self, style_ref):
        """w:pStyle 记录的是 styleId，这里同时收集样式名，便于两种方式匹配"""
        ref = (style_ref or '').strip()
        keys = {ref.lower()}
        st = self._style_elem(ref)
        if st is None:
            st = self._style_elem_by_name(ref)
        if st is not None:
            sid = st.get(qn('w:styleId'))
            if sid:
                keys.add(sid.lower())
            nm = st.find(qn('w:name'))
            if nm is not None and nm.get(qn('w:val')):
                keys.add(nm.get(qn('w:val')).strip().lower())
            try:
                keys.add(BabelFish.internal2ui(ref).strip().lower())
            except Exception:
                pass
        return {k for k in keys if k}

    def _parse_abstract(self, elem):
        aid = elem.get(qn('w:abstractNumId'))
        if aid is None:
            return
        levels = {}
        for lvl in elem.findall(qn('w:lvl')):
            ilvl = _to_int(lvl.get(qn('w:ilvl')))
            if ilvl is None:
                continue
            levels[ilvl] = _parse_lvl(lvl)
        self._abstracts[aid] = levels

        style_link = elem.find(qn('w:styleLink'))
        num_style_link = elem.find(qn('w:numStyleLink'))
        self._abstract_links[aid] = {
            'styleLink': style_link.get(qn('w:val')) if style_link is not None else None,
            'numStyleLink': (num_style_link.get(qn('w:val'))
                             if num_style_link is not None else None),
        }

    def _parse_num(self, elem):
        nid = elem.get(qn('w:numId'))
        aid = elem.find(qn('w:abstractNumId'))
        if nid is None or aid is None:
            return
        self._num_map[nid] = aid.get(qn('w:val'))
        for ov in elem.findall(qn('w:lvlOverride')):
            ilvl = _to_int(ov.get(qn('w:ilvl')))
            if ilvl is None:
                continue
            so = ov.find(qn('w:startOverride'))
            if so is not None:
                start = _to_int(so.get(qn('w:val')))
                if start is not None:
                    self._start_override[(nid, ilvl)] = start
            inline_lvl = ov.find(qn('w:lvl'))
            if inline_lvl is not None:
                self._lvl_override[(nid, ilvl)] = _parse_lvl(inline_lvl)

    # ── 样式 → 编号 ─────────────────────────────────────────────────
    def _styles_root(self):
        try:
            return self._doc.styles.element
        except Exception:
            return None

    def _style_elem_by_name(self, name):
        root = self._styles_root()
        if root is None or not name:
            return None
        target = (name or '').strip().lower()
        for st in root.findall(qn('w:style')):
            nm = st.find(qn('w:name'))
            if nm is None:
                continue
            if (nm.get(qn('w:val')) or '').strip().lower() == target:
                return st
        return None

    def _style_elem(self, style_id):
        root = self._styles_root()
        if root is None or not style_id:
            return None
        for st in root.findall(qn('w:style')):
            if st.get(qn('w:styleId')) == style_id:
                return st
        return None

    def _style_numpr(self, style_id, depth=0):
        """沿 basedOn 链查找样式自身的编号设置"""
        if style_id is None or depth > 10:
            return None, None
        if style_id in self._style_cache:
            return self._style_cache[style_id]
        self._style_cache[style_id] = (None, None)  # 防止循环引用
        st = self._style_elem(style_id)
        num_id = ilvl = None
        if st is not None:
            ppr = st.find(qn('w:pPr'))
            numpr = ppr.find(qn('w:numPr')) if ppr is not None else None
            if numpr is not None:
                e = numpr.find(qn('w:numId'))
                if e is not None:
                    num_id = e.get(qn('w:val'))
                e = numpr.find(qn('w:ilvl'))
                if e is not None:
                    ilvl = e.get(qn('w:val'))
            if num_id is None:
                based = st.find(qn('w:basedOn'))
                if based is not None:
                    num_id, ilvl = self._style_numpr(based.get(qn('w:val')), depth + 1)
        result = (num_id, ilvl)
        self._style_cache[style_id] = result
        return result

    def _pstyle_num(self, style_id, style_name):
        """编号定义中通过 w:pStyle 关联到样式的级别（Word 的「将级别链接到样式」）"""
        for key in (style_id, style_name):
            if not key:
                continue
            found = self._pstyle_map.get(key.strip().lower())
            if found is not None:
                return found
        return None

    # ── 段落 → (numId, ilvl) ────────────────────────────────────────
    def _paragraph_numpr(self, para):
        num_id = ilvl = None
        ppr = para._element.find(qn('w:pPr'))
        numpr = ppr.find(qn('w:numPr')) if ppr is not None else None
        if numpr is not None:
            e = numpr.find(qn('w:numId'))
            if e is not None:
                num_id = e.get(qn('w:val'))
            e = numpr.find(qn('w:ilvl'))
            if e is not None:
                ilvl = e.get(qn('w:val'))

        style_id, style_name = _para_style(para)

        if num_id is None and style_id is not None:
            s_num, s_ilvl = self._style_numpr(style_id)
            num_id, ilvl = s_num, s_ilvl

        if num_id == '0':
            # 显式声明 numId=0 表示取消编号，不再回退到样式/pStyle 关联
            return None, None

        if not num_id:
            # 段落与样式都没直接声明时，尝试按 numbering 的 pStyle 关联反查
            linked = self._pstyle_num(style_id, style_name)
            if linked is None:
                return None, None
            num_id, ilvl = linked[0], linked[1]

        return num_id, (_to_int(ilvl) or 0 if ilvl is not None else 0)

    # ── 编号计算 ────────────────────────────────────────────────────
    def _resolve_def(self, num_id, _seen=None):
        """解析 numId 实际生效的编号定义，返回 (归属标识, 级别定义表)

        归属标识决定计数器是否共用：Word 的计数器挂在 abstractNum 上，两个
        numId 指向同一个 abstractNum 时编号是连续的（要另起一段编号，Word 会
        再建一个 abstractNum 出来），所以按 abstractNum 归组而不是按 numId。
        经 w:numStyleLink 跳转时按最终生效的那个定义归组。
        """
        if num_id in self._def_cache:
            return self._def_cache[num_id]
        _seen = _seen if _seen is not None else set()
        aid = self._num_map.get(num_id)
        levels = self._abstracts.get(aid) if aid is not None else None
        links = self._abstract_links.get(aid, {}) if aid is not None else {}
        link_name = links.get('numStyleLink')
        if levels and link_name and link_name not in _seen:
            # 编号样式（w:numStyleLink）指向真正带 styleLink 的编号定义
            _seen.add(link_name)
            st = self._style_elem_by_name(link_name)
            if st is not None:
                link_num, _ = self._style_numpr(st.get(qn('w:styleId')))
                if link_num:
                    linked = self._resolve_def(link_num, _seen)
                    if linked[1]:
                        self._def_cache[num_id] = linked
                        return linked
        resolved = (('abs', aid) if aid is not None else ('num', num_id), levels)
        self._def_cache[num_id] = resolved
        return resolved

    def _levels(self, num_id, _seen=None):
        return self._resolve_def(num_id, _seen)[1]

    def _lvl_def(self, num_id, levels, ilvl):
        override = self._lvl_override.get((num_id, ilvl))
        base = levels.get(ilvl) if levels else None
        if override and base:
            merged = dict(base)
            merged.update(override)
            return merged
        return override or base

    def _start_value(self, num_id, levels, ilvl):
        override = self._start_override.get((num_id, ilvl))
        if override is not None:
            return override
        lvl = self._lvl_def(num_id, levels, ilvl)
        if lvl:
            start = lvl.get('start')
            return 1 if start is None else start
        return 1

    def _restart_at(self, num_id, levels, ilvl):
        """本级在第几级之上被用到时需要重新编号

        w:lvlRestart 是 1 级的层号（如 ilvl=7 写 2 表示「用到第 1、2 级就重号」），
        省略时就是「任意上级都用过就重号」；写 0 表示永不重号。
        """
        restart = (self._lvl_def(num_id, levels, ilvl) or {}).get('restart')
        if restart is None:
            return ilvl
        return max(0, min(restart, ilvl))

    def _next_value(self, num_id, levels, ilvl):
        """推进计数器并返回该级别的当前值（同时保持各级别上下文）"""
        key = self._resolve_def(num_id)[0]
        counters = self._counters.setdefault(key, {})
        # 跳级使用时父级按起始值占位，Word 同样把缺失的上级显示成起始值
        for lv in range(ilvl):
            if counters.get(lv) is None:
                counters[lv] = self._start_value(num_id, levels, lv)
                # 占位也算「这一级已经出现过一次」。不记上下文的话，之后真
                # 用到这一级时会被当成换了父级、从起始值重来：标题从 2 级
                # 开始时 Word 里下一个 1 级标题显示「2」，这里却显示「1」
                depth = self._restart_at(num_id, levels, lv)
                self._context[(key, lv)] = tuple(counters.get(x)
                                                 for x in range(depth))

        start = self._start_value(num_id, levels, ilvl)
        current = counters.get(ilvl)
        # 上级编号变了说明换了父级，本级要重新从起始值开始
        depth = self._restart_at(num_id, levels, ilvl)
        context = tuple(counters.get(lv) for lv in range(depth))
        # startOverride 是 Word「设置起始值」的痕迹。实测 Word 只在这个 numId 第一次
        # 出现时重开一次，重开的就是那一级：更浅的上层继续沿用同一个 abstractNum
        # 的计数（同一份列表换了个 numId 接着写）。按级各重开一次会把续写的编号打回
        # 起始值，正文里就出现「5.4 建设管理方案」变成「5.1」、「6 项目运营方案」
        # 变成「1」这类不规律的编号重置。
        fresh_override = False
        if num_id not in self._override_used:
            self._override_used.add(num_id)
            if (num_id, ilvl) in self._start_override:
                fresh_override = True
                # 从 0 级重开（Word 里「重新开始编号」的典型情形）时更深的各级
                # 也一起归零；从深级起用的 numId 只是换个号接着写，不动更深的级
                if ilvl == 0:
                    for lv in range(1, (max(levels) if levels else 1) + 1):
                        if (num_id, lv) in self._start_override:
                            counters.pop(lv, None)
                            self._context.pop((key, lv), None)
        if current is None or fresh_override or self._context.get((key, ilvl)) != context:
            counters[ilvl] = start
        else:
            counters[ilvl] = current + 1
        self._context[(key, ilvl)] = context
        return counters[ilvl]

    def _render_lvl_text(self, text, num_id, levels, ilvl):
        counters = self._counters.get(self._resolve_def(num_id)[0], {})
        # w:isLgl（Word 里的 legal 编号）：本级 lvlText 里的序号一律用阿拉伯数字，
        # 不管各级原本的 numFmt 是什么（如一级用中文「二.」时二级仍显示「2.1.」）
        legal = bool((self._lvl_def(num_id, levels, ilvl) or {}).get('isLgl'))

        def repl(m):
            if m.group(0) == '%%':  # 转义后的字面量 %
                return '%'
            idx = int(m.group(1)) - 1
            if idx < 0:
                return m.group(0)
            value = counters.get(idx)
            if value is None:
                value = self._start_value(num_id, levels, idx)
            fmt = 'decimal'
            if not legal:
                lvl = self._lvl_def(num_id, levels, idx)
                if lvl:
                    fmt = lvl.get('fmt', 'decimal')
            return _format_num_value(value, fmt)

        return _LVL_PLACEHOLDER_RE.sub(repl, text)

    # ── 对外接口 ────────────────────────────────────────────────────
    def prefix_for(self, para) -> str:
        """返回可直接拼在段落文本前的编号前缀（含分隔符），无编号时为空串"""
        number, suff = self._resolve(para)
        if not number:
            return ""
        if suff == 'nothing' or number.endswith((' ', '\u3000')):
            return number
        # 中文标点后不再补空格，保持与 Word 中「1、标题」的排版一致
        if number[-1] in '、，。；：？！）】》':
            return number
        return f"{number} "

    def has_number(self, para) -> bool:
        """判断段落是否带可还原的自动编号（不推进计数器）"""
        num_id, ilvl = self._paragraph_numpr(para)
        if num_id is None:
            return False
        levels = self._levels(num_id)
        lvl = self._lvl_def(num_id, levels, ilvl) if levels else None
        if not lvl or not lvl.get('text'):
            return False
        return (lvl.get('fmt') or 'decimal') not in _BULLET_FORMATS

    def _is_empty_section_break(self, para) -> bool:
        """空的分节符段落不占编号

        Word 里用「分节符」结束上一节时，那个段落标记常带着标题样式（封面/
        目录页最后一行的「标题 1」）。它没有文字，Word 不会把它算进编号序列：
        实测同一段落加上一个字后，后面的「1 概述」就变成了「2 概述」。
        不跳过的话，正文第一个一级标题会整体后移一位。
        """
        ppr = para._element.find(qn('w:pPr'))
        if ppr is None or ppr.find(qn('w:sectPr')) is None:
            return False
        return not _para_has_content(para._element)

    def _resolve(self, para):
        """计算段落编号，返回 (编号文本, 分隔方式)"""
        num_id, ilvl = self._paragraph_numpr(para)
        if num_id is None:
            return "", 'tab'
        levels = self._levels(num_id)
        if not levels:
            return "", 'tab'
        lvl = self._lvl_def(num_id, levels, ilvl)
        if not lvl:
            return "", 'tab'
        if (lvl.get('fmt') or 'decimal') in _BULLET_FORMATS:
            # 项目符号类编号不还原为文本
            return "", lvl.get('suff', 'tab')
        if self._is_empty_section_break(para):
            return "", lvl.get('suff', 'tab')
        self._next_value(num_id, levels, ilvl)
        text = lvl.get('text') or ''
        if not text:
            return "", lvl.get('suff', 'tab')
        return self._render_lvl_text(text, num_id, levels, ilvl), lvl.get('suff', 'tab')


_LVL_PLACEHOLDER_RE = re.compile(r'%%|%(\d)')


def _to_int(value):
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return None


def _switch_on(elem) -> bool:
    """开关类元素（w:b / w:i / w:isLgl 等）：元素存在即为开，显式写 0/false/off 才是关"""
    if elem is None:
        return False
    val = elem.get(qn('w:val'))
    if val is None:
        return True
    return str(val).strip().lower() not in ('0', 'false', 'off')


def _underline_on(elem) -> bool:
    """w:u 是否启用

    w:u 没有 val 时按单下划线算；val="none" 是显式取消（Word 里常见于
    「取消样式自带的下划线」），不能当有下划线。
    """
    if elem is None:
        return False
    return (elem.get(qn('w:val')) or 'single').strip().lower() != 'none'


def _vert_align(elem) -> str:
    """w:vertAlign 的上下标："sup" / "sub"；baseline 等一律当正常文字"""
    if elem is None:
        return ""
    val = (elem.get(qn('w:val')) or "").strip().lower()
    if val == 'superscript':
        return "sup"
    if val == 'subscript':
        return "sub"
    return ""


def _in_hyperlink(r_element) -> bool:
    """run 是否在 w:hyperlink 里

    链接文字本来就带下划线（Hyperlink 样式 + 直接格式兜底），照实写出来会得到
    [<u>文字</u>](url) 这种噪音；Markdown 链接自己就有下划线，不必再套 <u>。
    """
    parent = r_element.getparent()
    while parent is not None:
        if parent.tag == qn('w:hyperlink'):
            return True
        parent = parent.getparent()
    return False


def _parse_lvl(lvl):
    """解析单个 w:lvl 定义"""

    def attr(tag, default=None):
        e = lvl.find(qn(tag))
        if e is None:
            return default
        val = e.get(qn('w:val'))
        return default if val is None else val

    start = _to_int(attr('w:start', '1'))
    return {
        # w:start 允许是 0（Word 里把起始值设成 0 就会出现），别用 or 1 吞掉
        'start': 1 if start is None else start,
        'fmt': attr('w:numFmt', 'decimal') or 'decimal',
        'text': attr('w:lvlText', '') or '',
        'restart': _to_int(attr('w:lvlRestart')),
        'pStyle': attr('w:pStyle'),
        'suff': attr('w:suff', 'tab') or 'tab',
        'isLgl': _switch_on(lvl.find(qn('w:isLgl'))),
    }


# ══════════════════════════════════════════════════════════════════
# 公式转换（OMML → LaTeX）
#
# Word 公式是 OMML 标记（m:oMath）而非文本，抽 w:t 只能拿到零散字符，
# 这里还原成 LaTeX：块级输出 $$…$$，行内输出 $…$。
# ══════════════════════════════════════════════════════════════════

MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'


def _m(tag: str) -> str:
    """OMML 元素的 qname"""
    return f'{{{MATH_NS}}}{tag}'


_MATH_CHARS = {
    '∑': r'\sum', '∏': r'\prod', '∐': r'\coprod', '∫': r'\int',
    '∬': r'\iint', '∭': r'\iiint', '∮': r'\oint', '⋀': r'\bigwedge',
    '⋁': r'\bigvee', '⋂': r'\bigcap', '⋃': r'\bigcup', '⋮': r'\vdots',
    '⋱': r'\ddots', '⨀': r'\bigodot', '⨁': r'\bigoplus', '⨂': r'\bigotimes',
}
_MATH_ACCENTS = {
    '\u0302': r'\hat', '\u02c6': r'\hat', '\u0303': r'\tilde',
    '\u0304': r'\bar', '\u0305': r'\bar', '\u00af': r'\bar',
    '\u0306': r'\breve', '\u0307': r'\dot', '\u0308': r'\ddot',
    '\u030c': r'\check', '\u20d7': r'\vec', '\u2192': r'\vec',
    '\u2194': r'\overleftrightarrow',
}
_MATH_ESCAPES = {
    '\\': r'\backslash{}', '{': r'\{', '}': r'\}', '$': r'\$', '&': r'\&',
    '#': r'\#', '%': r'\%', '_': r'\_', '^': r'\^{}', '~': r'\sim',
}
_MATH_FUNC_RE = re.compile(r'^[A-Za-z][A-Za-z0-9]*$')
# 只认汉字/假名，全角标点（＝×≤…）另由 _MATH_SYMBOLS 处理
_CJK_RE = re.compile(r'[\u3005-\u30ff\u4e00-\u9fff]')
# 只承载内容的容器元素，渲染时直接递归子元素
_MATH_CONTAINERS = frozenset(
    _m(t) for t in ('e', 'num', 'den', 'sub', 'sup', 'lim', 'deg', 'fName', 'mr'))

# Word 里常见的全角/符号/希腊字母写法，转成 LaTeX 宏。
# 宏值统一带尾随空格：\sigma 后面接字母（\sigma a）必须有这个空格，否则粘成
# 未知宏 \sigmaa（Word 里 σa 连排常在同一个 run 里，宏与字母之间没有结构边界，
# 事后无法从字符串里再找回来）。\sigma ] 里的多余空格由 render_math 的
# _trim_macro_space 按规则去掉，两边合起来两个方向都不丢信息。
_MATH_SYMBOLS = {
    '＝': '=', '＋': '+', '－': '-', '×': r'\times ', '÷': r'\div ',
    '＜': '<', '＞': '>', '≤': r'\leq ', '≥': r'\geq ',
    '≠': r'\neq ', '≈': r'\approx ', '（': '(', '）': ')', '％': r'\%',
    '√': r'\sqrt ', '∑': r'\sum ', '∫': r'\int ', 'π': r'\pi ',
    'μ': r'\mu ', 'α': r'\alpha ', 'β': r'\beta ',
    'γ': r'\gamma ', 'σ': r'\sigma ', 'θ': r'\theta ', 'λ': r'\lambda ',
    'Δ': r'\Delta ', 'ψ': r'\psi ', 'φ': r'\phi ', 'Φ': r'\Phi ',
    'ρ': r'\rho ', 'ε': r'\varepsilon ', 'ω': r'\omega ', 'η': r'\eta ',
    'ξ': r'\xi ', 'τ': r'\tau ', 'ν': r'\nu ', 'ζ': r'\zeta ',
    'κ': r'\kappa ', 'Ω': r'\Omega ', '°': r'^{\circ}',
}

# 全角 ASCII（！～）统一转半角
_FULLWIDTH_ASCII = {c: chr(c - 0xFEE0) for c in range(0xFF01, 0xFF5F)}
_PRIME_CHARS = ("'", '\u2032', '\u2019')


def _escape_tex_text(text: str) -> str:
    """文本模式（\\text{…}）下的转义：只处理 TeX 保留符号，不放宏"""
    return ''.join(_MATH_ESCAPES.get(c, c) for c in text)


# 正在渲染的上下标层数。° 在上标里本身就是一个上标 run，写成 ^{\circ} 会多套
# 一层：Word 里 $90^{°}$ 输出 90^{\circ}（对），但 90^{^{\circ}} 再往返一次就
# 涨成三层，再多跑几次还会继续涨。
_SCRIPT_DEPTH = 0


def _render_script(elem) -> str:
    """渲染上下标里的内容（里面的 ° 不再自己套一层 ^{\\circ}）"""
    global _SCRIPT_DEPTH
    _SCRIPT_DEPTH += 1
    try:
        return _render_math(elem)
    finally:
        _SCRIPT_DEPTH -= 1


def _escape_math(text: str) -> str:
    """数学模式下的转义（全角写法、希腊字母等转成 LaTeX 宏）"""
    text = text.translate(_FULLWIDTH_ASCII)
    out = []
    for c in text:
        if c == '°' and _SCRIPT_DEPTH:
            # 已经在 ^{…} 里了，直接写 \circ，别再加一层 ^{}
            out.append(r'\circ ')
        elif c in _MATH_SYMBOLS:
            out.append(_MATH_SYMBOLS[c])
        else:
            out.append(_MATH_ESCAPES.get(c, c))
    return ''.join(out)


def _math_text(text: str) -> str:
    """公式里的普通文本：含中文时用 \\text 包裹，避免被当成变量"""
    if not text:
        return ''
    text = text.translate(_FULLWIDTH_ASCII)
    if _CJK_RE.search(text):
        # \text 内只能放普通字符，放宏会让部分渲染器报错
        return r'\text{' + _escape_tex_text(text) + '}'
    return _escape_math(text)


def _as_script(value: str) -> str:
    """上下标内容：多字母英文（min/max 等）按正体，撇号用 \\prime"""
    if not value:
        return ''
    if value in _PRIME_CHARS:
        return r'\prime'
    if len(value) > 1 and _MATH_FUNC_RE.match(value):
        return r'\mathrm{' + value + '}'
    return value


def _math_children(elem, skip=()) -> str:
    parts = []
    for child in elem:
        if child.tag in skip:
            continue
        parts.append(_render_math(child))
    return ''.join(parts)


def _math_val(parent, tag, default=None):
    """读取 m:xxxPr 里的属性值（OMML 的属性在 m 命名空间，不是 w）"""
    pr = parent.find(_m(tag)) if parent is not None else None
    if pr is None:
        return default
    val = pr.get(_m('val'))
    if val is None:
        val = pr.get(qn('w:val'))
    return default if val is None else val


def _math_flag(parent, tag) -> bool:
    """读取 m:xxxHide 之类的开关（缺省即关闭）"""
    pr = parent.find(_m(tag)) if parent is not None else None
    if pr is None:
        return False
    val = pr.get(_m('val'))
    if val is None:
        val = pr.get(qn('w:val'))
    return val is None or str(val).lower() in ('1', 'on', 'true')


def _render_math_run(elem) -> str:
    """m:r → 公式里的文字"""
    texts = []
    for child in elem:
        if child.tag == _m('t'):
            texts.append(child.text or '')
        elif child.tag in (_m('br'), _m('tab'), qn('w:br'), qn('w:tab')):
            texts.append(' ')
    text = ''.join(texts)
    if not text:
        return ''

    rpr = elem.find(_m('rPr'))
    upright = False
    if rpr is not None:
        # sty="p"（普通体）/ scr="roman" 都是正体，nor 表示普通文本
        upright = (_math_val(rpr, 'sty') == 'p'
                   or _math_val(rpr, 'scr') == 'roman'
                   or rpr.find(_m('nor')) is not None)
    if upright and _MATH_FUNC_RE.match(text.strip()):
        return r'\mathrm{' + _escape_math(text.strip()) + '}'
    return _math_text(text)


# m:d 里只包着一个 m:m 时，说明这是 pmatrix/bmatrix 这类带定界符的矩阵；
# 定界符是环境名的一部分，丢了就不只是排版问题（圆括号矩阵和无括号矩阵含义不同）
_MATRIX_ENV_BY_DELIM = {
    ('(', ')'): 'pmatrix',
    ('[', ']'): 'bmatrix',
    ('{', '}'): 'Bmatrix',
    ('|', '|'): 'vmatrix',
    ('‖', '‖'): 'Vmatrix',
}


def _render_math_delimiter(elem) -> str:
    """m:d → \\left( … \\right)"""
    pr = elem.find(_m('dPr'))
    beg, end, sep = '(', ')', '|'
    if pr is not None:
        beg = _math_val(pr, 'begChr', '(')
        end = _math_val(pr, 'endChr', ')')
        sep = _math_val(pr, 'sepChr', '|')
    parts = []
    for child in elem:
        if child.tag != _m('e'):
            continue
        parts.append(_render_math(child))
    inner = (f' \\mathrel{{{_escape_math(sep)}}} '.join(parts) if len(parts) > 1
             else ''.join(parts))
    if len(parts) == 1 and inner.startswith(r'\begin{matrix}'):
        env = _MATRIX_ENV_BY_DELIM.get((beg, end))
        if env:
            return (inner.replace(r'\begin{matrix}', rf'\begin{{{env}}}', 1)
                         .replace(r'\end{matrix}', rf'\end{{{env}}}', 1))
    left = r'\left' if beg else r'\left.'
    right = r'\right' if end else r'\right.'
    return f'{left}{_escape_math(beg)}{inner}{right}{_escape_math(end)}'


def _render_math_nary(elem) -> str:
    """m:nary → 求和/积分等 n 元运算符"""
    pr = elem.find(_m('naryPr'))
    chr_ = '∫'
    und_limits = False
    if pr is not None:
        chr_ = _math_val(pr, 'chr', '∫')
        und_limits = _math_val(pr, 'limLoc', 'subSup') == 'undOvr'
    op = _MATH_CHARS.get(chr_) or _escape_math(chr_)

    sub = sup = body = ''
    for child in elem:
        if child.tag == _m('sub'):
            sub = _render_script(child)
        elif child.tag == _m('sup'):
            sup = _render_script(child)
        elif child.tag == _m('e'):
            body = _render_math(child)
    if pr is not None:
        if _math_flag(pr, 'subHide'):
            sub = ''
        if _math_flag(pr, 'supHide'):
            sup = ''

    scripts = ''
    if sub:
        scripts += f'_{{{sub}}}'
    if sup:
        scripts += f'^{{{sup}}}'
    if und_limits:
        scripts = r'\limits' + scripts
    return f'{op}{scripts} {body}'


def _render_math_matrix(elem) -> str:
    """m:m（mr 里是 m:e 单元格）/ m:eqArr（每个 m:e 就是一行）

    eqArr 的一行是若干 run 顺序拼起来的「一行内容」，不是按 & 排开的单元格：
    拿 & 去连 run 会凭空造出对齐点，往返一次 & 就翻一倍（`a & = & b` 变成
    `a & & & = & & & b`，再往返还会涨）。这里直接拼接。
    """
    rows = []
    aligned = False
    for child in elem:
        if child.tag == _m('mr'):
            rows.append(' & '.join(_render_math(c) for c in child
                                   if c.tag == _m('e')))
        elif child.tag == _m('e'):
            aligned = True
            rows.append(''.join(_render_math(c) for c in child))
    env = 'aligned' if aligned else 'matrix'
    body = ' \\\\ '.join(rows)
    return f'\\begin{{{env}}}{body}\\end{{{env}}}'


def _render_math(elem) -> str:
    """把一个 OMML 元素渲染为 LaTeX"""
    tag = elem.tag
    if tag == _m('t'):
        return _math_text(elem.text or '')
    if tag == _m('r'):
        return _render_math_run(elem)
    if tag == _m('f'):
        num = den = ''
        for child in elem:
            if child.tag == _m('num'):
                num = _render_math(child)
            elif child.tag == _m('den'):
                den = _render_math(child)
        pr = elem.find(_m('fPr'))
        if _math_val(pr, 'type') == 'noBar':
            return f'{num or "1"}/{den or "1"}'
        return f'\\frac{{{num or "1"}}}{{{den or "1"}}}'
    if tag in (_m('sSub'), _m('sSup'), _m('sSubSup'), _m('limLow'), _m('limUpp')):
        skip = {_m('sSubPr'), _m('sSupPr'), _m('sSubSupPr'),
                _m('limLowPr'), _m('limUppPr')}
        base = sub = sup = lim = ''
        for child in elem:
            if child.tag in skip:
                continue
            if child.tag == _m('e'):
                base = _render_math(child)
            elif child.tag == _m('sub'):
                sub = _render_script(child)
            elif child.tag == _m('sup'):
                sup = _render_script(child)
            elif child.tag == _m('lim'):
                lim = _render_script(child)
        low, high = _as_script(sub), _as_script(sup)
        if tag == _m('limLow'):
            low = _as_script(lim)
        elif tag == _m('limUpp'):
            high = _as_script(lim)
        out = base
        if low:
            out += f'_{{{low}}}'
        if high:
            out += f'^{{{high}}}'
        return out
    if tag == _m('rad'):
        pr = elem.find(_m('radPr'))
        deg = ''
        body = ''
        for child in elem:
            if child.tag == _m('deg'):
                deg = _render_math(child)
            elif child.tag == _m('e'):
                body = _render_math(child)
        if pr is not None and _math_flag(pr, 'degHide'):
            deg = ''
        return f'\\sqrt[{deg}]{{{body}}}' if deg else f'\\sqrt{{{body}}}'
    if tag == _m('d'):
        return _render_math_delimiter(elem)
    if tag == _m('nary'):
        return _render_math_nary(elem)
    if tag in (_m('m'), _m('eqArr')):
        return _render_math_matrix(elem)
    if tag == _m('func'):
        name = ''
        for child in elem:
            if child.tag == _m('fName'):
                raw = ''.join(t.text or '' for t in child.iter(_m('t'))).strip()
                name = (r'\mathrm{' + _escape_math(raw) + '}'
                        if _MATH_FUNC_RE.match(raw) else _math_text(raw))
        body = ''
        for child in elem:
            if child.tag == _m('e'):
                body = _render_math(child)
        return f'{name}{body}'
    if tag == _m('acc') or tag == _m('groupChr'):
        pr = elem.find(_m('accPr'))
        if pr is None:
            pr = elem.find(_m('groupChrPr'))
        chr_ = _math_val(pr, 'chr', '\u0302')
        if tag == _m('groupChr'):
            macro = {chr(0x23DF): r'\underbrace', chr(0x23DE): r'\overbrace'}.get(
                chr_, r'\underbrace')
        else:
            macro = _MATH_ACCENTS.get(chr_, r'\hat')
        body = low = high = ''
        for child in elem:
            if child.tag == _m('e'):
                body = _render_math(child)
            elif child.tag == _m('sub'):
                low = _render_math(child)
            elif child.tag == _m('sup'):
                high = _render_math(child)
        if tag == _m('groupChr') and low:
            return f'{macro}{{{body}}}_{{{low}}}'
        if high:
            return f'{macro}{{{body}}}^{{{high}}}'
        return f'{macro}{{{body}}}'
    if tag == _m('bar'):
        pr = elem.find(_m('barPr'))
        pos = _math_val(pr, 'pos', 'bot')
        body = ''
        for child in elem:
            if child.tag == _m('e'):
                body = _render_math(child)
        macro = r'\overline' if pos == 'top' else r'\underline'
        return f'{macro}{{{body}}}'
    if tag in (_m('box'), _m('border'), _m('phant')):
        # 边框/框注/幻影只起视觉作用，保留内容即可
        return _math_children(elem, skip=(tag + 'Pr',))
    if tag == _m('oMath'):
        return _math_children(elem)
    if tag == _m('oMathPara'):
        return _math_children(elem, skip=(_m('oMathParaPr'),))
    if tag in _MATH_CONTAINERS:
        # m:e / m:num / m:den / m:sub / m:sup / m:lim / m:deg 等纯容器
        return _math_children(elem)
    # m:ctrlPr / m:argPr / m:aln 等无内容元素
    return ''


def _trim_macro_space(body: str) -> str:
    r"""宏名（最长字母串）后面跟着非字母时，把映射带出的分隔空格去掉

    σ→`\\sigma ` 的映射带尾随空格：`\\sigma a` 必须有它，否则粘成未知宏
    `\\sigmaa`（σa 连排常在同一 run 里，事后从字符串里找不回这个边界，
    只能靠映射阶段把空格带上）。但空格是否多余只有后文能判断：
    宏名一律按「最长字母串」解析（与 TeX 一致），后面跟着的不是字母时，
    这个空格只是映射的副产品（`\\sigma ]`、`\\sigma=`），去掉才幂等；
    后面是字母时保留一个分隔空格（`\sigma a`）；跟的是 `\` 时同样去掉
    （反斜杠本身就终结了宏名）。
    """
    out = []
    i, n = 0, len(body)
    while i < n:
        ch = body[i]
        if ch == '\\' and i + 1 < n and body[i + 1].isalpha():
            j = i + 1
            while j < n and body[j].isalpha():
                j += 1
            out.append(body[i:j])
            if j < n and body[j] in ' \t':
                # 宏名后的空格：看空格之后再往后是什么，决定去留
                k = j
                while k < n and body[k] in ' \t':
                    k += 1
                if k < n and body[k].isalpha():
                    out.append(' ')
                i = k
            else:
                i = j
        else:
            out.append(ch)
            i += 1
    return ''.join(out)


def render_math(elem) -> str:
    """OMML 公式 → LaTeX 片段（$$…$$ 或 $…$）"""
    body = _render_math(elem).strip()
    if not body:
        return ''
    # 数学模式里连续空格没有语义（LaTeX 自己会忽略），但 md2docx 的 LaTeX→OMML
    # 会把源码里的空白写成一个空 run，来回一趟就多出空格（`w_{i}` 前变两个空格）。
    # 统一压成一个，往返才稳定。
    body = re.sub(r'[ \t]{2,}', ' ', body)
    # 宏名的分隔空格：映射阶段统一带上，这里按后文裁剪（见 _trim_macro_space）
    body = _trim_macro_space(body)
    if elem.tag == _m('oMathPara'):
        return f'$${body}$$'
    return f'${body}$'


# ══════════════════════════════════════════════════════════════════
# Word 解析
# ══════════════════════════════════════════════════════════════════

HEADING_LEVEL_MAP = {
    "Heading 1": 1, "Heading 2": 2, "Heading 3": 3,
    "Heading 4": 4, "Heading 5": 5, "Heading 6": 6,
    "标题 1": 1, "标题 2": 2, "标题 3": 3,
    "标题 4": 4, "标题 5": 5, "标题 6": 6,
}

# Word 内置标题样式只到 9 级，Markdown 只支持 1-6 级，7 级以上统一压到 6 级
_HEADING_STYLE_RE = re.compile(r'^(?:heading|标题)\s*(\d{1,2})$', re.IGNORECASE)
# 中文模板常把标题样式改名成「1级标题」「一级标题」这类，名字匹配不到就靠大纲级别
_HEADING_CN_STYLE_RE = re.compile(r'^([0-9一二三四五六七八九十]{1,3})\s*级\s*标题$')
_HEADING_MAX_LEVEL = 6

_CN_DIGIT_VALUE = {'零': 0, '一': 1, '二': 2, '三': 3, '四': 4, '五': 5,
                    '六': 6, '七': 7, '八': 8, '九': 9}


def _cn_to_int(text: str) -> Optional[int]:
    """中文数字转整数（一~九十九），认不出时返回 None"""
    if '十' not in text:
        return _CN_DIGIT_VALUE.get(text)
    head, _, tail = text.partition('十')
    tens = _CN_DIGIT_VALUE.get(head, 1) if head else 1
    ones = _CN_DIGIT_VALUE.get(tail, 0) if tail else 0
    if head and head not in _CN_DIGIT_VALUE:
        return None
    if tail and tail not in _CN_DIGIT_VALUE:
        return None
    return tens * 10 + ones


def heading_level_of(style_name: str) -> Optional[int]:
    """返回段落样式对应的 Markdown 标题级别（1-6），非标题返回 None"""
    if not style_name:
        return None
    level = HEADING_LEVEL_MAP.get(style_name)
    if level:
        return level
    name = style_name.strip()
    m = _HEADING_STYLE_RE.match(name)
    if m:
        return min(int(m.group(1)), _HEADING_MAX_LEVEL)
    m = _HEADING_CN_STYLE_RE.match(name)
    if m:
        raw = m.group(1)
        value = int(raw) if raw.isdigit() else _cn_to_int(raw)
        if value:
            return min(value, _HEADING_MAX_LEVEL)
    return None


class HeadingResolver:
    """按段落样式判定 Markdown 标题级别

    优先看 w:outlineLvl（大纲级别）：Word 的导航窗格与目录都按它认标题，
    中文模板自定义的「1级标题」这类样式名虽然千奇百怪，却一定带大纲级别，
    比按名字猜可靠。样式名匹配只作为没有大纲级别时的兜底。
    """

    def __init__(self, doc=None):
        self._doc = doc
        self._styles = {}   # styleId -> {'outline': int|None, 'basedOn': str|None}
        self._cache = {}    # styleId -> 大纲级别

    def load(self) -> "HeadingResolver":
        root = None
        try:
            root = self._doc.styles.element
        except Exception:
            root = None
        if root is None:
            return self

        for st in root.findall(qn('w:style')):
            # 字符样式没有大纲级别，只有段落样式才可能是标题
            if st.get(qn('w:type')) != 'paragraph':
                continue
            sid = st.get(qn('w:styleId'))
            if not sid:
                continue
            ppr = st.find(qn('w:pPr'))
            outline = None
            if ppr is not None:
                ol = ppr.find(qn('w:outlineLvl'))
                if ol is not None:
                    outline = _to_int(ol.get(qn('w:val')))
            based = st.find(qn('w:basedOn'))
            self._styles[sid] = {
                'outline': outline,
                'basedOn': based.get(qn('w:val')) if based is not None else None,
            }
        return self

    def _style_outline(self, style_id, depth=0):
        """样式的大纲级别，没写就沿 basedOn 继承"""
        if not style_id or depth > 10:
            return None
        if style_id in self._cache:
            return self._cache[style_id]
        info = self._styles.get(style_id)
        if info is None:
            return None
        value = info['outline']
        if value is None:
            value = self._style_outline(info['basedOn'], depth + 1)
        self._cache[style_id] = value
        return value

    def level_of(self, para) -> Optional[int]:
        """段落对应的 Markdown 标题级别（1-6），非标题返回 None"""
        ppr = para._element.find(qn('w:pPr'))
        if ppr is not None:
            ol = ppr.find(qn('w:outlineLvl'))
            if ol is not None:
                value = _to_int(ol.get(qn('w:val')))
                if value is not None:
                    # 段落自己写了大纲级别就以它为准；9 表示「正文」，
                    # 说明作者把标题降级了，不能再按样式当成标题
                    if 0 <= value < 9:
                        return min(value + 1, _HEADING_MAX_LEVEL)
                    return None

        style_id, style_name = _para_style(para)
        outline = self._style_outline(style_id)
        if outline is not None:
            # 样式定下的大纲级别同样权威（9 = 正文，不再按样式名猜标题）
            if 0 <= outline < 9:
                return min(outline + 1, _HEADING_MAX_LEVEL)
            return None
        return heading_level_of(style_name)

    def is_explicit_body(self, para) -> bool:
        """段落是否显式声明为「正文」（outlineLvl >= 9）

        这种段落即使文字形如「1.1 概述」也不能再由 fix_headings 猜成标题。
        段落自己写的大纲级别优先于样式继承。
        """
        ppr = para._element.find(qn('w:pPr'))
        if ppr is not None:
            ol = ppr.find(qn('w:outlineLvl'))
            if ol is not None:
                value = _to_int(ol.get(qn('w:val')))
                if value is not None:
                    return value >= 9

        style_id, _ = _para_style(para)
        outline = self._style_outline(style_id)
        return outline is not None and outline >= 9



# 块级容器：Word 会把整段内容（封面、文档属性、目录等）包在 w:sdt 里
_BODY_CONTAINER_TAGS = frozenset((
    qn('w:sdt'), qn('w:customXml'), qn('w:ins'), qn('w:moveTo'),
))
_TOC_GALLERIES = ('table of contents', '目录')


def _is_toc_control(elm) -> bool:
    """内容控件是否为 Word 自动生成的目录（Table of Contents）"""
    if elm.tag != qn('w:sdt'):
        return False
    pr = elm.find(qn('w:sdtPr'))
    if pr is None:
        return False
    obj = pr.find(qn('w:docPartObj'))
    if obj is None:
        return False
    gallery = obj.find(qn('w:docPartGallery'))
    val = (gallery.get(qn('w:val')) or '') if gallery is not None else ''
    return val.strip().lower() in _TOC_GALLERIES


def _iter_body_blocks(container, host):
    """按文档顺序遍历正文块，穿透 w:sdt 等块级容器

    封面页、文档属性等内容常被包在 w:sdt 里，只遍历 w:body 的直接子元素会整块丢失。
    目录控件跳过：它是自动生成的索引，页码在 markdown 里没有意义。
    """
    for child in container:
        tag = child.tag
        if tag == qn('w:p'):
            yield Paragraph(child, host)
        elif tag == qn('w:tbl'):
            yield Table(child, host)
        elif tag in _BODY_CONTAINER_TAGS and not _is_toc_control(child):
            content = child.find(qn('w:sdtContent'))
            yield from _iter_body_blocks(content if content is not None else child, host)


def parse_docx(path: str) -> list:
    """解析 .docx 文件，返回按文档顺序排列的 Block 列表"""
    _STYLE_CACHE.clear()  # 样式查询缓存只在同一份文档内有效
    doc = Document(path)
    blocks = []

    numbering = NumberingResolver(doc).load()
    headings = HeadingResolver(doc).load()

    # Paragraph/Table 需要 body 容器对象来访问 part、样式等
    host = getattr(doc, '_body', None) or doc
    list_counter = 0

    for elm in _iter_body_blocks(doc.element.body, host):
        if isinstance(elm, Paragraph):
            para = elm
            text = _render_paragraph(para, list_counter, doc, numbering, headings)
            if not text.strip():
                continue
            is_heading = headings.level_of(para) is not None
            is_numbered = _is_numbered_list(para)
            is_bullet = _is_bullet_list(para)

            if is_heading:
                # 标题不参与正文列表计数
                list_counter = 0
            elif is_numbered:
                list_counter += 1
            elif not is_bullet:
                list_counter = 0

            blocks.append(Block(
                type="paragraph", text=text,
                numbered=(is_heading or is_numbered or is_bullet
                          or bool(numbering and numbering.has_number(para))),
                explicit_body=headings.is_explicit_body(para),
            ))
        else:
            header_flags = _table_header_flags(elm)
            # 先决定输出形式：HTML 路径与 GFM 路径都会推进单元格里的自动编号，
            # 两边都跑一遍会让编号重复递增（6.4.2 变成 6.4.3）
            if _table_needs_html(elm):
                # 只有合并单元格要整表写成 HTML；嵌套表格与单元格里的换行
                # 在 GFM 路径里用行内 HTML（<table>、<br>）表达
                html = _render_html_table(elm, doc, _table_header_rows(elm), numbering)
                if html:
                    blocks.append(Block(type="html_table", html=html))
            else:
                data = _extract_table_grid(elm, doc, numbering)
                headers, rows = process_table_data(data, header_flags)
                if headers and rows:
                    blocks.append(Block(type="table", headers=headers, rows=rows))

    blocks = merge_consecutive_tables(blocks)
    blocks = merge_broken_paragraphs(blocks)
    blocks = fix_headings(blocks)
    return blocks


def _has_bottom_border(para) -> bool:
    """段落有可见的下边框（md2docx 用它表示 `---` 分隔线）"""
    ppr = para._element.find(qn('w:pPr'))
    if ppr is None:
        return False
    pbdr = ppr.find(qn('w:pBdr'))
    if pbdr is None:
        return False
    bottom = pbdr.find(qn('w:bottom'))
    if bottom is None:
        return False
    return bottom.get(qn('w:val')) not in (None, 'nil', 'none')


def _render_paragraph(para, list_counter: int, doc=None, numbering=None,
                      headings=None) -> str:
    """渲染段落为 Markdown 文本（含样式前缀、Word 自动编号与行内格式）"""
    if headings is not None:
        level = headings.level_of(para)
    else:
        style_name = _para_style(para)[1] or ""
        level = heading_level_of(style_name)

    inline = _render_inline(para, doc)
    # 只有一个下边框、没有文字的段落是分隔线（md2docx 写的就是这个）
    if not inline.strip() and _has_bottom_border(para):
        return "---"
    # 自动编号（含「表%1.%2-%3」这类自定义序号）不在文本里，需按 numbering.xml 补回
    prefix = numbering.prefix_for(para) if numbering else ""

    if level:
        # 标题不能跨行：分页符/分栏符/换行符一律压成空格
        title = _collapse_spaces(inline)
        if not title:
            return ""
        if prefix:
            title = prefix + title
        return f"{'#' * level} {title}"

    if _is_bullet_list(para):
        if prefix:
            return prefix + inline.lstrip()
        return f"- {inline}"
    if _is_numbered_list(para):
        if prefix:
            return prefix + inline.lstrip()
        return f"{list_counter + 1}. {inline}"

    if _is_quote(para):
        # 引用块：与 md2docx 的 Quote 样式形成闭环，往返不掉 `>`
        body = inline.strip()
        if not body:
            return ""
        return f"> {prefix}{body}" if prefix else f"> {body}"

    if prefix:
        return prefix + inline.lstrip()
    return inline


def _collapse_spaces(text: str) -> str:
    """把换行、制表符与连续空白压成单个空格"""
    return re.sub(r'\s+', ' ', text).strip()


# w:sdt 是文档属性/封面域与修订插入所用的容器，漏掉它们整段文字都会丢失；
# w:del / w:moveFrom 故意排除，删掉的内容不该出现。
# w:fldSimple 不在这里：简单域要单独处理，HYPERLINK 域的地址只写在域代码里
_INLINE_CONTAINER_TAGS = frozenset((
    qn('w:sdt'), qn('w:ins'), qn('w:moveTo'),
    qn('w:smartTag'), qn('w:bdo'), qn('w:dir'),
))

# mc:AlternateContent 里 mc:Choice 是新版本、mc:Fallback 是旧版本兼容写法，
# 两边内容一样，只取一个，否则同一段文字会被算两遍
MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'


def _mc(tag: str) -> str:
    """兼容性标记（mc:*）元素的 qname"""
    return f'{{{MC_NS}}}{tag}'


def _render_inline(para, doc=None) -> str:
    """渲染段落的行内内容：run 的加粗/斜体/删除线 + 超链接 + 内容控件/域"""
    return _render_inline_children(para._element, doc)


def _render_inline_children(parent, doc=None) -> str:
    """递归渲染元素下的行内内容，容器元素（内容控件/域/修订插入）要展开

    先拆成「文本 + 加粗/斜体/删除线」片段，相邻且格式相同的片段合并后再加标记，
    否则 Word 里被拆成多个 run 的同一句话会变成 **甲****乙** 这样的碎标记。
    """
    segs = []
    _collect_segments(parent, doc, segs)
    return _segments_to_markdown(segs)


def _collect_segments(parent, doc, segs):
    """把元素下的行内内容拆成 InlineSeg 片段（文字 + 格式 + 链接地址）"""
    _collect_segments_from(list(parent), doc, segs)


def _collect_segments_from(children, doc, segs):
    """按顺序处理一组行内子元素

    复杂域在 Word 里是「域开始 + 域代码 + 域结果 + 域结束」好几个兄弟节点，
    要整体识别，否则 HYPERLINK 域的地址（只写在域代码里）会整个丢掉。
    """
    i = 0
    n = len(children)
    while i < n:
        child = children[i]
        tag = child.tag
        if tag == qn('w:r'):
            field = _field_hyperlink(children, i, doc)
            if field is not None:
                url, text, nxt = field
                if text:
                    segs.append(InlineSeg(text, url=url or None))
                i = nxt
                continue
            circled = _field_circled_char(children, i)
            if circled is not None:
                text, nxt = circled
                segs.append(InlineSeg(text))
                i = nxt
                continue
            segs.extend(_run_segments(child, doc))
        elif tag == qn('w:hyperlink'):
            # 一个超链接整体算一个片段：链接文字自己的加粗等标记留在括号里面，
            # 写成 [**文字**](url) 而不是 **[文字](url)**，后者回转成 Word 时
            # md2docx 认不出链接，会把 URL 当正文写出来
            url = _hyperlink_target(child, doc)
            inner = []
            _collect_segments(child, doc, inner)
            text = _segments_to_markdown(inner)
            if text:
                segs.append(InlineSeg(text, url=url or None))
        elif tag == qn('w:fldSimple'):
            instr = child.get(qn('w:instr')) or ''
            circled = _eq_ac_text(instr)
            if circled:
                # 带圈字符域没有文字结果，直接还原成 ① 这样的字符
                segs.append(InlineSeg(circled))
            else:
                # 简单域：HYPERLINK 域的地址写在 w:instr 域代码里，不在文字里
                url = _hyperlink_in_instr(instr)
                inner = []
                _collect_segments(child, doc, inner)
                if url:
                    text = _segments_to_markdown(inner)
                    if text:
                        segs.append(InlineSeg(text, url=url))
                else:
                    # 不是链接域就按普通片段处理，免得加粗标记被拆成 **甲****乙**
                    segs.extend(inner)
        elif tag in _INLINE_CONTAINER_TAGS:
            content = child.find(qn('w:sdtContent'))
            _collect_segments(content if content is not None else child, doc, segs)
        elif tag in (_m('oMath'), _m('oMathPara')):
            text = render_math(child)
            if text:
                segs.append(InlineSeg(text))
        elif tag == _mc('AlternateContent'):
            branch = _mc_branch(child)
            if branch is not None:
                canvas = _canvas_image_segments(branch, doc)
                if canvas is not None:
                    segs.extend(canvas)
                else:
                    _collect_segments_from(list(branch), doc, segs)
        i += 1


def _run_segments(r_element, doc=None) -> list:
    """把 run 拆成若干 InlineSeg 片段（文字 + 加粗/斜体/删除线/上下标/下划线）

    文本框、图形里的内容单独渲染：里面的超链接才算得上链接，
    直接抽 w:t 只能拿到文字，地址会丢。
    """
    rpr = r_element.find(qn('w:rPr'))
    bold = italic = strike = underline = False
    vert = ""
    if rpr is not None:
        bold = _switch_on(rpr.find(qn('w:b')))
        italic = _switch_on(rpr.find(qn('w:i')))
        strike = _switch_on(rpr.find(qn('w:strike')))
        underline = (_underline_on(rpr.find(qn('w:u')))
                     and not _in_hyperlink(r_element))
        vert = _vert_align(rpr.find(qn('w:vertAlign')))

    segs = []
    texts = []

    def flush():
        if texts:
            segs.append(InlineSeg("".join(texts), bold, italic, strike, None,
                                  vert, underline))
            del texts[:]

    for node in r_element:
        tag = node.tag
        if tag == qn('w:t'):
            texts.append(_escape_md_text(node.text or ""))
        elif tag in (qn('w:br'), qn('w:cr')):
            texts.append(_render_break(node))
        elif tag == qn('w:tab'):
            texts.append("\t")
        elif tag in (qn('w:drawing'), qn('w:pict'), qn('w:object')):
            canvas = _canvas_image_segments(node, doc)
            box = canvas if canvas is not None else _drawing_segments(node, doc)
            if box:
                flush()
                segs.extend(box)
        elif tag == _mc('AlternateContent'):
            branch = _mc_branch(node)
            if branch is not None:
                canvas = _canvas_image_segments(branch, doc)
                box = canvas if canvas is not None else _drawing_segments(branch, doc)
                if box:
                    flush()
                    segs.extend(box)
        else:
            # 其他子元素（如 w:ruby 的注音）继续往里找文字
            for sub in node.iter(qn('w:t')):
                texts.append(_escape_md_text(sub.text or ""))
    flush()
    return segs


def _mc_branch(node):
    """mc:AlternateContent 里要采用的分支

    优先用 mc:Choice（Word 2010 之后的写法），没有才退回 mc:Fallback。
    """
    choice = node.find(_mc('Choice'))
    if choice is not None:
        return choice
    return node.find(_mc('Fallback'))


def _textbox_segments(node, doc=None) -> list:
    """文本框（w:drawing / w:pict）里的内容，转成行内片段

    文本框里的内容按段落单独渲染，里面的超链接才不会丢。
    """
    segs = []
    for txbx in node.iter(qn('w:txbxContent')):
        for para in txbx.findall(qn('w:p')):
            inner = []
            _collect_segments(para, doc, inner)
            text = _segments_to_markdown(inner)
            if text:
                segs.append(InlineSeg(text))
    return segs


def _textbox_text(node, doc=None) -> str:
    """文本框里的文字（扁平文本，图片不算 —— 含图片要用 _drawing_text）"""
    return "".join(seg.text for seg in _textbox_segments(node, doc))


# 正文里原样出现的 Markdown 行内记号必须转义，否则 md2docx 会把它当成格式：
# 1*2*3=6 会被读成「1<em>2</em>3=6」，星号消失；`代码`、[链接]、~~删除~~ 同理。
# 竖线由表格渲染单独转义（GFM 单元格里的 \| 已有专门处理），
# $ 与 < 分别走公式 / HTML 标签的解析路径，不在这里动。
_MD_ESCAPE_RE = re.compile(r'([\\`*_~\[\]])')


def _escape_md_text(text: str) -> str:
    """把正文里原样出现的 Markdown 记号转义成 \\X"""
    return _MD_ESCAPE_RE.sub(r'\\\1', text)


def _segments_to_markdown(segs) -> str:
    """合并相邻同格式片段，再渲染成 Markdown 行内标记

    链接片段（url 非空）不参与合并，也不再套加粗等标记——它的文字里已经带好了。
    上下标/下划线写成 <sup>/<sub>/<u>，并且包在 **…** 最外层：md2docx 先认
    这些标签、再把标签里的 **粗体** 交给行内格式解析；反过来写成
    `**<sup>2</sup>**` 会把两个星号当正文写进 Word。
    """
    merged = []
    for seg in segs:
        if not seg.text:
            continue
        if seg.url is None and merged:
            prev = merged[-1]
            if prev.url is None and (
                    prev.bold, prev.italic, prev.strike, prev.vert,
                    prev.underline) == (
                    seg.bold, seg.italic, seg.strike, seg.vert,
                    seg.underline):
                merged[-1] = prev._replace(text=prev.text + seg.text)
                continue
        merged.append(seg)

    parts = []
    for seg in merged:
        if seg.url is not None:
            parts.append(f"[{seg.text}]({seg.url})")
            continue
        text = seg.text
        # 标记的嵌套顺序要跟 md2docx 的解析顺序对上：它先认 <sup>/<sub>/<u>，
        # 再认 ~~删除~~、**粗体**、*斜体*。所以标签包在最外层、删除线在
        # Markdown 标记的最外层，写成 ~~***文字***~~ 而不是 ***~~文字~~***
        # （后者会让 *** 的配对错位，反引号以外的标记被当正文写进 Word）。
        if seg.italic:
            text = f"*{text}*"
        if seg.bold:
            text = f"**{text}**"
        if seg.strike:
            text = f"~~{text}~~"
        if seg.underline:
            text = f"<u>{text}</u>"
        if seg.vert == "sup":
            text = f"<sup>{text}</sup>"
        elif seg.vert == "sub":
            text = f"<sub>{text}</sub>"
        parts.append(text)
    return "".join(parts)


def _render_break(elem) -> str:
    """换行符的文本表示

    分页符与分栏符只是排版指令，转成换行会把标题从中间截断，故丢弃。
    """
    if elem.tag == qn('w:br') and elem.get(qn('w:type')) in ('page', 'column'):
        return ""
    return "\n"


def _hyperlink_target(hl_element, doc=None) -> str:
    """取超链接的目标地址，没有地址时返回空串

    外部链接的地址写在 r:id 指向的关系里；文档内部的书签链接只有 w:anchor，
    统一转成 Markdown 的「#锚点」形式，否则这个链接会被整个丢掉。
    """
    url = ""
    rid = hl_element.get(qn('r:id'))
    if rid and doc is not None:
        try:
            rel = doc.part.rels.get(rid)
        except Exception:
            rel = None
        if rel is not None:
            url = rel.target_ref or ""
    if not url:
        # 文档内部的书签链接：w:anchor 是书签名，w:docLocation 是完整位置
        anchor = hl_element.get(qn('w:anchor')) or hl_element.get(qn('w:docLocation'))
        if anchor:
            url = "#" + anchor
    return url if isinstance(url, str) else str(url)


# HYPERLINK 域代码：HYPERLINK "地址" \l "书签" \o "提示文字"
# \l 是文档内部的书签链接，\o 等开关只是提示信息，摘掉后剩下的才是地址
_HYPERLINK_FIELD_RE = re.compile(r'\s*HYPERLINK\b', re.IGNORECASE)
_FIELD_SWITCH_RE = re.compile(r'\\[a-zA-Z]\s*(?:"[^"]*"|\S+)')
_QUOTED_RE = re.compile(r'"([^"]*)"')
_ANCHOR_SWITCH_RE = re.compile(r'\\l\s+"([^"]*)"', re.IGNORECASE)
_URL_RE = re.compile(r'(?:https?://|mailto:|file:|ftp:)\S+', re.IGNORECASE)


def _hyperlink_in_instr(instr: str) -> str:
    """从 HYPERLINK 域代码里取链接地址，取不到返回空串"""
    if not instr or not _HYPERLINK_FIELD_RE.match(instr):
        return ""
    anchor = _ANCHOR_SWITCH_RE.search(instr)
    if anchor:
        return "#" + anchor.group(1)
    rest = _FIELD_SWITCH_RE.sub(' ', instr)
    m = _QUOTED_RE.search(rest)
    if m:
        return m.group(1)
    m = _URL_RE.search(rest)
    if m:
        return m.group(0)
    return ""


def _is_field_begin(element) -> bool:
    """元素是不是复杂域的「域开始」"""
    for node in element.iter(qn('w:fldChar')):
        if node.get(qn('w:fldCharType')) == 'begin':
            return True
    return False


def _scan_field(children, index):
    """扫描复杂域，返回 (域代码, 域结果起始下标, 域结束下标)

    域结果起始下标为 None 表示这个域没有结果（还没更新过）。
    """
    if not _is_field_begin(children[index]):
        return "", None, None
    instr = []
    sep = None
    end = None
    j = index
    while j < len(children):
        for node in children[j].iter():
            if node.tag == qn('w:instrText'):
                instr.append(node.text or "")
            elif node.tag == qn('w:fldChar'):
                kind = node.get(qn('w:fldCharType'))
                if kind == 'separate' and sep is None:
                    sep = j
                elif kind == 'end':
                    end = j
                    break
        if end is not None:
            break
        j += 1
    return "".join(instr), sep, end


def _field_hyperlink(children, index, doc=None):
    """识别复杂域，若是 HYPERLINK 域就返回 (地址, 显示文字, 下一个待处理下标)

    Word 里插入的超链接除了 w:hyperlink 元素，还可能写成复杂域：
    「域开始 → 域代码 HYPERLINK "地址" → 域结果 → 域结束」。
    这种域的地址不在 w:t 里，不单独识别就会整个丢掉。
    """
    instr, sep, end = _scan_field(children, index)
    if end is None:
        return None
    url = _hyperlink_in_instr(instr)
    if not url:
        return None
    text = ""
    if sep is not None:
        inner = []
        _collect_segments_from(children[sep + 1:end], doc, inner)
        text = _segments_to_markdown(inner)
    return url, text, end + 1


# Word 的「带圈字符」写成 EQ \o\ac(圈符,字符) 域，往往没有 w:t 缓存结果，
# 只抽 w:t 会把整个圈号丢掉。\o 是叠加开关，\ac 的两个参数分别是圈符与圈内字符。
_EQ_AC_RE = re.compile(r'\\ac\s*\(\s*([^,()\s])\s*,\s*([^()]*?)\s*\)', re.IGNORECASE)

# 中文数字也有现成的带圈码位（U+3280~U+3289），比退化成「一」更好
_CIRCLED_IDEOGRAPHS = {
    '一': '\u3280', '二': '\u3281', '三': '\u3282', '四': '\u3283', '五': '\u3284',
    '六': '\u3285', '七': '\u3286', '八': '\u3287', '九': '\u3288', '十': '\u3289',
}


def _unicode_circled(text: str):
    """把圈内字符映射成 Unicode 带圈字符；覆盖不到时返回 None

    数字 0→⓪、1~9→①~⑨、10→⑩、11~20→⓫~⓴；
    大写字母→Ⓐ~Ⓩ、小写字母→ⓐ~ⓩ、中文数字→㊀~㊉。多字符映射不了。
    """
    ideograph = _CIRCLED_IDEOGRAPHS.get(text)
    if ideograph:
        return ideograph
    if text.isascii() and text.isdigit():
        n = int(text)
        if n == 0:
            return '\u24ea'
        if 1 <= n <= 9:
            return chr(0x2460 + n - 1)
        if n == 10:
            return '\u2469'
        if 11 <= n <= 20:
            return chr(0x246a + n - 11)
        return None
    if len(text) != 1:
        return None
    cp = ord(text)
    if 'A' <= text <= 'Z':
        return chr(0x24b6 + cp - ord('A'))
    if 'a' <= text <= 'z':
        return chr(0x24d0 + cp - ord('a'))
    return None


def _eq_ac_text(instr: str) -> str:
    """解析 EQ \\o\\ac 域代码，返回还原后的文本；不是带圈域返回空串

    优先还原成 Unicode 带圈字符（①②Ⓐ…）；圈符不是圆圈或码位覆盖不到时，
    退化为圈内字符本身——去掉圈也仍能表达内容。
    """
    if not instr or not re.match(r'\s*eq\b', instr, re.IGNORECASE):
        return ""
    m = _EQ_AC_RE.search(instr)
    if not m:
        return ""
    accent, inner = m.group(1), m.group(2).strip()
    if not inner:
        return ""
    if accent in ('○', '〇', '◯', 'O', 'o'):
        circled = _unicode_circled(inner)
        if circled is not None:
            return circled
    return inner


def _field_circled_char(children, index):
    """识别复杂 EQ 带圈字符域，返回 (还原文本, 下一个待处理下标)；不是则返回 None"""
    if not _is_field_begin(children[index]):
        return None
    instr, _, end = _scan_field(children, index)
    if end is None:
        return None
    text = _eq_ac_text(instr)
    if not text:
        return None
    # 域结果里的 run 一并跳过，避免和缓存文字重复
    return text, end + 1


def _is_bullet_list(para) -> bool:
    """判断是否为无序列表项"""
    style_name = _para_style(para)[1] or ""
    if "List Bullet" in style_name or "项目符号" in style_name:
        return True
    ppr = para._element.find(qn('w:pPr'))
    if ppr is not None:
        numpr = ppr.find(qn('w:numPr'))
        if numpr is not None:
            numfmt = numpr.find(qn('w:numFmt'))
            return numfmt is not None and numfmt.get(qn('w:val')) == 'bullet'
    return False


def _is_numbered_list(para) -> bool:
    """判断是否为有序列表项"""
    style_name = _para_style(para)[1] or ""
    if "List Number" in style_name or "编号" in style_name:
        return True
    ppr = para._element.find(qn('w:pPr'))
    if ppr is not None:
        numpr = ppr.find(qn('w:numPr'))
        if numpr is not None:
            numfmt = numpr.find(qn('w:numFmt'))
            if numfmt is None:
                return False
            return numfmt.get(qn('w:val')) in ('decimal', 'chineseCounting')
    return False


_QUOTE_STYLE_NAMES = frozenset((
    'Quote', 'Intense Quote', 'Block Text',
    '引用', '明显引用', '引文', '块引用',
))


def _is_quote(para) -> bool:
    """判断是否为引用块（Quote 样式），Markdown 里用 `> ` 前缀表达

    只认样式，不认「手工缩进 + 左边框」—— 那类排版与普通段落无法可靠区分，
    强行识别会把正文误判成引用。样式名按英文名与中文 Word 的本地化名一起匹配。
    """
    style_name = _para_style(para)[1] or ""
    name = style_name.strip()
    if not name:
        return False
    if name in _QUOTE_STYLE_NAMES:
        return True
    return bool(re.search(r'(?i)quote|引用|引文', name))


def _table_rows(tbl):
    """遍历属于本表的行

    .iter() 会把嵌套表格的行也遍历出来，而嵌套表格的文字已经通过 _tc_text()
    记在父单元格里，会造成重复；但行也可能被包在 w:sdt 等容器里，不能简单用
    findall 只取直接子元素。这里按「最近的 w:tbl 祖先是不是本表」判断。
    """
    for tr in tbl._element.iter(qn('w:tr')):
        parent = tr.getparent()
        while parent is not None and parent.tag != qn('w:tbl'):
            parent = parent.getparent()
        if parent is tbl._element:
            yield tr


def _extract_table_grid(tbl, doc=None, numbering=None) -> list:
    """提取表格为二维网格，正确处理合并单元格"""
    grid = []
    vmerge_pending = {}
    grid_cols = _table_grid_cols(tbl)

    for tr in _table_rows(tbl):
        row = []
        col_idx = 0
        tc_list = list(tr.findall(qn('w:tc')))
        tc_iter = iter(tc_list)

        while col_idx < grid_cols or tc_iter:
            try:
                tc = next(tc_iter)
            except StopIteration:
                break

            tcpr = tc.find(qn('w:tcPr'))
            grid_span = 1
            vmerge_state = "none"
            if tcpr is not None:
                gs = tcpr.find(qn('w:gridSpan'))
                if gs is not None:
                    try:
                        grid_span = int(gs.get(qn('w:val'), '1'))
                    except ValueError:
                        grid_span = 1
                vm = tcpr.find(qn('w:vMerge'))
                if vm is not None:
                    val = vm.get(qn('w:val'))
                    vmerge_state = "restart" if val == "restart" else "continue"

            cell_text = _tc_text(tc, doc, numbering)

            if vmerge_state == "restart":
                for i in range(grid_span):
                    vmerge_pending[col_idx + i] = cell_text if i == 0 else ""
                row.append(cell_text)
                for _ in range(grid_span - 1):
                    row.append("")
                col_idx += grid_span
            elif vmerge_state == "continue":
                for i in range(grid_span):
                    row.append(vmerge_pending.get(col_idx + i, ""))
                col_idx += grid_span
            else:
                for i in range(grid_span):
                    vmerge_pending.pop(col_idx + i, None)
                row.append(cell_text)
                for _ in range(grid_span - 1):
                    row.append("")
                col_idx += grid_span

        if row:
            grid.append(row)

    if not grid:
        return [[cell.text for cell in row.cells] for row in tbl.rows]
    return grid


def _table_grid_cols(tbl) -> int:
    """获取表格的网格列数（tblGrid 的 gridCol 数量）"""
    tbl_grid = tbl._element.find(qn('w:tblGrid'))
    if tbl_grid is not None:
        return len(list(tbl_grid.iter(qn('w:gridCol'))))
    first_row = next(_table_rows(tbl), None)
    if first_row is not None:
        return len(list(first_row.iter(qn('w:tc'))))
    return 0


class _TableRef:
    """只带 _element 的表格外壳

    _table_rows/_table_header_flags 只认 tbl._element；嵌套表格是从 lxml
    里取的 w:tbl，包一层就能复用同一套行遍历。
    """

    __slots__ = ('_element',)

    def __init__(self, element):
        self._element = element


def _table_has_merge(tbl) -> bool:
    """表格里是否有横向或纵向合并单元格"""
    for tr in _table_rows(tbl):
        for tc in tr.findall(qn('w:tc')):
            tcpr = tc.find(qn('w:tcPr'))
            if tcpr is None:
                continue
            if tcpr.find(qn('w:vMerge')) is not None:
                return True
            gs = tcpr.find(qn('w:gridSpan'))
            if gs is not None:
                try:
                    if int(gs.get(qn('w:val'), '1')) > 1:
                        return True
                except ValueError:
                    pass
    return False


def _para_hidden(p_element) -> bool:
    """段落标记是否被设为隐藏文字

    有的文档会把跨页表格里多余的编号段落整段隐藏（w:pPr/w:rPr/w:vanish），
    但它们仍然参与 Word 的编号计数：隐藏段落占号、不显示。渲染时跳过文字、
    照常推进编号，才能得到与 Word 一致的 6.4.1、6.4.2……
    """
    ppr = p_element.find(qn('w:pPr'))
    if ppr is None:
        return False
    rpr = ppr.find(qn('w:rPr'))
    if rpr is None:
        return False
    return _switch_on(rpr.find(qn('w:vanish')))


def _table_needs_html(tbl) -> bool:
    """是否需要整表输出成 HTML

    只有合并单元格必须用 HTML 表达。嵌套表格不改变外层形式：外层照旧走
    GFM，内层表格压成一行 HTML 塞进单元格（mdviewer 与 md2docx 都认）。
    """
    return _table_has_merge(tbl)


def _table_header_rows(tbl) -> int:
    """重复标题行占据的行数；整张表都标成标题行时按 0 处理"""
    flags = _table_header_flags(tbl)
    count = 0
    for flag in flags:
        if not flag:
            break
        count += 1
    return 0 if count >= len(flags) else count


# 单元格里由 docx2md 自己生成的行内标签（<sup>/<sub>/<u>）：转义之后要还原回来，
# 否则 < 被转成 &lt;，Word 里就变成字面量 <sup>2</sup>
_CELL_TAG_RE = re.compile(r'&lt;(/?)(sup|sub|u|b|i|strong|em)&gt;')


def _html_escape_cell(text: str) -> str:
    """单元格文本转成 HTML 片段：特殊字符转义，换行写成 <br>"""
    text = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    text = _CELL_TAG_RE.sub(r'<\1\2>', text)
    text = text.replace('\r\n', '\n').replace('\r', '\n')
    return text.replace('\n', '<br>')


def _render_html_table(tbl, doc, header_rows: int = 0, numbering=None,
                       compact: bool = False) -> str:
    """把带合并单元格/嵌套表格的表格写成 HTML

    不复用 _extract_table_grid：那里会把 rowspan 的续行文字补进每一行、
    把 colspan 拆成空格子，正好丢掉 HTML 需要的合并信息。这里按原始
    w:tc 顺序摆放，保留 gridSpan / vMerge；单元格里的嵌套表格会递归渲染成
    内层 <table>。

    compact=True 时整张表拼成一行（不带换行）：它要作为 GFM 表格的一个
    单元格，换行会把外层表格的行截断。
    """
    rows = []
    for tr in _table_rows(tbl):
        cells = []
        col = 0
        for tc in tr.findall(qn('w:tc')):
            tcpr = tc.find(qn('w:tcPr'))
            span = 1
            vstate = 'none'
            if tcpr is not None:
                gs = tcpr.find(qn('w:gridSpan'))
                if gs is not None:
                    try:
                        span = max(int(gs.get(qn('w:val'), '1')), 1)
                    except ValueError:
                        span = 1
                vm = tcpr.find(qn('w:vMerge'))
                if vm is not None:
                    vstate = 'restart' if vm.get(qn('w:val')) == 'restart' else 'continue'
            nested = []
            cells.append({
                'col': col,
                'span': span,
                'v': vstate,
                'text': _tc_text(tc, doc, numbering, nested),
                'nested': nested,
                'rowspan': 1,
            })
            col += span
        if cells:
            rows.append(cells)

    if not rows:
        return ''

    # vMerge 的续行单元格只记录在下方各行里，rowspan 要从 restart 往下数
    for r, row in enumerate(rows):
        for cell in row:
            if cell['v'] != 'restart':
                continue
            for r2 in range(r + 1, len(rows)):
                cont = next((c for c in rows[r2]
                             if c['col'] == cell['col'] and c['v'] == 'continue'), None)
                if cont is None:
                    break
                cell['rowspan'] += 1

    header_rows = max(0, min(header_rows, len(rows)))
    lines = ['<table>']
    for r, row in enumerate(rows):
        lines.append('<tr>')
        tag = 'th' if r < header_rows else 'td'
        for cell in row:
            # 续行单元格由上面 restart 单元格的 rowspan 覆盖，不再单独输出
            if cell['v'] == 'continue':
                continue
            attrs = ''
            if cell['rowspan'] > 1:
                attrs += f' rowspan="{cell["rowspan"]}"'
            if cell['span'] > 1:
                attrs += f' colspan="{cell["span"]}"'
            text = _html_escape_cell(cell['text'])
            for ti, sub in enumerate(cell['nested']):
                text = text.replace(
                    f"\x00NT{ti}\x00",
                    _render_html_table(sub, doc, _table_header_rows(sub),
                                       numbering, compact=compact))
            lines.append(f'<{tag}{attrs}>{text}</{tag}>')
        lines.append('</tr>')
    lines.append('</table>')
    return ''.join(lines) if compact else '\n'.join(lines)


def _table_header_flags(tbl) -> list:
    """逐行读取 Word 的「重复标题行」标记

    比按文字猜可靠；行序与 _extract_table_grid 一致，长度对不上时调用方会退回猜测。
    """
    flags = []
    # 必须与 _extract_table_grid 用同一套行遍历，否则嵌套表格会让长度对不上
    for tr in _table_rows(tbl):
        trpr = tr.find(qn('w:trPr'))
        flags.append(trpr is not None and trpr.find(qn('w:tblHeader')) is not None)
    return flags


class _ParaRef:
    """只带 _element 的段落外壳

    NumberingResolver 的方法只用到 _element，表格单元格里的 w:p 不是
    python-docx 的 Paragraph 对象，包一层就能复用同一套编号计算。
    """

    __slots__ = ('_element',)

    def __init__(self, element):
        self._element = element


def _tc_text(tc_element, doc=None, numbering=None, nested_tables=None) -> str:
    """提取 tc 元素的文本（含公式的 LaTeX 形式与超链接）

    段落与 w:br 保留为换行：HTML 表格输出写 <br>，GFM 表格的 clean_cell()
    也会把换行转成 <br>，不会被折成空格丢掉。
    nested_tables 传入列表时，嵌套表格先记下元素、单元格里只留占位符，
    由 _render_html_table() 转义完文字后再换成真正的 <table>（否则 <table>
    会被当成文字转义）；传 None 时说明外层是 GFM 表格，内层表格直接压成
    一行 HTML 插进单元格。
    """
    parts = []
    _collect_cell_text(tc_element, doc, parts, numbering, nested_tables)
    return "".join(parts).strip("\n")


def _collect_cell_text(parent, doc, parts, numbering=None, nested_tables=None):
    """递归收集单元格里的内容

    单元格里的超链接要跟正文里一样转成 Markdown 链接：
    只抽 w:t 能拿到文字，链接地址会丢（表格里的参考链接、文献列表很常见）。
    带编号的段落要补上 Word 自动编号（表格里的 6.4.2、(1)(2) 只在
    numbering.xml 里，文字里没有）；隐藏段落只推进编号，不输出文字。
    """
    children = list(parent)
    i = 0
    n = len(children)
    while i < n:
        child = children[i]
        tag = child.tag
        if tag == qn('w:t'):
            parts.append(_escape_md_text(child.text or ""))
        elif tag == qn('w:r'):
            circled = _field_circled_char(children, i)
            if circled is not None:
                text, nxt = circled
                parts.append(text)
                i = nxt
                continue
            _collect_cell_run_text(child, doc, parts)
        elif tag == qn('w:hyperlink'):
            url = _hyperlink_target(child, doc)
            inner = []
            _collect_cell_text(child, doc, inner, numbering, nested_tables)
            text = "".join(inner)
            if text:
                parts.append(f"[{text}]({url})" if url else text)
        elif tag == qn('w:fldSimple'):
            instr = child.get(qn('w:instr')) or ''
            circled = _eq_ac_text(instr)
            if circled:
                parts.append(circled)
            else:
                url = _hyperlink_in_instr(instr)
                inner = []
                _collect_cell_text(child, doc, inner, numbering, nested_tables)
                text = "".join(inner)
                if text:
                    parts.append(f"[{text}]({url})" if url else text)
        elif tag in _INLINE_CONTAINER_TAGS:
            content = child.find(qn('w:sdtContent'))
            _collect_cell_text(content if content is not None else child, doc,
                               parts, numbering, nested_tables)
        elif tag in (_m('oMath'), _m('oMathPara')):
            parts.append(_render_cell_math(child))
        elif tag in (qn('w:drawing'), qn('w:pict'), qn('w:object')):
            canvas = _canvas_image_segments(child, doc)
            parts.append("".join(s.text for s in canvas) if canvas is not None
                         else _drawing_text(child, doc))
        elif tag == _mc('AlternateContent'):
            branch = _mc_branch(child)
            if branch is not None:
                canvas = _canvas_image_segments(branch, doc)
                parts.append("".join(s.text for s in canvas) if canvas is not None
                             else _drawing_text(branch, doc))
        elif tag == qn('w:tbl'):
            # 嵌套表格不能拍平成文字：渲染成 HTML <table> 塞进外层单元格
            nested_tbl = _TableRef(child)
            if nested_tables is not None:
                # 外层走 HTML：先占位，等文字转义完再换成 <table>
                token = f"\x00NT{len(nested_tables)}\x00"
                nested_tables.append(nested_tbl)
                parts.append(token)
            else:
                # 外层走 GFM：单元格不能跨行，内层表格压成一行 HTML
                parts.append(_render_html_table(
                    nested_tbl, doc, _table_header_rows(nested_tbl),
                    numbering, compact=True))
                parts.append("\n")
        elif tag == qn('w:p'):
            prefix = ""
            if numbering is not None:
                # 隐藏段落也要调用一次，让编号计数与 Word 一致
                prefix = numbering.prefix_for(_ParaRef(child))
            if _para_hidden(child) and not _para_has_content(child):
                # 只有隐藏的空段落才整段跳过（Word 里它只占编号不显示）；
                # 段落标记隐藏但正文可见的段落照常输出文字
                i += 1
                continue
            inner = []
            _collect_cell_text(child, doc, inner, numbering, nested_tables)
            text = "".join(inner)
            if text.strip():
                parts.append(prefix + text)
                # 单元格里的多个段落用换行分隔（两条渲染路径都会写成 <br>）
                parts.append("\n")
            elif prefix:
                # 只有编号没有文字的单元格（如序号列）：别在 </td> 前留空格
                parts.append(prefix.rstrip())
                parts.append("\n")
        else:
            # 段落、行、单元格等容器继续往下找
            _collect_cell_text(child, doc, parts, numbering, nested_tables)
        i += 1


def _collect_cell_run_text(r_element, doc, parts):
    """收集一个 run 里的内容（文字、公式、图片、文本框）

    图片要用 _drawing_text：w:drawing/w:pict 的内容不会靠 _textbox_segments
    里 txbxContent 递归带出来，只抽文本框会把单元格里的图片整体丢掉
    （连 `<!-- image: … -->` 占位注释都没有）。

    run 自己的上标/下标/下划线要写成 <sup>/<sub>/<u>：单元格走的是这条
    独立的收集路径，不经过 _run_segments，忘了这里表格里的 m2、m3 就退回
    普通文字。
    """
    prefix = suffix = ""
    rpr = r_element.find(qn('w:rPr'))
    if rpr is not None:
        if _underline_on(rpr.find(qn('w:u'))) and not _in_hyperlink(r_element):
            prefix += "<u>"
            suffix = "</u>" + suffix
        vert = _vert_align(rpr.find(qn('w:vertAlign')))
        if vert:
            prefix += f"<{vert}>"
            suffix = f"</{vert}>" + suffix

    inner = []
    for node in r_element:
        tag = node.tag
        if tag == qn('w:t'):
            inner.append(_escape_md_text(node.text or ""))
        elif tag in (qn('w:br'), qn('w:cr')):
            inner.append(_render_break(node))
        elif tag == qn('w:tab'):
            inner.append(" ")
        elif tag in (_m('oMath'), _m('oMathPara')):
            inner.append(_render_cell_math(node))
        elif tag in (qn('w:drawing'), qn('w:pict'), qn('w:object')):
            canvas = _canvas_image_segments(node, doc)
            inner.append("".join(s.text for s in canvas) if canvas is not None
                         else _drawing_text(node, doc))
        elif tag == _mc('AlternateContent'):
            branch = _mc_branch(node)
            if branch is not None:
                canvas = _canvas_image_segments(branch, doc)
                inner.append("".join(s.text for s in canvas) if canvas is not None
                             else _drawing_text(branch, doc))
        else:
            # 其他子元素（如 w:ruby 的注音）继续往里找文字
            for sub in node.iter(qn('w:t')):
                inner.append(_escape_md_text(sub.text or ""))

    text = "".join(inner)
    if text:
        parts.append(prefix + text + suffix)


def _render_cell_math(node) -> str:
    """单元格里的公式

    块级公式是 m:oMathPara 里再套一个 m:oMath，两个都渲染一遍公式就会重复出现，
    所以只认外层的 oMathPara。
    """
    if node.tag == _m('oMath'):
        parent = node.getparent()
        if parent is not None and parent.tag == _m('oMathPara'):
            return ""
    return render_math(node)


# ══════════════════════════════════════════════════════════════════
# 主入口
# ══════════════════════════════════════════════════════════════════

def convert(docx_path: str) -> str:
    """将 docx 转换为 markdown 文本"""
    global _MEDIA, _CANVASES
    # 图片导出到 `<同名>_media/`：无论 CLI 还是当库调用都写盘，
    # md 里写的相对路径按「md 与 docx 同目录同名」约定计算
    src = Path(docx_path)
    media_dir = f"{src.stem}_media"
    # 绘图画布先整图渲染（Word→PDF→裁剪），没有画布时是空字典、不启动 Word
    _CANVASES = _render_canvases(docx_path)
    _MEDIA = _MediaDir(src.parent / media_dir, media_dir)
    try:
        return render(parse_docx(docx_path))
    finally:
        _MEDIA = None
        _CANVASES = None


def _convert_one(src: Path) -> bool:
    """将单个 docx 文件转换为同目录同名的 md 文件，成功返回 True"""
    # _MEDIA 在 convert() 里设置与复位
    try:
        content = convert(str(src))
    except Exception as e:
        print(f"转换失败: {src}: {e}", file=sys.stderr)
        return False

    out_path = src.with_suffix(".md")
    try:
        out_path.write_text(content, encoding="utf-8")
    except OSError as e:
        print(f"写入失败: {out_path}: {e}", file=sys.stderr)
        return False

    print(f"已生成: {out_path}")
    return True


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        prog="docx2md",
        description="将 Word (.docx) 文件转换为 Markdown，输出同目录同名 .md 文件",
    )
    parser.add_argument("path", nargs="?", help="docx 文件路径（与 -d 二选一）")
    parser.add_argument("-d", "--dir", metavar="DIR", help="将目录下所有 docx 文件转换为 md 文件")
    args = parser.parse_args(argv)

    # 目录模式：转换目录下所有 docx
    if args.dir:
        dir_path = Path(args.dir)
        if not dir_path.is_dir():
            print(f"错误: 目录不存在: {dir_path}", file=sys.stderr)
            return 1
        docx_files = sorted(dir_path.glob("*.docx"))
        if not docx_files:
            print(f"错误: 目录中没有 .docx 文件: {dir_path}", file=sys.stderr)
            return 1
        success = 0
        for f in docx_files:
            if _convert_one(f):
                success += 1
        print(f"完成: 成功 {success} / 共 {len(docx_files)} 个文件")
        return 0 if success == len(docx_files) else 1

    # 单文件模式
    if not args.path:
        parser.error("必须提供文件路径或 -d/--dir 目录")
    src = Path(args.path)
    if not src.exists():
        print(f"错误: 文件不存在: {src}", file=sys.stderr)
        return 1
    if src.suffix.lower() != ".docx":
        print(f"错误: 仅支持 .docx 文件: {src}", file=sys.stderr)
        return 1

    return 0 if _convert_one(src) else 1


if __name__ == "__main__":
    sys.exit(main())
