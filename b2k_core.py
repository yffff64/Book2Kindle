# -*- coding: utf-8 -*-
"""
Book2Kindle core
Convert TXT / DOCX / PDF / HTML / Markdown into a clean EPUB 3
optimized for Kindle Paperwhite 3 (6-inch, 300 ppi), and optionally
call Calibre's ebook-convert to produce MOBI / AZW3.

Only Python standard library is required for TXT / DOCX / HTML / Markdown.
PDF needs PyMuPDF (``pip install pymupdf``).
Cover generation uses Pillow if available; otherwise it is skipped.
MOBI / AZW3 output needs Calibre (ebook-convert).
"""

from __future__ import annotations

import codecs
import html
import json
import os
import posixpath
import re
import shutil
import statistics
import subprocess
import tempfile
import uuid
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timezone
from html.parser import HTMLParser
from pathlib import Path
from typing import Callable, Iterable
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

APP_NAME = "Book2Kindle"
APP_DIR = Path(__file__).resolve().parent
CONFIG_FILE = APP_DIR / "config.json"

SUPPORTED_EXTS = {
    ".txt", ".docx", ".doc", ".pdf", ".html", ".htm",
    ".md", ".markdown", ".epub",
}

LogFunc = Callable[[str], None]


def _noop_log(msg: str) -> None:
    pass


class ConversionError(RuntimeError):
    pass


class CalibreNotFoundError(ConversionError):
    pass


# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------

@dataclass
class Chapter:
    title: str
    body: str  # XHTML fragment


@dataclass
class Book:
    title: str
    author: str = "佚名"
    language: str = "zh"
    chapters: list[Chapter] = field(default_factory=list)
    assets: dict[str, bytes] = field(default_factory=dict)
    cover: bytes | None = None
    warnings: list[str] = field(default_factory=list)
    _asset_keys: dict[str, str] = field(default_factory=dict, repr=False)

    def add_asset(self, data: bytes, ext: str = ".png", key: str | None = None) -> str | None:
        """Store an image asset and return its file name inside OEBPS/images."""
        if not data:
            return None
        ext = (ext or ".png").lower()
        if ext == ".jpeg":
            ext = ".jpg"
        if not ext.startswith("."):
            ext = "." + ext
        if ext not in {".jpg", ".png", ".gif", ".webp", ".bmp"}:
            ext = ".png"
        if key is not None and key in self._asset_keys:
            return self._asset_keys[key]
        name = f"img_{len(self.assets) + 1:04d}{ext}"
        self.assets[name] = data
        if key is not None:
            self._asset_keys[key] = name
        return name


# ---------------------------------------------------------------------------
# Text helpers
# ---------------------------------------------------------------------------

_CJK_RE = re.compile(
    r"[\u2e80-\u2fff\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff"
    r"\uf900-\ufaff\uff00-\uffef]"
)


def esc(text: str) -> str:
    return html.escape(str(text), quote=False)


def esc_attr(text: str) -> str:
    return html.escape(str(text), quote=True)


def strip_tags(fragment: str) -> str:
    return html.unescape(re.sub(r"<[^>]+>", "", fragment)).strip()


def has_cjk(text: str) -> bool:
    return bool(_CJK_RE.search(text or ""))


def guess_language(text: str) -> str:
    sample = text[:4000]
    cjk = len(_CJK_RE.findall(sample))
    letters = sum(ch.isalpha() for ch in sample)
    if letters and cjk / max(letters, 1) > 0.2:
        return "zh"
    if cjk > 10:
        return "zh"
    return "en"


def join_wrapped_lines(lines: Iterable[str]) -> str:
    out = ""
    for raw in lines:
        line = raw.strip()
        if not line:
            continue
        if not out:
            out = line
            continue
        if out.endswith("-") and len(out) >= 2 and out[-2].isalpha() and line[0].isalpha():
            out = out[:-1] + line
        elif _CJK_RE.search(out[-1]) or _CJK_RE.search(line[0]):
            out += line
        else:
            out += " " + line
    return out


def decode_bytes(data: bytes) -> tuple[str, str]:
    if data.startswith(codecs.BOM_UTF8):
        return data.decode("utf-8-sig"), "utf-8-sig"
    if data.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        return data.decode("utf-16"), "utf-16"
    for enc in ("utf-8", "gb18030", "big5", "utf-16-le"):
        try:
            text = data.decode(enc)
            if "\ufffd" not in text:
                return text, enc
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace"), "utf-8-replace"


def clean_chapter_title(text: str, fallback: str = "正文") -> str:
    text = re.sub(r"\s+", " ", text or "").strip()
    return text[:80] if text else fallback


def blocks_to_chapters(blocks: list[tuple[str, str]], default_title: str = "正文") -> list[Chapter]:
    """Split (tag, html) blocks into chapters at each h1."""
    chapters: list[Chapter] = []
    cur_title: str | None = None
    cur_parts: list[str] = []

    def flush() -> None:
        nonlocal cur_title, cur_parts
        if cur_parts:
            title = cur_title or default_title
            chapters.append(Chapter(title=clean_chapter_title(title, default_title), body="\n".join(cur_parts)))
        cur_title = None
        cur_parts = []

    for tag, fragment in blocks:
        if tag == "h1":
            flush()
            cur_title = strip_tags(fragment) or default_title
            cur_parts.append(fragment)
        else:
            cur_parts.append(fragment)
    flush()
    if not chapters:
        return []
    return chapters


# ---------------------------------------------------------------------------
# TXT
# ---------------------------------------------------------------------------

_TXT_CHAPTER_PATTERNS = [
    re.compile(r"^第\s*[0-9零〇一二三四五六七八九十百千万两]+\s*[章节回卷部篇集](?:\s|$|[：:、.\-·])"),
    re.compile(r"^(?:序章|序言|前言|序|楔子|引子|尾声|后记|番外|终章|附录)(?:\s|$|[：:、.\-·]).{0,40}$"),
    re.compile(r"^(?:Chapter|CHAPTER|Part|PART|Book|BOOK)\s+(?:\d+|[IVXLCDM]+)\b.{0,60}$"),
]


def _is_txt_heading(line: str) -> bool:
    s = line.strip()
    if not s or len(s) > 60:
        return False
    if s[-1] in "。！？；，,.;!?":
        return False
    return any(p.search(s) for p in _TXT_CHAPTER_PATTERNS)


def _paragraphs_from_lines(lines: list[str]) -> list[str]:
    """Turn raw lines into <p> fragments. Prefer blank-line separated paragraphs."""
    has_blank = any(not ln.strip() for ln in lines)
    paragraphs: list[str] = []
    if has_blank:
        buf: list[str] = []
        for ln in lines:
            if ln.strip():
                buf.append(ln)
            elif buf:
                text = join_wrapped_lines(buf)
                if text:
                    paragraphs.append(f"<p>{esc(text)}</p>")
                buf = []
        if buf:
            text = join_wrapped_lines(buf)
            if text:
                paragraphs.append(f"<p>{esc(text)}</p>")
    else:
        for ln in lines:
            text = ln.strip()
            if text:
                paragraphs.append(f"<p>{esc(text)}</p>")
    return paragraphs


def extract_txt(path: Path, log: LogFunc = _noop_log) -> Book:
    data = path.read_bytes()
    text, enc = decode_bytes(data)
    log(f"[TXT] 读取 {path.name}，编码：{enc}")
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")

    chapters: list[Chapter] = []
    cur_title: str | None = None
    cur_lines: list[str] = []

    has_heading = any(_is_txt_heading(ln) for ln in lines)
    if not has_heading:
        # 没有章节标题：按段落累计，约每 9000 字自动分块
        paras = _paragraphs_from_lines(lines)
        if not paras:
            raise ConversionError("TXT 文件为空")
        chunk_size = 9000
        buf: list[str] = []
        n = 1
        for p in paras:
            buf.append(p)
            if sum(len(x) for x in buf) >= chunk_size:
                title = f"第 {n} 部分"
                chapters.append(Chapter(title=title, body=f"<h1>{esc(title)}</h1>\n" + "\n".join(buf)))
                buf = []
                n += 1
        if buf:
            title = f"第 {n} 部分" if n > 1 else path.stem
            chapters.append(Chapter(title=title, body=f"<h1>{esc(title)}</h1>\n" + "\n".join(buf)))
        book = Book(title=path.stem, language=guess_language(text), chapters=chapters)
        log(f"[TXT] 未发现章节标题，按长度分为 {len(chapters)} 个章节")
        return book

    def flush() -> None:
        nonlocal cur_title, cur_lines
        paras = _paragraphs_from_lines(cur_lines)
        if paras:
            title = cur_title or ("正文" if chapters else path.stem)
            body = [f"<h1>{esc(clean_chapter_title(title))}</h1>"] + paras
            chapters.append(Chapter(title=clean_chapter_title(title), body="\n".join(body)))
        cur_title = None
        cur_lines = []

    for ln in lines:
        if _is_txt_heading(ln):
            flush()
            cur_title = ln.strip()
        else:
            cur_lines.append(ln)
    flush()

    if not chapters:
        raise ConversionError("TXT 文件中没有可提取的文字")

    book = Book(title=path.stem, language=guess_language(text), chapters=chapters)
    log(f"[TXT] 识别到 {len(chapters)} 个章节")
    return book


# ---------------------------------------------------------------------------
# DOCX
# ---------------------------------------------------------------------------

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_V = "{urn:schemas-microsoft-com:vml}"


def _docx_bool(el: ET.Element | None) -> bool:
    if el is None:
        return False
    val = el.get(_W + "val")
    return val not in ("0", "false", "False", "off", "none")


def _docx_styles(zf: zipfile.ZipFile) -> tuple[dict[str, str], dict[str, int]]:
    names: dict[str, str] = {}
    outlines: dict[str, int] = {}
    try:
        root = ET.fromstring(zf.read("word/styles.xml"))
    except Exception:
        return names, outlines
    for st in root.findall(_W + "style"):
        sid = st.get(_W + "styleId") or ""
        name_el = st.find(_W + "name")
        if name_el is not None:
            names[sid] = name_el.get(_W + "val") or sid
        ppr = st.find(_W + "pPr")
        if ppr is not None:
            ol = ppr.find(_W + "outlineLvl")
            if ol is not None:
                try:
                    outlines[sid] = int(ol.get(_W + "val") or 0)
                except ValueError:
                    pass
    return names, outlines


def _docx_heading_level(p: ET.Element, style_names: dict[str, str], style_outlines: dict[str, int]) -> int:
    ppr = p.find(_W + "pPr")
    if ppr is None:
        return 0
    style_id = ""
    st = ppr.find(_W + "pStyle")
    if st is not None:
        style_id = st.get(_W + "val") or ""
    ol = ppr.find(_W + "outlineLvl")
    if ol is not None:
        try:
            return max(1, min(6, int(ol.get(_W + "val") or 0) + 1))
        except ValueError:
            pass
    if style_id and style_id in style_outlines:
        return max(1, min(6, style_outlines[style_id] + 1))
    if style_id:
        label = (style_names.get(style_id, "") + " " + style_id).lower()
        m = re.search(r"(?:heading|标题)\s*([1-6])", label)
        if m:
            return int(m.group(1))
        if "title" in label or label.strip() in ("标题", "title"):
            return 1
    return 0


def _extract_docx_image(blip: ET.Element, rels: dict[str, str], zf: zipfile.ZipFile,
                        book: Book, names_in_zip: set[str]) -> str | None:
    rid = blip.get(_R + "embed") or blip.get(_R + "link")
    if not rid:
        return None
    target = rels.get(rid)
    if not target:
        return None
    target = target.replace("\\", "/")
    if target.startswith("/"):
        name = target.lstrip("/")
    else:
        name = posixpath.normpath(posixpath.join("word", target))
    if name not in names_in_zip:
        return None
    data = zf.read(name)
    ext = Path(name).suffix or ".png"
    asset = book.add_asset(data, ext, key=name)
    return asset


def extract_docx(path: Path, log: LogFunc = _noop_log) -> Book:
    try:
        zf = zipfile.ZipFile(path)
    except Exception as exc:
        raise ConversionError(f"无法打开 DOCX：{exc}") from exc

    with zf:
        names_in_zip = set(zf.namelist())
        if "word/document.xml" not in names_in_zip:
            raise ConversionError("不是有效的 .docx 文件")
        styles, outlines = _docx_styles(zf)
        rels: dict[str, str] = {}
        if "word/_rels/document.xml.rels" in names_in_zip:
            try:
                rroot = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
                for rel in rroot.findall(_REL + "Relationship"):
                    rid = rel.get("Id")
                    target = rel.get("Target")
                    if rid and target:
                        rels[rid] = target
            except Exception:
                pass

        # metadata
        doc_title = ""
        doc_author = ""
        if "docProps/core.xml" in names_in_zip:
            try:
                core = ET.fromstring(zf.read("docProps/core.xml"))
                t = core.find("{http://purl.org/dc/elements/1.1/}title")
                c = core.find("{http://purl.org/dc/elements/1.1/}creator")
                doc_title = (t.text or "").strip() if t is not None else ""
                doc_author = (c.text or "").strip() if c is not None else ""
            except Exception:
                pass

        doc_root = ET.fromstring(zf.read("word/document.xml"))
        body = doc_root.find(_W + "body")
        if body is None:
            raise ConversionError("DOCX 正文为空")

        book = Book(title=doc_title or path.stem, author=doc_author or "佚名")

        def render_run(r: ET.Element) -> str:
            rpr = r.find(_W + "rPr")
            bold = _docx_bool(rpr.find(_W + "b")) if rpr is not None else False
            italic = _docx_bool(rpr.find(_W + "i")) if rpr is not None else False
            underline = _docx_bool(rpr.find(_W + "u")) if rpr is not None else False
            pieces: list[str] = []
            for child in r:
                tag = child.tag
                if tag == _W + "t":
                    pieces.append(esc(child.text or ""))
                elif tag == _W + "tab":
                    pieces.append("&#160;&#160;&#160;&#160;")
                elif tag in (_W + "br", _W + "cr"):
                    pieces.append("<br/>")
                elif tag == _W + "noBreakHyphen":
                    pieces.append("-")
                elif tag == _W + "drawing":
                    for blip in child.iter(_A + "blip"):
                        asset = _extract_docx_image(blip, rels, zf, book, names_in_zip)
                        if asset:
                            pieces.append(f'<img src="../images/{asset}" alt=""/>')
                elif tag == _W + "pict":
                    for im in child.iter(_V + "imagedata"):
                        rid = im.get(_R + "id")
                        if rid and rid in rels:
                            target = rels[rid].replace("\\", "/")
                            name = posixpath.normpath(posixpath.join("word", target)) if not target.startswith("/") else target.lstrip("/")
                            if name in names_in_zip:
                                asset = book.add_asset(zf.read(name), Path(name).suffix or ".png", key=name)
                                if asset:
                                    pieces.append(f'<img src="../images/{asset}" alt=""/>')
            inner = "".join(pieces)
            if not inner:
                return ""
            if bold:
                inner = f"<strong>{inner}</strong>"
            if italic:
                inner = f"<em>{inner}</em>"
            if underline:
                inner = f"<u>{inner}</u>"
            return inner

        def render_inline(container: ET.Element) -> str:
            out: list[str] = []
            for child in container:
                tag = child.tag
                if tag == _W + "r":
                    out.append(render_run(child))
                elif tag == _W + "hyperlink":
                    rid = child.get(_R + "id")
                    inner = render_inline(child)
                    target = rels.get(rid or "")
                    if inner and target and target.startswith(("http://", "https://")):
                        out.append(f'<a href="{esc_attr(target)}">{inner}</a>')
                    else:
                        out.append(inner)
                elif tag in (_W + "ins", _W + "smartTag", _W + "sdt", _W + "sdtContent", _W + "fldSimple"):
                    out.append(render_inline(child))
            return "".join(out)

        def render_paragraph(p: ET.Element) -> tuple[str, str]:
            level = _docx_heading_level(p, styles, outlines)
            inner = render_inline(p).strip()
            if not inner:
                return "", ""
            has_img = "<img" in inner
            if has_img and not strip_tags(inner):
                return "figure", inner
            if level:
                return f"h{level}", f"<h{level}>{inner}</h{level}>"
            return "p", f"<p>{inner}</p>"

        def render_table(tbl: ET.Element) -> tuple[str, str]:
            rows_html: list[str] = []
            for tr in tbl.findall(_W + "tr"):
                cells: list[str] = []
                for tc in tr.findall(_W + "tc"):
                    cell_parts: list[str] = []
                    for p in tc.findall(_W + "p"):
                        tag, frag = render_paragraph(p)
                        if frag:
                            if tag.startswith("h"):
                                cell_parts.append(f"<p><strong>{inner_of(frag)}</strong></p>")
                            else:
                                cell_parts.append(frag)
                    cells.append(f"<td>{''.join(cell_parts) or '&#160;'}</td>")
                if cells:
                    rows_html.append("<tr>" + "".join(cells) + "</tr>")
            if not rows_html:
                return "", ""
            return "table", "<table><tbody>" + "".join(rows_html) + "</tbody></table>"

        def inner_of(tag_fragment: str) -> str:
            return re.sub(r"^<[^>]+>|</[^>]+>$", "", tag_fragment)

        blocks: list[tuple[str, str]] = []

        def walk(container: ET.Element) -> None:
            for child in container:
                tag = child.tag
                if tag == _W + "p":
                    t, frag = render_paragraph(child)
                    if frag:
                        blocks.append((t, frag))
                elif tag == _W + "tbl":
                    t, frag = render_table(child)
                    if frag:
                        blocks.append((t, frag))
                elif tag in (_W + "sdt", _W + "sdtContent", _W + "customXml"):
                    walk(child)

        walk(body)
        if not blocks:
            raise ConversionError("DOCX 中没有可提取的文字")
        # 常见结构：唯一的一级标题是书名，下面用二级标题分章
        if not doc_title and blocks and blocks[0][0] == "h1":
            h1_positions = [i for i, (t, _) in enumerate(blocks) if t == "h1"]
            h2_count = sum(1 for t, _ in blocks if t == "h2")
            if len(h1_positions) == 1 and h2_count >= 2 and len(blocks) > 1 and blocks[1][0] == "h2":
                doc_title = strip_tags(blocks[0][1]).strip()
                if doc_title:
                    book.title = doc_title
                blocks = blocks[1:]
        # 只有 h2 分节时，把 h2 当成章
        if not any(t == "h1" for t, _ in blocks) and any(t == "h2" for t, _ in blocks):
            promoted: list[tuple[str, str]] = []
            for tag, frag in blocks:
                if tag == "h2":
                    promoted.append(("h1", frag.replace("<h2>", "<h1>", 1).replace("</h2>", "</h1>", 1)))
                else:
                    promoted.append((tag, frag))
            blocks = promoted
        chapters = blocks_to_chapters(blocks, default_title=book.title)
        if not chapters:
            raise ConversionError("DOCX 中没有可提取的文字")
        # 去掉只有书名 h1 的空章节（常见于封面/扉页标题）
        cleaned: list[Chapter] = []
        for ch in chapters:
            if ch.title == book.title and len(strip_tags(ch.body)) <= len(book.title) + 2 and len(chapters) > 1:
                continue
            cleaned.append(ch)
        book.chapters = cleaned or chapters
        book.language = guess_language(" ".join(strip_tags(c.body) for c in book.chapters[:3]))
        log(f"[DOCX] 识别到 {len(book.chapters)} 个章节，图片 {len(book.assets)} 张")
        return book


# ---------------------------------------------------------------------------
# HTML sanitizer
# ---------------------------------------------------------------------------

_ALLOWED_TAGS = {
    "p", "h1", "h2", "h3", "h4", "h5", "h6", "br", "hr",
    "em", "strong", "b", "i", "u", "blockquote", "ul", "ol", "li",
    "table", "thead", "tbody", "tr", "td", "th", "pre", "code",
    "sup", "sub", "a", "img", "div",
}
_VOID_TAGS = {"br", "hr", "img"}
_DROP_CONTENT_TAGS = {"script", "style", "head", "title"}


class _HtmlToBlocks(HTMLParser):
    """Very small, conservative HTML -> XHTML fragment converter."""

    def __init__(self, base_dir: Path, book: Book):
        super().__init__(convert_charrefs=True)
        self.base_dir = base_dir
        self.book = book
        self.parts: list[str] = []
        self.stack: list[str] = []
        self.drop_depth = 0
        self.doc_title = ""
        self._in_title = False

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag = tag.lower()
        attrd = {k.lower(): (v or "") for k, v in attrs}
        if tag == "title":
            self._in_title = True
            return
        if tag in _DROP_CONTENT_TAGS:
            self.drop_depth += 1
            return
        if self.drop_depth:
            return
        if tag not in _ALLOWED_TAGS:
            return
        if tag == "img":
            src = attrd.get("src", "").strip()
            if src and not re.match(r"^(?:https?:)?//", src) and not src.startswith("data:"):
                p = (self.base_dir / src).resolve()
                try:
                    if p.is_file() and str(p).startswith(str(self.base_dir.resolve())):
                        data = p.read_bytes()
                        asset = self.book.add_asset(data, p.suffix or ".png", key=str(p))
                        if asset:
                            alt = esc_attr(attrd.get("alt", ""))
                            self.parts.append(f'<img src="../images/{asset}" alt="{alt}"/>')
                except Exception:
                    pass
            return
        if tag == "br":
            self.parts.append("<br/>")
            return
        if tag == "hr":
            self.parts.append("<hr/>")
            return
        if tag == "a":
            href = attrd.get("href", "").strip()
            if href.startswith(("http://", "https://")):
                self.parts.append(f'<a href="{esc_attr(href)}">')
                self.stack.append("a")
            else:
                self.stack.append("")
            return
        if tag == "div":
            self.stack.append("")
            return
        # strip all attrs except simple table colspan/rowspan (not needed)
        self.parts.append(f"<{tag}>")
        self.stack.append(tag)

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        tag = tag.lower()
        if tag in ("br", "hr", "img"):
            self.handle_starttag(tag, attrs)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag == "title":
            self._in_title = False
            return
        if tag in _DROP_CONTENT_TAGS:
            if self.drop_depth:
                self.drop_depth -= 1
            return
        if self.drop_depth or tag not in _ALLOWED_TAGS or tag in _VOID_TAGS:
            return
        # close up to matching item in stack
        if tag in self.stack:
            while self.stack:
                top = self.stack.pop()
                if top:
                    self.parts.append(f"</{top}>")
                if top == tag:
                    break

    def handle_data(self, data: str) -> None:
        if self._in_title:
            self.doc_title += data
            return
        if self.drop_depth:
            return
        if data.strip():
            self.parts.append(esc(data))

    def get_html(self) -> str:
        while self.stack:
            top = self.stack.pop()
            if top:
                self.parts.append(f"</{top}>")
        return "".join(self.parts)


def extract_html(path: Path, log: LogFunc = _noop_log) -> Book:
    raw = path.read_bytes()
    text, enc = decode_bytes(raw)
    log(f"[HTML] 读取 {path.name}，编码：{enc}")
    book = Book(title=path.stem)
    parser = _HtmlToBlocks(path.parent, book)
    parser.feed(text)
    parser.close()
    fragment = parser.get_html().strip()
    if not fragment:
        raise ConversionError("HTML 中没有可提取的正文")
    book.title = (parser.doc_title or "").strip() or path.stem
    # split top-level <h1> blocks roughly
    parts = re.split(r"(?=<h1>)", fragment)
    blocks: list[tuple[str, str]] = []
    for part in parts:
        part = part.strip()
        if not part:
            continue
        m = re.match(r"^(<h1>(.*?)</h1>)(.*)$", part, re.S | re.I)
        if m:
            blocks.append(("h1", m.group(1)))
            rest = m.group(3).strip()
            if rest:
                blocks.append(("div", rest))
        else:
            blocks.append(("div", part))
    book.chapters = blocks_to_chapters(blocks, default_title=book.title) or [Chapter(book.title, fragment)]
    book.language = guess_language(strip_tags(fragment))
    log(f"[HTML] 识别到 {len(book.chapters)} 个章节")
    return book


# ---------------------------------------------------------------------------
# Markdown
# ---------------------------------------------------------------------------

def _md_inline(text: str) -> str:
    s = esc(text)
    s = re.sub(r"`([^`]+)`", r"<code>\1</code>", s)
    s = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"(?<!\*)\*([^*\n]+)\*(?!\*)", r"<em>\1</em>", s)
    s = re.sub(r"\[([^\]]+)\]\((https?://[^)\s]+)\)", r'<a href="\2">\1</a>', s)
    return s


def extract_markdown(path: Path, log: LogFunc = _noop_log) -> Book:
    text, enc = decode_bytes(path.read_bytes())
    log(f"[MD] 读取 {path.name}，编码：{enc}")
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    blocks: list[tuple[str, str]] = []
    para: list[str] = []
    i = 0
    list_type: str | None = None
    list_items: list[str] = []

    def flush_para() -> None:
        nonlocal para
        if para:
            txt = join_wrapped_lines(para) if has_cjk("".join(para)) else " ".join(x.strip() for x in para)
            blocks.append(("p", f"<p>{_md_inline(txt)}</p>"))
            para = []

    def flush_list() -> None:
        nonlocal list_type, list_items
        if list_type and list_items:
            items = "".join(f"<li>{_md_inline(x)}</li>" for x in list_items)
            blocks.append(("div", f"<{list_type}>{items}</{list_type}>"))
        list_type = None
        list_items = []

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()
        # fenced code
        if stripped.startswith("```"):
            flush_para(); flush_list()
            code: list[str] = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code.append(lines[i])
                i += 1
            blocks.append(("div", "<pre><code>" + esc("\n".join(code)) + "</code></pre>"))
            i += 1
            continue
        if not stripped:
            flush_para(); flush_list(); i += 1; continue
        m = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if m:
            flush_para(); flush_list()
            level = len(m.group(1))
            title = m.group(2).strip().strip("#").strip()
            blocks.append((f"h{level}", f"<h{level}>{_md_inline(title)}</h{level}>"))
            i += 1; continue
        if re.match(r"^([-*_])\1{2,}\s*$", stripped):
            flush_para(); flush_list()
            blocks.append(("div", "<hr/>"))
            i += 1; continue
        m = re.match(r"^[-*+]\s+(.*)$", stripped)
        if m:
            flush_para()
            if list_type != "ul":
                flush_list(); list_type = "ul"
            list_items.append(m.group(1).strip()); i += 1; continue
        m = re.match(r"^\d+[.)]\s+(.*)$", stripped)
        if m:
            flush_para()
            if list_type != "ol":
                flush_list(); list_type = "ol"
            list_items.append(m.group(1).strip()); i += 1; continue
        if stripped.startswith("> "):
            flush_para(); flush_list()
            quote_lines = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                quote_lines.append(lines[i].strip()[1:].strip())
                i += 1
            blocks.append(("div", f"<blockquote><p>{_md_inline(' '.join(quote_lines))}</p></blockquote>"))
            continue
        if stripped == ">":
            flush_para(); flush_list()
            i += 1
            continue
        # pipe table
        if "|" in stripped and i + 1 < len(lines) and re.match(
            r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)+\|?\s*$", lines[i + 1]
        ):
            flush_para(); flush_list()

            def split_row(row: str) -> list[str]:
                row = row.strip()
                if row.startswith("|"):
                    row = row[1:]
                if row.endswith("|"):
                    row = row[:-1]
                return [c.strip() for c in row.split("|")]

            header = split_row(stripped)
            i += 2
            rows: list[list[str]] = []
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                rows.append(split_row(lines[i]))
                i += 1
            html = ["<table><thead><tr>"]
            html += [f"<th>{_md_inline(c)}</th>" for c in header]
            html.append("</tr></thead><tbody>")
            for row in rows:
                row = (row + [""] * len(header))[:len(header)]
                html.append("<tr>" + "".join(f"<td>{_md_inline(c)}</td>" for c in row) + "</tr>")
            html.append("</tbody></table>")
            blocks.append(("div", "".join(html)))
            continue
        flush_list()
        para.append(line)
        i += 1
    flush_para(); flush_list()
    if not blocks:
        raise ConversionError("Markdown 文件为空")
    book_title = path.stem
    # 第一个一级标题作为书名，不进入正文
    if blocks and blocks[0][0] == "h1":
        t = strip_tags(blocks[0][1]).strip()
        if t:
            book_title = t
            blocks = blocks[1:]
    # 没有 h1 时，用 h2 分章
    if blocks and not any(t == "h1" for t, _ in blocks) and any(t == "h2" for t, _ in blocks):
        promoted: list[tuple[str, str]] = []
        for tag, frag in blocks:
            if tag == "h2":
                promoted.append(("h1", frag.replace("<h2>", "<h1>", 1).replace("</h2>", "</h1>", 1)))
            else:
                promoted.append((tag, frag))
        blocks = promoted
    if not blocks:
        blocks = [("p", f"<p>{esc(book_title)}</p>")]
    book = Book(title=book_title, language=guess_language(text), chapters=blocks_to_chapters(blocks, default_title=book_title))
    log(f"[MD] 识别到 {len(book.chapters)} 个章节")
    return book


# ---------------------------------------------------------------------------
# PDF (PyMuPDF)
# ---------------------------------------------------------------------------

def _load_pymupdf():
    try:
        import pymupdf  # type: ignore
        return pymupdf
    except Exception:
        import fitz  # type: ignore
        return fitz


def _pdf_render_page_image(page, dpi: int = 140) -> tuple[bytes, str]:
    fitz = _load_pymupdf()
    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    try:
        data = pix.tobytes("jpeg", jpg_quality=80)
        return data, ".jpg"
    except Exception:
        return pix.tobytes("png"), ".png"


def _weighted_median(values: list[tuple[float, int]]) -> float:
    if not values:
        return 11.0
    values = sorted(values)
    total = sum(w for _, w in values)
    if total <= 0:
        return 11.0
    acc = 0
    for v, w in values:
        acc += w
        if acc >= total / 2:
            return v
    return values[-1][0]


def _extract_pdf_text_mode(doc, book: Book, log: LogFunc) -> tuple[list[Chapter], str]:
    total_pages = len(doc)
    # collect all line info per page
    pages_lines: list[list[dict]] = []
    size_weights: list[tuple[float, int]] = []
    header_counter: dict[str, int] = {}
    footer_counter: dict[str, int] = {}
    margin_y: list[float] = []

    for pno in range(total_pages):
        page = doc[pno]
        h = page.rect.height or 792.0
        try:
            d = page.get_text("dict", sort=True)
        except TypeError:
            d = page.get_text("dict")
        lines_info: list[dict] = []
        for block in d.get("blocks", []):
            if block.get("type") == 1:
                # image block: remember separately with bbox order later
                lines_info.append({"type": "image", "bbox": block.get("bbox", (0, 0, 0, 0)),
                                   "image": block.get("image"), "ext": block.get("ext", "png")})
                continue
            for line in block.get("lines", []):
                spans = line.get("spans", [])
                text = "".join(s.get("text", "") for s in spans)
                if not text.strip():
                    continue
                max_size = max((float(s.get("size", 11.0)) for s in spans), default=11.0)
                flags = 0
                for s in spans:
                    flags |= int(s.get("flags", 0) or 0)
                bold = bool(flags & 16)
                bbox = line.get("bbox", (0, 0, 0, 0))
                item = {"type": "line", "text": text, "size": max_size, "bold": bold,
                        "bbox": bbox, "top": bbox[1] < h * 0.10, "bottom": bbox[3] > h * 0.90}
                lines_info.append(item)
                for s in spans:
                    t = s.get("text", "")
                    if t.strip():
                        size_weights.append((float(s.get("size", 11.0)), max(1, len(t))))
                        if item["top"]:
                            key = re.sub(r"\d+", "", t).strip()
                            if 0 < len(key) <= 80:
                                header_counter[key] = header_counter.get(key, 0) + 1
                        elif item["bottom"]:
                            key = re.sub(r"\d+", "", t).strip()
                            if 0 < len(key) <= 80:
                                footer_counter[key] = footer_counter.get(key, 0) + 1
        pages_lines.append(lines_info)

    body_size = _weighted_median(size_weights)
    repeat_threshold = max(3, int(total_pages * 0.3))
    repeat_headers = {k for k, v in header_counter.items() if v >= repeat_threshold}
    repeat_footers = {k for k, v in footer_counter.items() if v >= repeat_threshold}

    # organize into per-page blocks: group adjacent lines by PyMuPDF blocks order
    page_items: list[list[tuple[str, int, str]]] = []
    for lines_info in pages_lines:
        items: list[tuple[str, int, str]] = []
        # We lost block grouping; use a simple heuristic: consecutive lines with similar y gap & same size -> paragraph
        para_buf: list[str] = []
        para_size = 0.0
        para_bold = False

        def flush_para() -> None:
            nonlocal para_buf, para_size, para_bold
            if not para_buf:
                return
            text = join_wrapped_lines(para_buf)
            text = re.sub(r"\s+", " ", text).strip()
            if not text:
                para_buf = []; return
            if re.fullmatch(r"(?:page\s*)?\d{1,4}(?:\s*/\s*\d{1,4})?", text, re.I):
                para_buf = []; return
            if len(text) <= 80 and para_size >= body_size * 1.2:
                level = 1 if para_size >= body_size * 1.5 else 2
                items.append((f"h{level}", level, esc(text)))
            elif len(text) <= 40 and para_bold and para_size >= body_size * 1.05:
                items.append(("h3", 3, esc(text)))
            else:
                items.append(("p", 0, esc(text)))
            para_buf = []; para_size = 0.0; para_bold = False

        last_bbox = None
        for info in lines_info:
            if info["type"] == "image":
                flush_para()
                if info.get("image"):
                    ext = "." + str(info.get("ext") or "png").lower()
                    asset = book.add_asset(info["image"], ext)
                    if asset:
                        items.append(("img", 0, f'<img src="../images/{asset}" alt=""/>'))
                last_bbox = info.get("bbox")
                continue
            t = info["text"].strip()
            key = re.sub(r"\d+", "", t).strip()
            if (info["top"] and key in repeat_headers) or (info["bottom"] and key in repeat_footers):
                continue
            bbox = info["bbox"]
            new_para = False
            if last_bbox is not None:
                gap = bbox[1] - last_bbox[3]
                if gap > max(4.0, info["size"] * 0.55) or abs(info["size"] - para_size) > max(1.0, body_size * 0.12):
                    new_para = True
            if new_para:
                flush_para()
            para_buf.append(info["text"])
            para_size = max(para_size, info["size"])
            para_bold = para_bold or info["bold"]
            last_bbox = bbox
        flush_para()
        page_items.append(items)

    # Use PDF bookmarks if available; otherwise split at h1; otherwise chunk pages.
    try:
        toc = doc.get_toc(simple=True) or []
    except Exception:
        toc = []
    outline_by_page: dict[int, list[tuple[int, str]]] = {}
    for entry in toc:
        if len(entry) >= 3:
            lvl, title, page_no = int(entry[0]), str(entry[1]).strip(), int(entry[2])
            if lvl <= 2 and 1 <= page_no <= total_pages:
                outline_by_page.setdefault(page_no, []).append((lvl, title))

    chapters: list[Chapter] = []
    if outline_by_page:
        cur_title = None
        cur_parts: list[str] = []

        def flush_ch() -> None:
            nonlocal cur_title, cur_parts
            if cur_parts:
                title = cur_title or "正文"
                chapters.append(Chapter(title=clean_chapter_title(title), body="\n".join(cur_parts)))
            cur_title = None; cur_parts = []

        for pno in range(1, total_pages + 1):
            marks = outline_by_page.get(pno)
            if marks:
                # use first level-1 mark (or first mark) as chapter boundary on this page
                lvl, title = marks[0]
                flush_ch()
                cur_title = title
                cur_parts.append(f"<h1>{esc(title)}</h1>")
            for kind, level, fragment in page_items[pno - 1]:
                if cur_title is None:
                    cur_title = "开篇"
                if kind == "p":
                    cur_parts.append(f"<p>{fragment}</p>")
                elif kind == "img":
                    cur_parts.append(fragment)
                elif kind.startswith("h") and cur_title:
                    # skip heading that duplicates the outline title
                    if strip_tags(fragment).strip() == cur_title and len(cur_parts) <= 1:
                        continue
                    # demote heading so it does not look like chapter title twice
                    if kind == "h1":
                        cur_parts.append(f"<h2>{fragment}</h2>")
                    else:
                        cur_parts.append(f"<{kind}>{fragment}</{kind}>")
            # if a bookmark lands on page but page has no content, keep empty chapter to be filled later
        flush_ch()
    else:
        # split at h1 blocks; if no h1, chunk pages by about 12 pages
        has_h1 = any(k == "h1" for pg in page_items for k, _, _ in pg)
        if has_h1:
            cur_title = None
            cur_parts = []
            for pg in page_items:
                for kind, level, fragment in pg:
                    if kind == "h1":
                        if cur_parts:
                            chapters.append(Chapter(clean_chapter_title(cur_title or "正文"), "\n".join(cur_parts)))
                        cur_title = strip_tags(fragment)
                        cur_parts = [f"<h1>{fragment}</h1>"]
                    else:
                        if kind == "p":
                            cur_parts.append(f"<p>{fragment}</p>")
                        elif kind == "img":
                            cur_parts.append(fragment)
                        else:
                            cur_parts.append(f"<{kind}>{fragment}</{kind}>")
            if cur_parts:
                chapters.append(Chapter(clean_chapter_title(cur_title or "正文"), "\n".join(cur_parts)))
        else:
            chunk_pages = 12
            for start in range(0, total_pages, chunk_pages):
                parts: list[str] = []
                for pg in page_items[start:start + chunk_pages]:
                    for kind, level, fragment in pg:
                        if kind == "p":
                            parts.append(f"<p>{fragment}</p>")
                        elif kind == "img":
                            parts.append(fragment)
                        else:
                            parts.append(f"<{kind}>{fragment}</{kind}>")
                if parts:
                    title = "正文" if total_pages <= chunk_pages else f"第 {start // chunk_pages + 1} 部分（第 {start + 1}–{min(start + chunk_pages, total_pages)} 页）"
                    chapters.append(Chapter(title=title, body=f"<h1>{esc(title)}</h1>\n" + "\n".join(parts)))

    # remove chapters that ended up completely empty
    chapters = [c for c in chapters if strip_tags(c.body)]
    return chapters, "text"


def extract_pdf(path: Path, pdf_mode: str = "auto", log: LogFunc = _noop_log) -> Book:
    try:
        fitz = _load_pymupdf()
    except Exception as exc:
        raise ConversionError("PDF 转换需要 PyMuPDF，请先运行：pip install pymupdf") from exc

    try:
        doc = fitz.open(str(path))
    except Exception as exc:
        raise ConversionError(f"无法打开 PDF：{exc}") from exc

    with doc:
        meta = doc.metadata or {}
        title = (meta.get("title") or "").strip() or path.stem
        author = (meta.get("author") or "").strip() or "佚名"
        book = Book(title=title, author=author)

        total_pages = len(doc)
        if total_pages == 0:
            raise ConversionError("PDF 没有页面")
        # quickly sample text to decide scanned or text
        text_chars = 0
        sample_pages = total_pages if total_pages <= 20 else 20
        step = max(1, total_pages // sample_pages)
        for i in range(0, total_pages, step):
            text_chars += len(doc[i].get_text("text").strip())
        est_chars = text_chars * (total_pages / max(1, len(range(0, total_pages, step))))
        scanned = est_chars < total_pages * 30

        mode = pdf_mode
        if mode == "auto":
            mode = "image" if scanned else "text"
        elif mode == "text" and scanned:
            book.warnings.append("PDF 几乎没有可提取文字（可能是扫描版），已改用页面图片模式")
            log("[PDF] 检测为扫描版，改用页面图片模式")
            mode = "image"

        if mode == "image":
            log(f"[PDF] 页面图片模式：{total_pages} 页，约 140 DPI")
            chapters: list[Chapter] = []
            chunk_pages = 8
            for start in range(0, total_pages, chunk_pages):
                parts: list[str] = []
                for pno in range(start, min(start + chunk_pages, total_pages)):
                    data, ext = _pdf_render_page_image(doc[pno], dpi=140)
                    asset = book.add_asset(data, ext)
                    if asset:
                        parts.append(f'<div class="page"><img src="../images/{asset}" alt="第 {pno + 1} 页"/></div>')
                if parts:
                    title_ch = "正文" if total_pages <= chunk_pages else f"第 {start // chunk_pages + 1} 部分（第 {start + 1}–{min(start + chunk_pages, total_pages)} 页）"
                    chapters.append(Chapter(title=title_ch, body=f"<h1>{esc(title_ch)}</h1>\n" + "\n".join(parts)))
            book.chapters = chapters
            book.language = "zh"
            log(f"[PDF] 生成 {len(chapters)} 个章节，图片 {len(book.assets)} 张")
            return book
        else:
            log(f"[PDF] 文字重排模式：{total_pages} 页")
            chapters, _ = _extract_pdf_text_mode(doc, book, log)
            if not chapters:
                book.warnings.append("PDF 文字提取为空，已改用页面图片模式")
                log("[PDF] 文字提取为空，改用页面图片模式")
                return extract_pdf(path, pdf_mode="image", log=log)
            book.chapters = chapters
            sample = " ".join(strip_tags(c.body) for c in chapters[:3])
            book.language = guess_language(sample)
            log(f"[PDF] 识别到 {len(chapters)} 个章节，图片 {len(book.assets)} 张")
            return book


# ---------------------------------------------------------------------------
# DOC (Windows Word COM, optional)
# ---------------------------------------------------------------------------

def _convert_doc_to_docx(path: Path, tmpdir: Path, log: LogFunc) -> Path:
    out = tmpdir / (path.stem + ".docx")
    try:
        import win32com.client  # type: ignore
    except Exception as exc:
        raise ConversionError("旧版 .doc 需要 Microsoft Word 或先另存为 .docx") from exc
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(path.resolve()), ReadOnly=True)
        doc.SaveAs2(str(out.resolve()), FileFormat=16)  # wdFormatXMLDocument
        doc.Close(False)
        word.Quit()
        log("[DOC] 已通过 Microsoft Word 转为 DOCX")
        return out
    except Exception as exc:
        try:
            word.Quit()  # type: ignore
        except Exception:
            pass
        raise ConversionError(f".doc 转换失败（请用 Word 另存为 .docx）：{exc}") from exc


# ---------------------------------------------------------------------------
# Cover generation (Pillow optional)
# ---------------------------------------------------------------------------

def _wrap_text_by_width(draw, text: str, font, max_width: int) -> list[str]:
    text = text.strip()
    if not text:
        return []
    lines: list[str] = []
    if " " in text and not has_cjk(text):
        words = text.split()
        cur = ""
        for w in words:
            trial = (cur + " " + w).strip()
            if cur and draw.textlength(trial, font=font) > max_width:
                lines.append(cur); cur = w
            else:
                cur = trial
        if cur:
            lines.append(cur)
    else:
        cur = ""
        for ch in text:
            trial = cur + ch
            if cur and draw.textlength(trial, font=font) > max_width:
                lines.append(cur); cur = ch
            else:
                cur = trial
        if cur:
            lines.append(cur)
    return lines


def make_cover(title: str, author: str = "") -> bytes | None:
    try:
        from PIL import Image, ImageDraw, ImageFont  # type: ignore
    except Exception:
        return None
    W, H = 1200, 1800
    bg = (244, 239, 228)
    ink = (32, 40, 48)
    accent = (47, 72, 88)
    img = Image.new("RGB", (W, H), bg)
    d = ImageDraw.Draw(img)
    # frame
    d.rectangle([70, 70, W - 70, H - 70], outline=accent, width=4)
    d.rectangle([95, 95, W - 95, H - 95], outline=(170, 160, 140), width=1)
    d.rectangle([0, 0, W, 36], fill=accent)
    d.rectangle([0, H - 36, W, H], fill=accent)

    font_candidates = [
        r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
        r"C:\Windows\Fonts\simsun.ttc",
        r"C:\Windows\Fonts\STSong.ttf",
        "/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc",
        "/System/Library/Fonts/PingFang.ttc",
    ]
    font_path = next((p for p in font_candidates if os.path.exists(p)), None)

    def get_font(size: int):
        if font_path:
            try:
                return ImageFont.truetype(font_path, size)
            except Exception:
                pass
        return ImageFont.load_default()

    title = (title or "未命名").strip()
    size = 92
    lines: list[str] = []
    font = get_font(size)
    while size >= 44:
        font = get_font(size)
        lines = _wrap_text_by_width(d, title, font, W - 260)
        line_h = int(size * 1.35)
        if len(lines) * line_h <= 720:
            break
        size -= 6
    line_h = int(size * 1.35)
    total_h = len(lines) * line_h
    y = max(360, (H - total_h) // 2 - 80)
    for line in lines:
        w = d.textlength(line, font=font)
        d.text(((W - w) / 2, y), line, font=font, fill=ink)
        y += line_h
    # divider
    d.line([(W // 2 - 90, y + 35), (W // 2 + 90, y + 35)], fill=accent, width=3)
    if author:
        af = get_font(44)
        author_text = author.strip()
        aw = d.textlength(author_text, font=af)
        if aw > W - 260:
            author_text = author_text[:24] + "…"
            aw = d.textlength(author_text, font=af)
        d.text(((W - aw) / 2, y + 75), author_text, font=af, fill=(70, 78, 86))

    import io
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=88)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# EPUB writer
# ---------------------------------------------------------------------------

_CSS = """@charset "utf-8";
html, body { margin: 0; padding: 0; }
body {
  font-family: serif;
  line-height: 1.62;
  text-align: justify;
  word-wrap: break-word;
  -webkit-hyphens: auto;
  hyphens: auto;
}
p { margin: 0; text-indent: 2em; }
h1, h2, h3, h4, h5, h6 {
  font-family: sans-serif;
  line-height: 1.35;
  text-indent: 0;
  text-align: left;
  page-break-after: avoid;
  break-after: avoid;
}
h1 { font-size: 1.5em; text-align: center; margin: 0.2em 0 1.1em; page-break-before: always; break-before: page; }
h2 { font-size: 1.25em; margin: 1.2em 0 0.55em; }
h3 { font-size: 1.1em; margin: 1.0em 0 0.45em; }
h4, h5, h6 { font-size: 1em; margin: 0.8em 0 0.35em; }
img { max-width: 100%; height: auto; display: block; margin: 0.5em auto; }
hr { border: 0; border-top: 1px solid #888; margin: 1em 0; }
blockquote { margin: 0.8em 1.2em; padding-left: 0.8em; border-left: 3px solid #999; color: #333; }
blockquote p { text-indent: 0; }
ul, ol { margin: 0.5em 0 0.5em 1.6em; padding: 0; }
li { margin: 0.2em 0; }
table { width: 100%; border-collapse: collapse; margin: 0.8em 0; font-size: 0.9em; }
th, td { border: 1px solid #888; padding: 0.25em 0.35em; vertical-align: top; text-align: left; }
th { font-weight: bold; background-color: #eee; }
pre { white-space: pre-wrap; word-wrap: break-word; font-family: monospace; font-size: 0.85em; line-height: 1.4; margin: 0.8em 0; }
code { font-family: monospace; font-size: 0.9em; }
a { color: inherit; text-decoration: underline; }
sup, sub { font-size: 0.75em; line-height: 0; }
.page { margin: 0 0 0.6em; page-break-after: always; break-after: page; }
.page img { width: 100%; margin: 0; }
"""

_XHTML_HEAD = """<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" xml:lang="{lang}" lang="{lang}">
<head>
  <meta charset="utf-8"/>
  <title>{title}</title>
  <link rel="stylesheet" type="text/css" href="../styles/style.css"/>
</head>
<body>
"""

_XHTML_TAIL = """
</body>
</html>
"""


def _clean_body_fragment(body: str) -> str:
    # 去掉 XML 不允许的控制字符
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", body or "")


def write_epub(book: Book, out_path: Path, log: LogFunc = _noop_log) -> Path:
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if not book.chapters:
        raise ConversionError("没有可写入 EPUB 的章节内容")
    lang = book.language or "zh"
    if not book.cover:
        try:
            book.cover = make_cover(book.title, book.author)
        except Exception:
            book.cover = None

    uid = f"urn:uuid:{uuid.uuid4()}"
    modified = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    n = len(book.chapters)

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        # mimetype MUST be first and uncompressed
        zi = zipfile.ZipInfo("mimetype")
        zi.compress_type = zipfile.ZIP_STORED
        zf.writestr(zi, "application/epub+zip")

        zf.writestr("META-INF/container.xml", """<?xml version="1.0" encoding="utf-8"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles>
    <rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/>
  </rootfiles>
</container>
""")

        zf.writestr("OEBPS/styles/style.css", _CSS)

        # cover image & page
        has_cover = bool(book.cover)
        if has_cover and book.cover:
            zf.writestr("OEBPS/images/cover.jpg", book.cover)
            cover_body = '<div class="cover"><img src="../images/cover.jpg" alt="封面"/></div>\n'
            cover_xhtml = _XHTML_HEAD.format(lang=esc_attr(lang), title=esc(book.title)) + cover_body + _XHTML_TAIL
            zf.writestr("OEBPS/text/cover.xhtml", cover_xhtml)

        # chapters
        chapter_hrefs: list[tuple[str, str]] = []
        for idx, ch in enumerate(book.chapters, 1):
            href = f"text/chapter_{idx:04d}.xhtml"
            chapter_hrefs.append((href, ch.title))
            body = _clean_body_fragment(ch.body)
            xhtml = _XHTML_HEAD.format(lang=esc_attr(lang), title=esc(ch.title)) + body + _XHTML_TAIL
            zf.writestr(f"OEBPS/{href}", xhtml)

        # assets
        asset_mimes = {
            ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png",
            ".gif": "image/gif", ".webp": "image/webp", ".bmp": "image/bmp",
        }
        for name, data in book.assets.items():
            zf.writestr(f"OEBPS/images/{name}", data)

        # nav.xhtml
        nav_items = "\n".join(
            f'      <li><a href="{href}">{esc(title)}</a></li>' for href, title in chapter_hrefs
        )
        nav_xhtml = f"""<?xml version="1.0" encoding="utf-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" xml:lang="{esc_attr(lang)}" lang="{esc_attr(lang)}">
<head><meta charset="utf-8"/><title>目录</title><link rel="stylesheet" type="text/css" href="styles/style.css"/></head>
<body>
  <nav epub:type="toc" id="toc">
    <h1>目录</h1>
    <ol>
{nav_items}
    </ol>
  </nav>
  <nav epub:type="landmarks" hidden="hidden">
    <ol>
      <li><a epub:type="bodymatter" href="{chapter_hrefs[0][0]}">正文</a></li>
    </ol>
  </nav>
</body>
</html>
"""
        zf.writestr("OEBPS/nav.xhtml", nav_xhtml)

        # toc.ncx
        nav_points = []
        for play_order, (href, title) in enumerate(chapter_hrefs, 1):
            nav_points.append(f"""    <navPoint id="navPoint-{play_order}" playOrder="{play_order}">
      <navLabel><text>{esc(title)}</text></navLabel>
      <content src="{href}"/>
    </navPoint>""")
        ncx = f"""<?xml version="1.0" encoding="utf-8"?>
<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">
  <head>
    <meta name="dtb:uid" content="{uid}"/>
    <meta name="dtb:depth" content="1"/>
    <meta name="dtb:totalPageCount" content="0"/>
    <meta name="dtb:maxPageNumber" content="0"/>
  </head>
  <docTitle><text>{esc(book.title)}</text></docTitle>
  <docAuthor><text>{esc(book.author or '佚名')}</text></docAuthor>
  <navMap>
{chr(10).join(nav_points)}
  </navMap>
</ncx>
"""
        zf.writestr("OEBPS/toc.ncx", ncx)

        # content.opf
        manifest_items = [
            '    <item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>',
            '    <item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>',
            '    <item id="css" href="styles/style.css" media-type="text/css"/>',
        ]
        if has_cover:
            manifest_items.append('    <item id="cover-image" href="images/cover.jpg" media-type="image/jpeg" properties="cover-image"/>')
            manifest_items.append('    <item id="cover-page" href="text/cover.xhtml" media-type="application/xhtml+xml"/>')
        for idx, (href, _) in enumerate(chapter_hrefs, 1):
            manifest_items.append(f'    <item id="chap_{idx:04d}" href="{href}" media-type="application/xhtml+xml"/>')
        for name in book.assets:
            ext = Path(name).suffix.lower()
            manifest_items.append(f'    <item id="img_{Path(name).stem}" href="images/{name}" media-type="{asset_mimes.get(ext, "image/png")}"/>')

        spine_items = []
        if has_cover:
            spine_items.append('    <itemref idref="cover-page"/>')
        for idx in range(1, n + 1):
            spine_items.append(f'    <itemref idref="chap_{idx:04d}"/>')

        guide = []
        if has_cover:
            guide.append('    <reference type="cover" title="封面" href="text/cover.xhtml"/>')
        guide.append('    <reference type="toc" title="目录" href="nav.xhtml"/>')
        guide.append(f'    <reference type="text" title="正文" href="{chapter_hrefs[0][0]}"/>')

        cover_meta = '    <meta name="cover" content="cover-image"/>\n' if has_cover else ""
        opf = f"""<?xml version="1.0" encoding="utf-8"?>
<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="book-id" xml:lang="{esc_attr(lang)}">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
    <dc:identifier id="book-id">{uid}</dc:identifier>
    <dc:title>{esc(book.title)}</dc:title>
    <dc:creator>{esc(book.author or '佚名')}</dc:creator>
    <dc:language>{esc(lang)}</dc:language>
    <meta property="dcterms:modified">{modified}</meta>
{cover_meta}  </metadata>
  <manifest>
{chr(10).join(manifest_items)}
  </manifest>
  <spine toc="ncx">
{chr(10).join(spine_items)}
  </spine>
  <guide>
{chr(10).join(guide)}
  </guide>
</package>
"""
        zf.writestr("OEBPS/content.opf", opf)

    log(f"[EPUB] 已生成：{out_path}（{n} 章，{len(book.assets)} 张图片）")
    return out_path


# ---------------------------------------------------------------------------
# Calibre bridge (MOBI / AZW3)
# ---------------------------------------------------------------------------

def _load_config() -> dict:
    try:
        if CONFIG_FILE.exists():
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        pass
    return {}


def save_config(data: dict) -> None:
    try:
        CONFIG_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def find_calibre() -> str | None:
    cfg = _load_config()
    candidates: list[str] = []
    env_path = os.environ.get("BOOK2KINDLE_CALIBRE")
    if env_path:
        candidates.append(env_path)
    if cfg.get("calibre_path"):
        candidates.append(str(cfg["calibre_path"]))
    for name in ("ebook-convert", "ebook-convert.exe"):
        w = shutil.which(name)
        if w:
            candidates.append(w)
    local = os.environ.get("LOCALAPPDATA", "")
    pf = os.environ.get("ProgramFiles", r"C:\Program Files")
    pf86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    candidates.extend([
        os.path.join(pf, "Calibre2", "ebook-convert.exe"),
        os.path.join(pf86, "Calibre2", "ebook-convert.exe"),
        os.path.join(local, "Programs", "Calibre2", "ebook-convert.exe"),
        os.path.join(local, "Calibre2", "ebook-convert.exe"),
        str(APP_DIR / "Calibre" / "ebook-convert.exe"),
        str(APP_DIR / "tools" / "Calibre" / "ebook-convert.exe"),
        str(APP_DIR / "Calibre Portable" / "Calibre" / "ebook-convert.exe"),
        r"D:\Calibre2\ebook-convert.exe",
        r"D:\Program Files\Calibre2\ebook-convert.exe",
        r"D:\CalibrePortable\Calibre\ebook-convert.exe",
        r"D:\Calibre Portable\Calibre\ebook-convert.exe",
        r"D:\CalibrePortable\Calibre Portable\Calibre\ebook-convert.exe",
    ])
    for c in candidates:
        if c and os.path.isfile(c):
            return c
    return None


def calibre_convert(epub_path: Path, out_path: Path, log: LogFunc = _noop_log,
                    profile: str = "kindle_pw3") -> Path:
    exe = find_calibre()
    if not exe:
        raise CalibreNotFoundError(
            "未检测到 Calibre（ebook-convert）。请安装 Calibre 后在界面中指定 ebook-convert.exe，"
            "或直接把 .epub 用 Send to Kindle 推送到 KPW3。"
        )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    cmd = [exe, str(epub_path), str(out_path), "--output-profile", profile]
    log(f"[Calibre] {' '.join(cmd)}")
    try:
        proc = subprocess.run(
            cmd, capture_output=True, text=True, encoding="utf-8",
            errors="replace", timeout=900,
        )
    except subprocess.TimeoutExpired as exc:
        raise ConversionError("Calibre 转换超时") from exc
    if proc.returncode != 0 or not out_path.exists():
        detail = (proc.stderr or proc.stdout or "").strip()
        raise ConversionError(f"Calibre 转换失败：{detail[-600:]}")
    log(f"[{out_path.suffix[1:].upper()}] 已生成：{out_path}")
    return out_path


# ---------------------------------------------------------------------------
# Top-level conversion API
# ---------------------------------------------------------------------------

def extract_book(path: Path, pdf_mode: str = "auto", log: LogFunc = _noop_log) -> Book:
    path = Path(path)
    ext = path.suffix.lower()
    if ext in (".txt",):
        return extract_txt(path, log=log)
    if ext == ".docx":
        return extract_docx(path, log=log)
    if ext == ".pdf":
        return extract_pdf(path, pdf_mode=pdf_mode, log=log)
    if ext in (".html", ".htm"):
        return extract_html(path, log=log)
    if ext in (".md", ".markdown"):
        return extract_markdown(path, log=log)
    if ext == ".doc":
        with tempfile.TemporaryDirectory(prefix="b2k_doc_") as td:
            docx = _convert_doc_to_docx(path, Path(td), log)
            book = extract_docx(docx, log=log)
            if not book.title or book.title == path.stem:
                book.title = path.stem
            return book
    raise ConversionError(f"不支持的文件类型：{ext}")


def convert_file(
    src: str | Path,
    out_dir: str | Path,
    formats: Iterable[str] = ("epub", "mobi"),
    pdf_mode: str = "auto",
    title: str | None = None,
    author: str | None = None,
    language: str | None = None,
    log: LogFunc = _noop_log,
    output_stem: str | None = None,
) -> dict:
    src = Path(src)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    formats = [f.lower().lstrip(".") for f in formats]
    result = {"source": str(src), "outputs": [], "warnings": [], "errors": []}
    ext = src.suffix.lower()
    base = output_stem.strip() if output_stem and output_stem.strip() else src.stem

    if not src.exists():
        raise ConversionError(f"输入文件不存在：{src}")

    if ext == ".epub":
        epub_path = out_dir / f"{base}.epub"
        source_epub = src
        if "epub" in formats:
            if epub_path.resolve() != src.resolve():
                shutil.copyfile(src, epub_path)
                log(f"[EPUB] 已复制：{epub_path}")
            result["outputs"].append(str(epub_path))
            source_epub = epub_path
        for fmt in ("mobi", "azw3"):
            if fmt in formats:
                target = out_dir / f"{base}.{fmt}"
                try:
                    calibre_convert(source_epub, target, log=log)
                    result["outputs"].append(str(target))
                except Exception as exc:
                    result["errors"].append(f"{fmt.upper()}：{exc}")
                    result["warnings"].append(f"{fmt.upper()} 未生成：{exc}")
                    log(f"[警告] {exc}")
        return result

    log(f"\n=== 开始处理：{src.name} ===")
    book = extract_book(src, pdf_mode=pdf_mode, log=log)
    if title and title.strip():
        book.title = title.strip()
    if author and author.strip():
        book.author = author.strip()
    if language and language != "auto":
        book.language = language
    if not book.author or book.author == "佚名":
        pass
    result["warnings"].extend(book.warnings)

    epub_path = out_dir / f"{base}.epub"
    write_epub(book, epub_path, log=log)
    if "epub" in formats:
        result["outputs"].append(str(epub_path))

    for fmt in ("mobi", "azw3"):
        if fmt in formats:
            target = out_dir / f"{base}.{fmt}"
            try:
                calibre_convert(epub_path, target, log=log)
                result["outputs"].append(str(target))
            except CalibreNotFoundError as exc:
                result["errors"].append(f"{fmt.upper()}：缺少 Calibre")
                result["warnings"].append(f"{fmt.upper()} 未生成：{exc}")
                log(f"[警告] {exc}")
                break  # avoid repeating the same warning for azw3
            except Exception as exc:
                result["errors"].append(f"{fmt.upper()}：{exc}")
                result["warnings"].append(f"{fmt.upper()} 未生成：{exc}")
                log(f"[警告] {fmt.upper()} 未生成：{exc}")

    return result


if __name__ == "__main__":
    # tiny smoke test when run directly
    import sys
    if len(sys.argv) >= 2:
        print(convert_file(sys.argv[1], Path(sys.argv[1]).parent / "输出", formats=("epub",), log=print))
    else:
        print("请运行 book2kindle.py（GUI）或使用: python b2k_core.py <输入文件>")