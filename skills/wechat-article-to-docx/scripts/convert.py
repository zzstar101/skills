#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Convert saved WeChat public-account articles (公众号推文) to Word .docx.

Input : one .html file, or a directory containing several .html files, each
        exported together with its sibling `*_files/` image folder (the way a
        desktop browser saves a page, or the way 微信自带/第三方工具 export it).
Output: <outdir>/<date> <title>/<title>.docx  — one folder per article.

The output keeps the article's own content only: title, body text, photos.
WeChat's layout decoration (backgrounds, borders, flex rows, icons, dividers,
QR-code footer cards, ribbon banners, "END" markers, credit/meta lines) is
dropped on purpose: it does not survive a Word page well and the user's
requirement is a clean printable manuscript.

Run `python3 convert.py --help` for all options.
"""
from __future__ import annotations

import argparse
import hashlib
import os
import re
import shutil
import ssl
import sys
import unicodedata
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from datetime import datetime
from typing import Dict, List, Optional

from bs4 import BeautifulSoup, NavigableString, Tag
from PIL import Image
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

try:  # optional: QR-code / decorative card detection
    import cv2
except Exception:  # pragma: no cover
    cv2 = None


# --------------------------------------------------------------------------- #
# configuration
# --------------------------------------------------------------------------- #
@dataclass
class Cfg:
    title_font: str = "黑体"
    body_font: str = "方正仿宋_GB2312"
    latin_font: str = "Times New Roman"
    title_size: float = 18.0        # 小二
    body_size: float = 12.0         # 小四
    line_spacing: float = 1.5
    indent_chars: float = 2.0
    margin_cm: float = 1.9
    content_w_px: float = 650.0     # WeChat content column, used to map CSS px -> cm
    content_h_px: float = 730.0     # tallest an image may render
    min_icon_px: float = 120.0      # narrower than this = icon / spacer
    max_aspect: float = 4.2         # wider than this = banner / divider strip
    folder_format: str = "{date} {title}"
    keep_decorations: bool = False


DECOR_EDGE = "◆◇●○■□▲△★☆※·•▪▫♦♥—–―-─━═_=~～"
DECOR_ONLY = set(DECOR_EDGE) | set(" \u3000\t")
END_WORDS = {"END", "THE END", "end", "THEEND", "未完待续"}

# roles that appear in the credit line WeChat appends to articles
CREDIT_ROLES = ("编辑|责编|初审|复审|终审|审核|排版|文案|校对|供稿|撰稿|摄影|美编|"
                "编发|来源|图片来源|供图|撰文|设计|制图|视频|剪辑")

CREDIT_RE = re.compile(
    r"^(?:" + CREDIT_ROLES + r")"
    r"(([、,，/／·]\s*)?[\u4e00-\u9fa5]{0,4}){0,2}\s*[|｜:：/／]\s*\S")

# tokens that mark a line as "this is the organisation, not article content"
ORG_HINT = ("学院", "学校", "大学", "中学", "小学", "中心", "公司", "集团",
            "协会", "委员会", "办公室", "工作室", "研究院", "研究所", "基地")

SKIP_TAGS = {"script", "style", "noscript", "iframe", "mp-style-type", "svg",
             "template", "button", "input"}
BLOCK_TAGS = {"section", "div", "p", "h1", "h2", "h3", "h4", "h5", "h6", "ul",
              "ol", "li", "blockquote", "figure", "figcaption", "table", "tr",
              "td", "th", "article", "header", "footer", "main", "pre", "hr"}

UA = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0 Safari/537.36")


# --------------------------------------------------------------------------- #
# small text / css helpers
# --------------------------------------------------------------------------- #
def decls(style: Optional[str]) -> Dict[str, str]:
    out = {}
    for part in (style or "").split(";"):
        if ":" in part:
            k, v = part.split(":", 1)
            out[k.strip().lower()] = v.strip()
    return out


def hidden(d: Dict[str, str]) -> bool:
    return (d.get("display") or "").lower() == "none" or \
           (d.get("visibility") or "").lower() == "hidden"


def strip_symbols(t: str) -> str:
    """Drop emoji / dingbats / format controls: WeChat decorates headings with
    them and they turn into tofu boxes when the document is printed."""
    return "".join(c for c in t
                   if unicodedata.category(c) not in ("So", "Sk", "Cf", "Co", "Cs"))


def clean_text(t: str) -> str:
    t = strip_symbols(t)
    t = t.replace("\u00a0", " ").replace("\u3000", " ")
    return re.sub(r"[ \t\r\n\f]+", " ", t)


def is_decoration(txt: str) -> bool:
    t = txt.strip()
    if not t:
        return True
    if t in END_WORDS:
        return True
    # "—— END ——", "◆ ◆ ◆", "•••"
    core = "".join(c for c in t if c not in DECOR_ONLY).strip()
    if not core:
        return True
    return core.upper().replace(" ", "") in {"END", "THEEND"}


def strip_decoration(txt: str) -> str:
    t = txt.strip()
    while t and (t[0] in DECOR_EDGE or t[0] in " \u3000"):
        t = t[1:].lstrip()
    while t and (t[-1] in DECOR_EDGE or t[-1] in " \u3000"):
        t = t[:-1].rstrip()
    return t


def safe_name(name: str) -> str:
    """Make a string safe for a file/folder name on macOS + Windows."""
    name = name.replace("/", "／").replace(":", "：")
    name = re.sub(r'[\\*?"<>|\r\n\t]', "", name)
    name = re.sub(r"\s+", " ", name).strip()
    return name.strip(".").strip()


# --------------------------------------------------------------------------- #
# article discovery & metadata
# --------------------------------------------------------------------------- #
@dataclass
class Article:
    html_path: str
    soup: BeautifulSoup
    title: str
    account: str
    date: str          # YYYY-MM-DD, may be ""
    content: Tag

    @property
    def date_short(self) -> str:
        """'2026-10-29' -> '10.29' (no leading zeros), the naming the user wants."""
        m = re.match(r"(\d{4})-(\d{2})-(\d{2})", self.date or "")
        return f"{int(m.group(2))}.{int(m.group(3))}" if m else ""


def article_date(soup: BeautifulSoup, raw_html: str) -> str:
    el = soup.select_one("#publish_time")
    if el:
        m = re.search(r"(\d{4})\s*[年./-]\s*(\d{1,2})\s*[月./-]\s*(\d{1,2})",
                      el.get_text(" ", strip=True))
        if m:
            return "%s-%02d-%02d" % (m.group(1), int(m.group(2)), int(m.group(3)))
    m = re.search(r"\bvar\s+ct\s*=\s*[\"'](\d{10})[\"']", raw_html)
    if not m:
        m = re.search(r'"publish_time"\s*:\s*"?(\d{10})', raw_html)
    if m:
        return datetime.fromtimestamp(int(m.group(1))).strftime("%Y-%m-%d")
    meta = soup.select_one('meta[property="article:published_time"]')
    if meta and meta.get("content"):
        m = re.match(r"(\d{4})-(\d{2})-(\d{2})", meta["content"])
        if m:
            return m.group(0)
    return ""


def load_article(html_path: str) -> Optional[Article]:
    raw = open(html_path, encoding="utf-8", errors="ignore").read()
    soup = BeautifulSoup(raw, "lxml")
    content = soup.find(id="js_content")
    if content is None:
        print(f"  !! no #js_content, skipped: {html_path}")
        return None
    title_el = soup.select_one("#activity-name")
    title = title_el.get_text(" ", strip=True) if title_el else ""
    if not title and soup.title:
        title = soup.title.get_text(" ", strip=True)
    account_el = soup.select_one("#js_name")
    account = account_el.get_text(" ", strip=True) if account_el else ""
    return Article(html_path, soup, title.strip() or "untitled", account,
                   article_date(soup, raw), content)


def find_html_files(path: str) -> List[str]:
    if os.path.isfile(path):
        return [path]
    files = []
    for name in sorted(os.listdir(path)):
        if name.lower().endswith((".html", ".htm")):
            files.append(os.path.join(path, name))
    return files


# --------------------------------------------------------------------------- #
# images
# --------------------------------------------------------------------------- #
class ImageStore:
    """Resolve every <img> to a real local file Word can embed."""

    def __init__(self, cache_dir: str):
        self.cache = cache_dir
        os.makedirs(cache_dir, exist_ok=True)

    # -- download ----------------------------------------------------------
    def download(self, url: str) -> Optional[str]:
        url = url.split("#")[0]
        h = hashlib.sha1(url.encode("utf-8")).hexdigest()[:16]
        q = urllib.parse.parse_qs(urllib.parse.urlparse(url).query)
        ext = (q.get("wx_fmt", [""])[0] or "jpg").lower()
        ext = {"jpeg": "jpg"}.get(ext, ext)
        path = os.path.join(self.cache, f"{h}.{ext}")
        if os.path.exists(path) and os.path.getsize(path) > 500:
            return path
        # mmbiz.qpic.cn serves a cert chain Python does not trust by default
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        req = urllib.request.Request(url, headers={
            "User-Agent": UA, "Referer": "https://mp.weixin.qq.com/"})
        with urllib.request.urlopen(req, timeout=40, context=ctx) as r:
            data = r.read()
        if len(data) < 500:
            return None
        with open(path, "wb") as f:
            f.write(data)
        return path

    # -- normalise ---------------------------------------------------------
    def normalize(self, path: str) -> Optional[str]:
        """Return a file whose extension matches its real format.

        Word refuses to open a .docx whose media parts have no extension
        (e.g. `word/media/image1.`). Browser-saved `_files/640`, `_files/640(1)`
        have none, so copy/convert them into the cache with a proper suffix.
        """
        try:
            with Image.open(path) as im:
                fmt = (im.format or "").upper()
                size = im.size
                if fmt == "WEBP":
                    im = im.convert("RGBA")
                    h = hashlib.sha1(open(path, "rb").read()).hexdigest()[:16]
                    out = os.path.join(self.cache, f"{h}.png")
                    if not os.path.exists(out):
                        im.save(out, "PNG")
                    return out
                ext_map = {"PNG": ".png", "JPEG": ".jpg", "GIF": ".gif",
                           "BMP": ".bmp", "TIFF": ".tiff"}
                if fmt in ext_map:
                    want = ext_map[fmt]
                    cur = os.path.splitext(path)[1].lower()
                    if cur == want or (want == ".jpg" and cur == ".jpeg") or \
                       (want == ".tiff" and cur == ".tif"):
                        return path
                    h = hashlib.sha1(open(path, "rb").read()).hexdigest()[:16]
                    out = os.path.join(self.cache, h + want)
                    if not os.path.exists(out):
                        shutil.copyfile(path, out)
                    return out
                # anything else -> PNG
                im = im.convert("RGBA")
                h = hashlib.sha1(open(path, "rb").read()).hexdigest()[:16]
                out = os.path.join(self.cache, f"{h}.png")
                if not os.path.exists(out):
                    im.save(out, "PNG")
                return out
        except Exception:
            return path

    # -- resolve one <img> -------------------------------------------------
    def resolve(self, img: Tag, html_dir: str) -> Optional[str]:
        src = (img.get("src") or "").strip()
        if src and not src.startswith("data:"):
            cand = os.path.normpath(os.path.join(html_dir, urllib.parse.unquote(src.split("?")[0])))
            if os.path.exists(cand) and os.path.getsize(cand) > 500:
                return self.normalize(cand)
        # lazy-loaded WeChat images keep the real URL in data-src
        for attr in ("data-src", "data-original", "data-url"):
            url = (img.get(attr) or "").strip()
            if url:
                try:
                    p = self.download(url)
                    return self.normalize(p) if p else None
                except Exception:
                    return None
        return None


def ahash(path: str, n: int = 8) -> int:
    with Image.open(path) as im:
        g = im.convert("L").resize((n, n), Image.BILINEAR)
        px = list(g.getdata())
    avg = sum(px) / len(px)
    return int("".join("1" if v > avg else "0" for v in px), 2)


def hamming(a: int, b: int) -> int:
    return bin(a ^ b).count("1")


def has_qr(path: str) -> bool:
    """True for WeChat's QR-code cards (公众号二维码 / 群二维码) — always decoration."""
    if cv2 is None:
        return False
    try:
        im = cv2.imread(path)
        if im is None:
            return False
        h, w = im.shape[:2]
        if w < 120 or h < 120:
            return False
        txt, pts, _ = cv2.QRCodeDetector().detectAndDecode(im)
        if pts is None:
            return False
        frac = cv2.contourArea(pts.reshape(-1, 2).astype("float32")) / float(w * h)
        return bool(txt) or frac > 0.02
    except Exception:
        return False


# --------------------------------------------------------------------------- #
# HTML -> blocks
# --------------------------------------------------------------------------- #
@dataclass
class Run:
    kind: str = "text"          # text | img | br
    text: str = ""
    path: Optional[str] = None
    w: float = 0.0
    bold: bool = False


@dataclass
class Para:
    runs: List[Run] = field(default_factory=list)
    align: str = "justify"
    indent: bool = True


class Extractor:
    def __init__(self, imgmap: Dict[int, str], cfg: Cfg,
                 skip_paths: Optional[set] = None):
        self.imgmap = imgmap
        self.cfg = cfg
        self.skip = skip_paths or set()
        self.blocks: List[Para] = []
        self.buf: List[Run] = []
        self.align = "justify"
        self.indent = True

    # -- paragraph buffer ---------------------------------------------------
    def flush(self, force: bool = False):
        while self.buf and self.buf[-1].kind == "text" and not self.buf[-1].text.strip():
            self.buf.pop()
        while self.buf and self.buf[0].kind == "text" and not self.buf[0].text.strip():
            self.buf.pop(0)
        if not self.buf:
            return
        if not force and all(r.kind == "br" for r in self.buf):
            self.buf = []
            return
        merged: List[Run] = []
        for r in self.buf:
            if r.kind == "text" and merged and merged[-1].kind == "text" \
                    and merged[-1].bold == r.bold:
                merged[-1].text += r.text
            else:
                merged.append(r)
        self.blocks.append(Para(list(merged), self.align, self.indent))
        self.buf = []

    def set_align(self, a: str):
        self.align = a
        self.indent = (a == "justify")

    # -- inline -------------------------------------------------------------
    def inline(self, el: Tag, bold: bool = False):
        for ch in el.children:
            if isinstance(ch, NavigableString):
                t = clean_text(str(ch))
                if t.strip() or (t == " " and self.buf and self.buf[-1].kind == "text"):
                    self.buf.append(Run("text", t, bold=bold))
                continue
            if not isinstance(ch, Tag) or ch.name in SKIP_TAGS:
                continue
            d = decls(ch.get("style"))
            if hidden(d):
                continue
            if ch.name == "br":
                self.buf.append(Run("br"))
                continue
            if ch.name == "img":
                self.add_image(ch)
                continue
            fw = (d.get("font-weight") or "").lower()
            b = bold or ch.name in ("strong", "b") or fw in ("bold", "bolder") \
                or (fw.isdigit() and int(fw) >= 600)
            self.inline(ch, b)

    # -- images -------------------------------------------------------------
    def display_width(self, el: Tag) -> Optional[float]:
        """WeChat sets the true display width on the <img> style (`width: 250px`,
        often `!important`); `data-w` is the intrinsic size and is useless for
        layout. Percentages mean full content width."""
        node = el
        for _ in range(3):
            if node is None:
                return None
            style = node.get("style") or ""
            m = re.search(r"(?<!max-)\bwidth\s*:\s*([\d.]+)\s*px", style)
            if m:
                return float(m.group(1))
            if re.search(r"(?<!max-)\bwidth\s*:\s*\d[\d.]*\s*%", style):
                return self.cfg.content_w_px
            node = node.parent
        return None

    def add_image(self, img: Tag):
        path = self.imgmap.get(id(img))
        if not path or not os.path.exists(path) or path in self.skip:
            return
        try:
            with Image.open(path) as im:
                nw, nh = im.size
        except Exception:
            return
        if nw < 20 or nh < 20:
            return
        cw = self.display_width(img)
        if cw is not None and cw < self.cfg.min_icon_px:
            return                                     # icon / spacer / bullet
        if nw / max(nh, 1) > self.cfg.max_aspect:
            return                                     # ribbon / divider strip
        width = min(cw, self.cfg.content_w_px) if cw else self.cfg.content_w_px
        width = min(width, max(nw, 40))
        if width * nh / nw < 100:
            return                                     # renders too short
        max_h = self.cfg.content_h_px * 0.92
        if width * nh / nw > max_h:
            width = max_h * nw / nh
        self.flush()
        self.blocks.append(Para([Run("img", path=path, w=width)], "center", False))

    # -- block walk ---------------------------------------------------------
    def walk(self, el: Tag, align: str = "justify"):
        for ch in el.children:
            if isinstance(ch, NavigableString):
                t = clean_text(str(ch))
                if t.strip():
                    self.buf.append(Run("text", t))
                continue
            if not isinstance(ch, Tag) or ch.name in SKIP_TAGS:
                continue
            d = decls(ch.get("style"))
            if hidden(d):
                continue
            if ch.name == "br":
                self.buf.append(Run("br"))
                continue
            if ch.name == "img":
                self.add_image(ch)
                continue
            if ch.name in BLOCK_TAGS:
                ta = (d.get("text-align") or align).lower()
                ta = {"start": "left", "end": "right"}.get(ta, ta)
                if ta not in ("left", "center", "right", "justify"):
                    ta = align
                self.flush()
                self.set_align(ta)
                self.walk(ch, ta)
                self.flush()
                self.set_align(align)
                continue
            self.inline(ch)

    # -- content filters -----------------------------------------------------
    def is_meta_line(self, txt: str, account: str, title: str) -> bool:
        t = re.sub(r"\s+", "", txt)
        if not t:
            return True
        if len(t) <= 40 and re.search(r"\d{1,4}年\d{1,2}月", t) \
                and not re.search(r"[。！？!?]", t):
            return True                                     # "2026年10月29日"
        if account and (t == re.sub(r"\s+", "", account) or t in account):
            return True                                     # the account's own name
        key = re.sub(r"[\s\W]+", "", txt)
        if 2 <= len(key) <= 24 and key and key in re.sub(r"[\s\W]+", "", title):
            return True                                     # repeated subtitle
        return False

    def extract(self, content: Tag, title: str = "", account: str = "") -> List[Para]:
        root = decls(content.get("style"))
        align = (root.get("text-align") or "justify").lower()
        if align not in ("left", "center", "right", "justify"):
            align = "justify"
        self.set_align(align)
        self.walk(content, align)
        self.flush()

        # <br> usually separates two logical paragraphs in WeChat markup
        split: List[Para] = []
        for b in self.blocks:
            if any(r.kind == "br" for r in b.runs):
                segs: List[List[Run]] = [[]]
                for r in b.runs:
                    segs.append([]) if r.kind == "br" else segs[-1].append(r)
            else:
                segs = [b.runs]
            for seg in segs:
                txt = "".join(r.text for r in seg if r.kind == "text")
                if not any(r.kind == "img" for r in seg):
                    if is_decoration(txt):
                        continue
                    cleaned = strip_decoration(txt)
                    if not cleaned or is_decoration(cleaned):
                        continue
                    if CREDIT_RE.match(cleaned):
                        continue
                    if seg and seg[0].kind == "text":
                        seg[0].text = strip_decoration(seg[0].text)
                    for r in reversed(seg):
                        if r.kind == "text":
                            r.text = r.text.rstrip(DECOR_EDGE + " \u3000")
                            break
                    if not any(r.kind == "text" and r.text.strip() for r in seg):
                        continue
                split.append(Para(seg, b.align, b.indent))
        self.blocks = split

        if not self.cfg.keep_decorations:
            # repeated short centred brand strips ("一日三餐 · 益食安康" x4)
            counts = {}
            for b in self.blocks:
                t = "".join(r.text for r in b.runs if r.kind == "text").strip()
                if 0 < len(t) <= 20 and b.align == "center" \
                        and not any(c.isdigit() for c in t):
                    counts[t] = counts.get(t, 0) + 1
            dup = {t for t, n in counts.items()
                   if n >= 2 and ("·" in t or "｜" in t or "|" in t)}
            if dup:
                self.blocks = [b for b in self.blocks if
                               "".join(r.text for r in b.runs if r.kind == "text").strip() not in dup]

            # header block: organisation / date / repeated title
            kept = []
            for i, b in enumerate(self.blocks):
                if i < 10:
                    txt = "".join(r.text for r in b.runs if r.kind == "text")
                    t = re.sub(r"\s+", "", txt)
                    org_like = (b.align == "center" and len(t) <= 25
                                and any(w in t for w in ORG_HINT)
                                and not re.search(r"[。！？!?，,]", t))
                    if txt.strip() and (self.is_meta_line(txt, account, title) or org_like):
                        continue
                kept.append(b)
            self.blocks = kept

            # "编辑/初审/终审 | xxx" blocks anywhere
            self.blocks = [b for b in self.blocks if not CREDIT_RE.match(
                "".join(r.text for r in b.runs if r.kind == "text").strip())]

            # a lone big numeral is the decorative number of the next heading
            out: List[Para] = []
            for i, b in enumerate(self.blocks):
                txt = "".join(r.text for r in b.runs if r.kind == "text").strip()
                nxt = self.blocks[i + 1] if i + 1 < len(self.blocks) else None
                if (b.align == "center" and len(b.runs) == 1 and b.runs[0].kind == "text"
                        and re.fullmatch(r"\d{1,2}", txt) and nxt is not None
                        and any(r.kind == "text" and r.text.strip() for r in nxt.runs)):
                    first = next(r for r in nxt.runs if r.kind == "text" and r.text.strip())
                    first.text = txt + " " + first.text.lstrip()
                    continue
                out.append(b)
            self.blocks = out

        # empty paragraphs: keep one as a separator at most
        final, prev_empty = [], False
        for b in self.blocks:
            if not b.runs:
                if prev_empty:
                    continue
                prev_empty = True
            else:
                prev_empty = False
            final.append(b)
        return final


# --------------------------------------------------------------------------- #
# docx writer
# --------------------------------------------------------------------------- #
def set_font(run, eastasia: str, latin: str, size: float,
             bold: bool = False, color=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)
    rpr = run._element.get_or_add_rPr()
    rfonts = OxmlElement("w:rFonts")
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), eastasia)
    rfonts.set(qn("w:cs"), latin)
    rpr.insert(0, rfonts)


def build_doc(article: Article, blocks: List[Para], out_path: str, cfg: Cfg, log=print):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, side, Cm(cfg.margin_cm))

    normal = doc.styles["Normal"]
    normal.font.name = cfg.latin_font
    normal.font.size = Pt(cfg.body_size)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), cfg.body_font)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = cfg.line_spacing

    # title
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    t.paragraph_format.space_before = Pt(0)
    t.paragraph_format.space_after = Pt(18)
    t.paragraph_format.line_spacing = Pt(cfg.title_size * 1.44)  # exact, avoids fallback-font gaps
    r = t.add_run(article.title)
    set_font(r, cfg.title_font, cfg.title_font, cfg.title_size, bold=False)

    for b in blocks:
        p = doc.add_paragraph()
        if not b.runs:
            p.paragraph_format.line_spacing = 1.0
            continue
        if b.align == "center":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif b.align == "right":
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            if b.indent:
                p.paragraph_format.first_line_indent = Pt(cfg.body_size * cfg.indent_chars)
        if any(r.kind == "img" for r in b.runs):
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.0
        else:
            p.paragraph_format.line_spacing = cfg.line_spacing
        for run in b.runs:
            if run.kind == "br":
                rr = p.add_run()
                set_font(rr, cfg.body_font, cfg.latin_font, cfg.body_size)
                rr.add_break()
            elif run.kind == "text":
                if not run.text:
                    continue
                rr = p.add_run(run.text)
                set_font(rr, cfg.body_font, cfg.latin_font, cfg.body_size, bold=run.bold)
            elif run.kind == "img":
                try:
                    rr = p.add_run()
                    rr.add_picture(run.path, width=int(run.w * 9525))  # css px -> EMU
                except Exception as e:  # pragma: no cover
                    log(f"    ! picture failed: {e}")

    doc.core_properties.title = article.title
    doc.core_properties.author = article.account or ""
    doc.save(out_path)


# --------------------------------------------------------------------------- #
# main
# --------------------------------------------------------------------------- #
def main(argv=None):
    ap = argparse.ArgumentParser(
        description="Convert saved WeChat article HTML exports to Word .docx, "
                    "one folder per article named '<date> <title>'.")
    ap.add_argument("input", help="a .html file or a directory of .html files")
    ap.add_argument("-o", "--out", default=None,
                    help="output directory (default: same as the input)")
    ap.add_argument("--folder-format", default="{date} {title}",
                    help="folder name pattern; {date} = M.D (10.29), {date_full} = "
                         "YYYY-MM-DD (2026-10-29), {year}, {title} "
                         "(default: '{date} {title}')")
    ap.add_argument("--title-font", default="黑体")
    ap.add_argument("--body-font", default="方正仿宋_GB2312")
    ap.add_argument("--latin-font", default="Times New Roman")
    ap.add_argument("--title-size", type=float, default=18.0, help="pt (小二=18)")
    ap.add_argument("--body-size", type=float, default=12.0, help="pt (小四=12)")
    ap.add_argument("--line-spacing", type=float, default=1.5)
    ap.add_argument("--indent-chars", type=float, default=2.0)
    ap.add_argument("--margin-cm", type=float, default=1.9)
    ap.add_argument("--cache", default=os.path.expanduser("~/.cache/wechat-article-to-docx"),
                    help="image cache directory")
    ap.add_argument("--keep-decorations", action="store_true",
                    help="keep END/credit/meta/brand lines and decorative images")
    args = ap.parse_args(argv)

    cfg = Cfg(title_font=args.title_font, body_font=args.body_font,
              latin_font=args.latin_font, title_size=args.title_size,
              body_size=args.body_size, line_spacing=args.line_spacing,
              indent_chars=args.indent_chars, margin_cm=args.margin_cm,
              folder_format=args.folder_format,
              keep_decorations=args.keep_decorations)

    files = find_html_files(args.input)
    if not files:
        sys.exit(f"no .html files under {args.input}")
    out_root = args.out or (args.input if os.path.isdir(args.input)
                            else os.path.dirname(os.path.abspath(args.input)))
    os.makedirs(out_root, exist_ok=True)
    store = ImageStore(args.cache)
    print(f"{len(files)} article(s) -> {out_root}")

    # pass 1 — resolve images, cluster cross-article template decorations
    articles: List[Article] = []
    per_images: Dict[str, Dict[int, str]] = {}
    seen: Dict[int, set] = {}
    qr_paths = set()
    for f in files:
        art = load_article(f)
        if art is None:
            continue
        mapping = {}
        for img in art.content.find_all("img"):
            p = store.resolve(img, os.path.dirname(f))
            if not p:
                continue
            mapping[id(img)] = p
            if not args.keep_decorations:
                if has_qr(p):
                    qr_paths.add(p)
                    continue
                try:
                    seen.setdefault(ahash(p), set()).add((f, p))
                except Exception:
                    pass
        articles.append(art)
        per_images[f] = mapping

    clusters = []
    for h, arts in seen.items():
        for cl in clusters:
            if hamming(cl[0], h) <= 4:
                cl[1].update(arts)
                break
        else:
            clusters.append([h, set(arts)])
    templates = {p for h, arts in clusters
                 if len({a for a, _ in arts}) >= 2 for _, p in arts}
    templates |= qr_paths
    print(f"template / decorative images dropped: {len(templates)}")

    # pass 2 — extract & write
    done = 0
    for art in articles:
        print(f"- {art.title[:48]}")
        try:
            blocks = Extractor(per_images[art.html_path], cfg, templates).extract(
                art.content, art.title, art.account)
            folder = safe_name(cfg.folder_format.format(
                date=art.date_short, date_full=art.date, title=art.title,
                year=(art.date or "")[:4]).strip())
            folder = folder or safe_name(art.title)
            os.makedirs(os.path.join(out_root, folder), exist_ok=True)
            out = os.path.join(out_root, folder, safe_name(art.title) + ".docx")
            build_doc(art, blocks, out, cfg)
            n_img = sum(1 for b in blocks for r in b.runs if r.kind == "img")
            n_par = sum(1 for b in blocks if any(r.kind == "text" for r in b.runs))
            print(f"  ok: {n_img} image(s), {n_par} paragraph(s) -> {os.path.relpath(out, out_root)}")
            done += 1
        except Exception:
            import traceback
            traceback.print_exc()
    print(f"\nDONE {done}/{len(articles)}")
    return 0 if done == len(articles) else 1


if __name__ == "__main__":
    sys.exit(main())
