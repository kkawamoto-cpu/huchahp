# -*- coding: utf-8 -*-
"""AFODS/UFRM スライド共通ライブラリ.

参照デッキ『AFODS／UFRM 資本政策シミュレーション』(720x405pt) から
実測した版面・配色・級数をそのまま定数化している。
"""
from pptx import Presentation
from pptx.util import Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import copy

# ---------------------------------------------------------------- 版面
W, H = 720.0, 405.0
ML = 36.0                 # 左マージン
CW = 648.0                # 版面幅
MR = ML + CW              # 右端 = 684

Y_EYEBROW = 11.5          # 章ラベル
Y_TITLE = 30.0            # 大見出し
Y_RULE = 59.0             # 紺のルール
Y_RULE2 = 61.6            # 灰のヘアライン
Y_LEAD = 77.0             # リード文
Y_BODY = 99.0             # 本文領域の開始
Y_BODY_MAX = 366.0        # 本文領域の下限（これを超えたら版面落ち）
Y_FOOT_RULE = 370.1
Y_FOOTER = 378.6

# ---------------------------------------------------------------- 配色
NAVY = RGBColor(0x00, 0x4E, 0x91)
NAVY_D = RGBColor(0x00, 0x39, 0x6B)
RED = RGBColor(0xC0, 0x00, 0x00)
INK = RGBColor(0x1A, 0x1A, 0x1A)
GRAY = RGBColor(0x66, 0x66, 0x66)
LINE = RGBColor(0xD9, 0xD9, 0xD9)
BG_GRAY = RGBColor(0xF5, 0xF5, 0xF5)
BG_BLUE = RGBColor(0xED, 0xF2, 0xF8)
BG_RED = RGBColor(0xFD, 0xF0, 0xF0)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FJ = "Meiryo UI"          # 和文
FE = "Segoe UI"           # 欧文

FOOTER_TEXT = "2026® Hucha Co.,Ltd. All Rights Reserved."

# ---------------------------------------------------------------- 文字幅推定
# Meiryo UI 相当の 1em あたり相対字幅。表の高さ算出と溢れ検査に使う。
_NARROW = set("ilj|!.,:;'`()[]{}/\\-")
_DIGIT = set("0123456789")


def em_width(text):
    """文字列の幅を em 単位で概算する。"""
    w = 0.0
    for ch in text:
        o = ord(ch)
        if o < 0x2E80 and ch not in "〜―・、。（）「」％":
            if ch in _NARROW:
                w += 0.30
            elif ch in _DIGIT:
                w += 0.55
            elif ch.isupper():
                w += 0.66
            elif ch == " ":
                w += 0.28
            else:
                w += 0.54
        else:
            w += 1.0
    return w * 1.045   # 実レンダリングの字送り差に対する安全率


def wrapped_lines(text, avail_pt, size_pt):
    """avail_pt の幅に流し込んだときの行数。明示改行も数える。"""
    if not text:
        return 1
    cap = max(avail_pt / size_pt, 1.0)
    total = 0
    for raw in text.split("\n"):
        w = em_width(raw)
        total += max(1, int(w / cap) + (1 if w % cap > 0.001 else 0))
    return max(total, 1)


# ---------------------------------------------------------------- 低層部品
def _fill(shape, color):
    if color is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = color


def rect(slide, x, y, w, h, fill=None, line=None, lw=0.75):
    sp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(x), Pt(y), Pt(w), Pt(h))
    sp.shadow.inherit = False
    _fill(sp, fill)
    if line is None:
        sp.line.fill.background()
    else:
        sp.line.color.rgb = line
        sp.line.width = Pt(lw)
    sp.text_frame.word_wrap = True
    return sp


def textbox(slide, x, y, w, h, runs, size=9, color=INK, bold=False,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=1.38,
            space_after=0, wrap=True):
    """runs: str または [(text, {overrides})] のリスト。行は \n で分ける。"""
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    set_text(tf, runs, size=size, color=color, bold=bold, align=align,
             spacing=spacing, space_after=space_after)
    return tb


def _set_end_para_rpr(p, size):
    """段落末の既定書体。PowerPoint で追記した文字も和欧混植を保つ。"""
    pPr = p._p
    end = pPr.find(qn("a:endParaRPr"))
    if end is None:
        end = pPr.makeelement(qn("a:endParaRPr"), {})
        pPr.append(end)
    end.set("sz", str(int(size * 100)))
    for tag, face in (("a:latin", FE), ("a:ea", FJ), ("a:cs", FJ)):
        el = end.find(qn(tag))
        if el is None:
            el = end.makeelement(qn(tag), {})
            end.append(el)
        el.set("typeface", face)


def set_text(tf, runs, size=9, color=INK, bold=False, align=PP_ALIGN.LEFT,
             spacing=1.38, space_after=0):
    if isinstance(runs, str):
        runs = [(runs, {})]
    # 段落は \n で分割する
    paras = [[]]
    for text, ov in runs:
        chunks = text.split("\n")
        for i, c in enumerate(chunks):
            if i:
                paras.append([])
            if c:
                paras[-1].append((c, ov))
    tf.clear()
    for pi, parts in enumerate(paras):
        p = tf.paragraphs[0] if pi == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = spacing
        p.space_after = Pt(space_after)
        p.space_before = Pt(0)
        if not parts:
            parts = [("", {})]
        _set_end_para_rpr(p, size)
        for text, ov in parts:
            r = p.add_run()
            r.text = text
            f = r.font
            f.size = Pt(ov.get("size", size))
            f.bold = ov.get("bold", bold)
            f.color.rgb = ov.get("color", color)
            f.name = FE
            rPr = r._r.get_or_add_rPr()
            for tag in ("a:latin", "a:ea", "a:cs"):
                el = rPr.find(qn(tag))
                if el is None:
                    el = rPr.makeelement(qn(tag), {})
                    rPr.append(el)
                el.set("typeface", FE if tag == "a:latin" else FJ)
    return tf


# ---------------------------------------------------------------- ページ骨格
class Deck:
    def __init__(self):
        self.prs = Presentation()
        self.prs.slide_width = Emu(int(W * 12700))
        self.prs.slide_height = Emu(int(H * 12700))
        self.page = 0

    def _blank(self):
        return self.prs.slides.add_slide(self.prs.slide_layouts[6])

    def _confidential(self, s):
        textbox(s, MR - 120, 10.0, 120, 14, "Confidential", size=10, bold=True,
                color=RED, align=PP_ALIGN.RIGHT)

    def _footer(self, s):
        rect(s, ML, Y_FOOT_RULE, CW, 0.7, fill=LINE)
        textbox(s, ML, Y_FOOTER, 400, 12, FOOTER_TEXT, size=8, color=GRAY)
        textbox(s, MR - 60, Y_FOOTER - 1, 60, 12, str(self.page), size=9,
                color=GRAY, align=PP_ALIGN.RIGHT)
        self.page += 1

    # ------------------------------------------------------------ 表紙
    def cover(self, eyebrow, title_lines, sub_lines, meta, banner):
        s = self._blank()
        self._confidential(s)
        top = 78.0
        bar_h = 175.0
        rect(s, ML, top, 4.5, bar_h, fill=NAVY)
        x = ML + 22
        textbox(s, x, top + 2, 560, 16, " ".join(eyebrow), size=10, bold=True,
                color=NAVY, spacing=1.0)
        textbox(s, x, top + 24, 600, 76, "\n".join(title_lines), size=26,
                bold=True, color=INK, spacing=1.30)
        textbox(s, x, top + 108, 600, 46, "\n".join(sub_lines), size=11.5,
                color=NAVY, spacing=1.55)
        rect(s, ML, 252.0, CW, 1.4, fill=INK)
        y = 260.0
        for k, v in meta:
            textbox(s, x, y, 110, 13, k, size=9, bold=True, color=INK)
            textbox(s, x + 118, y, 520, 13, v, size=9, color=INK)
            y += 18.0
        by = 353.0
        rect(s, ML, by, CW, 24, fill=BG_RED, line=RED, lw=0.9)
        textbox(s, ML + 12, by + 7.0, CW - 24, 14, banner, size=8.5, bold=True,
                color=RED)
        self.page += 1
        return s

    # ------------------------------------------------------------ 章扉
    def chapter(self, no, title, sub):
        s = self._blank()
        self._confidential(s)
        top = 148.0
        rect(s, ML, top, 4.5, 96, fill=NAVY)
        x = ML + 22
        textbox(s, x, top + 4, 500, 16, " ".join(f"CHAPTER {no}"), size=10.5,
                bold=True, color=NAVY, spacing=1.0)
        textbox(s, x, top + 26, 600, 34, title, size=26, bold=True, color=INK)
        textbox(s, x, top + 70, 600, 18, sub, size=11, color=GRAY)
        self._footer(s)
        return s

    # ------------------------------------------------------------ 本文ページ
    def page_head(self, eyebrow, title, lead):
        s = self._blank()
        self._confidential(s)
        textbox(s, ML, Y_EYEBROW, 500, 15, eyebrow, size=11, bold=True, color=NAVY)
        textbox(s, ML, Y_TITLE, 620, 26, title, size=19, bold=True, color=INK)
        rect(s, ML, Y_RULE, CW, 2.2, fill=NAVY)
        rect(s, ML, Y_RULE2, CW, 0.7, fill=LINE)
        if lead:
            textbox(s, ML, Y_LEAD, CW, 16, lead, size=12, color=INK)
        return s

    def finish(self, s):
        self._footer(s)
        return s

    def save(self, path):
        self.prs.save(path)
        _retheme_fonts(path)


def _retheme_fonts(path):
    """theme1.xml のフォントスキームを本デッキの書体に合わせる。

    実行時の rPr で書体は指定済みだが、テーマ既定が Calibri／ＭＳ Ｐゴシック の
    ままだと、追記文字や一部ビューアでフォールバックが起きるため揃えておく。
    """
    import zipfile, shutil, re, os
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if re.match(r"ppt/theme/theme\d+\.xml$", item.filename):
                x = data.decode("utf-8")
                for kind in ("majorFont", "minorFont"):
                    m = re.search(rf"<a:{kind}>.*?</a:{kind}>", x, re.S)
                    if not m:
                        continue
                    blk = m.group(0)
                    nb = re.sub(r'<a:latin typeface="[^"]*"\s*/>',
                                f'<a:latin typeface="{FE}"/>', blk, count=1)
                    nb = re.sub(r'<a:ea typeface="[^"]*"\s*/>',
                                f'<a:ea typeface="{FJ}"/>', nb, count=1)
                    nb = re.sub(r'<a:font script="Jpan" typeface="[^"]*"\s*/>',
                                f'<a:font script="Jpan" typeface="{FJ}"/>', nb, count=1)
                    x = x.replace(blk, nb, 1)
                data = x.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, path)


# ---------------------------------------------------------------- 高層部品
def band(slide, y, text, h=21.0, fill=NAVY, color=WHITE, size=10, x=ML, w=CW):
    """紺の帯見出し。"""
    rect(slide, x, y, w, h, fill=fill)
    textbox(slide, x + 11, y + (h - size * 1.35) / 2 + 0.5, w - 22, size * 1.5,
            text, size=size, bold=True, color=color)
    return y + h


def note(slide, y, text, color=GRAY, size=7.5, x=ML, w=CW):
    """※ 注記。"""
    textbox(slide, x, y, w, size * 1.6, text, size=size, color=color, spacing=1.35)
    return y + size * 1.5


def callout(slide, x, y, w, h, title, body, fill=BG_BLUE, bar=NAVY,
            title_color=NAVY, size=8.2, tsize=9):
    """左に色帯を持つカード。"""
    rect(slide, x, y, w, h, fill=fill, line=LINE)
    rect(slide, x, y, 3.6, h, fill=bar)
    textbox(slide, x + 13, y + 6.5, w - 24, tsize * 1.5, title, size=tsize,
            bold=True, color=title_color)
    textbox(slide, x + 13, y + 6.5 + tsize * 1.75, w - 24, h - 20, body,
            size=size, color=INK, spacing=1.42)


def term_band(slide, y, terms, w=CW, x=ML, cols=1, size=7.6, label="ことばの解説"):
    """用語解説の帯。terms=[(語, 説明), ...]"""
    lh = size * 1.42
    rows = -(-len(terms) // cols)
    h = rows * lh + 13.0
    rect(slide, x, y, w, h, fill=BG_GRAY, line=LINE)
    rect(slide, x, y, 3.2, h, fill=NAVY)
    textbox(slide, x + 11, y + 6.0, 62, 12, label, size=size + 0.4, bold=True,
            color=NAVY)
    cx0 = x + 78
    colw = (w - 78 - 12) / cols
    for i, (t, d) in enumerate(terms):
        c, r = i // rows, i % rows
        runs = [(t + "：", {"bold": True, "color": NAVY}), (d, {})]
        textbox(slide, cx0 + c * colw, y + 6.0 + r * lh, colw - 12, lh + 2,
                runs, size=size, color=INK, spacing=1.30)
    return y + h


def table(slide, y, headers, rows, widths, hsize=9, bsize=8, x=ML,
          hh=None, min_rh=None, pad=5.0, vpad=4.2, zebra=True,
          header_fill=NAVY, align=None):
    """行高を内容から算出して組む表。文字の潜りと版面落ちを避ける。

    rows の各セルは str か (str, {overrides}) を許す。
    """
    total_w = sum(widths)
    align = align or [PP_ALIGN.LEFT] * len(headers)

    def cell_text(c):
        return c[0] if isinstance(c, tuple) else c

    # --- ヘッダ高
    if hh is None:
        hl = max(wrapped_lines(cell_text(h), widths[i] - 2 * pad, hsize)
                 for i, h in enumerate(headers))
        hh = hl * hsize * 1.38 + 2 * vpad + 3.0
    rect(slide, x, y, total_w, hh, fill=header_fill)
    cx = x
    for i, htxt in enumerate(headers):
        textbox(slide, cx + pad, y, widths[i] - 2 * pad, hh, cell_text(htxt),
                size=hsize, bold=True, color=WHITE,
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, spacing=1.30)
        cx += widths[i]
    # 縦罫（ヘッダ）
    cx = x
    for i in range(len(headers) - 1):
        cx += widths[i]
        rect(slide, cx, y, 0.75, hh, fill=WHITE)

    cy = y + hh
    for ri, row in enumerate(rows):
        lines = max(wrapped_lines(cell_text(c), widths[i] - 2 * pad, bsize)
                    for i, c in enumerate(row))
        rh = lines * bsize * 1.42 + 2 * vpad
        if min_rh:
            rh = max(rh, min_rh)
        fill = WHITE if (not zebra or ri % 2 == 0) else BG_BLUE
        rect(slide, x, cy, total_w, rh, fill=fill, line=LINE, lw=0.6)
        cx = x
        for i, c in enumerate(row):
            ov = c[1] if isinstance(c, tuple) else {}
            body = cell_text(c)
            runs = [(body, ov)]
            textbox(slide, cx + pad, cy, widths[i] - 2 * pad, rh, runs,
                    size=ov.get("size", bsize), color=ov.get("color", INK),
                    bold=ov.get("bold", False),
                    align=ov.get("align", align[i]),
                    anchor=MSO_ANCHOR.MIDDLE, spacing=1.42)
            cx += widths[i]
        cy += rh
    return cy
