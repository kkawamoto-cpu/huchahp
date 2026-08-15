#!/usr/bin/env python3
"""Hucha名義スライドの共通ビルダー

統一寸法： 13.333 × 7.5 in（960 × 540 pt / 16:9）
参考資料『人材開発支援助成金_Hucha』（1440 × 810 pt）を 2/3 スケールで移植したもの。

デザイン方針は CLAUDE.md 「資料作成要件」に準拠する。
・背景は白、本文は黒（#221815）
・強調は青（#004E91）または赤（#C1272D）のみ
・グラデーション・影・装飾は使わない（参考資料の右上グラデーション円は意図的に不採用）
・和文 Meiryo UI ／ 欧文 Segoe UI

使い方:
    from hucha_slides import Deck
    d = Deck(total=12)
    s = d.content('事業内容', eyebrow='BUSINESS')
    d.lead(s, 'IT × AIで加速するビジネス進化。')
    d.cards(s, 1.9, [('IT導入支援', '...'), ('AI活用・DX推進', '...')])
    d.save('deck.pptx')
"""
from pptx import Presentation
from pptx.util import Inches as In, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import os

# ── ブランドカラー
BLACK  = RGBColor(0x00, 0x00, 0x00)
INK    = RGBColor(0x22, 0x18, 0x15)
BLUE   = RGBColor(0x00, 0x4E, 0x91)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
MAUVE  = RGBColor(0xBE, 0xAF, 0xC1)
# 補助（強調・罫線・面）
RED    = RGBColor(0xC1, 0x27, 0x2D)
GRAY   = RGBColor(0x59, 0x59, 0x59)
LINE   = RGBColor(0xCC, 0xCC, 0xCC)
FILL   = RGBColor(0xF2, 0xF2, 0xF2)
PALE   = RGBColor(0xED, 0xF3, 0xF9)

JP, EN = 'Meiryo UI', 'Segoe UI'

# ── レイアウト定数（inch）
W, H = 13.333, 7.5
M = 0.75                      # 左右マージン
CW = W - M * 2                # コンテンツ幅 11.833
TITLE_Y = 0.23
RULE_Y = 0.787
RULE_W = 9.15                 # 罫線は左端から。参考資料に合わせ全幅ではなく途中で止める
BODY_Y = 1.02                 # 本文開始
FOOT_Y = 7.02
ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'assets')


def text_w(text, size):
    """描画幅の概算（inch）。全角=1.0em、半角=0.52em として見積もる。
    アンダーラインバーの長さ算出や、はみ出しの自己点検に使う。"""
    import unicodedata
    if not isinstance(text, str):
        text = ''.join(t for t, _ in text) if text else ''
    em = sum(1.0 if unicodedata.east_asian_width(c) in 'WF' else 0.52 for c in text)
    return em * size / 72.0


class Deck:
    def __init__(self, total=None, year=2026, logo_dark=None, logo_white=None,
                 org='株式会社Hucha', copyright=None):
        """org / copyright を差し替えると FPR名義（リアルアフィ資料）にも使える。
        copyright='' でコピーライト行を出さない。"""
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = In(W), In(H)
        self.blank = self.prs.slide_layouts[6]
        self.total = total
        self.year = year
        self.n = 0
        self.org = org
        self.copyright = (f'{year}©  Hucha Co.,Ltd. All Rights Reserved.'
                          if copyright is None else copyright)
        self.logo_dark = logo_dark or os.path.join(ASSETS, 'logo-dark.png')
        self.logo_white = logo_white or os.path.join(ASSETS, 'logo-white.png')

    # ─────────────────────────── プリミティブ
    def box(self, s, x, y, w, h, fill=None, line=None, lw=1.0, radius=None):
        shape = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
        sp = s.shapes.add_shape(shape, In(x), In(y), In(w), In(h))
        sp.shadow.inherit = False
        if radius:
            sp.adjustments[0] = radius
        if fill is None:
            sp.fill.background()
        else:
            sp.fill.solid(); sp.fill.fore_color.rgb = fill
        if line is None:
            sp.line.fill.background()
        else:
            sp.line.color.rgb = line; sp.line.width = Pt(lw)
        sp.text_frame.word_wrap = True
        return sp

    def txt(self, s, x, y, w, h, lines, size=11, bold=False, color=INK,
            align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font=None, space=0):
        """lines: str / [str] / [[(text, {overrides}), ...]]  改行は段落に分割される"""
        tb = s.shapes.add_textbox(In(x), In(y), In(w), In(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = anchor
        if isinstance(lines, str):
            lines = [lines]
        flat = []
        for ln in lines:
            flat.extend(ln.split('\n')) if isinstance(ln, str) else flat.append(ln)
        for i, ln in enumerate(flat):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = align
            if space:
                p.line_spacing = space
            for t, ov in (ln if isinstance(ln, list) else [(ln, {})]):
                r = p.add_run(); r.text = t
                f = r.font
                f.size = Pt(ov.get('size', size))
                f.bold = ov.get('bold', bold)
                f.color.rgb = ov.get('color', color)
                # 和文は a:ea（Meiryo UI）、英数字は a:latin / a:cs（Segoe UI）に
                # 振り分ける。同じ run に和欧が混在しても字形が正しく切り替わる。
                latin = ov.get('font', font) or EN
                f.name = latin
                rPr = r._r.get_or_add_rPr()
                if ov.get('spc'):
                    rPr.set('spc', str(int(ov['spc'] * 100)))
                for tag, face in (('a:latin', latin), ('a:cs', latin), ('a:ea', JP)):
                    e = rPr.find(qn(tag))
                    if e is None:
                        e = rPr.makeelement(qn(tag), {}); rPr.append(e)
                    e.set('typeface', face)
        return tb

    def logo(self, s, dark=True, x=0.42, y=6.85, w=0.95):
        path = self.logo_dark if dark else self.logo_white
        self.prs  # noqa
        from PIL import Image
        iw, ih = Image.open(path).size
        s.shapes.add_picture(path, In(x), In(y), In(w), In(w * ih / iw))

    def footer(self, s, dark=False):
        c = WHITE if dark else GRAY
        if self.copyright:
            self.txt(s, 0, FOOT_Y + 0.30, W, 0.22, self.copyright,
                     size=8, color=c, align=PP_ALIGN.CENTER, font=EN)
        if self.total:
            self.txt(s, W - 2.0, FOOT_Y + 0.30, 1.55, 0.22,
                     f'{self.total}ページ中{self.n}ページ', size=7.5, color=c,
                     align=PP_ALIGN.RIGHT)

    # ─────────────────────────── スライド種別
    def _new(self):
        self.n += 1
        return self.prs.slides.add_slide(self.blank)

    def title_slide(self, title_lines, subtitle=None, eyebrow=None, date=None):
        """表紙。白地＋左端のフラットなブルーバー（装飾なし）"""
        s = self._new()
        self.box(s, 0, 0, 0.17, H, fill=BLUE)
        if eyebrow:
            self.txt(s, M + 0.15, 2.05, 8.0, 0.26,
                     [[(eyebrow, {'spc': 3.0})]], size=10, bold=True, color=BLUE, font=EN)
        self.txt(s, M + 0.15, 2.48, 11.0, 1.5, title_lines, size=30, bold=True,
                 color=INK, space=1.3)
        self.box(s, M + 0.15, 4.28, 2.2, 0.045, fill=BLUE)
        if subtitle:
            self.txt(s, M + 0.15, 4.58, 10.5, 0.6, subtitle, size=13, color=GRAY, space=1.4)
        self.logo(s, dark=True, x=M + 0.15, y=5.72, w=1.55)
        if self.org:
            self.txt(s, M + 0.15, 6.35, 4.0, 0.24, self.org, size=10.5, color=INK)
        if date:
            self.txt(s, W - M - 4.0, 6.35, 4.0, 0.24, date, size=10.5, color=GRAY,
                     align=PP_ALIGN.RIGHT, font=EN)
        if self.copyright:
            self.txt(s, 0, FOOT_Y + 0.30, W, 0.22, self.copyright,
                     size=8, color=GRAY, align=PP_ALIGN.CENTER, font=EN)
        return s

    def section(self, no, title, subtitle=None):
        """章扉： 01 —— 章タイトル"""
        s = self._new()
        self.box(s, 0, 0, 0.17, H, fill=BLUE)
        self.txt(s, 3.05, 2.92, 1.6, 1.0, f'{no:02d}', size=52, bold=True, color=BLUE,
                 font=EN, align=PP_ALIGN.RIGHT)
        self.box(s, 5.02, 3.35, 0.72, 0.035, fill=BLUE)
        self.txt(s, 6.10, 2.90, 6.4, 0.6, title, size=27, bold=True, color=BLUE)
        if subtitle:
            self.txt(s, 6.10, 3.62, 6.4, 0.7, subtitle, size=12, color=GRAY, space=1.4)
        self.logo(s, dark=True)
        self.footer(s)
        return s

    def content(self, title, eyebrow=None, note=None):
        """標準コンテンツページ（タイトル＋左端から伸びる青罫線）"""
        s = self._new()
        if eyebrow:
            self.box(s, M - 0.16, TITLE_Y - 0.02, 0.05, 0.52, fill=BLUE)
            self.txt(s, M, TITLE_Y - 0.04, 6.0, 0.22,
                     [[(eyebrow, {'spc': 2.4})]], size=8.5, bold=True, color=BLUE, font=EN)
            self.txt(s, M, TITLE_Y + 0.20, 9.0, 0.36, title, size=19, bold=True, color=INK)
        else:
            self.txt(s, M, TITLE_Y, 9.5, 0.42, title, size=19, bold=True, color=INK)
        self.box(s, 0, RULE_Y, RULE_W, 0.028, fill=BLUE)
        if note:
            self.txt(s, W - M - 2.2, TITLE_Y + 0.06, 2.2, 0.26, note, size=8.5,
                     bold=True, color=RED, align=PP_ALIGN.RIGHT,
                     )
        self.logo(s, dark=True)
        self.footer(s)
        return s

    # ─────────────────────────── 部品
    def lead(self, s, text, y=BODY_Y, size=15, color=INK, underline=True):
        """見出しリード文（下にブルーのアンダーラインバー）"""
        self.txt(s, M, y, CW, 0.42, text, size=size, bold=True, color=color)
        if underline:
            self.box(s, M, y + 0.44, min(CW, text_w(text, size) + 0.06), 0.055, fill=BLUE)
        return y + 0.66

    def body(self, s, lines, y, size=11, color=INK, space=1.45):
        self.txt(s, M, y, CW, 0.3 * len(lines) + 0.2, lines, size=size, color=color,
                 space=space)
        return y + 0.3 * len(lines) + 0.12

    def bullets(self, s, items, y, size=11.5, gap=0.42):
        """箇条書き（最大4-5項目）。ブルーの小さな四角ビュレット"""
        for it in items:
            self.box(s, M + 0.04, y + 0.07, 0.135, 0.135, fill=BLUE)
            self.txt(s, M + 0.38, y, CW - 0.4, 0.30, it, size=size, color=INK,
                     anchor=MSO_ANCHOR.MIDDLE)
            y += gap
        return y

    def cards(self, s, y, items, h=1.45, cols=None, radius=0.06):
        """枠線カード（タイトル＋本文）。参考資料のカード表現"""
        cols = cols or len(items)
        gap = 0.22
        cwid = (CW - gap * (cols - 1)) / cols
        for i, (t, d) in enumerate(items):
            cx = M + (i % cols) * (cwid + gap)
            cy = y + (i // cols) * (h + gap)
            self.box(s, cx, cy, cwid, h, fill=WHITE, line=BLUE, lw=1.25, radius=radius)
            self.txt(s, cx + 0.18, cy + 0.20, cwid - 0.36, 0.32, t, size=13, bold=True,
                     color=BLUE, align=PP_ALIGN.CENTER)
            self.txt(s, cx + 0.18, cy + 0.62, cwid - 0.36, h - 0.78, d, size=10,
                     color=INK, space=1.35)
        rows = (len(items) + cols - 1) // cols
        return y + rows * (h + gap)

    def chips(self, s, y, items, h=0.40, gap=0.12, size=10, ink=INK, line=LINE,
              fill=WHITE):
        """横一列のチップ（キーワード・否認条件などの並列表示）"""
        n = len(items)
        w = (CW - gap * (n - 1)) / n
        for i, it in enumerate(items):
            cx = M + i * (w + gap)
            self.box(s, cx, y, w, h, fill=fill, line=line, lw=0.7)
            self.txt(s, cx + 0.05, y, w - 0.1, h, it, size=size, color=ink,
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        return y + h + 0.14

    def script_box(self, s, y, label, lines, h=None):
        """トークスクリプト：ブルーのラベル＋グレーの本文ボックス"""
        lw = text_w(label, 11) + 0.5
        self.box(s, M, y, lw, 0.34, fill=BLUE)
        self.txt(s, M, y, lw, 0.34, label, size=11, bold=True, color=WHITE,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        bh = h or (0.29 * len(lines) + 0.28)
        self.box(s, M, y + 0.40, CW, bh, fill=FILL, line=LINE, lw=0.7)
        self.txt(s, M + 0.24, y + 0.40, CW - 0.48, bh, lines, size=11, color=INK,
                 space=1.45, anchor=MSO_ANCHOR.MIDDLE)
        return y + 0.40 + bh + 0.14

    def steps(self, s, y, items, h=1.24, label='STEP'):
        """STEPカード（ブルーの見出し帯＋枠線ボックス）。items=[(小見出し, 本文)]"""
        n = len(items)
        gap = 0.22
        w = (CW - gap * (n - 1)) / n
        for i, (t, d) in enumerate(items):
            x = M + i * (w + gap)
            self.box(s, x, y, w, 0.38, fill=BLUE)
            self.txt(s, x, y, w, 0.38, f'{label} {i + 1}', size=11.5, bold=True,
                     color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                     font=EN)
            self.box(s, x, y + 0.38, w, h, fill=WHITE, line=LINE, lw=0.8)
            self.txt(s, x + 0.12, y + 0.54, w - 0.24, 0.30, t, size=12, bold=True,
                     color=BLUE, align=PP_ALIGN.CENTER)
            self.txt(s, x + 0.14, y + 0.92, w - 0.28, h - 0.60, d, size=9.5, color=INK,
                     align=PP_ALIGN.CENTER, space=1.35)
        return y + 0.38 + h + 0.20

    def qa(self, s, y, items, h=0.78, gap=0.84):
        """Q&Aブロック（Qはブルー、Aは藤色のバッジ）"""
        for q, a in items:
            self.box(s, M, y, CW, h, fill=WHITE, line=LINE, lw=0.7)
            self.box(s, M + 0.18, y + 0.13, 0.34, 0.28, fill=BLUE)
            self.txt(s, M + 0.18, y + 0.13, 0.34, 0.28, 'Q', size=11, bold=True,
                     color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                     font=EN)
            self.txt(s, M + 0.66, y + 0.13, CW - 0.9, 0.28, q, size=12, bold=True,
                     color=INK, anchor=MSO_ANCHOR.MIDDLE)
            self.box(s, M + 0.18, y + 0.46, 0.34, 0.28, fill=MAUVE)
            self.txt(s, M + 0.18, y + 0.46, 0.34, 0.28, 'A', size=11, bold=True,
                     color=INK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                     font=EN)
            self.txt(s, M + 0.66, y + 0.44, CW - 0.9, 0.32, a, size=10.5, color=GRAY,
                     anchor=MSO_ANCHOR.MIDDLE)
            y += gap
        return y

    def table(self, s, y, colw, rows, rh=0.44, hh=0.40, fs=10, hfs=11,
              x=M, w=CW, head=BLUE, aligns=None, bold_col0=True):
        """表（最大5行×5列）。ヘッダはブルー地・白文字"""
        sc = w / sum(colw)
        colw = [c * sc for c in colw]
        aligns = aligns or [PP_ALIGN.LEFT] * len(colw)
        cy = y
        for ri, row in enumerate(rows):
            hgt = hh if ri == 0 else rh
            cx = x
            for ci, cell in enumerate(row):
                self.box(s, cx, cy, colw[ci], hgt,
                         fill=head if ri == 0 else WHITE, line=LINE, lw=0.6)
                self.txt(s, cx + 0.12, cy, colw[ci] - 0.24, hgt, cell,
                         size=hfs if ri == 0 else fs,
                         bold=(ri == 0) or (bold_col0 and ci == 0),
                         color=WHITE if ri == 0 else INK,
                         align=PP_ALIGN.CENTER if ri == 0 else aligns[ci],
                         anchor=MSO_ANCHOR.MIDDLE)
                cx += colw[ci]
            cy += hgt
        return cy

    def flow(self, s, y, steps, h=0.72, gap=0.42, last_accent=True):
        """→ で連結する横フロー。最終ステップのみブルー反転"""
        n = len(steps)
        bw = (CW - gap * (n - 1)) / n
        for i, st in enumerate(steps):
            bx = M + i * (bw + gap)
            last = last_accent and i == n - 1
            self.box(s, bx, y, bw, h, fill=BLUE if last else FILL,
                     line=None if last else LINE, lw=0.6)
            self.txt(s, bx + 0.08, y, bw - 0.16, h, st, size=10.5, bold=last,
                     color=WHITE if last else INK, align=PP_ALIGN.CENTER,
                     anchor=MSO_ANCHOR.MIDDLE, space=1.25)
            if i < n - 1:
                self.txt(s, bx + bw, y, gap, h, '→', size=15, color=BLUE,
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, font=EN)
        return y + h + 0.2

    def bar_chart(self, s, y, data, h=2.45, unit='', color=BLUE, x=M, w=CW,
                  label_w=2.0):
        """横棒グラフ（フラット塗り・目盛りなし）"""
        mx = max(v for _, v in data) or 1
        bh = min(0.42, (h - 0.2) / len(data) - 0.16)
        gap = (h - bh * len(data)) / max(len(data), 1)
        by = y
        plot_w = w - label_w - 0.9
        for lab, v in data:
            self.txt(s, x, by, label_w - 0.15, bh, lab, size=10, color=INK,
                     align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
            self.box(s, x + label_w, by, max(plot_w * v / mx, 0.02), bh, fill=color)
            self.txt(s, x + label_w + plot_w * v / mx + 0.10, by, 0.9, bh,
                     f'{v:,}{unit}', size=10, bold=True, color=INK,
                     anchor=MSO_ANCHOR.MIDDLE, font=EN)
            by += bh + gap
        return y + h

    def column_chart(self, s, y, data, h=2.6, unit='', x=M, w=CW, colors=None):
        """縦棒グラフ（フラット塗り・ベースライン付き）"""
        mx = max(v for _, v in data) or 1
        n = len(data)
        gap = w / (n * 2 + 1)
        bw = gap
        self.box(s, x, y + h, w, 0.012, fill=LINE)
        for i, (lab, v) in enumerate(data):
            bx = x + gap * (i * 2 + 1)
            bh = (h - 0.35) * v / mx
            col = (colors[i] if colors and i < len(colors) else BLUE)
            self.box(s, bx, y + h - bh, bw, bh, fill=col)
            self.txt(s, bx - 0.2, y + h - bh - 0.30, bw + 0.4, 0.26, f'{v:,}{unit}',
                     size=10, bold=True, color=INK, align=PP_ALIGN.CENTER, font=EN)
            self.txt(s, bx - 0.3, y + h + 0.10, bw + 0.6, 0.26, lab, size=10, color=INK,
                     align=PP_ALIGN.CENTER)
        return y + h + 0.42

    def callout(self, s, y, text, h=0.52, tone='blue'):
        """強調ボックス。tone='blue'（要点）/ 'red'（警告）"""
        col = BLUE if tone == 'blue' else RED
        self.box(s, M, y, CW, h, fill=PALE if tone == 'blue' else WHITE, line=col, lw=1.1)
        self.txt(s, M + 0.2, y, CW - 0.4, h, text, size=11.5, bold=True, color=col,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        return y + h + 0.2

    def note(self, s, y, text, tone='gray'):
        col = {'gray': GRAY, 'red': RED, 'blue': BLUE}[tone]
        self.txt(s, M, y, CW, 0.24, text, size=9, color=col)
        return y + 0.28

    def save(self, path):
        if self.total is None:
            self.total = self.n
        self.prs.save(path)
        return path
