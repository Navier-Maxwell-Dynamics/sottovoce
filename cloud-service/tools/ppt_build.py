# -*- coding: utf-8 -*-
"""ppt_build.py —— 按"电影感版式"规则生成可编辑 PPTX。

设计原则
- 一页一件事：文字块 ≤ 4、全页字数 ≤ 60、最大字号 ≥ 36pt、字号种类 ≤ 4
- 图全出血，不加卡片/边框/投影；文字压在图的暗部或纯色底上
- 文字块宽 ≤ 画布 45%，标题为结论句
- 跨页同名对象（!!bg / !!title / !!photo / !!rule）供 PowerPoint「平滑」转场匹配
- 文档属性清空，不留作者信息

用法
    python ppt_build.py spec.json -o 输出.pptx

spec.json 结构见 examples/dsh-build-demo.json 与 README。
"""
from __future__ import annotations

import io
import json
import os
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

W, H = 13.333, 7.5
MAX_TEXT_W = 5.9            # 文字块最大宽度，约画布 44%
LINE_K = 38.0               # 框高(in) ≈ 行数 × 字号 / 38
MICRO_GAP = 0.34

DEFAULT_PALETTE = {
    'ink': '#12151A',
    'paper': '#FFFFFF',
    'accent': '#F2C11B',
    'accent2': '#2B6CB0',
    'muted': '#5F646C',
    'onDark': '#F7F9FC',
    'onDarkMuted': '#EDF2F8',
}

DEFAULT_FONTS = {
    'thin': 'Noto Sans SC Light',
    'body': 'Noto Sans SC',
}


def hex_rgb(value: str) -> RGBColor:
    v = value.strip().lstrip('#')
    return RGBColor(int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16))


def lines_of(text: str) -> list[str]:
    return [s for s in str(text).split('\n')]


def box_height(text: str, size: float) -> float:
    return max(1, len(lines_of(text))) * size / LINE_K + 0.12


def fit_size(text: str, size: float, width: float) -> float:
    """按最长一行字数压字号，保证一行放得下。"""
    longest = max((len(s) for s in lines_of(text)), default=0)
    if longest == 0:
        return size
    cap = width * 72 / longest * 0.94
    return max(26.0, min(size, cap))


def style_run(run, size, color, family, spacing=None):
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.name = family
    rPr = run._r.get_or_add_rPr()
    for tag in ('a:ea', 'a:cs'):
        el = rPr.find(qn(tag))
        if el is None:
            el = rPr.makeelement(qn(tag), {})
            rPr.append(el)
        el.set('typeface', family)
    if spacing is not None:
        rPr.set('spc', str(int(spacing)))


def add_text(slide, x, y, w, h, text, size, color, family,
             spacing=None, line_sp=1.16, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, name=None):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for i, line in enumerate(lines_of(text)):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_sp
        run = p.add_run()
        run.text = line
        style_run(run, size, color, family, spacing)
    if name:
        box.name = name
    return box


def set_alpha(shape, pct: float):
    """给纯色填充或线条加透明度。"""
    for holder in (shape.fill.fore_color, shape.line.color):
        try:
            srgb = holder._xFill.find(qn('a:srgbClr'))
        except Exception:
            srgb = None
        if srgb is not None:
            srgb.append(srgb.makeelement(qn('a:alpha'), {'val': str(int(pct * 100000))}))
            return


def set_background(slide, color):
    """直接设页面背景，不额外铺一个整页矩形。"""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_rect(slide, x, y, w, h, color, name=None, alpha=None):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    if alpha is not None:
        set_alpha(shp, alpha)
    if name:
        shp.name = name
    return shp


def add_picture(slide, path, name='!!photo'):
    if not path or not os.path.exists(path):
        return None
    pic = slide.shapes.add_picture(path, 0, 0, Inches(W), Inches(H))
    pic.name = name
    return pic


def no_shadow(slide):
    for shp in slide.shapes:
        try:
            shp.shadow.inherit = False
        except Exception:
            pass



def add_pageno(slide, index: int, total: int, dark: bool, color: RGBColor, family: str):
    """右下角页码；同一名字以便跨页平滑。"""
    add_text(slide, 11.55, 6.95, 0.9, 0.3, f'{index:02d} / {total:02d}', 9, color,
             family, spacing=120, align=PP_ALIGN.RIGHT, name='!!pageno')


def add_value_unit(slide, x, y, value, unit, num_color, unit_color, num_family, unit_family, size=78):
    """一个段落两段 run：大数字 + 小单位，基线对齐。"""
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(7.2), Inches(1.75))
    tf = box.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.BOTTOM
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.line_spacing = 1.0
    big = p.add_run()
    big.text = value
    style_run(big, size, num_color, num_family, spacing=-int(size * 0.3))
    if unit:
        small = p.add_run()
        small.text = '  ' + unit
        style_run(small, max(16, int(size * 0.26)), unit_color, unit_family, spacing=0)
        small.font._rPr.set('baseline', '-25000') if small.font._rPr is not None else None
    box.name = '!!num'
    return box


def add_scrim_gradient(slide, y0: float, ink: RGBColor, name: str = '!!scrim'):
    """底部渐变压暗：一个形状 + 四段色标，避免分层色带。"""
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(y0), Inches(W), Inches(H - y0))
    shp.line.fill.background()
    fill = shp.fill
    fill.gradient()
    grad = fill._xPr.find(qn('a:gradFill'))
    gs_lst = grad.find(qn('a:gsLst'))
    for child in list(gs_lst):
        gs_lst.remove(child)
    hex_color = '%02X%02X%02X' % (ink[0], ink[1], ink[2])
    for pos, alpha in ((0, 0), (35000, 30000), (70000, 60000), (100000, 84000)):
        gs = gs_lst.makeelement(qn('a:gs'), {'pos': str(pos)})
        clr = gs.makeelement(qn('a:srgbClr'), {'val': hex_color})
        clr.append(clr.makeelement(qn('a:alpha'), {'val': str(alpha)}))
        gs.append(clr)
        gs_lst.append(gs)
    lin = grad.find(qn('a:lin'))
    if lin is None:
        lin = grad.makeelement(qn('a:lin'), {})
        grad.append(lin)
    lin.set('ang', '5400000')
    lin.set('scaled', '0')
    shp.name = name
    return shp


class Builder:
    def __init__(self, spec: dict):
        self.spec = spec
        palette = dict(DEFAULT_PALETTE)
        palette.update(spec.get('palette') or {})
        self.c = {k: hex_rgb(v) for k, v in palette.items()}
        fonts = dict(DEFAULT_FONTS)
        fonts.update(spec.get('fonts') or {})
        self.f_thin = fonts['thin']
        self.f_body = fonts['body']
        self.meta = spec.get('meta') or ''
        self.prs = Presentation()
        self.prs.slide_width = Inches(W)
        self.prs.slide_height = Inches(H)
        self.blank = self.prs.slide_layouts[6]
        self.warnings: list[str] = []

    # ---------- 各页型 ----------
    def cover(self, page):
        s = self.prs.slides.add_slide(self.blank)
        set_background(s, self.c['ink'])
        kicker = page.get('kicker')
        if kicker:
            add_text(s, 0.95, 1.55, MAX_TEXT_W, 0.3, kicker, 10, self.c['accent'],
                     self.f_body, spacing=200, name='!!kicker')
        title = page.get('title', '')
        size = fit_size(title, 58, 7.4)
        h = box_height(title, size)
        add_text(s, 0.95, 2.05, 7.4, h, title, size, self.c['onDark'], self.f_thin,
                 spacing=-22, line_sp=1.12, name='!!title')
        sub = page.get('subtitle')
        if sub:
            add_text(s, 0.95, 2.05 + h + 0.32, 7.2, 0.9, sub, 17, self.c['onDarkMuted'],
                     self.f_body, spacing=30, line_sp=1.5, name='!!subtitle')
        meta = page.get('meta') or self.meta
        if meta:
            add_text(s, 0.95, 6.55, 7.0, 0.3, meta, 9, self.c['muted'], self.f_body,
                     spacing=80, name='!!meta')
        add_rect(s, 0.95, 6.95, 3.2, 0.015, self.c['accent'], '!!rule')
        return s

    def points(self, page):
        s = self.prs.slides.add_slide(self.blank)
        set_background(s, self.c['paper'])
        title = page.get('title', '')
        size = fit_size(title, 34, MAX_TEXT_W)
        h = box_height(title, size)
        add_text(s, 0.95, 1.10, MAX_TEXT_W, h, title, size, self.c['ink'], self.f_thin,
                 spacing=-15, name='!!title')
        items = page.get('items') or []
        top = 1.10 + h + 0.55
        gap = min(1.05, 4.4 / max(len(items), 1))
        for i, item in enumerate(items, 1):
            y = top + (i - 1) * gap
            add_text(s, 0.95, y, 0.55, 0.35, f'{i:02d}', 11, self.c['accent'], self.f_body,
                     spacing=60, name=f'!!idx{i}')
            add_text(s, 1.65, y - 0.06, 9.4, 0.42, item, 19, self.c['ink'], self.f_body,
                     spacing=10, name=f'!!item{i}')
        note = page.get('note')
        if note:
            add_text(s, 0.95, 6.55, 7.6, 0.3, note, 9, self.c['muted'], self.f_body,
                     spacing=40, name='!!note')
        add_rect(s, 0.95, 6.95, 3.2, 0.015, self.c['accent'], '!!rule')
        return s

    def agenda(self, page):
        s = self.prs.slides.add_slide(self.blank)
        set_background(s, self.c['paper'])
        title = page.get('title', '')
        size = fit_size(title, 40, MAX_TEXT_W)
        add_text(s, 0.95, 0.95, MAX_TEXT_W, box_height(title, size), title, size,
                 self.c['ink'], self.f_thin, spacing=-20, name='!!title')
        items = page.get('items') or []
        body = '\n'.join(items)
        add_text(s, 0.95, 1.95, MAX_TEXT_W, len(items) * 18 / LINE_K + 0.6, body, 18,
                 self.c['ink'], self.f_body, line_sp=1.9, name='!!body')
        if self.meta:
            add_text(s, 0.95, 6.62, 4.6, 0.3, self.meta, 9, self.c['muted'],
                     self.f_body, spacing=120, name='!!meta')
        add_rect(s, 0.95, 6.95, 3.2, 0.015, self.c['accent'], '!!rule')
        return s

    def frame(self, page):
        s = self.prs.slides.add_slide(self.blank)
        set_background(s, self.c['ink'])
        add_picture(s, page.get('image'))
        add_rect(s, 0, 0, W, H, self.c['ink'], '!!scrim', alpha=0.18)
        add_scrim_gradient(s, 3.6, self.c['ink'])
        title = page.get('title', '')
        size = fit_size(title, 44, MAX_TEXT_W)
        h = box_height(title, size)
        y = 6.55 - h
        add_text(s, 0.95, y, MAX_TEXT_W, h, title, size, self.c['onDark'],
                 self.f_thin, spacing=-20, line_sp=1.18, name='!!title')
        kicker = page.get('kicker')
        if kicker:
            add_text(s, 0.95, y - 0.52, MAX_TEXT_W, 0.3, kicker, 10, self.c['accent'],
                     self.f_body, spacing=200, name='!!kicker')
        note = page.get('note')
        if note:
            add_text(s, 0.95, 6.72, MAX_TEXT_W, 0.3, note, 9, self.c['onDarkMuted'],
                     self.f_body, spacing=60, name='!!note')
        return s

    def flat(self, page):
        s = self.prs.slides.add_slide(self.blank)
        color = self.c['accent'] if page.get('color', 'accent') == 'accent' else self.c['accent2']
        set_background(s, color)
        # 按背景亮度选文字色，避免深底深字
        lum = (color[0] * 299 + color[1] * 587 + color[2] * 114) / 1000
        text_color = self.c['onDark'] if lum < 140 else self.c['ink']
        title = page.get('title', '')
        size = fit_size(title, 56, MAX_TEXT_W)
        h = box_height(title, size)
        add_text(s, 0.95, 3.35 - h / 2, MAX_TEXT_W, h, title, size, text_color,
                 self.f_thin, spacing=-25, line_sp=1.06, name='!!title')
        note = page.get('note')
        if note:
            add_text(s, 0.95, 3.35 + h / 2 + MICRO_GAP, MAX_TEXT_W, 0.3, note, 9,
                     text_color, self.f_body, spacing=80, name='!!note')
        kicker = page.get('kicker')
        if kicker:
            add_text(s, 0.95, 1.45, MAX_TEXT_W, 0.3, kicker, 10, text_color,
                     self.f_body, spacing=200, name='!!kicker')
        return s

    def stat(self, page):
        s = self.prs.slides.add_slide(self.blank)
        set_background(s, self.c['paper'])
        title = page.get('title', '')
        size = fit_size(title, 32, 8.4)
        h = box_height(title, size)
        add_text(s, 0.95, 1.10, 8.4, h, title, size, self.c['ink'], self.f_thin,
                 spacing=-15, name='!!title')
        note = page.get('note')
        y = 1.10 + h + 0.18
        if note:
            add_text(s, 0.95, y, 8.0, 0.3, note, 10, self.c['muted'], self.f_body,
                     spacing=40, name='!!note')
            y += 0.42

        value = str(page.get('value', ''))
        unit = str(page.get('unit', ''))
        num_size = page.get('size', 84)
        add_value_unit(s, 0.95, 3.30, value, unit, self.c['ink'], self.c['muted'],
                       self.f_thin, self.f_body, size=num_size)
        label = page.get('label')
        if label:
            add_text(s, 1.0, 5.16, 7.6, 0.3, label, 11, self.c['muted'], self.f_body,
                     spacing=60, name='!!label')
        ratio = page.get('ratio')
        if isinstance(ratio, (int, float)):
            add_rect(s, 1.0, 5.62, 4.6, 0.07, self.c['muted'], '!!track', alpha=0.22)
            add_rect(s, 1.0, 5.62, max(0.02, 4.6 * float(ratio)), 0.07, self.c['accent'], '!!fill')
        source = page.get('source')
        if source:
            add_text(s, 0.95, 6.62, 8.4, 0.3, source, 9, self.c['muted'], self.f_body,
                     spacing=40, name='!!source')
        add_rect(s, 0.95, 6.95, 3.2, 0.015, self.c['accent'], '!!rule')
        return s

    def chart(self, page):
        s = self.prs.slides.add_slide(self.blank)
        set_background(s, self.c['paper'])
        title = page.get('title', '')
        size = fit_size(title, 30, 9.4)
        h = box_height(title, size)
        add_text(s, 0.95, 1.02, 9.4, h, title, size, self.c['ink'], self.f_thin,
                 spacing=-12, name='!!title')
        path = page.get('image')
        note = page.get('note')
        y = 1.02 + h + 0.16
        if note:
            add_text(s, 0.95, y, 9.0, 0.3, note, 10, self.c['muted'], self.f_body,
                     spacing=40, name='!!note')
            y += 0.34
        if path and os.path.exists(path):
            from PIL import Image as _Img
            iw, ih = _Img.open(path).size
            box_w, box_h = 11.6, H - y - 0.95
            scale = min(box_w / iw, box_h / ih)
            w_in, h_in = iw * scale, ih * scale
            left = (W - w_in) / 2
            s.shapes.add_picture(path, Inches(left), Inches(y + (box_h - h_in) / 2),
                                 Inches(w_in), Inches(h_in)).name = '!!figure'
        else:
            add_text(s, 0.95, y + 0.5, 9.0, 0.3, '（缺图）', 11, self.c['muted'], self.f_body, name='!!missing')
        source = page.get('source')
        if source:
            add_text(s, 0.95, 6.62, 9.6, 0.3, source, 9, self.c['muted'], self.f_body,
                     spacing=40, name='!!source')
        add_rect(s, 0.95, 6.95, 3.2, 0.015, self.c['accent'], '!!rule')
        return s

    def quiet(self, page):
        s = self.prs.slides.add_slide(self.blank)
        set_background(s, self.c['ink'])
        title = page.get('title', '')
        size = fit_size(title, 38, MAX_TEXT_W)
        h = box_height(title, size)
        add_text(s, 0.95, 3.3 - h / 2, MAX_TEXT_W, h, title, size, self.c['onDark'],
                 self.f_thin, spacing=-10, name='!!title')
        return s

    def closing(self, page):
        s = self.prs.slides.add_slide(self.blank)
        set_background(s, self.c['paper'])
        title = page.get('title', '')
        size = fit_size(title, 38, MAX_TEXT_W)
        h = box_height(title, size)
        add_text(s, 0.95, 3.05, MAX_TEXT_W, h, title, size, self.c['ink'], self.f_thin,
                 spacing=-15, name='!!title')
        chip = page.get('chip')
        if chip:
            width = max(1.2, len(chip) * 0.22 + 0.5)
            shape = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.95),
                                       Inches(3.05 + h + MICRO_GAP), Inches(width), Inches(0.36))
            shape.fill.solid()
            shape.fill.fore_color.rgb = self.c['paper']
            shape.line.color.rgb = self.c['muted']
            shape.line.width = Pt(0.75)
            shape.name = '!!chip'
            add_text(s, 0.95, 3.05 + h + MICRO_GAP + 0.075, width, 0.26, chip, 9,
                     self.c['ink'], self.f_body, align=PP_ALIGN.CENTER, name='!!chiptext')
        foot = page.get('foot')
        if foot:
            add_text(s, 0.95, 6.72, 7.0, 0.3, foot, 9, self.c['muted'], self.f_body,
                     spacing=40, name='!!foot')
        return s

    # ---------- 组装与自检 ----------
    def build(self, out: str) -> dict:
        kinds = {
            'cover': self.cover,
            'chart': self.chart,
            'points': self.points,
            'agenda': self.agenda,
            'frame': self.frame,
            'flat': self.flat,
            'stat': self.stat,
            'quiet': self.quiet,
            'closing': self.closing,
        }
        pages = self.spec.get('pages') or []
        if not pages:
            raise SystemExit('spec.pages 为空：至少要有一页')
        for index, page in enumerate(pages, 1):
            kind = page.get('type', 'flat')
            if kind not in kinds:
                raise SystemExit(f'第 {index} 页 type 未知：{kind}（可用：{", ".join(kinds)}）')
            slide = kinds[kind](page)
            self.check_page(index, page)
            dark = kind not in ('frame', 'flat', 'quiet', 'cover')
            if kind == 'cover':
                return_slide = slide
            else:
                return_slide = slide
            if kind != 'cover':
                add_pageno(slide, index, len(pages),
                           dark,
                           self.c['muted'] if dark else self.c['onDarkMuted'],
                           self.f_body)
        for slide in self.prs.slides:
            no_shadow(slide)
        self.scrub(out)
        return {'pages': len(pages), 'warnings': self.warnings, 'out': out}

    def check_page(self, index: int, page: dict):
        texts = [page.get('title', ''), page.get('note', ''), page.get('kicker', ''),
                 page.get('source', ''), page.get('unit', ''), page.get('foot', '')]
        texts += page.get('items') or []
        chars = sum(len(str(t)) for t in texts if t)
        if chars > 60 and page.get('type') not in ('points', 'agenda', 'cover'):
            self.warnings.append(f'p{index} 字数 {chars} > 60')
        if page.get('type') == 'frame' and not page.get('image'):
            self.warnings.append(f'p{index} frame 页缺少 image，将只有纯色底')

    def scrub(self, out: str):
        cp = self.prs.core_properties
        cp.author = ''
        cp.last_modified_by = ''
        cp.title = ''
        cp.subject = ''
        cp.comments = ''
        cp.keywords = ''
        cp.category = ''
        cp.revision = 1
        os.makedirs(os.path.dirname(os.path.abspath(out)) or '.', exist_ok=True)
        self.prs.save(out)


def main(argv=None):
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    argv = list(sys.argv[1:] if argv is None else argv)
    if not argv or argv[0].startswith('-'):
        print(__doc__)
        return 2
    spec_path = Path(argv[0])
    out = None
    if '-o' in argv:
        out = Path(argv[argv.index('-o') + 1])
    if out is None:
        out = spec_path.with_suffix('.pptx')
    if not spec_path.exists():
        print(f'找不到 spec：{spec_path}')
        return 2
    spec = json.loads(spec_path.read_text(encoding='utf-8'))
    result = Builder(spec).build(str(out))
    print(f'已生成 {result["out"]}（{result["pages"]} 页）')
    for warning in result['warnings']:
        print(f'  ⚠ {warning}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
