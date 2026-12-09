# -*- coding: utf-8 -*-
"""pptx_footer.py —— 给 PPT 自动补「章节名 + 页码」页脚

用法：
    python pptx_footer.py 输入.pptx                      # 输出 输入_加页码.pptx
    python pptx_footer.py 输入.pptx -o 输出.pptx
    python pptx_footer.py 输入.pptx --dry-run            # 只报告，不改文件
    python pptx_footer.py 输入.pptx --skip-first --skip-last

规则：
    - 封面（第 1 页）与致谢页（最后 1 页）默认跳过，可用 --no-skip 取消
    - 已有页码的页不重复添加
    - 章节名自动识别：向上找最近的含 "PART N" / "第N部分" / "第N章" 的页
    - 页脚区与其它形状重叠时跳过该页并报告（不硬塞）
    - 永远写新文件，不覆盖原文件
"""
from __future__ import annotations

import io, re, sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

EMU_PER_IN = 914400
GRAY = RGBColor(0x5A, 0x64, 0x72)          # 浅底用（白底对比度约 5.6:1）
LIGHT = RGBColor(0xF0, 0xF2, 0xF5)        # 深底用
FONT = '微软雅黑'
CHAPTER_PAT = re.compile(r'(PART\s*\d+|第\s*\d+\s*[部分章]|^\d+[、.]\s*\S{2,})', re.I)
PAGENUM_PAT = re.compile(r'^\s*(\d{1,3}|第\s*\d+\s*页|\d+\s*/\s*\d+)\s*$')


def _fix_stdout():
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')


def box(sh):
    try:
        if None in (sh.left, sh.top, sh.width, sh.height):
            return None
        return (int(sh.left), int(sh.top), int(sh.width), int(sh.height))
    except Exception:
        return None


def walk(shapes):
    for sh in shapes:
        yield sh
        try:
            if sh.shape_type == 6:  # GROUP
                yield from walk(sh.shapes)
        except Exception:
            pass


def slide_texts(slide):
    out = []
    for sh in walk(slide.shapes):
        if sh.has_text_frame and sh.text_frame.text.strip():
            out.append(sh.text_frame.text.strip())
    return out


def has_pagenum(slide, H):
    for sh in walk(slide.shapes):
        if not sh.has_text_frame:
            continue
        b = box(sh)
        if not b or b[1] < H * 0.85:
            continue
        if PAGENUM_PAT.match(sh.text_frame.text.strip()):
            return True
    return False


def _shape_max_font(sh):
    try:
        for para in sh.text_frame.paragraphs:
            for run in para.runs:
                if run.font.size:
                    return run.font.size.pt
    except Exception:
        pass
    return 0.0


def detect_chapter(slide):
    """返回 (章节名, 是否章节页)。

    章节页判定：文本里出现 PART N / 第N部分 / 第N章。
    章节名取该页**字号最大**且不是纯 PART 编号的那行（≤24 字）。
    """
    strict = re.compile(r'(PART\s*\d+|第\s*\d+\s*[部分章])', re.I)
    texts = []
    is_section = False
    for sh in walk(slide.shapes):
        if not sh.has_text_frame:
            continue
        t = sh.text_frame.text.strip()
        if not t:
            continue
        if strict.search(t):
            is_section = True
        texts.append((t, _shape_max_font(sh)))
    if not is_section:
        return None, False
    cands = []
    for t, fs in texts:
        first = t.splitlines()[0].strip()
        if not first or strict.search(first):
            continue
        if len(first) > 24:
            continue
        cands.append((fs, len(first), first))
    if cands:
        # 先按字号，再按长度
        cands.sort(key=lambda x: (-x[0], -x[1]))
        return cands[0][2], True
    return '', True

def cover_title(prs):
    """没有章节页时，用封面字号最大的那行做页脚标签"""
    if len(prs.slides) == 0:
        return ''
    cands = []
    for sh in walk(prs.slides[0].shapes):
        if not sh.has_text_frame:
            continue
        raw = sh.text_frame.text.strip()
        lines = raw.splitlines() if raw else []
        t = lines[0].strip() if lines else ''
        if len(t) < 4 or len(t) > 24:
            continue
        cands.append((_shape_max_font(sh), len(t), t))
    if not cands:
        return ''
    cands.sort(key=lambda x: (-x[0], -x[1]))
    return cands[0][2]


def _rects_overlap(a, b):
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    return not (ax + aw <= bx or bx + bw <= ax or ay + ah <= by or by + bh <= ay)


def occupied(slide, rect):
    """给定矩形区域内是否有其它形状"""
    hits = []
    for sh in walk(slide.shapes):
        b = box(sh)
        if not b:
            continue
        if _rects_overlap(b, rect) and b[2] * b[3] > 0:
            hits.append(sh.name)
    return hits


def find_slots(slide, prs):
    """返回 (章节名位置, 页码位置)；两者都可为 None 表示放不下。

    从最底部向上试 4 档（0.42 / 0.58 / 0.74 / 0.90 英寸）；左侧与右侧分别判定。
    """
    W, H = int(prs.slide_width), int(prs.slide_height)
    left_x, left_w = Inches(0.45), Inches(6.5)
    right_w = Inches(0.85)
    right_x = W - right_w - Inches(0.45)
    band_h = Inches(0.30)

    left_slot = right_slot = None
    widths = [Inches(6.5), Inches(4.5), Inches(3.0), Inches(1.8)]
    for off_in in (0.42, 0.56, 0.70, 0.84, 0.98, 1.12, 1.30, 1.50):
        top = H - Inches(off_in)
        if right_slot is None and not occupied(slide, (right_x, top, right_w, band_h)):
            right_slot = (right_x, top, right_w, band_h)
        if left_slot is None:
            for w in widths:
                if not occupied(slide, (left_x, top, w, band_h)) and \
                        (right_slot is None or left_x + w <= right_slot[0] - Inches(0.1)):
                    left_slot = (left_x, top, w, band_h)
                    break
    return left_slot, right_slot


def _lum(rgb):
    def f(v):
        v /= 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(rgb[0]) + 0.7152 * f(rgb[1]) + 0.0722 * f(rgb[2])


def pick_color(slide, rect):
    """按页脚位置的底色选文字色：浅底用灰、深底用白/浅灰"""
    best = None
    for sh in walk(slide.shapes):
        try:
            if sh.fill.type != 1:  # 只要实心填充
                continue
            col = sh.fill.fore_color.rgb
            if col is None:
                continue
        except Exception:
            continue
        b = box(sh)
        if not b or not _rects_overlap(b, rect):
            continue
        area = b[2] * b[3]
        if best is None or area > best[1]:
            best = ((col[0], col[1], col[2]), area)
    if best is None:
        return GRAY
    lum = _lum(best[0])
    return GRAY if lum > 0.5 else LIGHT


def _put(slide, rect, text, align_right=False):
    x, y, w, h = rect
    color = pick_color(slide, rect)
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = 0
    tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT if align_right else PP_ALIGN.LEFT
    r = p.add_run()
    r.text = text
    r.font.size = Pt(11)
    r.font.name = FONT
    r.font.color.rgb = color


def add_footer(slide, prs, page_no, chapter, dry=False):
    left_slot, right_slot = find_slots(slide, prs)
    if dry:
        return left_slot is not None or right_slot is not None
    if chapter and left_slot:
        _put(slide, left_slot, chapter)
    if right_slot:
        _put(slide, right_slot, str(page_no), align_right=True)
    return (left_slot is not None) or (right_slot is not None)

def main():
    _fix_stdout()
    argv = sys.argv[1:]
    if not argv or argv[0].startswith('--'):
        print(__doc__)
        return 2

    src = Path(argv[0])
    out = None
    if '-o' in argv:
        out = Path(argv[argv.index('-o') + 1])
    dry = '--dry-run' in argv
    skip_first = '--skip-first' in argv or '--no-skip' not in argv
    skip_last = '--skip-last' in argv or '--no-skip' not in argv

    prs = Presentation(src)
    H = int(prs.slide_height)
    n = len(prs.slides)

    chapter = cover_title(prs) or src.stem.replace('_加页码', '')[:20]
    added = skipped = collided = 0
    report = []

    for idx, slide in enumerate(prs.slides, 1):
        ch, is_section = detect_chapter(slide)
        if ch:
            chapter = ch
        # 章节页也加页码（只是不写章节名，避免自己指自己）
        if skip_first and idx == 1:
            continue
        if skip_last and idx == n:
            continue
        if has_pagenum(slide, H):
            skipped += 1
            continue
        ok = add_footer(slide, prs, idx, chapter, dry=dry)
        if not ok:
            collided += 1
            report.append((idx, '跳过（底部全被占）', '试了 4 档位置'))
            continue
        added += 1
        report.append((idx, '已加', (chapter or '—') + ('（章节页）' if is_section else '')))

    print('=' * 62)
    print(f'  {src.name}  {n} 页   {"（预览，未写文件）" if dry else ""}')
    print('=' * 62)
    print(f'  已加页脚: {added} 页')
    print(f'  已有页码跳过: {skipped} 页')
    print(f'  页脚区冲突跳过: {collided} 页')
    for pg, status, detail in report[:20]:
        print(f'    p{pg:<3} {status:<12} {detail}')
    if len(report) > 20:
        print(f'    … 其余 {len(report)-20} 条省略')

    if not dry:
        if out is None:
            out = src.with_name(src.stem + '_加页码' + src.suffix)
        prs.save(out)
        print(f'\n  已保存: {out}')
    print()
    return 0


if __name__ == '__main__':
    sys.exit(main())
