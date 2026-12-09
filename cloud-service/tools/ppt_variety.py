# -*- coding: utf-8 -*-
"""ppt_variety.py —— 检查并改善 PPT 的"视觉节奏"（背景重复 / 页面空洞）

两个问题：
    1 背景重复：母版/版式里的横带、底栏被每页复用，看久了"一个样"
    2 页面空洞：一页只有几句话，没有数字、图表、表格撑场面

用法：
    python ppt_variety.py 文件.pptx                 # 只诊断
    python ppt_variety.py 文件.pptx --apply         # 按章节给横带换色（输出 _换色.pptx）
    python ppt_variety.py 文件.pptx --apply --keep-section-photo

--apply 做什么：
    把内容页顶部横带盖成"本节颜色"的纯色块，章节页保留原照片；
    色块插到最底层（z 序），标题仍在上面，不会被遮住。
"""
from __future__ import annotations

import copy, io, re, sys
from collections import Counter
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.dml import MSO_FILL
from pptx.util import Emu

# 按章节轮换的深色（保持紫系，靠明度拉开节奏）
SECTION_COLORS = ['7E36B6', '5B2A85', '9A6BD0', '4E2178', '8A4BC0']
BAND_H_RATIO = 0.155          # 实测内容页横带高度约 15.5%


def _fix_stdout():
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')


def walk(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                yield from walk(sh.shapes)
            except Exception:
                pass


def slide_text(slide):
    return ' '.join(sh.text_frame.text for sh in walk(slide.shapes)
                    if sh.has_text_frame and sh.text_frame.text.strip())


def is_section_page(slide):
    t = slide_text(slide)
    return bool(re.search(r'PART\s*\d+|第\s*\d+\s*[部分章]', t, re.I))


def frame_signature(slide, prs):
    """几何指纹：按形状布局算，能区分"同一版式但排布不同"的页面"""
    W, H = int(prs.slide_width), int(prs.slide_height)
    boxes = []
    for sh in slide.shapes:
        if None in (sh.left, sh.top, sh.width, sh.height):
            continue
        boxes.append((int(sh.shape_type), round(sh.left / W, 1), round(sh.top / H, 1),
                      round(sh.width / W, 1), round(sh.height / H, 1)))
    if boxes:
        import hashlib
        return 'geom:' + hashlib.md5(str(sorted(boxes)).encode()).hexdigest()[:6]
    return 'empty'

def _legacy_signature(slide, prs):
    """旧口径：版式名 + 横带（保留参考）"""
    lay = slide.slide_layout.name
    H = prs.slide_height
    W = prs.slide_width
    # 先看本页有没有自己盖的色块（--apply 的产物）
    for sh in slide.shapes:
        if sh.top is None or sh.width is None:
            continue
        if sh.top < H * 0.02 and sh.width > W * 0.9 and (sh.height or 0) < H * 0.3:
            try:
                if sh.fill.type == MSO_FILL.SOLID:
                    col = sh.fill.fore_color.rgb
                    return f'{lay}|纯色{col[0]:02X}{col[1]:02X}{col[2]:02X}'
            except Exception:
                pass
    band = '无'
    for sh in slide.slide_layout.shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and sh.top is not None and sh.top < H * 0.02:
            band = f'图{int((sh.height or 0) / H * 100)}%'
            break
    return f'{lay}|{band}'


def richness(prs):
    """视觉丰富度：图片 / 渐变 / 自由形状 / 图标（按每页均值）"""
    from pptx.enum.dml import MSO_FILL
    n = max(1, len(prs.slides))
    pics = grads = frees = 0
    for slide in prs.slides:
        for sh in walk(slide.shapes):
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pics += 1
            elif sh.shape_type == MSO_SHAPE_TYPE.FREEFORM:
                frees += 1
            try:
                if sh.fill.type == MSO_FILL.GRADIENT:
                    grads += 1
            except Exception:
                pass
    return {'pics': pics, 'grads': grads, 'frees': frees,
            'pics_per_page': pics / n, 'grads_per_page': grads / n}


def max_run(seq):
    """连续相同值的最大长度"""
    best = cur = 1
    for i in range(1, len(seq)):
        cur = cur + 1 if seq[i] == seq[i - 1] else 1
        best = max(best, cur)
    return best if seq else 0


def diagnose(prs):
    n = len(prs.slides)
    frames = []
    rows = []
    for idx, slide in enumerate(prs.slides, 1):
        frames.append(frame_signature(slide, prs))
        nums = 0
        pics = charts = tables = 0
        chars = 0
        for sh in walk(slide.shapes):
            if sh.has_text_frame:
                t = sh.text_frame.text
                nums += len(re.findall(r'\d+(?:\.\d+)?', t))
                chars += len(t.strip())
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pics += 1
            if getattr(sh, 'has_chart', False) and sh.has_chart:
                charts += 1
            if getattr(sh, 'has_table', False) and sh.has_table:
                tables += 1
        rows.append({'page': idx, 'nums': nums, 'pics': pics, 'charts': charts,
                     'tables': tables, 'chars': chars, 'section': is_section_page(slide)})
    return frames, rows


def apply_colors(prs, keep_section_photo=True):
    """给内容页横带盖本节色块"""
    from pptx.util import Inches
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE

    W, H = int(prs.slide_width), int(prs.slide_height)
    band_h = Emu(int(H * BAND_H_RATIO))
    section = 0
    changed = 0
    for idx, slide in enumerate(prs.slides, 1):
        if idx == 1:
            continue
        if is_section_page(slide):
            section += 1
            if keep_section_photo:
                continue
        color = SECTION_COLORS[(section - 1) % len(SECTION_COLORS)] if section > 0 else SECTION_COLORS[0]
        rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, band_h)
        rect.fill.solid()
        rect.fill.fore_color.rgb = RGBColor(int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16))
        rect.line.fill.background()
        rect.shadow.inherit = False
        # 移到最底层，避免盖住标题
        sp = rect._element
        tree = sp.getparent()
        tree.remove(sp)
        tree.insert(2, sp)
        changed += 1
    return changed


def main():
    _fix_stdout()
    argv = [a for a in sys.argv[1:] if not a.startswith('--')]
    apply = '--apply' in sys.argv
    keep_photo = '--keep-section-photo' in sys.argv
    if not argv:
        print(__doc__)
        return 2

    src = Path(argv[0])
    prs = Presentation(src)
    frames, rows = diagnose(prs)
    n = len(prs.slides)

    print('=' * 70)
    print(f'  {src.name}  {n} 页  视觉节奏诊断')
    print('=' * 70)

    cnt = Counter(frames)
    print(f'\n[框架] {len(cnt)} 种 / {n} 页')
    for sig, c in cnt.most_common():
        print(f'    {c:>2} 页  {sig}')
    top_sig, top_c = cnt.most_common(1)[0]
    if top_c / n >= 0.5:
        print(f'    ⚠️ {top_c}/{n} 页用同一框架（横带+底栏完全一样），视觉上会"重复"')

    # 丰富度
    rich = richness(prs)
    print(f"\n[丰富度] 图片 {rich['pics']}（{rich['pics_per_page']:.1f}/页）"
          f" · 渐变 {rich['grads']}（{rich['grads_per_page']:.1f}/页）"
          f" · 自由形状 {rich['frees']}")
    sparse = rich['pics_per_page'] < 0.6 or rich['grads_per_page'] < 0.5
    print('    ⚠️ 视觉元素偏少，容易显得"空/平"' if sparse else '    ✅ 视觉元素充足')

    # 节奏：连续同构页数
    run = max_run(frames)
    print(f'\n[节奏] 连续同构最多 {run} 页' + ('（超过 2 页会显得重复）' if run > 2 else ' ✅'))

    print('\n[空洞] 内容页的数据支撑（数字 / 图 / 表）')
    hollow = []
    for r in rows:
        if r['section'] or r['page'] in (1, n):
            continue
        score = r['nums'] + (r['pics'] + r['charts'] + r['tables']) * 5
        flag = '⚠️ 偏空' if score < 12 else ''
        if flag:
            hollow.append(r['page'])
        print(f"    p{r['page']:<3} 数字{r['nums']:<3} 图{r['pics']:<2} 表{r['tables']:<2} 图表格{r['charts']:<2} 字数{r['chars']:<4} {flag}")
    if hollow:
        print(f'    ⚠️ {len(hollow)} 页偏空: {hollow}')

    if apply:
        changed = apply_colors(prs, keep_photo)
        out = src.with_name(src.stem + '_换色' + src.suffix)
        prs.save(out)
        print(f'\n  已给 {changed} 页横带换本节色，保存: {out}')
    print()
    bad = sparse or run > 2 or bool(hollow)
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
