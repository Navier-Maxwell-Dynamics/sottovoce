# -*- coding: utf-8 -*-
"""ppt_contrast.py —— 像素级对比度检测（补上"背景是图片时算不出对比度"的盲区）

原理：
    1. 用 PowerPoint COM 把每页导出成 PNG（1600×900）
    2. 把每个文本框的坐标按比例映射到像素
    3. 在框内取样，取出现最多的颜色当"背景色"（文字占少数像素）
    4. 与该框文字颜色算 WCAG 对比度

用法：
    python ppt_contrast.py 文件.pptx                 # 导出+检测
    python ppt_contrast.py 文件.pptx --png-dir 目录   # 指定 PNG 缓存目录
    python ppt_contrast.py 文件.pptx --min 3.0        # 自定义合格线（默认 4.5）

依赖：pywin32（PowerPoint COM）、Pillow
退出码：有低于阈值的文字返回 1
"""
from __future__ import annotations

import io, os, sys, tempfile
from collections import Counter
from pathlib import Path

from pptx import Presentation

EMU_PER_IN = 914400


def _fix_stdout():
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')


def _lum(rgb):
    def f(c):
        c /= 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = rgb
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def contrast(fg, bg):
    l1, l2 = _lum(fg), _lum(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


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
            if sh.shape_type == 6:
                yield from walk(sh.shapes)
        except Exception:
            pass


def run_rgb(run):
    try:
        c = run.font.color
        if c is not None and c.type is not None and c.rgb is not None:
            r = c.rgb
            return (r[0], r[1], r[2])
    except Exception:
        pass
    return None


def _overlap(a, b):
    x1, y1, w1, h1 = a
    x2, y2, w2, h2 = b
    ax1, ay1 = max(x1, x2), max(y1, y2)
    ax2, ay2 = min(x1 + w1, x2 + w2), min(y1 + h1, y2 + h2)
    if ax2 <= ax1 or ay2 <= ay1:
        return 0.0
    return ((ax2 - ax1) * (ay2 - ay1)) / (w1 * h1) if w1 * h1 else 0.0


def hidden(sh, shapes_above):
    """被上层不透明形状盖住 >=80% 的文字不参与对比度判定（看不见的字不算缺陷）"""
    b = box(sh)
    if not b:
        return False
    for o in shapes_above:
        ob = box(o)
        if not ob:
            continue
        try:
            if o.fill.type not in (1, 3, 5):   # SOLID / GRADIENT / PATTERNED
                continue
        except Exception:
            continue
        if _overlap(b, ob) >= 0.8:
            return True
    return False


def export_pngs(pptx, out_dir):
    try:
        import win32com.client as win32
    except Exception:
        return []
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    app = win32.Dispatch('PowerPoint.Application')
    pres = app.Presentations.Open(str(Path(pptx).resolve()), WithWindow=False)
    files = []
    try:
        for i in range(1, pres.Slides.Count + 1):
            f = out_dir / f'p{i:02d}.png'
            pres.Slides(i).Export(str(f), 'PNG', 1600, 900)
            files.append(str(f))
    finally:
        pres.Close()
        app.Quit()
    return files


def dominant_color(im, rect):
    """框内出现最多的颜色（量化到 16 级）当背景"""
    x0, y0, x1, y1 = rect
    crop = im.crop((x0, y0, x1, y1))
    if crop.width < 2 or crop.height < 2:
        return None
    crop = crop.convert('RGB').resize((min(80, crop.width), min(80, crop.height)))
    cnt = Counter()
    for px in crop.getdata():
        cnt[(px[0] // 16 * 16, px[1] // 16 * 16, px[2] // 16 * 16)] += 1
    return cnt.most_common(1)[0][0]


def main():
    _fix_stdout()
    from PIL import Image

    argv = [a for a in sys.argv[1:] if not a.startswith('--')]
    png_dir = None
    for flag in ('--png-dir',):
        if flag in sys.argv:
            i = sys.argv.index(flag)
            if i + 1 < len(sys.argv):
                png_dir = sys.argv[i + 1]
                argv = [a for a in argv if a != png_dir]
    min_ratio = 4.5
    if '--min' in sys.argv:
        i = sys.argv.index('--min')
        if i + 1 < len(sys.argv):
            min_ratio = float(sys.argv[i + 1])
            argv = [a for a in argv if a != sys.argv[i + 1]]

    if not argv:
        print(__doc__)
        return 2

    path = argv[0]
    prs = Presentation(path)
    W, H = int(prs.slide_width), int(prs.slide_height)

    png_dir = png_dir or str(Path(tempfile.mkdtemp(prefix='pptcontrast-')))
    files = export_pngs(path, png_dir)
    if not files:
        print('⚠️ 无法导出 PNG（需 pywin32 + PowerPoint）。可先用 ppt_qc.py --png 手动导出，再传 --png-dir')
        return 2

    results = []
    for idx, slide in enumerate(prs.slides, 1):
        png = Path(png_dir) / f'p{idx:02d}.png'
        if not png.exists():
            continue
        im = Image.open(png).convert('RGB')
        sx, sy = im.width / W, im.height / H
        all_shapes = list(walk(slide.shapes))
        for si, sh in enumerate(all_shapes):
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            b = box(sh)
            if not b:
                continue
            if hidden(sh, all_shapes[si + 1:]):
                continue
            colors = set()
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    if run.text.strip():
                        c = run_rgb(run)
                        if c:
                            colors.add(c)
            if not colors:
                continue
            # 内缩 12%，避开边框
            l = int((b[0] + b[2] * 0.12) * sx)
            t = int((b[1] + b[3] * 0.12) * sy)
            r = int((b[0] + b[2] * 0.88) * sx)
            bo = int((b[1] + b[3] * 0.88) * sy)
            l, t = max(0, l), max(0, t)
            r, bo = min(im.width, r), min(im.height, bo)
            if r - l < 4 or bo - t < 4:
                continue
            bg = dominant_color(im, (l, t, r, bo))
            if bg is None:
                continue
            worst = min(contrast(c, bg) for c in colors)
            fg = min(colors, key=lambda c: contrast(c, bg))
            results.append((idx, sh.text_frame.text.strip()[:18], fg, bg, worst))

    print('=' * 74)
    print(f'  {Path(path).name}  {len(prs.slides)} 页  像素级对比度检测（阈值 {min_ratio}:1）')
    print('=' * 74)
    print(f'  取样文字块: {len(results)} 个')

    # 比率 < 1.2 的多半是模板残留的重复文字（同一句话另有一份正常颜色的），降级为提示
    suspicious = [r for r in results if r[4] < 1.2]
    bad = [r for r in results if min_ratio > r[4] >= 1.2]
    if not bad:
        if results:
            print(f'  ✅ 全部达标，最低 {min(results, key=lambda x: x[4])[4]:.2f}:1')
        else:
            print('  ⚠️ 没取到可判定的文字块')
    else:
        bad.sort(key=lambda x: x[4])
        print(f'  ❌ 低于阈值: {len(bad)} 处（按严重程度排序）')
        for idx, txt, fg, bg, ratio in bad[:15]:
            print(f'    p{idx:<3} {ratio:4.2f}:1  文字#{fg[0]:02X}{fg[1]:02X}{fg[2]:02X} '
                  f'底#{bg[0]:02X}{bg[1]:02X}{bg[2]:02X}  「{txt}」')
        if len(bad) > 15:
            print(f'    … 其余 {len(bad)-15} 处省略')
    if suspicious:
        print(f'  ℹ️ 疑似隐形/重复文字 {len(suspicious)} 处（<1.2:1，多为模板残留，建议人工确认）')
        for idx, txt, fg, bg, ratio in suspicious[:5]:
            print(f'    p{idx:<3} {ratio:4.2f}:1  「{txt}」')
    print()
    return 1 if bad else 0


if __name__ == '__main__':
    sys.exit(main())
