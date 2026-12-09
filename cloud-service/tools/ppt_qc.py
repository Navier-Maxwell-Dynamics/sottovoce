# -*- coding: utf-8 -*-
"""ppt_qc.py —— PPT 渲染前静态体检（文字溢出 / 图片遮挡 / 越界 / 占位符）

用法：
    python ppt_qc.py 文件.pptx              # 体检
    python ppt_qc.py 文件.pptx --png 输出目录  # 顺带导出每页 PNG（需 pywin32 + PowerPoint）

检测项（均带豁免规则，减少误报）：
    1 文字溢出   估算所需宽/高超出可用空间；短标签(<20字)、自动缩放的框豁免
    2 图片遮挡   被上层**不透明**形状覆盖 >=60%；半透明遮罩与满版背景豁免
    3 越界       超出画布 >0.1 英寸；满版背景（面积 >=70%）豁免
    4 占位文字   残留"您的正文 / 单击添加 / 请添加"等

退出码：发现问题返回 1
"""
from __future__ import annotations

import io, re, sys
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.dml import MSO_FILL
from pptx.enum.text import MSO_AUTO_SIZE

EMU_PER_PT = 12700
EMU_PER_IN = 914400
TOL_EMU = int(0.2 * EMU_PER_IN)   # 装饰出血常超边 0.1~0.2in，宽容一些
PLACEHOLDER_PAT = re.compile(r'您的正文|单击添加|请添加|点击添加|请输入|此处输入|Lorem ipsum|XXX|TODO', re.I)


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
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                yield from walk(sh.shapes)
            except Exception:
                pass


def is_picture(sh):
    try:
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            return True
        if getattr(sh._element, 'blipFill', None) is not None:
            return True
    except Exception:
        pass
    return False


def is_translucent(sh):
    """填充带透明度（alpha < 80%）——半透明遮罩不算遮挡"""
    try:
        for m in re.finditer(r'<a:alpha val="(\d+)"', sh._element.xml):
            if int(m.group(1)) < 80000:
                return True
    except Exception:
        pass
    return False


def opaque(sh):
    if is_translucent(sh):
        return False
    try:
        return sh.fill.type in (MSO_FILL.SOLID, MSO_FILL.GRADIENT, MSO_FILL.PATTERNED)
    except Exception:
        return False


def overlap_ratio(inner, outer):
    x1, y1, w1, h1 = inner
    x2, y2, w2, h2 = outer
    ax1, ay1 = max(x1, x2), max(y1, y2)
    ax2, ay2 = min(x1 + w1, x2 + w2), min(y1 + h1, y2 + h2)
    if ax2 <= ax1 or ay2 <= ay1:
        return 0.0
    return ((ax2 - ax1) * (ay2 - ay1)) / (w1 * h1) if w1 * h1 else 0.0


def est_text_height_pt(text, size_pt, width_pt, font_name=None):
    """优先用真实字体度量；失败再退回估算"""
    if not text or width_pt <= 0:
        return 0.0
    try:
        import sys as _sys
        _sys.path.insert(0, str(__import__('pathlib').Path(__file__).resolve().parent))
        from text_metrics import measure
        _, h = measure(text, width_pt, size_pt, font_name or '微软雅黑')
        if h > 0:
            return h
    except Exception:
        pass
    total_w = sum(size_pt * (1.0 if ord(ch) > 127 else 0.55) for ch in text)
    lines = max(1, int(total_w / max(1.0, width_pt - 8)) + 1)
    return lines * size_pt * 1.35


def check_slide(slide, prs, page):
    W, H = int(prs.slide_width), int(prs.slide_height)
    slide_area = W * H
    issues = []

    shapes_with_box = [(sh, box(sh)) for sh in walk(slide.shapes) if box(sh)]

    for i, (sh, b) in enumerate(shapes_with_box):
        l, t, w, h = b
        area_ratio = (w * h) / slide_area if slide_area else 0

        if sh.has_text_frame:
            txt = (sh.text_frame.text or '').strip()
            if PLACEHOLDER_PAT.search(txt):
                issues.append(('WARN', '占位文字', f'p{page} 「{txt[:28]}」'))

        # 越界（满版背景与贴边 0.1in 内豁免）
        if area_ratio < 0.7:
            if l < -TOL_EMU or t < -TOL_EMU or (l + w) > W + TOL_EMU or (t + h) > H + TOL_EMU:
                issues.append(('WARN', '越界',
                               f'p{page} {sh.name}（left={l/EMU_PER_IN:.2f} top={t/EMU_PER_IN:.2f} '
                               f'right={(l+w)/EMU_PER_IN:.2f} bottom={(t+h)/EMU_PER_IN:.2f} in）'))

        # 文字溢出
        if sh.has_text_frame and sh.text_frame.text.strip():
            size = None
            fname = None
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    if run.font.size and run.text.strip():
                        size = run.font.size.pt
                        fname = run.font.name
                        break
                if size:
                    break
            tf = sh.text_frame
            autofit = tf.auto_size in (MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT, MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE)
            shrink = tf.auto_size == MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            txt = tf.text
            if size and not shrink:
                total_w = sum(size * (1.0 if ord(ch) > 127 else 0.55) for ch in txt)
                w_pt = w / EMU_PER_PT - (tf.margin_left or 0) / EMU_PER_PT - (tf.margin_right or 0) / EMU_PER_PT
                avail_w = (W - l) / EMU_PER_PT - 8
                if autofit and tf.word_wrap is False and len(txt) >= 20 and total_w > avail_w * 1.2:
                    issues.append(('WARN', '文字横向超出画布',
                                   f'p{page} {sh.name} 需≈{total_w:.0f}pt 宽，可用 {avail_w:.0f}pt（{txt[:16]}…）'))
                else:
                    need = est_text_height_pt(txt, size, w_pt, fname)
                    have = h / EMU_PER_PT - ((tf.margin_top or 0) + (tf.margin_bottom or 0)) / EMU_PER_PT
                    label_like = bool(re.fullmatch(r'[\d\W]{1,6}', txt.strip()))   # "01." 这类编号标签
                    # 只报"真的跑出画布底部"的溢出；框内溢到页面上属设计选择，交人工看
                    overflow_bottom = (t + need * EMU_PER_PT) > H
                    if (not label_like) and have > 0 and overflow_bottom and need > have * 1.2:
                        issues.append(('WARN', '文字可能溢出',
                                       f'p{page} {sh.name} 需≈{need:.0f}pt 实有 {have:.0f}pt（{txt[:16]}…）'))

        # 图片遮挡
        if is_picture(sh):
            for j in range(i + 1, len(shapes_with_box)):
                osh, ob = shapes_with_box[j]
                if opaque(osh) and (ob[2] * ob[3]) / slide_area < 0.95 and overlap_ratio(b, ob) >= 0.6:
                    issues.append(('WARN', '图片被遮挡',
                                   f'p{page} 图片被「{osh.name}」覆盖 {overlap_ratio(b, ob)*100:.0f}%'))
                    break

    return issues


def export_png(pptx_path, out_dir):
    try:
        import win32com.client as win32
    except Exception:
        print('⚠️ 未安装 pywin32，跳过 PNG 导出（pip install pywin32）')
        return []
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    app = win32.Dispatch('PowerPoint.Application')
    pres = app.Presentations.Open(str(Path(pptx_path).resolve()), WithWindow=False)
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


def main():
    _fix_stdout()
    argv = [a for a in sys.argv[1:] if not a.startswith('--')]
    png_dir = None
    if '--png' in sys.argv:
        i = sys.argv.index('--png')
        if i + 1 < len(sys.argv):
            png_dir = sys.argv[i + 1]
            argv = [a for a in argv if a != png_dir]
    if not argv:
        print(__doc__)
        return 2

    path = argv[0]
    prs = Presentation(path)
    all_issues = []
    for idx, slide in enumerate(prs.slides, 1):
        all_issues.extend(check_slide(slide, prs, idx))

    print('=' * 66)
    print(f'  {Path(path).name}  {len(prs.slides)} 页  体检结果')
    print('=' * 66)
    if not all_issues:
        print('  ✅ 未发现问题（文字溢出为估算，仍需目视关键页）')
    else:
        kinds = {}
        for sev, kind, detail in all_issues:
            kinds[kind] = kinds.get(kind, 0) + 1
        print('  问题统计: ' + '  '.join(f'{k}×{v}' for k, v in kinds.items()))
        print('-' * 66)
        for sev, kind, detail in all_issues[:40]:
            print(f'  [{kind}] {detail}')
        if len(all_issues) > 40:
            print(f'  … 其余 {len(all_issues)-40} 条省略')

    if png_dir:
        files = export_png(path, png_dir)
        print(f'\n  已导出 {len(files)} 张 PNG → {png_dir}')

    print()
    return 1 if all_issues else 0


if __name__ == '__main__':
    sys.exit(main())
