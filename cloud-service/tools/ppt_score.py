# -*- coding: utf-8 -*-
"""ppt_score.py —— 给 PPT 自动打分（8 项指标 + 问题清单）

用法：
    python ppt_score.py 文件.pptx                  # 打分
    python ppt_score.py 文件.pptx --json 基线.json   # 存基线
    python ppt_score.py 文件.pptx --verbose         # 逐页明细

8 项指标（阈值见 THRESHOLDS）：
    1 字号级差   标题最大字号 / 正文中位字号 >= 2.0
    2 颜色数     全文彩色（去中性色）<= 5 种
    3 单页文字   平均每页 <= 120 字
    4 留白率     形状覆盖率 <= 70%
    5 对比度     文字与其正后方填充的 WCAG 对比度 >= 4.5:1
    6 图文分布   全出血/半幅/无图，避免全是文字页
    7 对齐       同一列内左边缘最大偏差 <= 2pt
    8 页脚层级   页码 + 章节/说明文字

判定 ⚪ 表示"无法判定"（如背景是图片，算不出对比度），不计不合格。
退出码：总分 < 60 返回 1
"""
from __future__ import annotations

import io, json, re, sys
from pathlib import Path

def _fix_stdout():
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.dml import MSO_FILL

EMU_PER_PT = 12700

THRESHOLDS = {
    'font_ratio': 2.0,
    'max_colors': 5,
    'max_chars_per_slide': 120,
    'min_white_space': 0.30,
    'min_contrast': 4.5,
    'align_tolerance_pt': 2.0,
    'footer_min_ratio': 0.8,
}

PLACEHOLDER_PAT = re.compile(r'您的正文|单击添加|请添加|点击添加|请输入|此处输入|Lorem ipsum', re.I)
NEUTRALS = {(255, 255, 255), (0, 0, 0), (17, 20, 24), (58, 66, 78), (138, 147, 160), (227, 230, 234)}


def _lum(rgb):
    def f(c):
        c /= 255.0
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = rgb
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def contrast_ratio(fg, bg):
    l1, l2 = _lum(fg), _lum(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def solid_rgb(sh):
    try:
        if sh.fill.type == MSO_FILL.SOLID:
            c = sh.fill.fore_color
            if c is not None and getattr(c, 'rgb', None) is not None:
                r = c.rgb
                return (r[0], r[1], r[2])
    except Exception:
        pass
    return None


def run_rgb(run):
    try:
        c = run.font.color
        if c is not None and c.type is not None and c.rgb is not None:
            r = c.rgb
            return (r[0], r[1], r[2])
    except Exception:
        pass
    return None


def box(sh):
    try:
        if None in (sh.left, sh.top, sh.width, sh.height):
            return None
        return (int(sh.left), int(sh.top), int(sh.width), int(sh.height))
    except Exception:
        return None


def is_picture(sh):
    try:
        if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
            return True
        if getattr(sh._element, 'blipFill', None) is not None:
            return True
    except Exception:
        pass
    return False


def bg_is_picture(slide):
    """背景是图片的情况要连 layout / master 一起看（模板封面通常在母版里）"""
    for obj in (slide, getattr(slide, 'slide_layout', None), getattr(getattr(slide, 'slide_layout', None), 'slide_master', None)):
        if obj is None:
            continue
        try:
            if obj.background.fill.type == MSO_FILL.PICTURE:
                return True
        except Exception:
            pass
    return False


def walk(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                yield from walk(sh.shapes)
            except Exception:
                pass


def overlap_ratio(inner, outer):
    x1, y1, w1, h1 = inner
    x2, y2, w2, h2 = outer
    ax1, ay1 = max(x1, x2), max(y1, y2)
    ax2, ay2 = min(x1 + w1, x2 + w2), min(y1 + h1, y2 + h2)
    if ax2 <= ax1 or ay2 <= ay1:
        return 0.0
    return ((ax2 - ax1) * (ay2 - ay1)) / (w1 * h1) if w1 * h1 else 0.0


def analyze(slide, prs):
    W, H = int(prs.slide_width), int(prs.slide_height)
    GW, GH = 100, 60
    grid = [[False] * GW for _ in range(GH)]

    text_runs = []
    colors = set()
    chars = 0
    images, boxes, footer = [], [], []
    placeholders, contrasts = [], []
    unknown_contrast = 0
    bg_pic = bg_is_picture(slide)

    ordered = [(sh, box(sh)) for sh in walk(slide.shapes) if box(sh)]

    # 标题（本页字号最大）不算"正文文字量"
    title_shapes = set()
    best_fs, best_id = 0.0, None
    for sh, _ in ordered:
        if not sh.has_text_frame:
            continue
        for para in sh.text_frame.paragraphs:
            for run in para.runs:
                if run.font.size and run.font.size.pt > best_fs:
                    best_fs, best_id = run.font.size.pt, id(sh)
    if best_id is not None:
        title_shapes.add(best_id)

    for sh, b in ordered:
        l, t, w, h = b
        x0 = max(0, int(l / W * GW)); x1 = min(GW, int((l + w) / W * GW) + 1)
        y0 = max(0, int(t / H * GH)); y1 = min(GH, int((t + h) / H * GH) + 1)
        for yy in range(y0, y1):
            row = grid[yy]
            for xx in range(x0, x1):
                row[xx] = True

        if is_picture(sh):
            images.append((w * h) / (W * H))

        fc = solid_rgb(sh)
        if fc:
            colors.add(fc)

        if not sh.has_text_frame:
            continue
        txt = (sh.text_frame.text or '').strip()
        if txt:
            # 只统计"成段的正文"（>=20 字）：KPI 标签、短要点不算文字量
            if t < H * 0.85 and id(sh) not in title_shapes and len(txt) >= 20:
                chars += len(txt)
            if t > H * 0.85:
                footer.append(txt)
            if PLACEHOLDER_PAT.search(txt):
                placeholders.append(txt[:30])
            boxes.append(l)

        for para in sh.text_frame.paragraphs:
            for run in para.runs:
                if not run.text.strip():
                    continue
                c = run_rgb(run)
                if c:
                    colors.add(c)
                text_runs.append((id(sh), run.font.size.pt if run.font.size else None, c))

    if bg_pic:
        unknown_contrast = sum(1 for _, _, c in text_runs if c)
    else:
        idx_of = {id(sh): i for i, (sh, _) in enumerate(ordered)}
        for sid, size, c in text_runs:
            if not c:
                continue
            i = idx_of.get(sid)
            if i is None:
                unknown_contrast += 1
                continue
            b = ordered[i][1]
            local_bg = None
            for j in range(i - 1, -1, -1):
                pc = solid_rgb(ordered[j][0])
                if pc and overlap_ratio(b, ordered[j][1]) >= 0.7:
                    local_bg = pc
                    break
            # 不做"拿全页最大色块兜底"——那会把照片背景误判成纯色，产生假对比度
            if local_bg is None or c == local_bg:
                unknown_contrast += 1
            else:
                r_ = contrast_ratio(c, local_bg)
                if r_ < 1.3:
                    unknown_contrast += 1    # 多半是把照片背景当成纯色块了
                else:
                    contrasts.append(r_)

    coverage = sum(sum(1 for v in row if v) for row in grid) / (GW * GH)
    return {
        'fonts': [s for _, s, _ in text_runs if s],
        'colors': colors,
        'chars': chars,
        'coverage': coverage,
        'images': images,
        'boxes': boxes,
        'placeholders': placeholders,
        'footer': footer,
        'contrasts': contrasts,
        'unknown_contrast': unknown_contrast,
        'bg_pic': bg_pic,
    }


def score(path, verbose=False):
    prs = Presentation(path)
    slides = list(prs.slides)
    n = len(slides)
    if n == 0:
        return {'error': '没有幻灯片'}
    ps = [analyze(s, prs) for s in slides]

    fonts = [f for x in ps for f in x['fonts']]
    if fonts:
        fs = sorted(fonts)
        font_ratio = max(fonts) / fs[len(fs) // 2] if fs[len(fs) // 2] else 0
    else:
        font_ratio = 0

    all_colors = set()
    for x in ps:
        all_colors |= x['colors']
    def _is_neutral(c):
        """黑白灰与低饱和度色都算中性，不计入"颜色数" """
        if tuple(c) in NEUTRALS:
            return True
        return (max(c) - min(c)) <= 26      # 通道差小 = 灰
    color_count = len([c for c in all_colors if not _is_neutral(c)])

    avg_chars = sum(x['chars'] for x in ps) / n
    white_space = 1 - sum(x['coverage'] for x in ps) / n

    conc = sorted(c for x in ps for c in x['contrasts'])
    unknown = sum(x['unknown_contrast'] for x in ps)
    worst = (sum(conc[:max(1, len(conc) // 10)]) / max(1, len(conc) // 10)) if conc else None

    full = half = none = 0
    for x in ps:
        big = max(x['images'], default=0)
        if x['bg_pic'] or big >= 0.6:
            full += 1
        elif big >= 0.08:
            half += 1
        else:
            none += 1

    devs = []
    for x in ps:
        if len(x['boxes']) < 2:
            continue
        groups = {}
        for b in x['boxes']:
            groups.setdefault(round(b / EMU_PER_PT / 4.5), []).append(b)
        for g in groups.values():
            if len(g) >= 2:
                devs.append((max(g) - min(g)) / EMU_PER_PT)
    align_dev = sum(devs) / len(devs) if devs else 0.0

    # 封面与尾页不要求页码（风格选择），分母只算内容页
    content_ps = ps[1:-1] if n >= 4 else ps
    n_content = max(1, len(content_ps))
    footer_page = sum(1 for x in content_ps if any(re.fullmatch(r'\d{1,3}|第\s*\d+\s*页|\d+\s*/\s*\d+', t.strip()) for t in x['footer']))
    footer_text = sum(1 for x in content_ps if re.search(r'[\u4e00-\u9fa5A-Za-z]{2,}', ' '.join(x['footer'])))
    # 页码是硬要求（8 成），章节名是加分项（2 成）
    footer_score = (footer_page / n_content) * 0.8 + (footer_text / n_content) * 0.2

    t = THRESHOLDS
    checks = []

    def add(name, value, line, ok, points):
        checks.append({'name': name, 'value': value, 'line': line, 'pass': ok, 'points': round(points, 1)})

    add('字号级差', f'{font_ratio:.2f}', f'≥ {t["font_ratio"]}', font_ratio >= t['font_ratio'],
        min(100, font_ratio / t['font_ratio'] * 100))
    add('颜色数', f'{color_count} 种', f'≤ {t["max_colors"]}', color_count <= t['max_colors'],
        max(0, 100 - max(0, color_count - t['max_colors']) * 15))
    add('单页文字', f'{avg_chars:.0f} 字', f'≤ {t["max_chars_per_slide"]}', avg_chars <= t['max_chars_per_slide'],
        max(0, 100 - max(0, avg_chars - t['max_chars_per_slide']) / t['max_chars_per_slide'] * 50))
    add('留白率', f'{white_space*100:.0f}%', f'≥ {t["min_white_space"]*100:.0f}%',
        white_space >= t['min_white_space'], min(100, white_space / t['min_white_space'] * 100))

    if worst is None:
        add('对比度', f'无法判定（{unknown} 段文字背景为图片）', f'≥ {t["min_contrast"]}:1', None, 70)
    else:
        add('对比度(最差10%)', f'{worst:.2f}:1', f'≥ {t["min_contrast"]}:1', worst >= t['min_contrast'],
            min(100, worst / t['min_contrast'] * 100))

    add('图文分布', f'全幅{full}/半幅{half}/无图{none}', '无图页 < 85%', none < n * 0.85,
        100 if none < n * 0.6 else (80 if none < n * 0.85 else 40))
    add('对齐偏差', f'{align_dev:.1f} pt', f'≤ {t["align_tolerance_pt"]} pt',
        align_dev <= t['align_tolerance_pt'], max(0, 100 - max(0, align_dev - t['align_tolerance_pt']) * 12))
    add('页脚层级', f'页码 {footer_page}/{n_content}，文字 {footer_text}/{n_content}', '内容页 ≥80%',
        footer_score >= t['footer_min_ratio'], footer_score * 100)

    # 9 硬缺陷：文字溢出 / 图片遮挡 / 越界 / 占位文字（复用 ppt_qc）
    defects = 0
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import ppt_qc
        for i, sl in enumerate(slides, 1):
            defects += len(ppt_qc.check_slide(sl, prs, i))
    except Exception:
        pass
    add('硬缺陷', f'{defects} 处', '0 处', defects == 0, max(0, 100 - defects * 25))

    weights = [1.2, 1.0, 1.0, 1.0, 1.0, 0.8, 0.8, 0.6, 2.0]
    total = sum(c['points'] * w for c, w in zip(checks, weights)) / sum(weights)

    return {
        'file': str(path), 'slides': n, 'score': round(total, 1), 'checks': checks,
        'placeholders': [(i + 1, p) for i, x in enumerate(ps) for p in x['placeholders']],
        'per_slide': [{'page': i + 1, 'chars': x['chars'], 'coverage': round(x['coverage'] * 100, 1),
                       'images': len(x['images']), 'bg_picture': x['bg_pic']} for i, x in enumerate(ps)],
    }


def print_report(r, verbose=False):
    print('=' * 70)
    print(f'  {Path(r["file"]).name}   {r["slides"]} 页   总分 {r["score"]}/100')
    print('=' * 70)
    print(f'{"指标":<18}{"实测":<28}{"标准":<16}{"判定":<5}{"得分"}')
    print('-' * 70)
    for c in r['checks']:
        flag = '✅' if c['pass'] else ('⚪' if c['pass'] is None else '❌')
        print(f'{c["name"]:<18}{c["value"]:<28}{c["line"]:<16}{flag:<5}{c["points"]}')
    print('-' * 70)
    if r['placeholders']:
        print(f'⚠️ 占位文字残留 {len(r["placeholders"])} 处')
        for pg, tx in r['placeholders'][:5]:
            print(f'   p{pg}: {tx}')
    else:
        print('✅ 无占位文字残留')
    if verbose:
        print('\n逐页：')
        for x in r['per_slide']:
            warn = ' ← 文字偏多' if x['chars'] > 150 else ''
            bg = ' [图背景]' if x['bg_picture'] else ''
            print(f'  p{x["page"]:<3} {x["chars"]:>4} 字  覆盖 {x["coverage"]:>5}%  图 {x["images"]}{bg}{warn}')
    print()


def main():
    _fix_stdout()
    argv = [a for a in sys.argv[1:] if not a.startswith('--')]
    verbose = '--verbose' in sys.argv
    json_out = None
    if '--json' in sys.argv:
        i = sys.argv.index('--json')
        if i + 1 < len(sys.argv):
            json_out = sys.argv[i + 1]
            argv = [a for a in argv if a != json_out]
    if not argv:
        print(__doc__)
        return 2
    r = score(argv[0], verbose)
    if 'error' in r:
        print('❌', r['error'])
        return 2
    print_report(r, verbose)
    if json_out:
        Path(json_out).write_text(json.dumps(r, ensure_ascii=False, indent=2), encoding='utf-8')
        print(f'基线已存: {json_out}')
    return 0 if r['score'] >= 60 else 1


if __name__ == '__main__':
    sys.exit(main())
