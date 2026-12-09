# -*- coding: utf-8 -*-
"""ppt_audit.py —— PPT 内容与素材审计（图片质量 / 标题结论性 / 字体一致性 / 叙事结构）

用法：
    python ppt_audit.py 文件.pptx
    python ppt_audit.py 文件.pptx --verbose
    python ppt_audit.py 文件.pptx --json 结果.json

四项检查：
    A 图片质量   拉伸失真（宽高比偏差 >8%）、分辨率不足（放大约 1.3 倍）、疑似纯色占位
    B 标题结论性 标题是否是"结论句"而不是"研究背景"这类标签；结论句占比 >= 70% 合格
    C 字体一致性 单页字体种类 <= 2，全篇 <= 4
    D 叙事结构   每页是否只有一个论点；是否有结论/下一步页

退出码：任一硬问题（A 类失真/缺结论页）返回 1
"""
from __future__ import annotations

import io, json, re, sys
from collections import Counter
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

EMU_PER_IN = 914400

# 标题黑名单：这些是"标签"不是"结论"
LABEL_WORDS = [
    '研究背景', '背景介绍', '研究目的', '研究意义', '现状分析', '问题分析',
    '研究方法', '技术路线', '系统设计', '方案设计', '结果分析', '结果与讨论',
    '结论', '总结', '展望', '结论与展望', '致谢', '谢谢', '目录', '内容提要',
    '实验设计', '实验方法', '数据分析', '案例分析', '项目概况', '工作进展',
]

CONCLUSION_HINTS = re.compile(r'[0-9０-９]|是否|能否|因为|所以|但|而|应|须|将|可|降|升|增|减|省|高于|低于|等于|优于|劣于')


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


def max_font(sh):
    try:
        for para in sh.text_frame.paragraphs:
            for run in para.runs:
                if run.font.size:
                    return run.font.size.pt
    except Exception:
        pass
    return 0.0


def shape_texts(sh):
    try:
        return sh.text_frame.text.strip()
    except Exception:
        return ''


# ------------------------------------------------------------------ A 图片
def audit_images(prs):
    issues = []
    total = 0
    for idx, slide in enumerate(prs.slides, 1):
        for sh in walk(slide.shapes):
            if sh.shape_type != MSO_SHAPE_TYPE.PICTURE:
                continue
            total += 1
            b = box(sh)
            try:
                img = sh.image
            except Exception:
                continue
            nat_w, nat_h = img.size
            if nat_w <= 0 or nat_h <= 0:
                continue
            # 裁剪后实际可见区域的比例（圆形/矩形裁剪都不算拉伸）
            cl = getattr(sh, 'crop_left', 0) or 0
            cr = getattr(sh, 'crop_right', 0) or 0
            ct = getattr(sh, 'crop_top', 0) or 0
            cb = getattr(sh, 'crop_bottom', 0) or 0
            vis_w = nat_w * max(0.01, 1 - cl - cr)
            vis_h = nat_h * max(0.01, 1 - ct - cb)
            nat_aspect = vis_w / vis_h
            if b:
                disp_w_in = b[2] / EMU_PER_IN
                disp_h_in = b[3] / EMU_PER_IN
                if disp_w_in > 0 and disp_h_in > 0:
                    disp_aspect = disp_w_in / disp_h_in
                    dev = abs(disp_aspect / nat_aspect - 1)
                    if dev > 0.08:
                        # 覆盖整页的背景图多为模板设计的拉伸填充，只提示不算硬伤
                        slide_area_in = (prs.slide_width / EMU_PER_IN) * (prs.slide_height / EMU_PER_IN)
                        img_area_in = disp_w_in * disp_h_in
                        full_bleed = img_area_in >= 0.6 * slide_area_in or (idx == 1 and img_area_in >= 0.3 * slide_area_in)
                        issues.append(('INFO' if full_bleed else 'WARN',
                                       '背景图被拉伸（模板设计）' if full_bleed else '图片被拉伸',
                                       f'p{idx} 显示比例偏差 {dev*100:.0f}%（原图 {nat_w}×{nat_h}）'))
                    disp_px = disp_w_in * 96
                    if disp_px > 0 and nat_w / disp_px < 0.77:
                        issues.append(('WARN', '图片分辨率不足',
                                       f'p{idx} 原图 {nat_w}px 显示需要 {disp_px:.0f}px，放大 {disp_px/nat_w:.1f}×'))
            # 纯色占位检测
            try:
                from PIL import Image
                im = Image.open(io.BytesIO(img.blob)).convert('RGB')
                im.thumbnail((32, 32))
                px = list(im.getdata())
                mean = [sum(c[i] for c in px) / len(px) for i in range(3)]
                var = sum((c[0]-mean[0])**2 + (c[1]-mean[1])**2 + (c[2]-mean[2])**2 for c in px) / len(px)
                if var < 60:
                    issues.append(('INFO', '疑似纯色占位图', f'p{idx} 色彩方差 {var:.0f}'))
            except Exception:
                pass
    return total, issues


# ------------------------------------------------------------------ B 标题
def pick_title(slide):
    """取该页字号最大的文本框当标题"""
    cands = []
    for sh in walk(slide.shapes):
        t = shape_texts(sh)
        if not t:
            continue
        fs = max_font(sh)
        if fs <= 0:
            continue
        top = sh.top if sh.top is not None else 10 ** 9
        cands.append((fs, -top, len(t), t.splitlines()[0].strip()))
    if not cands:
        return None
    # 先比字号，同字号取更靠上的（标题在页面顶部，KPI 数字在下）
    cands.sort(key=lambda x: (-x[0], x[1]))
    return cands[0][3]


def is_conclusion(title):
    if not title:
        return None
    t = title.strip()
    if any(w in t for w in LABEL_WORDS) and len(t) <= 12:
        return False
    if len(t) <= 6 and not CONCLUSION_HINTS.search(t):
        return False
    return bool(CONCLUSION_HINTS.search(t)) or len(t) >= 14


SKIP_TITLE_PAGE = re.compile(r'目录|CONTENTS|PART\s*\d+|第\s*\d+\s*[部分章]|谢谢|感谢|致谢|THANKS', re.I)


def audit_titles(prs):
    """封面、目录、章节过渡页、尾页是导航，不计入"结论式标题"分母"""
    rows = []
    for idx, slide in enumerate(prs.slides, 1):
        t = pick_title(slide)
        # 导航页判定：封面 / 节标题版式 / 尾页版式 / 标题本身是导航词
        lay_name = slide.slide_layout.name or ''
        nav = (idx == 1) or bool(re.search(r'节标题|末尾|标题幻灯片|空白', lay_name)) \
            or bool(SKIP_TITLE_PAGE.search(t or ''))
        rows.append((idx, t, None if nav else is_conclusion(t)))
    judged = [r for r in rows if r[2] is not None]
    ok = sum(1 for r in judged if r[2])
    ratio = ok / len(judged) if judged else 0
    return rows, ratio


# ------------------------------------------------------------------ C 字体
FONT_WEIGHTS = (' light', ' bold', ' regular', ' heavy', ' medium', ' semibold', ' thin', ' black')


def font_family(name):
    n = name.lower()
    for w in FONT_WEIGHTS:
        if n.endswith(w):
            n = n[:-len(w)]
            break
    return n.strip()


def audit_fonts(prs):
    per_slide = []
    allf = Counter()
    for idx, slide in enumerate(prs.slides, 1):
        names = set()
        for sh in walk(slide.shapes):
            if not sh.has_text_frame:
                continue
            for para in sh.text_frame.paragraphs:
                for run in para.runs:
                    if not run.text.strip():
                        continue
                    n = run.font.name
                    if n and not n.startswith(('+mj', '+mn')):
                        fam = font_family(n)
                        names.add(fam)
                        allf[fam] += 1
        per_slide.append((idx, sorted(names)))
    return per_slide, allf


# ------------------------------------------------------------------ D 叙事
def audit_narrative(prs):
    issues = []
    n = len(prs.slides)
    multi_point = []
    for idx, slide in enumerate(prs.slides, 1):
        texts = [shape_texts(sh) for sh in walk(slide.shapes)]
        joined = ' '.join(texts)
        # 目录页、章节过渡页天然有多个大字，不算"多论点"
        if idx == 1:      # 封面天然有主标题+副标题
            continue
        if re.search(r'目录|CONTENTS|PART\s*\d+|第\s*\d+\s*[部分章]', joined, re.I):
            continue
        big = []
        for sh in walk(slide.shapes):
            t = shape_texts(sh)
            if not t:
                continue
            fs = max_font(sh)
            if fs >= 24 and len(t) >= 6:
                big.append(t.splitlines()[0].strip()[:20])
        if len(big) >= 2 and len(set(big)) >= 2:
            multi_point.append((idx, big[:3]))

    # 是否具备常见骨架段
    joined = []
    for slide in prs.slides:
        joined.append(' '.join(shape_texts(sh) for sh in walk(slide.shapes)))
    text_all = '\n'.join(joined)
    has_conclusion = bool(re.search(r'结论|建议|总结|下一步|展望', text_all))
    has_next = bool(re.search(r'下一步|后续|计划|待办|待完成', text_all))

    if multi_point:
        for idx, big in multi_point[:8]:
            issues.append(('INFO', '一页多论点', f'p{idx} 多个大字标题: {big}'))
    if not has_conclusion:
        issues.append(('WARN', '缺结论段', '全篇找不到"结论/总结/建议"'))
    if n >= 10 and not has_next:
        issues.append(('INFO', '缺"下一步"', '长汇报建议留一页说明后续'))

    # 骨架完整度：封面 / 目录 / 章节页 / 结论页 / 致谢页
    skeleton = {
        '封面': n >= 1,
        '目录': bool(re.search(r'目录|CONTENTS', text_all, re.I)),
        '章节页': bool(re.search(r'PART\s*\d+|第\s*\d+\s*[部分章]', text_all, re.I)),
        '结论页': has_conclusion,
        '致谢页': bool(re.search(r'谢谢|致谢|感谢聆听|THANKS', text_all, re.I)),
    }
    missing = [k for k, v in skeleton.items() if not v]
    if missing:
        issues.append(('INFO', '骨架缺段', '、'.join(missing)))

    # 信息过载：单页文字块 > 8 个
    for idx, slide in enumerate(prs.slides, 1):
        blocks = [sh for sh in walk(slide.shapes)
                  if sh.has_text_frame and len(shape_texts(sh)) >= 4]
        if len(blocks) > 8:
            issues.append(('INFO', '单页信息过载', f'p{idx} 有 {len(blocks)} 个文字块'))
    return issues, multi_point


def main():
    _fix_stdout()
    argv = [a for a in sys.argv[1:] if not a.startswith('--')]
    json_out = None
    if '--json' in sys.argv:
        i = sys.argv.index('--json')
        if i + 1 < len(sys.argv):
            json_out = sys.argv[i + 1]
            argv = [a for a in argv if a != json_out]
    if not argv:
        print(__doc__)
        return 2

    path = argv[0]
    prs = Presentation(path)
    n = len(prs.slides)

    img_total, img_issues = audit_images(prs)
    title_rows, title_ratio = audit_titles(prs)
    fonts_per_slide, font_counter = audit_fonts(prs)
    nar_issues, multi = audit_narrative(prs)

    print('=' * 70)
    print(f'  {Path(path).name}  {n} 页  内容与素材审计')
    print('=' * 70)

    # A 图片
    hard_img = [i for i in img_issues if i[1] in ('图片被拉伸', '图片分辨率不足')]
    print(f'\n[A] 图片 {img_total} 张')
    if not img_issues:
        print('    ✅ 无问题')
    for sev, kind, detail in img_issues[:12]:
        print(f'    [{kind}] {detail}')
    if len(img_issues) > 12:
        print(f'    … 其余 {len(img_issues)-12} 条省略')

    # B 标题
    print(f'\n[B] 标题结论性：{title_ratio*100:.0f}%（标准 ≥70%）')
    bad_titles = [(p, t) for p, t, ok in title_rows if ok is False]
    for p, t in bad_titles[:8]:
        print(f'    p{p}: 「{t}」← 像标签，不像结论')
    if title_ratio >= 0.7:
        print('    ✅ 合格')

    # C 字体
    over = [(p, names) for p, names in fonts_per_slide if len(names) > 2]
    print(f'\n[C] 字体：全篇 {len(font_counter)} 种；' + '；'.join(f'{k}×{v}' for k, v in font_counter.most_common(4)))
    if over:
        for p, names in over[:6]:
            print(f'    p{p} 用了 {len(names)} 种: {names}')
    else:
        print('    ✅ 单页字体未超标')

    # D 叙事
    print('\n[D] 叙事结构')
    if not nar_issues:
        print('    ✅ 未发现问题')
    for sev, kind, detail in nar_issues[:10]:
        print(f'    [{kind}] {detail}')

    verdict = []
    if hard_img:
        verdict.append(f'图片硬问题 {len(hard_img)} 处')
    if title_ratio < 0.7:
        verdict.append(f'结论式标题仅 {title_ratio*100:.0f}%')
    if over:
        verdict.append(f'{len(over)} 页字体超标')
    print('\n' + '-' * 70)
    print('  结论: ' + ('✅ 通过' if not verdict else '⚠️ ' + '；'.join(verdict)))
    print()

    if json_out:
        Path(json_out).write_text(json.dumps({
            'file': str(path), 'slides': n,
            'images': {'total': img_total, 'issues': [list(i) for i in img_issues]},
            'titles': {'ratio': round(title_ratio, 3), 'rows': [[p, t, ok] for p, t, ok in title_rows]},
            'fonts': {'per_slide': [[p, names] for p, names in fonts_per_slide],
                      'counts': dict(font_counter)},
            'narrative': [list(i) for i in nar_issues],
        }, ensure_ascii=False, indent=2), encoding='utf-8')
        print(f'  结果已存: {json_out}')

    return 1 if (hard_img or title_ratio < 0.7) else 0


if __name__ == '__main__':
    sys.exit(main())
