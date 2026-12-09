# -*- coding: utf-8 -*-
"""ppt_titles.py —— 生成「标题改写工作表」

对每一页列出：现在的标题、判定（结论/标签）、该页正文摘要，
方便逐条改写成结论句（句式见 skills/ppt-title-patterns.md）。

用法：
    python ppt_titles.py 文件.pptx
    python ppt_titles.py 文件.pptx --md 工作表.md
"""
from __future__ import annotations

import io, re, sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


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


def max_font(sh):
    try:
        for para in sh.text_frame.paragraphs:
            for run in para.runs:
                if run.font.size:
                    return run.font.size.pt
    except Exception:
        pass
    return 0.0


def texts(sh):
    try:
        return sh.text_frame.text.strip()
    except Exception:
        return ''


SKIP_TITLE = re.compile(r'目录|CONTENTS|PART\s*\d+|第\s*\d+\s*[部分章]|谢谢|感谢|致谢|THANKS', re.I)
LABEL_WORDS = [
    '研究背景', '背景介绍', '研究目的', '研究意义', '现状分析', '问题分析',
    '研究方法', '技术路线', '系统设计', '方案设计', '结果分析', '结果与讨论',
    '结论', '总结', '展望', '结论与展望', '实验设计', '实验方法', '数据分析',
    '案例分析', '项目概况', '工作进展', '设计输入', '运行模拟', '综合评估',
]
HINT = re.compile(r'[0-9０-９]|是否|能否|因为|所以|但|而|应|须|将|可|降|升|增|减|省|高于|低于|等于|优于|劣于')


def classify(t):
    if not t:
        return '无标题'
    if any(w in t for w in LABEL_WORDS) and len(t) <= 14:
        return '标签'
    if len(t) <= 6 and not HINT.search(t):
        return '标签'
    if HINT.search(t) or len(t) >= 14:
        return '结论'
    return '标签'


def main():
    _fix_stdout()
    argv = [a for a in sys.argv[1:] if not a.startswith('--')]
    md_out = None
    if '--md' in sys.argv:
        i = sys.argv.index('--md')
        if i + 1 < len(sys.argv):
            md_out = sys.argv[i + 1]
            argv = [a for a in argv if a != md_out]
    if not argv:
        print(__doc__)
        return 2

    path = argv[0]
    prs = Presentation(path)
    rows = []
    for idx, slide in enumerate(prs.slides, 1):
        cands = []
        body = []
        for sh in walk(slide.shapes):
            t = texts(sh)
            if not t:
                continue
            fs = max_font(sh)
            cands.append((fs, t.splitlines()[0].strip()))
            if fs < 24 and len(t) >= 6:
                body.append(t.replace('\n', ' ')[:40])
        cands.sort(key=lambda x: -x[0])
        title = cands[0][1] if cands else ''
        kind = classify(title)
        if SKIP_TITLE.search(' '.join(texts(sh) for sh in walk(slide.shapes))):
            kind = '免改'
        elif idx == 1:
            kind = '免改'      # 封面是项目名，不算标签
        rows.append((idx, title, kind, ' / '.join(body[:2])))

    ok = sum(1 for _, _, k, _ in rows if k == '结论')
    judged = sum(1 for _, _, k, _ in rows if k in ('结论', '标签'))
    ratio = ok / judged if judged else 0

    print('=' * 76)
    print(f'  {Path(path).name}  标题改写工作表')
    print(f'  结论式 {ok}/{judged} = {ratio*100:.0f}%（标准 ≥70%）')
    print('=' * 76)
    print(f'{"页":<5}{"判定":<6}{"现标题":<30}正文摘要')
    print('-' * 76)
    for pg, t, k, b in rows:
        mark = {'结论': '✅', '标签': '❌', '免改': '·', '无标题': '?'}[k]
        print(f'p{pg:<4}{mark}{k:<4}{t[:26]:<30}{b[:28]}')

    to_fix = [(pg, t, b) for pg, t, k, b in rows if k == '标签']
    if to_fix:
        print(f'\n需改写 {len(to_fix)} 页。句式参考：数字型 / 对比型 / 判断型 / 因果型')
        print('  示例：把「冷热电负荷特征」改成「冷负荷 3 273.5 kW 峰值，全年无供热需求」')

    if md_out:
        lines = [f'# {Path(path).stem} 标题改写工作表', '',
                 f'结论式 {ok}/{judged} = {ratio*100:.0f}%（标准 ≥70%）', '',
                 '| 页 | 判定 | 现标题 | 正文摘要 | 改写后 |', '|---|---|---|---|---|']
        for pg, t, k, b in rows:
            lines.append(f'| {pg} | {k} | {t} | {b} |  |')
        Path(md_out).write_text('\n'.join(lines), encoding='utf-8')
        print(f'\n工作表已存: {md_out}')

    print()
    return 0


if __name__ == '__main__':
    sys.exit(main())
