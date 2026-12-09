# -*- coding: utf-8 -*-
"""ppt_retitle.py —— 按映射表批量替换 PPT 标题（保留原格式）

用法：
    python ppt_retitle.py 输入.pptx --map 标题.json -o 输出.pptx
    python ppt_retitle.py 输入.pptx --map 标题.json --dry-run

标题.json 格式（键是页码，从 1 开始）：
    {
      "4": "冷负荷小时峰值 3 273.5 kW，出现在 7—8 月午后",
      "5": "全年无空间供热，冷负荷占 3 590.1 MWh 主体"
    }

规则：
    - 只改该页"字号最大"的那个文本框，其余不动
    - 保留第一个 run 的字体、字号、颜色、加粗；多余 run 清空文字
    - 找不到对应文本框时跳过并报告
    - 永远写新文件
"""
from __future__ import annotations

import io, json, sys
from pathlib import Path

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


def set_text_keep_format(sh, new_text):
    """替换文字但保留第一个 run 的格式"""
    tf = sh.text_frame
    paras = tf.paragraphs
    if not paras:
        return False
    p0 = paras[0]
    runs = [r for r in p0.runs if r.text.strip()] or list(p0.runs)
    if not runs:
        return False
    runs[0].text = new_text
    for r in runs[1:]:
        r.text = ''
    # 清空后续段落，避免旧内容残留
    for p in paras[1:]:
        for r in p.runs:
            r.text = ''
    return True


def main():
    _fix_stdout()
    argv = [a for a in sys.argv[1:] if not a.startswith('--')]
    map_path = None
    out = None
    if '--map' in sys.argv:
        i = sys.argv.index('--map')
        map_path = sys.argv[i + 1]
        argv = [a for a in argv if a != map_path]
    if '-o' in sys.argv:
        i = sys.argv.index('-o')
        out = Path(sys.argv[i + 1])
        argv = [a for a in argv if a != str(out)]
    dry = '--dry-run' in sys.argv

    if not argv or not map_path:
        print(__doc__)
        return 2

    src = Path(argv[0])
    mapping = json.loads(Path(map_path).read_text(encoding='utf-8'))
    prs = Presentation(src)

    changed = missed = 0
    for idx, slide in enumerate(prs.slides, 1):
        key = str(idx)
        if key not in mapping:
            continue
        new_title = mapping[key]
        cands = []
        for sh in walk(slide.shapes):
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            fs = max_font(sh)
            if fs <= 0:
                continue
            cands.append((fs, sh))
        if not cands:
            missed += 1
            print(f'  p{idx} 跳过：找不到带字号设置的文本框')
            continue
        cands.sort(key=lambda x: -x[0])
        sh = cands[0][1]
        old = sh.text_frame.text.replace('\n', ' ')[:30]
        if not dry:
            set_text_keep_format(sh, new_title)
        changed += 1
        print(f'  p{idx:<3} 「{old}」 → 「{new_title}」')

    print(f'\n  已改 {changed} 页' + (f'，跳过 {missed} 页' if missed else ''))
    if not dry:
        out = out or src.with_name(src.stem + '_改标题' + src.suffix)
        prs.save(out)
        print(f'  已保存: {out}')
    print()
    return 0


if __name__ == '__main__':
    sys.exit(main())
