# -*- coding: utf-8 -*-
"""ppt_plan：按需求从模板索引里选模板 + 排页序，产出 deck.json 骨架

用法：
    python ppt_plan.py --pages 15 --need 章节页,目录页,谢谢页 --out plan.json
    python ppt_plan.py --pages 12 --need 目录页 --json   # 只看推荐
"""
import os, sys, json, argparse
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'checks'))
from _env import utf8_stdout

INDEX = r'docs\template_index.json'


def load():
    if not os.path.exists(INDEX):
        raise SystemExit('没有 template_index.json，先跑 tools/template_index.py')
    return json.load(open(INDEX, encoding='utf-8'))


def score(t, need, pages):
    kinds = t['kinds']
    s = 0
    for k in need:
        if kinds.get(k, 0) > 0:
            s += 2
        else:
            s -= 3          # 缺必需版式，重罚
    # 页数够用加分，差太多扣分
    if t['slides'] >= pages:
        s += 1
    else:
        s -= (pages - t['slides']) * 0.5
    # 有图位的页多 → 更适合带图表的内容
    rich = sum(1 for sl in t['layout'] if sl['pics'] > 0)
    s += min(rich, 5) * 0.2
    return s


def build_plan(t, pages, title):
    """按版式类型排出页序：封面 → 目录 → [章节 → 内容…] → 谢谢"""
    lay = t['layout']
    by_kind = {}
    for sl in lay:
        by_kind.setdefault(sl['kind'], []).append(sl)

    seq = []
    if by_kind.get('封面页'):
        seq.append(by_kind['封面页'][0])
    if by_kind.get('目录页'):
        seq.append(by_kind['目录页'][0])

    content_pool = by_kind.get('内容页', [])
    section_pool = by_kind.get('章节页', [])
    ci = si = 0
    while len(seq) < pages - 1 and (ci < len(content_pool)):
        # 每 3 页内容插一个章节页
        if section_pool and si < len(section_pool) and len(seq) > 2 and (len(seq) - 2) % 3 == 0:
            seq.append(section_pool[si]); si += 1
            continue
        seq.append(content_pool[ci]); ci += 1

    for k in ('谢谢页', '尾页'):
        if by_kind.get(k):
            seq.append(by_kind[k][0])
            break

    return seq[:pages]


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser()
    ap.add_argument('--pages', type=int, default=12)
    ap.add_argument('--need', default='目录页,谢谢页')
    ap.add_argument('--title', default='（待填标题）')
    ap.add_argument('--template', default=None, help='指定模板文件名，不指定则自动推荐')
    ap.add_argument('--out', default=None)
    ap.add_argument('--json', action='store_true', help='只打印推荐结果')
    a = ap.parse_args()

    data = load()
    need = [x.strip() for x in a.need.split(',') if x.strip()]

    ranked = sorted(data['templates'], key=lambda t: -score(t, need, a.pages))
    if a.template:
        ranked = [t for t in ranked if t['file'] == a.template] or ranked

    print(f'需求：{a.pages} 页，需要 {need}\n')
    print('推荐排序：')
    for i, t in enumerate(ranked[:4], 1):
        print(f"  {i}. {t['file']:<40} {t['slides']:>2}页  {t['size_in'][0]}×{t['size_in'][1]}in  "
              f"版式={','.join(f'{k}×{v}' for k, v in t['kinds'].items())}")

    best = ranked[0]
    seq = build_plan(best, a.pages, a.title)
    if a.json:
        return 0

    print(f"\n选用：{best['file']}")
    print('页序规划：')
    for i, sl in enumerate(seq, 1):
        print(f"  {i:>2}. 用模板第 {sl['page']:>2} 页（{sl['kind']}，图{sl['pics']}张，首行「{(sl['texts'][0]['text'][:16] if sl['texts'] else '无')}」）")

    deck = {
        'template': os.path.join(data['source'], best['file']),
        'output': r'examples\_新建\成品.pptx',
        'slides': [],
    }
    for i, sl in enumerate(seq):
        role = {'封面页': 'cover', '目录页': 'toc', '章节页': 'section',
                '谢谢页': 'thanks', '尾页': 'thanks'}.get(sl['kind'], 'content')
        deck['slides'].append({'use': sl['page'], 'role': role,
                               'title': a.title if role == 'cover' else '',
                               'bullets': []})

    out = a.out or os.path.join(os.path.dirname(INDEX), 'tools', 'plan.json')
    json.dump(deck, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'\ndeck 骨架：{out}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
