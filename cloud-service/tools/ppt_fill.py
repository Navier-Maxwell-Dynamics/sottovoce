# -*- coding: utf-8 -*-
"""ppt_fill：按 deck.json 把内容填进模板，产出可编辑 PPT

槽位来源优先级：deck.slides[i].slots > template_slots.json（按模板文件名+页码）> 启发式

deck.json：
{
  "template": "D:\\...\\your-template.pptx",
  "output":   "D:\\...\\成品.pptx",
  "slides": [
    {"use": 1, "role": "cover", "title": "主标题", "subtitle": "副标题", "meta": "2026 年 11 月"},
    {"use": 2, "role": "toc", "items": [
        {"part": "PART 01", "title": "选题背景", "body": "一句话说明"}, ...]},
    {"use": 3, "role": "section", "part": "PART 01", "title": "章节标题", "body": "副句"},
    {"use": 4, "role": "content", "title": "小标题",
     "items": [{"label": "01", "heading": "要点一", "body": "说明一"}, ...],
     "note": {"heading": "说明卡标题", "body": "说明卡正文"},
     "caption": "图注", "pics": ["a.png"]}
  ]
}

用法：python ppt_fill.py deck.json [--dry-run] [--no-scrub]
"""
import os, sys, json, argparse
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'checks'))
from _env import utf8_stdout, PLACEHOLDERS

from pptx import Presentation
from PIL import Image
from shapes_flat import leaves

EMU_IN = 914400
SLOTS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'template_slots.json')

# 标量槽位 ← spec 中的同名字段
SCALAR = ('title', 'subtitle', 'meta', 'part', 'body', 'lead', 'caption',
          'note_heading', 'note_body', 'heading', 'en')
# 列表槽位 ← spec.items 的同名字段
LIST = {'item_label': 'label', 'item_heading': 'heading', 'item_body': 'body',
        'item_title': 'title', 'item_part': 'part'}


# ---------- 基础操作 ----------
def set_text(shape, text):
    if not shape.has_text_frame or text is None:
        return False
    tf = shape.text_frame
    paras = tf.paragraphs
    if not paras:
        return False
    p = paras[0]
    if p.runs:
        p.runs[0].text = text
        for r in p.runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.text = text
    for extra in list(paras)[1:]:
        el = extra._p
        if el.getparent() is not None:
            el.getparent().remove(el)
    return True


def rep_pic(slide, shape, img, box=None):
    iw, ih = Image.open(img).size
    if box:
        L, T, bw, bh = [int(v * EMU_IN) for v in box]
    else:
        L, T, bw, bh = shape.left, shape.top, shape.width, shape.height
    s = min(bw / iw, bh / ih)
    w, h = int(iw * s), int(ih * s)
    old = shape._element
    new = slide.shapes.add_picture(img, int(L + (bw - w) / 2), int(T + (bh - h) / 2), w, h)
    old.getparent().replace(old, new._element)


def del_shapes(slide, idxs):
    """按索引删除（从大到小，避免位移）"""
    shapes = list(slide.shapes)
    n = 0
    for i in sorted(set(idxs), reverse=True):
        if 0 <= i < len(shapes):
            el = shapes[i]._element
            el.getparent().remove(el)
            n += 1
    return n


def keep_only(prs, keep):
    """只保留指定页（1 基），其余从 sldIdLst 摘除并释放关系"""
    sld_lst = prs.slides._sldIdLst
    items = list(sld_lst)
    removed = 0
    for i, sld in enumerate(items, 1):
        if i in keep:
            continue
        rId = sld.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
        try:
            prs.part.drop_rel(rId)
        except Exception:
            pass
        sld_lst.remove(sld)
        removed += 1
    return removed


def scrub_placeholders(prs):
    n = 0
    for sl in prs.slides:
        for sh in sl.shapes:
            if sh.has_text_frame and any(p in sh.text_frame.text for p in PLACEHOLDERS):
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        r.text = ''
                n += 1
    return n


# ---------- 槽位 ----------
def load_slots(template_path):
    try:
        data = json.load(open(SLOTS_FILE, encoding='utf-8-sig'))
    except Exception:
        return {}
    key = os.path.basename(template_path)
    return {int(k): v for k, v in data.get(key, {}).items() if not k.startswith('_')}


def heuristic(slide, role):
    ts = []
    for i, sh in enumerate(slide.shapes):
        if sh.has_text_frame and sh.text_frame.text.strip():
            sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
            ts.append({'idx': i, 'pt': max(sizes) if sizes else 0, 'top': sh.top or 0, 'left': sh.left or 0})
    if not ts:
        return {}
    big = max(ts, key=lambda x: x['pt'])['idx']
    rest = [x['idx'] for x in sorted(ts, key=lambda x: (x['top'], x['left'])) if x['idx'] != big]
    return {'title': big, 'item_heading': rest}


# ---------- 主流程 ----------
def fill(deck, dry=False, scrub=True):
    tpl, out = deck['template'], deck['output']
    if not os.path.exists(tpl):
        raise SystemExit(f'模板不存在：{tpl}')
    prs = Presentation(tpl)
    slides = list(prs.slides)
    table = load_slots(tpl)
    log = []

    for spec in deck['slides']:
        use = int(spec.get('use', 1))
        if not 1 <= use <= len(slides):
            log.append(f'✗ use={use} 超出模板页数 {len(slides)}')
            continue
        s = slides[use - 1]
        role = spec.get('role', 'content')
        slots = spec.get('slots') or table.get(use)
        if not slots:
            log.append(f'· P{use} 无槽位表，跳过（可用 annotate.py 标注后写入 template_slots.json）')
            continue
        shapes = [it['shape'] for it in leaves(s)]
        items = spec.get('items') or []

        def put(idx, text, tag):
            if text is None or idx is None:
                return
            if isinstance(idx, list):
                idx = idx[0] if idx else None
            if idx is None or idx >= len(shapes):
                log.append(f'✗ P{use} {tag} 索引越界')
                return
            ok = set_text(shapes[idx], text)
            log.append(f"{'✓' if ok else '✗'} P{use} {tag} ← {str(text)[:22]}")

        # 标量
        for key in SCALAR:
            val = spec.get(key)
            if key.startswith('note_'):
                val = (spec.get('note') or {}).get(key.split('_', 1)[1])
            if val is not None and key in slots:
                put(slots[key], val, key)

        # 列表
        for slot_key, item_key in LIST.items():
            idxs = slots.get(slot_key)
            if not idxs:
                continue
            for i, it in enumerate(items):
                if i >= len(idxs):
                    break
                v = it.get(item_key) if isinstance(it, dict) else str(it)
                if v is not None:
                    put(idxs[i], v, f'{slot_key}[{i}]')

        # 图片
        img_slots = slots.get('pics')
        pics = spec.get('pics') or ([spec['image']] if spec.get('image') else [])
        pic_boxes = spec.get('pic_boxes') or []
        if pics:
            if img_slots:
                for i, img in enumerate(pics):
                    if i < len(img_slots) and os.path.exists(img):
                        idx = img_slots[i]
                        cur = list(s.shapes)
                        if idx < len(cur):
                            box = pic_boxes[i] if i < len(pic_boxes) else spec.get('image_box')
                            rep_pic(s, cur[idx], img, box)
                            log.append(f'✓ P{use} pics[{i}] ← {os.path.basename(img)}')
            else:
                existing = [sh for sh in s.shapes if sh.shape_type == 13]
                for i, img in enumerate(pics):
                    if not os.path.exists(img):
                        continue
                    if i < len(existing):
                        rep_pic(s, existing[i], img)
                    else:
                        box = (spec.get('image_box') or [1.6, 5.1, 10, 6])
                        L, T, w, h = [int(v * EMU_IN) for v in box]
                        s.shapes.add_picture(img, L, T, w, h)
                    log.append(f'✓ P{use} 图片 ← {os.path.basename(img)}')

        # 删除形状
        if slots.get('remove'):
            n = del_shapes(s, slots['remove'])
            log.append(f'✓ P{use} 删除形状 {n} 个')

    if dry:
        return log, prs

    used = {int(s.get('use', 1)) for s in deck['slides']}
    dropped = keep_only(prs, used)
    if dropped:
        log.append(f'✓ 裁剪未使用的模板页 {dropped} 页')

    cleaned = scrub_placeholders(prs)
    if cleaned:
        log.append(f'✓ 清理占位文本框 {cleaned} 个')
    prs.save(out)

    if scrub:
        try:
            import fix_pptx
            fix_pptx.fix(out, keep_backup=False)
            log.append('✓ 已清属性、缩略图并复验包结构')
        except Exception as e:
            log.append(f'· 收尾清理跳过：{e}')
    return log, out


def main():
    utf8_stdout()
    ap = argparse.ArgumentParser()
    ap.add_argument('deck')
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--no-scrub', action='store_true')
    a = ap.parse_args()
    deck = json.load(open(a.deck, encoding='utf-8-sig'))
    log, res = fill(deck, dry=a.dry_run, scrub=not a.no_scrub)
    for line in log:
        print(line)
    bad = [l for l in log if l.startswith('✗')]
    print(f'\n共 {len(log)} 条操作，失败 {len(bad)} 条')
    if not a.dry_run:
        print(f'输出：{res}')
    return 0 if not bad else 1


if __name__ == '__main__':
    sys.exit(main())



