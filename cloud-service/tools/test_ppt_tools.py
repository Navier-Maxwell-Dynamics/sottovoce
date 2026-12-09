# -*- coding: utf-8 -*-
"""test_ppt_tools.py —— ppt_score / ppt_qc 的自测（造好样本与坏样本各一份）

跑法：python test_ppt_tools.py
期望：好样本 qc 无问题、分数高；坏样本 qc 至少抓到 3 类问题、分数低
"""
import io, os, subprocess, sys, tempfile
from pathlib import Path

def _fix_stdout():
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR

HERE = Path(__file__).resolve().parent
PY = sys.executable


def build_good(path):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    # 封面
    s = prs.slides.add_slide(blank)
    tb = s.shapes.add_textbox(Inches(1), Inches(2.4), Inches(11), Inches(1.4))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run(); r.text = '能源系统课程设计'
    r.font.size = Pt(44); r.font.bold = True; r.font.color.rgb = RGBColor(0x11, 0x14, 0x18)
    tb2 = s.shapes.add_textbox(Inches(1), Inches(4), Inches(11), Inches(0.6))
    r2 = tb2.text_frame.paragraphs[0].add_run(); r2.text = '2026 届 · 答辩'
    r2.font.size = Pt(18); r2.font.color.rgb = RGBColor(0x58, 0x42, 0x4E)
    # 页脚（页码 + 文字）
    f = s.shapes.add_textbox(Inches(11.8), Inches(6.9), Inches(1.2), Inches(0.35))
    rf = f.text_frame.paragraphs[0].add_run(); rf.text = '1'
    rf.font.size = Pt(11); rf.font.color.rgb = RGBColor(0x8A, 0x93, 0xA0)
    fs = s.shapes.add_textbox(Inches(0.5), Inches(6.9), Inches(4), Inches(0.35))
    rfs = fs.text_frame.paragraphs[0].add_run(); rfs.text = '分布式能源系统'
    rfs.font.size = Pt(11); rfs.font.color.rgb = RGBColor(0x8A, 0x93, 0xA0)
    # 内容页：一条结论 + 三条支撑
    s2 = prs.slides.add_slide(blank)
    h = s2.shapes.add_textbox(Inches(0.8), Inches(0.6), Inches(11), Inches(0.9))
    rh = h.text_frame.paragraphs[0].add_run(); rh.text = '结论：热泵全电＋光伏最优'
    rh.font.size = Pt(32); rh.font.bold = True; rh.font.color.rgb = RGBColor(0x11, 0x14, 0x18)
    for i, txt in enumerate(['增量投资 129 万元', '回收期 1.97 年', '年减碳 12 t']):
        b = s2.shapes.add_textbox(Inches(1.2), Inches(2.2 + i * 1.1), Inches(9), Inches(0.8))
        rb = b.text_frame.paragraphs[0].add_run(); rb.text = f'{i+1}. {txt}'
        rb.font.size = Pt(18); rb.font.color.rgb = RGBColor(0x58, 0x42, 0x4E)
    prs.save(path)


def build_bad(path):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    s = prs.slides.add_slide(blank)
    # 1) 文字严重溢出：0.35 英寸高的框塞 200 字
    tb = s.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(3), Inches(0.35))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = '这是一段故意写得非常长的文字用来测试溢出检测功能' * 6
    r.font.size = Pt(18)
    # 2) 占位符残留
    ph = s.shapes.add_textbox(Inches(0.5), Inches(3.5), Inches(5), Inches(0.6))
    rp = ph.text_frame.paragraphs[0].add_run(); rp.text = '您的正文已经简明扼要'
    rp.font.size = Pt(18)
    # 3) 图片被遮挡
    pic = s.shapes.add_picture(str(HERE / '_qc_fixture.png'), Inches(7), Inches(1), Inches(4), Inches(3))
    cover = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(7), Inches(1), Inches(4), Inches(3))
    cover.fill.solid(); cover.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    # 4) 越界
    oob = s.shapes.add_textbox(Inches(12.5), Inches(7), Inches(3), Inches(1))
    ro = oob.text_frame.paragraphs[0].add_run(); ro.text = '跑到画布外面去了'
    ro.font.size = Pt(18)
    prs.save(path)


def ensure_fixture():
    p = HERE / '_qc_fixture.png'
    if p.exists():
        return p
    from PIL import Image, ImageDraw
    im = Image.new('RGB', (400, 300), (240, 240, 240))
    d = ImageDraw.Draw(im)
    d.rectangle([20, 20, 380, 280], outline=(200, 80, 60), width=4)
    d.text((40, 140), 'fixture', fill=(60, 60, 60))
    im.save(p)
    return p


def run(tool, path):
    r = subprocess.run([PY, '-X', 'utf8', str(HERE / tool), str(path)],
                       capture_output=True, text=True, encoding='utf-8', errors='replace')
    return r.stdout


def main():
    _fix_stdout()
    ensure_fixture()
    tmp = Path(tempfile.mkdtemp(prefix='pptqctest-'))
    good, bad = tmp / 'good.pptx', tmp / 'bad.pptx'
    build_good(good)
    build_bad(bad)

    print('=' * 60)
    print('样本:', tmp)
    print('=' * 60)

    ok = True

    gs = run('ppt_score.py', good)
    bs = run('ppt_score.py', bad)
    gq = run('ppt_qc.py', good)
    bq = run('ppt_qc.py', bad)

    import re
    def score_of(out):
        m = re.search(r'总分 (\d+\.?\d*)', out)
        return float(m.group(1)) if m else -1

    g_score, b_score = score_of(gs), score_of(bs)
    print(f'好样本分数: {g_score}  (期望 >= 70)')
    print(f'坏样本分数: {b_score}  (期望 <= 70)')
    if not (g_score >= 70):
        print('  ❌ 好样本分数偏低'); ok = False
    if not (b_score <= 70):
        print('  ❌ 坏样本没有被扣分'); ok = False

    print(f'\n好样本 QC: {"干净" if "未发现问题" in gq else "误报"}')
    if '未发现问题' not in gq:
        print(gq); ok = False

    kinds = [k for k in ('文字可能溢出', '文字横向超出画布', '文字纵向超出画布', '图片被遮挡', '越界', '占位文字') if k in bq]
    print(f'坏样本 QC 抓到: {kinds}')
    if len(kinds) < 3:
        print('  ❌ 坏样本检测不全'); print(bq); ok = False

    print('\n' + ('✅ 全部通过' if ok else '❌ 有失败项'))
    return 0 if ok else 1


if __name__ == '__main__':
    sys.exit(main())
