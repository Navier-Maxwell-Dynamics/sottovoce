# -*- coding: utf-8 -*-
"""ppt_inspect.py —— PPT 一键综合体检（逐页问题 + 0-100 评分 + 8 项指标 + 可选内容审计）

单进程合并执行 ppt_qc + ppt_score（+ 可选 ppt_audit），避免重复解析 .pptx，
30 页以内通常在 1~3 秒内完成。输出严格脱敏，不包含本机绝对路径。

用法：
    python ppt_inspect.py 文件.pptx
    python ppt_inspect.py 文件.pptx --name 原始文件名.pptx --json
    python ppt_inspect.py 文件.pptx --audit --verbose
"""
from __future__ import annotations

import argparse
import io
import json
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

from pptx import Presentation
import ppt_qc
import ppt_score
import ppt_audit

MAX_ZIP_ENTRIES = 2500
MAX_UNCOMPRESSED_BYTES = 200 * 1024 * 1024  # 200 MB 防 ZIP Bomb


def _validate_pptx_archive(path: Path) -> str | None:
    """在解析 OOXML 前校验 ZIP 完整性、条目数与解压后总大小，防畸形包与 ZIP Bomb。"""
    if not zipfile.is_zipfile(path):
        return '文件不是有效的 .pptx 压缩包'
    try:
        with zipfile.ZipFile(path, 'r') as zf:
            infos = zf.infolist()
            if len(infos) > MAX_ZIP_ENTRIES:
                return f'压缩包条目过多（>{MAX_ZIP_ENTRIES}），拒绝解析'
            total_size = 0
            for info in infos:
                if '..' in info.filename or info.filename.startswith(('/', '\\')):
                    return '压缩包包含非法路径条目，拒绝解析'
                total_size += info.file_size
                if total_size > MAX_UNCOMPRESSED_BYTES:
                    return '解压后体积超过安全上限（200 MB），拒绝解析'
    except zipfile.BadZipFile:
        return '文件已损坏，无法作为 .pptx 解析'
    return None


def _fix_stdout() -> None:
    if hasattr(sys.stdout, 'buffer'):
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')


def inspect_pptx(path: str | Path, display_name: str | None = None,
                 include_audit: bool = False, verbose: bool = False) -> dict:
    p = Path(path)
    name = Path(display_name).name if display_name else p.name

    zip_err = _validate_pptx_archive(p)
    if zip_err:
        return {'error': zip_err, 'file': name}

    # 1. 静态硬缺陷体检（逐页）
    prs = Presentation(str(p))
    slide_count = len(prs.slides)
    qc_issues_raw = []
    for idx, slide in enumerate(prs.slides, 1):
        for sev, kind, detail in ppt_qc.check_slide(slide, prs, idx):
            qc_issues_raw.append({
                'page': idx,
                'severity': sev,
                'rule': kind,
                'detail': detail,
            })

    qc_summary: dict[str, int] = {}
    for item in qc_issues_raw:
        qc_summary[item['rule']] = qc_summary.get(item['rule'], 0) + 1

    # 2. 0-100 综合评分 + 8 项实测指标（+ 硬缺陷项）
    score_res = ppt_score.score(str(p), verbose=verbose)
    if 'error' in score_res:
        return {'error': score_res['error'], 'file': name}

    metrics = [
        {
            'name': c['name'],
            'value': c['value'],
            'threshold': c['line'],
            'pass': c['pass'],
            'points': c['points'],
        }
        for c in score_res['checks']
    ]

    result = {
        'file': name,
        'slides': slide_count,
        'score': score_res['score'],
        'passed': score_res['score'] >= 60 and len(qc_issues_raw) == 0,
        'metrics': metrics,
        'qc': {
            'total_issues': len(qc_issues_raw),
            'by_rule': qc_summary,
            'issues': qc_issues_raw,
        },
        'placeholders': [
            {'page': pg, 'text': tx} for pg, tx in score_res.get('placeholders', [])
        ],
    }

    if verbose:
        result['per_slide'] = score_res.get('per_slide', [])

    # 3. 可选内容与素材审计（图片拉伸/标题结论性/字体/叙事）
    if include_audit:
        img_total, img_issues = ppt_audit.audit_images(prs)
        title_rows, title_ratio = ppt_audit.audit_titles(prs)
        judged = [r for r in title_rows if r[2] is not None]
        conclusion_cnt = sum(1 for r in judged if r[2])
        _, font_counter = ppt_audit.audit_fonts(prs)
        nar_issues, _ = ppt_audit.audit_narrative(prs)
        result['audit'] = {
            'images_total': img_total,
            'image_issues': [f'[{kind}] {detail}' for _, kind, detail in img_issues],
            'titles': {
                'ratio': round(title_ratio, 3),
                'conclusion': conclusion_cnt,
                'total': len(judged),
            },
            'fonts': {
                'all_fonts': list(font_counter.keys()),
            },
            'narrative_issues': [f'[{kind}] {detail}' for _, kind, detail in nar_issues],
        }

    return result


def format_markdown(data: dict, verbose: bool = False) -> str:
    if 'error' in data:
        return f"体检失败：{data['error']}"

    lines: list[str] = []
    lines.append(f"# PPT 体检报告：{data['file']}")
    lines.append('')
    status = '通过' if data['passed'] else '需修改'
    lines.append(
        f"- **页数**：{data['slides']} 页"
        f"　｜　**总分**：{data['score']}/100"
        f"　｜　**硬缺陷**：{data['qc']['total_issues']} 处"
        f"　｜　**结论**：{status}"
    )
    lines.append('')

    lines.append('## 一、指标评分（8 项核心指标 + 硬缺陷）')
    lines.append('')
    lines.append('| 指标 | 实测值 | 标准线 | 判定 | 得分 |')
    lines.append('| --- | --- | --- | :---: | ---: |')
    for m in data['metrics']:
        flag = '通过' if m['pass'] is True else ('无法判定' if m['pass'] is None else '不通过')
        lines.append(f"| {m['name']} | {m['value']} | {m['threshold']} | {flag} | {m['points']} |")
    lines.append('')

    lines.append('## 二、逐页问题清单')
    lines.append('')
    issues = data['qc']['issues']
    if not issues:
        lines.append('未发现文字溢出、图片遮挡、越界或占位文字残留问题（文字溢出为估算，关键页仍建议目视复核）。')
    else:
        stat_str = '、'.join(f'{k} {v} 处' for k, v in data['qc']['by_rule'].items())
        lines.append(f'共发现 **{len(issues)}** 处问题（{stat_str}）：')
        lines.append('')
        lines.append('| 页码 | 违反规则 | 具体位置与说明 |')
        lines.append('| :---: | --- | --- |')
        for item in issues[:80]:
            detail = item['detail'].replace('|', '\\|')
            lines.append(f"| 第 {item['page']} 页 | {item['rule']} | {detail} |")
        if len(issues) > 80:
            lines.append(f'| … | 其余省略 | 另有 {len(issues) - 80} 处同类问题 |')
    lines.append('')

    if data.get('placeholders'):
        lines.append('## 三、占位文字残留')
        lines.append('')
        for ph in data['placeholders'][:20]:
            lines.append(f"- 第 {ph['page']} 页：`{ph['text']}`")
        lines.append('')

    if 'audit' in data:
        aud = data['audit']
        lines.append('## 四、内容与素材审计摘要')
        lines.append('')
        t = aud['titles']
        f = aud['fonts']
        lines.append(f"- **图片检查**：共 {aud['images_total']} 张，发现问题 {len(aud['image_issues'])} 处")
        for im in aud['image_issues'][:15]:
            lines.append(f"  - {im}")
        if isinstance(t, dict) and 'ratio' in t:
            lines.append(f"- **标题结论性**：结论句占比 {t['ratio']*100:.0f}%（{t.get('conclusion', 0)}/{t.get('total', 0)}）")
        if isinstance(f, dict) and 'all_fonts' in f:
            lines.append(f"- **字体种类**：全篇 {len(f['all_fonts'])} 种（{', '.join(f['all_fonts'][:8])}）")
        lines.append('')

    if verbose and data.get('per_slide'):
        lines.append('## 逐页字数与覆盖率明细')
        lines.append('')
        lines.append('| 页码 | 字数 | 形状覆盖率 | 图片数 | 备注 |')
        lines.append('| :---: | ---: | ---: | ---: | --- |')
        for s in data['per_slide']:
            notes = []
            if s['chars'] > 150:
                notes.append('文字偏多')
            if s['bg_picture']:
                notes.append('图背景')
            lines.append(f"| p{s['page']} | {s['chars']} | {s['coverage']}% | {s['images']} | {' / '.join(notes) or '-'} |")
        lines.append('')

    return '\n'.join(lines)


def main() -> int:
    _fix_stdout()
    ap = argparse.ArgumentParser(description='PPT 一键综合体检')
    ap.add_argument('file', help='.pptx 文件路径')
    ap.add_argument('--name', default=None, help='展示用的原始文件名（不暴露临时路径）')
    ap.add_argument('--audit', action='store_true', help='附带内容与素材审计')
    ap.add_argument('--verbose', action='store_true', help='附带逐页字数与覆盖率明细')
    ap.add_argument('--json', dest='as_json', action='store_true', help='以 JSON 格式输出')
    ap.add_argument('--out', default=None, help='将 Markdown 报告写入指定文件')
    args = ap.parse_args()

    data = inspect_pptx(args.file, display_name=args.name,
                        include_audit=args.audit, verbose=args.verbose)
    if 'error' in data:
        if args.as_json:
            print(json.dumps(data, ensure_ascii=False, indent=2))
        else:
            print(f"❌ {data['error']}")
        return 2

    md = format_markdown(data, verbose=args.verbose)
    if args.out:
        Path(args.out).write_text(md, encoding='utf-8')

    if args.as_json:
        data['markdown'] = md
        print(json.dumps(data, ensure_ascii=False, indent=2))
    else:
        print(md)

    return 0 if data['passed'] else 1


if __name__ == '__main__':
    sys.exit(main())
