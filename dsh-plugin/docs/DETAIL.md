# PPT 质检台

参数、典型用法与能力边界。

## 它做什么

对一份已经做完的 `.pptx` 逐页做**可测量**的检查，把"哪一页、哪个位置、违反了哪条规则"列出来。

它不做的事：不替你设计版式、不改叙事顺序、不评审美。这类判断指标量不出来，硬要量化就是自欺。

## 九个工具

| 工具 | 输入 | 输出 | 写文件 |
|---|---|---|---|
| `pptx_build` | `spec` 或 `inline`、`out` | 按电影感规则生成新 pptx，并附出厂自检 | 新建 |
| `pptx_doctor` | — | 解释器路径与版本、脚本完整性 | 否 |
| `pptx_qc` | `file` | 文字溢出、图片遮挡、越界、占位文字 | 否 |
| `pptx_audit` | `file`、`verbose` | 图片质量、标题结论性、字体种类、叙事结构 | 否 |
| `pptx_score` | `file`、`baseline`、`verbose` | 总分 + 8 项实测值与判定 | 否 |
| `pptx_variety` | `file`、`apply`、`keepSectionPhoto` | 空洞页与结构雷同；应用时另存 | 另存 |
| `pptx_titles` | `file` | 栏目式标题清单、结论句占比、改写方向 | 否 |
| `pptx_contrast` | `file`、`min`、`pngDir` | 每页 WCAG 对比度与不合格页 | 否 |
| `pptx_retitle` | `file`、`map`、`out` | 改写结果与新文件路径 | 另存 |
| `pptx_footer` | `file`、`out` | 页脚补齐结果与新文件路径 | 另存 |

## 生成一份新稿

spec 是一段 JSON：`palette` 定色、`pages` 逐页给 `type` 与内容。六种页型：`agenda` / `frame` / `flat` / `stat` / `quiet` / `closing`。

```json
{
  "meta": "公司名　2026.11",
  "pages": [
    {"type": "agenda", "title": "议程", "items": ["机会", "模式", "数据"]},
    {"type": "frame", "kicker": "机会", "image": "D:\\pics\\street.jpg",
     "title": "十万人身边\n最近的一场在七十公里外", "note": "口径说明"},
    {"type": "stat", "title": "本地线下盘 2,250 万元", "value": "8.8", "unit": "%",
     "label": "首年目标份额", "ratio": 0.088, "source": "来源：…"},
    {"type": "closing", "title": "需要什么？", "chip": "场地意向书"}
  ]
}
```

生成器内置的规则：文字块 ≤4、全页 ≤60 字、最大字号 ≥36pt、字号种类 ≤4、文字宽 ≤5.9in、图全出血、无卡片投影、跨页同名对象（`!!title` / `!!photo` / `!!rule` / `!!pageno`）供平滑转场匹配、文档属性清空。

生成后自动跑体检与评分，结论写在同一份返回里。

## 典型流程

1. `pptx_doctor` —— 环境不通，后面全部无效。
2. `pptx_qc` —— 越界、溢出、遮挡这类"一眼假"的东西先清掉。
3. `pptx_score` —— 拿一个可比较的数字；改完再跑一次，看分数是否真的动了。
4. `pptx_audit` / `pptx_titles` —— 处理"标题不是结论"这类叙事问题。
5. `pptx_variety` —— 只看报告；确认后 `apply: true` 另存一版对照。
6. 交付前再跑一次 `pptx_qc`，并把 `pptx_contrast` 的"无法判定"页人工看一眼。

## 参数细节

- `file` 必须是绝对路径的 `.pptx`；不存在、空文件、扩展名不对会直接报错，不猜。
- `apply` 只对 `pptx_variety` 有效，默认 `false`。
- `baseline` 是历史结果的 JSON 路径，用于比较分数变化。
- `min` 默认 4.5（WCAG AA 正文标准）。
- `timeoutMs` 在插件 config 里设，默认 180 秒；大稿（50 页以上）建议 300 秒。

## 解释器解析

查找顺序：config 的 `pythonPath` → 环境变量 `DSH_PPTX_PYTHON` → 已知的 ComfyUI 虚拟环境 → PATH 上的 `python` / `python3` / `py -3`。

每个候选都要通过一次 `import sys, pptx, PIL` 冒烟检查才算可用。全部失败时，`pptx_doctor` 会列出每个候选的失败原因。找到的解释器按路径缓存，换环境后重载插件即可重置。

## 能力边界

- 文字溢出与遮挡是**估算**，判断依据是形状几何与字号推算，不是渲染；关键页仍需人眼看。
- 背景为图片的页算不出真实对比度，标"无法判定"，不计入不合格。
- 不检查动画、转场、放映效果、字体缺失替换。
- 修复类工具只做有限的机械修复（重排、改标题、补页脚），不重做版式。

## 许可证

内置的检查脚本来自 Sottovoce（原 pptx-lint），AGPL-3.0-only。本插件为本地私用，随包附带 `LICENSE` 与 `NOTICE.md`；对外分发前需重新确认许可证义务。
