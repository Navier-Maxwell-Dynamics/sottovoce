# dsh-pptx-lint

把 Sottovoce 的检查脚本包成 DeepSeek Harness 的工具：给它一份做完的 `.pptx`，它逐页报出**可测量**的问题，写回类操作一律另存。

它不设计版式、不改叙事、不评审美。判断不了的（气质、取舍、故事顺序）留给人。

## 安装

本目录是仓库内的一份 DSH bundle，直接引用 `../pptx_lint/tools` 下的脚本，不复制副本。

```bash
# 在 DSH 里安装本地目录
plugin_manager install_bundle target=<仓库绝对路径>/dsh-plugin
```

装完调 `pptx_doctor` 确认环境。

## 生成（实验性）+ 检查

```bash
# 直接生成一份电影感版式的 pptx（spec 见 ../examples/dsh-build-demo.json）
pptx_build spec=<仓库>/examples/dsh-build-demo.json out=<输出>.pptx
```

生成器内置规则：一页一件事、全页 ≤60 字、最大字号 ≥36pt、图全出血、无卡片投影、跨页同名对象可配平滑转场。生成后自动跑体检与评分。

**它是初版：只保证结构合规，不保证好看。** 美术效果取决于你自己提供的图片；在拿到明确标杆前，不要把输出当范本。已知不足见 [docs/DETAIL.md](docs/DETAIL.md)。

## 十个工具

| 工具 | 干什么 | 动文件 |
|---|---|---|
| `pptx_build` | 按电影感规则生成新稿 | 新建 |
| `pptx_doctor` | 解释器、python-pptx、Pillow、脚本目录自检 | 否 |
| `pptx_qc` | 文字溢出、图片遮挡、越界、残留占位文字 | 否 |
| `pptx_audit` | 图片拉伸与分辨率、疑似纯色图、标题结论性、字体种类、叙事结构 | 否 |
| `pptx_score` | 0–100 分，8 项指标给实测值 | 否 |
| `pptx_variety` | 空洞页、相邻页结构雷同、章节页缺图；`apply` 才重排 | 另存 |
| `pptx_titles` | 栏目式标题清单与改写方向 | 否 |
| `pptx_contrast` | 文字与正后方填充的 WCAG 对比度 | 否 |
| `pptx_retitle` | 按映射批量改标题 | 另存 |
| `pptx_footer` | 补页脚页码与章节说明 | 另存 |

## 脚本目录怎么找

按顺序：插件 config 的 `toolsDir` → `<插件目录>/vendor/tools` → `<插件目录>/../pptx_lint/tools` → `<插件目录>/../../pptx_lint/tools`。

仓库内安装时走第三条，因此**没有脚本副本**，改了 `pptx_lint/tools/*.py` 立即生效。

## Python 解释器怎么找

config 的 `pythonPath` → 环境变量 `DSH_PPTX_PYTHON` → 已知的 ComfyUI 虚拟环境 → PATH 上的 `python` / `python3` / `py -3`。

每个候选都要通过 `import sys, pptx, PIL` 冒烟检查。全失败时 `pptx_doctor` 会列出每个候选的失败原因。

## 测试

```bash
node test.mjs <某份.pptx>        # 7 个只读工具 + 缺文件报错
node test-write.mjs <某份.pptx>  # 两个写回工具，并校验源文件哈希未变
```

## 限制

- 溢出与遮挡是几何估算，不是渲染；关键页仍需人眼看。
- 背景为图片的页算不出真实对比度，标"无法判定"，不计入不合格。
- 不检查动画、转场、放映效果、字体缺失替换。

## 许可证

AGPL-3.0-only，与本仓库一致。
