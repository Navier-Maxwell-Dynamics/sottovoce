# Sottovoce

[![CI](https://github.com/Navier-Maxwell-Dynamics/sottovoce/actions/workflows/ci.yml/badge.svg)](https://github.com/Navier-Maxwell-Dynamics/sottovoce/actions/workflows/ci.yml)
[![AGPL-3.0-only](https://img.shields.io/badge/license-AGPL--3.0--only-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/)

Sottovoce 取自意大利音乐术语 *sotto voce*，意为轻声演奏或演唱。用已有模板和本机图片生成可编辑的 PowerPoint，画面上留主张与证据，讲解放进演讲者备注。

![Sottovoce 三页成稿，分别采用左侧封面、右侧正文和居中收束构图](assets/sottovoce-preview.png)

[照片模板](examples/sottovoce-template.pptx) · [可编辑成稿](examples/sottovoce-demo.pptx) · [接入与模板说明](docs/studio.md)

## 一分钟试跑

需要 Python 3.10+。下面的离线示例使用仓库自带的模板、文案和配图，无需 API 密钥或 PowerPoint。

```bash
git clone https://github.com/Navier-Maxwell-Dynamics/sottovoce.git
cd sottovoce
python -m pip install .
sottovoce build --template examples/sottovoce-template.pptx --plan examples/sottovoce-demo.json --slides 3 --output my-deck.pptx
sottovoce check my-deck.pptx
```

用 `--background photo.jpg` 换成自己的满版照片，或用 `--background-page 2=paper.jpg` 更换指定页。`--photo-layout auto` 会按照片亮度和纹理在左侧、右侧与中央选择文字区域，并按需要调整字色或在文字附近柔化背景。照片模板使用 Noto Serif SC 标题和等线正文。

## 用提示词生成

在环境变量 `PPTX_API_KEY` 中设置服务密钥，用 `--base-url` 指定 OpenAI 兼容端点，并把 `--model` 的值替换为服务商提供的模型名。只配置文案模型时，软件直接读取 PPTX 的尺寸、样页和候选区域。

```bash
sottovoce build --template examples/sottovoce-template.pptx --prompt "写三页校招试点提案。先在一个岗位试行，由招聘负责人记录进入人数、等待时间和退出原因，首轮结束后复盘。" --model YOUR_TEXT_MODEL --slides 3 --save-plan review.json --output proposal.pptx
```

| 需要 | 怎么做 |
|---|---|
| 看图规划版式 | 用 `--template reference.png --vision-model YOUR_VISION_MODEL`。PPTX 可以搭配 `--reference` 提供渲染图，Windows 也可自动渲染。 |
| 按页面生成插图 | 加 `--image-model YOUR_IMAGE_MODEL`。图片单独嵌入，标题和正文可编辑。 |
| 生成满版背景 | 再加 `--generate-backgrounds`。模型为所需页面提供背景提示，优先沿用已指定的本机图片。 |
| 接其他接口或本地模型 | 用 `--writer-command` 提供命令适配器，约定见[接入说明](docs/studio.md#自定义文案适配器)。 |
| 人审后复用 | 用 `--save-plan` 保存文字与版式，修改后用 `--plan` 重跑。配图可以用 `--image 页码=图片路径` 替换。 |

默认简明文案限制上屏字数，封面和收束页可以只放标题。`--copy-style detailed` 可容纳更多支撑信息。程序检查页数、字数、版式、重复内容和占位词，草稿未通过时会带着问题请模型重写。规则详见[叙事规范](docs/ppt-narrative.md)和[设计规范](docs/ppt-design.md)。

## 检查现有 PPTX

`sottovoce check deck.pptx` 运行静态体检。检查通过返回 `0`，发现问题返回 `1`，输入或生成失败返回 `2`。生成时若发现静态问题，仍会保存可供修改的 PPTX 并返回 `1`。旧命令 `pptx-lint` 可继续使用。

| 工具 | 用途 |
|---|---|
| `ppt_qc.py` | 估算溢出，检查越界、图片遮挡和占位文字 |
| `ppt_score.py` | 评分，包括字号层级、留白、颜色、对齐和页脚 |
| `ppt_audit.py` / `ppt_titles.py` | 检查信息密度、叙事结构与结论标题 |
| `ppt_variety.py` / `pptx_footer.py` | 检查重复或空洞页，处理页脚与页码 |
| `ppt_contrast.py` | 渲染后检查文字对比度，需要 Windows PowerPoint |
| `ppt_retitle.py` | 批量改写已有演示文稿的标题 |

原脚本位于 `pptx_lint/tools/`。历史槽位工具 `ppt_plan.py` 和 `ppt_fill.py` 依赖未随仓库分发的辅助文件和模板，可阅读[槽位填充说明](docs/PPT自动填充.md)了解原方法。常规生成使用 `sottovoce build`。

## 本地测试

```bash
python -m unittest discover -s tests -v
python pptx_lint/tools/test_ppt_tools.py
```

相关资料见[标题句式](docs/ppt-title-patterns.md)、[五条铁律](docs/PPT五条铁律_最高命令.md)、[视觉手法库](docs/PPT高级感_手法库与关键词.md)、[转场与动画参数](docs/PPT动画转场_实测能力与铁律.md)和[历史制作流程](docs/ppt-generation.md)。

## DSH 插件

`dsh-plugin/` 把检查工具包成 DeepSeek Harness 的九个工具，直接引用本仓库的 `pptx_lint/tools`，不复制脚本。

```bash
# 在 DSH 里安装本地目录
plugin_manager install_bundle target=<本仓库>/dsh-plugin
```

| 工具 | 干什么 |
|---|---|
| `pptx_build` | 生成可编辑 pptx（实验性：结构合规，不保证好看） |
| `pptx_doctor` | 解释器、依赖与脚本目录自检 |
| `pptx_qc` | 溢出、遮挡、越界、占位文字 |
| `pptx_audit` | 图片质量、标题结论性、字体种类、叙事 |
| `pptx_score` | 0–100 分与 8 项实测值 |
| `pptx_titles` / `pptx_contrast` / `pptx_variety` | 标题、对比度、版面多样性 |
| `pptx_retitle` / `pptx_footer` | 批量改标题 / 补页脚，另存不覆盖 |

写回类工具永远另存新文件，原稿保持只读。详见 [dsh-plugin/README.md](dsh-plugin/README.md)。

## 许可证

当前 Sottovoce 软件按 **AGPL-3.0-only** 发布，允许商用和收费托管。若修改软件并让用户通过网络与修改版交互，第 13 条要求在服务中显著提供免费获取该运行版本对应源代码的入口。[许可证全文](LICENSE)

此前按 MIT 发布的副本继续享有原授权。原版权声明、文档许可和素材来源见 [NOTICE](NOTICE.md)。
