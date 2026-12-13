# ACL Editable Paper Figures

为双栏论文制作可编辑插图的 Codex Skill。给出论文段落、问题样例或统计数据，便可从读者需要看懂的结论出发，设计基准总览、评测协议、模型架构或附录案例。

**用 PowerPoint 改图，用 PDF 排版。** 文字、形状、连接线和图表保留为原生对象，截图可以单独替换。下面的 PNG 仅供预览。运行[示例脚本](scripts/draw_examples.py)可以生成两份可编辑的 PPTX。

## 两个示例

### 基准总览 · 从具体问题读到整体分布

![港口观察示例，左侧为两组画面与问答，右侧为 80 道示例问题的分层环图](references/overview.png)

左侧用画面解释题目怎么问，右侧用双层环图展示大类与子类。环图带有可编辑的数据表。更换数据后，需要一起调整独立的文字标注。

### 评测协议 · 区分模型能看到什么和答案如何计分

![评测示例，左侧展示第 9 秒的可见历史和未来遮罩，右侧演示三次请求的评分](references/protocol.png)

三次请求中，两次收到回答，一次回答正确。覆盖率为 2/3，已回答问题的准确率为 1/2，全部问题的准确率为 1/3。三个指标用同一组案例解释，读者可以直接核对分母。

两张图的场景、问题和数字均为虚构，仅用于演示布局与绘图方法。

## 在 Codex 中使用

在 macOS 或 Linux 终端中安装到个人技能目录，之后新开一个 Codex 会话。

```bash
mkdir -p ~/.codex/skills
git clone https://github.com/katie312/acl-editable-paper-figures.git ~/.codex/skills/acl-editable-paper-figures
```

可以直接从一段文字开始，例如

> 使用 $acl-editable-paper-figures，画一张仓储机器人评测协议图。机器人在第 12 秒收到问题，只能看到此时及之前的画面。用一条时间轴标明可见范围，再用答对、答错、超时三个例子解释计分。按 160 mm 通栏设计。缺少的画面用可替换示意图并标注 illustrative。交付原生 PPTX 和排版用 PDF。

有真实数据时，请提供分类计数、指标分母和需要保留的证据。仅提供文字时，Skill 可以自行安排布局和图标。完整设计规则见 [SKILL.md](SKILL.md)。

## 本地复现

以下命令在独立的 Python 环境中生成上面两张示例图。使用已有目录名会覆盖同名示例文件。

```bash
cd ~/.codex/skills/acl-editable-paper-figures
python3 -m venv .venv
source .venv/bin/activate
python -m pip install "python-pptx>=1.0" "PyMuPDF>=1.24.3"
python scripts/draw_examples.py --out examples
```

用 PowerPoint 打开 `examples/overview.pptx` 和 `examples/protocol.pptx`。示例使用 Comic Sans MS 和 Times New Roman，字体替换可能改变换行。生成脚本只输出这两份示例，制作新图时请把自己的材料交给 Skill。

### 检查论文中的实际字号

从 PowerPoint 将总览图导出为 `examples/overview.pdf`，再运行

```bash
python scripts/check_print.py examples/overview.pdf --width-mm 160 --threshold 7.5
```

脚本按最终宽度换算可提取文字的字号，并列出字体和低于阈值的文本段数。160 mm 和 7.5 pt 是示例参数。请按目标模板的 `\textwidth` 或 `\columnwidth` 调整。图片和转曲文字需要目视检查。

在加载了 `graphicx` 的 LaTeX 文档中，可以这样放置通栏图。单栏图改用 `figure` 和 `\columnwidth`。

```latex
\begin{figure*}[t]
  \centering
  \includegraphics[width=\textwidth]{examples/overview.pdf}
  \caption{Illustrative questions and their distribution across two task families.}
  \label{fig:harbor-overview}
\end{figure*}
```

提交前按[出图复核清单](references/review.md)检查箭头端点、问答圆标、图表留白以及最终双栏页面中的可读性。

## 参考与致谢

- **绘图工作流**参考 [Yue Zhao（@yzhao062）](https://github.com/yzhao062) 在 [anywhere-agents](https://github.com/yzhao062/anywhere-agents) 中的 [editable-figure](https://github.com/yzhao062/anywhere-agents/tree/main/skills/editable-figure)。特别借鉴了先明确读者要理解的结论、保留 PowerPoint 原生对象、按论文实际尺寸复核的做法。
- **基准论文的图表编排**参考 Zihao Dongfang 等人的 [Are Multimodal Large Language Models Ready for Omnidirectional Spatial Reasoning?](https://arxiv.org/abs/2505.11907)（OSR-Bench），主要关注总览、评测流程和附录案例如何分工。
- **双栏排版**参考 ACL 官方的 [acl-style-files](https://github.com/acl-org/acl-style-files)。本项目的配色、字体偏好与检查阈值是设计建议，实际投稿请以目标会议模板为准。
- **实现工具**使用 [python-pptx](https://github.com/scanny/python-pptx) 构建示例，使用 [PyMuPDF](https://github.com/pymupdf/PyMuPDF) 检查 PDF 字号。

本仓库独立整理了中文设计规则、虚构示例、绘图脚本和复核清单。感谢上述作者和维护者。
