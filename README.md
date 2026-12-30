# 技术图件与投标文档技能

| 技能 | 用途 |
| --- | --- |
| [technical-diagram-style](skills/technical-diagram-style/SKILL.md) | 投标与技术架构图、流程图及闭环图。包含参考图和可编辑 SVG。 |
| [fireworks-tech-graph](skills/fireworks-tech-graph/SKILL.md) | 支持技术图件的模板、校验、渲染和导出。带完整运行资源及上游 MIT 许可证。 |
| [tender-docx](skills/tender-docx/SKILL.md) | 本地检查和修订投标 DOCX，管理自动题注、图表目录及条款应答表。 |
| [gcp-gpu-l4-setup](skills/gcp-gpu-l4-setup/SKILL.md) | 在 Google Cloud 上申请 GPU 配额，并在 L4 虚拟机上部署 Python/CUDA 环境。 |

## 使用

将 `skills/` 内所需技能目录复制到 Agent 的技能目录。若希望投标图使用 Fireworks 模板、SVG 校验或导出，同时安装 `fireworks-tech-graph`。技术图件也可直接交付可编辑 SVG。

从仓库根目录安装投标 DOCX 工具。要求 Python 3.10 或更高版本。

```sh
python3 -m pip install .
tender-docx --version
```

各技能的调用方式、题注规则、样例和依赖详见对应的 `SKILL.md`。图内标题默认只写模块或主题，全文图号由 Word 题注和交叉引用管理。

Fireworks 源码和参考资源来自 [fireworks-tech-graph v1.2.0](https://github.com/yizhiyanhua-ai/fireworks-tech-graph)，随包保留[上游许可证](skills/fireworks-tech-graph/LICENSE)。
