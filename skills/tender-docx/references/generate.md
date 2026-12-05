# 图表目录和星号应答表

`generate` 读取技术标与招标文件的已保存 DOCX，创建全新的结果目录。运行前确认两份文件是同一项目的配套版本。

```sh
tender-docx generate --technical technical.docx --solicitation solicitation.docx \
  --output-dir new-generated --config generation.json
```

```python
from tender_docx import generate_docx

manifest = generate_docx(
    "technical.docx", "solicitation.docx", "new-generated",
    config={
        "schema_version": 1,
        "reference_template": "详见技术标{chapter_number}《{chapter_title}》",
    },
)
```

`--config` 和 `config` 可省略。配置和生成清单使用 UTF-8 JSON。生成入口独立于格式修订，不需要提供字体或标题格式配置。返回的 `summary` 提供 figures、tables、requirements、matched、pending 数量，`page_fields` 为 requires_word_update，`layout_validation` 为 not_performed。

## 生成结果

| 文件 | 内容 |
| --- | --- |
| technical_with_catalogs.docx | 完整技术标副本，前插图目录、表目录，在原题注处增加唯一书签 |
| responses.docx | 招标文件中逐条 ★ 必答项、实际应答原文段落、章节引用及状态 |
| manifest.json | 两份输入的 SHA256、目录数据、条款及匹配依据、生成文件清单和待补充数量 |

图目录和表目录读取技术标中的正式题注。目录页码使用同文档 PAGEREF 域，缓存显示“更新域”。在 Word 中全选后更新域，再核对页码、图表编号和换页。仅运行命令行生成时，应如实说明页码尚待更新及视觉核验状态。

输入保持完整，输出目录必须尚不存在，其父目录须已存在。遇到已有目录、源文件在处理期间发生变化或配置不合法时返回处理错误。用户在生成后修改了技术标，应使用最新文件重新生成，旧清单中的定位只对相同输入哈希有效。

## 生成配置

```json
{
  "schema_version": 1,
  "figure_label": "图",
  "table_label": "表",
  "reference_template": "详见{technical_name}第{chapter_number}节《{chapter_title}》"
}
```

`figure_label`、`table_label` 选择题注标签，默认“图”“表”。`reference_template` 是普通文本格式模板，只允许 `{chapter_number}`、`{chapter_title}`、`{technical_name}`。章节编号来自技术标的实际编号配置与顺序，章节标题来自标题段落。已写在标题文字中的编号也应与正文核对。模板必须同时包含 `{chapter_number}` 和 `{chapter_title}`，`technical_name` 为技术标文件名去掉扩展名。模板不执行表达式或代码。

可选 `technical_sha256`、`solicitation_sha256` 绑定事先检查过的两份文件哈希。绑定后文件发生变化会拒绝使用旧配置。未知字段及不支持的模板字段会报错。

## 应答关系

工具按段落与表格行提取 ★ 条款，保留条款全文，支持原生 ★ 项目符号及 Unicode 2605 符号。星号含义解释行会跳过并提示，其他字体编码的星形符号会提示待核对。自动匹配要求正文中唯一精确命中去掉星号及条款编号后的要求文字，长度至少 8 字，且能定位实际章节。有附加应答细节才可自动定位，完全照抄要求、否定或引述语境会保留待补充。单纯标题命中、多个命中和没有对应章节时保留“待补充应答”。匹配到原文段落表示引用已定位，仍需核对该段的实质内容与要求是否一致。

Agent 可以阅读招标条款与技术标原文段落后配置明确映射。用第一次生成清单中的条款 ID 和 `check` 返回的技术标段落 ID，逐项核对文字后填写。

```json
{
  "schema_version": 1,
  "reference_template": "详见技术标{chapter_number}《{chapter_title}》",
  "response_matches": [
    {
      "requirement_id": "第一次生成清单中的条款 id",
      "requirement_text": "该条款的 requirement_text 原文",
      "evidence": [
        {
          "paragraph_id": "技术标 inventory 中的段落 id",
          "expected_text": "实际应答段落全文"
        }
      ]
    }
  ]
}
```

映射中的条款及段落文字必须准确匹配。证据应包含实际应答正文，可提供多个段落及章节。缺失或无法确认的应答保留“待补充应答”，不要仅为填满表格而指定相似标题。

## 运行通用样例

完整源码包自带纯合成样例生成脚本。用可导入工具包的 Python 运行下面命令，会在新目录生成两份样例输入，并分别通过 API 与 CLI 生成结果。

```sh
python examples/generate_sample.py --output-dir new-sample --run both
```

样例包含 2 幅图题注、2 张表题注和 4 项 ★ 条款，覆盖唯一正文匹配、缺失应答、多个候选和只有标题的情况。`--run none` 仅创建输入文档。应答表中的引用可对照技术标对应章节和生成清单核验。
