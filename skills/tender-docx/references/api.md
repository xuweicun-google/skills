# CLI、Python API 与配置

## CLI

```sh
tender-docx check --input input.docx --config profile.json --report check.json
tender-docx modify --input input.docx --config profile.json \
  --expected-sha256 <check.source.sha256> --edits edits.json --output-dir new-result
tender-docx generate --technical technical.docx --solicitation solicitation.docx --output-dir new-generated
```

生成入口的配置和结果结构见 [生成说明](generate.md)。`generate` 的退出码 0 表示结果已生成，未找到应答的条目仍会保留为“待补充应答”。

`--edits` 可省略，此时只执行配置中的格式修订。`--report` 可省略，此时检查报告直接输出到 stdout。输入配置和编辑计划使用 UTF-8 JSON，不执行表达式、模板代码或命令。未知字段和非法值会报错，不能依赖拼错字段被忽略。

退出码：0 表示执行成功（check 可以仍有 warning），1 表示 check 完成但发现 error，2 表示输入、文件保护或处理失败。`modify` 的退出码 0 只表示新结果成功生成，是否还有格式或章节问题应读取 `check-after.json`。stdout 是 JSON；命令参数用独立数组传给 subprocess，不要拼接 shell 命令。

```python
import json
import subprocess

proc = subprocess.run(
    ["tender-docx", "check", "--input", document_path, "--config", config_path],
    text=True, capture_output=True, check=False,
)
if proc.returncode not in (0, 1):
    raise RuntimeError(proc.stdout or proc.stderr)
report = json.loads(proc.stdout)
```

## Python API

```python
from tender_docx import TenderError, inspect_docx, check_docx, modify_docx

snapshot = inspect_docx(source)
report = check_docx(source, profile)
manifest = modify_docx(
    source, profile, new_output_directory,
    expected_sha256=report["source"]["sha256"],
    edits=None,
)
```

`source`、`new_output_directory` 可为字符串或 Path；`profile`、`edits` 是普通字典。业务错误通过 `TenderError` 返回，使用 `exc.code` 做稳定分支，不解析中文或英文错误文字。宿主负责只把当前用户有权访问的本地路径传入 API；工具本身不提供租户认证或远程路径沙箱。

检查报告提供 `schema_version`、`source`、`profile_sha256`、`summary`、`findings`、`inventory`。`findings` 每项带 `code/severity/message/location`；`inventory` 提供段落、标题、表格、图片及题注定位信息。定位符只在对应的源 SHA256 下有效。

修改生成的新目录包含：

- `source.docx`：读取到的原文件完整快照。
- `revised.docx`：修订文档。
- `check-before.json` / `check-after.json`：同一配置下的前后检查报告。
- `manifest.json`：源与结果 hash、改动部件、明确操作以及保存核对结果。

`layout_validation` 为 `not_performed`，表示程序没有做视觉检查。Agent 完成目标 Word 的视觉核验后，可把证据另存为宿主任务报告，不伪改机器检查结论。

## 按标书配置

除 `schema_version: 1` 外，规则组可按需省略。省略表示保留，不表示自动套用其他标书的习惯。

```json
{
  "schema_version": 1,
  "name": "某次标书确认的格式要求",
  "fonts": {"east_asia": "宋体", "latin": "Times New Roman", "bold": false},
  "table": {"first_line_indent": 0},
  "title": {"expected_text": "七、工作方案及服务承诺"},
  "required_sections": [
    {"title": "项目理解与需求分析", "level": 1},
    {"title": "团队人员配置方案", "level": 1},
    {"title": "系统技术方案", "level": 1},
    {"title": "项目实施与部署方案", "level": 1},
    {"title": "运维与培训服务方案", "level": 1},
    {"title": "服务承诺", "level": 1}
  ],
  "headings": {
    "levels": [
      {"level": 1, "num_format": "chineseCounting", "num_text": "（%1）", "size_pt": 16},
      {"level": 2, "num_format": "decimal", "num_text": "%2.", "size_pt": 14},
      {"level": 3, "num_format": "decimal", "num_text": "（%3）", "size_pt": 12}
    ]
  },
  "captions": {"table_label": "表", "figure_label": "图", "table_position": "above", "figure_position": "below"},
  "fragments": {"max_chars": 20}
}
```

`fonts` 只改变可编辑 Word 文字的字体属性，中文对应 eastAsia，拉丁字母和数字对应 ascii/hAnsi。特殊符号可能由 Word 字体回退显示；图片内的文字不变。`bold` 不填时保留原设置，填 false 时取消粗体。

`table.first_line_indent` 当前支持 0，清除表内首行/悬挂及字符单位首行缩进，保持正文缩进。它不是任意表格布局引擎，不会改列宽、边框或行高。

`title.expected_text` 和 `required_sections` 是检查条件，不会为了消除报错而凭空补写章节、自动删掉公司内容或替换正文。确需改标题或层级时使用编辑计划。

`headings.levels` 使用连续的 1–9 级；每级 `num_format` 是 Word 编号格式，`num_text` 使用 `%1` 到当前级的占位符。常见值包括 decimal、chineseCounting、decimalEnclosedCircle、lowerLetter、upperLetter、lowerRoman、upperRoman。`size_pt` 是磅，`indent_twips` 为可选编号缩进（20 twips = 1 磅）。已有标题来自样式/大纲级别，不会把所有短句自动当作标题。

例如一级“（一）”、二级“1.”、三级“（1）”分别配置为上例。若需要“1.1”，其引用的上级必须是 decimal；上级为 chineseCounting 时 `%1.%2` 会显示“一.1”。各级编号重复会被检查。要区分七级可参照完整工具包的 `examples/format-profile.json`。

题注检查根据 Word 表格、图片锚点、相邻段落和 SEQ 字段进行。疑似短句只报告候选，既不判断笔误，也不自动删除。存在异常时，检查报告的 location 可用于让 Agent 查看前后文。


当前题注位置仅支持表上、图下。图片识别支持 DrawingML；传统 VML `w:pict` 会返回 `UNSUPPORTED_LEGACY_IMAGE`，不应据此认为全文图片都已覆盖。简单 SEQ 支持连续缓存编号；复杂开关、章节域和需要改动的 REF 缓存可能被拒绝，交由宿主在 Word 中处理并重新验证。

## 内容控件

检查默认报告 `CONTENT_CONTROL_PRESENT`，并提供 `inventory.content_controls`。此类边框通常只在 Word 编辑视图中显示，PDF 不覆盖该验收。明确要求去除 Google 导入普通控件时，配置 `"content_controls": {"unwrap_google_rdk": true}`。仅解包标签为 `goog_rdk_*`、属性仅含 rPr/tag/id 的普通控件，内部节点顺序保持。绑定、锁定、占位及其他特殊控件继续保留并提示；配置缺省不解包。
