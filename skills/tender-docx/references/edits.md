# 明确的编辑计划

格式配置不包含任意文字改写。标题提升、删句、移动或题注转换使用单独 JSON，并绑定最新源文件。操作来自用户授权及 Agent 对上下文的判断；检查中的 warning 本身不构成删除授权。

```json
{
  "source_sha256": "使用最新检查报告的 source.sha256",
  "operations": [
    {
      "op": "set_heading",
      "paragraph_id": "从 inventory.paragraphs 获取",
      "expected_text": "1. 项目理解",
      "level": 2,
      "strip_manual_prefix": true
    }
  ]
}
```

除插入题注外，每个操作提供 `paragraph_id`、`expected_text`。两个字符串必须分别匹配定位和原文；不要使用模糊包含或“第几个差不多的短句”。定位符仅对当前源 hash 有效。执行前先找唯一匹配，再形成计划。

| op | 追加字段 | 用途 |
| --- | --- | --- |
| set_heading | level；strip_manual_prefix 可选 false | 设置标题级别；明确为 true 才去掉已有手工编号前缀 |
| replace_text | text | 精确替换纯文本段落 |
| delete_paragraph | 无 | 删除已确认不需要的纯文本段落 |
| merge_into | target_id、target_expected_text、separator | 将当前段落文字合入目标段落，再删除当前段落 |
| move_before | target_id、target_expected_text | 将当前段落移动到目标之前 |
| set_caption | kind、target_id、title | 将明确的纯文本标题转换为正式题注并移到配置位置 |
| insert_caption | kind、target_id、title；无需 paragraph_id/expected_text | 为清单中的表格或图片插入题注 |

题注 `kind` 为 table 或 figure，`target_id` 来自对应的 inventory，`title` 是明确的题名。工具不从图片中 OCR 猜题名。使用 Caption 样式及 SEQ 域；旧 SEQ/REF 和书签不随意重建。已经含字段的题注不支持直接重写题名，移动或样式修订也必须保持原有字段含义。

含图像、字段、超链接、修订或受保护书签结构的段落，实质文本编辑会拒绝。字体设置可以保留结构地执行。不要为了绕过拒绝，先把这些结构拆成普通文本。

同一份计划中操作按给定顺序执行。若前一个操作改变了后续操作需要匹配的文字，应把操作拆成两轮，以新文档重新检查和生成定位，不盲目修改 expected_text。

修改请求中的 expected_sha256、计划中的 source_sha256 必须同时匹配当前文件。用户在两次操作间修改过文件时，应重新检查并重新判断操作位置；绝不能只替换计划中的 hash 继续用旧定位。

移动或删除不得让单元格缺少必要的末尾段落；遇到 `UNSAFE_TEXT_EDIT` 保留原结构。工具不擅自补空段落来掩盖此类冲突。
