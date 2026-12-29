# 字段映射

默认匹配下表的列名。列名比较时去除首尾空白，做 Unicode NFKC 规范化和大小写折叠。文字原值保留。Illustrator 对象名和占位符采用精确匹配。

| 字段 | 表头别名 | Illustrator 对象名或占位符 |
| --- | --- | --- |
| 中文姓名 | 中文名、中文姓名、姓名、name_zh、chinese name、chinese_name | `name_zh` 或 `{{name_zh}}` |
| 英文姓名 | 英文名、英文姓名、name_en、english name、english_name | `name_en` 或 `{{name_en}}` |
| 桌号 | 桌号、台号、table_no、table number、table | `table_no` 或 `{{table_no}}` |
| 编号 | 编号、序号、id、no. | `id` 或 `{{id}}` |
| 职位 | 职位、职务、岗位、title、job title、position | `title` 或 `{{title}}` |

占位符须占满文字框，例如 `{{name_zh}}`。需要固定前缀时用独立的静态文字框。V1 每个映射目标要求恰好匹配一个文字对象，映射目标之间也须唯一。

## 显式映射

`-Mapping <文件>` 接收 UTF-8 JSON 对象。键是表头，值是对象名或占位符内部的文字。有自定义字段、同义表头冲突或只需部分字段时使用。显式映射取代自动映射。

```json
{
  "来宾": "name_zh",
  "Company": "company",
  "座位": "table_no"
}
```

`-Key '来宾'` 可将映射表头指定为唯一键。自动映射时有 `id` 就用它作为键。重复记录依据选中的全部字段检查，重复键单独检查。比较采用去除首尾空白及 Unicode NFKC 后的大小写无关匹配。输入中的真实文字保持原值。

## 文件格式

- CSV 使用逗号分列，支持双引号及字段内逗号。默认 UTF-8，支持 BOM。GB18030 文件可传入 `-Encoding gb18030`。报告使用 CSV 逻辑记录号，解析器会略过纯空行。
- XLSX 可读取内联文字、共享字符串和普通数值。多工作表时用 `-Sheet` 指定名称。报告使用 Excel 行号。旧版 XLS 请先另存为 XLSX 或 CSV。
- 带前导零的值在 Excel 中请存为文本，例如 `08` 和 `001`。映射列中的公式、错误值、带显示格式的数字或控制字符会触发校验错误。需要显示值时先在数据副本里把对应列转为文字。
- 映射列默认必填。启用 `-GroupByTable` 后，所选桌号列允许留空。默认识别映射目标 `table_no` 或既有桌号别名，如果有歧义，可通过 `-TableField` 指定已映射的表头。整条空记录可跳过，非空记录中的空字段会停止批处理。未映射列计入报告的 `ignoredHeaders`。
