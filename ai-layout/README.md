# Illustrator 批量排版 V1.0.1

从 Excel 或 CSV 为 Illustrator 模板生成独立画板。输入一条有效记录，输出一张可编辑的新画板。AI 文件和执行报告写到同一目录。

## 安装与 Codex 调用

将此目录放在 Windows 用户目录 `%USERPROFILE%\.agents\skills\ai-layout`，或在指定工作区的 `.agents\skills\ai-layout` 安装一份。打开新的 Codex 会话，在 `/skills` 中找 `ai-layout`，也可输入 `$ai-layout`。参见 [Codex 技能发现位置](https://learn.chatgpt.com/docs/build-skills?translationFallback=zh-Hans)。

1. 在 Illustrator 2022 中打开并保存 AI 模板，切换到要复制的画板。
2. 在图层面板里给变量文字对象命名，或为整段文字填写占位符。参见 [字段和映射示例](references/field_mapping.md)。
3. 给 Codex 发出请求，例如「用 $ai-layout 将 `E:\工作\来宾.xlsx` 的“名单”页排到 Illustrator 当前模板。每行 5 张，横向间距 10 mm，纵向间距 12 mm，输出到 `E:\工作\来宾_成品.ai`」。

## 命令行调用

从 Skill 目录运行。以下路径按实际文件替换，`-Artboard` 从 0 开始，省略时取活动画板。

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\invoke_batch_layout.ps1 -ValidateOnly -Data .\examples\guests.csv

powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\invoke_batch_layout.ps1 `
  -Data 'E:\工作\来宾.xlsx' -Sheet '名单' `
  -Source 'E:\工作\模板.ai' -Output 'E:\工作\来宾_成品.ai' `
  -Artboard 0 -Columns 5 -GapXmm 10 -GapYmm 12
```

目录须提前存在。成功后得到 `来宾_成品.ai` 及 `来宾_成品.layout-report.json`。报告中的画板索引从 0 开始。出错时进程退出码为 1，错误以 JSON 写到标准错误。数据读取使用 Windows PowerShell 5.1 自带的 .NET 组件。

## 按桌号分组

在上面的排版命令追加 `-GroupByTable`。每桌从新行开始，在组内按 `-Columns` 换行。工作簿含多张表时照常指定 `-Sheet`。

自定义映射无法唯一识别桌号时，同时传入 `-TableField '座位'`，该值须为 `-Mapping` 中已映射的原始表头。可用 `-ValidateOnly -GroupByTable -Columns 5` 预览各组人数和预计行数。

## 本机 MCP 兼容性

| 能力 | 用法 |
| --- | --- |
| `illustrator_status({probe:true})` | 验证真实 Illustrator 和 COM 桥接 |
| `list_documents({})`、`get_artboards({})` | 读取活动 AI、保存状态、画板名、活动画板与零基索引 |
| `inspect_document({artboard,deep,limit})` | 必要时诊断对象结构和身份 |
| `batch_operation({steps,continueOnError,background})` | 组合现有 MCP 工具 |
| `duplicate_artboard({index,withArtwork,dx,dy,…})` | 独立工具仅复制完全位于画板内的可编辑图稿，可供诊断 |
| `data_merge_export({rows,folder,format,…})` | 为每行导出 PNG、JPG 或 PDF |
| Windows COM `DoJavaScript` | 副本内的一次性批处理。当前 MCP 未公布通用 JSX 参数 |

运行脚本需要能访问和连接同一桌面会话中的 Illustrator COM。经本机测试，普通受限 shell 可以读数据，直接附加 COM 返回 `0x800401E3`，经 Codex 授权的 shell 可连接。Illustrator MCP 的连接仍独立可用。

具体覆盖范围见 [布局规则](references/layout_rules.md) 和 [测试报告](TEST_REPORT.md)。
