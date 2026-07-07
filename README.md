# Claude Memory Exporter

[中文](README.md) | [English](README_EN.md)

在你导出Claude所有数据之后，您可以使用这个工具把记忆转成 Excel 方便你查看和复制过往的历史记录。

目前以 Excel 导出做为示例，如果你想改成其他的格式，也可以使用你的其他AI工具帮忙！

把 Claude 数据导出包转换成一个可搜索、可筛选的 Excel 工作簿，方便查看历史会话、记忆、项目、Design Chats、附件/文件元数据和原始 JSON 结构。

这个工具不需要 Codex、不需要 AI 工具、不需要安装第三方 Python 包。只要本机有 Python 3，就可以运行。

## 适合谁

- 想从 Claude 导出的 `conversations.json` 里查找历史对话的人
- 想把 Claude 的记忆、项目、设计聊天整理成 Excel 的人
- 想把 Claude 导出包迁移、备份、审计或上传给其他 AI 辅助分析的人
- 想写教程，让普通用户下载 Claude 导出 zip 后一键转 Excel 的人

## Claude 导出包里通常有什么

Claude 数据导出 zip 解压后通常包含：

- `conversations.json`：最核心的普通聊天记录
- `memories.json`：Claude 记忆，包括账号记忆和项目记忆
- `users.json`：账号信息
- `projects/*.json`：Claude 项目配置、项目说明、项目文档
- `design_chats/*.json`：Claude 设计聊天记录

其中 `conversations.json` 通常最大，也最重要。

## 快速开始

把 Claude 导出的 zip 和本项目的 `claude_export_to_excel.py` 放在同一个文件夹里，然后运行：

```bash
python claude_export_to_excel.py your-claude-export.zip -o claude_export.xlsx
```

也可以对已经解压出来的目录运行：

```bash
python claude_export_to_excel.py ./your-claude-export-folder -o claude_export.xlsx
```

运行完成后，会生成：

```text
claude_export.xlsx
```

用 Excel、WPS、LibreOffice Calc 都可以打开。

## Excel 里包含哪些 Sheet

生成的 Excel 会尽量把 Claude 导出的主要信息结构化：

| Sheet | 内容 |
|---|---|
| `README` | 本次转换的统计信息 |
| `Conversations` | 普通会话索引：标题、UUID、时间、消息数、summary |
| `Conversation Messages` | 普通聊天消息，一行一个消息分块 |
| `Message Content Parts` | `content[]` 里的底层结构，包括 `type`、`flags`、`citations`、part text |
| `Message Attachments` | 普通聊天消息里的 `attachments[]` 元数据 |
| `Message Files` | 普通聊天消息里的 `files[]` 元数据 |
| `Memories` | `memories.json` 里的账号记忆、项目记忆和原始 memory JSON |
| `Projects` | 项目元信息、描述、prompt template、creator、原始 project JSON |
| `Project Docs` | `projects/*.json` 里的项目文档正文 |
| `Design Chats` | design chat 索引、项目、时间、消息数、原始 design chat JSON |
| `Design Messages` | `design_chats/*.json` 里的每条设计聊天消息 |
| `Design Content Parts` | design message 的 `content[]` 底层结构 |
| `Design Attachments` | design message 的 `attachments[]` 元数据 |
| `Design Files` | design message 的 `files[]` 元数据 |
| `Users` | `users.json` 里的账号字段 |
| `Raw JSON Chunks` | 源 JSON 文件按 Excel 单元格长度限制切块后的原文 |

## 是否完整无损

这个脚本的目标是：**尽量完整地把 Claude 导出包放进 Excel，方便检索和审计。**

但仍然要注意：

- Excel 不是 Claude 导出的真正备份格式，原始 zip 仍然应该保留。
- 如果 Claude 导出包里只有附件/文件的元数据，而没有实际二进制文件，本脚本无法凭空恢复附件内容。
- Excel 有行数和单元格长度限制。脚本会把长文本拆块，但极端巨大的导出包仍可能超过 Excel 的行数上限。
- `Raw JSON Chunks` 是为了审计和回查，不适合人工逐行阅读。

## 查看 conversations.json 的另一种方式

如果你只是想把最核心的 `conversations.json` 变成更容易用文本编辑器查看的格式，可以运行：

```bash
python -m json.tool conversations.json > pretty.json
```

这会把压缩在一行或少量行里的 JSON 格式化成带缩进的版本。

优点：

- 不需要安装任何包
- 适合用 VS Code、Notepad++ 等编辑器查看
- 保留完整 JSON 结构

缺点：

- 文件会明显变大，通常可能变成原来的 2 倍以上
- 大文件打开会更慢
- 不适合普通用户筛选、排序、按时间查找

所以：

- 想保留原始结构：用 `python -m json.tool`
- 想搜索、筛选、排序、给普通人查看：用本项目转 Excel

## 隐私提醒

Claude 导出包里可能包含：

- 个人邮箱、手机号、身份信息
- 公司项目、客户资料、合同、方案
- API key、服务器地址、内部链接
- 投资、财务、健康等敏感对话

## 常见问题

### 这个脚本需要联网吗？

不需要。

### Excel 能替代原始 zip 吗？

不建议。Excel 适合查看、筛选、检索；原始 zip 才是最可靠的备份。

### 能用来抽取任意对话记忆吗？

可以辅助抽取。你可以在 Excel 里按关键词、时间、标题、sender、UUID 筛选，找到相关对话和记忆。对于长文本，查看相同 message 的多个 chunk 行即可拼回完整内容。
