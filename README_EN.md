# Claude Memory Exporter

[中文](README.md) | [English](README_EN.md)

After exporting all your Claude data, you can use this tool to convert the export into an Excel workbook, making it easier to inspect, search, filter, and copy your historical conversations and memories.

The current example exports to Excel. If you want another format, you can adapt the script or use other AI/code tools to modify it.

This tool converts a Claude data export package into a searchable and filterable Excel workbook, covering conversations, memories, projects, Design Chats, attachment/file metadata, and raw JSON chunks.

It does not require Codex, any AI tool, or third-party Python packages. You only need Python 3.

## Who Is This For

- People who want to search historical conversations from Claude's `conversations.json`
- People who want to organize Claude memories, projects, and Design Chats into Excel
- People who want to migrate, back up, audit, or analyze Claude export data
- People writing tutorials for users who want a simple zip-to-Excel workflow

## What Is Usually Inside A Claude Export

After extracting a Claude data export zip, you will usually see:

- `conversations.json`: the main conversation history
- `memories.json`: Claude memory, including account-level and project-level memory
- `users.json`: account information
- `projects/*.json`: Claude project configuration, project descriptions, and project docs
- `design_chats/*.json`: Claude Design Chat records

Among these files, `conversations.json` is usually the largest and most important one.

## Quick Start

Put your Claude export zip and `claude_export_to_excel.py` in the same folder, then run:

```bash
python claude_export_to_excel.py your-claude-export.zip -o claude_export.xlsx
```

You can also run it against an extracted export folder:

```bash
python claude_export_to_excel.py ./your-claude-export-folder -o claude_export.xlsx
```

After the script finishes, it will generate:

```text
claude_export.xlsx
```

You can open it with Excel, WPS, LibreOffice Calc, or other spreadsheet tools.

## What Sheets Are Included

The generated Excel workbook structures the main Claude export data into multiple sheets:

| Sheet | Content |
|---|---|
| `README` | Conversion summary and statistics |
| `Conversations` | Conversation index: title, UUID, timestamps, message count, summary |
| `Conversation Messages` | Regular Claude messages, split into chunks when needed |
| `Message Content Parts` | Low-level `content[]` records, including `type`, `flags`, `citations`, and part text |
| `Message Attachments` | Metadata from regular message `attachments[]` |
| `Message Files` | Metadata from regular message `files[]` |
| `Memories` | Account memory, project memory, and raw memory JSON |
| `Projects` | Project metadata, descriptions, prompt templates, creator info, and raw project JSON |
| `Project Docs` | Project document contents from `projects/*.json` |
| `Design Chats` | Design Chat index, project info, timestamps, message count, and raw Design Chat JSON |
| `Design Messages` | Individual messages from `design_chats/*.json` |
| `Design Content Parts` | Low-level `content[]` records from Design Chat messages |
| `Design Attachments` | Metadata from Design Chat `attachments[]` |
| `Design Files` | Metadata from Design Chat `files[]` |
| `Users` | Account fields from `users.json` |
| `Raw JSON Chunks` | Source JSON text split into Excel-safe chunks |

## Is It Lossless

The goal of this script is to preserve as much Claude export data as practical inside an Excel workbook for searching and auditing.

Important notes:

- Excel is not a replacement for the original Claude export zip. Keep the original zip as your real backup.
- If the Claude export only contains attachment or file metadata, this script cannot recover the actual binary attachment content.
- Excel has row-count and cell-length limits. The script splits long text into chunks, but extremely large exports may still exceed Excel limits.
- `Raw JSON Chunks` is included for auditing and lookup, not for comfortable manual reading.

## Another Way To Inspect conversations.json

If you only want to make the core `conversations.json` easier to read in a text editor, you can run:

```bash
python -m json.tool conversations.json > pretty.json
```

This formats compact JSON into an indented version.

Pros:

- No extra packages required
- Good for viewing in VS Code, Notepad++, or similar editors
- Preserves the full JSON structure

Cons:

- The file becomes much larger, often more than twice the original size
- Large files open more slowly
- Not convenient for filtering, sorting, or browsing by date

In short:

- Use `python -m json.tool` if you want to preserve and inspect raw JSON structure.
- Use this project if you want searchable, filterable Excel output.

## Privacy Warning

Claude exports may contain sensitive information, including:

- Email addresses, phone numbers, and identity information
- Company projects, customer data, contracts, and proposals
- API keys, server addresses, and internal links
- Investment, finance, health, or other private conversations

Do not commit your own Claude export files or generated Excel files to a public repository.

## FAQ

### Does this script require internet access?

No.

### Does this script require openpyxl or pandas?

No. It uses only the Python standard library.

### Can it read the Claude export zip directly?

Yes. It can read either the original Claude export zip or an extracted folder.

### Can Excel replace the original export zip?

No. Excel is useful for inspection, filtering, and searching. The original zip is still the most reliable backup.

### Can this help extract arbitrary conversation memories?

Yes. You can filter by keyword, timestamp, title, sender, or UUID in Excel. For long text, inspect rows with the same message ID and consecutive chunk numbers to reconstruct the full content.
