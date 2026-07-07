#!/usr/bin/env python3
"""
Convert a Claude data export zip or extracted folder into an Excel workbook.

This script intentionally uses only the Python standard library so that people
can run it after downloading a Claude export, without installing packages.
"""

from __future__ import annotations

import argparse
import json
import re
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple
from xml.sax.saxutils import escape


MAX_CELL_CHARS = 32000
MAX_SHEET_NAME = 31


def xml_text(value: Any) -> str:
    if value is None:
        return ""
    text = re.sub(r"[\x00-\x08\x0B\x0C\x0E-\x1F]", "", str(value))
    return escape(text, {'"': "&quot;"})


def safe_sheet_name(name: str, used: set[str]) -> str:
    cleaned = re.sub(r"[\\/*?:\[\]]", " ", name).strip() or "Sheet"
    cleaned = cleaned[:MAX_SHEET_NAME]
    candidate = cleaned
    index = 2
    while candidate in used:
        suffix = f" {index}"
        candidate = f"{cleaned[:MAX_SHEET_NAME - len(suffix)]}{suffix}"
        index += 1
    used.add(candidate)
    return candidate


def split_cell_text(value: Any, max_chars: int = MAX_CELL_CHARS) -> List[str]:
    text = "" if value is None else str(value)
    if len(text) <= max_chars:
        return [text]
    return [text[i : i + max_chars] for i in range(0, len(text), max_chars)]


def json_dumps(value: Any) -> str:
    if value is None:
        return ""
    return json.dumps(value, ensure_ascii=False, separators=(",", ":"))


def message_text(message: Dict[str, Any]) -> str:
    if message.get("text"):
        return str(message["text"])
    parts = []
    for part in message.get("content") or []:
        if isinstance(part, dict) and part.get("text"):
            parts.append(str(part["text"]))
    return "\n\n".join(parts)


class ExportSource:
    def __init__(self, input_path: Path):
        self.input_path = input_path
        self._temp_dir: Optional[tempfile.TemporaryDirectory[str]] = None
        if input_path.is_file() and input_path.suffix.lower() == ".zip":
            self._temp_dir = tempfile.TemporaryDirectory()
            with zipfile.ZipFile(input_path, "r") as archive:
                archive.extractall(self._temp_dir.name)
            self.root = Path(self._temp_dir.name)
        elif input_path.is_dir():
            self.root = input_path
        else:
            raise FileNotFoundError(f"Input must be a Claude export .zip or extracted folder: {input_path}")

    def close(self) -> None:
        if self._temp_dir is not None:
            self._temp_dir.cleanup()

    def read_json(self, relative_path: str, default: Any = None) -> Any:
        file_path = self.root / relative_path
        if not file_path.exists():
            return default
        with file_path.open("r", encoding="utf-8-sig") as handle:
            return json.load(handle)

    def read_text(self, relative_path: str) -> Optional[str]:
        file_path = self.root / relative_path
        if not file_path.exists():
            return None
        return file_path.read_text(encoding="utf-8-sig")

    def json_files(self, subdir: str) -> List[Path]:
        folder = self.root / subdir
        if not folder.exists():
            return []
        return sorted(folder.glob("*.json"))

    def source_json_paths(self) -> List[str]:
        paths = []
        for name in ["users.json", "memories.json", "conversations.json"]:
            if (self.root / name).exists():
                paths.append(name)
        for folder in ["projects", "design_chats"]:
            for file_path in self.json_files(folder):
                paths.append(str(file_path.relative_to(self.root)).replace("\\", "/"))
        return paths


class XlsxWriter:
    def __init__(self) -> None:
        self.sheets: List[Tuple[str, List[List[Any]], Optional[Tuple[int, int]]]] = []
        self.used_names: set[str] = set()

    def add_sheet(
        self,
        name: str,
        rows: Iterable[Iterable[Any]],
        freeze: Optional[Tuple[int, int]] = (1, 0),
    ) -> None:
        sheet_name = safe_sheet_name(name, self.used_names)
        materialized = [list(row) for row in rows]
        self.sheets.append((sheet_name, materialized, freeze))

    def save(self, output_path: Path) -> None:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as archive:
            archive.writestr("[Content_Types].xml", self._content_types())
            archive.writestr("_rels/.rels", self._root_rels())
            archive.writestr("docProps/core.xml", self._core_props())
            archive.writestr("docProps/app.xml", self._app_props())
            archive.writestr("xl/workbook.xml", self._workbook())
            archive.writestr("xl/_rels/workbook.xml.rels", self._workbook_rels())
            archive.writestr("xl/styles.xml", self._styles())
            for index, (name, rows, freeze) in enumerate(self.sheets, start=1):
                archive.writestr(f"xl/worksheets/sheet{index}.xml", self._worksheet(rows, freeze))

    def _content_types(self) -> str:
        sheet_overrides = "\n".join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, len(self.sheets) + 1)
        )
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  {sheet_overrides}
</Types>'''

    def _root_rels(self) -> str:
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''

    def _core_props(self) -> str:
        now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>claude_export_to_excel.py</dc:creator>
  <cp:lastModifiedBy>claude_export_to_excel.py</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>
</cp:coreProperties>'''

    def _app_props(self) -> str:
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Python standard library</Application>
</Properties>'''

    def _workbook(self) -> str:
        sheets_xml = "\n".join(
            f'<sheet name="{xml_text(name)}" sheetId="{i}" r:id="rId{i}"/>'
            for i, (name, _, _) in enumerate(self.sheets, start=1)
        )
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    {sheets_xml}
  </sheets>
</workbook>'''

    def _workbook_rels(self) -> str:
        rels = "\n".join(
            f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, len(self.sheets) + 1)
        )
        rels += f'\n<Relationship Id="rId{len(self.sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {rels}
</Relationships>'''

    def _styles(self) -> str:
        return '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="10"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>'''

    def _worksheet(self, rows: List[List[Any]], freeze: Optional[Tuple[int, int]]) -> str:
        max_cols = max((len(row) for row in rows), default=1)
        cols_xml = "\n".join(
            f'<col min="{i}" max="{i}" width="{self._default_width(i)}" customWidth="1"/>'
            for i in range(1, max_cols + 1)
        )
        views_xml = ""
        if freeze:
            row_split, col_split = freeze
            top_left = cell_ref(row_split + 1, col_split + 1)
            pane_attrs = []
            if col_split:
                pane_attrs.append(f'xSplit="{col_split}"')
            if row_split:
                pane_attrs.append(f'ySplit="{row_split}"')
            pane_attrs.append(f'topLeftCell="{top_left}"')
            pane_attrs.append('activePane="bottomLeft"')
            pane_attrs.append('state="frozen"')
            views_xml = f'<sheetViews><sheetView workbookViewId="0"><pane {" ".join(pane_attrs)}/></sheetView></sheetViews>'
        rows_xml = "\n".join(self._row_xml(row_index, row) for row_index, row in enumerate(rows, start=1))
        auto_filter = ""
        if rows and max_cols:
            auto_filter = f'<autoFilter ref="A1:{cell_ref(len(rows), max_cols)}"/>'
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  {views_xml}
  <cols>{cols_xml}</cols>
  <sheetData>{rows_xml}</sheetData>
  {auto_filter}
</worksheet>'''

    def _default_width(self, column_index: int) -> int:
        if column_index in (1, 4, 5, 6, 7):
            return 18
        if column_index in (2, 3):
            return 34
        return 70

    def _row_xml(self, row_index: int, row: List[Any]) -> str:
        cells = "\n".join(
            self._cell_xml(row_index, col_index, value, is_header=(row_index == 1))
            for col_index, value in enumerate(row, start=1)
        )
        return f'<row r="{row_index}">{cells}</row>'

    def _cell_xml(self, row_index: int, col_index: int, value: Any, is_header: bool = False) -> str:
        ref = cell_ref(row_index, col_index)
        style = ' s="1"' if is_header else ""
        if isinstance(value, bool):
            return f'<c r="{ref}" t="b"{style}><v>{1 if value else 0}</v></c>'
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return f'<c r="{ref}"{style}><v>{value}</v></c>'
        return f'<c r="{ref}" t="inlineStr"{style}><is><t xml:space="preserve">{xml_text(value)}</t></is></c>'


def column_letters(column_index: int) -> str:
    letters = ""
    while column_index:
        column_index, remainder = divmod(column_index - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


def cell_ref(row_index: int, column_index: int) -> str:
    return f"{column_letters(column_index)}{row_index}"


def build_workbook(source: ExportSource, output_path: Path) -> Dict[str, int]:
    users = source.read_json("users.json", [])
    conversations = source.read_json("conversations.json", [])
    memories = source.read_json("memories.json", {})

    if isinstance(users, dict) and "value" in users:
        users = users["value"]
    if not isinstance(users, list):
        users = []
    if not isinstance(conversations, list):
        conversations = []
    if not isinstance(memories, dict):
        memories = {}

    projects = []
    for file_path in source.json_files("projects"):
        item = json.loads(file_path.read_text(encoding="utf-8-sig"))
        item["_source_file"] = str(file_path.relative_to(source.root)).replace("\\", "/")
        projects.append(item)

    design_chats = []
    for file_path in source.json_files("design_chats"):
        item = json.loads(file_path.read_text(encoding="utf-8-sig"))
        item["_source_file"] = str(file_path.relative_to(source.root)).replace("\\", "/")
        design_chats.append(item)

    writer = XlsxWriter()

    message_rows, content_rows, attachment_rows, file_rows = extract_conversation_rows(conversations)
    design_message_rows, design_content_rows, design_attachment_rows, design_file_rows = extract_design_rows(design_chats)
    project_rows, project_doc_rows = extract_project_rows(projects)
    raw_rows = extract_raw_json_rows(source)

    writer.add_sheet("README", [
        ["key", "value"],
        ["source", str(source.input_path)],
        ["generated_at", datetime.now(timezone.utc).isoformat()],
        ["conversations", len(conversations)],
        ["conversation_messages", len(message_rows) - 1],
        ["design_chats", len(design_chats)],
        ["design_messages", len(design_message_rows) - 1],
        ["projects", len(projects)],
        ["users", len(users)],
        ["note", "Long text is split across chunk rows instead of being truncated."],
        ["note", "Raw JSON sheets preserve source records for auditing, but Excel is for inspection, not a replacement for the original export zip."],
    ])

    writer.add_sheet("Conversations", extract_conversation_index(conversations))
    writer.add_sheet("Conversation Messages", message_rows)
    writer.add_sheet("Message Content Parts", content_rows)
    writer.add_sheet("Message Attachments", attachment_rows)
    writer.add_sheet("Message Files", file_rows)
    writer.add_sheet("Memories", extract_memory_rows(memories))
    writer.add_sheet("Projects", project_rows)
    writer.add_sheet("Project Docs", project_doc_rows)
    writer.add_sheet("Design Chats", extract_design_index(design_chats))
    writer.add_sheet("Design Messages", design_message_rows)
    writer.add_sheet("Design Content Parts", design_content_rows)
    writer.add_sheet("Design Attachments", design_attachment_rows)
    writer.add_sheet("Design Files", design_file_rows)
    writer.add_sheet("Users", extract_user_rows(users))
    writer.add_sheet("Raw JSON Chunks", raw_rows)

    writer.save(output_path)
    return {
        "conversations": len(conversations),
        "conversation_messages": len(message_rows) - 1,
        "design_chats": len(design_chats),
        "design_messages": len(design_message_rows) - 1,
        "projects": len(projects),
        "project_docs": len(project_doc_rows) - 1,
        "users": len(users),
        "raw_json_chunks": len(raw_rows) - 1,
    }


def extract_conversation_index(conversations: List[Dict[str, Any]]) -> List[List[Any]]:
    rows = [["conversation_no", "uuid", "name", "created_at", "updated_at", "message_count", "summary_chunk_no", "summary"]]
    for index, conversation in enumerate(conversations, start=1):
        summary_chunks = split_cell_text(conversation.get("summary"))
        for chunk_no, chunk in enumerate(summary_chunks, start=1):
            rows.append([
                index,
                conversation.get("uuid", ""),
                conversation.get("name") or "Untitled",
                conversation.get("created_at", ""),
                conversation.get("updated_at", ""),
                len(conversation.get("chat_messages") or []),
                chunk_no,
                chunk,
            ])
    return rows


def extract_conversation_rows(conversations: List[Dict[str, Any]]) -> Tuple[List[List[Any]], List[List[Any]], List[List[Any]], List[List[Any]]]:
    messages = [[
        "conversation_no", "conversation_uuid", "conversation_name", "message_no", "message_uuid",
        "sender", "created_at", "updated_at", "parent_message_uuid", "text_chunk_no", "text",
        "raw_message_json_chunk_no", "raw_message_json",
    ]]
    content_parts = [[
        "conversation_no", "conversation_uuid", "message_no", "message_uuid", "part_no",
        "type", "start_timestamp", "stop_timestamp", "flags_json", "citations_json",
        "text_chunk_no", "text", "raw_part_json",
    ]]
    attachments = [["conversation_no", "message_no", "message_uuid", "attachment_no", "attachment_json"]]
    files = [["conversation_no", "message_no", "message_uuid", "file_no", "file_json"]]

    for conversation_no, conversation in enumerate(conversations, start=1):
        conversation_uuid = conversation.get("uuid", "")
        conversation_name = conversation.get("name") or "Untitled"
        for message_no, message in enumerate(conversation.get("chat_messages") or [], start=1):
            text_chunks = split_cell_text(message_text(message))
            raw_chunks = split_cell_text(json_dumps(message))
            max_chunks = max(len(text_chunks), len(raw_chunks))
            for chunk_index in range(max_chunks):
                messages.append([
                    conversation_no,
                    conversation_uuid,
                    conversation_name,
                    message_no,
                    message.get("uuid", ""),
                    message.get("sender", ""),
                    message.get("created_at", ""),
                    message.get("updated_at", ""),
                    message.get("parent_message_uuid", ""),
                    chunk_index + 1 if chunk_index < len(text_chunks) else "",
                    text_chunks[chunk_index] if chunk_index < len(text_chunks) else "",
                    chunk_index + 1 if chunk_index < len(raw_chunks) else "",
                    raw_chunks[chunk_index] if chunk_index < len(raw_chunks) else "",
                ])

            for part_no, part in enumerate(message.get("content") or [], start=1):
                part_text_chunks = split_cell_text(part.get("text") if isinstance(part, dict) else "")
                for chunk_no, chunk in enumerate(part_text_chunks, start=1):
                    content_parts.append([
                        conversation_no,
                        conversation_uuid,
                        message_no,
                        message.get("uuid", ""),
                        part_no,
                        part.get("type", "") if isinstance(part, dict) else "",
                        part.get("start_timestamp", "") if isinstance(part, dict) else "",
                        part.get("stop_timestamp", "") if isinstance(part, dict) else "",
                        json_dumps(part.get("flags")) if isinstance(part, dict) else "",
                        json_dumps(part.get("citations")) if isinstance(part, dict) else "",
                        chunk_no,
                        chunk,
                        json_dumps(part),
                    ])

            for attachment_no, attachment in enumerate(message.get("attachments") or [], start=1):
                attachments.append([conversation_no, message_no, message.get("uuid", ""), attachment_no, json_dumps(attachment)])
            for file_no, file_item in enumerate(message.get("files") or [], start=1):
                files.append([conversation_no, message_no, message.get("uuid", ""), file_no, json_dumps(file_item)])

    return messages, content_parts, attachments, files


def extract_memory_rows(memories: Dict[str, Any]) -> List[List[Any]]:
    rows = [["section", "key", "chunk_no", "content"]]
    for chunk_no, chunk in enumerate(split_cell_text(memories.get("account_uuid")), start=1):
        rows.append(["account", "account_uuid", chunk_no, chunk])
    for chunk_no, chunk in enumerate(split_cell_text(memories.get("conversations_memory")), start=1):
        rows.append(["account", "conversations_memory", chunk_no, chunk])
    project_memories = memories.get("project_memories") or {}
    if isinstance(project_memories, dict):
        for key, value in project_memories.items():
            for chunk_no, chunk in enumerate(split_cell_text(value), start=1):
                rows.append(["project", key, chunk_no, chunk])
    rows.append(["raw", "memories_json", 1, json_dumps(memories)])
    return rows


def extract_project_rows(projects: List[Dict[str, Any]]) -> Tuple[List[List[Any]], List[List[Any]]]:
    project_rows = [["project_no", "uuid", "name", "created_at", "updated_at", "is_private", "is_starter_project", "description_chunk_no", "description", "prompt_template_chunk_no", "prompt_template", "creator_json", "source_file", "raw_project_json_chunk_no", "raw_project_json"]]
    doc_rows = [["project_no", "project_uuid", "project_name", "doc_no", "doc_uuid", "doc_name", "created_at", "updated_at", "content_chunk_no", "content", "raw_doc_json"]]
    for project_no, project in enumerate(projects, start=1):
        description_chunks = split_cell_text(project.get("description"))
        prompt_chunks = split_cell_text(project.get("prompt_template"))
        raw_chunks = split_cell_text(json_dumps(project))
        max_chunks = max(len(description_chunks), len(prompt_chunks), len(raw_chunks))
        for chunk_index in range(max_chunks):
            project_rows.append([
                project_no,
                project.get("uuid", ""),
                project.get("name", ""),
                project.get("created_at", ""),
                project.get("updated_at", ""),
                project.get("is_private", ""),
                project.get("is_starter_project", ""),
                chunk_index + 1 if chunk_index < len(description_chunks) else "",
                description_chunks[chunk_index] if chunk_index < len(description_chunks) else "",
                chunk_index + 1 if chunk_index < len(prompt_chunks) else "",
                prompt_chunks[chunk_index] if chunk_index < len(prompt_chunks) else "",
                json_dumps(project.get("creator")),
                project.get("_source_file", ""),
                chunk_index + 1 if chunk_index < len(raw_chunks) else "",
                raw_chunks[chunk_index] if chunk_index < len(raw_chunks) else "",
            ])
        for doc_no, doc in enumerate(project.get("docs") or [], start=1):
            content_chunks = split_cell_text(doc.get("content") if isinstance(doc, dict) else json_dumps(doc))
            for chunk_no, chunk in enumerate(content_chunks, start=1):
                doc_rows.append([
                    project_no,
                    project.get("uuid", ""),
                    project.get("name", ""),
                    doc_no,
                    doc.get("uuid", "") if isinstance(doc, dict) else "",
                    doc.get("name", "") if isinstance(doc, dict) else "",
                    doc.get("created_at", "") if isinstance(doc, dict) else "",
                    doc.get("updated_at", "") if isinstance(doc, dict) else "",
                    chunk_no,
                    chunk,
                    json_dumps(doc),
                ])
    return project_rows, doc_rows


def extract_design_index(design_chats: List[Dict[str, Any]]) -> List[List[Any]]:
    rows = [["design_chat_no", "uuid", "title", "project_name", "project_uuid", "created_at", "updated_at", "message_count", "source_file", "raw_design_chat_json_chunk_no", "raw_design_chat_json"]]
    for chat_no, chat in enumerate(design_chats, start=1):
        project = chat.get("project") or {}
        raw_chunks = split_cell_text(json_dumps(chat))
        for chunk_no, chunk in enumerate(raw_chunks, start=1):
            rows.append([
                chat_no,
                chat.get("uuid", ""),
                chat.get("title", ""),
                project.get("name", "") if isinstance(project, dict) else "",
                project.get("uuid", "") if isinstance(project, dict) else "",
                chat.get("created_at", ""),
                chat.get("updated_at", ""),
                len(chat.get("messages") or []),
                chat.get("_source_file", ""),
                chunk_no,
                chunk,
            ])
    return rows


def extract_design_rows(design_chats: List[Dict[str, Any]]) -> Tuple[List[List[Any]], List[List[Any]], List[List[Any]], List[List[Any]]]:
    messages = [["design_chat_no", "design_chat_uuid", "project_name", "message_no", "message_uuid", "sender", "created_at", "updated_at", "text_chunk_no", "text", "raw_message_json_chunk_no", "raw_message_json"]]
    content_parts = [["design_chat_no", "message_no", "message_uuid", "part_no", "type", "flags_json", "citations_json", "text_chunk_no", "text", "raw_part_json"]]
    attachments = [["design_chat_no", "message_no", "message_uuid", "attachment_no", "attachment_json"]]
    files = [["design_chat_no", "message_no", "message_uuid", "file_no", "file_json"]]
    for chat_no, chat in enumerate(design_chats, start=1):
        project = chat.get("project") or {}
        project_name = project.get("name", "") if isinstance(project, dict) else ""
        for message_no, message in enumerate(chat.get("messages") or [], start=1):
            text_chunks = split_cell_text(message_text(message))
            raw_chunks = split_cell_text(json_dumps(message))
            max_chunks = max(len(text_chunks), len(raw_chunks))
            for chunk_index in range(max_chunks):
                messages.append([
                    chat_no,
                    chat.get("uuid", ""),
                    project_name,
                    message_no,
                    message.get("uuid", ""),
                    message.get("sender", ""),
                    message.get("created_at", ""),
                    message.get("updated_at", ""),
                    chunk_index + 1 if chunk_index < len(text_chunks) else "",
                    text_chunks[chunk_index] if chunk_index < len(text_chunks) else "",
                    chunk_index + 1 if chunk_index < len(raw_chunks) else "",
                    raw_chunks[chunk_index] if chunk_index < len(raw_chunks) else "",
                ])
            for part_no, part in enumerate(message.get("content") or [], start=1):
                part_text_chunks = split_cell_text(part.get("text") if isinstance(part, dict) else "")
                for chunk_no, chunk in enumerate(part_text_chunks, start=1):
                    content_parts.append([
                        chat_no,
                        message_no,
                        message.get("uuid", ""),
                        part_no,
                        part.get("type", "") if isinstance(part, dict) else "",
                        json_dumps(part.get("flags")) if isinstance(part, dict) else "",
                        json_dumps(part.get("citations")) if isinstance(part, dict) else "",
                        chunk_no,
                        chunk,
                        json_dumps(part),
                    ])
            for attachment_no, attachment in enumerate(message.get("attachments") or [], start=1):
                attachments.append([chat_no, message_no, message.get("uuid", ""), attachment_no, json_dumps(attachment)])
            for file_no, file_item in enumerate(message.get("files") or [], start=1):
                files.append([chat_no, message_no, message.get("uuid", ""), file_no, json_dumps(file_item)])
    return messages, content_parts, attachments, files


def extract_user_rows(users: List[Dict[str, Any]]) -> List[List[Any]]:
    keys = sorted({key for user in users for key in user.keys()})
    if not keys:
        keys = ["uuid", "full_name", "email_address", "verified_phone_number"]
    return [keys] + [[user.get(key, "") for key in keys] for user in users]


def extract_raw_json_rows(source: ExportSource) -> List[List[Any]]:
    rows = [["source_file", "chunk_no", "json_text"]]
    for relative_path in source.source_json_paths():
        text = source.read_text(relative_path)
        if text is None:
            continue
        for chunk_no, chunk in enumerate(split_cell_text(text), start=1):
            rows.append([relative_path, chunk_no, chunk])
    return rows


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Convert Claude export zip/folder to an Excel workbook.")
    parser.add_argument("input", help="Path to Claude export .zip or extracted folder")
    parser.add_argument("-o", "--output", default="claude_export.xlsx", help="Output .xlsx path")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    source = ExportSource(Path(args.input).expanduser().resolve())
    try:
        stats = build_workbook(source, Path(args.output).expanduser().resolve())
    finally:
        source.close()
    print(f"Wrote: {Path(args.output).expanduser().resolve()}")
    for key, value in stats.items():
        print(f"{key}: {value}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
