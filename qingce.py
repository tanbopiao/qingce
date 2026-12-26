#!/usr/bin/env python3
"""青册 qingce：XLSX 引用级解析 MCP——表册入档，格格可溯。

复刻自 knowledgestack/excel-parser（MIT）的核心支柱：把工作簿解析成
结构化、可审计的表示，每个元素都能溯源到精确的表内坐标（如 A1），
并附稳定的工作簿内容哈希；相同输入字节产出逐字节一致的输出。
上游用 openpyxl＋pydantic＋lxml 做全量工作流；本工程改走纯标准库
路线：zipfile＋xml.etree 直拆 OOXML，零依赖、零外联、单文件。

三步上手：
  python qingce.py serve             # stdio MCP 服务
  python qingce.py parse 表册.xlsx   # 全簿解析成引用级 JSON
  python qingce.py demo              # 内置样例演示建册→拆册→溯源
"""

import argparse
import hashlib
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

VERSION = "0.1.0"

NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
NS_PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"

_CELL_REF = re.compile(r"^([A-Z]+)([0-9]+)$")


# ---------------------------------------------------------------- 坐标工具

def _col_to_index(letters):
    """列字母转 0 基序号：A→0，Z→25，AA→26。"""
    index = 0
    for ch in letters:
        if not ("A" <= ch <= "Z"):
            raise ValueError("非法列字母：{}".format(letters))
        index = index * 26 + (ord(ch) - ord("A") + 1)
    return index - 1


def _index_to_col(index):
    """0 基列序号转字母：0→A，26→AA。"""
    letters = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(ord("A") + rem) + letters
    return letters


def split_ref(ref):
    """拆单元格引用，返回 (row, col)（均 1 基）；非法引用抛 ValueError。"""
    m = _CELL_REF.match(ref or "")
    if not m:
        raise ValueError("非法单元格引用：{}".format(ref))
    return int(m.group(2)), _col_to_index(m.group(1)) + 1


def make_ref(row, col):
    """1 基行列号转单元格引用：1,1→A1。"""
    if row < 1 or col < 1:
        raise ValueError("行列号须从 1 起：{} {}".format(row, col))
    return "{}{}".format(_index_to_col(col - 1), row)


def parse_range(text):
    """解析 A1:C10 形式范围，返回 (r1, c1, r2, c2)；支持单格与反向区间。"""
    if not isinstance(text, str) or not text.strip():
        raise ValueError("范围须为 A1:C10 形式字符串")
    parts = text.strip().split(":")
    if len(parts) not in (1, 2):
        raise ValueError("范围须为 A1:C10 形式：{}".format(text))
    r1, c1 = split_ref(parts[0])
    r2, c2 = split_ref(parts[1]) if len(parts) == 2 else (r1, c1)
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


# ---------------------------------------------------------------- OOXML 直拆

def _scalar_number(text):
    value = float(text)
    return int(value) if value.is_integer() else value


def _shared_strings(data):
    """解析 sharedStrings.xml，返回字符串列表；富文本 si 内多段 t 拼接。"""
    if not data:
        return []
    strings = []
    for si in ET.fromstring(data).iter(NS_MAIN + "si"):
        strings.append("".join(t.text or "" for t in si.iter(NS_MAIN + "t")))
    return strings


def _workbook_sheets(data):
    """解析 workbook.xml，按序返回 [(name, rId)]。"""
    root = ET.fromstring(data)
    return [(s.get("name"), s.get(NS_REL + "id"))
            for s in root.iter(NS_MAIN + "sheet")]


def _sheet_paths(data):
    """解析 workbook.xml.rels，返回 {rId: zip 内路径}。"""
    root = ET.fromstring(data)
    paths = {}
    for rel in root.iter(NS_PKG_REL + "Relationship"):
        target = rel.get("Target") or ""
        paths[rel.get("Id")] = "xl/" + target.lstrip("/") if not target.startswith("xl/") else target
    return paths


def _parse_sheet(name, data, shared):
    """解析单张工作表 XML，返回引用级条目。"""
    root = ET.fromstring(data)
    dim = root.find(NS_MAIN + "dimension")
    cells, merges, formulas = {}, [], []
    for row_el in root.iter(NS_MAIN + "c"):
        ref = row_el.get("r")
        if not ref or not _CELL_REF.match(ref):
            continue
        row, col = split_ref(ref)
        ctype = row_el.get("t") or "n"
        formula_el = row_el.find(NS_MAIN + "f")
        value_el = row_el.find(NS_MAIN + "v")
        inline_el = row_el.find(NS_MAIN + "is")
        raw = value_el.text if value_el is not None else None
        if ctype == "s":  # 共享字符串
            value = shared[int(raw)] if raw is not None else None
        elif ctype == "inlineStr":
            value = "".join(t.text or "" for t in inline_el.iter(NS_MAIN + "t")) if inline_el is not None else None
        elif ctype == "b":
            value = raw == "1" if raw is not None else None
        elif ctype == "e":  # 错误值（#DIV/0! 等）原样保留
            value = raw
        elif raw is not None:
            value = _scalar_number(raw)
        else:
            value = None
        entry = {"ref": ref, "row": row, "col": col, "type": ctype, "value": value}
        if formula_el is not None and formula_el.text:
            entry["formula"] = formula_el.text
            formulas.append({"ref": ref, "formula": formula_el.text})
        cells[ref] = entry
    for merge in root.iter(NS_MAIN + "mergeCell"):
        merges.append(merge.get("ref"))
    return {"name": name, "dimension": dim.get("ref") if dim is not None else None,
            "cell_count": len(cells), "merges": merges,
            "cells": cells, "formulas": formulas}


def parse_workbook(path):
    """拆册：XLSX 文件路径 → 引用级 JSON（可溯源坐标＋内容哈希）。

    返回 {source, workbook_hash, sheet_count, sheets: [...]}；sheets 内
    cells 以 A1 形式引用为键，每格含 ref/row/col/type/value，公式另存
    formula 字段并汇总在 formulas。相同输入字节哈希与输出逐字节一致。
    """
    if not isinstance(path, str) or not path:
        raise ValueError("path 必须是非空字符串")
    if not os.path.exists(path):
        raise ValueError("文件不存在：{}".format(path))
    with open(path, "rb") as f:
        raw = f.read()
    try:
        archive = zipfile.ZipFile(__import__("io").BytesIO(raw))
    except zipfile.BadZipFile:
        raise ValueError("不是有效的 XLSX（OOXML）压缩包：{}".format(path))
    with archive:
        names = set(archive.namelist())
        if "xl/workbook.xml" not in names:
            raise ValueError("缺少 xl/workbook.xml，不是标准 XLSX")
        workbook_hash = "sha256:" + hashlib.sha256(raw).hexdigest()
        shared = _shared_strings(archive.read("xl/sharedStrings.xml") if "xl/sharedStrings.xml" in names else b"")
        sheets_decl = _workbook_sheets(archive.read("xl/workbook.xml"))
        rels = _sheet_paths(archive.read("xl/_rels/workbook.xml.rels") if "xl/_rels/workbook.xml.rels" in names else b"")
        sheets = []
        for name, rid in sheets_decl:
            target = rels.get(rid)
            if not target or target not in names:
                continue
            sheets.append(_parse_sheet(name, archive.read(target), shared))
    return {"source": path, "workbook_hash": workbook_hash,
            "sheet_count": len(sheets), "sheets": sheets}


def extract_range(parsed, sheet_name, range_text):
    """从拆册结果中切出范围，返回 {ref: value}，范围外格不出现。"""
    if not isinstance(parsed, dict) or "sheets" not in parsed:
        raise ValueError("parsed 须来自 parse_workbook")
    r1, c1, r2, c2 = parse_range(range_text)
    for sheet in parsed["sheets"]:
        if sheet["name"] == sheet_name:
            out = {}
            for ref, cell in sheet["cells"].items():
                if r1 <= cell["row"] <= r2 and c1 <= cell["col"] <= c2:
                    out[cell["ref"]] = cell["value"]
            return out
    raise ValueError("工作表不存在：{}".format(sheet_name))


# ---------------------------------------------------------------- MCP 工具面

def call_tool(name, args):
    """业务入口：成功返回值，失败回 error dict；未知工具返回 None。"""
    if not name.startswith("qingce_"):
        return None
    op = name[len("qingce_"):]
    args = args or {}
    try:
        if op == "parse":
            return parse_workbook(args.get("path"))
        if op == "sheets":
            parsed = parse_workbook(args.get("path"))
            return {"source": parsed["source"], "workbook_hash": parsed["workbook_hash"],
                    "sheets": [{k: s[k] for k in ("name", "dimension", "cell_count", "merges")}
                               for s in parsed["sheets"]]}
        if op == "range":
            return extract_range(parse_workbook(args.get("path")),
                                 args.get("sheet"), args.get("range"))
        if op == "formulas":
            parsed = parse_workbook(args.get("path"))
            return {"source": parsed["source"],
                    "formulas": {s["name"]: s["formulas"] for s in parsed["sheets"] if s["formulas"]}}
        return None
    except (ValueError, TypeError, KeyError, OSError) as exc:
        return {"error": str(exc)}


def _tool(name, desc, schema):
    return {"name": "qingce_" + name, "description": desc, "inputSchema": schema}


_TOOLS_SCHEMA_PATH = {"type": "object",
                      "properties": {"path": {"type": "string"}}, "required": ["path"]}

TOOLS = [
    _tool("parse", "把 XLSX 工作簿解析成引用级 JSON：每格含 A1 坐标、类型与值，公式与合并单元格另列，附 sha256 内容哈希", _TOOLS_SCHEMA_PATH),
    _tool("sheets", "列出工作簿全部工作表的名称、维度、格数与合并区，附内容哈希", _TOOLS_SCHEMA_PATH),
    _tool("range", "切出指定工作表的单元格范围（如 Sheet1!A1:C10 中传 sheet 与 range），返回 {引用: 值}",
          {"type": "object", "properties": {"path": {"type": "string"}, "sheet": {"type": "string"},
                                             "range": {"type": "string", "description": "A1:C10"}},
           "required": ["path", "sheet", "range"]}),
    _tool("formulas", "列出工作簿全部公式单元格及其 A1 坐标，按工作表分组", _TOOLS_SCHEMA_PATH),
]


# ---------------------------------------------------------------- MCP stdio

def mcp_result(req_id, value, is_error=False):
    out = {"jsonrpc": "2.0", "id": req_id,
           "result": {"content": [{"type": "text", "text": json.dumps(value, ensure_ascii=False)}]}}
    if is_error:
        out["result"]["isError"] = True
    return out


def mcp_error(req_id, code, message):
    return {"jsonrpc": "2.0", "id": req_id, "error": {"code": code, "message": message}}


def serve():
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except ValueError:
            sys.stdout.write(json.dumps(mcp_error(None, -32700, "Parse error")) + "\n")
            sys.stdout.flush()
            continue
        if not isinstance(req, dict) or req.get("method") is None:
            continue
        req_id = req.get("id")
        method = req["method"]
        params = req.get("params") or {}
        if method == "initialize":
            result = {
                "protocolVersion": params.get("protocolVersion", "2024-11-05"),
                "capabilities": {"tools": {}},
                "serverInfo": {"name": "qingce", "version": VERSION},
            }
            sys.stdout.write(json.dumps({"jsonrpc": "2.0", "id": req_id, "result": result}) + "\n")
        elif method == "tools/list":
            sys.stdout.write(json.dumps({"jsonrpc": "2.0", "id": req_id, "result": {"tools": TOOLS}}) + "\n")
        elif method == "tools/call":
            name = params.get("name", "")
            value = call_tool(name, params.get("arguments"))
            if value is None:
                sys.stdout.write(json.dumps(mcp_error(req_id, -32603, "Unknown tool: {}".format(name))) + "\n")
            else:
                is_err = isinstance(value, dict) and "error" in value
                sys.stdout.write(json.dumps(mcp_result(req_id, value, is_error=is_err)) + "\n")
        else:
            if req_id is not None:
                sys.stdout.write(json.dumps(mcp_error(req_id, -32601, "Method not found: {}".format(method))) + "\n")
        sys.stdout.flush()
    return 0


# ---------------------------------------------------------------- CLI 与样例

def build_sample(path):
    """在临时目录现场生成最小样例工作簿（纯标准库写 OOXML），返回路径。"""
    content_types = ("<?xml version='1.0' encoding='UTF-8'?>"
                     "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>"
                     "<Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/>"
                     "<Default Extension='xml' ContentType='application/xml'/>"
                     "<Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/>"
                     "<Override PartName='/xl/worksheets/sheet1.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>"
                     "<Override PartName='/xl/sharedStrings.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml'/>"
                     "</Types>")
    root_rels = ("<?xml version='1.0' encoding='UTF-8'?>"
                 "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>"
                 "<Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='xl/workbook.xml'/>"
                 "</Relationships>")
    workbook = ("<?xml version='1.0' encoding='UTF-8'?>"
                "<workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main' "
                "xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'>"
                "<sheets><sheet name='账目' sheetId='1' r:id='rId1'/></sheets></workbook>")
    wb_rels = ("<?xml version='1.0' encoding='UTF-8'?>"
               "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>"
               "<Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet1.xml'/>"
               "<Relationship Id='rId2' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings' Target='sharedStrings.xml'/>"
               "</Relationships>")
    shared = ("<?xml version='1.0' encoding='UTF-8'?>"
              "<sst xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main' count='3' uniqueCount='3'>"
              "<si><t>科目</t></si><si><t>金额</t></si><si><t>差旅费</t></si></sst>")
    sheet = ("<?xml version='1.0' encoding='UTF-8'?>"
             "<worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>"
             "<dimension ref='A1:C4'/>"
             "<sheetData>"
             "<row r='1'><c r='A1' t='s'><v>0</v></c><c r='B1' t='s'><v>1</v></c></row>"
             "<row r='2'><c r='A2' t='s'><v>2</v></c><c r='B2'><v>3200</v></c>"
             "<c r='C2'><f>B2*0.1</f><v>320</v></c></row>"
             "<row r='3'><c r='A3' t='inlineStr'><is><t>备注</t></is></c><c r='B3' t='b'><v>1</v></c></row>"
             "</sheetData>"
             "<mergeCells count='1'><mergeCell ref='A3:B3'/></mergeCells>"
             "</worksheet>")
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/sharedStrings.xml", shared)
        zf.writestr("xl/worksheets/sheet1.xml", sheet)
    return path


def cmd_demo(args):
    path = "/tmp/qingce-sample.xlsx"
    build_sample(path)
    parsed = parse_workbook(path)
    print(json.dumps({"sample_file": path, "workbook_hash": parsed["workbook_hash"],
                      "sheet_count": parsed["sheet_count"],
                      "sheets": [{k: s[k] for k in ("name", "dimension", "cell_count", "merges")}
                                 for s in parsed["sheets"]],
                      "range_A1_C2": extract_range(parsed, "账目", "A1:C2"),
                      "formulas": parsed["sheets"][0]["formulas"]},
                     ensure_ascii=False, indent=1))
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="qingce", description="青册：XLSX 引用级解析 MCP——格格可溯＋内容哈希（excel-parser 轻量化复刻）")
    parser.add_argument("--version", action="version", version="qingce " + VERSION)
    sub = parser.add_subparsers(dest="command")
    sub.add_parser("serve", help="启动 stdio MCP 服务")
    p_parse = sub.add_parser("parse", help="全簿解析成引用级 JSON")
    p_parse.add_argument("path")
    sub.add_parser("demo", help="内置样例演示建册→拆册→溯源")
    sub.add_parser("list", help="列出全部 MCP 工具")
    args = parser.parse_args(argv)
    if args.command == "serve":
        return serve()
    if args.command == "demo":
        return cmd_demo([])
    if args.command == "list":
        for t in TOOLS:
            print(t["name"])
        return 0
    if args.command == "parse":
        print(json.dumps(parse_workbook(args.path), ensure_ascii=False, indent=1))
        return 0
    parser.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
