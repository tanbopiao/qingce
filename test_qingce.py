#!/usr/bin/env python3
"""青册 qingce 红蓝自攻：MCP 子进程往返 + CLI 冒烟 + 业务边界 + 真实演算。"""

import json
import os
import subprocess
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import qingce  # noqa: E402

PASS, FAIL = [], []


def check(name, cond, detail=""):
    (PASS if cond else FAIL).append(name)
    print("  {} {}{}".format("✓" if cond else "✗", name, ("  <- " + str(detail)) if detail and not cond else ""))


def make_xlsx(path, sheets, shared=(), extra_parts=None, with_shared_part=True):
    """现场生成最小 XLSX：sheets 为 [(名称, sheet_xml)]，shared 为共享字符串。"""
    ct = ["<?xml version='1.0'?><Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>",
          "<Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/>",
          "<Default Extension='xml' ContentType='application/xml'/>",
          "<Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/>"]
    wb_sheets = "".join(
        "<sheet name='{}' sheetId='{}' r:id='rId{}'/>".format(name, i + 1, i + 1)
        for i, (name, _) in enumerate(sheets))
    workbook = ("<?xml version='1.0'?><workbook xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main' "
                "xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'>"
                "<sheets>{}</sheets></workbook>".format(wb_sheets))
    wb_rels = ["<?xml version='1.0'?><Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>"]
    for i in range(1, len(sheets) + 1):
        wb_rels.append("<Relationship Id='rId{}' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet' Target='worksheets/sheet{}.xml'/>".format(i, i))
    if with_shared_part:
        wb_rels.append("<Relationship Id='rIdSS' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings' Target='sharedStrings.xml'/>")
    wb_rels.append("</Relationships>")
    for i in range(1, len(sheets) + 1):
        ct.append("<Override PartName='/xl/worksheets/sheet{}.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/>".format(i))
    if with_shared_part:
        ct.append("<Override PartName='/xl/sharedStrings.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml'/>")
    ct.append("</Types>")
    sst = ("<?xml version='1.0'?><sst xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>"
           + "".join("<si><t>{}</t></si>".format(s) for s in shared) + "</sst>") if with_shared_part else None
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("[Content_Types].xml", "".join(ct))
        zf.writestr("_rels/.rels", "<?xml version='1.0'?><Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='xl/workbook.xml'/></Relationships>")
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", "".join(wb_rels))
        if with_shared_part:
            zf.writestr("xl/sharedStrings.xml", sst)
        for i, (_, xml) in enumerate(sheets, 1):
            zf.writestr("xl/worksheets/sheet{}.xml".format(i), xml)
        for name, data in (extra_parts or {}).items():
            zf.writestr(name, data)
    return path


SHEET1 = ("<?xml version='1.0'?><worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>"
          "<dimension ref='A1:C3'/>"
          "<sheetData>"
          "<row r='1'><c r='A1' t='s'><v>0</v></c><c r='B1' t='s'><v>1</v></c></row>"
          "<row r='2'><c r='A2' t='s'><v>2</v></c><c r='B2'><v>42</v></c>"
          "<c r='C2'><f>A2&amp;\"!\"</f><v>0</v></c></row>"
          "<row r='3'><c r='A3' t='inlineStr'><is><r><t>富</t></r><r><t>文本</t></r></is></c>"
          "<c r='B3' t='b'><v>1</v></c><c r='C3' t='e'><v>#DIV/0!</v></c></row>"
          "</sheetData>"
          "<mergeCells count='1'><mergeCell ref='A1:B1'/></mergeCells>"
          "</worksheet>")
SHEET2 = ("<?xml version='1.0'?><worksheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>"
          "<dimension ref='A1:A2'/><sheetData>"
          "<row r='1'><c r='A1'><v>3.5</v></c></row>"
          "<row r='2'><c r='A2'><v>2.0</v></c></row></sheetData></worksheet>")


# ---------------------------------------------------------- 1. 业务层

def test_business(tmp):
    print("[1] 业务层")
    path = make_xlsx(os.path.join(tmp, "a.xlsx"),
                     [("账目", SHEET1), ("汇总", SHEET2)], shared=["科目", "金额", "差旅费"])
    parsed = qingce.parse_workbook(path)
    check("双表入册", parsed["sheet_count"] == 2 and [s["name"] for s in parsed["sheets"]] == ["账目", "汇总"], parsed["sheet_count"])
    check("哈希带前缀", parsed["workbook_hash"].startswith("sha256:"))
    s1 = parsed["sheets"][0]
    check("维度读出", s1["dimension"] == "A1:C3", s1["dimension"])
    check("合并区读出", s1["merges"] == ["A1:B1"], s1["merges"])
    check("共享字符串取回", s1["cells"]["A1"]["value"] == "科目", s1["cells"]["A1"])
    check("整型数值", s1["cells"]["B2"]["value"] == 42 and isinstance(s1["cells"]["B2"]["value"], int))
    check("浮点数值", parsed["sheets"][1]["cells"]["A1"]["value"] == 3.5)
    check("整值浮点归整", parsed["sheets"][1]["cells"]["A2"]["value"] == 2 and isinstance(parsed["sheets"][1]["cells"]["A2"]["value"], int))
    check("布尔读出", s1["cells"]["B3"]["value"] is True)
    check("错误值原样", s1["cells"]["C3"]["value"] == "#DIV/0!")
    check("富文本拼接", s1["cells"]["A3"]["value"] == "富文本", s1["cells"]["A3"])
    check("内联串类型标记", s1["cells"]["A3"]["type"] == "inlineStr")
    check("公式捕获", s1["cells"]["C2"]["formula"] == "A2&\"!\"", s1["cells"]["C2"])
    check("公式汇总带引用", s1["formulas"] == [{"ref": "C2", "formula": "A2&\"!\""}])
    check("坐标可溯", s1["cells"]["B2"]["row"] == 2 and s1["cells"]["B2"]["col"] == 2)
    rng = qingce.extract_range(parsed, "账目", "A1:B2")
    check("范围切片", rng == {"A1": "科目", "B1": "金额", "A2": "差旅费", "B2": 42}, rng)
    check("范围外不出现", "C2" not in rng)
    rev = qingce.extract_range(parsed, "账目", "B2:A1")
    check("反向区间归一", set(rev) == {"A1", "B1", "A2", "B2"})
    single = qingce.extract_range(parsed, "账目", "B2")
    check("单格切片", single == {"B2": 42})
    again = qingce.parse_workbook(path)
    check("重拆哈希一致", again["workbook_hash"] == parsed["workbook_hash"])
    check("重拆输出一致", json.dumps(again, sort_keys=True) == json.dumps(parsed, sort_keys=True))
    check("坐标工具往返", qingce.make_ref(*qingce.split_ref("AA12")) == "AA12")
    for name, fn in [
        ("不存在文件", lambda: qingce.parse_workbook(os.path.join(tmp, "no.xlsx"))),
        ("空 path", lambda: qingce.parse_workbook("")),
        ("path 非字符串", lambda: qingce.parse_workbook(123)),
        ("非压缩包", lambda: qingce.parse_workbook(make_plain(tmp))),
        ("缺 workbook 部件", lambda: qingce.parse_workbook(make_bare_zip(tmp))),
        ("范围无表名", lambda: qingce.extract_range(parsed, "没有", "A1:B2")),
        ("范围非法", lambda: qingce.extract_range(parsed, "账目", "1A")),
        ("parsed 非法", lambda: qingce.extract_range({}, "账目", "A1:B2")),
        ("行列越界", lambda: qingce.make_ref(0, 1)),
        ("列字母非法", lambda: qingce.split_ref("1A")),
    ]:
        try:
            fn()
            check(name + " 拒绝", False)
        except (ValueError, TypeError):
            check(name + " 拒绝", True)
    check("未知工具返回 None", qingce.call_tool("qingce_nope", {}) is None)
    check("异族工具返回 None", qingce.call_tool("wenjin_scan", {}) is None)
    err = qingce.call_tool("qingce_parse", {"path": os.path.join(tmp, "no.xlsx")})
    check("业务错误回 error dict", isinstance(err, dict) and "error" in err)
    sh = qingce.call_tool("qingce_sheets", {"path": path})
    check("sheets 概览含合并", sh["sheets"][0]["merges"] == ["A1:B1"] and "cells" not in sh["sheets"][0])
    fm = qingce.call_tool("qingce_formulas", {"path": path})
    check("formulas 按表分组", fm["formulas"] == {"账目": [{"ref": "C2", "formula": "A2&\"!\""}]}, fm)


def make_plain(tmp):
    p = os.path.join(tmp, "plain.txt")
    with open(p, "w", encoding="utf-8") as f:
        f.write("not a zip")
    return p


def make_bare_zip(tmp):
    p = os.path.join(tmp, "bare.zip")
    with zipfile.ZipFile(p, "w") as zf:
        zf.writestr("readme.txt", "no workbook here")
    return p


# ---------------------------------------------------------- 2. MCP 子进程

def test_mcp(tmp):
    print("[2] MCP 子进程往返")
    path = make_xlsx(os.path.join(tmp, "m.xlsx"), [("表", SHEET2)])
    proc = subprocess.Popen([sys.executable, os.path.join(HERE, "qingce.py"), "serve"],
                            stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True)

    def rpc(payload):
        proc.stdin.write(json.dumps(payload) + "\n")
        proc.stdin.flush()
        return json.loads(proc.stdout.readline())

    init = rpc({"jsonrpc": "2.0", "id": 1, "method": "initialize",
                "params": {"protocolVersion": "2024-11-05"}})
    check("initialize 返回青册", init["result"]["serverInfo"]["name"] == "qingce")
    tools = rpc({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})["result"]["tools"]
    check("tools/list 4 件", len(tools) == 4, [t["name"] for t in tools])
    call = rpc({"jsonrpc": "2.0", "id": 3, "method": "tools/call",
                "params": {"name": "qingce_range",
                           "arguments": {"path": path, "sheet": "表", "range": "A1:A2"}}})
    body = json.loads(call["result"]["content"][0]["text"])
    check("tools/call range 切片", body == {"A1": 3.5, "A2": 2}, body)
    bad = rpc({"jsonrpc": "2.0", "id": 4, "method": "tools/call",
               "params": {"name": "qingce_parse", "arguments": {"path": os.path.join(tmp, "x.xlsx")}}})
    check("业务错误 isError", bad["result"].get("isError") is True)
    unk = rpc({"jsonrpc": "2.0", "id": 5, "method": "tools/call",
               "params": {"name": "qingce_nope", "arguments": {}}})
    check("未知工具 -32603", unk["error"]["code"] == -32603)
    proc.stdin.write("not-json\n")
    proc.stdin.flush()
    parse = json.loads(proc.stdout.readline())
    check("非法 JSON -32700", parse["error"]["code"] == -32700)
    proc.stdin.close()
    proc.wait(timeout=10)


# ---------------------------------------------------------- 3. CLI 冒烟

def test_cli(tmp):
    print("[3] CLI 冒烟")
    path = make_xlsx(os.path.join(tmp, "c.xlsx"), [("表", SHEET1)], shared=["甲", "乙", "丙"])
    v = subprocess.run([sys.executable, os.path.join(HERE, "qingce.py"), "--version"],
                       capture_output=True, text=True)
    check("--version", "qingce 0.1.0" in v.stdout)
    ps = subprocess.run([sys.executable, os.path.join(HERE, "qingce.py"), "parse", path],
                        capture_output=True, text=True)
    check("CLI parse 出哈希", '"workbook_hash": "sha256:' in ps.stdout)
    dm = subprocess.run([sys.executable, os.path.join(HERE, "qingce.py"), "demo"],
                        capture_output=True, text=True)
    check("CLI demo 出溯源", "range_A1_C2" in dm.stdout and "差旅费" in dm.stdout)
    ls = subprocess.run([sys.executable, os.path.join(HERE, "qingce.py"), "list"],
                        capture_output=True, text=True)
    check("CLI list 4 行", len(ls.stdout.strip().splitlines()) == 4)
    h = subprocess.run([sys.executable, os.path.join(HERE, "qingce.py")],
                       capture_output=True, text=True)
    check("无子命令出帮助", "usage" in h.stdout.lower())


# ---------------------------------------------------------- 4. 真实演算

def test_real(tmp):
    print("[4] 真实演算（上游口径：RAG 可溯源——每格都能回到精确坐标，哈希稳定）")
    path = make_xlsx(os.path.join(tmp, "audit.xlsx"),
                     [("账目", SHEET1), ("汇总", SHEET2)], shared=["科目", "金额", "差旅费"])
    parsed = qingce.parse_workbook(path)
    # 场景：审计抽凭——任取一格都能回溯到表名＋坐标
    cell = parsed["sheets"][0]["cells"]["C2"]
    check("抽格溯源坐标", cell["ref"] == "C2" and cell["row"] == 2 and cell["col"] == 3)
    check("抽格带公式", cell["formula"] == "A2&\"!\"")
    # 相同输入字节 → 哈希与输出逐字节一致（确定性口径）
    again = qingce.parse_workbook(path)
    check("确定性复拆一致", again["workbook_hash"] == parsed["workbook_hash"]
          and json.dumps(again, sort_keys=True) == json.dumps(parsed, sort_keys=True))
    # 增删一格 → 哈希必变（内容寻址）
    path2 = make_xlsx(os.path.join(tmp, "audit2.xlsx"),
                      [("账目", SHEET1), ("汇总", SHEET2)], shared=["科目", "金额", "差旅费"])
    with open(path2, "ab") as f:
        f.write(b"\x00")
    check("字节变动哈希变", qingce.parse_workbook(path2)["workbook_hash"] != parsed["workbook_hash"])
    # 范围切片服务 RAG 上下文组装
    ctx = qingce.extract_range(parsed, "汇总", "A1:A2")
    check("汇总表切片入上下文", ctx == {"A1": 3.5, "A2": 2}, ctx)


def main():
    with tempfile.TemporaryDirectory() as tmp:
        test_business(tmp)
        test_mcp(tmp)
        test_cli(tmp)
        test_real(tmp)
    print("\n{} 通过 / {} 失败".format(len(PASS), len(FAIL)))
    if FAIL:
        print("失败项：", FAIL)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
