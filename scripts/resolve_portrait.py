"""查找一位会员已确认的本地奖状 PNG。仅使用 Python 标准库。"""

import argparse
import json
from pathlib import Path, PurePosixPath, PureWindowsPath
import re
import sys
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile


SHEET_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
SHEET = "会员奖状形象"
APPROVED = "已通过"
PNG_SIGNATURE = b"\x89PNG\r\n\x1a\n"


def select_portrait(matches):
    if not matches:
        raise ValueError("没有匹配的会员昵称，请核对资料库里的写法。")
    if len(matches) != 1:
        raise ValueError("同一昵称对应多条记录，请先确认是哪位会员。")
    status, target = matches[0]
    if status != APPROVED:
        raise ValueError("这条形象记录尚无「已通过」标记，请确认选用版本。")
    if not isinstance(target, str) or not target.strip():
        raise ValueError("这条形象记录没有可打开的主图链接。")
    return target.strip()


def index_link(source, name):
    data = json.loads(source.read_text(encoding="utf-8-sig"))
    people = data.get("people") if isinstance(data, dict) else None
    if not isinstance(people, list) or any(not isinstance(p, dict) for p in people):
        raise ValueError("形象索引缺少有效的 people 名单。")
    return select_portrait([
        (p.get("imageReviewStatus"), p.get("output"))
        for p in people if (p.get("memberNickname") or p.get("name")) == name
    ])


def sheet_part(archive):
    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    for sheet in workbook.iter(SHEET_NS + "sheet"):
        if sheet.get("name") == SHEET:
            break
    else:
        raise ValueError("此工作簿没有「会员奖状形象」工作表。")
    relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    for rel in relationships:
        if rel.get("Id") == sheet.get(RID) and rel.get("Type", "").endswith("/worksheet"):
            path = rel.get("Target", "")
            return PurePosixPath(path.lstrip("/") if path.startswith("/") else "xl/" + path)
    raise ValueError("无法找到「会员奖状形象」的工作表内容。")


def string_value(cell, strings):
    if cell is None:
        return ""
    kind = cell.get("t")
    if kind == "inlineStr":
        return "".join(n.text or "" for n in cell.iter(SHEET_NS + "t"))
    value = cell.findtext(SHEET_NS + "v", default="")
    if kind == "s":
        return strings[int(value)]
    return value


def workbook_link(source, name):
    with ZipFile(source) as archive:
        part = sheet_part(archive)
        sheet = ET.fromstring(archive.read(str(part)))
        strings = []
        if any(c.get("t") == "s" for c in sheet.iter(SHEET_NS + "c")):
            shared = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            strings = ["".join(n.text or "" for n in s.iter(SHEET_NS + "t"))
                       for s in shared.iter(SHEET_NS + "si")]
        rows = []
        for row in sheet.iter(SHEET_NS + "row"):
            cells = {}
            for cell in row.findall(SHEET_NS + "c"):
                col = re.fullmatch(r"([A-Z]+)\d+", cell.get("r", ""))
                if col:
                    cells[col[1]] = cell
            if cells:
                rows.append(cells)
        if not rows:
            raise ValueError("形象工作表没有内容。")
        headings = {string_value(cell, strings).strip(): col for col, cell in rows[0].items()}
        required = {"会员昵称", "使用状态", "奖状形象"}
        if required - headings.keys():
            raise ValueError("形象工作表需包含会员昵称、使用状态和奖状形象三列。")
        links = {h.get("ref"): h.get(RID) for h in sheet.iter(SHEET_NS + "hyperlink")}
        targets = {}
        if links:
            rel_path = part.parent / "_rels" / (part.name + ".rels")
            for r in ET.fromstring(archive.read(str(rel_path))):
                if r.get("Type", "").endswith("/hyperlink") and r.get("TargetMode") == "External":
                    targets[r.get("Id")] = r.get("Target")
        matches = []
        for cells in rows[1:]:
            if string_value(cells.get(headings["会员昵称"]), strings).strip() == name:
                status = string_value(cells.get(headings["使用状态"]), strings).strip()
                image = cells.get(headings["奖状形象"])
                target = targets.get(links.get(image.get("r"))) if image is not None else None
                matches.append((status, target))
        return unquote(select_portrait(matches))


def resolve(source, name, workbook):
    target = (workbook_link if workbook else index_link)(source, name.strip())
    relative = target.replace("\\", "/")
    if (urlsplit(relative).scheme or relative.startswith("/") or PureWindowsPath(target).drive):
        raise ValueError("需要指向本地 PNG 的相对路径，请使用内部资料中的原始文件链接。")
    path = (source.parent / relative).resolve()
    if path.suffix.lower() != ".png":
        raise ValueError("主图链接指向的文件不是 PNG。")
    with path.open("rb") as stream:
        if stream.read(8) != PNG_SIGNATURE:
            raise ValueError("主图内容不是 PNG，请核对形象文件。")
    return path


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--name", required=True, help="会员资料库中的昵称")
    sources = parser.add_mutually_exclusive_group(required=True)
    sources.add_argument("--workbook", type=Path, help="含会员奖状形象工作表的本地 XLSX")
    sources.add_argument("--index", type=Path, help="本地形象索引 JSON")
    args = parser.parse_args()
    try:
        print(resolve(args.workbook or args.index, args.name, bool(args.workbook)))
    except FileNotFoundError:
        parser.exit(1, "找不到资料或链接的主图。请保留原有相对目录，或提供已选定的 PNG。\n")
    except PermissionError:
        parser.exit(1, "没有本地读取权限。请由有权限的人员提供已选定的 PNG。\n")
    except (BadZipFile, ET.ParseError, KeyError, IndexError, RuntimeError, OSError, ValueError) as exc:
        parser.exit(1, f"未能读取已确认的形象：{exc}\n")


if __name__ == "__main__":
    main()
