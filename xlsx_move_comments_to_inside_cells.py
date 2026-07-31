#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.10"
# dependencies = ["openpyxl"]
# ///
"""
Move xlsx comments (legacy + threaded/Google-Sheets-style) into the cell value
itself, then save to a new file next to the original.

Threaded comments are otherwise invisible in Nextcloud's xlsx viewer.

Generated with Claude Code.
"""
from __future__ import annotations

import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.utils.cell import coordinate_from_string

THREADED_PREAMBLE = (
    "[Threaded comment]"
)
COMMENT_MARKER = "Comment:"


def _clean_comment_text(text: str) -> str:
    """Strip the Microsoft 'Threaded comment / your version of Excel...' preamble."""
    text = text.strip()
    if text.startswith(THREADED_PREAMBLE):
        # body is whatever follows the first 'Comment:' marker
        idx = text.find(COMMENT_MARKER)
        if idx != -1:
            text = text[idx + len(COMMENT_MARKER):]
    # leading tab/whitespace + trailing junk
    return text.strip().lstrip("\t").strip()


NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "tc": "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def extract_threaded_comments(xlsx_path: Path) -> dict[str, dict[str, list[str]]]:
    """
    Return {sheet_name: {cell_ref: [comment_text, ...]}} for threaded comments.

    Threaded comments are stored in xl/threadedComments/threadedComment*.xml
    and reference sheets via xl/_rels/workbook.xml.rels.
    """
    out: dict[str, dict[str, list[str]]] = {}
    with zipfile.ZipFile(xlsx_path) as z:
        names = z.namelist()
        tc_files = [n for n in names if n.startswith("xl/threadedComments/threadedComment") and n.endswith(".xml")]
        if not tc_files:
            return out

        # workbook.xml gives us sheet name -> r:id
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rid_to_sheetname: dict[str, str] = {}
        for s in wb_xml.findall("main:sheets/main:sheet", NS):
            rid = s.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            rid_to_sheetname[rid] = s.get("name")

        # workbook rels: r:id -> sheet target path
        wb_rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        sheetpath_to_name: dict[str, str] = {}
        for r in wb_rels.findall("rel:Relationship", NS):
            target = r.get("Target")
            if target and "worksheets/sheet" in target:
                # normalize to xl/worksheets/sheetN.xml
                norm = "xl/" + target.lstrip("/").removeprefix("xl/")
                sheetpath_to_name[norm] = rid_to_sheetname.get(r.get("Id"), "")

        # Each sheet's rels file points to its threadedComments file
        for sheet_path, sheet_name in sheetpath_to_name.items():
            rels_path = sheet_path.replace("worksheets/", "worksheets/_rels/") + ".rels"
            if rels_path not in names:
                continue
            sheet_rels = ET.fromstring(z.read(rels_path))
            for r in sheet_rels.findall("rel:Relationship", NS):
                target = r.get("Target") or ""
                if "threadedComment" not in target:
                    continue
                tc_path = "xl/" + target.lstrip("/").removeprefix("xl/").removeprefix("../")
                if tc_path not in names:
                    # try a looser resolution
                    base = Path(target).name
                    matches = [n for n in tc_files if n.endswith(base)]
                    if not matches:
                        continue
                    tc_path = matches[0]
                tc_xml = ET.fromstring(z.read(tc_path))
                cell_map: dict[str, list[str]] = out.setdefault(sheet_name, {})
                for tc in tc_xml.findall("tc:threadedComment", NS):
                    ref = tc.get("ref")
                    text_el = tc.find("tc:text", NS)
                    text = (text_el.text or "").strip() if text_el is not None else ""
                    if ref and text:
                        cell_map.setdefault(ref, []).append(text)
    return out


def _anchor_cell(ws, ref: str):
    """
    Return the writable cell backing `ref`.

    A comment can be anchored on a cell that lives inside a merged range: only
    the top-left cell of that range holds the value, every other cell of the
    range is a read-only MergedCell (assigning .value raises AttributeError).
    """
    coord = ref.split(":")[0]
    col_letter, row = coordinate_from_string(coord)
    col = column_index_from_string(col_letter)
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return ws.cell(row=rng.min_row, column=rng.min_col)
    return ws[coord]


def merge_into_cells(xlsx_path: Path, out_path: Path, autosize: bool = True) -> None:
    threaded = extract_threaded_comments(xlsx_path)
    wb = openpyxl.load_workbook(xlsx_path)

    for ws in wb.worksheets:
        ws_threaded = threaded.get(ws.title, {})

        # gather all cells that have either legacy or threaded comments
        refs_to_visit: set[str] = set(ws_threaded.keys())
        for row in ws.iter_rows():
            for cell in row:
                if cell.comment is not None:
                    refs_to_visit.add(cell.coordinate)

        # several refs can resolve to the same writable cell (merged ranges), so
        # collect the texts per target cell before writing anything
        collected: dict[str, list[str]] = {}
        for ref in sorted(refs_to_visit):
            target = _anchor_cell(ws, ref)
            texts = collected.setdefault(target.coordinate, [])
            source = ws[ref.split(":")[0]]
            if source.comment is not None:
                legacy = _clean_comment_text(source.comment.text or "")
                if legacy:
                    texts.append(legacy)
                source.comment = None
            for t in ws_threaded.get(ref, []):
                cleaned = _clean_comment_text(t)
                if cleaned:
                    texts.append(cleaned)

        for coord, texts in collected.items():
            if not texts:
                continue
            cell = ws[coord]
            parts: list[str] = []
            existing = "" if cell.value is None else str(cell.value)
            if existing:
                parts.append(existing)
            parts.extend(f"[comment] {t}" for t in texts)
            cell.value = "\n".join(parts)
            cell.alignment = cell.alignment.copy(wrap_text=True)

        if autosize:
            # column widths: max line length across cells in column
            col_max: dict[int, int] = {}
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    for line in str(cell.value).splitlines() or [""]:
                        col_max[cell.column] = max(col_max.get(cell.column, 0), len(line))
            for col_idx, width in col_max.items():
                # +2 padding, cap so things stay sane
                ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width + 2, 8), 80)

            # row heights: count newlines * ~15pt per line
            for row in ws.iter_rows():
                max_lines = 1
                for cell in row:
                    if cell.value is None:
                        continue
                    max_lines = max(max_lines, str(cell.value).count("\n") + 1)
                if max_lines > 1:
                    # find the row index from any cell in the row
                    r_idx = row[0].row
                    ws.row_dimensions[r_idx].height = 15 * max_lines

    # nuke any threadedComments parts so they don't linger
    wb.save(out_path)
    _strip_threaded_parts(out_path)


def _strip_threaded_parts(xlsx_path: Path) -> None:
    """Remove leftover threadedComments parts from the saved file, if any."""
    tmp = xlsx_path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(xlsx_path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if "threadedComment" in item.filename:
                continue
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                # drop threadedComments overrides
                root = ET.fromstring(data)
                ns = "http://schemas.openxmlformats.org/package/2006/content-types"
                ET.register_namespace("", ns)
                for ov in list(root.findall(f"{{{ns}}}Override")):
                    ct = ov.get("ContentType", "")
                    if "threadedComment" in ct:
                        root.remove(ov)
                data = ET.tostring(root, xml_declaration=True, encoding="UTF-8")
            elif item.filename.endswith(".rels"):
                root = ET.fromstring(data)
                ns = "http://schemas.openxmlformats.org/package/2006/relationships"
                ET.register_namespace("", ns)
                changed = False
                for rel in list(root.findall(f"{{{ns}}}Relationship")):
                    if "threadedComment" in (rel.get("Target") or "") or "threadedComment" in (rel.get("Type") or ""):
                        root.remove(rel)
                        changed = True
                if changed:
                    data = ET.tostring(root, xml_declaration=True, encoding="UTF-8")
            zout.writestr(item, data)
    tmp.replace(xlsx_path)


def main() -> int:
    if len(sys.argv) < 2:
        print("usage: xlsx_move_comments_to_inside_cells.py <input.xlsx> [output.xlsx]", file=sys.stderr)
        return 2
    src = Path(sys.argv[1]).expanduser().resolve()
    if not src.exists():
        print(f"not found: {src}", file=sys.stderr)
        return 1
    if len(sys.argv) >= 3:
        dst = Path(sys.argv[2]).expanduser().resolve()
    else:
        dst = src.with_name(f"{src.stem}.comments_inlined{src.suffix}")
    print(f"reading: {src}")
    print(f"writing: {dst}")
    merge_into_cells(src, dst)
    print("done.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
