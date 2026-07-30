"""Minimal, dependency-free .xlsx reader.

Reads cell values (as computed/stored in the file) using only the Python
standard library (zipfile + xml.etree). This avoids requiring openpyxl /
pandas to be installed, which matters in locked-down corporate environments.

Limitations: read-only, does not evaluate formulas (returns cached values
stored by Excel), does not resolve merged-cell ranges (only the top-left
cell of a merge carries a value, which is what this tool needs).
"""
from __future__ import annotations

import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
_CELL_REF_RE = re.compile(r"([A-Z]+)(\d+)")


def _col_to_idx(col: str) -> int:
    idx = 0
    for ch in col:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _idx_to_col(idx: int) -> str:
    idx += 1
    s = ""
    while idx > 0:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


def _coerce(value: str | None):
    if value is None:
        return None
    try:
        if re.fullmatch(r"-?\d+", value):
            return int(value)
        return float(value)
    except ValueError:
        return value


@dataclass
class Sheet:
    name: str
    grid: dict = field(default_factory=dict)  # (row, col) -> value, 0-indexed row/col... row is 1-indexed like Excel, col is 0-indexed
    max_row: int = 0
    max_col: int = 0

    def get(self, row: int, col: int):
        return self.grid.get((row, col))

    def row_values(self, row: int, col_start: int = 0, col_end: int | None = None):
        end = self.max_col if col_end is None else col_end
        return [self.grid.get((row, c)) for c in range(col_start, end + 1)]

    @staticmethod
    def col_letter(col: int) -> str:
        return _idx_to_col(col)


class Workbook:
    def __init__(self, path: str):
        self._path = path
        self._z = zipfile.ZipFile(path)
        self._shared_strings = self._load_shared_strings()
        self._sheet_files = self._load_sheet_file_map()
        self._sheets: dict[str, Sheet] = {}

    def _load_shared_strings(self):
        if "xl/sharedStrings.xml" not in self._z.namelist():
            return []
        strings = []
        with self._z.open("xl/sharedStrings.xml") as f:
            tree = ET.parse(f)
        for si in tree.getroot().findall("m:si", NS):
            texts = si.findall(".//m:t", NS)
            strings.append("".join(t.text or "" for t in texts))
        return strings

    def _load_sheet_file_map(self) -> dict:
        with self._z.open("xl/workbook.xml") as f:
            wb_tree = ET.parse(f)
        rid_to_name = {}
        for sheet in wb_tree.getroot().findall(".//m:sheets/m:sheet", NS):
            rid = sheet.attrib.get(
                "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            )
            rid_to_name[rid] = sheet.attrib["name"]

        with self._z.open("xl/_rels/workbook.xml.rels") as f:
            rel_tree = ET.parse(f)
        rel_ns = {"r": "http://schemas.openxmlformats.org/package/2006/relationships"}
        rid_to_target = {}
        for rel in rel_tree.getroot().findall("r:Relationship", rel_ns):
            rid_to_target[rel.attrib["Id"]] = rel.attrib["Target"]

        name_to_path = {}
        for rid, name in rid_to_name.items():
            target = rid_to_target.get(rid)
            if target is None:
                continue
            if not target.startswith("xl/"):
                target = "xl/" + target
            name_to_path[name] = target
        return name_to_path

    @property
    def sheetnames(self):
        return list(self._sheet_files.keys())

    def __getitem__(self, sheet_name: str) -> Sheet:
        if sheet_name in self._sheets:
            return self._sheets[sheet_name]
        path = self._sheet_files[sheet_name]
        with self._z.open(path) as f:
            tree = ET.parse(f)
        root = tree.getroot()
        grid = {}
        max_row = 0
        max_col = 0
        for row_el in root.findall(".//m:sheetData/m:row", NS):
            r = int(row_el.attrib["r"])
            max_row = max(max_row, r)
            for c_el in row_el.findall("m:c", NS):
                ref = c_el.attrib["r"]
                match = _CELL_REF_RE.match(ref)
                col = _col_to_idx(match.group(1))
                max_col = max(max_col, col)
                cell_type = c_el.attrib.get("t")
                v_el = c_el.find("m:v", NS)
                val = v_el.text if v_el is not None else None
                if cell_type == "s" and val is not None:
                    val = self._shared_strings[int(val)]
                elif cell_type == "str":
                    pass  # formula string result, keep as-is
                elif cell_type == "b":
                    val = val == "1"
                else:
                    val = _coerce(val)
                grid[(r, col)] = val
        sheet = Sheet(name=sheet_name, grid=grid, max_row=max_row, max_col=max_col)
        self._sheets[sheet_name] = sheet
        return sheet

    def find_sheet_with_cell_value(self, target: str) -> Sheet | None:
        for name in self.sheetnames:
            sheet = self[name]
            for value in sheet.grid.values():
                if value == target:
                    return sheet
        return None
