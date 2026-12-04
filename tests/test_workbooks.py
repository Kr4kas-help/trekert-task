"""Structural checks for generated tracker workbooks (standard library only)."""

from __future__ import annotations

import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pkgrel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
EXPECTED = {
    "ADHD_Focus_RU.xlsx": ["Сегодня", "Все задачи", "Проекты", "Повторяющиеся", "Аналитика", "Настройки"],
    "ADHD_Focus_EN.xlsx": ["Today", "All Tasks", "Projects", "Recurring", "Analytics", "Settings"],
}


def workbook_sheets(root: ET.Element) -> list[str]:
    return [node.attrib["name"] for node in root.findall("main:sheets/main:sheet", NS)]


def sheet_paths(archive: ZipFile) -> dict[str, str]:
    root = ET.fromstring(archive.read("xl/workbook.xml"))
    rels_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    rel_targets = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root.findall("pkgrel:Relationship", NS)}
    paths = {}
    for node in root.findall("main:sheets/main:sheet", NS):
        target = rel_targets[node.attrib[f"{{{NS['rel']}}}id"]]
        if target.startswith("/"):
            path = target.lstrip("/")
        else:
            path = "xl/" + target
        paths[node.attrib["name"]] = path
    return paths


def cell_map(sheet_root: ET.Element) -> dict[str, ET.Element]:
    return {cell.attrib["r"]: cell for cell in sheet_root.findall(".//main:sheetData/main:row/main:c", NS)}


class WorkbookStructureTests(unittest.TestCase):
    def test_bilingual_files_exist_and_are_valid_packages(self) -> None:
        for filename in EXPECTED:
            path = ROOT / filename
            self.assertTrue(path.exists(), f"Missing workbook: {filename}")
            with ZipFile(path) as archive:
                self.assertIsNone(archive.testzip(), f"Corrupt zip member in {filename}")
                for name in archive.namelist():
                    if name.endswith(".xml") or name.endswith(".rels"):
                        ET.fromstring(archive.read(name))
                workbook_root = ET.fromstring(archive.read("xl/workbook.xml"))
                self.assertEqual(workbook_sheets(workbook_root), EXPECTED[filename])

    def test_today_ledger_and_formula_engine_are_present(self) -> None:
        for filename, names in EXPECTED.items():
            with ZipFile(ROOT / filename) as archive:
                paths = sheet_paths(archive)
                today_root = ET.fromstring(archive.read(paths[names[0]]))
                task_root = ET.fromstring(archive.read(paths[names[1]]))
                repeat_root = ET.fromstring(archive.read(paths[names[3]]))
                analytics_root = ET.fromstring(archive.read(paths[names[4]]))
                today_cells = cell_map(today_root)
                task_cells = cell_map(task_root)
                repeat_cells = cell_map(repeat_root)
                analytics_cells = cell_map(analytics_root)

                # Checkbox input remains on Today; the master task status is formula-linked to it.
                self.assertEqual(today_cells["L24"].attrib.get("t"), "b")
                self.assertIsNotNone(task_cells["L8"].find("main:f", NS))
                task_done_formula = task_cells["L8"].find("main:f", NS).text or ""
                self.assertIn("|ONCE", task_done_formula)
                self.assertIn(names[0], task_done_formula)

                # Energy, due-date, recurrence, and analytics logic are wired by formulas.
                self.assertIn("TODAY()", today_cells["O24"].find("main:f", NS).text or "")
                self.assertIn("MINIFS", repeat_cells["K8"].find("main:f", NS).text or "")
                self.assertIn("COUNTIFS", analytics_cells["A5"].find("main:f", NS).text or "")
                auto_filter = today_root.find("main:autoFilter", NS)
                self.assertIsNotNone(auto_filter)
                self.assertEqual(auto_filter.attrib.get("ref"), "A23:T36743")

    def test_both_languages_have_recurrence_horizon_and_charts(self) -> None:
        for filename in EXPECTED:
            with ZipFile(ROOT / filename) as archive:
                contents = "\n".join(archive.read(name).decode("utf-8") for name in archive.namelist() if name.endswith(".xml"))
                self.assertIn("MAXIFS", contents)
                self.assertIn("EOMONTH", contents)
                self.assertIn("featurePropertyBag", contents)  # modern in-cell checkbox formatting
                charts = [name for name in archive.namelist() if name.startswith("xl/charts/chart") and name.endswith(".xml")]
                self.assertGreaterEqual(len(charts), 2)
                self.assertNotIn("#REF!", contents)


if __name__ == "__main__":
    unittest.main()
