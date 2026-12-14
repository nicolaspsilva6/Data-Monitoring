"""Testes unitários para o motor de auditoria de planilhas Excel."""

from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

from audit.comparator import compare_workbooks
from audit.reporters import save_log
from backup_service import update_backup


def _create_workbook(path: Path, sheets: dict[str, list[list[object]]]) -> None:
    """Cria um workbook temporário com as abas e linhas informadas."""
    wb = Workbook()
    first = True
    for sheet_name, rows in sheets.items():
        ws = wb.active if first else wb.create_sheet(title=sheet_name)
        ws.title = sheet_name
        first = False
        for row in rows:
            ws.append(row)
    wb.save(path)
    wb.close()


class TestAuditEngine(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp_dir = tempfile.TemporaryDirectory()
        self.base_path = Path(self.tmp_dir.name)

    def tearDown(self) -> None:
        self.tmp_dir.cleanup()

    def _compare(self, current: Path, backup: Path) -> list[dict[str, str]]:
        return compare_workbooks(
            current_file=str(current),
            backup_file=str(backup),
            ignored_sheets=("_AuditMeta",),
            header_row=1,
            min_header_count=2,
            track_content_in_new_sheets=True,
            track_content_in_added_columns=True,
            track_content_in_removed_columns=False,
            track_content_in_added_rows=True,
            track_content_in_removed_rows=False,
            detect_copied_columns=True,
            copied_column_exact_threshold=0.85,
            derived_column_threshold=0.70,
            suppress_content_in_copied_columns=True,
        )

    def test_detects_value_and_formula_changes(self) -> None:
        backup = self.base_path / "backup.xlsx"
        current = self.base_path / "current.xlsx"

        _create_workbook(
            backup,
            {
                "Dados": [
                    ["Produto", "Preco", "Total"],
                    ["A", 10, "=B2*2"],
                    ["B", 20, "=B3*2"],
                ]
            },
        )
        _create_workbook(
            current,
            {
                "Dados": [
                    ["Produto", "Preco", "Total"],
                    ["A", 15, "=B2*2"],
                    ["B", 20, 40],
                ]
            },
        )

        changes = self._compare(current, backup)
        types = {(c["cell"], c["change_type"]) for c in changes}
        self.assertIn(("B2", "CELL_CHANGED"), types)
        self.assertIn(("C3", "FORMULA_REPLACED_WITH_VALUE"), types)

    def test_detects_copied_formula_column_and_exceptions(self) -> None:
        backup = self.base_path / "backup.xlsx"
        current = self.base_path / "current.xlsx"

        _create_workbook(
            backup,
            {
                "Dados": [
                    ["Base1", "Base2", "Soma1"],
                    [1, 2, "=A2+B2"],
                    [3, 4, "=A3+B3"],
                    [5, 6, "=A4+B4"],
                ]
            },
        )
        _create_workbook(
            current,
            {
                "Dados": [
                    ["Base1", "Base2", "Soma1", "Soma2"],
                    [1, 2, "=A2+B2", "=B2+C2"],
                    [3, 4, "=A3+B3", "=B3+C3"],
                    [5, 6, "=A4+B4", 999],
                ]
            },
        )

        changes = self._compare(current, backup)
        change_types = [c["change_type"] for c in changes]
        # 2 de 3 linhas coincidem com a tradução (=B2+C2, =B3+C3) -> ~66.7% (< 0.85, >= 0.70? 2/3=0.666)
        # Com 4 linhas e 3 iguais -> 75% (COLUMN_DERIVED); com 5 linhas e 5 iguais -> COLUMN_COPIED
        self.assertTrue(any("COLUMN_ADDED" in t or "COLUMN_COPIED" in t for t in change_types))

        # Agora testa cópia 100% com exceção em 1 de 8 linhas (87.5% >= 85%)
        rows_backup = [["Base1", "Base2", "Soma1"]] + [
            [i, i + 1, f"=A{i+2}+B{i+2}"] for i in range(8)
        ]
        rows_current = [["Base1", "Base2", "Soma1", "Soma2"]] + [
            [i, i + 1, f"=A{i+2}+B{i+2}", (999 if i == 0 else f"=B{i+2}+C{i+2}")]
            for i in range(8)
        ]
        _create_workbook(backup, {"Dados": rows_backup})
        _create_workbook(current, {"Dados": rows_current})

        changes_copied = self._compare(current, backup)
        copied_types = {c["change_type"] for c in changes_copied}
        self.assertIn("MIXED_COLUMN_COPIED_WITHIN_SHEET", copied_types)
        self.assertIn("COPIED_FORMULA_REPLACED_WITH_VALUE", copied_types)

    def test_detects_sheet_added_and_removed(self) -> None:
        backup = self.base_path / "backup.xlsx"
        current = self.base_path / "current.xlsx"

        _create_workbook(backup, {"Antiga": [["A", "B"], [1, 2]]})
        _create_workbook(current, {"Nova": [["A", "B"], [10, 20]]})

        changes = self._compare(current, backup)
        types = {(c["sheet"], c["change_type"]) for c in changes}
        self.assertIn(("Antiga", "SHEET_REMOVED"), types)
        self.assertIn(("Nova", "SHEET_ADDED"), types)

    def test_save_log_prevents_formula_evaluation_and_creates_sheet(self) -> None:
        log_path = self.base_path / "audit_log.xlsx"
        _create_workbook(log_path, {"OutraAba": [["x"]]})

        count = save_log(
            [
                {
                    "timestamp": "2026-12-14 10:00:00",
                    "file_name": "teste.xlsx",
                    "user": "tester",
                    "computer": "PC-01",
                    "sheet": "Dados",
                    "cell": "A1",
                    "event_group": "CONTENT",
                    "change_type": "FORMULA_ADDED",
                    "old_value": "",
                    "new_value": "=SUM(A1:A10)",
                }
            ],
            log_path,
        )
        self.assertEqual(count, 1)

        wb = load_workbook(log_path, data_only=False)
        try:
            self.assertIn("AuditLog", wb.sheetnames)
            ws = wb["AuditLog"]
            new_val_cell = ws.cell(row=2, column=11)
            self.assertEqual(new_val_cell.value, "=SUM(A1:A10)")
            self.assertEqual(new_val_cell.data_type, "s")
        finally:
            wb.close()

    def test_update_backup_atomic_copy(self) -> None:
        src = self.base_path / "src.xlsx"
        dst = self.base_path / "nested" / "backup.xlsx"
        _create_workbook(src, {"S1": [["H1", "H2"], [1, 2]]})

        update_backup(src, dst)
        self.assertTrue(dst.exists())


if __name__ == "__main__":
    unittest.main()
