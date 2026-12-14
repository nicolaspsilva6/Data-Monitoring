"""Persistência de logs de auditoria em Excel e resumos JSON para notificações."""

from datetime import datetime
import json
import os
from pathlib import Path
from typing import Any
import uuid

from openpyxl import Workbook, load_workbook


LOG_COLUMNS = [
    "audit_id",
    "timestamp",
    "file_name",
    "user",
    "computer",
    "sheet",
    "cell",
    "event_group",
    "change_type",
    "old_value",
    "new_value",
]
MAX_EXCEL_CELL_CHARS = 32000


def save_log(changes: list[dict[str, Any]], log_file: str | Path) -> int:
    """Grava os eventos detectados na aba ``AuditLog`` de uma planilha Excel.

    Todos os valores são gravados explicitamente como texto (``data_type = 's'``)
    para evitar que fórmulas registradas em ``old_value``/``new_value`` sejam
    avaliadas automaticamente ao abrir o log no Excel.
    """
    if not changes:
        return 0

    audit_id = uuid.uuid4().hex[:8]
    path = Path(log_file)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb: Workbook | None = None
    try:
        if path.exists():
            wb = load_workbook(path)
            if "AuditLog" in wb.sheetnames:
                ws = wb["AuditLog"]
            else:
                ws = wb.create_sheet(title="AuditLog")
                ws.append(LOG_COLUMNS)
                ws.freeze_panes = "A2"
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "AuditLog"
            ws.append(LOG_COLUMNS)
            ws.freeze_panes = "A2"

        for change in changes:
            change.setdefault("audit_id", audit_id)
            row_idx = ws.max_row + 1
            for col_idx, col_name in enumerate(LOG_COLUMNS, start=1):
                raw_val = change.get(col_name)
                text_val = "" if raw_val is None else str(raw_val)[:MAX_EXCEL_CELL_CHARS]
                cell = ws.cell(row=row_idx, column=col_idx, value=text_val)
                cell.data_type = "s"

        wb.save(path)
        return len(changes)
    finally:
        if wb is not None:
            wb.close()


def save_notification_summary(
    changes: list[dict[str, Any]],
    notification_file: str | Path | None,
) -> None:
    """Salva resumo JSON da última auditoria para consumo pelo Power Automate."""
    if not changes or not notification_file:
        return

    notification_path = Path(notification_file)
    notification_path.parent.mkdir(parents=True, exist_ok=True)

    first_change = changes[0]
    source_file_path = str(first_change.get("source_file_path", ""))

    summary = {
        "has_changes": True,
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "monitored_name": first_change.get("monitored_name", ""),
        "last_editor": first_change.get("user", ""),
        "computer": first_change.get("computer", ""),
        "file_name": Path(source_file_path).name if source_file_path else "",
        "source_file_path": source_file_path,
        "total_changes": len(changes),
        "sheets": sorted({str(c.get("sheet", "")) for c in changes}),
        "change_types": sorted({str(c.get("change_type", "")) for c in changes}),
        "first_changes": changes[:10],
    }

    with open(notification_path, "w", encoding="utf-8") as file:
        json.dump(summary, file, ensure_ascii=False, indent=4)
        file.flush()
        os.fsync(file.fileno())

    os.utime(notification_path, None)
