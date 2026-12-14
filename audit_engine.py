"""Fachada pública e orquestração da auditoria de planilhas Excel."""

from pathlib import Path
import shutil
import tempfile
from typing import Any

from audit.comparator import compare_workbooks
from audit.config import AuditConfig, load_config
from audit.reporters import save_log, save_notification_summary
from backup_service import update_backup
from logger_service import log_error

__all__ = [
    "AuditConfig",
    "compare_workbooks",
    "load_config",
    "run_audit",
    "save_log",
    "save_notification_summary",
]


def _get_file_signature(path: Path) -> tuple[int, int]:
    """Retorna assinatura `(mtime_ns, size)` do arquivo."""
    info = path.stat()
    return info.st_mtime_ns, info.st_size


def _run_audit_from_copy(
    file_config: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Executa a auditoria completa a partir de uma cópia temporária consistente."""
    try:
        raw_config = load_config()
        cfg = AuditConfig.from_dict(raw_config)

        target = file_config if file_config is not None else raw_config
        current_file = str(target["current_file"])
        backup_file = str(target["backup_file"])
        source_file = str(target.get("source_file", current_file))
        monitored_name = str(target.get("name", ""))

        current_path = Path(current_file)
        backup_path = Path(backup_file)

        if not current_path.exists():
            raise FileNotFoundError(f"Arquivo atual não encontrado: {current_file}")

        if not backup_path.exists():
            update_backup(current_file, backup_file)
            return {"status": "backup_created", "changes": 0}

        changes = compare_workbooks(
            current_file=current_file,
            backup_file=backup_file,
            ignored_sheets=cfg.ignored_sheets,
            header_row=cfg.header_row,
            min_header_count=cfg.min_header_count,
            track_content_in_new_sheets=cfg.track_content_in_new_sheets,
            track_content_in_added_columns=cfg.track_content_in_added_columns,
            track_content_in_removed_columns=cfg.track_content_in_removed_columns,
            track_content_in_added_rows=cfg.track_content_in_added_rows,
            track_content_in_removed_rows=cfg.track_content_in_removed_rows,
            detect_copied_columns=cfg.detect_copied_columns,
            copied_column_exact_threshold=cfg.copied_column_exact_threshold,
            derived_column_threshold=cfg.derived_column_threshold,
            suppress_content_in_copied_columns=cfg.suppress_content_in_copied_columns,
        )

        source_name = Path(source_file).name
        for change in changes:
            change.setdefault("file_name", source_name)
            change["source_file_path"] = source_file
            change["monitored_name"] = monitored_name

        print(f"[DEBUG] Alterações detectadas: {len(changes)}")

        if changes:
            save_log(changes, cfg.log_file)
            save_notification_summary(changes, cfg.notification_file)
            update_backup(current_file, backup_file)

        return {"status": "success", "changes": len(changes)}

    except Exception as exc:
        log_error(f"Erro no run_audit: {exc}")
        raise


def run_audit(file_config: dict[str, Any] | None = None) -> dict[str, Any]:
    """Executa a auditoria isolando a leitura em uma cópia temporária segura."""
    config = load_config()
    selected_config = dict(file_config if file_config is not None else config)
    snapshot = Path(selected_config["current_file"])

    with tempfile.TemporaryDirectory(prefix="excel_audit_") as temporary_folder:
        audit_copy = Path(temporary_folder) / snapshot.name

        signature_before = _get_file_signature(snapshot)
        shutil.copyfile(snapshot, audit_copy)
        signature_after = _get_file_signature(snapshot)

        if signature_before != signature_after:
            raise RuntimeError(
                "O snapshot mudou durante a cópia. "
                "Tente novamente; no modo automático, o monitor fará outra tentativa."
            )

        selected_config["source_file"] = selected_config.get(
            "source_file", str(snapshot)
        )
        selected_config["current_file"] = str(audit_copy)

        return _run_audit_from_copy(selected_config)
