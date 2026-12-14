"""Carregamento e validação tipada das configurações de auditoria."""

from dataclasses import dataclass, field
import json
from pathlib import Path
from typing import Any


BASE_DIR = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG_PATH = BASE_DIR / "config" / "config.json"


@dataclass(frozen=True)
class AuditConfig:
    """Parâmetros de execução do motor de auditoria."""

    ignored_sheets: tuple[str, ...] = ("_AuditMeta",)
    header_row: int = 1
    min_header_count: int = 2
    detect_copied_columns: bool = True
    copied_column_exact_threshold: float = 0.98
    derived_column_threshold: float = 0.70
    suppress_content_in_copied_columns: bool = True
    track_content_in_new_sheets: bool = True
    track_content_in_added_columns: bool = True
    track_content_in_removed_columns: bool = False
    track_content_in_added_rows: bool = True
    track_content_in_removed_rows: bool = False
    notification_file: str | None = None
    log_file: str = "logs/audit_log.xlsx"
    error_log: str = "system_errors/error_log.txt"
    monitored_files: list[dict[str, Any]] = field(default_factory=list)
    monitor_polling_interval: int = 30
    monitor_cooldown_seconds: int = 15

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "AuditConfig":
        """Constrói AuditConfig a partir de um dicionário carregado do JSON."""
        copied_threshold = data.get(
            "copied_column_exact_threshold",
            data.get("copied_column_similarity_threshold", 0.98),
        )
        return cls(
            ignored_sheets=tuple(data.get("ignored_sheets", ["_AuditMeta"])),
            header_row=int(data.get("header_row", 1)),
            min_header_count=int(data.get("min_header_count", 2)),
            detect_copied_columns=bool(data.get("detect_copied_columns", True)),
            copied_column_exact_threshold=float(copied_threshold),
            derived_column_threshold=float(data.get("derived_column_threshold", 0.70)),
            suppress_content_in_copied_columns=bool(
                data.get("suppress_content_in_copied_columns", True)
            ),
            track_content_in_new_sheets=bool(
                data.get("track_content_in_new_sheets", True)
            ),
            track_content_in_added_columns=bool(
                data.get("track_content_in_added_columns", True)
            ),
            track_content_in_removed_columns=bool(
                data.get("track_content_in_removed_columns", False)
            ),
            track_content_in_added_rows=bool(
                data.get("track_content_in_added_rows", True)
            ),
            track_content_in_removed_rows=bool(
                data.get("track_content_in_removed_rows", False)
            ),
            notification_file=data.get("notification_file"),
            log_file=str(data.get("log_file", "logs/audit_log.xlsx")),
            error_log=str(data.get("error_log", "system_errors/error_log.txt")),
            monitored_files=list(data.get("monitored_files", [])),
            monitor_polling_interval=int(data.get("monitor_polling_interval", 30)),
            monitor_cooldown_seconds=int(data.get("monitor_cooldown_seconds", 15)),
        )


def load_config(config_path: Path | str | None = None) -> dict[str, Any]:
    """Carrega o arquivo JSON de configuração como dicionário."""
    path = Path(config_path) if config_path else DEFAULT_CONFIG_PATH
    with open(path, "r", encoding="utf-8") as file:
        return json.load(file)
