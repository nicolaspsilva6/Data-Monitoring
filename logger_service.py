"""Serviço centralizado de registro de erros em arquivo texto."""

from datetime import datetime
import json
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
CONFIG_PATH = BASE_DIR / "config" / "config.json"
DEFAULT_ERROR_LOG = BASE_DIR / "system_errors" / "error_log.txt"


def get_error_log_path() -> Path:
    """Retorna o caminho do log de erros configurado, com fallback local."""
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as file:
            config = json.load(file)

        configured_path = config.get("error_log")
        if configured_path:
            return Path(configured_path)
    except Exception:
        pass

    return DEFAULT_ERROR_LOG


def log_error(message: str) -> None:
    """Registra uma mensagem de erro com timestamp no arquivo de log."""
    error_log_path = get_error_log_path()
    error_log_path.parent.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(error_log_path, "a", encoding="utf-8") as file:
        file.write(f"[{timestamp}] {message}\n")
