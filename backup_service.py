"""Gerenciamento atômico do arquivo de baseline (backup) da planilha."""

import os
from pathlib import Path
import shutil
import tempfile

from logger_service import log_error


def update_backup(current_file: str | Path, backup_file: str | Path) -> None:
    """Atualiza o backup com a versão atual da planilha de forma atômica."""
    try:
        current_path = Path(current_file)
        backup_path = Path(backup_file)

        if not current_path.exists():
            raise FileNotFoundError(f"Arquivo atual não encontrado: {current_file}")

        backup_path.parent.mkdir(parents=True, exist_ok=True)

        # Copia para arquivo temporário no mesmo diretório e substitui atomicamente
        fd, temp_name = tempfile.mkstemp(
            prefix=".tmp_backup_",
            suffix=backup_path.suffix,
            dir=backup_path.parent,
        )
        os.close(fd)
        temp_path = Path(temp_name)

        try:
            shutil.copy2(current_path, temp_path)
            os.replace(temp_path, backup_path)
        except Exception:
            temp_path.unlink(missing_ok=True)
            raise

    except Exception as exc:
        log_error(f"Erro ao atualizar backup: {exc}")
        raise
