"""Serviço de monitoramento contínuo de planilhas Excel por polling."""

from datetime import datetime
from pathlib import Path
import time
from typing import Any

from audit_engine import load_config, run_audit
from logger_service import log_error


FileSignature = dict[str, int]
FileStateMap = dict[str, dict[str, FileSignature | None]]


def get_file_signature(path: Path) -> FileSignature:
    """Retorna assinatura simples do arquivo usando ``mtime_ns`` e tamanho."""
    stat = path.stat()
    return {
        "mtime_ns": stat.st_mtime_ns,
        "size": stat.st_size,
    }


def wait_until_file_is_stable(
    path: Path,
    checks: int = 3,
    interval: int = 2,
) -> bool:
    """Aguarda o arquivo manter a mesma assinatura por ``checks`` leituras seguidas."""
    if not path.exists():
        return False

    previous_signature = get_file_signature(path)
    stable_count = 0

    while stable_count < checks:
        time.sleep(interval)

        if not path.exists():
            return False

        current_signature = get_file_signature(path)
        if current_signature == previous_signature:
            stable_count += 1
        else:
            previous_signature = current_signature
            stable_count = 0

    return True


def _initialize_file_states(monitored_files: list[dict[str, Any]]) -> FileStateMap:
    """Registra a assinatura inicial de cada arquivo configurado."""
    file_states: FileStateMap = {}

    for file_config in monitored_files:
        current_file = Path(file_config["current_file"])
        file_name = file_config.get("name", current_file.name)

        if current_file.exists():
            signature = get_file_signature(current_file)
            file_states[str(current_file)] = {
                "last_seen_signature": signature,
                "last_processed_signature": signature,
            }
            print(f"[ARQUIVO] Monitorando: {file_name}")
        else:
            file_states[str(current_file)] = {
                "last_seen_signature": None,
                "last_processed_signature": None,
            }
            print(f"[WARN] Arquivo não encontrado agora: {current_file}")

    return file_states


def _process_monitored_file(
    file_config: dict[str, Any],
    state: dict[str, FileSignature | None],
    cooldown_seconds: int,
) -> None:
    """Verifica um único arquivo e dispara auditoria caso haja alteração estável."""
    current_file = Path(file_config["current_file"])
    file_name = file_config.get("name", current_file.name)

    if not current_file.exists():
        print(f"[WARN] Arquivo não encontrado: {file_name}")
        return

    current_signature = get_file_signature(current_file)

    if state["last_seen_signature"] is None:
        state["last_seen_signature"] = current_signature
        state["last_processed_signature"] = current_signature
        print(f"[INFO] Arquivo encontrado. Aguardando próxima alteração: {file_name}")
        return

    if current_signature == state["last_seen_signature"]:
        return

    print(
        f"[DEBUG] Mudança detectada em {file_name} "
        f"às {datetime.now().strftime('%H:%M:%S')}"
    )
    print(f"[DEBUG] Aguardando estabilização: {file_name}")

    if not wait_until_file_is_stable(current_file):
        print(f"[WARN] Arquivo não estabilizou: {file_name}")
        return

    final_signature = get_file_signature(current_file)
    if final_signature == state["last_processed_signature"]:
        print(f"[DEBUG] Arquivo já processado: {file_name}")
        state["last_seen_signature"] = final_signature
        return

    try:
        result = run_audit(file_config)
        print(
            f"[OK] Auditoria executada: {file_name} | "
            f"Status: {result.get('status')} | "
            f"Alterações: {result.get('changes')}"
        )
        state["last_seen_signature"] = final_signature
        state["last_processed_signature"] = final_signature
    except Exception as exc:
        print(f"[ERRO] Falha na auditoria de {file_name}: {exc}")
        log_error(f"Falha na auditoria de {file_name}: {exc}")
    finally:
        time.sleep(cooldown_seconds)


def start_monitor() -> None:
    """Inicia o loop contínuo de monitoramento das planilhas configuradas."""
    config = load_config()
    monitored_files = config.get("monitored_files", [])

    if not monitored_files:
        print("[ERRO] Nenhum arquivo configurado para monitoramento.")
        return

    polling_interval = int(config.get("monitor_polling_interval", 30))
    cooldown_seconds = int(config.get("monitor_cooldown_seconds", 15))
    file_states = _initialize_file_states(monitored_files)

    print("[START] Monitoramento iniciado por LastWriteTime")
    print("[INFO] Pressione CTRL + C para parar.")

    try:
        while True:
            for file_config in monitored_files:
                state_key = str(Path(file_config["current_file"]))
                file_name = file_config.get("name", Path(state_key).name)

                try:
                    _process_monitored_file(
                        file_config=file_config,
                        state=file_states[state_key],
                        cooldown_seconds=cooldown_seconds,
                    )
                except Exception as exc:
                    print(f"[ERRO] Monitoramento de {file_name}: {exc}")
                    log_error(f"Erro monitorando {file_name}: {exc}")

            time.sleep(polling_interval)
    except KeyboardInterrupt:
        print("[STOP] Monitoramento encerrado.")


if __name__ == "__main__":
    start_monitor()
