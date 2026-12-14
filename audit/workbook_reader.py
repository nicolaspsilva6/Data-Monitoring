"""Leitura esparsa de planilhas, mapeamento de cabeçalhos e metadados de auditoria."""

import getpass
import socket
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from audit.normalizer import is_formula, normalize_value


def get_header_map(ws: Worksheet, header_row: int) -> dict[str, int]:
    """Mapeia nomes de cabeçalho para índices de coluna usando acesso esparso.

    Cabeçalhos duplicados recebem o sufixo ``__COPY_<COL_LETTER>`` para
    garantir unicidade sem perder a referência da coluna.
    """
    header_cells: list[tuple[int, str]] = []

    for cell in ws._cells.values():
        if cell.row != header_row or cell.value is None:
            continue

        header_name = str(cell.value).strip()
        if header_name:
            header_cells.append((cell.column, header_name))

    header_cells.sort(key=lambda item: item[0])

    headers: dict[str, int] = {}
    seen_headers: dict[str, int] = {}

    for col, header_name in header_cells:
        if header_name not in seen_headers:
            seen_headers[header_name] = 1
            unique_name = header_name
        else:
            seen_headers[header_name] += 1
            unique_name = f"{header_name}__COPY_{get_column_letter(col)}"

        headers[unique_name] = col

    return headers


def get_sparse_column_cells(
    ws: Worksheet,
    column_number: int,
    start_row: int,
) -> dict[int, Any]:
    """Retorna apenas as células preenchidas de uma coluna indexadas por linha."""
    return {
        cell.row: cell
        for cell in ws._cells.values()
        if cell.column == column_number
        and cell.row >= start_row
        and normalize_value(cell.value) != ""
    }


def analyze_column_content(
    ws: Worksheet,
    column_number: int,
    header_row: int,
) -> dict[str, Any]:
    """Classifica o conteúdo de uma coluna (FORMULAS, VALUES, MIXED ou EMPTY)."""
    formula_count = 0
    value_count = 0

    for cell in ws._cells.values():
        if cell.column != column_number or cell.row <= header_row:
            continue

        raw_value = cell.value
        if normalize_value(raw_value) == "":
            continue

        if is_formula(raw_value):
            formula_count += 1
        else:
            value_count += 1

    if formula_count > 0 and value_count == 0:
        content_type = "FORMULAS"
    elif value_count > 0 and formula_count == 0:
        content_type = "VALUES"
    elif formula_count > 0 and value_count > 0:
        content_type = "MIXED"
    else:
        content_type = "EMPTY"

    return {
        "content_type": content_type,
        "formula_count": formula_count,
        "value_count": value_count,
        "affected_cells": formula_count + value_count,
    }


def build_column_content_description(column_content: dict[str, Any]) -> str:
    """Gera descrição legível do conteúdo de uma coluna para o log."""
    content_type = column_content["content_type"]

    if content_type == "FORMULAS":
        return f'{column_content["formula_count"]} fórmulas'
    if content_type == "VALUES":
        return f'{column_content["value_count"]} valores'
    if content_type == "MIXED":
        return (
            f'{column_content["formula_count"]} fórmulas e '
            f'{column_content["value_count"]} valores'
        )
    return "coluna vazia"


def get_audit_metadata(workbook_path: str | Any) -> tuple[str, str]:
    """Extrai usuário e máquina da aba ``_AuditMeta`` com fallback para o SO."""
    default_user = getpass.getuser()
    default_computer = socket.gethostname()

    wb = None
    try:
        wb = load_workbook(workbook_path, data_only=True, read_only=True)
        if "_AuditMeta" not in wb.sheetnames:
            return default_user, default_computer

        ws = wb["_AuditMeta"]
        metadata: dict[str, Any] = {}

        for row in ws.iter_rows(min_row=2, max_col=2, values_only=True):
            field_name, field_value = row
            if field_name is not None:
                metadata[str(field_name).strip()] = field_value

        user = metadata.get("last_editor") or default_user
        computer = metadata.get("machine_name") or default_computer
        return str(user), str(computer)
    except Exception:
        return default_user, default_computer
    finally:
        if wb is not None:
            wb.close()
