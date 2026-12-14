"""Normalização de valores/fórmulas e classificação de alterações em células."""

from typing import Any


def normalize_value(value: Any) -> str:
    """Converte valores de célula para string normalizada sem espaços nas pontas."""
    if value is None:
        return ""
    return str(value).strip()


def is_formula(value: Any) -> bool:
    """Indica se o valor bruto da célula representa uma fórmula do Excel."""
    return isinstance(value, str) and value.startswith("=")


def normalize_formula(value: Any) -> str:
    """Normaliza uma fórmula para comparação estrutural (sem espaços e em maiúsculas)."""
    if not is_formula(value):
        return ""
    return "".join(str(value).split()).upper()


def classify_change_type(
    old_raw: Any,
    new_raw: Any,
    *,
    prefix: str = "",
    empty_label: str = "CELL_CLEARED",
    filled_label: str = "CELL_FILLED",
    changed_label: str = "CELL_CHANGED",
) -> str:
    """Classifica o tipo de alteração entre dois valores brutos de célula."""
    old_is_empty = normalize_value(old_raw) == ""
    new_is_empty = normalize_value(new_raw) == ""
    old_is_formula = is_formula(old_raw)
    new_is_formula = is_formula(new_raw)

    if old_is_formula and new_is_empty:
        return f"{prefix}FORMULA_REMOVED"
    if old_is_formula and not new_is_formula:
        return f"{prefix}FORMULA_REPLACED_WITH_VALUE"
    if old_is_formula and new_is_formula:
        return f"{prefix}FORMULA_CHANGED"
    if not old_is_formula and new_is_formula:
        return f"{prefix}FORMULA_ADDED"
    if not old_is_empty and new_is_empty:
        return empty_label
    if old_is_empty and not new_is_empty:
        return filled_label
    return changed_label


def build_event(
    *,
    timestamp: str,
    user: str,
    computer: str,
    sheet: str,
    cell: str,
    event_group: str,
    change_type: str,
    old_value: str,
    new_value: str,
) -> dict[str, str]:
    """Cria um registro padronizado de evento de auditoria."""
    return {
        "timestamp": timestamp,
        "user": user,
        "computer": computer,
        "sheet": sheet,
        "cell": cell,
        "event_group": event_group,
        "change_type": change_type,
        "old_value": old_value,
        "new_value": new_value,
    }


def build_content_change(
    timestamp: str,
    user: str,
    computer: str,
    sheet_name: str,
    cell_coordinate: str,
    old_raw_value: Any,
    new_raw_value: Any,
) -> dict[str, str] | None:
    """Monta registro de alteração de conteúdo caso haja diferença real."""
    old_value = normalize_value(old_raw_value)
    new_value = normalize_value(new_raw_value)

    if old_value == new_value:
        return None

    change_type = classify_change_type(old_raw_value, new_raw_value)

    return build_event(
        timestamp=timestamp,
        user=user,
        computer=computer,
        sheet=sheet_name,
        cell=cell_coordinate,
        event_group="CONTENT",
        change_type=change_type,
        old_value=old_value,
        new_value=new_value,
    )
