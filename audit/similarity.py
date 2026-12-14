"""Detecção inteligente de colunas copiadas/derivadas e tradução de fórmulas."""

from typing import Any

from openpyxl import Workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from audit.normalizer import (
    build_event,
    classify_change_type,
    is_formula,
    normalize_formula,
    normalize_value,
)
from audit.workbook_reader import get_header_map, get_sparse_column_cells


def translate_expected_formula(
    source_formula: str,
    origin_coord: str,
    target_coord: str,
) -> str:
    """Traduz uma fórmula relativa da origem para a coordenada de destino."""
    try:
        return Translator(
            source_formula,
            origin=origin_coord,
        ).translate_formula(target_coord)
    except Exception:
        return source_formula


def values_match_with_formula_translation(
    expected_value: Any,
    target_value: Any,
) -> bool:
    """Compara valor/fórmula esperada com o valor/fórmula real de destino."""
    if is_formula(expected_value) and is_formula(target_value):
        return normalize_formula(expected_value) == normalize_formula(target_value)
    if not is_formula(expected_value) and not is_formula(target_value):
        return normalize_value(expected_value) == normalize_value(target_value)
    return False


def calculate_smart_column_similarity(
    source_ws: Worksheet,
    target_ws: Worksheet,
    source_col: int,
    target_col: int,
    start_row: int,
) -> float:
    """Calcula similaridade entre colunas comparando valores e fórmulas traduzidas."""
    source_cells = get_sparse_column_cells(source_ws, source_col, start_row)
    target_cells = get_sparse_column_cells(target_ws, target_col, start_row)

    all_rows = set(source_cells).union(target_cells)
    if not all_rows:
        return 0.0

    matches = 0
    for row_number in all_rows:
        source_cell = source_cells.get(row_number)
        target_cell = target_cells.get(row_number)
        if source_cell is None or target_cell is None:
            continue

        expected_value = source_cell.value
        if is_formula(expected_value):
            expected_value = translate_expected_formula(
                expected_value,
                source_cell.coordinate,
                target_cell.coordinate,
            )

        if values_match_with_formula_translation(expected_value, target_cell.value):
            matches += 1

    return matches / len(all_rows)


def classify_added_column(
    similarity: float,
    copied_threshold: float,
    derived_threshold: float,
) -> str:
    """Classifica uma coluna adicionada como copiada, derivada ou nova."""
    if similarity >= copied_threshold:
        return "COLUMN_COPIED"
    if similarity >= derived_threshold:
        return "COLUMN_DERIVED"
    return "COLUMN_ADDED"


def find_probable_copied_column_across_workbook(
    current_ws: Worksheet,
    current_wb: Workbook,
    backup_wb: Workbook,
    added_column_number: int,
    ignored_sheets: list[str] | tuple[str, ...],
    header_row: int,
    min_header_count: int,
    similarity_threshold: float = 0.0,
) -> tuple[str | None, str | None, int | None, float]:
    """Busca em todo o workbook a coluna de origem mais similar à coluna adicionada."""
    best_sheet_name: str | None = None
    best_column_name: str | None = None
    best_column_number: int | None = None
    best_similarity = 0.0

    for source_sheet_name in backup_wb.sheetnames:
        if source_sheet_name in ignored_sheets:
            continue

        source_ws = backup_wb[source_sheet_name]
        source_headers = get_header_map(source_ws, header_row)
        if len(source_headers) < min_header_count:
            continue

        for source_col_name, source_col_num in source_headers.items():
            similarity = calculate_smart_column_similarity(
                source_ws=source_ws,
                target_ws=current_ws,
                source_col=source_col_num,
                target_col=added_column_number,
                start_row=header_row + 1,
            )

            # Se a origem também foi alterada no salvamento atual, compara contra ela
            if source_sheet_name in current_wb.sheetnames:
                current_source_ws = current_wb[source_sheet_name]
                current_source_headers = get_header_map(current_source_ws, header_row)
                current_source_col = current_source_headers.get(source_col_name)

                is_target_itself = (
                    source_sheet_name == current_ws.title
                    and current_source_col == added_column_number
                )

                if current_source_col is not None and not is_target_itself:
                    current_similarity = calculate_smart_column_similarity(
                        source_ws=current_source_ws,
                        target_ws=current_ws,
                        source_col=current_source_col,
                        target_col=added_column_number,
                        start_row=header_row + 1,
                    )
                    similarity = max(similarity, current_similarity)

            if similarity > best_similarity:
                best_similarity = similarity
                best_sheet_name = source_sheet_name
                best_column_name = source_col_name
                best_column_number = source_col_num

    if best_similarity >= similarity_threshold:
        return best_sheet_name, best_column_name, best_column_number, best_similarity

    return None, None, None, best_similarity


def compare_copied_column_exceptions(
    source_ws: Worksheet,
    target_ws: Worksheet,
    source_col: int,
    target_col: int,
    header_row: int,
    target_sheet_name: str,
    timestamp: str,
    user: str,
    computer: str,
) -> list[dict[str, str]]:
    """Registra apenas as células da coluna copiada que divergiram da origem."""
    changes: list[dict[str, str]] = []
    start_row = header_row + 1

    source_cells = get_sparse_column_cells(source_ws, source_col, start_row)
    target_cells = get_sparse_column_cells(target_ws, target_col, start_row)

    for row_number in sorted(set(source_cells).union(target_cells)):
        source_cell = source_cells.get(row_number)
        target_cell = target_cells.get(row_number)

        source_value = source_cell.value if source_cell is not None else None
        target_value = target_cell.value if target_cell is not None else None
        target_coordinate = (
            target_cell.coordinate
            if target_cell is not None
            else f"{get_column_letter(target_col)}{row_number}"
        )

        expected_value = source_value
        if source_cell is not None and is_formula(source_value):
            expected_value = translate_expected_formula(
                source_value,
                source_cell.coordinate,
                target_coordinate,
            )

        if values_match_with_formula_translation(expected_value, target_value):
            continue

        change_type = _classify_copied_exception_type(expected_value, target_value)
        changes.append(
            build_event(
                timestamp=timestamp,
                user=user,
                computer=computer,
                sheet=target_sheet_name,
                cell=target_coordinate,
                event_group="CONTENT",
                change_type=change_type,
                old_value=normalize_value(expected_value),
                new_value=normalize_value(target_value),
            )
        )

    return changes


def _classify_copied_exception_type(expected_value: Any, target_value: Any) -> str:
    """Classifica o tipo de divergência pontual em uma coluna copiada."""
    expected_is_formula = is_formula(expected_value)
    target_is_formula = is_formula(target_value)
    target_is_empty = normalize_value(target_value) == ""

    if expected_is_formula and target_is_empty:
        return "COPIED_FORMULA_REMOVED"
    if expected_is_formula and not target_is_formula:
        return "COPIED_FORMULA_REPLACED_WITH_VALUE"
    if expected_is_formula and target_is_formula:
        return "COPIED_FORMULA_CHANGED"
    if target_is_formula:
        return "FORMULA_ADDED_IN_COPIED_COLUMN"
    if target_is_empty:
        return "COPIED_COLUMN_VALUE_REMOVED"
    if normalize_value(expected_value) == "":
        return "VALUE_ADDED_IN_COPIED_COLUMN"
    return "COPIED_COLUMN_VALUE_CHANGED"


def compare_derived_column_content(
    current_ws: Worksheet,
    backup_ws: Worksheet,
    sheet_name: str,
    current_col: int,
    backup_col: int,
    header_row: int,
    timestamp: str,
    user: str,
    computer: str,
) -> list[dict[str, str]]:
    """Compara uma coluna derivada contra sua coluna base usando modo esparso."""
    changes: list[dict[str, str]] = []
    start_row = header_row + 1

    current_cells = get_sparse_column_cells(current_ws, current_col, start_row)
    backup_cells = get_sparse_column_cells(backup_ws, backup_col, start_row)

    for row_number in sorted(set(current_cells).union(backup_cells)):
        old_raw = backup_cells[row_number].value if row_number in backup_cells else None
        new_raw = current_cells[row_number].value if row_number in current_cells else None

        old_value = normalize_value(old_raw)
        new_value = normalize_value(new_raw)
        if old_value == new_value:
            continue

        change_type = classify_change_type(
            old_raw,
            new_raw,
            prefix="DERIVED_",
            empty_label="DERIVED_CELL_CHANGED",
            filled_label="DERIVED_CELL_CHANGED",
            changed_label="DERIVED_CELL_CHANGED",
        )
        # Mantém o nome histórico quando uma fórmula é adicionada na coluna derivada
        if change_type == "DERIVED_FORMULA_ADDED":
            change_type = "FORMULA_ADDED_IN_DERIVED_COLUMN"

        changes.append(
            build_event(
                timestamp=timestamp,
                user=user,
                computer=computer,
                sheet=sheet_name,
                cell=f"{get_column_letter(current_col)}{row_number}",
                event_group="CONTENT",
                change_type=change_type,
                old_value=old_value,
                new_value=new_value,
            )
        )

    return changes
