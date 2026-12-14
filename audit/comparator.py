"""Comparação estrutural e de conteúdo entre duas versões de um workbook Excel."""

from datetime import datetime
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from audit.normalizer import (
    build_content_change,
    build_event,
    is_formula,
    normalize_value,
)
from audit.similarity import (
    classify_added_column,
    compare_copied_column_exceptions,
    compare_derived_column_content,
    find_probable_copied_column_across_workbook,
)
from audit.workbook_reader import (
    analyze_column_content,
    build_column_content_description,
    get_audit_metadata,
    get_header_map,
    get_sparse_column_cells,
)


def _register_new_sheet_content(
    ws: Worksheet,
    sheet_name: str,
    timestamp: str,
    user: str,
    computer: str,
) -> list[dict[str, str]]:
    """Registra todas as células preenchidas em uma aba recém-adicionada."""
    changes: list[dict[str, str]] = []
    for cell in ws._cells.values():
        value = normalize_value(cell.value)
        if not value:
            continue
        changes.append(
            build_event(
                timestamp=timestamp,
                user=user,
                computer=computer,
                sheet=sheet_name,
                cell=cell.coordinate,
                event_group="CONTENT",
                change_type="CELL_FILLED",
                old_value="",
                new_value=value,
            )
        )
    return changes


def _register_column_cells(
    ws: Worksheet,
    sheet_name: str,
    column_number: int,
    header_row: int,
    timestamp: str,
    user: str,
    computer: str,
    *,
    is_removal: bool,
) -> list[dict[str, str]]:
    """Registra células preenchidas de uma coluna adicionada ou removida."""
    changes: list[dict[str, str]] = []
    for cell in ws._cells.values():
        if cell.column != column_number or cell.row <= header_row:
            continue

        raw_value = cell.value
        value = normalize_value(raw_value)
        if not value:
            continue

        if is_removal:
            change_type = "CELL_CLEARED"
            old_val, new_val = value, ""
        else:
            change_type = (
                "FORMULA_ADDED_IN_NEW_COLUMN"
                if is_formula(raw_value)
                else "VALUE_ADDED_IN_NEW_COLUMN"
            )
            old_val, new_val = "", value

        changes.append(
            build_event(
                timestamp=timestamp,
                user=user,
                computer=computer,
                sheet=sheet_name,
                cell=cell.coordinate,
                event_group="CONTENT",
                change_type=change_type,
                old_value=old_val,
                new_value=new_val,
            )
        )
    return changes


def _compare_common_column_content(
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
    """Compara o conteúdo de uma coluna presente em ambas as versões."""
    changes: list[dict[str, str]] = []
    start_row = header_row + 1

    current_cells = get_sparse_column_cells(current_ws, current_col, start_row)
    backup_cells = get_sparse_column_cells(backup_ws, backup_col, start_row)

    for row_number in sorted(set(current_cells).union(backup_cells)):
        old_raw = backup_cells[row_number].value if row_number in backup_cells else None
        new_raw = current_cells[row_number].value if row_number in current_cells else None

        change = build_content_change(
            timestamp=timestamp,
            user=user,
            computer=computer,
            sheet_name=sheet_name,
            cell_coordinate=f"{get_column_letter(current_col)}{row_number}",
            old_raw_value=old_raw,
            new_raw_value=new_raw,
        )
        if change:
            changes.append(change)

    return changes


def _compare_sparse_cell_maps(
    current_cells: dict[str, Any],
    backup_cells: dict[str, Any],
    sheet_name: str,
    timestamp: str,
    user: str,
    computer: str,
    *,
    track_cell_fills: bool,
) -> list[dict[str, str]]:
    """Compara dois mapas esparsos `{coordenada: valor}`."""
    changes: list[dict[str, str]] = []
    for coordinate in sorted(set(current_cells).union(backup_cells)):
        change = build_content_change(
            timestamp=timestamp,
            user=user,
            computer=computer,
            sheet_name=sheet_name,
            cell_coordinate=coordinate,
            old_raw_value=backup_cells.get(coordinate),
            new_raw_value=current_cells.get(coordinate),
        )
        if not change:
            continue
        if change["change_type"] == "CELL_FILLED" and not track_cell_fills:
            continue
        changes.append(change)
    return changes


def _extract_non_empty_cells(
    ws: Worksheet,
    *,
    excluded_columns: set[int] | None = None,
    header_row: int | None = None,
) -> dict[str, Any]:
    """Extrai células não vazias, opcionalmente ignorando colunas já mapeadas."""
    cells: dict[str, Any] = {}
    for cell in ws._cells.values():
        if header_row is not None and cell.row == header_row:
            continue
        if (
            excluded_columns is not None
            and header_row is not None
            and cell.row > header_row
            and cell.column in excluded_columns
        ):
            continue
        if normalize_value(cell.value) != "":
            cells[cell.coordinate] = cell.value
    return cells


def _process_added_column(
    *,
    column_name: str,
    current_col: int,
    current_ws: Worksheet,
    current_wb: Workbook,
    backup_wb: Workbook,
    sheet_name: str,
    ignored_sheets: list[str] | tuple[str, ...],
    header_row: int,
    min_header_count: int,
    detect_copied_columns: bool,
    copied_column_exact_threshold: float,
    derived_column_threshold: float,
    track_content_in_added_columns: bool,
    now: str,
    user: str,
    computer: str,
) -> list[dict[str, str]]:
    """Analisa, classifica e registra alterações de uma coluna recém-adicionada."""
    changes: list[dict[str, str]] = []
    col_letter = get_column_letter(current_col)
    column_content = analyze_column_content(current_ws, current_col, header_row)
    content_type = column_content["content_type"]
    content_description = build_column_content_description(column_content)

    added_type_map = {
        "FORMULAS": "COLUMN_ADDED_WITH_FORMULAS",
        "VALUES": "COLUMN_ADDED_WITH_VALUES",
        "MIXED": "COLUMN_ADDED_WITH_MIXED_CONTENT",
    }
    change_type = added_type_map.get(content_type, "COLUMN_ADDED_EMPTY")
    old_value = ""
    new_value = (
        f'Coluna "{column_name}" ({col_letter}) adicionada na aba "{sheet_name}" | '
        f"Conteúdo: {content_description}"
    )

    source_sheet_name = None
    source_column_name = None
    source_column_number = None
    is_copied_column = False
    is_derived_column = False

    if detect_copied_columns:
        (
            source_sheet_name,
            source_column_name,
            source_column_number,
            similarity,
        ) = find_probable_copied_column_across_workbook(
            current_ws=current_ws,
            current_wb=current_wb,
            backup_wb=backup_wb,
            added_column_number=current_col,
            ignored_sheets=ignored_sheets,
            header_row=header_row,
            min_header_count=min_header_count,
            similarity_threshold=0.0,
        )

        classified_type = classify_added_column(
            similarity=similarity,
            copied_threshold=copied_column_exact_threshold,
            derived_threshold=derived_column_threshold,
        )

        if source_column_name and source_column_number is not None:
            source_col_letter = get_column_letter(source_column_number)

            if classified_type == "COLUMN_COPIED":
                is_copied_column = True
                prefix_map = {
                    "FORMULAS": "FORMULA_COLUMN_COPIED",
                    "VALUES": "VALUE_COLUMN_COPIED",
                }
                event_prefix = prefix_map.get(content_type, "MIXED_COLUMN_COPIED")
                scope_suffix = (
                    "WITHIN_SHEET"
                    if source_sheet_name == sheet_name
                    else "FROM_OTHER_SHEET"
                )
                change_type = f"{event_prefix}_{scope_suffix}"
                old_value = (
                    f'Coluna "{source_column_name}" ({source_col_letter}) '
                    f'da aba "{source_sheet_name}"'
                )
                new_value = (
                    f'Copiada para a coluna "{column_name}" ({col_letter}) '
                    f'da aba "{sheet_name}" | Conteúdo: {content_description} | '
                    f"Similaridade: {round(similarity * 100, 2)}%"
                )

            elif classified_type == "COLUMN_DERIVED":
                is_derived_column = True
                change_type = "COLUMN_DERIVED"
                old_value = (
                    f'Base provável: coluna "{source_column_name}" '
                    f'({source_col_letter}) da aba "{source_sheet_name}"'
                )
                new_value = (
                    f'Coluna derivada "{column_name}" ({col_letter}) '
                    f'na aba "{sheet_name}" | Conteúdo: {content_description} | '
                    f"Similaridade: {round(similarity * 100, 2)}%"
                )

    changes.append(
        build_event(
            timestamp=now,
            user=user,
            computer=computer,
            sheet=sheet_name,
            cell=col_letter,
            event_group="STRUCTURE",
            change_type=change_type,
            old_value=old_value,
            new_value=new_value,
        )
    )

    if is_copied_column and source_sheet_name is not None and source_column_number is not None:
        if source_sheet_name in current_wb.sheetnames:
            source_ws = current_wb[source_sheet_name]
            source_headers_current = get_header_map(source_ws, header_row)
            source_col_for_comparison = source_headers_current.get(
                source_column_name or "",
                source_column_number,
            )
        else:
            source_ws = backup_wb[source_sheet_name]
            source_col_for_comparison = source_column_number

        changes.extend(
            compare_copied_column_exceptions(
                source_ws=source_ws,
                target_ws=current_ws,
                source_col=source_col_for_comparison,
                target_col=current_col,
                header_row=header_row,
                target_sheet_name=sheet_name,
                timestamp=now,
                user=user,
                computer=computer,
            )
        )
        return changes

    if not track_content_in_added_columns:
        return changes

    if is_derived_column and source_sheet_name is not None and source_column_number is not None:
        changes.extend(
            compare_derived_column_content(
                current_ws=current_ws,
                backup_ws=backup_wb[source_sheet_name],
                sheet_name=sheet_name,
                current_col=current_col,
                backup_col=source_column_number,
                header_row=header_row,
                timestamp=now,
                user=user,
                computer=computer,
            )
        )
    elif content_type != "EMPTY":
        changes.extend(
            _register_column_cells(
                ws=current_ws,
                sheet_name=sheet_name,
                column_number=current_col,
                header_row=header_row,
                timestamp=now,
                user=user,
                computer=computer,
                is_removal=False,
            )
        )

    return changes


def compare_workbooks(
    current_file: str,
    backup_file: str,
    ignored_sheets: list[str] | tuple[str, ...],
    header_row: int,
    min_header_count: int,
    track_content_in_new_sheets: bool,
    track_content_in_added_columns: bool,
    track_content_in_removed_columns: bool,
    track_content_in_added_rows: bool,
    track_content_in_removed_rows: bool,
    detect_copied_columns: bool,
    copied_column_exact_threshold: float,
    derived_column_threshold: float,
    suppress_content_in_copied_columns: bool,
) -> list[dict[str, str]]:
    """Compara o workbook atual com o backup e retorna a lista de eventos."""
    # Parâmetros mantidos na assinatura por compatibilidade com chamadas externas.
    _ = (
        track_content_in_added_rows,
        track_content_in_removed_rows,
        suppress_content_in_copied_columns,
    )

    changes: list[dict[str, str]] = []
    current_wb: Workbook | None = None
    backup_wb: Workbook | None = None

    try:
        current_wb = load_workbook(current_file, data_only=False)
        backup_wb = load_workbook(backup_file, data_only=False)

        user, computer = get_audit_metadata(current_file)
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        current_sheets = set(current_wb.sheetnames)
        backup_sheets = set(backup_wb.sheetnames)

        for sheet_name in sorted(current_sheets.union(backup_sheets)):
            if sheet_name in ignored_sheets:
                continue

            if sheet_name not in current_sheets:
                changes.append(
                    build_event(
                        timestamp=now,
                        user=user,
                        computer=computer,
                        sheet=sheet_name,
                        cell="-",
                        event_group="STRUCTURE",
                        change_type="SHEET_REMOVED",
                        old_value="Aba existia",
                        new_value="Aba removida",
                    )
                )
                continue

            if sheet_name not in backup_sheets:
                current_ws = current_wb[sheet_name]
                changes.append(
                    build_event(
                        timestamp=now,
                        user=user,
                        computer=computer,
                        sheet=sheet_name,
                        cell="-",
                        event_group="STRUCTURE",
                        change_type="SHEET_ADDED",
                        old_value="Aba não existia",
                        new_value="Aba adicionada",
                    )
                )
                if track_content_in_new_sheets:
                    changes.extend(
                        _register_new_sheet_content(
                            current_ws, sheet_name, now, user, computer
                        )
                    )
                continue

            current_ws = current_wb[sheet_name]
            backup_ws = backup_wb[sheet_name]

            current_headers = get_header_map(current_ws, header_row)
            backup_headers = get_header_map(backup_ws, header_row)

            current_header_names = set(current_headers)
            backup_header_names = set(backup_headers)

            common_columns = sorted(
                current_header_names.intersection(backup_header_names),
                key=lambda name: current_headers[name],
            )

            has_reliable_headers = (
                len(current_headers) >= min_header_count
                and len(backup_headers) >= min_header_count
                and len(common_columns) >= 1
            )

            if not has_reliable_headers:
                changes.extend(
                    _compare_sparse_cell_maps(
                        _extract_non_empty_cells(current_ws),
                        _extract_non_empty_cells(backup_ws),
                        sheet_name,
                        now,
                        user,
                        computer,
                        track_cell_fills=True,
                    )
                )
                continue

            added_columns = sorted(
                current_header_names - backup_header_names,
                key=lambda name: current_headers[name],
            )
            removed_columns = sorted(
                backup_header_names - current_header_names,
                key=lambda name: backup_headers[name],
            )

            for column_name in added_columns:
                changes.extend(
                    _process_added_column(
                        column_name=column_name,
                        current_col=current_headers[column_name],
                        current_ws=current_ws,
                        current_wb=current_wb,
                        backup_wb=backup_wb,
                        sheet_name=sheet_name,
                        ignored_sheets=ignored_sheets,
                        header_row=header_row,
                        min_header_count=min_header_count,
                        detect_copied_columns=detect_copied_columns,
                        copied_column_exact_threshold=copied_column_exact_threshold,
                        derived_column_threshold=derived_column_threshold,
                        track_content_in_added_columns=track_content_in_added_columns,
                        now=now,
                        user=user,
                        computer=computer,
                    )
                )

            for column_name in removed_columns:
                backup_col = backup_headers[column_name]
                changes.append(
                    build_event(
                        timestamp=now,
                        user=user,
                        computer=computer,
                        sheet=sheet_name,
                        cell=get_column_letter(backup_col),
                        event_group="STRUCTURE",
                        change_type="COLUMN_REMOVED",
                        old_value=f"Coluna removida: {column_name}",
                        new_value="",
                    )
                )
                if track_content_in_removed_columns:
                    changes.extend(
                        _register_column_cells(
                            ws=backup_ws,
                            sheet_name=sheet_name,
                            column_number=backup_col,
                            header_row=header_row,
                            timestamp=now,
                            user=user,
                            computer=computer,
                            is_removal=True,
                        )
                    )

            for column_name in common_columns:
                changes.extend(
                    _compare_common_column_content(
                        current_ws=current_ws,
                        backup_ws=backup_ws,
                        sheet_name=sheet_name,
                        current_col=current_headers[column_name],
                        backup_col=backup_headers[column_name],
                        header_row=header_row,
                        timestamp=now,
                        user=user,
                        computer=computer,
                    )
                )

            mapped_columns = set(current_headers.values()).union(
                backup_headers.values()
            )
            changes.extend(
                _compare_sparse_cell_maps(
                    _extract_non_empty_cells(
                        current_ws,
                        excluded_columns=mapped_columns,
                        header_row=header_row,
                    ),
                    _extract_non_empty_cells(
                        backup_ws,
                        excluded_columns=mapped_columns,
                        header_row=header_row,
                    ),
                    sheet_name,
                    now,
                    user,
                    computer,
                    track_cell_fills=True,
                )
            )

        return changes
    finally:
        if current_wb is not None:
            current_wb.close()
        if backup_wb is not None:
            backup_wb.close()
