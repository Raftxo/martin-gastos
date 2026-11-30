"""Versión web con corte por descanso largo y desayuno según hora y pernocta."""

from datetime import time

GENERATOR_VERSION = "v10 (noviembre 2026)"

try:
    from web_app.fill_excel_core import (
        convert_to_pdf,
        export_preview_png,
        fill_excel as _fill_excel_core,
        get_destinos_for_province,
        parse_csv_for_unknowns as _parse_csv_for_unknowns_core,
        save_destino,
    )
    from web_app.parse_tacografo import (
        extract_destinations,
        parse_csv_shifts as _parse_csv_shifts,
    )
except ImportError:
    from fill_excel_core import (
        convert_to_pdf,
        export_preview_png,
        fill_excel as _fill_excel_core,
        get_destinos_for_province,
        parse_csv_for_unknowns as _parse_csv_for_unknowns_core,
        save_destino,
    )
    from parse_tacografo import (
        extract_destinations,
        parse_csv_shifts as _parse_csv_shifts,
    )


def parse_csv_shifts(file_path: str, encoding: str | None = None):
    return _parse_csv_shifts(
        file_path,
        encoding,
        split_long_rests=True,
    )


def parse_csv_for_unknowns(csv_path: str) -> set:
    return _parse_csv_for_unknowns_core(
        csv_path,
        split_long_rests=True,
    )


def fill_excel(
    excel_path: str,
    csv_path: str,
    location_map: dict,
    manual_shifts: list,
    output_dir: str = ".",
    truck_map_extra: dict | None = None,
    destination_save_map: dict | None = None,
) -> str:
    return _fill_excel_core(
        excel_path=excel_path,
        csv_path=csv_path,
        location_map=location_map,
        manual_shifts=manual_shifts,
        output_dir=output_dir,
        truck_map_extra=truck_map_extra,
        destination_save_map=destination_save_map,
        split_long_rests=True,
        breakfast_cutoff=time(7, 30),
        breakfast_if_overnight_away=True,
    )
