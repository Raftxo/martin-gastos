"""Adaptador compatible con el comportamiento histórico de fill_excel_v9."""

try:
    from web_app.fill_excel_core import (
        DIAS_ES,
        MONTHS,
        REGION_ABBR,
        TRUCK_MAP,
        _should_assign_breakfast,
        convert_to_pdf,
        export_preview_png,
        fill_excel,
        get_destinos_for_province,
        parse_csv_for_unknowns,
        save_destino,
        set_digits,
        set_digits_right_aligned,
        write_safe,
    )
    from web_app.parse_tacografo import parse_csv_shifts
except ImportError:
    from fill_excel_core import (
        DIAS_ES,
        MONTHS,
        REGION_ABBR,
        TRUCK_MAP,
        _should_assign_breakfast,
        convert_to_pdf,
        export_preview_png,
        fill_excel,
        get_destinos_for_province,
        parse_csv_for_unknowns,
        save_destino,
        set_digits,
        set_digits_right_aligned,
        write_safe,
    )
    from parse_tacografo import parse_csv_shifts
