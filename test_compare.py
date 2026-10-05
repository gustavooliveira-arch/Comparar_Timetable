from io import BytesIO

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.workbook import Workbook

from compare import compare_positional, load_timetable, normalize_frame
from export import build_updated_excel


def _xlsx(df: pd.DataFrame, sheet: str = "TIMETABLE") -> BytesIO:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet, index=False)
    buf.seek(0)
    return buf


def test_positional_detects_cell_change_and_new_row():
    old = normalize_frame(
        pd.DataFrame(
            {
                "Dia": ["Seg", "Ter"],
                "Aula": ["Math", "Hist"],
                "Sala": ["A1", "B2"],
            }
        )
    )
    new = normalize_frame(
        pd.DataFrame(
            {
                "Dia": ["Seg", "Ter", "Qua"],
                "Aula": ["Math", "Geo", "Bio"],
                "Sala": ["A1", "B2", "C3"],
            }
        )
    )
    result = compare_positional(old, new)
    assert len(result.modified) == 1
    assert result.modified[0].column == "Aula"
    assert result.modified[0].old == "Hist"
    assert result.modified[0].new == "Geo"
    assert len(result.added_rows) == 1
    assert result.added_rows.iloc[0]["Dia"] == "Qua"


def test_load_timetable_reads_named_sheet():
    buf = _xlsx(pd.DataFrame({"Dia": ["Seg"], "Aula": ["Math"]}))
    df = load_timetable(buf)
    assert list(df.columns) == ["Dia", "Aula"]
    assert df.iloc[0]["Aula"] == "Math"


def _styled_old_workbook() -> bytes:
    wb = Workbook()
    extra = wb.active
    extra.title = "CAPA"
    extra["A1"] = "Capa"
    extra["A1"].font = Font(bold=True, color="FF0000")
    ws = wb.create_sheet("TIMETABLE")
    ws["A1"] = "Dia"
    ws["B1"] = "Aula"
    ws["C1"] = "Sala"
    ws["A2"] = "Seg"
    ws["B2"] = "Math"
    ws["C2"] = "A1"
    ws["A3"] = "Ter"
    ws["B3"] = "Hist"
    ws["C3"] = "B2"
    ws.column_dimensions["B"].width = 22
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_export_keeps_other_sheets_and_applies_changes():
    old_bytes = _styled_old_workbook()
    old = normalize_frame(pd.DataFrame({"Dia": ["Seg", "Ter"], "Aula": ["Math", "Hist"], "Sala": ["A1", "B2"]}))
    new = normalize_frame(
        pd.DataFrame({"Dia": ["Seg", "Ter", "Qua"], "Aula": ["Math", "Geo", "Bio"], "Sala": ["A1", "B2", "C3"]})
    )
    result = compare_positional(old, new)
    out = build_updated_excel(old_bytes, result, "TIMETABLE")
    wb = load_workbook(BytesIO(out))
    assert wb.sheetnames == ["CAPA", "TIMETABLE"]
    assert wb["CAPA"]["A1"].value == "Capa"
    assert wb["CAPA"]["A1"].font.bold is True
    ws = wb["TIMETABLE"]
    assert ws["B3"].value == "Geo"
    assert ws["B3"].fill.fgColor.rgb in ("00FFF2CC", "FFF2CC")
    assert ws["A4"].value == "Qua"
    assert ws["B4"].value == "Bio"
    assert ws["B4"].fill.fgColor.rgb in ("00C6EFCE", "C6EFCE")
    assert ws.column_dimensions["B"].width == 22


def test_cenario_etapa_and_tp_by_local_rec(tmp_path):
    from datetime import time as dt_time

    from cenario import build_cenario_excel, tp_for_local_rec

    assert tp_for_local_rec("GRITA") == dt_time(1, 30)
    assert tp_for_local_rec("GTRIT") == dt_time(0, 45)
    assert tp_for_local_rec("GECOM") == dt_time(0, 45)

    modelo = tmp_path / "modelo.xlsx"
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "GRUPO"
    ws["A2"] = "EMPRESA"
    ws["B2"] = "ETAPA/SEÇÃO"
    ws["C2"] = "LOCAL (REC.)"
    ws["D2"] = "T.P."
    ws["E2"] = "SERVIÇO"
    ws["A3"] = 1001
    ws["B3"] = 9
    ws["C3"] = "XXX"
    ws["D3"] = dt_time(0, 45)
    ws["E3"] = "OLD"
    wb.save(modelo)

    timetable = pd.DataFrame(
        {
            "EMPRESA": ["1001", "1001"],
            "SERVIÇO": ["SVC1", "SVC2"],
            "LOCAL (REC.)": ["GRITA", "GECOM"],
        }
    )
    out = build_cenario_excel(timetable, modelo)
    result = load_workbook(BytesIO(out))
    ws = result.active
    assert ws["B3"].value == 1
    assert ws["B4"].value == 1
    assert ws["C3"].value == "GRITA"
    assert ws["D3"].value == dt_time(1, 30)
    assert ws["D4"].value == dt_time(0, 45)
    assert ws["E3"].value == "SVC1"
    assert ws["E4"].value == "SVC2"


def test_alignment_inserts_removed_rows_in_new_preview():
    from compare import build_aligned_preview, kept_timetables

    old = normalize_frame(
        pd.DataFrame(
            {
                "Dia": ["Seg", "Ter", "Qua"],
                "Aula": ["Math", "Hist", "Bio"],
            }
        )
    )
    new = normalize_frame(
        pd.DataFrame(
            {
                "Dia": ["Seg", "Qua"],
                "Aula": ["Math", "Bio"],
            }
        )
    )
    result = compare_positional(old, new)

    assert len(result.removed_rows) == 1
    assert result.removed_rows.iloc[0]["Dia"] == "Ter"
    assert [("removed" if k == "removed" else k) for k, *_ in result.alignment].count("removed") == 1

    old_view, new_view, kinds = build_aligned_preview(old, new, result)
    assert len(old_view) == len(new_view) == 3
    assert kinds == ["match", "removed", "match"]
    assert new_view.iloc[1]["Dia"] == "Ter"
    assert new_view.iloc[1]["Aula"] == "Hist"
    assert list(old_view["Dia"]) == ["Seg", "Ter", "Qua"]
    assert list(new_view["Dia"]) == ["Seg", "Ter", "Qua"]

    kept_new, kept_old = kept_timetables(old, new, result)
    assert list(kept_new["Dia"]) == ["Seg", "Qua"]
    assert list(kept_old["Dia"]) == ["Seg", "Qua"]
    assert len(kept_new) == 2


def test_kept_timetables_drops_added_rows():
    from compare import kept_timetables

    old = normalize_frame(
        pd.DataFrame({"Dia": ["Seg", "Ter"], "Aula": ["Math", "Hist"]})
    )
    new = normalize_frame(
        pd.DataFrame(
            {
                "Dia": ["Seg", "Ter", "Qua"],
                "Aula": ["Math", "Geo", "Bio"],
            }
        )
    )
    result = compare_positional(old, new)
    kept_new, kept_old = kept_timetables(old, new, result)
    assert list(kept_new["Dia"]) == ["Seg", "Ter"]
    assert list(kept_new["Aula"]) == ["Math", "Geo"]
    assert list(kept_old["Aula"]) == ["Math", "Hist"]
