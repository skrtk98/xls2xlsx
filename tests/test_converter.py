import datetime

import pytest
import xlwt
from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText

from xls2xlsx import convert, xls_to_workbook
from xls2xlsx.cli import main


def _style(spec, number_format=None):
    if number_format is None:
        return xlwt.easyxf(spec)
    return xlwt.easyxf(spec, num_format_str=number_format)


@pytest.fixture
def xls_path(tmp_path):
    book = xlwt.Workbook()
    sheet = book.add_sheet("Data", cell_overwrite_ok=True)

    sheet.write(0, 0, "plain")
    sheet.write(0, 1, "=not a formula")
    sheet.write(0, 2, "#N/A")
    sheet.write(0, 3, 12.5)
    sheet.write(0, 4, True)

    sheet.write(1, 0, datetime.datetime(2024, 3, 15, 13, 30), _style("", "yyyy-mm-dd hh:mm"))
    sheet.write(1, 1, datetime.date(2024, 3, 15), _style("", "M/D/YY"))  # built-in id 14
    sheet.write(1, 2, 1.5, _style("", "[h]:mm"))
    sheet.write(1, 3, 1234.5, _style("", "#,##0.00"))
    sheet.write(1, 4, 0.25, _style("", '0.0"%"'))

    sheet.write(2, 0, "styled", _style(
        "font: name Arial, height 280, bold on, italic on, underline single,"
        " struck_out on, colour red;"
        "pattern: pattern solid, fore_colour yellow;"
        "borders: left thin, right medium, top dashed, bottom double,"
        " left_colour blue, bottom_colour green;"
        "alignment: horizontal center, vertical top, wrap on, rotation 45;"
        "protection: cell_locked false, formula_hidden true",
    ))
    sheet.write(2, 1, "super", _style("font: escapement superscript"))
    sheet.write(2, 2, "dots", _style(
        "pattern: pattern fine_dots, fore_colour red, back_colour blue",
    ))

    sheet.write_rich_text(3, 0, [
        "normal ",
        ("bold", xlwt.easyfont("bold on")),
        (" red", xlwt.easyfont("colour red")),
    ])

    # The covered corner cell has its own border, unlike the anchor cell.
    sheet.write_merge(4, 5, 0, 2, "merged")
    sheet.write(5, 2, None, _style("borders: right thick, bottom thick"))

    sheet.col(0).width = 256 * 20
    sheet.col(5).hidden = True
    sheet.row(6).height_mismatch = True
    sheet.row(6).height = 600
    sheet.row(7).hidden = True
    sheet.write(7, 0, "hidden row")

    sheet.panes_frozen = True
    sheet.horz_split_pos = 1
    sheet.vert_split_pos = 1

    hidden = book.add_sheet("Hidden")
    hidden.write(0, 0, "secret")
    hidden.visibility = 1

    path = tmp_path / "sample.xls"
    book.save(str(path))
    return path


@pytest.fixture
def result(xls_path, tmp_path):
    output = tmp_path / "sample.xlsx"
    convert(xls_path, output)
    return load_workbook(output, rich_text=True)


def test_values(result):
    sheet = result["Data"]
    assert sheet["A1"].value == "plain"
    assert sheet["B1"].value == "=not a formula"
    assert sheet["B1"].data_type == "s"
    assert sheet["C1"].value == "#N/A"
    assert sheet["C1"].data_type == "s"
    assert sheet["D1"].value == 12.5
    assert sheet["E1"].value is True


def test_dates_and_number_formats(result):
    sheet = result["Data"]
    assert sheet["A2"].value == datetime.datetime(2024, 3, 15, 13, 30)
    assert sheet["A2"].number_format == "yyyy-mm-dd hh:mm"
    assert sheet["B2"].value == datetime.datetime(2024, 3, 15)
    assert sheet["B2"]._style.numFmtId == 14
    assert sheet["C2"].value == datetime.timedelta(days=1.5)
    assert sheet["C2"].number_format == "[h]:mm"
    assert sheet["D2"].number_format == "#,##0.00"
    assert sheet["E2"].number_format == '0.0"%"'


def test_font_fill_border_alignment_protection(result):
    cell = result["Data"]["A3"]
    font = cell.font
    assert (font.name, font.sz, font.b, font.i, font.u, font.strike) == (
        "Arial", 14, True, True, "single", True,
    )
    assert font.color.rgb == "FFFF0000"
    assert cell.fill.patternType == "solid"
    assert cell.fill.fgColor.rgb == "FFFFFF00"
    assert cell.border.left.style == "thin"
    assert cell.border.left.color.rgb == "FF0000FF"
    assert cell.border.right.style == "medium"
    assert cell.border.top.style == "dashed"
    assert cell.border.bottom.style == "double"
    assert cell.border.bottom.color.rgb == "FF008000"  # BIFF "green" is index 0x11
    assert cell.alignment.horizontal == "center"
    assert cell.alignment.vertical == "top"
    assert cell.alignment.wrap_text
    assert cell.alignment.text_rotation == 45
    assert not cell.protection.locked
    assert cell.protection.hidden

    assert result["Data"]["B3"].font.vertAlign == "superscript"
    dots = result["Data"]["C3"].fill
    assert dots.patternType == "mediumGray"  # xlwt "fine_dots" is BIFF pattern 2
    assert (dots.fgColor.rgb, dots.bgColor.rgb) == ("FFFF0000", "FF0000FF")


def test_rich_text(result):
    value = result["Data"]["A4"].value
    assert isinstance(value, CellRichText)
    assert str(value) == "normal bold red"
    blocks = list(value)
    assert blocks[1].text == "bold"
    assert blocks[1].font.b
    assert blocks[2].font.color.rgb == "FFFF0000"


def test_merged_cells_keep_every_border(result):
    sheet = result["Data"]
    assert [str(r) for r in sheet.merged_cells.ranges] == ["A5:C6"]
    assert sheet["A5"].value == "merged"
    assert sheet["C6"].border.right.style == "thick"
    assert sheet["C6"].border.bottom.style == "thick"


def test_merge_anchor_style_is_not_spread(xls_path):
    # Checked in memory: openpyxl's loader copies anchor borders around merges.
    sheet = xls_to_workbook(xls_path)["Data"]
    assert sheet["A5"].border.right.style is None
    assert sheet["C6"].border.right.style == "thick"


def test_dimensions_and_view(result):
    sheet = result["Data"]
    assert sheet.column_dimensions["A"].width == 20
    assert sheet.column_dimensions["F"].hidden
    assert sheet.row_dimensions[7].height == 30
    assert sheet.row_dimensions[8].hidden
    assert sheet.freeze_panes == "B2"
    assert result["Hidden"].sheet_state == "hidden"
    assert result.active.title == "Data"


def test_default_font_becomes_normal_style(result):
    assert result._named_styles["Normal"].font.name == "Arial"
    assert result._fonts[0].name == "Arial"


def test_in_memory_workbook(xls_path):
    workbook = xls_to_workbook(xls_path)
    assert workbook.sheetnames == ["Data", "Hidden"]
    assert workbook["Data"]["B2"].number_format == "mm-dd-yy"


def test_cli(xls_path, capsys):
    assert main([str(xls_path)]) == 0
    output = xls_path.with_suffix(".xlsx")
    assert output.exists()
    with pytest.raises(SystemExit):
        main([str(xls_path)])
    assert "already exists" in capsys.readouterr().err
    assert main([str(xls_path), "--force"]) == 0


def test_cli_reports_unreadable_input(tmp_path, capsys):
    bogus = tmp_path / "bogus.xls"
    bogus.write_bytes(b"not an xls file")
    assert main([str(bogus), str(tmp_path / "out.xlsx")]) == 1
    assert "bogus.xls" in capsys.readouterr().err


def _save(tmp_path, build):
    book = xlwt.Workbook()
    build(book)
    path = tmp_path / "case.xls"
    book.save(str(path))
    output = tmp_path / "case.xlsx"
    convert(path, output)
    return load_workbook(output)


def test_control_characters_are_escaped(tmp_path):
    def build(book):
        sheet = book.add_sheet("S")
        sheet.write(0, 0, "A\x01B")
        sheet.write(0, 1, "_x0041_")

    sheet = _save(tmp_path, build)["S"]
    assert sheet["A1"].value == "A_x0001_B"
    assert sheet["B1"].value == "_x005F_x0041_"


def test_dates_that_would_change_stay_numbers(tmp_path):
    date_format = _style("", "yyyy-mm-dd hh:mm:ss")

    def build(book):
        sheet = book.add_sheet("S")
        sheet.write(0, 0, 60, date_format)  # 29 Feb 1900, which does not exist
        sheet.write(0, 1, 45200.123456789, date_format)  # finer than a millisecond
        sheet.write(0, 2, 45200.5, date_format)

    _save(tmp_path, build)
    # Checked in memory: openpyxl's loader turns every dated number into a datetime.
    sheet = xls_to_workbook(tmp_path / "case.xls")["S"]
    assert sheet["A1"].value == 60
    assert sheet["B1"].value == 45200.123456789
    assert sheet["C1"].value == datetime.datetime(2023, 10, 1, 12)


def test_only_hidden_sheets_still_saves(tmp_path):
    def build(book):
        sheet = book.add_sheet("S")
        sheet.write(0, 0, "x")
        sheet.visibility = 1

    workbook = _save(tmp_path, build)
    assert workbook["S"].sheet_state == "visible"


def test_page_breaks_keep_their_range(tmp_path):
    def build(book):
        sheet = book.add_sheet("S")
        sheet.write(0, 0, "x")
        sheet.horz_page_breaks = [(10, 2, 5), (20, 0, 255)]
        sheet.vert_page_breaks = [(3, 0, 65535)]

    sheet = _save(tmp_path, build)["S"]
    rows = [(b.id, b.min, b.max) for b in sheet.row_breaks.brk]
    cols = [(b.id, b.min, b.max) for b in sheet.col_breaks.brk]
    assert rows == [(10, 2, 5), (20, 0, 16383)]
    assert cols == [(3, 0, 1048575)]


def test_frozen_pane_keeps_scroll_position(tmp_path):
    def build(book):
        sheet = book.add_sheet("S")
        sheet.write(0, 0, "x")
        sheet.panes_frozen = True
        sheet.horz_split_pos = 1
        sheet.vert_split_pos = 1
        sheet.horz_split_first_visible = 30
        sheet.vert_split_first_visible = 5

    pane = _save(tmp_path, build)["S"].sheet_view.pane
    assert (pane.xSplit, pane.ySplit, pane.state) == (1, 1, "frozen")
    assert pane.topLeftCell == "F31"


def test_utf16_offsets():
    from xls2xlsx.converter import _utf16_to_index

    assert _utf16_to_index("😀B") == {0: 0, 2: 1}
