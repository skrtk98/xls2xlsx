"""Convert .xls cell data and formatting into an openpyxl workbook."""

import re
from dataclasses import dataclass
from functools import cache
from os import PathLike, fspath

import xlrd
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE, MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Protection,
    Side,
)
from openpyxl.styles.numbers import is_timedelta_format
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_excel, to_excel
from openpyxl.utils.indexed_list import IndexedList
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.pagebreak import Break

# BIFF FillPattern identifiers, in numerical order.
FILL_PATTERNS = (
    None, "solid", "mediumGray", "darkGray", "lightGray",
    "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid",
    "darkTrellis", "lightHorizontal", "lightVertical", "lightDown",
    "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625",
)
# BIFF border line styles, in numerical order.
BORDER_STYLES = (
    None, "thin", "medium", "dashed", "dotted", "thick", "double", "hair",
    "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot",
    "mediumDashDotDot", "slantDashDot",
)
HORIZONTAL_POSITIONS = dict(enumerate((
    "general", "left", "center", "right", "fill", "justify",
    "centerContinuous", "distributed",
)))
VERTICAL_POSITIONS = dict(enumerate((
    "top", "center", "bottom", "justify", "distributed",
)))
UNDERLINES = {1: "single", 2: "double", 0x21: "singleAccounting", 0x22: "doubleAccounting"}
ESCAPEMENTS = {1: "superscript", 2: "subscript"}
SHEET_STATES = {0: "visible", 1: "hidden", 2: "veryHidden"}
# Built-in number format ids that a .xlsx file may reference without a numFmt record.
MAX_BUILTIN_FORMAT_ID = 163
# Excel's own boundary between regular and bold weights.
BOLD_WEIGHT = 600
# A converted date must reproduce its serial number to within this many days
# (about 0.1 ms); otherwise the number is kept as it is.
DATE_TOLERANCE = 1e-9
# The largest row and column indexes of a .xlsx sheet, used by page breaks
# that span the whole sheet.
MAX_XLSX_ROW_INDEX = 1_048_575
MAX_XLSX_COLUMN_INDEX = 16_383
_ESCAPE_LIKE_RE = re.compile(r"_x[0-9A-Fa-f]{4}_")


def _xml_text(text):
    """Escape characters that XML cannot hold, as Excel does (``_xHHHH_``).

    Literal text that looks like such an escape is protected with ``_x005F``
    so that Excel does not decode it.
    """
    text = _ESCAPE_LIKE_RE.sub(lambda match: "_x005F" + match.group(), text)
    return ILLEGAL_CHARACTERS_RE.sub(lambda match: f"_x{ord(match.group()):04X}_", text)


def _strip_illegal(text):
    return ILLEGAL_CHARACTERS_RE.sub("", text)


@dataclass(frozen=True)
class CellStyle:
    font: Font
    fill: PatternFill
    border: Border
    alignment: Alignment
    protection: Protection
    # A format string, or a built-in id whose meaning depends on the locale.
    number_format: str | int


def _argb(book, index, fallback=None):
    rgb = book.colour_map.get(index)
    if rgb is None:
        return fallback
    return "FF" + "".join(f"{channel:02X}" for channel in rgb)


def _font_attributes(book, source):
    return {
        "b": source.weight >= BOLD_WEIGHT,  # The bold flag bit is unreliable.
        "i": bool(source.italic),
        "u": UNDERLINES.get(source.underline_type),
        "strike": bool(source.struck_out),
        "vertAlign": ESCAPEMENTS.get(source.escapement),
        "outline": bool(source.outline),
        "shadow": bool(source.shadow),
        "sz": source.height / 20,
        "color": _argb(book, source.colour_index),
        "family": source.family or None,
        "charset": source.character_set or None,
    }


def _font(book, font_index):
    source = book.font_list[font_index]
    return Font(name=source.name, **_font_attributes(book, source))


def _inline_font(book, font_index):
    source = book.font_list[font_index]
    return InlineFont(rFont=source.name, **_font_attributes(book, source))


def _side(book, style, colour_index):
    if not 0 < style < len(BORDER_STYLES):
        return Side()
    return Side(style=BORDER_STYLES[style], color=_argb(book, colour_index))


def _border(book, source):
    diagonal_style = source.diag_line_style if source.diag_up or source.diag_down else 0
    return Border(
        left=_side(book, source.left_line_style, source.left_colour_index),
        right=_side(book, source.right_line_style, source.right_colour_index),
        top=_side(book, source.top_line_style, source.top_colour_index),
        bottom=_side(book, source.bottom_line_style, source.bottom_colour_index),
        diagonal=_side(book, diagonal_style, source.diag_colour_index),
        diagonalUp=bool(source.diag_up),
        diagonalDown=bool(source.diag_down),
    )


def _fill(book, source):
    pattern = source.fill_pattern
    if not 0 < pattern < len(FILL_PATTERNS):
        return PatternFill()
    foreground = _argb(book, source.pattern_colour_index, "FF000000")
    if pattern == 1:
        return PatternFill(patternType="solid", fgColor=foreground)
    background = _argb(book, source.background_colour_index, "FFFFFFFF")
    return PatternFill(patternType=FILL_PATTERNS[pattern], fgColor=foreground, bgColor=background)


def _alignment(source):
    rotation = source.rotation
    return Alignment(
        horizontal=HORIZONTAL_POSITIONS.get(source.hor_align),
        vertical=VERTICAL_POSITIONS.get(source.vert_align),
        indent=source.indent_level,
        wrap_text=bool(source.text_wrapped),
        shrink_to_fit=bool(source.shrink_to_fit),
        text_rotation=rotation if 0 <= rotation <= 180 or rotation == 255 else 0,
        readingOrder=source.text_direction if source.text_direction in (0, 1, 2) else 0,
    )


def _number_format(book, format_key, explicit_keys):
    if format_key not in explicit_keys and 0 <= format_key <= MAX_BUILTIN_FORMAT_ID:
        # A built-in format without a FORMAT record keeps its id, so Excel
        # renders it for the reader's locale exactly as it does for .xls.
        return format_key
    number_format = book.format_map.get(format_key)
    if number_format is None or not number_format.format_str:
        return "General"
    return number_format.format_str


def _cell_style(book, xf_index, explicit_keys):
    xf = book.xf_list[xf_index]
    parent = None
    if not xf.is_style and 0 <= xf.parent_style_index < len(book.xf_list):
        parent = book.xf_list[xf.parent_style_index]

    # A cell XF attribute whose "used" flag is clear inherits it from its
    # parent style, unless the parent also leaves it unset.
    def owner(flag):
        if (
            parent is not None and parent.is_style
            and not getattr(xf, flag) and not getattr(parent, flag)
        ):
            return parent
        return xf

    return CellStyle(
        font=_font(book, owner("_font_flag").font_index),
        fill=_fill(book, owner("_background_flag").background),
        border=_border(book, owner("_border_flag").border),
        alignment=_alignment(owner("_alignment_flag").alignment),
        protection=Protection(
            locked=bool(owner("_protection_flag").protection.cell_locked),
            hidden=bool(owner("_protection_flag").protection.formula_hidden),
        ),
        number_format=_number_format(book, owner("_format_flag").format_key, explicit_keys),
    )


def _apply_style(target, style):
    target.font = style.font
    target.fill = style.fill
    target.border = style.border
    target.alignment = style.alignment
    target.protection = style.protection
    if isinstance(style.number_format, int):
        target.number_format = "General"  # Allocates the style array if needed.
        target._style.numFmtId = style.number_format
    else:
        target.number_format = style.number_format


def _copy_dimensions(source, target, style):
    default_height = source.default_row_height
    if default_height is not None:
        target.sheet_format.defaultRowHeight = default_height / 20
    if source.default_row_hidden:
        target.sheet_format.zeroHeight = True

    default_width = source.standardwidth
    if default_width is None or source.biff_version < 80:
        default_width = (source.defcolwidth if source.defcolwidth is not None else 8) * 256
    target.sheet_format.defaultColWidth = default_width / 256

    for row_index, row in source.rowinfo_map.items():
        dimension = target.row_dimensions[row_index + 1]
        if not row.has_default_height or row.height_mismatch:
            dimension.height = row.height / 20
        dimension.hidden = bool(row.hidden)
        if row.outline_level:
            dimension.outlineLevel = row.outline_level
        if row.has_default_xf_index:
            _apply_style(dimension, style(row.xf_index))

    # Scan the complete BIFF column range, including dimension-only columns.
    for col_index in range(256):
        width = source.computed_column_width(col_index)
        column = source.colinfo_map.get(col_index)
        if column is None and width == default_width:
            continue
        dimension = target.column_dimensions[get_column_letter(col_index + 1)]
        dimension.width = width / 256
        dimension.hidden = width == 0 or (column is not None and bool(column.hidden))
        if column is not None:
            if column.outline_level:
                dimension.outlineLevel = column.outline_level
            if column.xf_index is not None and column.xf_index >= 0:
                _apply_style(dimension, style(column.xf_index))


def _utf16_to_index(text):
    """Map each UTF-16 code unit offset in *text* to a Python string index."""
    mapping = {}
    units = 0
    for index, character in enumerate(text):
        mapping[units] = index
        units += 2 if ord(character) > 0xFFFF else 1
    return mapping


def _rich_text(book, text, runs, base_font_index):
    """Split a string at xlrd's (offset, font_index) runs into a CellRichText.

    BIFF counts the offsets in UTF-16 code units.
    """
    offsets = _utf16_to_index(text)
    boundaries = [(0, base_font_index)]
    boundaries.extend(
        (offsets[offset], font_index)
        for offset, font_index in runs
        if offset in offsets and offsets[offset] > 0
    )
    blocks = []
    for position, (start, font_index) in enumerate(boundaries):
        end = boundaries[position + 1][0] if position + 1 < len(boundaries) else len(text)
        if start < end:
            blocks.append(TextBlock(_inline_font(book, font_index), _xml_text(text[start:end])))
    return CellRichText(blocks)


def _date_value(value, epoch, elapsed):
    """Return a datetime or timedelta, or the serial number when converting
    would change it (out of range, sub-millisecond, or 29 Feb 1900).
    """
    try:
        converted = from_excel(value, epoch, timedelta=elapsed)
        if abs(to_excel(converted, epoch) - value) <= DATE_TOLERANCE:
            return converted
    except (ValueError, OverflowError, TypeError):
        pass
    return value


def _copy_value(cell, source_cell, book, epoch, rich_runs):
    value = source_cell.value
    ctype = source_cell.ctype
    if ctype == xlrd.XL_CELL_TEXT:
        if rich_runs:
            font_index = book.xf_list[source_cell.xf_index].font_index
            cell.value = _rich_text(book, value, rich_runs, font_index)
        else:
            cell.value = _xml_text(value)
        cell.data_type = "s"  # Keep literal text beginning with "=" or resembling an error.
    elif ctype == xlrd.XL_CELL_BOOLEAN:
        cell.value = bool(value)
    elif ctype == xlrd.XL_CELL_ERROR:
        cell.value = xlrd.error_text_from_code.get(value, "#N/A")
        cell.data_type = "e"
    elif ctype == xlrd.XL_CELL_DATE:
        format_key = book.xf_list[source_cell.xf_index].format_key
        number_format = book.format_map.get(format_key)
        elapsed = (
            number_format is not None
            and bool(number_format.format_str)
            and is_timedelta_format(number_format.format_str)
        )
        cell.value = _date_value(value, epoch, elapsed)
    elif ctype == xlrd.XL_CELL_NUMBER:
        cell.value = value


def _copy_hyperlinks(source, target, encoding):
    for link in source.hyperlink_list:
        url = link.url_or_path
        if isinstance(url, bytes):
            # A short file name in the code page of the program that saved the file.
            url = url.decode(encoding or "cp1252", errors="replace")
        if link.type == "workbook":
            url = None
        cell = target.cell(row=link.frowx + 1, column=link.fcolx + 1)
        if isinstance(cell, MergedCell):
            continue  # openpyxl writes links only from ordinary cells.
        had_value = cell.value is not None
        cell.hyperlink = Hyperlink(
            ref="",
            target=_strip_illegal(url) if url else None,
            location=_strip_illegal(link.textmark) if link.textmark else None,
            tooltip=_strip_illegal(link.quicktip) if link.quicktip else None,
            display=_strip_illegal(link.desc) if link.desc else None,
        )
        if not had_value:
            # The setter fills an empty cell with the link target. openpyxl
            # also skips writing a cell (and its link) that has neither a
            # value nor a style, so such a cell keeps an empty number.
            cell.value = None
            if not cell.has_style:
                cell._value = ""
                cell.data_type = "n"
        if (link.lrowx, link.lcolx) != (link.frowx, link.fcolx):
            cell.hyperlink.ref = (
                f"{cell.coordinate}:{get_column_letter(link.lcolx + 1)}{link.lrowx + 1}"
            )


def _copy_notes(source, target):
    for (row_index, col_index), note in source.cell_note_map.items():
        cell = target.cell(row=row_index + 1, column=col_index + 1)
        if isinstance(cell, MergedCell):
            continue  # openpyxl cannot attach a comment to a covered cell.
        cell.comment = Comment(_xml_text(note.text or ""), _strip_illegal(note.author or ""))


def _copy_view(source, target):
    target.sheet_state = SHEET_STATES.get(source.visibility, "visible")
    view = target.sheet_view
    view.showGridLines = bool(source.show_grid_lines)
    view.tabSelected = bool(source.sheet_selected)
    zoom = source.cooked_normal_view_mag_factor
    if zoom and zoom != 100:
        view.zoomScale = zoom
    if source.panes_are_frozen and (source.horz_split_pos or source.vert_split_pos):
        target.freeze_panes = target.cell(
            row=source.horz_split_pos + 1, column=source.vert_split_pos + 1,
        )
        # Keep the scroll position of the bottom right pane.
        first_row = max(source.horz_split_first_visible or 0, source.horz_split_pos)
        first_col = max(source.vert_split_first_visible or 0, source.vert_split_pos)
        view.pane.topLeftCell = f"{get_column_letter(first_col + 1)}{first_row + 1}"
    elif source.first_visible_rowx or source.first_visible_colx:
        view.topLeftCell = (
            f"{get_column_letter(source.first_visible_colx + 1)}{source.first_visible_rowx + 1}"
        )
    # BIFF breaks are (index, first, last); a last of 255 or 65535 means
    # "to the end", which is a different index in .xlsx.
    for row_index, first, last in source.horizontal_page_breaks:
        last = MAX_XLSX_COLUMN_INDEX if last >= 255 else last
        target.row_breaks.append(Break(id=row_index, min=first, max=last))
    for col_index, first, last in source.vertical_page_breaks:
        last = MAX_XLSX_ROW_INDEX if last >= 65535 else last
        target.col_breaks.append(Break(id=col_index, min=first, max=last))


def _use_default_font(workbook, book):
    """Make the .xls default font the Normal style font.

    Column widths in both formats are measured in characters of that font.
    """
    if not book.xf_list:
        return
    font = _font(book, book.xf_list[0].font_index)
    workbook._fonts = IndexedList([font])
    workbook._named_styles["Normal"].font = font


def xls_to_workbook(path: str | PathLike[str]) -> Workbook:
    """Read every worksheet of a .xls file and return an in-memory workbook.

    Formulas are copied as their saved results. Colors are stored as opaque aRGB.
    """
    book = xlrd.open_workbook(fspath(path), formatting_info=True, ragged_rows=True)
    try:
        workbook = Workbook()
        workbook.epoch = MAC_EPOCH if book.datemode else WINDOWS_EPOCH
        _use_default_font(workbook, book)
        if book.nsheets:
            workbook.remove(workbook.active)

        explicit_keys = frozenset(number_format.format_key for number_format in book.format_list)

        @cache
        def style(xf_index):
            return _cell_style(book, xf_index, explicit_keys)

        active_index = 0
        for sheet_index, source in enumerate(book.sheets()):
            target = workbook.create_sheet(source.name)
            if source.sheet_visible:
                active_index = sheet_index
            _copy_dimensions(source, target, style)

            # Merge first: the covered cells then become MergedCells that keep
            # their own .xls style (borders on every edge, for example).
            # xlrd ranges are zero-based and end-exclusive. openpyxl uses
            # one-based inclusive coordinates.
            for row_start, row_end, col_start, col_end in source.merged_cells:
                target.merge_cells(
                    start_row=row_start + 1, end_row=row_end,
                    start_column=col_start + 1, end_column=col_end,
                )

            for row_index in range(source.nrows):
                for col_index, source_cell in enumerate(source.row(row_index)):
                    if source_cell.ctype == xlrd.XL_CELL_EMPTY:
                        continue
                    cell = target.cell(row=row_index + 1, column=col_index + 1)
                    if not isinstance(cell, MergedCell):
                        rich_runs = source.rich_text_runlist_map.get((row_index, col_index))
                        _copy_value(cell, source_cell, book, workbook.epoch, rich_runs)
                    # Styling after the value keeps openpyxl from replacing the
                    # number format of dates with its own default.
                    _apply_style(cell, style(source_cell.xf_index))

            _copy_hyperlinks(source, target, book.encoding)
            _copy_notes(source, target)
            _copy_view(source, target)

        if workbook.worksheets:
            # A .xlsx file needs a visible worksheet; xlrd skips chart sheets,
            # which may have been the only visible ones.
            visible = [sheet for sheet in workbook.worksheets if sheet.sheet_state == "visible"]
            if not visible:
                workbook.worksheets[0].sheet_state = "visible"
                visible = [workbook.worksheets[0]]
            active = workbook.worksheets[active_index]
            if active.sheet_state != "visible":
                active = visible[0]
            for sheet in workbook.worksheets:
                sheet.sheet_view.tabSelected = sheet is active
            workbook.active = active
        return workbook
    finally:
        book.release_resources()


def convert(source: str | PathLike[str], destination: str | PathLike[str]) -> None:
    """Convert the .xls file at *source* and save it as .xlsx at *destination*."""
    xls_to_workbook(source).save(fspath(destination))
