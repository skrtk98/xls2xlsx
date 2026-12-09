"""Convert legacy Excel .xls workbooks to .xlsx with openpyxl."""

from .converter import convert, xls_to_workbook

__all__ = ["convert", "xls_to_workbook"]
