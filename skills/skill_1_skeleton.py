"""
Skill 1: Skeleton Detection
fromactionIdentifydata structure、header、data range、data type
"""

import warnings
from dataclasses import dataclass, field
from typing import Dict, List, Tuple, Optional, Any
from enum import Enum
from datetime import datetime
import openpyxl
from openpyxl.worksheet.worksheet import Worksheet


class DataType(Enum):
    """Data type enumeration"""
    TEXT = "text"           # Text
    INTEGER = "integer"     # Integer
    FLOAT = "float"         # Floating point
    PERCENTAGE = "percentage"  # Percentage
    DATE = "date"           # Date
    CURRENCY = "currency"   # Currency
    UNKNOWN = "unknown"     # Unknown


@dataclass
class ColumnInfo:
    """Column information"""
    column_letter: str       # A, B, C...
    column_index: int        # 1, 2, 3...
    header_name: str         # Column header
    data_type: DataType      # Data type
    non_empty_count: int     # Non-empty cell count
    sample_values: List[Any] = field(default_factory=list)  # Sample values (first 3)
    numeric_values: List[float] = field(default_factory=list)  # All cached numeric values (for robust KPI calc)
    
    def __repr__(self):
        return f"Column({self.column_letter}: {self.header_name} [{self.data_type.value}], count={self.non_empty_count})"


@dataclass
class SkeletonInfo:
    """Data skeleton information"""
    file_path: str                              # File path
    sheet_name: str                             # Worksheet name
    data_range: Tuple[str, str]                 # Data range ('A1', 'F50')
    header_row: int                             # Header row number (starting from 1)
    data_start_row: int                         # Data start row number
    data_end_row: int                           # Data end row number
    columns: Dict[str, ColumnInfo]              # Column info dictionary {column letter: ColumnInfo}
    row_count: int                              # Data row count (excluding header)
    col_count: int                              # Column count
    numeric_columns: List[str] = field(default_factory=list)  # Numeric type columns
    text_columns: List[str] = field(default_factory=list)     # Text type columns
    date_columns: List[str] = field(default_factory=list)     # Date type columns
    
    def __repr__(self):
        return f"SkeletonInfo({self.data_range}, rows={self.row_count}, cols={self.col_count})"
    
    def summary(self) -> str:
        """Generate summary information"""
        lines = [
            "=" * 60,
            f"📊 Data Skeleton Information - {self.sheet_name}",
            "=" * 60,
            f"📍 Data Range: {self.data_range[0]} → {self.data_range[1]}",
            f"📏 Data Rows: {self.row_count} (rows)",
            f"📊 Columns: {self.col_count}",
            f"📋 Header Row: Row {self.header_row}",
            "",
            "📌 Column Information:",
        ]
        
        for col_letter in sorted(self.columns.keys()):
            col_info = self.columns[col_letter]
            lines.append(f"  {col_letter}: {col_info.header_name:20s} | {col_info.data_type.value:12s} | count:{col_info.non_empty_count}")
        
        lines.extend([
            "",
            f"🔢 Numeric Columns: {', '.join(self.numeric_columns) if self.numeric_columns else 'N/A'}",
            f"📝 Text Columns: {', '.join(self.text_columns) if self.text_columns else 'N/A'}",
            f"📅 Date Columns: {', '.join(self.date_columns) if self.date_columns else 'N/A'}",
            "=" * 60,
        ])
        
        return "\n".join(lines)


def _infer_data_type(value: Any) -> DataType:
    """
    Infer data type of a single value
    
    Args:
        value: Cell value
    
    Returns:
        DataType enum
    """
    if value is None or value == "":
        return DataType.UNKNOWN
    
    # Check for date
    if isinstance(value, datetime):
        return DataType.DATE
    
    # Check for number. NOTE: do NOT infer PERCENTAGE from the value range here —
    # a bare float in [0, 1] is just as likely a price, score or ratio. Percentage
    # is decided at the column level (see _refine_percentage) using the cell number
    # format and the header name, which is far less error-prone.
    if isinstance(value, (int, float)):
        return DataType.INTEGER if isinstance(value, int) else DataType.FLOAT

    # Check for string
    if isinstance(value, str):
        # Try to convert to number
        try:
            float_val = float(value)
            return DataType.INTEGER if float_val.is_integer() else DataType.FLOAT
        except ValueError:
            pass

        # Try to convert to date
        date_formats = [
            "%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S",
            "%d-%m-%Y", "%d/%m/%Y", "%m-%d-%Y", "%m/%d/%Y",
        ]
        for fmt in date_formats:
            try:
                # Some formats (e.g. month/day without a year) trigger a
                # DeprecationWarning in Python 3.13+; suppress it since we only
                # use the parse result to classify the value as a date.
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore", DeprecationWarning)
                    datetime.strptime(value, fmt)
                return DataType.DATE
            except ValueError:
                pass
        
        return DataType.TEXT
    
    return DataType.UNKNOWN


# Header keywords that strongly suggest a column holds a rate/percentage.
_RATE_KEYWORDS = ("rate", "ratio", "growth", "margin", "percent", "pct", "share", "%")


def _refine_percentage(
    primary_type: DataType,
    header_name: str,
    number_formats: List[str],
    numeric_values: List[float],
) -> DataType:
    """
    Decide whether a numeric column is actually a percentage/rate.

    A column is treated as a percentage when EITHER:
      * any of its cells uses a '%' number format (strong, explicit signal), OR
      * its header name looks rate-like AND every value sits within [-1, 1]
        (e.g. a "Growth Rate" column stored as bare 0.05 with 'General' format).

    This replaces the old "any float in [0, 1] is a percentage" rule, which
    wrongly flagged prices, scores and ratios.
    """
    if primary_type not in (DataType.INTEGER, DataType.FLOAT):
        return primary_type

    if any("%" in (fmt or "") for fmt in number_formats):
        return DataType.PERCENTAGE

    header_lower = (header_name or "").lower()
    looks_like_rate = any(kw in header_lower for kw in _RATE_KEYWORDS)
    if looks_like_rate and numeric_values and all(-1 <= v <= 1 for v in numeric_values):
        return DataType.PERCENTAGE

    return primary_type


def _get_data_range(ws: Worksheet) -> Tuple[int, int, int, int]:
    """
    Get actual data range (ignore completely empty rows and columns)
    
    Args:
        ws: openpyxl Worksheet object
    
    Returns:
        (min_row, max_row, min_col, max_col)
    """
    min_row = None
    max_row = None
    min_col = None
    max_col = None
    
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None and cell.value != "":
                # find non-emptycell
                cell_row = cell.row
                cell_col = cell.column
                
                if min_row is None or cell_row < min_row:
                    min_row = cell_row
                if max_row is None or cell_row > max_row:
                    max_row = cell_row
                if min_col is None or cell_col < min_col:
                    min_col = cell_col
                if max_col is None or cell_col > max_col:
                    max_col = cell_col
    
    # if nodata
    if min_row is None:
        return 1, 1, 1, 1
    
    return min_row, max_row, min_col, max_col


def _col_index_to_letter(col_index: int) -> str:
    """Convert column number to letter (1->A, 2->B...)"""
    result = ""
    while col_index > 0:
        col_index -= 1
        result = chr(65 + col_index % 26) + result
        col_index //= 26
    return result


def detect_skeleton(file_path: str, sheet_name: Optional[str] = None) -> SkeletonInfo:
    """
    [Skill 1] Skeleton Detection: Automatically detect data structure, headers, data ranges, data types
    
    Args:
        file_path: Excel file path
        sheet_name: Worksheet name (defaults to active sheet)
    
    Returns:
        SkeletonInfo object containing complete data structure information
    
    Example:
        >>> skeleton = detect_skeleton("raw_data.xlsx")
        >>> print(skeleton.summary())
    """
    # Load workbook
    wb = openpyxl.load_workbook(file_path, data_only=True)
    
    if sheet_name:
        ws = wb[sheet_name]
    else:
        ws = wb.active
        sheet_name = ws.title
    
    # Get data range
    min_row, max_row, min_col, max_col = _get_data_range(ws)
    
    # Assume first row is header
    header_row = min_row
    data_start_row = min_row + 1
    data_end_row = max_row
    row_count = data_end_row - data_start_row + 1
    
    # Build column information
    columns: Dict[str, ColumnInfo] = {}
    numeric_columns = []
    text_columns = []
    date_columns = []
    
    for col_idx in range(min_col, max_col + 1):
        col_letter = _col_index_to_letter(col_idx)
        
        # Getheader
        header_cell = ws.cell(row=header_row, column=col_idx)
        header_name = str(header_cell.value) if header_cell.value else f"Column_{col_letter}"
        
        # scancolumnindata，Infertype
        data_types = []
        non_empty_count = 0
        sample_values = []
        numeric_values: List[float] = []
        number_formats: List[str] = []

        for row_idx in range(data_start_row, data_end_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            value = cell.value

            if value is not None and value != "":
                non_empty_count += 1
                dt = _infer_data_type(value)
                if dt != DataType.UNKNOWN:
                    data_types.append(dt)
                if len(sample_values) < 3:
                    sample_values.append(value)
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    numeric_values.append(float(value))
                    number_formats.append(cell.number_format)

        # Infer primary data type of column (voting)
        if data_types:
            # findmost frequent type
            type_counts = {}
            for dt in data_types:
                type_counts[dt] = type_counts.get(dt, 0) + 1
            primary_type = max(type_counts, key=type_counts.get)
        else:
            primary_type = DataType.UNKNOWN

        # Refine numeric columns into PERCENTAGE when the format/header warrants it.
        primary_type = _refine_percentage(primary_type, header_name, number_formats, numeric_values)

        col_info = ColumnInfo(
            column_letter=col_letter,
            column_index=col_idx,
            header_name=header_name,
            data_type=primary_type,
            non_empty_count=non_empty_count,
            sample_values=sample_values,
            numeric_values=numeric_values
        )
        
        columns[col_letter] = col_info
        
        # CategorytoNo同ofcolumnexpress
        if primary_type in (DataType.INTEGER, DataType.FLOAT, DataType.CURRENCY, DataType.PERCENTAGE):
            numeric_columns.append(col_letter)
        elif primary_type == DataType.TEXT:
            text_columns.append(col_letter)
        elif primary_type == DataType.DATE:
            date_columns.append(col_letter)
    
    # generatedata rangestring
    start_cell = f"{_col_index_to_letter(min_col)}{min_row}"
    end_cell = f"{_col_index_to_letter(max_col)}{max_row}"
    data_range = (start_cell, end_cell)
    
    # create SkeletonInfo object
    skeleton = SkeletonInfo(
        file_path=file_path,
        sheet_name=sheet_name,
        data_range=data_range,
        header_row=header_row,
        data_start_row=data_start_row,
        data_end_row=data_end_row,
        columns=columns,
        row_count=row_count,
        col_count=max_col - min_col + 1,
        numeric_columns=numeric_columns,
        text_columns=text_columns,
        date_columns=date_columns
    )
    
    return skeleton


if __name__ == "__main__":
    # useExample
    skeleton = detect_skeleton("raw_data.xlsx")
    print(skeleton.summary())
