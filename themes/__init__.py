"""
Theme Module - Color and style theme definitions
"""

from dataclasses import dataclass, field
from enum import Enum
from typing import Tuple
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side


class ThemeType(Enum):
    """Theme type"""
    BLUE_EXECUTIVE = "blue_executive"      # Executive business blue
    GRAY_INVESTMENT = "gray_investment"    # Classic investment gray


@dataclass
class ThemeColors:
    """Theme color configuration"""
    name: str                      # Theme name
    header_bg: str                 # Header background color (hex)
    header_text: str               # Header text color
    zebra_row: str                 # Zebra row color (even rows)
    border_color: str              # Border color
    kpi_bg: str                    # KPI card background color
    kpi_text: str                  # KPI text color
    kpi_value_text: str            # KPI value text color
    # Ordered palette for chart series (hex, no '#'); shared by the Excel chart
    # and the matplotlib preview so they look identical.
    series_colors: Tuple[str, ...] = field(
        default=("1F4E78", "8FAADC", "C0504D", "70AD47", "FFC000")
    )


# 🔵 Business blue theme - Executive style
BLUE_EXECUTIVE = ThemeColors(
    name="Blue Executive",
    header_bg="1F4E78",            # Deep sea blue
    header_text="FFFFFF",          # White
    zebra_row="F9FBFD",            # Very light blue-gray
    border_color="D9E1F2",         # Light blue-gray
    kpi_bg="4472C4",               # Fresh blue
    kpi_text="FFFFFF",             # White
    kpi_value_text="FFFFFF"        # White (high contrast on the blue card)
)

# ⚫ Investment gray theme - Serious style
GRAY_INVESTMENT = ThemeColors(
    name="Gray Investment",
    header_bg="404040",            # Deep gray
    header_text="FFFFFF",          # White
    zebra_row="F2F2F2",            # Light gray
    border_color="CCCCCC",         # Medium gray
    kpi_bg="595959",               # Medium-deep gray
    kpi_text="FFFFFF",             # White
    kpi_value_text="FFFFFF",       # White (high contrast on the gray card)
    series_colors=("404040", "A6A6A6", "C0504D", "7F7F7F", "BFBFBF")
)


def get_theme(theme_name: str) -> ThemeColors:
    """
    Get specified theme
    
    Args:
        theme_name: 'blue_executive' or 'gray_investment'
    
    Returns:
        ThemeColors object
    """
    themes = {
        "blue_executive": BLUE_EXECUTIVE,
        "gray_investment": GRAY_INVESTMENT,
        ThemeType.BLUE_EXECUTIVE.value: BLUE_EXECUTIVE,
        ThemeType.GRAY_INVESTMENT.value: GRAY_INVESTMENT,
    }
    
    if theme_name not in themes:
        raise ValueError(f"Unknown theme: {theme_name}. Available: {list(themes.keys())}")
    
    return themes[theme_name]


def create_header_style(theme: ThemeColors) -> dict:
    """Create header style"""
    return {
        'font': Font(name="Segoe UI", size=11, bold=True, color=theme.header_text),
        'fill': PatternFill(start_color=theme.header_bg, end_color=theme.header_bg, fill_type="solid"),
        'alignment': Alignment(horizontal="center", vertical="center", wrap_text=True),
        'border': Border(
            left=Side(border_style="thin", color=theme.border_color),
            right=Side(border_style="thin", color=theme.border_color),
            top=Side(border_style="thin", color=theme.border_color),
            bottom=Side(border_style="thin", color=theme.border_color)
        )
    }


def create_data_style(theme: ThemeColors, is_zebra: bool = False) -> dict:
    """Create data row style"""
    return {
        'font': Font(name="Segoe UI", size=10, color="000000"),
        'fill': PatternFill(
            start_color=theme.zebra_row,
            end_color=theme.zebra_row,
            fill_type="solid"
        ) if is_zebra else PatternFill(fill_type=None),
        'alignment': Alignment(horizontal="left", vertical="center"),
        'border': Border(
            left=Side(border_style="thin", color=theme.border_color),
            right=Side(border_style="thin", color=theme.border_color),
            top=Side(border_style="thin", color=theme.border_color),
            bottom=Side(border_style="thin", color=theme.border_color)
        )
    }


def create_numeric_style(theme: ThemeColors, is_zebra: bool = False) -> dict:
    """Create numeric row style (right-aligned)"""
    style = create_data_style(theme, is_zebra)
    style['alignment'] = Alignment(horizontal="right", vertical="center")
    return style


def create_kpi_style(theme: ThemeColors) -> dict:
    """Create KPI card style"""
    return {
        'font': Font(name="Segoe UI", size=14, bold=True, color=theme.kpi_value_text),
        'fill': PatternFill(start_color=theme.kpi_bg, end_color=theme.kpi_bg, fill_type="solid"),
        'alignment': Alignment(horizontal="center", vertical="center"),
        'border': Border(
            left=Side(border_style="medium", color=theme.kpi_text),
            right=Side(border_style="medium", color=theme.kpi_text),
            top=Side(border_style="medium", color=theme.kpi_text),
            bottom=Side(border_style="medium", color=theme.kpi_text)
        )
    }


def create_kpi_label_style(theme: ThemeColors) -> dict:
    """Create KPI label style"""
    return {
        'font': Font(name="Segoe UI", size=10, bold=True, color=theme.kpi_text),
        'fill': PatternFill(start_color=theme.kpi_bg, end_color=theme.kpi_bg, fill_type="solid"),
        'alignment': Alignment(horizontal="center", vertical="center", wrap_text=True),
        'border': Border(
            left=Side(border_style="medium", color=theme.kpi_text),
            right=Side(border_style="medium", color=theme.kpi_text),
            top=Side(border_style="medium", color=theme.kpi_text),
            bottom=Side(border_style="medium", color=theme.kpi_text)
        )
    }
