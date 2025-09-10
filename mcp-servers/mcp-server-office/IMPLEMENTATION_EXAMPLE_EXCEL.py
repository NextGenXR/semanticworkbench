# Copyright (c) Microsoft. All rights reserved.

"""
Enhanced Excel Editor Module - Implementation Example
Demonstrates how to extend the current read-only Excel support with write capabilities
following SOLID principles and maintaining code organization.
"""

import sys
from abc import ABC, abstractmethod
from dataclasses import dataclass
from enum import Enum
from typing import Any


class ChartType(Enum):
    """Supported Excel chart types"""

    COLUMN = 1  # xlColumnClustered
    LINE = 4  # xlLine
    PIE = 5  # xlPie
    BAR = 57  # xlBarClustered
    AREA = 76  # xlArea
    SCATTER = -4169  # xlXYScatter


@dataclass
class CellFormat:
    """Cell formatting options"""

    bold: bool | None = None
    italic: bool | None = None
    font_size: int | None = None
    font_color: str | None = None  # Hex color
    background_color: str | None = None  # Hex color
    border: bool | None = None
    number_format: str | None = None  # e.g., "0.00", "$#,##0.00"


@dataclass
class ChartConfig:
    """Chart configuration"""

    title: str
    x_axis_title: str | None = None
    y_axis_title: str | None = None
    width: int = 400
    height: int = 300
    position: tuple[int, int] = (100, 100)  # (left, top)


class ExcelOperationError(Exception):
    """Custom exception for Excel operations"""


class IExcelOperation(ABC):
    """Interface for Excel operations following ISP (Interface Segregation Principle)"""

    @abstractmethod
    def execute(self, workbook: Any) -> Any:
        """Execute the operation on the workbook"""

    @abstractmethod
    def validate(self) -> bool:
        """Validate operation parameters"""


class CellUpdateOperation(IExcelOperation):
    """Single cell update operation"""

    def __init__(self, row: int, col: int, value: str | int | float, sheet_index: int = 1):
        self.row = row
        self.col = col
        self.value = value
        self.sheet_index = sheet_index

    def validate(self) -> bool:
        """Validate cell coordinates"""
        if self.row < 1 or self.col < 1:
            raise ValueError("Row and column indices must be >= 1")
        if self.sheet_index < 1:
            raise ValueError("Sheet index must be >= 1")
        return True

    def execute(self, workbook: Any) -> bool:
        """Execute cell update"""
        try:
            worksheet = workbook.Worksheets(self.sheet_index)
            worksheet.Cells(self.row, self.col).Value = self.value
            return True
        except Exception as e:
            raise ExcelOperationError(f"Failed to update cell: {e}")


class RangeUpdateOperation(IExcelOperation):
    """Range update operation for bulk data"""

    def __init__(self, range_address: str, values: list[list[Any]], sheet_index: int = 1):
        self.range_address = range_address
        self.values = values
        self.sheet_index = sheet_index

    def validate(self) -> bool:
        """Validate range and values dimensions"""
        if not self.range_address:
            raise ValueError("Range address cannot be empty")
        if not self.values or not all(self.values):
            raise ValueError("Values cannot be empty")
        return True

    def execute(self, workbook: Any) -> bool:
        """Execute range update"""
        try:
            worksheet = workbook.Worksheets(self.sheet_index)
            range_obj = worksheet.Range(self.range_address)

            # Convert Python list to tuple format expected by COM
            values_tuple = tuple(tuple(row) for row in self.values)
            range_obj.Value = values_tuple
            return True
        except Exception as e:
            raise ExcelOperationError(f"Failed to update range: {e}")


class FormulaOperation(IExcelOperation):
    """Formula insertion operation"""

    def __init__(self, cell_address: str, formula: str, sheet_index: int = 1):
        self.cell_address = cell_address
        self.formula = formula
        self.sheet_index = sheet_index

    def validate(self) -> bool:
        """Validate formula syntax"""
        if not self.formula.startswith("="):
            self.formula = "=" + self.formula
        if not self.cell_address:
            raise ValueError("Cell address cannot be empty")
        return True

    def execute(self, workbook: Any) -> bool:
        """Execute formula insertion"""
        try:
            worksheet = workbook.Worksheets(self.sheet_index)
            worksheet.Range(self.cell_address).Formula = self.formula
            return True
        except Exception as e:
            raise ExcelOperationError(f"Failed to add formula: {e}")


class ChartCreationOperation(IExcelOperation):
    """Chart creation operation"""

    def __init__(self, data_range: str, chart_type: ChartType, config: ChartConfig, sheet_index: int = 1):
        self.data_range = data_range
        self.chart_type = chart_type
        self.config = config
        self.sheet_index = sheet_index

    def validate(self) -> bool:
        """Validate chart parameters"""
        if not self.data_range:
            raise ValueError("Data range cannot be empty")
        return True

    def execute(self, workbook: Any) -> bool:
        """Execute chart creation"""
        try:
            worksheet = workbook.Worksheets(self.sheet_index)

            # Add chart object
            chart_obj = worksheet.ChartObjects().Add(
                Left=self.config.position[0],
                Top=self.config.position[1],
                Width=self.config.width,
                Height=self.config.height,
            )

            chart = chart_obj.Chart
            chart.SetSourceData(Source=worksheet.Range(self.data_range))
            chart.ChartType = self.chart_type.value

            # Configure chart
            if self.config.title:
                chart.HasTitle = True
                chart.ChartTitle.Text = self.config.title

            if self.config.x_axis_title:
                chart.Axes(1).HasTitle = True
                chart.Axes(1).AxisTitle.Text = self.config.x_axis_title

            if self.config.y_axis_title:
                chart.Axes(2).HasTitle = True
                chart.Axes(2).AxisTitle.Text = self.config.y_axis_title

            return True
        except Exception as e:
            raise ExcelOperationError(f"Failed to create chart: {e}")


class CellFormattingOperation(IExcelOperation):
    """Cell formatting operation"""

    def __init__(self, range_address: str, format_config: CellFormat, sheet_index: int = 1):
        self.range_address = range_address
        self.format_config = format_config
        self.sheet_index = sheet_index

    def validate(self) -> bool:
        """Validate formatting parameters"""
        if not self.range_address:
            raise ValueError("Range address cannot be empty")
        return True

    def execute(self, workbook: Any) -> bool:
        """Execute cell formatting"""
        try:
            worksheet = workbook.Worksheets(self.sheet_index)
            range_obj = worksheet.Range(self.range_address)

            # Apply formatting
            if self.format_config.bold is not None:
                range_obj.Font.Bold = self.format_config.bold

            if self.format_config.italic is not None:
                range_obj.Font.Italic = self.format_config.italic

            if self.format_config.font_size:
                range_obj.Font.Size = self.format_config.font_size

            if self.format_config.font_color:
                # Convert hex to RGB
                rgb = self._hex_to_rgb(self.format_config.font_color)
                range_obj.Font.Color = rgb

            if self.format_config.background_color:
                rgb = self._hex_to_rgb(self.format_config.background_color)
                range_obj.Interior.Color = rgb

            if self.format_config.border:
                range_obj.Borders.LineStyle = 1  # xlContinuous

            if self.format_config.number_format:
                range_obj.NumberFormat = self.format_config.number_format

            return True
        except Exception as e:
            raise ExcelOperationError(f"Failed to format cells: {e}")

    def _hex_to_rgb(self, hex_color: str) -> int:
        """Convert hex color to RGB integer for COM"""
        hex_color = hex_color.lstrip("#")
        r = int(hex_color[0:2], 16)
        g = int(hex_color[2:4], 16)
        b = int(hex_color[4:6], 16)
        return r + (g * 256) + (b * 256 * 256)


class EnhancedExcelEditor:
    """Enhanced Excel editor with write capabilities following SRP (Single Responsibility Principle)"""

    def __init__(self):
        self.excel_app = None
        self.workbook = None

    def connect(self) -> None:
        """Connect to Excel application"""
        if sys.platform != "win32":
            raise OSError("This script only works on Windows.")

        import win32com.client as win32

        try:
            self.excel_app = win32.GetActiveObject("Excel.Application")
        except Exception:
            self.excel_app = win32.Dispatch("Excel.Application")

        self.excel_app.Visible = True

        if self.excel_app.Workbooks.Count == 0:
            self.workbook = self.excel_app.Workbooks.Add()
        else:
            self.workbook = self.excel_app.ActiveWorkbook

    def execute_operation(self, operation: IExcelOperation) -> Any:
        """Execute a single operation following OCP (Open/Closed Principle)"""
        if not self.workbook:
            self.connect()

        if operation.validate():
            return operation.execute(self.workbook)

    def execute_batch(self, operations: list[IExcelOperation]) -> list[tuple[bool, str | None]]:
        """Execute multiple operations in batch"""
        results = []

        # Disable screen updating for performance
        if self.excel_app:
            self.excel_app.ScreenUpdating = False

        try:
            for operation in operations:
                try:
                    operation.validate()
                    result = operation.execute(self.workbook)
                    results.append((True, None))
                except Exception as e:
                    results.append((False, str(e)))
        finally:
            # Re-enable screen updating
            if self.excel_app:
                self.excel_app.ScreenUpdating = True

        return results

    def save_workbook(self, path: str | None = None) -> bool:
        """Save the workbook"""
        try:
            if path:
                self.workbook.SaveAs(path)
            else:
                self.workbook.Save()
            return True
        except Exception as e:
            raise ExcelOperationError(f"Failed to save workbook: {e}")

    def close(self) -> None:
        """Close the workbook and Excel application"""
        if self.workbook:
            self.workbook.Close(SaveChanges=False)
        if self.excel_app:
            self.excel_app.Quit()


# Integration with MCP Server
async def update_excel_cell(row: int, col: int, value: str, sheet_index: int = 1) -> bool:
    """MCP tool for updating a single Excel cell"""
    editor = EnhancedExcelEditor()
    editor.connect()

    operation = CellUpdateOperation(row, col, value, sheet_index)
    result = editor.execute_operation(operation)

    return result


async def update_excel_range(range_address: str, values: list[list[str]], sheet_index: int = 1) -> bool:
    """MCP tool for updating a range of Excel cells"""
    editor = EnhancedExcelEditor()
    editor.connect()

    operation = RangeUpdateOperation(range_address, values, sheet_index)
    result = editor.execute_operation(operation)

    return result


async def add_excel_formula(cell: str, formula: str, sheet_index: int = 1) -> bool:
    """MCP tool for adding a formula to Excel"""
    editor = EnhancedExcelEditor()
    editor.connect()

    operation = FormulaOperation(cell, formula, sheet_index)
    result = editor.execute_operation(operation)

    return result


async def create_excel_chart(data_range: str, chart_type: str, title: str, position: dict | None = None) -> bool:
    """MCP tool for creating an Excel chart"""
    editor = EnhancedExcelEditor()
    editor.connect()

    # Map string to ChartType enum
    chart_type_map = {
        "column": ChartType.COLUMN,
        "line": ChartType.LINE,
        "pie": ChartType.PIE,
        "bar": ChartType.BAR,
        "area": ChartType.AREA,
        "scatter": ChartType.SCATTER,
    }

    chart_enum = chart_type_map.get(chart_type.lower(), ChartType.COLUMN)

    config = ChartConfig(title=title, position=tuple(position.values()) if position else (100, 100))

    operation = ChartCreationOperation(data_range, chart_enum, config)
    result = editor.execute_operation(operation)

    return result


async def format_excel_cells(range_address: str, formatting: dict, sheet_index: int = 1) -> bool:
    """MCP tool for formatting Excel cells"""
    editor = EnhancedExcelEditor()
    editor.connect()

    format_config = CellFormat(**formatting)
    operation = CellFormattingOperation(range_address, format_config, sheet_index)
    result = editor.execute_operation(operation)

    return result


# Example usage
if __name__ == "__main__":
    import asyncio

    async def example_usage():
        """Demonstrate the enhanced Excel capabilities"""

        # Update single cell
        await update_excel_cell(1, 1, "Product")
        await update_excel_cell(1, 2, "Sales")

        # Update range with data
        data = [["Apple", 100], ["Banana", 150], ["Orange", 120]]
        await update_excel_range("A2:B4", data)

        # Add a formula
        await add_excel_formula("B5", "=SUM(B2:B4)")

        # Create a chart
        await create_excel_chart(
            data_range="A1:B4", chart_type="column", title="Product Sales", position={"left": 200, "top": 50}
        )

        # Format cells
        formatting = {"bold": True, "font_size": 12, "background_color": "#E6E6FA"}
        await format_excel_cells("A1:B1", formatting)

    asyncio.run(example_usage())
