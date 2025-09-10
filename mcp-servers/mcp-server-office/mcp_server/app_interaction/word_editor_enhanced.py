# Copyright (c) Microsoft. All rights reserved.

"""
Enhanced Word Editor Module - Table and Media Support
Extends the existing word_editor.py with table manipulation and image/media handling
while maintaining backward compatibility and following SOLID principles.
"""

import base64
import os
import sys
from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Any
from urllib.parse import urlparse
from urllib.request import urlopen


class TableAlignment(Enum):
    """Table alignment options"""

    LEFT = 0
    CENTER = 1
    RIGHT = 2


class ImageAlignment(Enum):
    """Image alignment options in document"""

    LEFT = 0
    CENTER = 1
    RIGHT = 2
    INLINE = 3


@dataclass
class TableStyle:
    """Table formatting options"""

    style_name: str = "Table Grid"  # Word built-in table style
    header_row: bool = True
    total_row: bool = False
    banded_rows: bool = True
    first_column: bool = False
    last_column: bool = False
    auto_fit: bool = True


@dataclass
class ImageProperties:
    """Image properties for insertion"""

    width: int | None = None  # in pixels
    height: int | None = None  # in pixels
    maintain_aspect_ratio: bool = True
    alignment: ImageAlignment = ImageAlignment.CENTER
    alt_text: str = ""
    caption: str | None = None
    wrap_text: bool = False


class TableOperationError(Exception):
    """Custom exception for table operations"""


class MediaOperationError(Exception):
    """Custom exception for media operations"""


# ============= Table Manipulation Functions =============


def create_table(
    doc,
    rows: int,
    cols: int,
    data: list[list[str]] | None = None,
    style: TableStyle | None = None,
    position: Any | None = None,
) -> Any:
    """
    Create a table in the Word document with optional data and styling.

    Args:
        doc: Word document object
        rows: Number of rows
        cols: Number of columns
        data: Optional 2D list of cell values
        style: Optional table styling configuration
        position: Optional Range object for table placement (defaults to current selection)

    Returns:
        The created table object
    """
    try:
        word_app = doc.Application

        # Determine insertion point
        if position is None:
            range_obj = word_app.Selection.Range
        else:
            range_obj = position

        # Create the table
        table = doc.Tables.Add(Range=range_obj, NumRows=rows, NumColumns=cols)

        # Apply style
        if style is None:
            style = TableStyle()

        # Set table style
        table.Style = style.style_name

        # Apply style options
        table.ApplyStyleHeadingRows = style.header_row
        table.ApplyStyleLastRow = style.total_row
        table.ApplyStyleRowBands = style.banded_rows
        table.ApplyStyleFirstColumn = style.first_column
        table.ApplyStyleLastColumn = style.last_column

        # Auto-fit behavior
        if style.auto_fit:
            table.AutoFitBehavior(1)  # wdAutoFitContent

        # Populate with data if provided
        if data:
            for i, row_data in enumerate(data[:rows], start=1):
                for j, cell_value in enumerate(row_data[:cols], start=1):
                    table.Cell(i, j).Range.Text = str(cell_value)

        return table

    except Exception as e:
        raise TableOperationError(f"Failed to create table: {e}")


def update_table_cell(table: Any, row: int, col: int, value: str, bold: bool = False, italic: bool = False) -> bool:
    """
    Update a specific cell in a table with optional formatting.

    Args:
        table: Word table object
        row: Row index (1-based)
        col: Column index (1-based)
        value: New cell value
        bold: Apply bold formatting
        italic: Apply italic formatting

    Returns:
        True if successful
    """
    try:
        cell = table.Cell(row, col)
        cell_range = cell.Range
        cell_range.Text = str(value)

        # Apply formatting if requested
        if bold:
            cell_range.Font.Bold = True
        if italic:
            cell_range.Font.Italic = True

        return True

    except Exception as e:
        raise TableOperationError(f"Failed to update cell ({row}, {col}): {e}")


def add_table_row(table: Any, data: list[str] | None = None, position: int = -1) -> bool:
    """
    Add a row to an existing table.

    Args:
        table: Word table object
        data: Optional list of values for the new row
        position: Row position (-1 for end, or specific index)

    Returns:
        True if successful
    """
    try:
        # Add row at position
        if position == -1:
            new_row = table.Rows.Add()
        else:
            new_row = table.Rows.Add(BeforeRow=table.Rows(position))

        # Populate with data if provided
        if data:
            for i, value in enumerate(data[: table.Columns.Count], start=1):
                new_row.Cells(i).Range.Text = str(value)

        return True

    except Exception as e:
        raise TableOperationError(f"Failed to add row: {e}")


def add_table_column(table: Any, data: list[str] | None = None, position: int = -1) -> bool:
    """
    Add a column to an existing table.

    Args:
        table: Word table object
        data: Optional list of values for the new column
        position: Column position (-1 for end, or specific index)

    Returns:
        True if successful
    """
    try:
        # Add column at position
        if position == -1:
            new_col = table.Columns.Add()
        else:
            new_col = table.Columns.Add(BeforeColumn=table.Columns(position))

        # Populate with data if provided
        if data:
            for i, value in enumerate(data[: table.Rows.Count], start=1):
                table.Cell(i, new_col.Index).Range.Text = str(value)

        return True

    except Exception as e:
        raise TableOperationError(f"Failed to add column: {e}")


def get_table_as_markdown(table: Any) -> str:
    """
    Convert a Word table to markdown format.

    Args:
        table: Word table object

    Returns:
        Markdown representation of the table
    """
    try:
        rows = table.Rows.Count
        cols = table.Columns.Count

        markdown_lines = []

        for i in range(1, rows + 1):
            row_data = []
            for j in range(1, cols + 1):
                try:
                    cell_text = table.Cell(i, j).Range.Text
                    # Remove cell markers and clean up
                    cell_text = cell_text.replace("\r\x07", "").strip()
                    row_data.append(cell_text)
                except Exception:
                    # Handle merged cells
                    row_data.append("")

            # Create markdown row
            markdown_lines.append("| " + " | ".join(row_data) + " |")

            # Add separator after header row
            if i == 1:
                separator = "| " + " | ".join(["-" * max(len(cell), 3) for cell in row_data]) + " |"
                markdown_lines.append(separator)

        return "\n".join(markdown_lines)

    except Exception as e:
        raise TableOperationError(f"Failed to convert table to markdown: {e}")


def create_table_from_markdown(doc, markdown_table: str, position: Any | None = None) -> Any:
    """
    Create a Word table from markdown table syntax.

    Args:
        doc: Word document object
        markdown_table: Markdown table string
        position: Optional insertion position

    Returns:
        Created table object
    """
    try:
        lines = markdown_table.strip().split("\n")

        # Parse markdown table
        table_data = []
        for line in lines:
            # Skip separator lines
            if set(line.strip("| ").replace(" ", "")) == {"-"}:
                continue

            # Extract cell data
            cells = [cell.strip() for cell in line.strip("|").split("|")]
            table_data.append(cells)

        if not table_data:
            raise ValueError("Invalid markdown table format")

        # Determine dimensions
        rows = len(table_data)
        cols = max(len(row) for row in table_data)

        # Create table with data
        table = create_table(doc, rows, cols, table_data, position=position)

        return table

    except Exception as e:
        raise TableOperationError(f"Failed to create table from markdown: {e}")


# ============= Image/Media Handling Functions =============


def insert_image_from_file(
    doc, image_path: str, properties: ImageProperties | None = None, position: Any | None = None
) -> Any:
    """
    Insert an image from a local file into the document.

    Args:
        doc: Word document object
        image_path: Path to the image file
        properties: Optional image properties
        position: Optional insertion position

    Returns:
        The inserted shape object
    """
    try:
        if not os.path.exists(image_path):
            raise FileNotFoundError(f"Image file not found: {image_path}")

        word_app = doc.Application

        # Determine insertion point
        if position is None:
            range_obj = word_app.Selection.Range
        else:
            range_obj = position

        # Insert the image
        shape = doc.InlineShapes.AddPicture(
            FileName=image_path, LinkToFile=False, SaveWithDocument=True, Range=range_obj
        )

        # Apply properties
        if properties:
            _apply_image_properties(shape, properties)

        return shape

    except Exception as e:
        raise MediaOperationError(f"Failed to insert image: {e}")


def insert_image_from_url(
    doc, image_url: str, properties: ImageProperties | None = None, position: Any | None = None
) -> Any:
    """
    Download and insert an image from a URL.

    Args:
        doc: Word document object
        image_url: URL of the image
        properties: Optional image properties
        position: Optional insertion position

    Returns:
        The inserted shape object
    """
    try:
        import tempfile

        # Parse URL to get filename
        parsed_url = urlparse(image_url)
        filename = os.path.basename(parsed_url.path) or "downloaded_image"

        # Download image to temp file
        with urlopen(image_url) as response:
            image_data = response.read()

        # Create temp file with appropriate extension
        suffix = Path(filename).suffix or ".jpg"
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as temp_file:
            temp_file.write(image_data)
            temp_path = temp_file.name

        try:
            # Insert the downloaded image
            shape = insert_image_from_file(doc, temp_path, properties, position)
            return shape
        finally:
            # Clean up temp file
            os.unlink(temp_path)

    except Exception as e:
        raise MediaOperationError(f"Failed to insert image from URL: {e}")


def insert_image_from_base64(
    doc,
    base64_data: str,
    filename: str = "image.png",
    properties: ImageProperties | None = None,
    position: Any | None = None,
) -> Any:
    """
    Insert an image from base64 encoded data.

    Args:
        doc: Word document object
        base64_data: Base64 encoded image data
        filename: Filename with extension for the image
        properties: Optional image properties
        position: Optional insertion position

    Returns:
        The inserted shape object
    """
    try:
        import tempfile

        # Decode base64 data
        image_data = base64.b64decode(base64_data)

        # Create temp file
        suffix = Path(filename).suffix or ".png"
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as temp_file:
            temp_file.write(image_data)
            temp_path = temp_file.name

        try:
            # Insert the image
            shape = insert_image_from_file(doc, temp_path, properties, position)
            return shape
        finally:
            # Clean up temp file
            os.unlink(temp_path)

    except Exception as e:
        raise MediaOperationError(f"Failed to insert image from base64: {e}")


def _apply_image_properties(shape: Any, properties: ImageProperties) -> None:
    """
    Apply properties to an inserted image shape.

    Args:
        shape: InlineShape object
        properties: Image properties to apply
    """
    try:
        # Set dimensions
        if properties.width and properties.height:
            if properties.maintain_aspect_ratio:
                shape.LockAspectRatio = -1  # msoTrue
                shape.Width = properties.width
            else:
                shape.LockAspectRatio = 0  # msoFalse
                shape.Width = properties.width
                shape.Height = properties.height
        elif properties.width:
            shape.LockAspectRatio = -1
            shape.Width = properties.width
        elif properties.height:
            shape.LockAspectRatio = -1
            shape.Height = properties.height

        # Set alt text
        if properties.alt_text:
            shape.AlternativeText = properties.alt_text

        # Convert to floating shape for advanced positioning if needed
        if properties.alignment != ImageAlignment.INLINE and properties.wrap_text:
            floating_shape = shape.ConvertToShape()

            # Set alignment
            if properties.alignment == ImageAlignment.LEFT:
                floating_shape.Left = 0
            elif properties.alignment == ImageAlignment.CENTER:
                page_width = shape.Range.PageSetup.PageWidth
                margins = shape.Range.PageSetup.LeftMargin + shape.Range.PageSetup.RightMargin
                floating_shape.Left = (page_width - margins - floating_shape.Width) / 2
            elif properties.alignment == ImageAlignment.RIGHT:
                page_width = shape.Range.PageSetup.PageWidth
                floating_shape.Left = page_width - shape.Range.PageSetup.RightMargin - floating_shape.Width

            # Set text wrapping
            floating_shape.WrapFormat.Type = 0  # wdWrapSquare

    except Exception as e:
        # Non-critical errors in property application
        print(f"Warning: Some image properties could not be applied: {e}")


def add_image_caption(doc, shape: Any, caption_text: str) -> bool:
    """
    Add a caption to an image.

    Args:
        doc: Word document object
        shape: Image shape object
        caption_text: Caption text

    Returns:
        True if successful
    """
    try:
        word_app = doc.Application

        # Select the image
        shape.Select()

        # Insert caption
        word_app.Selection.InsertCaption(
            Label="Figure",
            Title=f": {caption_text}",
            Position=1,  # wdCaptionPositionBelow
        )

        return True

    except Exception as e:
        raise MediaOperationError(f"Failed to add caption: {e}")


def get_all_images_info(doc) -> list[dict]:
    """
    Get information about all images in the document.

    Args:
        doc: Word document object

    Returns:
        List of dictionaries with image information
    """
    images_info = []

    try:
        # Process inline shapes (embedded images)
        for i, shape in enumerate(doc.InlineShapes, start=1):
            if shape.Type in [3, 4]:  # wdInlineShapePicture or wdInlineShapeLinkedPicture
                info = {
                    "index": i,
                    "type": "inline",
                    "width": shape.Width,
                    "height": shape.Height,
                    "alt_text": getattr(shape, "AlternativeText", ""),
                    "has_hyperlink": shape.Hyperlink is not None,
                }
                images_info.append(info)

        # Process floating shapes
        for i, shape in enumerate(doc.Shapes, start=1):
            if shape.Type == 13:  # msoPicture
                info = {
                    "index": i,
                    "type": "floating",
                    "width": shape.Width,
                    "height": shape.Height,
                    "alt_text": getattr(shape, "AlternativeText", ""),
                    "wrap_type": shape.WrapFormat.Type if hasattr(shape, "WrapFormat") else None,
                }
                images_info.append(info)

        return images_info

    except Exception as e:
        raise MediaOperationError(f"Failed to get images info: {e}")


def replace_image(doc, old_shape: Any, new_image_path: str, preserve_properties: bool = True) -> Any:
    """
    Replace an existing image with a new one.

    Args:
        doc: Word document object
        old_shape: Existing image shape to replace
        new_image_path: Path to the new image
        preserve_properties: Whether to preserve size/position of old image

    Returns:
        The new shape object
    """
    try:
        # Store old properties if preserving
        if preserve_properties:
            old_width = old_shape.Width
            old_height = old_shape.Height
            old_alt = getattr(old_shape, "AlternativeText", "")

        # Get position of old image
        old_range = old_shape.Range

        # Delete old image
        old_shape.Delete()

        # Insert new image at same position
        new_shape = doc.InlineShapes.AddPicture(
            FileName=new_image_path, LinkToFile=False, SaveWithDocument=True, Range=old_range
        )

        # Restore properties if requested
        if preserve_properties:
            new_shape.Width = old_width
            new_shape.Height = old_height
            if old_alt:
                new_shape.AlternativeText = old_alt

        return new_shape

    except Exception as e:
        raise MediaOperationError(f"Failed to replace image: {e}")


# ============= Enhanced Markdown Conversion =============


def get_markdown_with_tables_and_images(doc) -> str:
    """
    Enhanced markdown extraction that includes tables and image references.

    Args:
        doc: Word document object

    Returns:
        Markdown representation including tables and images
    """
    from mcp_server.app_interaction.word_editor import get_markdown_representation

    # Get base markdown
    markdown_text = get_markdown_representation(doc)

    # Process tables
    markdown_lines = markdown_text.split("\n")
    enhanced_lines = []

    for paragraph in doc.Paragraphs:
        # Check if paragraph contains a table
        if paragraph.Range.Tables.Count > 0:
            for table in paragraph.Range.Tables:
                table_markdown = get_table_as_markdown(table)
                enhanced_lines.append(table_markdown)
                enhanced_lines.append("")  # Empty line after table

    # Add image references
    images_info = get_all_images_info(doc)
    if images_info:
        enhanced_lines.append("\n## Images in Document")
        for img in images_info:
            alt_text = img["alt_text"] or f"Image {img['index']}"
            enhanced_lines.append(f"- ![{alt_text}](image_{img['index']}.png)")

    return "\n".join(enhanced_lines)


# ============= Integration with MCP Server =============


async def create_word_table(doc, rows: int, cols: int, data: list[list[str]] = None, header_row: bool = True) -> str:
    """
    MCP tool for creating a table in Word document.

    Args:
        doc: Word document object
        rows: Number of rows
        cols: Number of columns
        data: Optional table data
        header_row: Whether first row is header

    Returns:
        Success message
    """
    try:
        style = TableStyle(header_row=header_row)
        table = create_table(doc, rows, cols, data, style)
        return f"Successfully created {rows}x{cols} table"
    except Exception as e:
        return f"Failed to create table: {e}"


async def insert_word_image(
    doc, source: str, source_type: str = "file", width: int | None = None, caption: str | None = None
) -> str:
    """
    MCP tool for inserting an image into Word document.

    Args:
        doc: Word document object
        source: Image source (file path, URL, or base64 data)
        source_type: Type of source ("file", "url", or "base64")
        width: Optional width in pixels
        caption: Optional caption text

    Returns:
        Success message
    """
    try:
        properties = ImageProperties(width=width) if width else None

        if source_type == "file":
            shape = insert_image_from_file(doc, source, properties)
        elif source_type == "url":
            shape = insert_image_from_url(doc, source, properties)
        elif source_type == "base64":
            shape = insert_image_from_base64(doc, source, properties=properties)
        else:
            return f"Invalid source type: {source_type}"

        if caption:
            add_image_caption(doc, shape, caption)

        return f"Successfully inserted image{' with caption' if caption else ''}"

    except Exception as e:
        return f"Failed to insert image: {e}"


async def update_word_table_cell(doc, table_index: int, row: int, col: int, value: str) -> str:
    """
    MCP tool for updating a table cell in Word document.

    Args:
        doc: Word document object
        table_index: Index of the table (1-based)
        row: Row index (1-based)
        col: Column index (1-based)
        value: New cell value

    Returns:
        Success message
    """
    try:
        if table_index < 1 or table_index > doc.Tables.Count:
            return f"Invalid table index: {table_index}"

        table = doc.Tables(table_index)
        update_table_cell(table, row, col, value)
        return f"Successfully updated cell ({row}, {col}) in table {table_index}"

    except Exception as e:
        return f"Failed to update table cell: {e}"


if __name__ == "__main__":
    # Example usage
    if sys.platform != "win32":
        raise OSError("This script only works on Windows.")

    import win32com.client as win32

    # Connect to Word
    word = win32.Dispatch("Word.Application")
    word.Visible = True

    # Create or get document
    if word.Documents.Count == 0:
        doc = word.Documents.Add()
    else:
        doc = word.ActiveDocument

    # Example: Create a table
    data = [
        ["Product", "Q1", "Q2", "Q3", "Q4"],
        ["Laptops", "150", "200", "180", "220"],
        ["Tablets", "80", "90", "100", "110"],
        ["Phones", "300", "320", "350", "400"],
    ]

    table = create_table(doc, 4, 5, data)
    print("Table created successfully")

    # Example: Insert an image from URL
    # image_url = "https://via.placeholder.com/300x200"
    # properties = ImageProperties(width=300, caption="Sample Image")
    # shape = insert_image_from_url(doc, image_url, properties)
    # print("Image inserted successfully")
