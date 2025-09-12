# Copyright (c) Microsoft. All rights reserved.

"""
Enhanced MCP Server Integration - Adds Table and Media Support
This module shows how to integrate the new table and media features into the
existing MCP server.
It can be merged with the existing server.py or used as a reference for
 implementation.
"""

from mcp.server.fastmcp import Context, FastMCP

from mcp_server.app_interaction.word_editor import (get_active_document,
                                                    get_word_app)
from mcp_server.app_interaction.word_editor_enhanced import (
    ImageProperties, TableStyle, create_table, get_all_images_info,
    get_markdown_with_tables_and_images, get_table_as_markdown,
    insert_image_from_base64, insert_image_from_file, insert_image_from_url)


def add_enhanced_word_tools(mcp: FastMCP) -> None:
    """
    Add enhanced Word tools for table and media support to the MCP server.

    Args:
        mcp: The FastMCP server instance to add tools to
    """

    @mcp.tool()
    async def create_word_table(
        rows: int,
        cols: int,
        ctx: Context,
        data: list[list[str]] | None = None,
        header_row: bool = True,
        style_name: str = "Table Grid",
        auto_fit: bool = True,
    ) -> str:
        """
        Create a table in the active Word document.

        Args:
            rows: Number of rows for the table
            cols: Number of columns for the table
            data: Optional 2D list of cell values (strings)
            header_row: Whether the first row should be formatted as a header
            style_name: Word table style name
                (e.g., "Table Grid", "Light List", "Medium Grid 1")
            auto_fit: Whether to auto-fit the table to content

        Returns:
            Success message or error description

        Example:
            Create a 3x3 table with sample data:
            data = [
                ["Name", "Age", "City"],
                ["Alice", "30", "NYC"],
                ["Bob", "25", "LA"]
            ]
        """
        try:
            word = get_word_app()
            doc = get_active_document(word)

            style = TableStyle(
                style_name=style_name,
                header_row=header_row,
                auto_fit=auto_fit
            )

            create_table(doc, rows, cols, data, style)

            return (
                f"✓ Successfully created {rows}×{cols} table "
                f"with style '{style_name}'"
            )

        except Exception as e:
            return f"✗ Failed to create table: {e!s}"

    @mcp.tool()
    async def create_table_from_markdown(markdown: str, ctx: Context) -> str:
        """
        Create a Word table from markdown table syntax.

        Args:
            markdown: Markdown table string with pipes and dashes

        Returns:
            Success message or error description

        Example markdown:
            | Product | Q1 | Q2 |
            |---------|----|----|
            | Laptop  | 10 | 15 |
            | Phone   | 20 | 25 |
        """
        try:
            word = get_word_app()
            doc = get_active_document(word)

            table = create_table_from_markdown(doc, markdown)

            # Count rows and columns for feedback
            rows = table.Rows.Count
            cols = table.Columns.Count

            return f"✓ Successfully created {rows}×{cols} table from markdown"

        except Exception as e:
            return f"✗ Failed to create table from markdown: {e!s}"

    @mcp.tool()
    async def get_word_tables_as_markdown(ctx: Context) -> str:
        """
        Extract all tables from the Word document as markdown.

        Returns:
            Markdown representation of all tables or error message
        """
        try:
            word = get_word_app()
            doc = get_active_document(word)

            if doc.Tables.Count == 0:
                return "No tables found in the document."

            markdown_tables = []
            for i in range(1, doc.Tables.Count + 1):
                table = doc.Tables(i)
                markdown_tables.append(f"## Table {i}\n")
                markdown_tables.append(get_table_as_markdown(table))
                markdown_tables.append("\n")

            return "\n".join(markdown_tables)

        except Exception as e:
            return f"✗ Failed to extract tables: {e!s}"

    @mcp.tool()
    async def insert_image_into_word(
        source: str,
        ctx: Context,
        source_type: str = "file",
        width: int | None = None,
        height: int | None = None,
        caption: str | None = None,
        alt_text: str = "",
        alignment: str = "center",
    ) -> str:
        """
        Insert an image into the Word document from various sources.

        Args:
            source: Image source - file path, URL, or base64 data
            source_type: Type of source - "file", "url", or "base64"
            width: Optional width in pixels
            height: Optional height in pixels (if both width and height are
            set, aspect ratio may not be maintained)
            caption: Optional caption text to add below the image
            alt_text: Alternative text for accessibility
            alignment: Image alignment - "left", "center", "right", or "inline"

        Returns:
            Success message or error description

        Examples:
            - File: source="C:/images/chart.png", source_type="file"
            - URL: source="https://example.com/image.jpg", source_type="url"
            - Base64: source="iVBORw0KGgo...", source_type="base64"
        """
        try:
            word = get_word_app()
            doc = get_active_document(word)

            # Map alignment string to enum
            from mcp_server.app_interaction.word_editor_enhanced import \
                ImageAlignment

            alignment_map = {
                "left": ImageAlignment.LEFT,
                "center": ImageAlignment.CENTER,
                "right": ImageAlignment.RIGHT,
                "inline": ImageAlignment.INLINE,
            }

            properties = ImageProperties(
                width=width,
                height=height,
                alt_text=alt_text,
                alignment=alignment_map.get(alignment.lower(),
                ImageAlignment.CENTER),
                caption=caption,
            )

            # Insert based on source type
            if source_type.lower() == "file":
                shape = insert_image_from_file(doc, source, properties)
            elif source_type.lower() == "url":
                shape = insert_image_from_url(doc, source, properties)
            elif source_type.lower() == "base64":
                # Extract filename if provided in source (format: "filename.ext:base64data")
                if ":" in source and not source.startswith("data:"):
                    filename, base64_data = source.split(":", 1)
                else:
                    filename = "image.png"
                    base64_data = source.replace("data:image/png;base64,", "").replace("data:image/jpeg;base64,", "")

                shape = insert_image_from_base64(doc, base64_data, filename, properties)
            else:
                return f"✗ Invalid source_type: {source_type}. Use 'file', 'url', or 'base64'"

            # Add caption if provided
            if caption and shape:
                from mcp_server.app_interaction.word_editor_enhanced import \
                    add_image_caption

                add_image_caption(doc, shape, caption)

            return f"✓ Successfully inserted image{' with caption' if caption else ''} (alignment: {alignment})"

        except Exception as e:
            return f"✗ Failed to insert image: {e!s}"

    @mcp.tool()
    async def get_document_images_info(ctx: Context) -> str:
        """
        Get information about all images in the Word document.

        Returns:
            Formatted information about all images or error message
        """
        try:
            word = get_word_app()
            doc = get_active_document(word)

            images_info = get_all_images_info(doc)

            if not images_info:
                return "No images found in the document."

            output = ["## Images in Document\n"]
            for img in images_info:
                output.append(f"### Image {img['index']}")
                output.append(f"- Type: {img['type']}")
                output.append(f"- Dimensions: {img['width']:.0f} × {img['height']:.0f} pixels")
                if img["alt_text"]:
                    output.append(f"- Alt Text: {img['alt_text']}")
                if img.get("wrap_type") is not None:
                    output.append(f"- Text Wrapping: {'Yes' if img['wrap_type'] else 'No'}")
                output.append("")

            return "\n".join(output)

        except Exception as e:
            return f"✗ Failed to get images info: {e!s}"

    @mcp.tool()
    async def update_table_cell(
        table_index: int, row: int, col: int, value: str, ctx: Context, bold: bool = False, italic: bool = False
    ) -> str:
        """
        Update a specific cell in a Word table.

        Args:
            table_index: Index of the table (1-based, first table is 1)
            row: Row number (1-based)
            col: Column number (1-based)
            value: New value for the cell
            bold: Apply bold formatting
            italic: Apply italic formatting

        Returns:
            Success message or error description
        """
        try:
            word = get_word_app()
            doc = get_active_document(word)

            if table_index < 1 or table_index > doc.Tables.Count:
                return f"✗ Invalid table index {table_index}. Document has {doc.Tables.Count} table(s)."

            table = doc.Tables(table_index)

            # Validate row and column
            if row < 1 or row > table.Rows.Count:
                return f"✗ Invalid row {row}. Table has {table.Rows.Count} rows."
            if col < 1 or col > table.Columns.Count:
                return f"✗ Invalid column {col}. Table has {table.Columns.Count} columns."

            from mcp_server.app_interaction.word_editor_enhanced import \
                update_table_cell

            update_table_cell(table, row, col, value, bold, italic)

            return f"✓ Updated cell ({row}, {col}) in table {table_index}"

        except Exception as e:
            return f"✗ Failed to update table cell: {e!s}"

    @mcp.tool()
    async def add_table_row(
        table_index: int, ctx: Context, data: list[str] | None = None, position: int = -1
    ) -> str:
        """
        Add a row to an existing Word table.

        Args:
            table_index: Index of the table (1-based)
            data: Optional list of values for the new row
            position: Where to insert the row (-1 for end, or specific row number)

        Returns:
            Success message or error description
        """
        try:
            word = get_word_app()
            doc = get_active_document(word)

            if table_index < 1 or table_index > doc.Tables.Count:
                return f"✗ Invalid table index {table_index}. Document has {doc.Tables.Count} table(s)."

            table = doc.Tables(table_index)

            from mcp_server.app_interaction.word_editor_enhanced import \
                add_table_row

            add_table_row(table, data, position)

            position_text = "at the end" if position == -1 else f"at position {position}"
            return f"✓ Added row {position_text} of table {table_index}"

        except Exception as e:
            return f"✗ Failed to add table row: {e!s}"

    @mcp.tool()
    async def add_table_column(
        table_index: int, ctx: Context, data: list[str] | None = None, position: int = -1
    ) -> str:
        """
        Add a column to an existing Word table.

        Args:
            table_index: Index of the table (1-based)
            data: Optional list of values for the new column
            position: Where to insert the column (-1 for end, or specific column number)

        Returns:
            Success message or error description
        """
        try:
            word = get_word_app()
            doc = get_active_document(word)

            if table_index < 1 or table_index > doc.Tables.Count:
                return f"✗ Invalid table index {table_index}. Document has {doc.Tables.Count} table(s)."

            table = doc.Tables(table_index)

            from mcp_server.app_interaction.word_editor_enhanced import \
                add_table_column

            add_table_column(table, data, position)

            position_text = "at the end" if position == -1 else f"at position {position}"
            return f"✓ Added column {position_text} of table {table_index}"

        except Exception as e:
            return f"✗ Failed to add table column: {e!s}"

    @mcp.tool()
    async def get_enhanced_document_content(ctx: Context) -> str:
        """
        Get the Word document content with enhanced markdown including tables and image references.
        This provides a more complete representation than the standard get_word_content.

        Returns:
            Enhanced markdown representation of the document
        """
        try:
            word = get_word_app()
            doc = get_active_document(word)

            enhanced_markdown = get_markdown_with_tables_and_images(doc)
            return enhanced_markdown

        except Exception as e:
            return f"✗ Failed to get enhanced content: {e!s}"


# Example of how to integrate with existing server.py
def create_enhanced_mcp_server() -> FastMCP:
    """
    Create MCP server with enhanced Word capabilities.
    This shows how to integrate the new features with the existing server.
    """
    from mcp_server.server import create_mcp_server

    # Get the base server with existing tools
    mcp = create_mcp_server()

    # Add enhanced Word tools
    add_enhanced_word_tools(mcp)

    return mcp


if __name__ == "__main__":
    # Demonstration of the enhanced server
    server = create_enhanced_mcp_server()
    print("Enhanced MCP Server with table and media support initialized")
