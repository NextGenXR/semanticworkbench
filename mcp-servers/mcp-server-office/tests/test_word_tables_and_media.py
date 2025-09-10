# Copyright (c) Microsoft. All rights reserved.

"""
Test suite for Word table and media handling features.
Run these tests to verify the enhanced Word editor functionality.
"""

import os
import sys
import tempfile

import pytest

# Only run on Windows
pytestmark = pytest.mark.skipif(sys.platform != "win32", reason="Windows only")


@pytest.fixture
def word_app():
    """Fixture to provide Word application instance."""
    import win32com.client as win32

    word = win32.Dispatch("Word.Application")
    word.Visible = True
    yield word
    # Cleanup
    for doc in word.Documents:
        doc.Close(SaveChanges=False)
    word.Quit()


@pytest.fixture
def test_document(word_app):
    """Fixture to provide a test document."""
    doc = word_app.Documents.Add()
    yield doc
    doc.Close(SaveChanges=False)


@pytest.fixture
def sample_image_path():
    """Create a temporary test image."""
    import base64

    # Small 1x1 pixel PNG
    png_data = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
    )

    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as f:
        f.write(png_data)
        temp_path = f.name

    yield temp_path
    os.unlink(temp_path)


class TestTableOperations:
    """Test suite for table operations."""

    def test_create_simple_table(self, test_document):
        """Test creating a simple table."""
        from mcp_server.app_interaction.word_editor_enhanced import create_table

        table = create_table(test_document, rows=3, cols=3)

        assert table is not None
        assert table.Rows.Count == 3
        assert table.Columns.Count == 3

    def test_create_table_with_data(self, test_document):
        """Test creating a table with initial data."""
        from mcp_server.app_interaction.word_editor_enhanced import create_table

        data = [
            ["Header 1", "Header 2", "Header 3"],
            ["Row 1 Col 1", "Row 1 Col 2", "Row 1 Col 3"],
            ["Row 2 Col 1", "Row 2 Col 2", "Row 2 Col 3"],
        ]

        table = create_table(test_document, rows=3, cols=3, data=data)

        assert table is not None
        # Verify first cell content
        assert "Header 1" in table.Cell(1, 1).Range.Text

    def test_update_table_cell(self, test_document):
        """Test updating a table cell."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            create_table,
            update_table_cell,
        )

        table = create_table(test_document, rows=2, cols=2)

        # Update a cell
        result = update_table_cell(table, row=1, col=1, value="Updated Value", bold=True)

        assert result is True
        assert "Updated Value" in table.Cell(1, 1).Range.Text
        assert table.Cell(1, 1).Range.Font.Bold is True

    def test_add_table_row(self, test_document):
        """Test adding a row to a table."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            add_table_row,
            create_table,
        )

        table = create_table(test_document, rows=2, cols=3)
        initial_rows = table.Rows.Count

        # Add a row with data
        result = add_table_row(table, data=["New 1", "New 2", "New 3"])

        assert result is True
        assert table.Rows.Count == initial_rows + 1

    def test_add_table_column(self, test_document):
        """Test adding a column to a table."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            add_table_column,
            create_table,
        )

        table = create_table(test_document, rows=3, cols=2)
        initial_cols = table.Columns.Count

        # Add a column with data
        result = add_table_column(table, data=["Col Header", "Col Data 1", "Col Data 2"])

        assert result is True
        assert table.Columns.Count == initial_cols + 1

    def test_table_to_markdown_conversion(self, test_document):
        """Test converting a table to markdown."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            create_table,
            get_table_as_markdown,
        )

        data = [["Product", "Price"], ["Apple", "$1.00"], ["Banana", "$0.50"]]

        table = create_table(test_document, rows=3, cols=2, data=data)
        markdown = get_table_as_markdown(table)

        assert "| Product | Price |" in markdown
        assert "| Apple | $1.00 |" in markdown
        assert "|" in markdown  # Check for table formatting

    def test_create_table_from_markdown(self, test_document):
        """Test creating a table from markdown syntax."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            create_table_from_markdown,
        )

        markdown = """
        | Name | Age | City |
        |------|-----|------|
        | John | 30  | NYC  |
        | Jane | 25  | LA   |
        """

        table = create_table_from_markdown(test_document, markdown)

        assert table is not None
        assert table.Rows.Count == 2
        assert table.Columns.Count == 3
        assert "Name" in table.Cell(1, 1).Range.Text


class TestImageOperations:
    """Test suite for image operations."""

    def test_insert_image_from_file(self, test_document, sample_image_path):
        """Test inserting an image from a file."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            insert_image_from_file,
        )

        shape = insert_image_from_file(test_document, sample_image_path)

        assert shape is not None
        assert test_document.InlineShapes.Count > 0

    def test_insert_image_with_properties(self, test_document, sample_image_path):
        """Test inserting an image with custom properties."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            ImageProperties,
            insert_image_from_file,
        )

        properties = ImageProperties(width=200, height=150, alt_text="Test Image", maintain_aspect_ratio=False)

        shape = insert_image_from_file(test_document, sample_image_path, properties)

        assert shape is not None
        assert shape.Width == 200
        assert shape.Height == 150
        assert shape.AlternativeText == "Test Image"

    def test_insert_image_from_base64(self, test_document):
        """Test inserting an image from base64 data."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            insert_image_from_base64,
        )

        # Small red dot PNG
        base64_data = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=="

        shape = insert_image_from_base64(test_document, base64_data, "test.png")

        assert shape is not None
        assert test_document.InlineShapes.Count > 0

    def test_add_image_caption(self, test_document, sample_image_path):
        """Test adding a caption to an image."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            add_image_caption,
            insert_image_from_file,
        )

        shape = insert_image_from_file(test_document, sample_image_path)
        result = add_image_caption(test_document, shape, "Test Caption")

        assert result is True
        # Caption should be in document text
        assert "Test Caption" in test_document.Content.Text

    def test_get_all_images_info(self, test_document, sample_image_path):
        """Test retrieving information about all images."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            get_all_images_info,
            insert_image_from_file,
        )

        # Insert multiple images
        insert_image_from_file(test_document, sample_image_path)
        insert_image_from_file(test_document, sample_image_path)

        images_info = get_all_images_info(test_document)

        assert len(images_info) == 2
        assert all("width" in img for img in images_info)
        assert all("height" in img for img in images_info)

    def test_replace_image(self, test_document, sample_image_path):
        """Test replacing an existing image."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            insert_image_from_file,
            replace_image,
        )

        # Insert original image
        original_shape = insert_image_from_file(test_document, sample_image_path)
        original_width = original_shape.Width

        # Replace with same image (in real scenario, would be different)
        new_shape = replace_image(test_document, original_shape, sample_image_path, preserve_properties=True)

        assert new_shape is not None
        assert new_shape.Width == original_width


class TestIntegration:
    """Test integration of tables and images."""

    def test_document_with_tables_and_images(self, test_document, sample_image_path):
        """Test creating a document with both tables and images."""
        from mcp_server.app_interaction.word_editor_enhanced import (
            create_table,
            insert_image_from_file,
        )

        # Add a table
        table_data = [["Item", "Count"], ["Apples", "5"], ["Oranges", "3"]]
        table = create_table(test_document, 3, 2, table_data)

        # Add some text
        test_document.Content.InsertAfter("\n\nHere's an image:\n")

        # Add an image
        shape = insert_image_from_file(test_document, sample_image_path)

        # Verify both exist
        assert test_document.Tables.Count == 1
        assert test_document.InlineShapes.Count == 1

    @pytest.mark.asyncio
    async def test_mcp_tool_create_table(self, test_document):
        """Test the MCP tool for creating tables."""
        # Mock getting the document
        import unittest.mock as mock

        from mcp_server.server_enhanced import create_word_table

        with mock.patch("mcp_server.app_interaction.word_editor.get_word_app") as mock_get_word:
            with mock.patch("mcp_server.app_interaction.word_editor.get_active_document") as mock_get_doc:
                mock_get_word.return_value = test_document.Application
                mock_get_doc.return_value = test_document

                data = [["A", "B"], ["1", "2"]]
                result = await create_word_table(2, 2, data, header_row=True)

                assert "Successfully created" in result
                assert test_document.Tables.Count > 0


# Performance tests
class TestPerformance:
    """Test performance of operations."""

    def test_large_table_performance(self, test_document):
        """Test creating and manipulating large tables."""
        import time

        from mcp_server.app_interaction.word_editor_enhanced import create_table

        start_time = time.time()

        # Create a 50x10 table
        large_data = [[f"Cell {i},{j}" for j in range(10)] for i in range(50)]
        table = create_table(test_document, 50, 10, large_data)

        elapsed = time.time() - start_time

        assert table is not None
        assert table.Rows.Count == 50
        assert table.Columns.Count == 10
        assert elapsed < 10  # Should complete within 10 seconds

    def test_markdown_conversion_performance(self, test_document):
        """Test performance of markdown conversion with complex content."""
        import time

        from mcp_server.app_interaction.word_editor_enhanced import (
            create_table,
            get_markdown_with_tables_and_images,
        )

        # Create multiple tables
        for i in range(3):
            data = [[f"T{i}R{r}C{c}" for c in range(5)] for r in range(10)]
            create_table(test_document, 10, 5, data)

        start_time = time.time()
        markdown = get_markdown_with_tables_and_images(test_document)
        elapsed = time.time() - start_time

        assert markdown is not None
        assert len(markdown) > 0
        assert elapsed < 5  # Should complete within 5 seconds


if __name__ == "__main__":
    # Run tests
    pytest.main([__file__, "-v"])
