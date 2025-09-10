# Migration Guide: Adding Table and Media Support to Word MCP Server

## Overview

This guide explains how to integrate the new table manipulation and image/media handling features into the existing Microsoft Office MCP Server.

## New Features Added

### 🏗️ Table Operations
- Create tables with data and styling
- Update individual cells with formatting
- Add/remove rows and columns
- Convert tables to/from markdown
- Apply Word table styles

### 🖼️ Media Operations
- Insert images from files, URLs, or base64 data
- Resize and position images
- Add captions and alt text
- Replace existing images
- Extract image information

## File Structure

```
mcp_server/
├── app_interaction/
│   ├── word_editor.py                 # Original (unchanged)
│   └── word_editor_enhanced.py        # NEW: Table & media functions
├── server.py                           # Original (needs minor updates)
└── server_enhanced.py                  # NEW: Enhanced MCP tools
tests/
└── test_word_tables_and_media.py      # NEW: Test suite
```

## Integration Steps

### Option 1: Minimal Integration (Recommended for Testing)

1. **Keep existing files intact**
2. **Import enhanced server alongside existing one:**

```python
# In your main application
from mcp_server.server import create_mcp_server
from mcp_server.server_enhanced import add_enhanced_word_tools

# Create base server
mcp = create_mcp_server()

# Add new features
add_enhanced_word_tools(mcp)
```

### Option 2: Full Integration (Production Deployment)

1. **Merge enhanced functions into word_editor.py:**

```python
# In word_editor.py, add at the end:
from mcp_server.app_interaction.word_editor_enhanced import (
    # Table functions
    create_table,
    update_table_cell,
    add_table_row,
    add_table_column,
    get_table_as_markdown,
    create_table_from_markdown,

    # Image functions
    insert_image_from_file,
    insert_image_from_url,
    insert_image_from_base64,
    add_image_caption,
    get_all_images_info,
    replace_image,

    # Enhanced markdown
    get_markdown_with_tables_and_images,

    # Classes
    TableStyle,
    ImageProperties,
    TableAlignment,
    ImageAlignment
)
```

2. **Update server.py with new tools:**

```python
# Add these tools to your existing server.py

@mcp.tool()
async def create_word_table(
    rows: int,
    cols: int,
    data: list[list[str]] | None = None,
    header_row: bool = True,
    ctx: Context = None
) -> str:
    """Create a table in the Word document."""
    # Implementation from server_enhanced.py

@mcp.tool()
async def insert_image_into_word(
    source: str,
    source_type: str = "file",
    width: int | None = None,
    caption: str | None = None,
    ctx: Context = None
) -> str:
    """Insert an image into the Word document."""
    # Implementation from server_enhanced.py
```

## Usage Examples

### Creating a Table

```python
# Via MCP tool
await create_word_table(
    rows=3,
    cols=3,
    data=[
        ["Product", "Q1", "Q2"],
        ["Laptops", "100", "150"],
        ["Phones", "200", "250"]
    ],
    header_row=True
)

# Direct Python usage
from mcp_server.app_interaction.word_editor_enhanced import create_table, TableStyle

style = TableStyle(
    style_name="Medium Grid 1",
    header_row=True,
    banded_rows=True
)
table = create_table(doc, 3, 3, data, style)
```

### Inserting Images

```python
# From file
await insert_image_into_word(
    source="C:/images/chart.png",
    source_type="file",
    width=400,
    caption="Sales Chart Q1 2024"
)

# From URL
await insert_image_into_word(
    source="https://example.com/logo.png",
    source_type="url",
    alignment="center"
)

# From base64
await insert_image_into_word(
    source="iVBORw0KGgoAAAANS...",
    source_type="base64",
    alt_text="Company Logo"
)
```

### Working with Markdown Tables

```python
# Create table from markdown
markdown_table = """
| Name | Department | Salary |
|------|------------|--------|
| Alice | Engineering | $100K |
| Bob | Sales | $80K |
"""
await create_table_from_markdown(markdown_table)

# Export tables to markdown
markdown_content = await get_word_tables_as_markdown()
```

## Enhanced Markdown Conversion

The new `get_markdown_with_tables_and_images()` function provides richer document extraction:

```python
# Old way (basic text and formatting)
content = get_markdown_representation(doc)

# New way (includes tables and image references)
enhanced_content = get_markdown_with_tables_and_images(doc)
```

## Testing

Run the test suite to verify functionality:

```bash
# Run all tests
pytest tests/test_word_tables_and_media.py -v

# Run specific test categories
pytest tests/test_word_tables_and_media.py::TestTableOperations -v
pytest tests/test_word_tables_and_media.py::TestImageOperations -v
```

## Backward Compatibility

✅ **Fully backward compatible** - All existing functions remain unchanged
✅ **No breaking changes** - New features are additive only
✅ **Optional integration** - Can run alongside existing code

## Performance Considerations

1. **Large Tables**: Creating tables > 100 rows may take several seconds
2. **Image Downloads**: URL-based images depend on network speed
3. **Batch Operations**: Use `ScreenUpdating = False` for multiple operations

```python
# Example: Batch operations
word_app.ScreenUpdating = False
try:
    # Perform multiple operations
    for i in range(10):
        create_table(doc, 5, 5)
finally:
    word_app.ScreenUpdating = True
```

## Error Handling

New exception types for better error management:

```python
from mcp_server.app_interaction.word_editor_enhanced import (
    TableOperationError,
    MediaOperationError
)

try:
    table = create_table(doc, rows, cols, data)
except TableOperationError as e:
    print(f"Table operation failed: {e}")

try:
    shape = insert_image_from_url(doc, url)
except MediaOperationError as e:
    print(f"Media operation failed: {e}")
```

## Configuration

No additional configuration required. The features use the same Word COM interface as the existing implementation.

## Troubleshooting

### Common Issues

1. **"Image file not found"**
   - Verify file path is absolute or relative to current directory
   - Check file permissions

2. **"Failed to create table: Invalid range"**
   - Ensure cursor/selection is in valid document position
   - Check if document is protected or read-only

3. **"Failed to download image from URL"**
   - Verify URL is accessible
   - Check firewall/proxy settings
   - Ensure URL returns valid image content

### Debug Mode

Enable detailed logging:

```python
import logging
logging.basicConfig(level=logging.DEBUG)
```

## Next Steps

1. **Test in development** environment first
2. **Gradually migrate** existing workflows
3. **Monitor performance** with large documents
4. **Collect user feedback** on new features
5. **Consider adding**:
   - Table templates
   - Chart creation from tables
   - Smart image compression
   - Batch image operations

## Support

For issues or questions:
1. Check test files for usage examples
2. Review error messages for specific guidance
3. Consult the enhanced docstrings in code
4. Reference the original word_editor.py for patterns

## Conclusion

These enhancements significantly expand Word document manipulation capabilities while maintaining the existing architecture and patterns. The modular design allows for flexible integration based on your needs.
