# Claude Excel Toolkit

A Claude Code plugin for QA teams to perform batch operations on Excel (.xlsx) test datasets.

## Features

| Operation | Description |
|-----------|-------------|
| Table Overview | View structure: rows, columns, headers, image distribution, data preview |
| Image Extraction | Extract images from cells, classified by column into separate folders |
| Batch Image Insert | Insert images from a folder into a specified column with auto row-height/col-width |
| Batch Fill | Bulk write text content into a specified column |
| Add Column | Insert new column at any position with optional default value |
| Delete Column | Remove column by name, number, or letter |
| Cell Coloring | Set background or font color for a range of cells |
| Conditional Coloring | Auto-color cells based on keyword matching rules |
| Table Merge | Combine multiple xlsx files into one |
| Table Split | Split a table into multiple files by column value |
| Row Filter Export | Filter rows by condition and export to a new file |

## Safety Features

- **Non-destructive writes**: Never overwrites the original file directly
- **File lock protection**: When the Excel file is occupied (e.g., opened in Excel), automatically creates a new file with timestamp suffix (`_processed_YYYYMMDD_HHMMSS.xlsx`)
- **Pre-operation confirmation**: Displays affected scope before executing any modification

## Installation

```bash
/plugin install github:Langxecho/claude-excel-toolkit
```

## Usage

### Automatic Activation

The skill activates automatically when you mention keywords like:

- "extract images", "insert images", "batch fill"
- "add column", "delete column", "color cells"
- "merge tables", "split table", "filter rows"
- Or their Chinese equivalents

### Manual Activation

```
/claude-excel-toolkit:excel
```

### Example Commands (Natural Language)

```
Extract all images from test-results.xlsx and classify by column

Insert images from ./output/ folder into column F of results.xlsx

Fill column "Model" with "GPT-4o" for all rows

Add a new column "Score" after the "Result" column

Delete the "Temp" column from data.xlsx

Highlight cells in the "Status" column: red for "failed", green for "passed"

Merge all xlsx files in this directory into one

Split report.xlsx by the "Model" column into separate files

Export only rows where "Result" contains "error"
```

## Requirements

The plugin automatically installs required Python dependencies:

- `openpyxl` - Excel file manipulation
- `Pillow` - Image processing

## Technical Notes

### Image Extraction

Standard openpyxl image handling has a known limitation where `image.path` returns the same value for all images. This plugin solves it by parsing the xlsx internal XML structure (`drawing1.xml` + `_rels`) to build precise cell-to-image mappings.

### Image Insertion

- `openpyxl.load_workbook()` does not preserve existing embedded images. The plugin warns users about this before insertion.
- Images are auto-scaled to fit within configurable max dimensions (default 200x200px).
- Row heights and column widths are automatically adjusted.

## License

MIT
