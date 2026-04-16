# MCP XLSX Analyzer

A [Model Context Protocol (MCP)](https://modelcontextprotocol.io/) server that gives AI assistants the ability to read and analyze Excel and CSV files.

Works with any MCP-compatible client: **Claude Code**, **Claude Desktop**, **Cursor**, **Cline**, and others.

### What it does

Reads cell values, raw formulas, cell styles (font, fill, borders, alignment), merged cells, column/row dimensions, and number formats from spreadsheet files — giving the AI full visibility into both data and structure.

## Tools

| Tool | Description |
|------|-------------|
| `xlsx_read_data` | Read cell values with formulas evaluated to cached results. Returns values, number formats, and merged cells. |
| `xlsx_read_full` | Read values, raw formulas, cell styles (font, fill, border, alignment), merged cells, and column/row dimensions. |
| `xlsx_list_sheets` | List all sheets with dimensions, row/col counts, and merged cell count. |
| `csv_read` | Read CSV/TSV files. Auto-detects delimiter from extension. |

## Installation

```bash
git clone https://github.com/agopaz/mcp-xlsx-analyzer.git
cd mcp-xlsx-analyzer
npm install
```

Requires Node.js >= 18.

## Configuration

Add to your `.claude/.mcp.json` (or equivalent MCP client config):

```json
{
  "mcpServers": {
    "xlsx-analyzer": {
      "command": "node",
      "args": ["/absolute/path/to/mcp-xlsx-analyzer/src/index.js"]
    }
  }
}
```

## Usage examples

### List sheets

```json
{
  "name": "xlsx_list_sheets",
  "arguments": {
    "file_path": "/path/to/file.xlsx"
  }
}
```

### Read data (values only)

```json
{
  "name": "xlsx_read_data",
  "arguments": {
    "file_path": "/path/to/file.xlsx",
    "sheet": "Sheet1",
    "range": "A1:Z100"
  }
}
```

### Read full (values + formulas + styles)

```json
{
  "name": "xlsx_read_full",
  "arguments": {
    "file_path": "/path/to/file.xlsx",
    "sheet": "Sheet1"
  }
}
```

### Read CSV

```json
{
  "name": "csv_read",
  "arguments": {
    "file_path": "/path/to/data.csv",
    "max_rows": 100
  }
}
```

## Supported formats

- `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls` (Excel)
- `.csv`, `.tsv`, `.tab` (delimited text)

## Compatible MCP clients

- [Claude Code](https://docs.anthropic.com/en/docs/claude-code) (CLI)
- [Claude Desktop](https://claude.ai/download)
- [Cursor](https://cursor.sh/)
- [Cline](https://github.com/cline/cline) (VS Code)
- Any client implementing the [MCP specification](https://modelcontextprotocol.io/)

## License

MIT
