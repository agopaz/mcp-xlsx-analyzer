#!/usr/bin/env node

/**
 * MCP Server — XLSX/CSV Analyzer
 *
 * Tools:
 *   xlsx_read_data   — cell values with formulas evaluated (cached values)
 *   xlsx_read_full   — values + raw formulas + styles + structure
 *   xlsx_list_sheets — sheet names, dimensions, merged cell count
 *   csv_read         — read CSV/TSV files
 */

import { createRequire } from 'module';
import { createInterface } from 'readline';
import { readFileSync, existsSync } from 'fs';
import { extname, resolve } from 'path';

const require = createRequire(import.meta.url);
const XLSX = require('xlsx');

const SERVER_NAME = 'xlsx-analyzer';
const SERVER_VERSION = '1.1.0';

// ─── Tool definitions ───────────────────────────────────────────────────────

const TOOLS = [
  {
    name: 'xlsx_read_data',
    description:
      'Read XLSX cell values with formulas evaluated to their cached results. Returns values, number formats, and merged cells. Use for quick data overview.',
    inputSchema: {
      type: 'object',
      properties: {
        file_path: { type: 'string', description: 'Absolute path to the .xlsx file' },
        sheet: { type: 'string', description: 'Sheet name (optional, default: all sheets)' },
        range: { type: 'string', description: "Cell range e.g. 'A1:Z100' (optional, default: all cells)" },
      },
      required: ['file_path'],
    },
  },
  {
    name: 'xlsx_read_full',
    description:
      'Read XLSX with raw formulas, cell styles (font, fill, border, alignment, number format), merged cells, and column/row dimensions. Use for deep analysis of spreadsheet structure and formatting.',
    inputSchema: {
      type: 'object',
      properties: {
        file_path: { type: 'string', description: 'Absolute path to the .xlsx file' },
        sheet: { type: 'string', description: 'Sheet name (optional, default: all sheets)' },
        range: { type: 'string', description: "Cell range e.g. 'A1:Z100' (optional, default: all cells)" },
      },
      required: ['file_path'],
    },
  },
  {
    name: 'xlsx_list_sheets',
    description: 'List all sheets in an XLSX file with their dimensions, row/col counts, and merged cell count.',
    inputSchema: {
      type: 'object',
      properties: {
        file_path: { type: 'string', description: 'Absolute path to the .xlsx file' },
      },
      required: ['file_path'],
    },
  },
  {
    name: 'csv_read',
    description: 'Read a CSV or TSV file. Auto-detects delimiter from extension (.tsv/.tab = tab, else comma).',
    inputSchema: {
      type: 'object',
      properties: {
        file_path: { type: 'string', description: 'Absolute path to the CSV/TSV file' },
        delimiter: { type: 'string', description: 'Column delimiter (optional, auto-detected from extension)' },
        max_rows: { type: 'integer', description: 'Maximum rows to read (optional, default: all)' },
      },
      required: ['file_path'],
    },
  },
];

// ─── XLSX helpers ───────────────────────────────────────────────────────────

function loadWorkbook(filePath) {
  const absPath = resolve(filePath);
  if (!existsSync(absPath)) {
    throw new Error(`File not found: ${absPath}`);
  }
  const ext = extname(absPath).toLowerCase();
  if (!['.xlsx', '.xlsm', '.xltx', '.xltm', '.xls'].includes(ext)) {
    throw new Error(`Not an Excel file: ${ext}`);
  }
  return XLSX.read(readFileSync(absPath), {
    cellStyles: true,
    cellFormula: true,
    cellNF: true,
    cellDates: true,
    sheetStubs: false,
  });
}

function decodeRange(rangeStr) {
  return XLSX.utils.decode_range(rangeStr);
}

function cellInRange(cellRef, range) {
  const cell = XLSX.utils.decode_cell(cellRef);
  return cell.r >= range.s.r && cell.r <= range.e.r && cell.c >= range.s.c && cell.c <= range.e.c;
}

function formatValue(cell) {
  if (!cell) return null;
  if (cell.t === 'n') return cell.v;
  if (cell.t === 'b') return cell.v;
  if (cell.t === 'd') return cell.v instanceof Date ? cell.v.toISOString() : String(cell.v);
  if (cell.t === 's') return cell.v;
  if (cell.t === 'e') return `#ERROR(${cell.v})`;
  return cell.v != null ? cell.v : null;
}

// ─── Style resolution from workbook-level Styles ────────────────────────────

/**
 * SheetJS community edition stores styles at workbook level in wb.Styles:
 *   - Fonts[], Fills[], Borders[] — style definition arrays
 *   - CellXf[] — maps cell style index to font/fill/border IDs
 *
 * Each cell.s may contain partial info (fill data inline) but font/border
 * must be resolved via CellXf index. We build a resolver from wb.Styles.
 */
function buildStyleResolver(wb) {
  const S = wb.Styles;
  if (!S) return null;

  const fonts = S.Fonts || [];
  const fills = S.Fills || [];
  const borders = S.Borders || [];
  const cellXf = S.CellXf || [];

  return {
    resolve(cell) {
      // Try to find CellXf index — SheetJS stores it inconsistently
      // Check cell.s for xfId or try to match via cell style index
      let xfIdx = null;

      // SheetJS may store the xf index directly
      if (cell.s != null && typeof cell.s === 'number') {
        xfIdx = cell.s;
      } else if (cell.s && cell.s.xfId != null) {
        xfIdx = cell.s.xfId;
      }

      // Build result from inline cell.s data + CellXf resolution
      const result = {};

      if (xfIdx != null && xfIdx < cellXf.length) {
        const xf = cellXf[xfIdx];
        // Font
        if (xf.fontId != null && xf.fontId < fonts.length && xf.fontId > 0) {
          result.font = this._extractFont(fonts[xf.fontId]);
        }
        // Fill
        if (xf.fillId != null && xf.fillId < fills.length && xf.fillId > 1) {
          result.fill = this._extractFill(fills[xf.fillId]);
        }
        // Border
        if (xf.borderId != null && xf.borderId < borders.length && xf.borderId > 0) {
          result.border = this._extractBorder(borders[xf.borderId]);
        }
        // Alignment from CellXf
        if (xf.alignment) {
          const a = this._extractAlignment(xf.alignment);
          if (a) result.alignment = a;
        }
      }

      // Also check inline cell.s for fill data (SheetJS puts some fill info here)
      if (cell.s && typeof cell.s === 'object') {
        if (cell.s.patternType || cell.s.fgColor || cell.s.bgColor) {
          const inlineFill = {};
          if (cell.s.patternType && cell.s.patternType !== 'none') inlineFill.pattern = cell.s.patternType;
          if (cell.s.fgColor && cell.s.fgColor.rgb) inlineFill.fg_color = cell.s.fgColor.rgb;
          if (cell.s.bgColor && cell.s.bgColor.rgb) inlineFill.bg_color = cell.s.bgColor.rgb;
          if (Object.keys(inlineFill).length) {
            result.fill = { ...result.fill, ...inlineFill };
          }
        }
        if (cell.s.font) {
          const f = this._extractFont(cell.s.font);
          if (f) result.font = { ...result.font, ...f };
        }
        if (cell.s.alignment) {
          const a = this._extractAlignment(cell.s.alignment);
          if (a) result.alignment = { ...result.alignment, ...a };
        }
      }

      return Object.keys(result).length ? result : null;
    },

    _extractFont(f) {
      if (!f) return null;
      const r = {};
      if (f.bold) r.bold = true;
      if (f.italic) r.italic = true;
      if (f.underline) r.underline = true;
      if (f.strike) r.strike = true;
      if (f.sz) r.size = f.sz;
      if (f.name) r.name = f.name;
      if (f.color) {
        if (f.color.rgb) r.color = f.color.rgb;
        else if (f.color.theme != null) r.color_theme = f.color.theme;
      }
      return Object.keys(r).length ? r : null;
    },

    _extractFill(f) {
      if (!f) return null;
      const r = {};
      if (f.patternType && f.patternType !== 'none') r.pattern = f.patternType;
      if (f.fgColor) {
        if (f.fgColor.rgb) r.fg_color = f.fgColor.rgb;
        else if (f.fgColor.theme != null) r.fg_theme = f.fgColor.theme;
      }
      if (f.bgColor) {
        if (f.bgColor.rgb) r.bg_color = f.bgColor.rgb;
        else if (f.bgColor.theme != null) r.bg_theme = f.bgColor.theme;
      }
      return Object.keys(r).length ? r : null;
    },

    _extractBorder(b) {
      if (!b) return null;
      const r = {};
      for (const side of ['left', 'right', 'top', 'bottom']) {
        if (b[side] && b[side].style) {
          const entry = { style: b[side].style };
          if (b[side].color && b[side].color.rgb) entry.color = b[side].color.rgb;
          r[side] = entry;
        }
      }
      return Object.keys(r).length ? r : null;
    },

    _extractAlignment(a) {
      if (!a) return null;
      const r = {};
      if (a.horizontal) r.horizontal = a.horizontal;
      if (a.vertical) r.vertical = a.vertical;
      if (a.wrapText) r.wrap_text = true;
      if (a.textRotation) r.rotation = a.textRotation;
      return Object.keys(r).length ? r : null;
    },
  };
}

/**
 * Scan XML for cell style indices.
 * SheetJS doesn't expose the per-cell xf index directly in community edition,
 * so we parse the raw XML strings that SheetJS stores internally.
 */
function getCellStyleMap(wb, sheetName) {
  const map = {};

  // SheetJS stores raw XML in wb.Sheets[name]['!xml'] or in the zip
  // Try to extract from the internal zip data
  try {
    const zip = wb.Custprops || wb.Props || null;
    // Alternative: parse directly from the sheet XML stored in the files
    const files = wb.Directory || wb.files || (wb.Sheets && wb.Sheets[sheetName] && wb.Sheets[sheetName]['!data']);
  } catch (e) {
    // Fallback: no XML access
  }

  return map;
}

/**
 * Alternative style resolver: parse styles directly from XLSX XML.
 * Since SheetJS community edition doesn't expose cell-to-style mapping cleanly,
 * we re-read the file and extract the 's' attribute from sheet XML.
 */
function extractStyleIndices(filePath, sheetIndex) {
  const map = {};
  try {
    const JSZip = null; // Would need JSZip for proper extraction
    // For now, use a regex-based approach on the raw XML

    const AdmZip = require('adm-zip');
    const zip = new AdmZip(filePath);
    const sheetXml = zip.readAsText(`xl/worksheets/sheet${sheetIndex + 1}.xml`);

    // Parse <c r="A1" s="2" t="s"><v>0</v></c> patterns
    const cellRegex = /<c\s+r="([A-Z]+\d+)"[^>]*?\bs="(\d+)"[^>]*?\/?>/g;
    let match;
    while ((match = cellRegex.exec(sheetXml)) !== null) {
      map[match[1]] = parseInt(match[2], 10);
    }
  } catch (e) {
    // adm-zip not available, fallback to no style indices
  }
  return map;
}

// ─── Tool implementations ───────────────────────────────────────────────────

function xlsxReadData(args) {
  const wb = loadWorkbook(args.file_path);
  const result = { file: args.file_path, sheet_names: wb.SheetNames, sheets: {} };
  const sheetNames = args.sheet ? [args.sheet] : wb.SheetNames;

  for (const name of sheetNames) {
    const ws = wb.Sheets[name];
    if (!ws) continue;

    const ref = ws['!ref'] || 'A1';
    const sheetRange = decodeRange(ref);
    const filterRange = args.range ? decodeRange(args.range) : null;
    const merges = (ws['!merges'] || []).map((m) => XLSX.utils.encode_range(m));

    const sheet = {
      dimensions: ref,
      rows: sheetRange.e.r - sheetRange.s.r + 1,
      cols: sheetRange.e.c - sheetRange.s.c + 1,
      merged_cells: merges,
      data: {},
    };

    for (const key of Object.keys(ws)) {
      if (key[0] === '!') continue;
      if (filterRange && !cellInRange(key, filterRange)) continue;

      const cell = ws[key];
      const val = formatValue(cell);
      if (val == null) continue;

      const entry = { value: val };
      if (cell.f) entry.computed = true;
      if (cell.z && cell.z !== 'General') entry.format = cell.z;
      if (cell.w) entry.formatted = cell.w;
      sheet.data[key] = entry;
    }

    result.sheets[name] = sheet;
  }
  return result;
}

function xlsxReadFull(args) {
  const absPath = resolve(args.file_path);
  const wb = loadWorkbook(args.file_path);
  const resolver = buildStyleResolver(wb);
  const result = { file: args.file_path, sheet_names: wb.SheetNames, sheets: {} };
  const sheetNames = args.sheet ? [args.sheet] : wb.SheetNames;

  for (let si = 0; si < wb.SheetNames.length; si++) {
    const name = wb.SheetNames[si];
    if (!sheetNames.includes(name)) continue;

    const ws = wb.Sheets[name];
    if (!ws) continue;

    // Try to get per-cell style indices from XML
    const styleMap = extractStyleIndices(absPath, si);

    const ref = ws['!ref'] || 'A1';
    const sheetRange = decodeRange(ref);
    const filterRange = args.range ? decodeRange(args.range) : null;
    const merges = (ws['!merges'] || []).map((m) => XLSX.utils.encode_range(m));

    const sheet = {
      dimensions: ref,
      rows: sheetRange.e.r - sheetRange.s.r + 1,
      cols: sheetRange.e.c - sheetRange.s.c + 1,
      merged_cells: merges,
      cells: {},
    };

    // Column widths
    if (ws['!cols']) {
      const colWidths = {};
      ws['!cols'].forEach((col, i) => {
        if (col && col.wch) colWidths[XLSX.utils.encode_col(i)] = col.wch;
      });
      if (Object.keys(colWidths).length) sheet.column_widths = colWidths;
    }

    // Row heights
    if (ws['!rows']) {
      const rowHeights = {};
      ws['!rows'].forEach((row, i) => {
        if (row && row.hpt) rowHeights[String(i + 1)] = row.hpt;
      });
      if (Object.keys(rowHeights).length) sheet.row_heights = rowHeights;
    }

    // CellXf array for resolving styles by index
    const cellXf = (wb.Styles && wb.Styles.CellXf) || [];
    const fonts = (wb.Styles && wb.Styles.Fonts) || [];
    const fills = (wb.Styles && wb.Styles.Fills) || [];
    const borders = (wb.Styles && wb.Styles.Borders) || [];

    for (const key of Object.keys(ws)) {
      if (key[0] === '!') continue;
      if (filterRange && !cellInRange(key, filterRange)) continue;

      const cell = ws[key];
      const info = {};

      // Formula
      if (cell.f) {
        info.formula = `=${cell.f}`;
        info.type = 'formula';
        const computed = formatValue(cell);
        if (computed != null) info.cached_value = computed;
      } else {
        const val = formatValue(cell);
        if (val == null) continue;
        info.value = val;
        info.type = cell.t === 'n' ? 'number' : cell.t === 's' ? 'string' : cell.t === 'b' ? 'boolean' : cell.t === 'd' ? 'date' : cell.t;
      }

      // Number format
      if (cell.z && cell.z !== 'General') info.number_format = cell.z;
      if (cell.w) info.formatted = cell.w;

      // Resolve full styles via CellXf index
      const xfIdx = styleMap[key]; // from XML parsing
      if (xfIdx != null && xfIdx < cellXf.length) {
        const xf = cellXf[xfIdx];
        const style = {};

        if (xf.fontId != null && xf.fontId > 0 && xf.fontId < fonts.length) {
          style.font = resolveFont(fonts[xf.fontId]);
        }
        if (xf.fillId != null && xf.fillId > 1 && xf.fillId < fills.length) {
          style.fill = resolveFill(fills[xf.fillId]);
        }
        if (xf.borderId != null && xf.borderId > 0 && xf.borderId < borders.length) {
          style.border = resolveBorder(borders[xf.borderId]);
        }
        if (xf.alignment) {
          style.alignment = resolveAlignment(xf.alignment);
        }

        if (Object.keys(style).length) info.style = style;
      } else if (resolver) {
        // Fallback to inline cell.s resolution
        const style = resolver.resolve(cell);
        if (style) info.style = style;
      }

      sheet.cells[key] = info;
    }

    result.sheets[name] = sheet;
  }
  return result;
}

function resolveFont(f) {
  if (!f) return null;
  const r = {};
  if (f.bold) r.bold = true;
  if (f.italic) r.italic = true;
  if (f.underline) r.underline = true;
  if (f.strike) r.strike = true;
  if (f.sz) r.size = f.sz;
  if (f.name) r.name = f.name;
  if (f.color) {
    if (f.color.rgb) r.color = f.color.rgb;
    else if (f.color.theme != null) r.color_theme = f.color.theme;
  }
  return Object.keys(r).length ? r : null;
}

function resolveFill(f) {
  if (!f) return null;
  const r = {};
  if (f.patternType && f.patternType !== 'none') r.pattern = f.patternType;
  if (f.fgColor) {
    if (f.fgColor.rgb) r.fg_color = f.fgColor.rgb;
    else if (f.fgColor.theme != null) r.fg_theme = f.fgColor.theme;
  }
  if (f.bgColor) {
    if (f.bgColor.rgb) r.bg_color = f.bgColor.rgb;
    else if (f.bgColor.theme != null) r.bg_theme = f.bgColor.theme;
  }
  return Object.keys(r).length ? r : null;
}

function resolveBorder(b) {
  if (!b) return null;
  const r = {};
  for (const side of ['left', 'right', 'top', 'bottom']) {
    if (b[side] && b[side].style) {
      const entry = { style: b[side].style };
      if (b[side].color && b[side].color.rgb) entry.color = b[side].color.rgb;
      r[side] = entry;
    }
  }
  return Object.keys(r).length ? r : null;
}

function resolveAlignment(a) {
  if (!a) return null;
  const r = {};
  if (a.horizontal) r.horizontal = a.horizontal;
  if (a.vertical) r.vertical = a.vertical;
  if (a.wrapText) r.wrap_text = true;
  if (a.textRotation) r.rotation = a.textRotation;
  return Object.keys(r).length ? r : null;
}

function xlsxListSheets(args) {
  const wb = loadWorkbook(args.file_path);
  return {
    file: args.file_path,
    sheets: wb.SheetNames.map((name) => {
      const ws = wb.Sheets[name];
      const ref = ws['!ref'] || 'A1';
      const range = decodeRange(ref);
      return {
        name,
        dimensions: ref,
        rows: range.e.r - range.s.r + 1,
        cols: range.e.c - range.s.c + 1,
        merged_cells: (ws['!merges'] || []).length,
      };
    }),
  };
}

function csvRead(args) {
  const absPath = resolve(args.file_path);
  if (!existsSync(absPath)) {
    throw new Error(`File not found: ${absPath}`);
  }

  const ext = extname(absPath).toLowerCase();
  const delimiter = args.delimiter || (['.tsv', '.tab'].includes(ext) ? '\t' : ',');

  const content = readFileSync(absPath, 'utf-8');
  const wb = XLSX.read(content, { type: 'string', FS: delimiter });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

  const rows = args.max_rows ? data.slice(0, args.max_rows) : data;

  return {
    file: args.file_path,
    delimiter,
    total_rows: rows.length,
    columns: rows[0] ? rows[0].length : 0,
    headers: rows[0] || [],
    data: rows,
  };
}

// ─── MCP Protocol handler ───────────────────────────────────────────────────

function handleRequest(request) {
  const { method, id, params = {} } = request;

  if (method === 'initialize') {
    return {
      jsonrpc: '2.0',
      id,
      result: {
        protocolVersion: '2024-11-05',
        capabilities: { tools: {} },
        serverInfo: { name: SERVER_NAME, version: SERVER_VERSION },
      },
    };
  }

  if (method === 'notifications/initialized' || method === 'notifications/cancelled') {
    return null;
  }

  if (method === 'tools/list') {
    return { jsonrpc: '2.0', id, result: { tools: TOOLS } };
  }

  if (method === 'tools/call') {
    const toolName = params.name || '';
    const args = params.arguments || {};

    try {
      let data;
      switch (toolName) {
        case 'xlsx_read_data':
          data = xlsxReadData(args);
          break;
        case 'xlsx_read_full':
          data = xlsxReadFull(args);
          break;
        case 'xlsx_list_sheets':
          data = xlsxListSheets(args);
          break;
        case 'csv_read':
          data = csvRead(args);
          break;
        default:
          return {
            jsonrpc: '2.0',
            id,
            result: { content: [{ type: 'text', text: `Unknown tool: ${toolName}` }], isError: true },
          };
      }

      return {
        jsonrpc: '2.0',
        id,
        result: { content: [{ type: 'text', text: JSON.stringify(data, null, 2) }] },
      };
    } catch (e) {
      return {
        jsonrpc: '2.0',
        id,
        result: { content: [{ type: 'text', text: `Error: ${e.message}` }], isError: true },
      };
    }
  }

  if (method === 'ping') {
    return { jsonrpc: '2.0', id, result: {} };
  }

  return { jsonrpc: '2.0', id, error: { code: -32601, message: `Method not found: ${method}` } };
}

// ─── Stdio transport ────────────────────────────────────────────────────────

const rl = createInterface({ input: process.stdin, terminal: false });

rl.on('line', (line) => {
  const trimmed = line.trim();
  if (!trimmed) return;

  try {
    const request = JSON.parse(trimmed);
    const response = handleRequest(request);
    if (response) {
      process.stdout.write(JSON.stringify(response) + '\n');
    }
  } catch (e) {
    const err = { jsonrpc: '2.0', id: null, error: { code: -32700, message: `Parse error: ${e.message}` } };
    process.stdout.write(JSON.stringify(err) + '\n');
  }
});

rl.on('close', () => process.exit(0));

process.stderr.write(`[${SERVER_NAME}] v${SERVER_VERSION} started\n`);
