'use strict';

const ExcelJS = require('exceljs');

const SUGGESTIONS_HEADER = 'Suggestions';

/**
 * Parse an .xlsx buffer into a UI-friendly document model.
 * Ensures each sheet has a trailing "Suggestions" column.
 */
async function parseWorkbook(buffer) {
  const wb = new ExcelJS.Workbook();
  // exceljs accepts Buffer / Uint8Array
  await wb.xlsx.load(buffer);

  const sheets = [];
  wb.eachSheet((worksheet) => {
    const name = worksheet.name;
    const grid = [];

    worksheet.eachRow({ includeEmpty: true }, (row, rowNumber) => {
      const values = row.values; // 1-indexed array
      const cells = [];
      const last = Math.max(row.cellCount, (values && values.length - 1) || 0);
      for (let c = 1; c <= last; c++) {
        cells.push(cellToString(row.getCell(c).value));
      }
      // Ensure contiguous rows (ExcelJS skips fully empty rows in eachRow by default
      // unless includeEmpty — still pad gaps).
      while (grid.length < rowNumber - 1) {
        grid.push([]);
      }
      grid[rowNumber - 1] = cells;
    });

    let maxCols = 0;
    for (const row of grid) {
      if (row.length > maxCols) maxCols = row.length;
    }
    if (maxCols === 0) maxCols = 1;

    for (const row of grid) {
      while (row.length < maxCols) row.push('');
    }

    if (grid.length === 0) {
      grid.push(Array(maxCols).fill(''));
    }

    ensureSuggestionsColumn(grid);

    sheets.push({
      name,
      headers: grid[0],
      rows: grid.slice(1).map((cells, index) => ({
        // Excel row number: header is row 1, first data row is 2.
        rowIndex: index + 2,
        cells,
      })),
      suggestionColIndex: grid[0].length - 1,
    });
  });

  return { sheets };
}

function cellToString(value) {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  if (typeof value === 'object') {
    // Rich text, hyperlink, formula result, etc.
    if (value.richText) {
      return value.richText.map((t) => t.text || '').join('');
    }
    if (value.text !== undefined) return String(value.text);
    if (value.result !== undefined) return cellToString(value.result);
    if (value.formula !== undefined) return cellToString(value.result ?? value.formula);
    if (value.sharedFormula !== undefined) return cellToString(value.result ?? '');
    if (value.hyperlink && value.text) return String(value.text);
  }
  return String(value);
}

function ensureSuggestionsColumn(grid) {
  const header = grid[0] || [];
  let idx = header.findIndex(
    (h) => String(h).trim().toLowerCase() === SUGGESTIONS_HEADER.toLowerCase()
  );
  if (idx === -1) {
    header.push(SUGGESTIONS_HEADER);
    idx = header.length - 1;
    for (let r = 1; r < grid.length; r++) {
      grid[r].push('');
    }
  } else {
    for (let r = 0; r < grid.length; r++) {
      while (grid[r].length <= idx) grid[r].push('');
    }
  }
  if (idx !== header.length - 1) {
    for (const row of grid) {
      const [val] = row.splice(idx, 1);
      row.push(val === undefined ? '' : val);
    }
  }
}

/**
 * Apply live suggestions into the suggestions column text for display.
 * Format per cell: "Author: text" lines joined by newlines.
 */
function applySuggestionsToSheets(sheets, suggestions) {
  return sheets.map((sheet) => {
    const byRow = new Map();
    for (const s of suggestions) {
      if (s.sheet !== sheet.name) continue;
      if (!byRow.has(s.row)) byRow.set(s.row, []);
      byRow.get(s.row).push(s);
    }

    const col = sheet.suggestionColIndex;
    const rows = sheet.rows.map((row) => {
      const cells = row.cells.slice();
      const list = byRow.get(row.rowIndex) || [];
      if (list.length > 0) {
        cells[col] = list.map((s) => `${s.author}: ${s.text}`).join('\n');
      }
      return { ...row, cells };
    });

    return { ...sheet, rows };
  });
}

/**
 * Rebuild an .xlsx buffer from sheets (for download).
 */
async function sheetsToBuffer(sheets) {
  const wb = new ExcelJS.Workbook();
  for (const sheet of sheets) {
    const ws = wb.addWorksheet(sheet.name.slice(0, 31));
    ws.addRow(sheet.headers);
    for (const row of sheet.rows) {
      ws.addRow(row.cells);
    }
  }
  const arrayBuffer = await wb.xlsx.writeBuffer();
  return Buffer.from(arrayBuffer);
}

module.exports = {
  SUGGESTIONS_HEADER,
  parseWorkbook,
  applySuggestionsToSheets,
  sheetsToBuffer,
};
