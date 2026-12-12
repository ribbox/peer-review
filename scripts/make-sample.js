'use strict';

const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

async function buildFromData(data) {
  const wb = new ExcelJS.Workbook();
  for (const sheet of data.sheets) {
    const ws = wb.addWorksheet(sheet.name.slice(0, 31));
    for (const row of sheet.rows) {
      ws.addRow(row);
    }
  }
  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function main() {
  const sampleDir = path.join(__dirname, '..', 'sample');
  const dataPath = path.join(sampleDir, 'sample-data.json');
  const data = JSON.parse(fs.readFileSync(dataPath, 'utf8'));
  const buffer = await buildFromData(data);
  const outPath = path.join(sampleDir, data.filename || 'sample-review.xlsx');
  fs.writeFileSync(outPath, buffer);
  console.log('Wrote', outPath, '(optional local artifact; runtime seeds from sample-data.json)');
}

if (require.main === module) {
  main().catch((err) => {
    console.error(err);
    process.exit(1);
  });
}

module.exports = { buildFromData };
