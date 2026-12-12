'use strict';

const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

async function main() {
  const outDir = path.join(__dirname, '..', 'sample');
  fs.mkdirSync(outDir, { recursive: true });

  const wb = new ExcelJS.Workbook();

  const budget = wb.addWorksheet('Budget');
  budget.addRows([
    ['Item', 'Owner', 'Amount', 'Status'],
    ['Cloud hosting', 'Ops', 42000, 'Draft'],
    ['Training budget', 'HR', 15000, 'Draft'],
    ['Laptop refresh', 'IT', 68000, 'Needs review'],
    ['Conference travel', 'Marketing', 22000, 'Draft'],
  ]);

  const risks = wb.addWorksheet('Risks');
  risks.addRows([
    ['Risk', 'Likelihood', 'Impact', 'Mitigation'],
    ['Vendor lock-in', 'Medium', 'High', 'Multi-cloud spike'],
    ['Key-person dependency', 'High', 'Medium', 'Pair coverage'],
    ['Data retention gaps', 'Low', 'High', 'Policy update Q2'],
  ]);

  const people = wb.addWorksheet('People');
  people.addRows([
    ['Name', 'Role', 'Team', 'Location'],
    ['Sam Rivera', 'Review lead', 'Finance', 'Melbourne'],
    ['Jordan Lee', 'Contributor', 'Ops', 'Sydney'],
    ['Priya Nair', 'Contributor', 'IT', 'Brisbane'],
  ]);

  const outPath = path.join(outDir, 'sample-review.xlsx');
  await wb.xlsx.writeFile(outPath);
  console.log('Wrote', outPath);
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
