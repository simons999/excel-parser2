const fs = require('fs');
const path = require('path');
const { parseFile } = require('./parser');
const { groupFiles } = require('./grouper');

const fileNames = fs.readdirSync('.').filter(f => f.endsWith('.xlsx')).sort();
const fileInputs = fileNames.map(f => ({ buffer: fs.readFileSync(path.join('.', f)), fileName: f }));

// ============================================================
// PHASE 1: Per-file parser output
// ============================================================
for (const { buffer: buf, fileName } of fileInputs) {
  const result = parseFile(buf, fileName);
  const { metadata, yearData } = result;

  console.log('\n' + '='.repeat(90));
  console.log(`File: ${metadata.fileName}`);
  console.log(`Company: ${metadata.company_name} | ID: ${metadata.company_id} | Source: ${metadata.data_source}`);
  console.log(`Branch: ${metadata.branch}`);
  console.log('='.repeat(90));

  // --- Summary table ---
  const fields = [
    'year', 'employees', 'revenue', 'net_income', 'ebit', 'personnel_costs',
    'total_assets', 'total_equity', 'dividends',
    'roe', 'operating_margin', 'net_profit_margin', 'asset_turnover', 'soliditet',
    'debt_ratio', 'dupont_check', 'leverage', 'revenue_growth',
    'retention_ratio', 'sgr',
  ];

  // Print as a formatted table (transposed: fields as rows, years as columns)
  const yearLabels = yearData.map(d => d.year);
  const colWidth = 14;

  // Header
  let header = 'Field'.padEnd(26);
  for (const yr of yearLabels) header += yr.padStart(colWidth);
  console.log(header);
  console.log('-'.repeat(26 + yearLabels.length * colWidth));

  for (const field of fields) {
    if (field === 'year') continue;
    let row = field.padEnd(26);
    for (const d of yearData) {
      const val = d[field];
      if (val === null || val === undefined) {
        row += '-'.padStart(colWidth);
      } else if (typeof val === 'number') {
        row += (Number.isInteger(val) ? val.toString() : val.toFixed(2)).padStart(colWidth);
      } else {
        row += String(val).padStart(colWidth);
      }
    }
    console.log(row);
  }

  // --- DuPont validation ---
  // Du Pont-modellen in the file = Return on Total Assets = npm × at
  // Full DuPont: ROE = npm × at × leverage = DuPont(file) × leverage
  console.log('\n  DuPont Validation:');
  console.log('    Check 1: DuPont(file) ≈ npm × at        (return on total assets)');
  console.log('    Check 2: ROE ≈ DuPont(file) × leverage  (full 3-factor DuPont)');
  console.log(
    '  ' + 'Year'.padEnd(10) +
    'DuPont(file)'.padStart(14) +
    'npm×at'.padStart(14) +
    'Chk1'.padStart(8) +
    'ROE(file)'.padStart(14) +
    'DuPont×lev'.padStart(14) +
    'Chk2'.padStart(8)
  );

  for (const d of yearData) {
    const npm = d.net_profit_margin;
    const at = d.asset_turnover;
    const lev = d.leverage;
    const calcROTA = (npm != null && at != null) ? npm * at : null;
    const calcROE = (d.dupont_check != null && lev != null) ? d.dupont_check * lev : null;

    const dpStr = d.dupont_check != null ? d.dupont_check.toFixed(2) : '-';
    const rotaStr = calcROTA != null ? calcROTA.toFixed(2) : '-';
    const roeStr = d.roe != null ? d.roe.toFixed(2) : '-';
    const calcRoeStr = calcROE != null ? calcROE.toFixed(2) : '-';

    let chk1 = '-';
    if (d.dupont_check != null && calcROTA != null) {
      const diff = Math.abs(d.dupont_check - calcROTA);
      chk1 = diff < 2 ? 'OK' : `Δ${diff.toFixed(1)}`;
    }

    let chk2 = '-';
    if (d.roe != null && calcROE != null) {
      const diff = Math.abs(d.roe - calcROE);
      chk2 = diff < 5 ? 'OK' : `Δ${diff.toFixed(1)}`;
    }

    console.log(
      '  ' + d.year.padEnd(10) +
      dpStr.padStart(14) +
      rotaStr.padStart(14) +
      chk1.padStart(8) +
      roeStr.padStart(14) +
      calcRoeStr.padStart(14) +
      chk2.padStart(8)
    );
  }
}

// ============================================================
// PHASE 2: Grouper — merged Koncern/Bolaget output
// ============================================================
console.log('\n\n');
console.log('#'.repeat(90));
console.log('# GROUPER: Merged Koncern / Bolaget results');
console.log('#'.repeat(90));

const merged = groupFiles(fileInputs);

// Group output rows by company for display
const byCompany = {};
for (const row of merged) {
  if (!byCompany[row.company_id]) byCompany[row.company_id] = [];
  byCompany[row.company_id].push(row);
}

for (const [companyId, rows] of Object.entries(byCompany)) {
  const first = rows[0];
  console.log('\n' + '='.repeat(90));
  console.log(`Company: ${first.company_name} | ID: ${companyId}`);
  console.log('='.repeat(90));

  const displayFields = [
    'data_source', 'employees', 'revenue', 'net_income', 'ebit',
    'total_assets', 'total_equity', 'roe', 'leverage', 'sgr',
  ];

  const colWidth = 14;

  // Header
  let header = 'Field'.padEnd(26);
  for (const r of rows) header += r.year.padStart(colWidth);
  console.log(header);
  console.log('-'.repeat(26 + rows.length * colWidth));

  for (const field of displayFields) {
    let line = field.padEnd(26);
    for (const r of rows) {
      const val = r[field];
      if (val === null || val === undefined) {
        line += '-'.padStart(colWidth);
      } else if (typeof val === 'number') {
        line += (Number.isInteger(val) ? val.toString() : val.toFixed(2)).padStart(colWidth);
      } else {
        line += String(val).padStart(colWidth);
      }
    }
    console.log(line);
  }

  // Source decision summary
  console.log('\n  Source decisions:');
  for (const r of rows) {
    console.log(`    ${r.year}: ${r.data_source}`);
  }
}
