const XLSX = require('xlsx');

/**
 * Parse a Swedish financial Excel file from Business Retriever.
 * @param {Buffer} fileBuffer - The Excel file as a buffer
 * @param {string} fileName - Original file name (for reference)
 * @returns {{ metadata: object, yearData: object[] }}
 */
function parseFile(fileBuffer, fileName) {
  const wb = XLSX.read(fileBuffer, { type: 'buffer' });
  const ws = wb.Sheets['Bokslutsdata'];
  if (!ws) throw new Error(`Sheet "Bokslutsdata" not found in ${fileName}`);

  const range = XLSX.utils.decode_range(ws['!ref']);

  // Helper: get cell value at (row, col), 0-indexed
  function cell(r, c) {
    const addr = XLSX.utils.encode_cell({ r, c });
    const cl = ws[addr];
    return cl ? cl.v : null;
  }

  // --- Extract metadata from fixed header rows ---
  // Find row 6 (company name), row 7 (org nr), row 8 (branch) by scanning early rows
  let companyRaw = '';
  let orgRaw = '';
  let branchRaw = '';

  for (let r = 0; r <= 10; r++) {
    const val = cell(r, 0);
    if (typeof val !== 'string') continue;
    const trimmed = val.trim();
    if (trimmed.includes('(Bolagsdata)') || trimmed.includes('(Koncerndata)')) {
      companyRaw = trimmed;
    } else if (trimmed.startsWith('Org. nr.') || trimmed.startsWith('Org.nr.')) {
      orgRaw = trimmed;
    } else if (trimmed.startsWith('Bransch:')) {
      branchRaw = trimmed;
    }
  }

  // Parse company_name: strip parenthetical
  const company_name = companyRaw.replace(/\s*\(.*?\)\s*$/, '').trim();
  const data_source = companyRaw.includes('(Koncerndata)') ? 'Koncern' : 'Bolaget';

  // Parse org number: "Org. nr. 559094-8005" → "5590948005"
  const orgMatch = orgRaw.match(/(\d{6})-?(\d{4})/);
  const company_id = orgMatch ? orgMatch[1] + orgMatch[2] : '';

  const branch = branchRaw.replace(/^Bransch:\s*/, '').trim();

  // --- Find header row (the one with "Nyckeltal" in col A) ---
  let headerRow = -1;
  const years = [];

  for (let r = 0; r <= 20; r++) {
    const val = cell(r, 0);
    if (typeof val === 'string' && val.trim() === 'Nyckeltal') {
      headerRow = r;
      // Extract year labels from remaining columns
      for (let c = 1; c <= range.e.c; c++) {
        const yr = cell(r, c);
        if (yr && typeof yr === 'string' && /^\d{4}-\d{2}$/.test(yr.trim())) {
          years.push({ col: c, label: yr.trim() });
        }
      }
      break;
    }
  }

  if (headerRow === -1) throw new Error(`Header row "Nyckeltal" not found in ${fileName}`);

  // --- Helper to check if a row is a section header ---
  // Section headers have year strings (like "2024-12") in col B
  function isSectionHeader(r) {
    const colB = cell(r, 1);
    return typeof colB === 'string' && /^\d{4}-\d{2}$/.test(colB.trim());
  }

  // --- Parse numeric value ---
  function parseValue(raw) {
    if (raw === null || raw === undefined) return null;
    if (typeof raw === 'number') return raw;
    if (typeof raw === 'string') {
      const trimmed = raw.trim();
      if (trimmed === '-' || trimmed === '') return null;
      // Try parsing as number (handles negative, decimals, etc.)
      const num = Number(trimmed.replace(/\s/g, ''));
      return isNaN(num) ? null : num;
    }
    return null;
  }

  // --- Labels to extract, mapped by section context ---
  // Key ratios: found in the "Nyckeltal" section (before any section header)
  const keyRatioLabels = {
    'Antal anställda': 'employees',
    'Förändring av omsättning (%)': 'revenue_growth',
    'Avkastning på eget kapital (%)': 'roe',
    'Rörelsemarginal (%)': 'operating_margin',
    'Vinstmarginal (%)': 'net_profit_margin',
    'Soliditet (%)': 'soliditet',
    'Kapitalets omsättningshastighet (%)': 'asset_turnover',
    'Skuldsättningsgrad (%)': 'debt_ratio',
    'Du Pont-modellen (%)': 'dupont_check',
    'Kassalikviditet (%)': 'kassalikviditet',
    'Räntetäckningsgrad (%)': 'rantetackningsgrad',
    'Bruttovinstmarginal (%)': 'gross_margin',
    'Avkastning på totalt kapital (%)': 'return_on_assets',
    'Omsättning per anställd': 'revenue_per_employee',
    'Rörelsekapital': 'working_capital',
    'Rörelseresultat före avskrivningar, EBITDA': 'ebitda',
  };

  // Income statement: found after "Årets resultat" section header
  const incomeLabels = {
    'Omsättning': 'revenue',
    'Personalkostnader': 'personnel_costs',
    'Rörelseresultat (EBIT)': 'ebit',
    'Nettoomsättning': 'net_revenue',
    // "Årets resultat" handled specially (duplicate label)
  };

  // Balance sheet: found after "Balansräkning" section header
  const balanceLabels = {
    'Totala tillgångar': 'total_assets',
    'S:a eget kapital': 'total_equity',
    'Kassa och bank': 'cash',
    'S:a kortfristiga skulder': 'short_term_debt',
    'S:a långfristiga skulder': 'long_term_debt',
    'Skulder till kreditinstitut, korta': 'bank_debt_short',
    'Skulder till kreditinstitut, långa': 'bank_debt_long',
  };

  // Other info: found after "Övrig information" section header
  const otherLabels = {
    'Utdelning': 'dividends',
  };

  // --- Initialize year data ---
  const yearMap = {};
  for (const y of years) {
    yearMap[y.col] = { year: y.label };
  }

  // --- Scan all data rows ---
  let currentSection = 'nyckeltal'; // starts in the key ratios section

  for (let r = headerRow + 1; r <= range.e.r; r++) {
    const labelRaw = cell(r, 0);
    if (labelRaw === null || labelRaw === undefined) continue;
    const label = String(labelRaw).trim();
    if (label === '') continue;

    // Check for section headers
    if (isSectionHeader(r)) {
      if (label === 'Årets resultat') {
        currentSection = 'income';
      } else if (label === 'Balansräkning') {
        currentSection = 'balance';
      } else if (label === 'Övrig information') {
        currentSection = 'other';
      }
      continue; // skip the header row itself
    }

    // Determine which label map to use based on current section
    let varName = null;

    if (currentSection === 'nyckeltal') {
      varName = keyRatioLabels[label];
    } else if (currentSection === 'income') {
      varName = incomeLabels[label];
      // Special handling: "Årets resultat" as data row (not section header)
      if (label === 'Årets resultat') {
        varName = 'net_income';
      }
    } else if (currentSection === 'balance') {
      varName = balanceLabels[label];
    } else if (currentSection === 'other') {
      varName = otherLabels[label];
    }

    if (!varName) continue;

    // Extract values for each year column
    for (const y of years) {
      const raw = cell(r, y.col);
      const val = parseValue(raw);
      yearMap[y.col][varName] = val;
    }
  }

  // --- Calculate derived fields ---
  const yearData = years.map(y => {
    const d = yearMap[y.col];

    // Leverage (equity multiplier) = total_assets / total_equity
    if (d.total_equity != null && d.total_equity > 0 && d.total_assets != null) {
      d.leverage = d.total_assets / d.total_equity;
    } else {
      d.leverage = null;
    }

    // Retention ratio = 1 - (dividends / net_income)
    if (d.dividends != null && d.net_income != null && typeof d.dividends === 'number' && typeof d.net_income === 'number' && d.net_income !== 0) {
      d.retention_ratio = 1 - (d.dividends / d.net_income);
    } else {
      d.retention_ratio = null;
    }

    // SGR = roe * retention_ratio / 100
    if (d.roe != null && d.retention_ratio != null) {
      d.sgr = d.roe * d.retention_ratio / 100;
    } else {
      d.sgr = null;
    }

    return d;
  });

  return {
    metadata: {
      company_name,
      company_id,
      data_source,
      branch,
      fileName,
    },
    yearData,
  };
}

module.exports = { parseFile };
