const { parseFile } = require('./parser');

/**
 * Parse multiple Excel files and merge Koncern/Bolaget data per company.
 *
 * Decision rules (applied per company, per year):
 *  - If only Bolaget exists → use Bolaget
 *  - If only Koncern exists → use Koncern
 *  - If both exist for a given year:
 *      - Use Koncern if it has operational data (revenue > 0 and not null)
 *      - Otherwise fall back to Bolaget
 *
 * @param {{ buffer: Buffer, fileName: string }[]} files
 * @returns {{ company_id, company_name, year, data_source, ...fields }[]}
 */
function groupFiles(files) {
  // 1. Parse all files
  const parsed = files.map(f => parseFile(f.buffer, f.fileName));

  // 2. Group by company_id
  const byCompany = {};
  for (const result of parsed) {
    const id = result.metadata.company_id;
    if (!byCompany[id]) {
      byCompany[id] = { company_name: result.metadata.company_name, branch: result.metadata.branch, sources: {} };
    }
    byCompany[id].sources[result.metadata.data_source] = result;
  }

  // 3. Merge per year
  const output = [];

  for (const [company_id, group] of Object.entries(byCompany)) {
    const koncern = group.sources['Koncern'];
    const bolaget = group.sources['Bolaget'];

    // Build lookup: year → yearData row, for each source
    const koncernByYear = {};
    const bolagetByYear = {};

    if (koncern) {
      for (const yd of koncern.yearData) {
        koncernByYear[yd.year] = yd;
      }
    }
    if (bolaget) {
      for (const yd of bolaget.yearData) {
        bolagetByYear[yd.year] = yd;
      }
    }

    // Collect all years across both sources, preserving chronological order (newest first)
    const allYears = [];
    const seen = new Set();
    const orderedSources = [koncern, bolaget].filter(Boolean);
    for (const src of orderedSources) {
      for (const yd of src.yearData) {
        if (!seen.has(yd.year)) {
          seen.add(yd.year);
          allYears.push(yd.year);
        }
      }
    }

    for (const year of allYears) {
      const k = koncernByYear[year];
      const b = bolagetByYear[year];

      let chosen;
      let data_source;

      if (k && b) {
        // Both exist — prefer Koncern if it has operational data
        const koncernHasData = k.revenue != null && k.revenue > 0;
        if (koncernHasData) {
          chosen = k;
          data_source = 'Koncern';
        } else {
          chosen = b;
          data_source = 'Bolaget';
        }
      } else if (k) {
        chosen = k;
        data_source = 'Koncern';
      } else {
        chosen = b;
        data_source = 'Bolaget';
      }

      // Flatten into output row
      const row = {
        company_id,
        company_name: group.company_name,
        year,
        data_source,
      };

      // Copy all fields except 'year' (already set)
      for (const [key, val] of Object.entries(chosen)) {
        if (key !== 'year') {
          row[key] = val;
        }
      }

      output.push(row);
    }
  }

  return output;
}

module.exports = { groupFiles };
