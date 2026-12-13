/**
 * PulseSpend — Egypt Macro Cache & Endpoint (Google Apps Script)
 * Spreadsheet ID: 19UdX6lCVwkAAi6gg7SP1x8eHFlBKAOGEMbE06x1hADk
 *
 * SETUP INSTRUCTIONS:
 * 1. Open your Google Sheet -> Extensions -> Apps Script.
 * 2. Paste this file into a new script file (e.g. MacroCache.gs), or merge into Code.gs.
 * 3. Inside your existing `doGet(e)` function, add this 1-line router at the top
 *    (right after token verification, or let handleMacroGet check MACRO_SECRET_TOKEN):
 *
 *      if (e && e.parameter && e.parameter.type === 'macro') return handleMacroGet(e);
 *
 * 4. Run `seedEgyptMacroSheets()` once from the Apps Script editor to create and
 *    populate the `Macro_KPIs`, `Macro_Assets`, and `Macro_Liquidity` tabs.
 * 5. Deploy -> Manage deployments -> Edit -> New version -> Deploy.
 */

// Optional: set to your existing Apps Script SECRET_TOKEN (leave '' to skip check here
// if your main doGet(e) already validates e.parameter.token before routing).
const MACRO_SECRET_TOKEN = '';

function handleMacroGet(e) {
  if (MACRO_SECRET_TOKEN) {
    const provided = (e && e.parameter && e.parameter.token) ? String(e.parameter.token) : '';
    if (provided !== MACRO_SECRET_TOKEN) {
      return macroJsonResponse({ error: 'Unauthorized: invalid token' });
    }
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const kpis = readMacroKpisSheet_(ss.getSheetByName('Macro_KPIs'));
  const assets = readMacroTableSheet_(ss.getSheetByName('Macro_Assets'), ['year', 'usdRate', 'usdGain', 'goldPrice', 'saghaGoldPrice', 'goldUsdOz', 'goldGain', 'egxClose', 'egxPriceGain', 'grossDivYield', 'cbeRate']);
  const liquidity = readMacroTableSheet_(ss.getSheetByName('Macro_Liquidity'), ['idx', 'nir', 'nfa', 'hotMoney', 'usdEgp', 'goldEgp', 'goldUsdOz']);
  const goldGlobal = readMacroTableSheet_(ss.getSheetByName('Macro_Gold_Global'), ['idx', 'goldUsdOz', 'us10yRealYield', 'us2yYield', 'fedFundsRate', 'dxy', 'cbBuyingTonnes', 'etfFlowsTonnes', 'gold200DmaUsd']);

  return macroJsonResponse({
    kpis: kpis,
    assets: assets,
    liquidity: liquidity,
    goldGlobal: goldGlobal,
    lastUpdated: (kpis && kpis.lastUpdated) ? kpis.lastUpdated : new Date().toISOString()
  });
}

function macroJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function readMacroKpisSheet_(sheet) {
  if (!sheet) return null;
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return null;
  const out = {};
  for (let i = 1; i < values.length; i++) {
    const key = String(values[i][0] || '').trim();
    if (!key) continue;
    out[key] = values[i][1];
  }
  return out;
}

function readMacroTableSheet_(sheet, numericKeys) {
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h || '').trim());
  const numSet = {};
  numericKeys.forEach(k => { numSet[k] = true; });

  const rows = [];
  for (let r = 1; r < values.length; r++) {
    const rowArr = values[r];
    if (rowArr.every(cell => cell === '' || cell === null)) continue;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      const h = headers[c];
      if (!h) continue;
      const val = rowArr[c];
      if (numSet[h]) {
        obj[h] = Number(val);
      } else if (val instanceof Date) {
        obj[h] = Utilities.formatDate(val, sheet.getParent().getSpreadsheetTimeZone(), h === 'shortLabel' ? 'MMM yy' : 'MMM yyyy');
      } else {
        obj[h] = String(val == null ? '' : val);
      }
    }
    rows.push(obj);
  }
  return rows;
}

/**
 * Run once in the Apps Script editor to initialize and seed:
 * - Macro_KPIs
 * - Macro_Assets (2005–2026)
 * - Macro_Liquidity (Oct 2016–Nov 2026)
 */
function seedEgyptMacroSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const kpiRows = [
    ['key', 'value'],
    ['asOfLabel', 'As of Q4 2026 (Dec 2026) · 22-Year EGP Dataset · CBE, EGX 30 / CI30 & Bullion'],
    ['regimeDateBadge', 'Current Macro Regime · Dec 2026'],
    ['regimeNameBadge', 'Regime 2: High-Yield Flexible FX Stabilization'],
    ['healthScore', 78],
    ['healthStatusShort', 'RESILIENT'],
    ['healthStatusLabel', 'RESILIENT / CONSTRUCTIVE'],
    ['healthPrevLabel', 'Up from 24/100 in Jun 2023'],
    ['cbeDepositRate', '20.00%'],
    ['cbeLendBadge', '21% Lend'],
    ['bankingNfa', '+$19.8B'],
    ['cbeNir', '$57.57B'],
    ['hotMoneyPct', '61.1%'],
    ['hotMoneyBadge', 'WATCH (61%)'],
    ['netCushion', '$22.37B'],
    ['cagrLeader', '+21.7%'],
    ['gold24kEgp', 6806],
    ['goldUsdOz', 3893],
    ['officialUsdEgp', 54.37],
    ['lastUpdated', new Date().toISOString()]
  ];

  const assetRows = [
    ['year', 'usdRate', 'usdGain', 'goldPrice', 'saghaGoldPrice', 'goldUsdOz', 'goldGain', 'egxClose', 'egxPriceGain', 'grossDivYield', 'cbeRate', 'note'],
    [2005, 5.74, -5.9, 95, 95, 515, 9.0, 6324.70, 146.29, 4.1, 8.75, 'Corridor launched; CI30 / EGX 30 surged +149.1% net TR while EGP firmed'],
    [2006, 5.71, -0.5, 117, 117, 637, 22.4, 6973.41, 10.26, 4.3, 8.75, 'Global gold rally lifted 24K bullion +22.4% ahead of CI30 (+13.3%)'],
    [2007, 5.53, -3.2, 148, 148, 833, 26.7, 10549.74, 51.29, 4.0, 9.00, 'Pre-GFC equity bull surge (+54.0% net TR) outpaced gold (+26.7%)'],
    [2008, 5.51, -0.4, 155, 155, 875, 5.1, 4596.49, -56.43, 5.5, 11.50, 'GFC equity crash (-52.2% net TR); CBE deposit yield (11.50%) led all assets'],
    [2009, 5.48, -0.5, 193, 193, 1096, 24.2, 6208.77, 35.08, 4.8, 8.25, 'Post-GFC rebound lifted CI30 Index Fund (+38.6% net TR) and Gold (+24.2%)'],
    [2010, 5.80, 5.8, 264, 264, 1416, 36.8, 7142.14, 15.03, 4.5, 8.25, 'Gold surged +36.8% as USD/EGP ticked up +5.8%'],
    [2011, 6.03, 4.0, 302, 302, 1558, 14.4, 3622.35, -49.28, 5.4, 9.25, '2011 Revolution shock; Gold (+14.4%) and CBE cash preserved capital'],
    [2012, 6.36, 5.5, 331, 331, 1619, 9.7, 5462.42, 50.80, 4.6, 9.25, 'EGX relief rally propelled CI30 Index Fund (+54.2% net TR) to #1'],
    [2013, 6.95, 9.3, 267, 267, 1195, -19.5, 6782.84, 24.17, 4.4, 8.25, 'Global gold slump (-19.5%) contrasted with +27.3% CI30 net total return'],
    [2014, 7.15, 2.9, 272, 272, 1183, 1.9, 8926.58, 31.61, 4.2, 9.25, 'Subsidy reforms & optimism propelled CI30 Index Fund +34.1% net TR'],
    [2015, 7.83, 9.5, 266, 266, 1057, -2.0, 7089.06, -20.58, 4.8, 9.25, 'FX liquidity crunch; USD (+9.5%) and CBE Deposit (9.25%) led'],
    [2016, 18.13, 131.5, 668, 668, 1146, 150.7, 12344.89, 76.20, 4.1, 14.75, 'Nov 2016 EGP Float: Gold (+150.7%) and USD (+131.5%) surged; CI30 +78.6%'],
    [2017, 17.78, -1.9, 744, 744, 1302, 11.3, 15019.14, 21.66, 4.3, 18.75, 'CI30 Index Fund (+24.3% net TR) beat 18.75% CBE Deposit carry; USD dipped'],
    [2018, 17.91, 0.7, 737, 737, 1280, -0.9, 13035.77, -13.21, 4.7, 16.75, 'High-yield carry regime: CBE Deposit (16.75%) crushed all risk assets'],
    [2019, 16.05, -10.4, 782, 782, 1515, 6.2, 13961.56, 7.10, 4.9, 12.25, 'EGP firmed 10.4%; CBE Deposit (12.25%) edged out CI30 (+10.3% net TR)'],
    [2020, 15.73, -2.0, 959, 959, 1896, 22.6, 10845.26, -22.32, 5.2, 8.25, 'COVID-19 safe-haven demand pushed 24K Gold up +22.6%'],
    [2021, 15.71, -0.1, 923, 923, 1828, -3.7, 11949.18, 10.18, 5.0, 8.25, 'CI30 Index Fund (+13.4% net TR) outpaced 8.25% CBE floor with flat USD/EGP'],
    [2022, 24.75, 57.5, 1451, 1900, 1824, 57.2, 14598.53, 22.17, 5.1, 16.25, '2022 EGP devaluations drove USD (+57.5%) & Gold (+57.2%) neck-and-neck'],
    [2023, 30.90, 24.8, 2053, 3600, 2063, 41.5, 24894.26, 70.53, 4.4, 19.25, 'Inflation hedge boom propelled CI30 Index Fund (+73.2% net TR) ahead of Gold'],
    [2024, 50.85, 64.6, 4258, 4258, 2605, 107.4, 29740.58, 19.47, 4.6, 27.25, 'March 2024 float & global bullion surge propelled Gold +107.4%'],
    [2025, 47.60, -6.4, 6677, 6677, 4363, 56.8, 42026.50, 41.31, 4.5, 20.00, 'Global gold rally (+56.8% in EGP) & CI30 Index Fund (+44.1% net TR) led'],
    [2026, 54.37, 14.2, 6506, 6506, 3893, -2.6, 50725.00, 20.70, 4.4, 20.00, 'Dec 2026: CI30 Index Fund (+23.4% net TR) beat 20.0% CBE yield & consolidating gold']
  ];

  const liquidityRows = [
    ['idx', 'date', 'shortLabel', 'era', 'nir', 'nfa', 'hotMoney', 'usdEgp', 'goldEgp', 'goldUsdOz', 'context'],
    [0, 'Oct 2016', 'Oct 16', 'float1', 19.0, -11.8, 0.3, 8.88, 676, 1275, 'Pre-float FX controls (8.88 EGP/USD); banking NFAs deep in deficit (-$11.8B)'],
    [1, 'Dec 2016', 'Dec 16', 'float1', 24.3, -6.2, 1.1, 18.13, 668, 1146, 'Nov 3, 2016 EGP float (+104.2% USD/EGP) + 300 bps hike narrows NFA deficit'],
    [2, 'Jun 2017', 'Jun 17', 'float1', 31.3, 3.1, 10.4, 18.09, 724, 1245, 'Banking NFAs turn positive (+$3.1B) as CBE hikes deposit rate to 18.75%'],
    [3, 'Mar 2018', 'Mar 18', 'float1', 42.6, 17.5, 23.1, 17.65, 752, 1325, 'First-cycle peak ($23.1B Hot Money; +$17.5B NFAs) prior to EM selloff'],
    [4, 'Dec 2018', 'Dec 18', 'float1', 42.6, 9.8, 12.1, 17.91, 737, 1280, 'EM contagion triggers -47.6% carry outflow; commercial bank NFAs absorb shock'],
    [5, 'Dec 2019', 'Dec 19', 'float1', 45.4, 21.4, 22.5, 16.05, 782, 1515, 'Disinflation & EGP appreciation (-10.4% USD/EGP) lift banking NFAs to +$21.4B'],
    [6, 'Feb 2020', 'Feb 20', 'crunch', 45.5, 22.8, 27.8, 15.60, 795, 1586, 'Pre-COVID peak in reserves ($45.5B), banking NFAs (+$22.8B) & carry ($27.8B)'],
    [7, 'May 2020', 'May 20', 'crunch', 36.0, 3.2, 10.4, 15.84, 881, 1730, 'COVID-19 panic sparks -$17.4B Hot Money exit; banking NFAs plunge -$19.6B'],
    [8, 'Dec 2020', 'Dec 20', 'crunch', 40.1, 15.6, 25.4, 15.73, 959, 1896, 'IMF SBA program & high real yields fuel V-shaped rebound in NFAs (+$15.6B)'],
    [9, 'Sep 2021', 'Sep 21', 'crunch', 40.8, 10.8, 34.1, 15.70, 887, 1757, 'Peak vulnerability: Hot money hits 83.6% of NIR while NFAs begin rolling over'],
    [10, 'Dec 2021', 'Dec 21', 'crunch', 40.9, 3.4, 28.9, 15.71, 923, 1828, 'Early Fed pivot drains -$5.2B carry; commercial banks subsidize exits at 15.71'],
    [11, 'Mar 2022', 'Mar 22', 'crunch', 37.1, -12.1, 13.5, 18.25, 1149, 1937, 'Ukraine war flight flips banking NFAs negative (-$12.1B) & forces Mar devaluation'],
    [12, 'Aug 2022', 'Aug 22', 'crunch', 33.1, -19.8, 7.6, 19.22, 1232, 1711, 'NIR troughs at $33.1B while banking NFA deficit deepens toward -$20B'],
    [13, 'Jun 2023', 'Jun 23', 'crunch', 34.8, -27.2, 9.8, 30.90, 2480, 1919, 'All-time worst banking NFA deficit (-$27.2B) & parallel FX freeze at 30.90'],
    [14, 'Dec 2023', 'Dec 23', 'crunch', 35.2, -27.0, 11.2, 30.90, 3600, 2063, 'Pre-Ras Al-Hikma & pre-float baseline with -$27.0B banking NFA deficit'],
    [15, 'Mar 2024', 'Mar 24', 'post24', 40.4, -4.2, 25.6, 47.30, 3429, 2230, 'Mar 6 EGP float (+53.1%), 600 bps hike & Ras Al-Hikma slash NFA deficit by $22.8B'],
    [16, 'Jun 2024', 'Jun 24', 'post24', 46.4, 13.0, 27.7, 48.03, 3600, 2326, 'Banking NFAs swing firmly positive (+$13.0B) for first time since Jan 2022'],
    [17, 'Dec 2024', 'Dec 24', 'post24', 47.1, 10.6, 30.5, 50.85, 4258, 2605, 'FX unification & positive banking NFA surplus (+$10.6B) anchor carry confidence'],
    [18, 'Dec 2025', 'Dec 25', 'post24', 51.5, 14.5, 35.8, 47.60, 6677, 4363, 'Remittances +29.6% lift NFAs to +$14.5B & firm EGP to 47.60 as NIR tops $51B'],
    [19, 'Feb 2026', 'Feb 26', 'post24', 52.8, 15.2, 39.1, 48.50, 6393, 4100, 'All-time record $39.1B carry stock & +$15.2B NFA buffer ahead of regional shock'],
    [20, 'Apr 2026', 'Apr 26', 'post24', 52.6, 9.4, 22.2, 53.20, 6880, 3980, 'Regional conflict triggers -$16.9B carry exit; flexible FX & NFA surplus absorb shock!'],
    [21, 'Jun 2026', 'Jun 26', 'post24', 53.1, 24.8, 36.4, 50.40, 6352, 3920, 'Post-de-escalation inflows rebuild NFAs to +$24.8B & pull USD/EGP back to 50.40'],
    [22, 'Nov 2026', 'Nov 26', 'post24', 57.57, 19.8, 35.2, 49.20, 6158, 3893, 'Record $57.57B NIR & +$19.8B banking NFA surplus (after Aug 2026 $31.2B 6-yr peak)']
  ];

  const goldGlobalRows = [
    ['idx', 'date', 'goldUsdOz', 'us10yRealYield', 'us2yYield', 'fedFundsRate', 'dxy', 'cbBuyingTonnes', 'etfFlowsTonnes', 'gold200DmaUsd'],
    [0, 'Oct 2016', 1275, 0.05, 0.85, 0.40, 98.4, 390, 540, 1265],
    [1, 'Dec 2016', 1146, 0.50, 1.20, 0.54, 102.2, 390, 532, 1272],
    [2, 'Jun 2017', 1245, 0.48, 1.38, 1.04, 95.6, 375, 206, 1235],
    [3, 'Mar 2018', 1325, 0.68, 2.27, 1.51, 90.0, 420, 110, 1295],
    [4, 'Dec 2018', 1280, 0.98, 2.48, 2.27, 96.2, 656, 70, 1255],
    [5, 'Dec 2019', 1515, 0.15, 1.58, 1.55, 96.4, 605, 400, 1415],
    [6, 'Feb 2020', 1586, -0.25, 0.86, 1.58, 98.1, 560, 460, 1465],
    [7, 'May 2020', 1730, -0.45, 0.16, 0.05, 98.3, 440, 623, 1555],
    [8, 'Dec 2020', 1896, -1.06, 0.13, 0.09, 89.9, 255, 877, 1810],
    [9, 'Sep 2021', 1757, -0.87, 0.28, 0.08, 94.2, 415, -156, 1805],
    [10, 'Dec 2021', 1828, -1.04, 0.73, 0.08, 95.7, 450, -173, 1798],
    [11, 'Mar 2022', 1937, -0.52, 2.28, 0.20, 98.3, 520, 269, 1820],
    [12, 'Aug 2022', 1711, 0.65, 3.45, 2.33, 108.7, 790, -51, 1835],
    [13, 'Jun 2023', 1919, 1.61, 4.87, 5.08, 102.9, 1082, -130, 1855],
    [14, 'Dec 2023', 2063, 1.72, 4.23, 5.33, 101.3, 1037, -244, 1960],
    [15, 'Mar 2024', 2230, 1.88, 4.59, 5.33, 104.5, 1040, -210, 2005],
    [16, 'Jun 2024', 2326, 2.08, 4.71, 5.33, 105.9, 1045, -120, 2110],
    [17, 'Dec 2024', 2605, 2.24, 4.25, 4.48, 108.5, 1045, -7, 2450],
    [18, 'Dec 2025', 4363, 1.92, 3.85, 4.25, 99.4, 960, 285, 3620],
    [19, 'Feb 2026', 4100, 1.85, 3.72, 4.00, 100.2, 930, 220, 3780],
    [20, 'Apr 2026', 3980, 1.90, 3.78, 4.00, 101.8, 910, 185, 3840],
    [21, 'Jun 2026', 3920, 1.82, 3.68, 3.75, 101.0, 900, 160, 3880],
    [22, 'Nov 2026', 3893, 1.75, 3.55, 3.75, 100.8, 890, 145, 3860]
  ];

  writeSeedTab_(ss, 'Macro_KPIs', kpiRows);
  writeSeedTab_(ss, 'Macro_Assets', assetRows);
  writeSeedTab_(ss, 'Macro_Liquidity', liquidityRows);
  writeSeedTab_(ss, 'Macro_Gold_Global', goldGlobalRows);
}

function writeSeedTab_(ss, name, rows) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  } else {
    sheet.clear();
  }
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.setFrozenRows(1);
  sheet.setRowHeights(1, rows.length, 22);
  sheet.setRowHeight(1, 28);
  sheet.getRange(1, 1, 1, rows[0].length)
    .setFontWeight('bold')
    .setBackground('#059669')
    .setFontColor('#FFFFFF');
  sheet.autoResizeColumns(1, rows[0].length);
}
