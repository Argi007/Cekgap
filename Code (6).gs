/**
 * SPX SOUTH JABO - GAP MONITORING DASHBOARD
 * Data source: Google Spreadsheet supplied by user.
 *
 * Sheet layout detected from "Cek Gap South Jabo.xlsx":
 * Row 1-2: date metadata
 * Row 3: category grouping
 * Row 4: column headers
 * Row 5 onward: hub data
 *
 * IMPORTANT: Do not change the source sheet layout without updating CONFIG.
 */
const CONFIG = {
  SPREADSHEET_ID: '1nNPPZkeCEOyUYr5cOm4cr6wNHwO29h2doAt6G0H6L3g',
  SHEET_NAME: 'Sheet1',
  HEADER_ROW: 4,
  DATA_START_ROW: 5,
  APP_TITLE: 'SPX South Jabo | Gap Monitoring',
  TIMEZONE: 'Asia/Jakarta'
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(CONFIG.APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDashboardData() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const sh = ss.getSheetByName(CONFIG.SHEET_NAME);
    if (!sh) throw new Error('Sheet "' + CONFIG.SHEET_NAME + '" tidak ditemukan.');

    const lastRow = sh.getLastRow();
    if (lastRow < CONFIG.DATA_START_ROW) {
      return { success:true, rows:[], metrics:emptyMetrics(), filters:{provinces:[],cities:[],pics:[]}, period:getPeriod(sh) };
    }

    // A:L, sesuai struktur file yang diberikan
    const values = sh.getRange(CONFIG.DATA_START_ROW, 1, lastRow - CONFIG.DATA_START_ROW + 1, 12).getDisplayValues();
    const rows = values
      .filter(r => String(r[0] || '').trim() !== '')
      .map((r, i) => {
        const categories = {
          riderDedicated: Math.abs(num(r[4])),
          riderMitra: Math.abs(num(r[5])),
          driverDedicated: Math.abs(num(r[6])),
          driverMitra: Math.abs(num(r[7])),
          riderPlus: Math.abs(num(r[8]))
        };
        const calculatedGap = Object.values(categories).reduce((a,b)=>a+b,0);
        const reportedGap = Math.abs(num(r[9]));
        return {
          id: i + 1,
          hub: str(r[0]),
          region: str(r[1]),
          province: str(r[2]),
          city: str(r[3]),
          riderDedicated: categories.riderDedicated,
          riderMitra: categories.riderMitra,
          driverDedicated: categories.driverDedicated,
          driverMitra: categories.driverMitra,
          riderPlus: categories.riderPlus,
          gap: reportedGap || calculatedGap,
          pic: str(r[10]) || 'Belum ditentukan',
          simRelaxation: str(r[11]) || '-'
        };
      });

    const totalGap = sum(rows, 'gap');
    const hubsWithGap = rows.filter(r => r.gap > 0).length;
    const categoryTotals = {
      riderDedicated: sum(rows,'riderDedicated'),
      riderMitra: sum(rows,'riderMitra'),
      driverDedicated: sum(rows,'driverDedicated'),
      driverMitra: sum(rows,'driverMitra'),
      riderPlus: sum(rows,'riderPlus')
    };
    const cityMap = {};
    rows.forEach(r => {
      const key = r.city || 'Tidak diketahui';
      cityMap[key] = (cityMap[key] || 0) + r.gap;
    });
    const topCities = Object.keys(cityMap).map(city => ({ city, gap:cityMap[city] }))
      .sort((a,b)=>b.gap-a.gap).slice(0,10);

    return {
      success: true,
      title: CONFIG.APP_TITLE,
      updatedAt: new Date().toISOString(),
      period: getPeriod(sh),
      metrics: {
        totalHubs: rows.length,
        hubsWithGap: hubsWithGap,
        hubsNoGap: rows.length - hubsWithGap,
        totalGap: totalGap,
        categoryTotals: categoryTotals,
        relaxationYes: rows.filter(r => /^yes$/i.test(r.simRelaxation)).length,
        relaxationNo: rows.filter(r => /^no$/i.test(r.simRelaxation)).length
      },
      rows: rows,
      topCities: topCities,
      filters: {
        provinces: unique(rows.map(r=>r.province)),
        cities: unique(rows.map(r=>r.city)),
        pics: unique(rows.map(r=>r.pic))
      }
    };
  } catch (e) {
    return { success:false, error:e.message || String(e) };
  }
}

function getPeriod(sh) {
  const start = sh.getRange('B1').getValue();
  const end = sh.getRange('B2').getValue();
  const compareStart = sh.getRange('D1').getValue();
  const compareEnd = sh.getRange('D2').getValue();
  return {
    start: dateLabel(start),
    end: dateLabel(end),
    compareStart: dateLabel(compareStart),
    compareEnd: dateLabel(compareEnd)
  };
}
function dateLabel(v) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, CONFIG.TIMEZONE, 'dd MMM yyyy');
  return str(v);
}
function num(v) {
  if (typeof v === 'number') return v;
  let s = String(v == null ? '' : v).trim().replace(/[^\d,.-]/g,'');
  if (!s) return 0;
  if (s.includes('.') && s.includes(',')) s = s.replace(/\./g,'').replace(',','.');
  else if (s.includes(',') && !s.includes('.')) s = s.replace(',','.');
  const n = Number(s);
  return Number.isFinite(n) ? n : 0;
}
function str(v) { return String(v == null ? '' : v).trim(); }
function sum(rows,key) { return rows.reduce((a,r)=>a+(Number(r[key])||0),0); }
function unique(a) { return [...new Set(a.filter(x=>x && x !== '-'))].sort(); }
function emptyMetrics() {
  return {totalHubs:0,hubsWithGap:0,hubsNoGap:0,totalGap:0,categoryTotals:{riderDedicated:0,riderMitra:0,driverDedicated:0,driverMitra:0,riderPlus:0},relaxationYes:0,relaxationNo:0};
}
