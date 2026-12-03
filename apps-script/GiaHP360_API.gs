/**
 * ============================================================================
 * HOÀNG PHÁT 360 — API ĐỒNG BỘ BẢNG GIÁ 360 <-> gia.hoangphat360.vn
 * ============================================================================
 * 1. Đọc trực tiếp tab "iPhone V2" (giá + màu chữ Đen/Đỏ nhân viên tô tay + ô tích Tồn ngoài)
 *    và xuất JSON cho web gia.hoangphat360.vn qua doGet().
 * 2. Đồng bộ giá tự động từ web Haravan (hoangphat360.vn) về tab "_Sync_Web"
 *    mà không ghi đè màu tô tay hay ô tích Tồn ngoài.
 *
 * Cách triển khai API cho gia.hoangphat360.vn:
 * 1. Mở Google Sheet "BẢNG GIÁ 360" -> Tiện ích mở rộng -> Apps Script.
 * 2. Dán toàn bộ code này vào và Lưu.
 * 3. Bấm "Triển khai" (Deploy) -> "Tạo bản triển khai mới" (New deployment):
 *    - Loại: Ứng dụng web (Web app)
 *    - Thực thi với tư cách: Tôi (Me)
 *    - Ai có quyền truy cập: Bất kỳ ai (Anyone)
 * 4. Copy URL Web App (https://script.google.com/macros/s/.../exec)
 *    dán vào LIVE_CONFIG.API_URL trong file index.html của gia.hoangphat360.vn.
 */

const HP360_CONFIG = {
  DOMAIN: 'https://hoangphat360.vn',
  SOURCE_SHEET: 'iPhone V2',
  SYNC_SHEET: '_Sync_Web',
  COLLECTIONS: [
    { handle: 'dien-thoai', group: 'iPhone' },
  ],
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🔄 Đồng bộ HP360')
    .addItem('Đồng bộ giá từ Haravan ngay', 'syncPricesFromHaravan')
    .addSeparator()
    .addItem('Cài lịch tự động (mỗi 30 phút)', 'setupAutoSyncTrigger')
    .addItem('Tắt lịch tự động', 'clearAutoSyncTriggers')
    .addToUi();
}

/**
 * Web App Endpoint: Trả JSON toàn bộ bảng giá iPhone V2 kèm màu chữ Đen/Đỏ & ô tích Tồn ngoài
 */
function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(HP360_CONFIG.SOURCE_SHEET);
  if (!sheet) {
    return jsonResponse_({ error: 'Không tìm thấy tab ' + HP360_CONFIG.SOURCE_SHEET });
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 4) {
    return jsonResponse_({ models: [], updatedAt: formatNow_() });
  }

  const range = sheet.getRange(1, 1, lastRow, lastCol);
  const values = range.getValues();
  const fontColors = range.getFontColors();

  const models = parseIphoneV2Sheet_(values, fontColors);
  return jsonResponse_({
    source: HP360_CONFIG.SOURCE_SHEET,
    updatedAt: formatNow_(),
    models: models,
  });
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatNow_() {
  return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'HH:mm dd/MM/yyyy');
}

/**
 * Nhận diện màu chữ Đỏ (hết hàng) vs Đen (sẵn hàng) từ mã hex của Google Sheets
 */
function isRedFont_(hex) {
  if (!hex || typeof hex !== 'string') return false;
  const clean = hex.replace('#', '').trim();
  if (clean.length !== 6) return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return r >= 150 && (r - g) >= 45 && (r - b) >= 45;
}

/**
 * Chuẩn hoá giá về đơn vị nghìn đồng (VD: 39990000 -> 39990)
 */
function toThousands_(val) {
  const n = Number(val);
  if (!isFinite(n) || n <= 0) return null;
  if (n >= 1000000) return Math.round(n / 1000);
  if (n < 200) return Math.round(n * 1000);
  return Math.round(n);
}

/**
 * Đọc cấu trúc các khối đời máy trên tab iPhone V2
 */
function parseIphoneV2Sheet_(values, fontColors) {
  const models = [];
  let currentModel = null;
  let currentMarket = null;
  let colorCols = []; // [{ key, name, newCol, newCallCol, actCol, actCallCol }]
  let retailCol = -1;

  for (let r = 2; r < values.length; r++) {
    const row = values[r];
    const colA = String(row[0] || '').trim();
    if (!colA) continue;

    // 1. Dòng tiêu đề đời máy (VD: "iPhone 18 Pro Max", "iPhone 17 Pro"...)
    if (/^iPhone\s+/i.test(colA)) {
      colorCols = [];
      retailCol = -1;
      for (let c = 1; c < row.length; c++) {
        const label = String(row[c] || '').trim();
        if (!label) continue;
        if (/giá\s*hãng/i.test(label)) {
          retailCol = c;
          break;
        }
        // Mỗi màu chiếm 4 cột: [New] [Gọi] [Active] [Gọi]
        const key = 'c' + colorCols.length;
        colorCols.push({
          key: key,
          name: label,
          newCol: c,
          newCallCol: c + 1,
          actCol: c + 2,
          actCallCol: c + 3,
        });
        c += 3;
      }
      currentModel = {
        id: colA.toLowerCase().replace(/[^a-z0-9]+/g, '-'),
        name: colA,
        shortName: colA.replace(/^iPhone\s+/i, ''),
        specs: ['Hoàng Phát 360', 'BH 1 đổi 1', 'Thu cũ lên đời'],
        url: HP360_CONFIG.DOMAIN + '/collections/dien-thoai',
        colors: colorCols.map(x => ({ key: x.key, name: x.name })),
        markets: [],
      };
      models.push(currentModel);
      currentMarket = null;
      continue;
    }

    if (!currentModel) continue;

    // 2. Dòng dung lượng (64GB, 128GB, 256GB, 512GB, 1TB, 2TB)
    if (/^(64GB|128GB|256GB|512GB|1TB|2TB)$/i.test(colA)) {
      if (!currentMarket) {
        currentMarket = { id: 'default', label: 'Chính hãng', editions: ['New', 'Active'], rows: [] };
        currentModel.markets.push(currentMarket);
      }
      const cells = {};
      for (const col of colorCols) {
        const pNew = toThousands_(row[col.newCol]);
        const pAct = toThousands_(row[col.actCol]);
        const newEntry = pNew ? [pNew, !isRedFont_(fontColors[r][col.newCol]), row[col.newCallCol] === true] : null;
        const actEntry = pAct ? [pAct, !isRedFont_(fontColors[r][col.actCol]), row[col.actCallCol] === true] : null;
        cells[col.key] = [newEntry, actEntry];
      }
      const retail = retailCol >= 0 ? toThousands_(row[retailCol]) : null;
      currentMarket.rows.push({ cap: colA.toUpperCase(), retail: retail, cells: cells });
      continue;
    }

    // 3. Dòng tiêu đề phân loại thị trường (VN, Mỹ LL, ZA, Like New...)
    const ed0 = colorCols.length ? String(row[colorCols[0].newCol] || 'New').trim() || 'New' : 'New';
    const ed1 = colorCols.length ? String(row[colorCols[0].actCol] || 'Active').trim() || 'Active' : 'Active';
    currentMarket = {
      id: colA.toLowerCase().replace(/[^a-z0-9]+/g, '-'),
      label: (/^ZA/i.test(colA) && /18\s*Pro/i.test(currentModel.name)) ? 'ZA · 1 eSIM + 1 SIM VL' : colA,
      editions: [ed0, ed1],
      rows: [],
    };
    currentModel.markets.push(currentMarket);
  }

  return models.filter(m => m.markets.some(mk => mk.rows.length > 0));
}

/**
 * Đồng bộ giá từ Haravan (hoangphat360.vn) -> tab _Sync_Web
 */
function syncPricesFromHaravan() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(HP360_CONFIG.SYNC_SHEET);
  if (!sheet) throw new Error('Không tìm thấy tab ' + HP360_CONFIG.SYNC_SHEET);

  const apiToken = PropertiesService.getScriptProperties().getProperty('HARAVAN_API_TOKEN');
  const products = apiToken ? fetchFromAdminApi_(apiToken) : fetchFromStorefrontJson_();
  if (!products.length) return;

  const now = new Date();
  const rowsAtoK = [];
  const seen = new Set();

  for (const item of products) {
    const p = item.product;
    const url = HP360_CONFIG.DOMAIN + '/products/' + (p.handle || '');
    for (const v of (p.variants || [])) {
      const vid = String(v.id);
      if (seen.has(vid)) continue;
      seen.add(vid);
      const fullText = [p.title, v.title, v.option1, v.option2, v.option3].filter(Boolean).join(' ');
      const capM = fullText.match(/\b(64GB|128GB|256GB|512GB|1TB|2TB)\b/i);
      const storage = capM ? capM[1].toUpperCase() : '';
      const opts = [v.option1, v.option2, v.option3].filter(Boolean);
      let version = opts.find(o => /active|new|seal|chưa active|99%|like new/i.test(o)) || 'New';
      let color = opts.find(o => o !== 'Default Title' && o.toUpperCase() !== storage && o !== version) || '';
      const modelM = String(p.title || '').match(/iPhone\s+(1[1-9]|SE\s*\d*|XS\s*Max|XS|Air|Duo)(\s+(Pro\s*Max|Pro|Plus|Mini|e))?/i);
      const model = modelM ? modelM[0].replace(/\s+/g, ' ').trim() : String(p.title || '').split('-')[0].trim();
      rowsAtoK.push([
        vid, item.group || 'iPhone', model, p.title || '', storage, color, version,
        Number(v.price) || 0, Number(v.compare_at_price) || '', url, now
      ]);
    }
  }

  if (rowsAtoK.length > 0) {
    sheet.getRange(2, 1, rowsAtoK.length, 11).setValues(rowsAtoK);
    sheet.getRange(2, 8, rowsAtoK.length, 2).setNumberFormat('#,##0" ₫"');
    sheet.getRange(2, 11, rowsAtoK.length, 1).setNumberFormat('dd/MM/yyyy HH:mm');
  }
}

function fetchFromStorefrontJson_() {
  const out = [];
  for (const col of HP360_CONFIG.COLLECTIONS) {
    for (let page = 1; page <= 20; page++) {
      const res = UrlFetchApp.fetch(`${HP360_CONFIG.DOMAIN}/collections/${col.handle}/products.json?limit=250&page=${page}`, { muteHttpExceptions: true });
      if (res.getResponseCode() !== 200) break;
      let data;
      try { data = JSON.parse(res.getContentText()); } catch (e) { break; }
      const batch = data.products || [];
      if (!batch.length) break;
      batch.forEach(p => out.push({ product: p, group: col.group }));
      if (batch.length < 250) break;
    }
  }
  return out;
}

function fetchFromAdminApi_(token) {
  const out = [];
  for (let page = 1; page <= 30; page++) {
    const res = UrlFetchApp.fetch(`https://apis.haravan.com/com/products.json?limit=50&page=${page}`, {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true,
    });
    if (res.getResponseCode() !== 200) break;
    const data = JSON.parse(res.getContentText());
    const batch = data.products || [];
    if (!batch.length) break;
    batch.forEach(p => out.push({ product: p, group: 'iPhone' }));
    if (batch.length < 50) break;
  }
  return out;
}

function setupAutoSyncTrigger() {
  clearAutoSyncTriggers_(true);
  ScriptApp.newTrigger('syncPricesFromHaravan').timeBased().everyMinutes(30).create();
  SpreadsheetApp.getUi().alert('Đã bật tự động đồng bộ giá Haravan mỗi 30 phút.');
}

function clearAutoSyncTriggers() { clearAutoSyncTriggers_(false); }
function clearAutoSyncTriggers_(silent) {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'syncPricesFromHaravan') ScriptApp.deleteTrigger(t);
  });
  if (!silent) SpreadsheetApp.getUi().alert('Đã tắt lịch tự động đồng bộ.');
}
