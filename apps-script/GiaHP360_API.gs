/**
 * ============================================================================
 * HOÀNG PHÁT 360 — API ĐỒNG BỘ TRỰC TIẾP TAB "iPhone" + "iPad" <-> gia.hoangphat360.vn (v4)
 * ============================================================================
 * 1. Đọc trực tiếp từ tab gốc "iPhone" VÀ tab gốc "iPad" (giá + màu chữ Đen/Đỏ
 *    hoặc nền Đỏ nhân viên tô hằng ngày + ô tích Gọi hàng nếu có).
 * 2. Giữ nguyên thứ tự màu sắc từ trái qua phải như trên Google Sheet.
 * 3. Đồng bộ giá tự động từ web Haravan (hoangphat360.vn) về tab "_Sync_Web".
 */

const HP360_CONFIG = {
  DOMAIN: 'https://hoangphat360.vn',
  IPHONE_SHEET: 'iPhone',
  IPAD_SHEET: 'iPad',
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
 * Web App Endpoint: Trả JSON bảng giá live từ cả tab gốc "iPhone" và tab gốc "iPad"
 */
function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const allModels = [];

  const iphoneSheet = ss.getSheetByName(HP360_CONFIG.IPHONE_SHEET);
  if (iphoneSheet && iphoneSheet.getLastRow() >= 3) {
    const r1 = iphoneSheet.getRange(1, 1, iphoneSheet.getLastRow(), iphoneSheet.getLastColumn());
    const iphones = parseRawSheet_(r1.getValues(), r1.getFontColors(), r1.getBackgrounds(), 'iphone');
    iphones.forEach(m => allModels.push(m));
  }

  const ipadSheet = ss.getSheetByName(HP360_CONFIG.IPAD_SHEET);
  if (ipadSheet && ipadSheet.getLastRow() >= 3) {
    const r2 = ipadSheet.getRange(1, 1, ipadSheet.getLastRow(), ipadSheet.getLastColumn());
    const ipads = parseRawSheet_(r2.getValues(), r2.getFontColors(), r2.getBackgrounds(), 'ipad');
    ipads.forEach(m => allModels.push(m));
  }

  return jsonResponse_({
    source: HP360_CONFIG.IPHONE_SHEET + ' + ' + HP360_CONFIG.IPAD_SHEET,
    updatedAt: formatNow_(),
    models: allModels,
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

function isRedHex_(hex) {
  if (!hex || typeof hex !== 'string') return false;
  const clean = hex.replace('#', '').trim().toLowerCase();
  if (clean.length !== 6) return false;
  if (clean === 'ffffff' || clean === '000000') return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return r >= 120 && (r - g) >= 35 && (r - b) >= 35;
}

function toThousands_(val) {
  if (val === null || val === undefined || val === '' || typeof val === 'boolean') return null;
  let n = val;
  if (typeof val === 'string') {
    const cleaned = val.trim().replace(/[₫đ\s]/gi, '');
    if (!cleaned || !/\d/.test(cleaned)) return null;
    if (/^\d{1,3}([.,]\d{3})+$/.test(cleaned)) {
      n = Number(cleaned.replace(/[.,]/g, ''));
    } else {
      n = Number(cleaned.replace(',', '.'));
    }
  }
  n = Number(n);
  if (!isFinite(n) || n <= 0) return null;
  if (n >= 1000000) return Math.round(n / 1000);
  if (n < 200) return Math.round(n * 1000);
  return Math.round(n);
}

function normStr_(s) {
  return String(s || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Nhận diện tên đời máy từ cột A cho cả iPhone và iPad (kể cả khi có ngoặc thông số)
 */
function parseModelHeader_(raw, category) {
  const s = String(raw || '').trim();
  if (!s) return null;
  if (/^(32|64|128|256|512)\s*GB$|^(1|2)\s*TB(\s*NANO)?$/i.test(s)) return null;

  const base = s.replace(/\([^)]*\)/g, ' ').replace(/\s+/g, ' ').trim();
  const n = normStr_(base);
  if (!n) return null;
  if (/^(vn|ll|za|zp|ch|jp|kh|my|sing|singapor|nhap khau|chinh hang|like new|likenew|99|cu|new|active|wifi|5g|4g|lte|cellular|dung luong|mau|gia|note|ghi chu)/.test(n)) return null;

  if (category === 'ipad') {
    // Nhận diện mọi dòng iPad: Pro M5/M4/M2/M1 11"/13"/12.9", Air 8 M4 / Air 7 M3 / Air 6 M2 / Air 5, Gen 11/10/9, Mini 8/7/6
    if (/ipad|pro\s*m\d|air\s*\d|air\s*m\d|gen\s*\d|mini\s*\d/i.test(n)) {
      const cleaned = base.replace(/^ipad\s*/i, '').trim();
      return 'iPad ' + cleaned;
    }
    return null;
  }

  // iPhone
  let m = n.match(/^(?:iphone\s*)?(1[1-9])\s*(pm|pro\s*max)$/i);
  if (m) return 'iPhone ' + m[1] + ' Pro Max';

  m = n.match(/^(?:iphone\s*)?(1[1-9])\s*(p|pro)$/i);
  if (m) return 'iPhone ' + m[1] + ' Pro';

  m = n.match(/^(?:iphone\s*)?(1[1-9])\s*(plus|\+)$/i);
  if (m) return 'iPhone ' + m[1] + ' Plus';

  m = n.match(/^(?:iphone\s*)?(1[1-9])\s*(mini|e)$/i);
  if (m) return 'iPhone ' + m[1] + (m[2].toLowerCase() === 'e' ? 'e' : ' Mini');

  m = n.match(/^(?:iphone\s*)?(1[1-9])$/i);
  if (m) return 'iPhone ' + m[1];

  if (/^(?:iphone\s*)?duo$/i.test(n)) return 'iPhone Duo';
  if (/^(?:iphone\s*)?(17\s*)?air$/i.test(n)) return 'iPhone Air';
  if (/^(?:iphone\s*)?(xs\s*max|xs|xr|se(\s*\d*)?)$/i.test(n)) return 'iPhone ' + base.replace(/^iphone\s*/i, '').trim();
  if (/^iphone\s+/i.test(base)) return base;
  return null;
}

/**
 * Quét tiêu đề cột màu sắc từ trái qua phải (cột B trở đi)
 */
function extractColorBlocks_(row) {
  const COLOR_RE = /(den|do|xanh|bac|trang|cam|tim|vang|hong|titan|sa mac|tu nhien|xam|anh sao|midnight|starlight|gold|silver|blue|black|white|purple|red|green|pink|yellow|natural|desert|graphite|night|star|gray|grey)/i;
  const blocks = [];
  let retailCol = -1;

  for (let c = 1; c < row.length; c++) {
    const raw = String(row[c] || '').trim();
    if (!raw) continue;
    const n = normStr_(raw);
    if (/gia\s*hang|^hang$|niem\s*yet/.test(n)) {
      retailCol = c;
      continue;
    }
    if (COLOR_RE.test(n) && !/new|active|seal|99|like|esim|sim|vn|ll|za|wifi|5g/.test(n)) {
      blocks.push({ key: 'c' + blocks.length, name: raw, startCol: c, endCol: row.length - 1 });
    }
  }

  if (blocks.length < 2) return null;

  for (let i = 0; i < blocks.length; i++) {
    if (i + 1 < blocks.length) {
      blocks[i].endCol = blocks[i + 1].startCol - 1;
    } else if (retailCol > blocks[i].startCol) {
      blocks[i].endCol = retailCol - 1;
    } else {
      const span = blocks.length >= 2 ? (blocks[1].startCol - blocks[0].startCol) : 4;
      blocks[i].endCol = Math.min(row.length - 1, blocks[i].startCol + span - 1);
    }
  }
  return { blocks: blocks, retailCol: retailCol };
}

/**
 * Đọc động toàn bộ bố cục tab gốc ("iPhone" hoặc "iPad")
 */
function parseRawSheet_(values, fontColors, bgColors, category) {
  const models = [];
  let currentModel = null;
  let currentMarket = null;
  let colorBlocks = [];
  let retailCol = -1;
  let edOffsets = [0, 2];

  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    const colA = String(row[0] || '').trim();

    const modelName = parseModelHeader_(colA, category);
    const colorInfo = extractColorBlocks_(row);

    if (modelName) {
      // Lấy thông số trong ngoặc (nếu có) làm fallback specs
      const parenM = colA.match(/\(([^)]+)\)/);
      const fallbackSpecs = parenM ? [parenM[1].trim()] : ['Hoàng Phát 360'];

      currentModel = {
        id: (category === 'ipad' ? 'ipad-' : '') + normStr_(modelName).replace(/[^a-z0-9]+/g, '-'),
        category: category,
        name: modelName,
        shortName: modelName.replace(/^(iPhone|iPad)\s+/i, ''),
        specs: fallbackSpecs,
        url: HP360_CONFIG.DOMAIN + (category === 'ipad' ? '/collections/ipad' : '/collections/dien-thoai'),
        colors: [],
        markets: [],
      };
      models.push(currentModel);
      currentMarket = null;
      colorBlocks = [];
      retailCol = -1;

      if (colorInfo) {
        colorBlocks = colorInfo.blocks;
        retailCol = colorInfo.retailCol;
        currentModel.colors = colorBlocks.map(x => ({ key: x.key, name: x.name }));
      }
      continue;
    }

    if (!currentModel) continue;

    if (colorInfo) {
      colorBlocks = colorInfo.blocks;
      retailCol = colorInfo.retailCol;
      currentModel.colors = colorBlocks.map(x => ({ key: x.key, name: x.name }));
      continue;
    }

    // Dòng dung lượng (32GB, 64GB, 128GB, 256GB, 512GB, 1TB, 2TB, 2TB Nano)
    if (/^(32|64|128|256|512)\s*GB$|^(1|2)\s*TB(\s*NANO)?$/i.test(colA)) {
      if (!colorBlocks.length) continue;

      if (!currentMarket) {
        const b0 = colorBlocks[0];
        const foundOffs = [];
        for (let c = b0.startCol; c <= b0.endCol; c++) {
          if (toThousands_(row[c]) !== null) foundOffs.push(c - b0.startCol);
        }
        edOffsets = foundOffs.length ? foundOffs.slice(0, 2) : [0];
        currentMarket = {
          id: category === 'ipad' ? 'wifi' : 'default',
          label: category === 'ipad' ? 'WiFi' : 'Chính hãng',
          editions: edOffsets.length > 1 ? (category === 'ipad' ? ['Nhập khẩu', 'Chính hãng'] : ['New', 'Active']) : ['Giá bán'],
          rows: [],
        };
        currentModel.markets.push(currentMarket);
      }

      const cells = {};
      for (const blk of colorBlocks) {
        const entries = [];
        for (let ei = 0; ei < currentMarket.editions.length; ei++) {
          const off = edOffsets[ei] !== undefined ? edOffsets[ei] : ei * 2;
          const pCol = blk.startCol + off;
          if (pCol > blk.endCol || pCol >= row.length) {
            entries.push(null);
            continue;
          }
          const price = toThousands_(row[pCol]);
          if (!price) {
            entries.push(null);
            continue;
          }
          const isRed = isRedHex_(fontColors[r][pCol]) || isRedHex_(bgColors[r][pCol]);
          const callCol = pCol + 1;
          const canCall = (callCol <= blk.endCol && callCol < row.length && row[callCol] === true);
          entries.push([price, !isRed, canCall]);
        }
        cells[blk.key] = entries;
      }

      const retail = (retailCol >= 0 && retailCol < row.length) ? toThousands_(row[retailCol]) : null;
      currentMarket.rows.push({
        cap: colA.replace(/\s+/g, ' ').toUpperCase(),
        retail: retail,
        cells: cells,
      });
      continue;
    }

    // Dòng tiêu đề phân loại thị trường / kết nối (VD: "VN (X) ESIM + VL", "WiFi", "5G", "Like New"...)
    if (colA && colorBlocks.length) {
      const b0 = colorBlocks[0];
      const subOffs = [];
      const subLabels = [];
      for (let c = b0.startCol; c <= b0.endCol; c++) {
        const lbl = String(row[c] || '').trim();
        if (lbl && !/^gọi$|^call$|^tồn$/i.test(lbl)) {
          subOffs.push(c - b0.startCol);
          subLabels.push(lbl);
        }
      }
      edOffsets = subOffs.length > 0 ? subOffs.slice(0, 2) : [0, 2];
      const editions = subLabels.length > 0 ? subLabels.slice(0, 2) : (category === 'ipad' ? ['Nhập khẩu', 'Chính hãng'] : ['New', 'Active']);
      const cleanLabel = (/^ZA/i.test(colA) && /18\s*Pro/i.test(currentModel.name)) ? 'ZA · 1 eSIM + 1 SIM VL' : colA;
      currentMarket = {
        id: normStr_(colA).replace(/[^a-z0-9]+/g, '-'),
        label: cleanLabel,
        editions: editions,
        rows: [],
      };
      currentModel.markets.push(currentMarket);
    }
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
