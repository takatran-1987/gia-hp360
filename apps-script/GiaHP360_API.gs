/**
 * ============================================================================
 * HOÀNG PHÁT 360 — API ĐỒNG BỘ TRỰC TIẾP TAB "iPhone" GỐC <-> gia.hoangphat360.vn (v3)
 * ============================================================================
 * Đọc trực tiếp từ tab gốc "iPhone" (giá + màu chữ Đen/Đỏ hoặc nền Đỏ nhân viên
 * tô hằng ngày + ô tích Gọi hàng nếu có) và trả JSON cho gia.hoangphat360.vn.
 */

const HP360_CONFIG = {
  DOMAIN: 'https://hoangphat360.vn',
  SOURCE_SHEET: 'iPhone',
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
 * Web App Endpoint: Trả JSON toàn bộ bảng giá trực tiếp từ tab gốc "iPhone"
 */
function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(HP360_CONFIG.SOURCE_SHEET);
  if (!sheet) {
    return jsonResponse_({ error: 'Không tìm thấy tab ' + HP360_CONFIG.SOURCE_SHEET });
  }

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 3) {
    return jsonResponse_({ models: [], updatedAt: formatNow_() });
  }

  const range = sheet.getRange(1, 1, lastRow, lastCol);
  const values = range.getValues();
  const fontColors = range.getFontColors();
  const bgColors = range.getBackgrounds();

  const models = parseRawIphoneSheet_(values, fontColors, bgColors);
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
 * Nhận diện màu Đỏ (chữ đỏ hoặc tô nền đỏ/hồng) từ mã hex của Google Sheets
 */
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

/**
 * Chuẩn hoá giá về đơn vị nghìn đồng (VD: 39990000 -> 39990, 39.99 -> 39990, "39.990" -> 39990)
 */
function toThousands_(val) {
  if (val === null || val === undefined || val === '' || typeof val === 'boolean') return null;
  let n = val;
  if (typeof val === 'string') {
    const cleaned = val.trim().replace(/[₫đ\s]/gi, '');
    if (!cleaned || !/\d/.test(cleaned)) return null;
    // Nếu dạng "39.990" hoặc "39,990" hoặc "39.990.000"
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
 * Nhận diện tên đời máy từ cột A (hỗ trợ cả viết tắt như "18pm", "16p", "14pm" lẫn tên đầy đủ)
 */
function parseModelHeader_(raw) {
  const s = String(raw || '').trim();
  if (!s) return null;
  if (/^(64|128|256|512)\s*GB$|^(1|2)\s*TB$/i.test(s)) return null;
  const n = normStr_(s);
  if (/^(vn|ll|za|zp|ch|jp|kh|my|like new|likenew|99|cu|new|active|dung luong|mau|gia|note|ghi chu)/.test(n)) return null;

  // Dạng viết tắt: 18pm, 17pm, 16pm, 15pm, 14pm, 13pm, 12pm, 11pm, 18p, 17p, 16p...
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
  if (/^iphone\s+/i.test(s)) return s.replace(/\s+/g, ' ');
  return null;
}

/**
 * Kiểm tra xem 1 dòng có phải dòng tiêu đề màu sắc hay không (VD: Đỏ | XANH | BẠC | ĐEN)
 */
function extractColorBlocks_(row) {
  const COLOR_RE = /(den|do|xanh|bac|trang|cam|tim|vang|hong|titan|sa mac|tu nhien|xam|anh sao|midnight|starlight|gold|silver|blue|black|white|purple|red|green|pink|yellow|natural|desert|graphite|night|star)/i;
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
    if (COLOR_RE.test(n) && !/new|active|seal|99|like|esim|sim|vn|ll|za/.test(n)) {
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
 * Đọc động toàn bộ bố cục tab gốc "iPhone" (hỗ trợ mọi số cột/màu, tên viết tắt, màu chữ & nền Đỏ)
 */
function parseRawIphoneSheet_(values, fontColors, bgColors) {
  const models = [];
  let currentModel = null;
  let currentMarket = null;
  let colorBlocks = [];
  let retailCol = -1;
  let edOffsets = [0, 2]; // Mặc định offset trong mỗi khối màu

  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    const colA = String(row[0] || '').trim();

    // 1. Kiểm tra dòng tiêu đề màu (có thể nằm chung dòng tên máy hoặc nằm ngay dưới dòng tên máy)
    const modelName = parseModelHeader_(colA);
    const colorInfo = extractColorBlocks_(row);

    if (modelName) {
      currentModel = {
        id: modelName.toLowerCase().replace(/[^a-z0-9]+/g, '-'),
        name: modelName,
        shortName: modelName.replace(/^iPhone\s+/i, ''),
        specs: ['Hoàng Phát 360', 'Thu cũ lên đời'],
        url: HP360_CONFIG.DOMAIN + '/collections/dien-thoai',
        colors: [],
        markets: [],
      };
      models.push(currentModel);
      currentMarket = null;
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

    if (!colorBlocks.length) continue;

    // 2. Dòng dung lượng (64GB, 128GB, 256GB, 512GB, 1TB, 2TB)
    if (/^(64|128|256|512)\s*GB$|^(1|2)\s*TB$/i.test(colA)) {
      if (!currentMarket) {
        // Tự suy luận offset cột giá trong khối màu đầu tiên nếu chưa có dòng phân loại
        const b0 = colorBlocks[0];
        const foundOffs = [];
        for (let c = b0.startCol; c <= b0.endCol; c++) {
          if (toThousands_(row[c]) !== null) foundOffs.push(c - b0.startCol);
        }
        edOffsets = foundOffs.length ? foundOffs.slice(0, 2) : [0];
        currentMarket = {
          id: 'default',
          label: 'Chính hãng',
          editions: edOffsets.length > 1 ? ['New', 'Active'] : ['Giá bán'],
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
        cap: colA.replace(/\s+/g, '').toUpperCase(),
        retail: retail,
        cells: cells,
      });
      continue;
    }

    // 3. Dòng tiêu đề phân loại thị trường (VD: "VN eSIM VL" | "New Seal" | "active online")
    if (colA) {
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
      if (subOffs.length > 0) {
        edOffsets = subOffs.slice(0, 2);
      } else {
        edOffsets = [0, 2];
      }
      const editions = subLabels.length > 0 ? subLabels.slice(0, 2) : ['New', 'Active'];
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
