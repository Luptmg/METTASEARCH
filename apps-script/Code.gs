const SPREADSHEET_ID = '1tGUAn9CcAvNLSkDKPwiShiyx5dPA-dE4b51lKGJWUGw';
const CACHE_SECONDS = 8;

function doGet(e) {
  const callback = String((e && e.parameter && e.parameter.callback) || '');
  if (!/^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
    return ContentService.createTextOutput('Invalid callback')
      .setMimeType(ContentService.MimeType.TEXT);
  }

  let payload;
  try {
    const phone = normalizePhone_(e.parameter.phone || '');
    if (!phone) {
      payload = { ok: false, error: 'Введите корректный номер телефона.' };
    } else {
      const cache = CacheService.getScriptCache();
      const cacheKey = 'search_' + Utilities.computeDigest(
        Utilities.DigestAlgorithm.SHA_256, phone
      ).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
      if (cache.get(cacheKey)) {
        payload = { ok: false, error: 'Подождите несколько секунд и попробуйте снова.' };
      } else {
        cache.put(cacheKey, '1', CACHE_SECONDS);
        payload = { ok: true, orders: findOrders_(phone) };
      }
    }
  } catch (err) {
    console.error(err);
    payload = { ok: false, error: 'Не удалось получить данные. Попробуйте позже.' };
  }

  return ContentService.createTextOutput(callback + '(' + JSON.stringify(payload) + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function normalizePhone_(value) {
  const digits = String(value).replace(/\\D/g, '');
  if (digits.length < 10) return '';
  const lastTen = digits.slice(-10);
  return /^9\\d{9}$/.test(lastTen) ? lastTen : '';
}

function findOrders_(phone) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheets = ss.getSheets();
  const matches = [];

  sheets.forEach(sheet => {
    const values = sheet.getDataRange().getDisplayValues();
    if (values.length < 2) return;

    const headers = values[0].map(normalizeHeader_);
    const orderCol = findHeader_(headers, ['номер заказа', 'номер заказа']);
    const phoneCol = headers.findIndex(h => h.includes('телефон'));
    const statusCol = headers.findIndex(h => h.includes('статус'));

    if (orderCol < 0 || phoneCol < 0 || statusCol < 0) return;

    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      const phoneCell = String(row[phoneCol] || '');
      if (!cellContainsPhone_(phoneCell, phone)) continue;

      const orderNumber = String(row[orderCol] || '').trim();
      const status = String(row[statusCol] || '').trim();
      if (!orderNumber && !status) continue;

      matches.push({
        orderNumber: orderNumber || 'Заказ',
        status: status || 'Статус пока не указан'
      });
    }
  });

  return matches;
}

function normalizeHeader_(value) {
  return String(value || '').toLowerCase().replace(/ё/g, 'е')
    .replace(/[№#]/g, ' номер ').replace(/[^а-яa-z0-9]+/g, ' ').trim();
}

function findHeader_(headers, aliases) {
  return headers.findIndex(h => aliases.some(a => h === a || h.includes(a)));
}

function cellContainsPhone_(value, target) {
  const groups = String(value || '').match(/[+\\d()\\s-]{10,}/g) || [];
  return groups.some(group => {
    const digits = group.replace(/\\D/g, '');
    return digits.length >= 10 && digits.slice(-10) === target;
  });
}