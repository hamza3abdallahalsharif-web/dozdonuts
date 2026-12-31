/**
 * DO'Z Cafe — Google Sheets & Apps Script Backend
 * Auto-creates all tabs (Orders, Customers, EarnedDiscounts, GamePlays, Settings) on first request.
 */

const DEFAULT_ADMIN_PHONE = '201026628853'; // 01026628853 (Egypt +20)
const CALLMEBOT_APIKEY = ''; // Optional: free CallMeBot WhatsApp API key
const TELEGRAM_BOT_TOKEN = '';
const TELEGRAM_CHAT_ID = '';

const SHEETS = {
  ORDERS: 'Orders',
  CUSTOMERS: 'Customers',
  EARNED: 'EarnedDiscounts',
  GAMES: 'GamePlays',
  REVIEWS: 'Reviews',
  SETTINGS: 'Settings'
};

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const defs = {
    [SHEETS.ORDERS]: [
      'Order ID', 'Time', 'Table', 'Customer Name', 'Customer Phone',
      'Order Items', 'Items JSON', 'Subtotal', 'Discount %', 'Total Payment',
      'Currency', 'Notes', 'Status'
    ],
    [SHEETS.CUSTOMERS]: ['Phone Number', 'Customer Name', 'First Visit', 'Last Visit'],
    [SHEETS.EARNED]: ['Time', 'Table', 'Customer Name', 'Customer Phone', 'Discount %', 'Points Used', 'Code', 'Status'],
    [SHEETS.GAMES]: ['Date', 'Time', 'Customer Phone', 'Customer Name', 'Table', 'Game', 'Points Won'],
    [SHEETS.REVIEWS]: ['Time', 'Customer Name', 'Rating', 'Comment', 'Spot'],
    [SHEETS.SETTINGS]: ['Setting', 'Value']
  };
  Object.keys(defs).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, defs[name].length).setValues([defs[name]])
        .setBackground('#E32126').setFontColor('#FFFFFF').setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  return ss;
}

function getSetting_(ss, key, fallback) {
  const p = PropertiesService.getScriptProperties().getProperty(key);
  if (p) return p;
  const rows = ss.getSheetByName(SHEETS.SETTINGS).getDataRange().getValues().slice(1);
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === key && String(rows[i][1]).trim() !== '') return String(rows[i][1]).trim();
  }
  return fallback;
}

function saveSetting_(ss, key, val) {
  const sh = ss.getSheetByName(SHEETS.SETTINGS);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === key) {
      sh.getRange(i + 1, 2).setValue(val);
      return;
    }
  }
  sh.appendRow([key, val]);
}

function todayStr_() {
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'UTC';
  return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
}

function maskPhone_(phone) {
  const s = String(phone || '').trim();
  return s.length >= 7 ? s.slice(0, 3) + '••••' + s.slice(-3) : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function notifyAdminPhone_(ss, message) {
  const adminPhone = getSetting_(ss, 'ADMIN_PHONE', DEFAULT_ADMIN_PHONE).replace(/[^0-9]/g, '');
  const cmKey = getSetting_(ss, 'CALLMEBOT_APIKEY', CALLMEBOT_APIKEY);
  const tgToken = getSetting_(ss, 'TELEGRAM_BOT_TOKEN', TELEGRAM_BOT_TOKEN);
  const tgChat = getSetting_(ss, 'TELEGRAM_CHAT_ID', TELEGRAM_CHAT_ID);
  const logs = [];

  if (adminPhone && cmKey) {
    try {
      const r = UrlFetchApp.fetch(`https://api.callmebot.com/whatsapp.php?phone=${adminPhone}&text=${encodeURIComponent(message)}&apikey=${encodeURIComponent(cmKey)}`, { muteHttpExceptions: true });
      logs.push('WhatsApp:' + r.getResponseCode());
    } catch (e) { logs.push('WhatsApp:ERR'); }
  }
  if (tgToken && tgChat) {
    try {
      const r = UrlFetchApp.fetch(`https://api.telegram.org/bot${tgToken}/sendMessage`, {
        method: 'post', contentType: 'application/json',
        payload: JSON.stringify({ chat_id: tgChat, text: message }), muteHttpExceptions: true
      });
      logs.push('Telegram:' + r.getResponseCode());
    } catch (e) { logs.push('Telegram:ERR'); }
  }
  return logs.length ? logs.join(', ') : 'Saved';
}

function upsertCustomer_(ss, name, phone) {
  const clean = String(phone || '').trim();
  if (!clean) return;
  const sh = ss.getSheetByName(SHEETS.CUSTOMERS);
  const now = new Date().toISOString();
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === clean) {
      sh.getRange(i + 1, 2).setValue(name || rows[i][1]);
      sh.getRange(i + 1, 4).setValue(now);
      return;
    }
  }
  sh.appendRow([clean, name || 'Guest', now, now]);
}

function parseItems_(summary, jsonStr) {
  if (jsonStr) {
    try { const arr = JSON.parse(jsonStr); if (Array.isArray(arr)) return arr; } catch (_) {}
  }
  return String(summary || '').split(',').map(s => s.trim()).filter(Boolean).map(part => {
    const m = part.match(/^(\d+)\s*x\s*(.+)$/i);
    if (m) return { qty: Number(m[1]) || 1, name: m[2].trim(), size: '', lineTotal: 0 };
    return { qty: 1, name: part, size: '', lineTotal: 0 };
  });
}

function doGet(e) {
  try {
    const ss = ensureSheets_();
    const action = (e && e.parameter && e.parameter.action) || 'ping';

    if (action === 'ping') return json_({ ok: true, message: "Connected to DO'Z!" });

    if (action === 'bootstrap') {
      const phone = (e.parameter.phone || '').trim();
      const today = todayStr_();
      const playedToday = {};
      if (phone) {
        ss.getSheetByName(SHEETS.GAMES).getDataRange().getValues().slice(1).forEach(r => {
          if (String(r[0]) === today && String(r[2]).trim() === phone) {
            playedToday[String(r[5])] = Number(r[6]) || 30;
          }
        });
      }
      const menuJson = getSetting_(ss, 'MENU_JSON', '');
      const orders = ss.getSheetByName(SHEETS.ORDERS).getDataRange().getValues().slice(1).slice(-100).reverse().map(r => ({
        orderId: r[0], timestamp: r[1], table: r[2], customerName: r[3], customerPhone: r[4],
        itemsSummary: r[5], items: parseItems_(r[5], r[6]), totalPayment: Number(r[9]) || 0,
        currency: r[10] || 'EGP', notes: r[11] || '', status: r[12] || 'Accepted'
      }));
      let storeInfo = {};
      try { storeInfo = JSON.parse(getSetting_(ss, 'STORE_INFO', '{}') || '{}'); } catch (_) {}
      const reviews = ss.getSheetByName(SHEETS.REVIEWS).getDataRange().getValues().slice(1).slice(-40).reverse().map(r => ({
        timestamp: r[0], name: r[1], rating: Number(r[2]) || 5, text: r[3], table: r[4]
      }));
      return json_({
        ok: true,
        playedToday,
        currency: getSetting_(ss, 'CURRENCY', 'EGP'),
        menuJson,
        orders,
        storeInfo,
        reviews
      });
    }

    if (action === 'admin_data') {
      const orders = ss.getSheetByName(SHEETS.ORDERS).getDataRange().getValues().slice(1).slice(-200).reverse().map(r => ({
        orderId: r[0], timestamp: r[1], table: r[2], customerName: r[3], customerPhone: r[4],
        itemsSummary: r[5], items: parseItems_(r[5], r[6]), totalPayment: Number(r[9]) || 0,
        currency: r[10] || 'EGP', notes: r[11] || '', status: r[12] || 'Accepted'
      }));
      const earned = ss.getSheetByName(SHEETS.EARNED).getDataRange().getValues().slice(1).slice(-100).reverse().map(r => ({
        timestamp: r[0], table: r[1], customerName: r[2], customerPhone: r[3],
        discountPercent: Number(r[4]) || 10, pointsRedeemed: Number(r[5]) || 1000, verificationCode: r[6]
      }));
      return json_({ ok: true, orders, earned, menuJson: getSetting_(ss, 'MENU_JSON', '') });
    }

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const ss = ensureSheets_();
    const data = JSON.parse(e.postData.contents);
    const now = new Date().toISOString();

    if (data.type === 'new_order') {
      const id = data.orderId || ('DOZ-' + Math.floor(10000 + Math.random() * 90000));
      const sum = (data.items || []).map(i => `${i.qty}x ${i.name}${i.size ? ' (' + i.size + ')' : ''}`).join(', ');
      upsertCustomer_(ss, data.customerName, data.customerPhone);
      const alertMsg = `🍩 NEW DO'Z ORDER #${id}\n📍 ${data.table}\n👤 ${data.customerName} (${maskPhone_(data.customerPhone)})\n🧾 ${sum}\n💰 ${data.totalPayment} ${data.currency || 'EGP'}${data.notes ? '\n📝 ' + data.notes : ''}`;
      const dispatch = notifyAdminPhone_(ss, alertMsg);
      ss.getSheetByName(SHEETS.ORDERS).appendRow([
        id, now, data.table, data.customerName, data.customerPhone, sum,
        JSON.stringify(data.items || []), data.subtotal || data.totalPayment || 0,
        data.discountPercent || 0, data.totalPayment || 0, data.currency || 'EGP',
        data.notes || '', 'Accepted'
      ]);
      return json_({ ok: true, orderId: id, dispatch });
    }

    if (data.type === 'update_order_status') {
      const sh = ss.getSheetByName(SHEETS.ORDERS);
      const rows = sh.getDataRange().getValues();
      const newStatus = String(data.status || 'Accepted');
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === String(data.orderId || '').trim()) {
          sh.getRange(i + 1, 13).setValue(newStatus);
          break;
        }
      }
      if (data.byBuyer) {
        notifyAdminPhone_(ss, `📌 Order #${data.orderId} (${data.table}) → ${newStatus}`);
      }
      return json_({ ok: true, status: newStatus });
    }

    if (data.type === 'menu_update') {
      saveSetting_(ss, 'MENU_JSON', JSON.stringify(data.menu || []));
      return json_({ ok: true });
    }

    if (data.type === 'review') {
      const rating = Math.max(1, Math.min(5, Math.round(Number(data.rating) || 5)));
      ss.getSheetByName(SHEETS.REVIEWS).appendRow([
        now, data.customerName || 'Guest', rating, String(data.text || '').slice(0, 500), data.table || ''
      ]);
      return json_({ ok: true });
    }

    if (data.type === 'earn_discount') {
      ss.getSheetByName(SHEETS.EARNED).appendRow([
        now, data.table, data.customerName, data.customerPhone,
        data.discountPercent || 10, data.pointsRedeemed || 1000, data.verificationCode || 'DOZ', 'Earned & Cleared'
      ]);
      notifyAdminPhone_(ss, `🏷️ DO'Z DISCOUNT EARNED\n📍 ${data.table}\n👤 ${data.customerName}\n🔥 ${data.discountPercent}% OFF (${data.verificationCode})`);
      return json_({ ok: true });
    }

    if (data.type === 'game_play') {
      const sh = ss.getSheetByName(SHEETS.GAMES);
      const today = todayStr_();
      const phone = String(data.customerPhone || '').trim();
      const gid = String(data.gameId || '').trim();
      const dup = sh.getDataRange().getValues().slice(1).some(r => String(r[0]) === today && String(r[2]).trim() === phone && String(r[5]).trim() === gid);
      if (dup) return json_({ ok: false, alreadyPlayed: true });
      const pts = Math.max(30, Math.min(150, Math.round(Number(data.pointsAwarded) || 30)));
      sh.appendRow([today, now, phone, data.customerName || 'Guest', data.table || '', gid, pts]);
      return json_({ ok: true, pointsAwarded: pts });
    }

    if (data.type === 'register_customer') {
      upsertCustomer_(ss, data.customerName, data.customerPhone);
      return json_({ ok: true });
    }

    if (data.type === 'update_settings') {
      if (data.adminPhoneNumber !== undefined) saveSetting_(ss, 'ADMIN_PHONE', String(data.adminPhoneNumber).trim());
      if (data.currency !== undefined) saveSetting_(ss, 'CURRENCY', String(data.currency).trim());
      if (data.tables !== undefined) saveSetting_(ss, 'TABLES_JSON', JSON.stringify(data.tables));
      if (data.storeInfo !== undefined) saveSetting_(ss, 'STORE_INFO', JSON.stringify(data.storeInfo));
      return json_({ ok: true });
    }

    return json_({ ok: false, error: 'Unknown type' });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  }
}
