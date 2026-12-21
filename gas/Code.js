/**
 * NHẬT KÝ TÌNH YÊU - PHÁT & VY (Backend Google Sheets + Apps Script)
 * Phiên bản nâng cấp bảo mật, đồng bộ 2 máy (checkSync + Daily sheet + done_at).
 */

const SS = SpreadsheetApp.getActiveSpreadsheet();
const DEFAULT_PIN = '0311';
const FOLDER_NAME = 'PhatVy_LoveMemory_Photos';
const MAX_PIN_FAILS = 5;
const PIN_LOCK_SECONDS = 300; // Khóa 5 phút sau 5 lần nhập sai liên tiếp

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function nowIso_() {
  return new Date().toISOString();
}

function todayStr_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function getServerSyncStamp_() {
  const props = PropertiesService.getScriptProperties();
  let stamp = props.getProperty('LAST_SYNC_AT');
  if (!stamp) {
    const cfg = getConfigObject_();
    stamp = cfg.updated_at || nowIso_();
    props.setProperty('LAST_SYNC_AT', stamp);
  }
  return stamp;
}

function touchServerSyncStamp_() {
  const stamp = nowIso_();
  PropertiesService.getScriptProperties().setProperty('LAST_SYNC_AT', stamp);
  try {
    setConfigValues_({ updated_at: stamp, last_sync_at: stamp });
  } catch (e) {}
  return stamp;
}

function ensureSchemas_() {
  const schemas = {
    Config: {
      headers: ['key', 'value'],
      rows: [
        ['start_date', ''],
        ['name_1', 'Phát'],
        ['name_2', 'Vy'],
        ['avatar_1', ''],
        ['avatar_2', ''],
        ['cover_url', ''],
        ['daily_note', ''],
        ['next_event_title', ''],
        ['next_event_date', ''],
        ['setup_completed', 'FALSE']
      ]
    },
    Memories: {
      headers: ['id', 'date', 'title', 'content', 'location', 'tag', 'cover_url', 'gallery_urls'],
      rows: []
    },
    Album: {
      headers: ['id', 'date', 'image_url', 'caption', 'memory_id'],
      rows: []
    },
    BucketList: {
      headers: ['id', 'title', 'done', 'created_at', 'done_at'],
      rows: []
    },
    Letters: {
      headers: ['id', 'created_at', 'unlock_date', 'title', 'sender', 'content'],
      rows: []
    },
    Daily: {
      headers: ['id', 'date', 'sender', 'mood', 'note', 'photo_url', 'checkins', 'time_label', 'updated_at'],
      rows: []
    },
    Food: {
      headers: ['id', 'name', 'category', 'address', 'price', 'coords', 'maps_url', 'rating', 'status', 'note', 'photo_url', 'date', 'updated_at'],
      rows: []
    },
    Notifications: {
      headers: ['id', 'tag', 'title', 'body', 'date_label', 'action_tab', 'letter_id', 'sender_device_id', 'created_at'],
      rows: []
    },
    PushSubs: {
      headers: ['endpoint', 'p256dh', 'auth', 'device_id', 'label', 'user_agent', 'updated_at'],
      rows: []
    }
  };

  Object.keys(schemas).forEach(function (name) {
    let sheet = SS.getSheetByName(name);
    if (!sheet) sheet = SS.insertSheet(name);
    const cfg = schemas[name];
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(cfg.headers);
      sheet.getRange(1, 1, 1, cfg.headers.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
      if (cfg.rows.length > 0) {
        sheet.getRange(2, 1, cfg.rows.length, cfg.headers.length).setValues(cfg.rows);
      }
    } else if (name === 'BucketList') {
      const lastCol = sheet.getLastColumn();
      const hdr = sheet.getRange(1, 1, 1, Math.max(lastCol, 1)).getDisplayValues()[0];
      if (hdr.indexOf('done_at') === -1) {
        sheet.getRange(1, hdr.length + 1).setValue('done_at').setFontWeight('bold');
      }
    } else if (name === 'Food') {
      const lastCol = sheet.getLastColumn();
      const hdr = sheet.getRange(1, 1, 1, Math.max(lastCol, 1)).getDisplayValues()[0];
      ['coords', 'maps_url'].forEach(function (colName) {
        if (hdr.indexOf(colName) === -1) {
          hdr.push(colName);
          sheet.getRange(1, hdr.length).setValue(colName).setFontWeight('bold');
        }
      });
    }
  });
}

function setupDatabase() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('APP_PIN')) {
    props.setProperty('APP_PIN', DEFAULT_PIN);
  }
  const folder = getOrCreateFolder_();
  ensureSchemas_();

  const defaultSheet = SS.getSheetByName('Trang tính1') || SS.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0 && SS.getSheets().length > 1) {
    SS.deleteSheet(defaultSheet);
  }

  touchServerSyncStamp_();
  Logger.log('Khởi tạo hoàn tất! Folder ID: ' + folder.getId());
}

function resetAllData() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const schemas = {
      Config: [
        ['key', 'value'],
        ['start_date', ''],
        ['name_1', 'Phát'],
        ['name_2', 'Vy'],
        ['avatar_1', ''],
        ['avatar_2', ''],
        ['cover_url', ''],
        ['daily_note', ''],
        ['next_event_title', ''],
        ['next_event_date', ''],
        ['setup_completed', 'FALSE']
      ],
      Memories: [['id', 'date', 'title', 'content', 'location', 'tag', 'cover_url', 'gallery_urls']],
      Album: [['id', 'date', 'image_url', 'caption', 'memory_id']],
      BucketList: [['id', 'title', 'done', 'created_at', 'done_at']],
      Letters: [['id', 'created_at', 'unlock_date', 'title', 'sender', 'content']],
      Daily: [['id', 'date', 'sender', 'mood', 'note', 'photo_url', 'checkins', 'time_label', 'updated_at']],
      Food: [['id', 'name', 'category', 'address', 'price', 'coords', 'maps_url', 'rating', 'status', 'note', 'photo_url', 'date', 'updated_at']],
      Notifications: [['id', 'tag', 'title', 'body', 'date_label', 'action_tab', 'letter_id', 'sender_device_id', 'created_at']],
      PushSubs: [['endpoint', 'p256dh', 'auth', 'device_id', 'label', 'user_agent', 'updated_at']]
    };

    Object.keys(schemas).forEach(function (name) {
      let sheet = SS.getSheetByName(name);
      if (!sheet) sheet = SS.insertSheet(name);
      sheet.clearContents();
      const rows = schemas[name];
      sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
      sheet.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
      sheet.setFrozenRows(1);
    });

    touchServerSyncStamp_();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function verifyPinWithLimit_(pin) {
  const cache = CacheService.getScriptCache();
  const lockUntilStr = cache.get('PIN_LOCK_UNTIL');
  const nowMs = Date.now();
  if (lockUntilStr) {
    const lockUntil = Number(lockUntilStr);
    if (!isNaN(lockUntil) && nowMs < lockUntil) {
      const waitSec = Math.max(1, Math.ceil((lockUntil - nowMs) / 1000));
      const waitMin = Math.ceil(waitSec / 60);
      return {
        ok: false,
        error: 'Nhập sai mã PIN quá nhiều lần. Vui lòng thử lại sau ' + waitMin + ' phút.'
      };
    }
  }

  const savedPin = PropertiesService.getScriptProperties().getProperty('APP_PIN') || DEFAULT_PIN;
  if (String(pin || '').trim() === String(savedPin).trim()) {
    cache.remove('PIN_FAIL_COUNT');
    cache.remove('PIN_LOCK_UNTIL');
    return { ok: true };
  }

  const failCount = Number(cache.get('PIN_FAIL_COUNT') || '0') + 1;
  if (failCount >= MAX_PIN_FAILS) {
    const until = nowMs + PIN_LOCK_SECONDS * 1000;
    cache.put('PIN_LOCK_UNTIL', String(until), PIN_LOCK_SECONDS);
    cache.remove('PIN_FAIL_COUNT');
    return {
      ok: false,
      error: 'Bạn đã nhập sai mã PIN 5 lần. Hệ thống tạm khóa trong 5 phút.'
    };
  }

  cache.put('PIN_FAIL_COUNT', String(failCount), PIN_LOCK_SECONDS);
  const remain = MAX_PIN_FAILS - failCount;
  return {
    ok: false,
    error: 'Mã PIN chưa đúng (còn ' + remain + ' lần thử).'
  };
}

function getOrCreateFolder_() {
  const props = PropertiesService.getScriptProperties();
  const folderId = props.getProperty('DRIVE_FOLDER_ID');
  if (folderId) {
    try { return DriveApp.getFolderById(folderId); } catch (e) {}
  }
  const folders = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_NAME);
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  props.setProperty('DRIVE_FOLDER_ID', folder.getId());
  return folder;
}

function sheetToObjects_(sheetName) {
  const sheet = SS.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rows = sheet.getDataRange().getDisplayValues();
  const headers = rows[0];
  const result = [];
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    if (row.every(function (cell) { return cell === ''; })) continue;
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      obj[headers[j]] = row[j];
    }
    result.push(obj);
  }
  return result;
}

function getConfigObject_() {
  const rows = sheetToObjects_('Config');
  const config = {};
  rows.forEach(function (r) {
    if (r.key) config[r.key] = r.value;
  });
  return config;
}

function setConfigValues_(updates) {
  const sheet = SS.getSheetByName('Config');
  if (!sheet) return;
  const data = sheet.getDataRange().getValues();
  const keyRowMap = {};
  for (let i = 1; i < data.length; i++) {
    keyRowMap[String(data[i][0])] = i + 1;
  }

  Object.keys(updates).forEach(function (k) {
    const val = updates[k] === undefined || updates[k] === null ? '' : String(updates[k]);
    if (keyRowMap[k]) {
      sheet.getRange(keyRowMap[k], 2).setValue(val);
    } else {
      sheet.appendRow([k, val]);
      keyRowMap[k] = sheet.getLastRow();
    }
  });
}

function deleteRowById_(sheetName, id) {
  const sheet = SS.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return false;
  const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      return true;
    }
  }
  return false;
}

function uploadBase64Image_(dataUrl, fileName) {
  const match = String(dataUrl || '').match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
  if (!match) throw new Error('Định dạng ảnh không hợp lệ');

  const mimeType = match[1];
  const bytes = Utilities.base64Decode(match[2]);
  const safeName = (fileName || ('photo_' + Date.now() + '.jpg')).replace(/[^a-zA-Z0-9._-]/g, '_');
  const blob = Utilities.newBlob(bytes, mimeType, safeName);

  const folder = getOrCreateFolder_();
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return 'https://lh3.googleusercontent.com/d/' + file.getId() + '=w1200';
}

function parseDailySheet_() {
  const rows = sheetToObjects_('Daily');
  return rows.map(function (r) {
    let checkins = [];
    if (r.checkins) {
      try {
        const parsed = JSON.parse(r.checkins);
        if (Array.isArray(parsed)) checkins = parsed;
      } catch (e) {
        checkins = String(r.checkins).split('•').map(function (s) { return s.trim(); }).filter(Boolean);
      }
    }
    const tsNum = r.updated_at ? Date.parse(r.updated_at) : 0;
    return {
      id: r.id,
      isoDate: r.date,
      date: r.date,
      sender: r.sender || '',
      mood: r.mood || '🥰 Hạnh phúc',
      note: r.note || '',
      photo_url: r.photo_url || '',
      checkins: checkins,
      timeLabel: r.time_label || '',
      updated_at: r.updated_at || '',
      ts: isNaN(tsNum) ? 0 : tsNum
    };
  }).sort(function (a, b) {
    const dCmp = String(b.isoDate || '').localeCompare(String(a.isoDate || ''));
    if (dCmp !== 0) return dCmp;
    return (b.ts || 0) - (a.ts || 0);
  });
}

function migrateLegacyDailyIfNeeded_() {
  const dailySheet = SS.getSheetByName('Daily');
  if (!dailySheet || dailySheet.getLastRow() >= 2) return;
  const cfg = getConfigObject_();
  if (!cfg.daily_entries_json) return;
  try {
    const legacy = JSON.parse(cfg.daily_entries_json);
    if (!Array.isArray(legacy) || legacy.length === 0) return;
    legacy.forEach(function (item, idx) {
      if (!item || !item.isoDate) return;
      const id = item.id || ('dly_' + Date.now() + '_' + idx);
      const checkinsStr = JSON.stringify(Array.isArray(item.checkins) ? item.checkins : []);
      const updated = item.ts ? new Date(item.ts).toISOString() : nowIso_();
      dailySheet.appendRow([
        id,
        String(item.isoDate),
        String(item.sender || ''),
        String(item.mood || '🥰 Hạnh phúc'),
        String(item.note || ''),
        String(item.photo_url || ''),
        checkinsStr,
        String(item.timeLabel || ''),
        updated
      ]);
    });
  } catch (e) {}
}

function refreshLatestDailyConfig_() {
  const list = parseDailySheet_();
  if (list.length === 0) {
    setConfigValues_({
      daily_note: '',
      daily_mood: '🥰 Hạnh phúc',
      daily_sender: '',
      daily_photo_url: ''
    });
    return;
  }
  const latest = list[0];
  setConfigValues_({
    daily_note: latest.note || '',
    daily_mood: latest.mood || '🥰 Hạnh phúc',
    daily_sender: latest.sender || '',
    daily_photo_url: latest.photo_url || ''
  });
}

function parseFoodSheet_() {
  const rows = sheetToObjects_('Food');
  return rows.map(function (r) {
    return {
      id: r.id || '',
      name: r.name || '',
      category: r.category || '🍜 Món chính',
      address: r.address || '',
      price: r.price || '',
      coords: r.coords || '',
      maps_url: r.maps_url || '',
      rating: Number(r.rating || 5) || 5,
      status: r.status || 'tried',
      note: r.note || '',
      photo_url: r.photo_url || '',
      date: r.date || '',
      updated_at: r.updated_at || ''
    };
  }).filter(function (x) { return Boolean(x.id || x.name); }).sort(function (a, b) {
    return String(b.updated_at || b.date || '').localeCompare(String(a.updated_at || a.date || ''));
  });
}

function parseNotificationsSheet_() {
  const rows = sheetToObjects_('Notifications');
  return rows.map(function (r) {
    const ts = Number(r.created_at || 0) || Date.parse(r.created_at || '') || 0;
    return {
      id: r.id || '',
      key: r.id || ('srv_notif_' + ts),
      tag: r.tag || 'Cập nhật',
      title: r.title || '',
      body: r.body || '',
      dateLabel: r.date_label || '',
      actionTab: r.action_tab || 'home',
      letterId: r.letter_id || '',
      senderDeviceId: r.sender_device_id || '',
      createdAt: ts
    };
  }).filter(function (x) { return Boolean(x.title || x.body); }).sort(function (a, b) {
    return (b.createdAt || 0) - (a.createdAt || 0);
  }).slice(0, 50);
}

function appendSharedNotification_(info) {
  try {
    const sheet = SS.getSheetByName('Notifications');
    if (!sheet) return null;
    const nowMs = Date.now();
    const id = 'ntf_' + nowMs + '_' + Math.floor(Math.random() * 1000);
    const d = new Date();
    const dateLabel = info.dateLabel || Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
    sheet.appendRow([
      id,
      String(info.tag || 'Cập nhật'),
      String(info.title || ''),
      String(info.body || ''),
      String(dateLabel),
      String(info.actionTab || 'home'),
      String(info.letterId || ''),
      String(info.senderDeviceId || ''),
      String(nowMs)
    ]);
    // Giữ tối đa 80 thông báo gần nhất để sheet luôn nhẹ
    const totalRows = sheet.getLastRow();
    if (totalRows > 81) {
      sheet.deleteRows(2, totalRows - 81);
    }
    return id;
  } catch (e) {
    return null;
  }
}

function getPushSubsList_() {
  const rows = sheetToObjects_('PushSubs');
  return rows.filter(function (r) {
    return Boolean(r.endpoint && r.p256dh && r.auth);
  }).map(function (r) {
    return {
      endpoint: String(r.endpoint),
      keys: {
        p256dh: String(r.p256dh),
        auth: String(r.auth)
      },
      device_id: String(r.device_id || ''),
      label: String(r.label || ''),
      updated_at: String(r.updated_at || '')
    };
  });
}

function upsertPushSub_(payload) {
  const sheet = SS.getSheetByName('PushSubs');
  if (!sheet) return false;
  const endpoint = String(payload.endpoint || '').trim();
  const keys = payload.keys || {};
  const p256dh = String(keys.p256dh || payload.p256dh || '').trim();
  const auth = String(keys.auth || payload.auth || '').trim();
  const deviceId = String(payload.device_id || '').trim();
  const label = String(payload.label || '').trim();
  const ua = String(payload.user_agent || '').slice(0, 180);
  if (!endpoint || !p256dh || !auth) return false;

  const updatedIso = nowIso_();
  const rowData = [endpoint, p256dh, auth, deviceId, label, ua, updatedIso];
  const rows = sheet.getLastRow() >= 2 ? sheet.getDataRange().getDisplayValues() : [];

  for (let i = 1; i < rows.length; i++) {
    const rEp = String(rows[i][0] || '');
    const rDev = String(rows[i][3] || '');
    if (rEp === endpoint || (deviceId && rDev === deviceId)) {
      sheet.getRange(i + 1, 1, 1, 7).setValues([rowData]);
      return true;
    }
  }
  sheet.appendRow(rowData);
  return true;
}

function deletePushSubByEndpoint_(endpoint) {
  const sheet = SS.getSheetByName('PushSubs');
  if (!sheet || sheet.getLastRow() < 2) return false;
  const target = String(endpoint || '').trim();
  if (!target) return false;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][0] || '').trim() === target) {
      sheet.deleteRow(i + 2);
      return true;
    }
  }
  return false;
}

function buildAppData_() {
  ensureSchemas_();
  migrateLegacyDailyIfNeeded_();

  const memories = sheetToObjects_('Memories').sort(function (a, b) {
    return String(b.date || '').localeCompare(String(a.date || ''));
  });
  const album = sheetToObjects_('Album').sort(function (a, b) {
    return String(b.date || '').localeCompare(String(a.date || ''));
  });
  const bucketList = sheetToObjects_('BucketList').map(function (item) {
    return {
      id: item.id,
      title: item.title,
      done: String(item.done).toUpperCase() === 'TRUE',
      created_at: item.created_at || '',
      done_at: item.done_at || ''
    };
  });
  const letters = sheetToObjects_('Letters').sort(function (a, b) {
    return String(a.unlock_date || '').localeCompare(String(b.unlock_date || ''));
  });
  const daily = parseDailySheet_();
  const food = parseFoodSheet_();
  const notifications = parseNotificationsSheet_();
  const config = getConfigObject_();
  const stamp = getServerSyncStamp_();
  config.updated_at = stamp;

  return {
    updated_at: stamp,
    config: config,
    memories: memories,
    album: album,
    bucketList: bucketList,
    letters: letters,
    daily: daily,
    food: food,
    notifications: notifications
  };
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  const action = String(params.action || 'bootstrap');

  if (action === 'bootstrap') {
    ensureSchemas_();
    const cfg = getConfigObject_();
    const hasPin = Boolean(PropertiesService.getScriptProperties().getProperty('APP_PIN'));
    const isSetup = String(cfg.setup_completed || '').toUpperCase() === 'TRUE' || Boolean(cfg.start_date);
    return jsonOut_({
      ok: true,
      isSetup: isSetup,
      hasPin: hasPin,
      name_1: cfg.name_1 || 'Phát',
      name_2: cfg.name_2 || 'Vy',
      start_date: cfg.start_date || ''
    });
  }

  return jsonOut_({
    ok: false,
    error: 'Vui lòng dùng phương thức POST bảo mật cho thao tác này.'
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String(body.action || '');
    const pin = String(body.pin || '');

    // Kiểm tra đồng bộ siêu nhẹ (không cần đọc toàn bộ sheet)
    if (action === 'checkSync') {
      const auth = verifyPinWithLimit_(pin);
      if (!auth.ok) return jsonOut_({ ok: false, error: auth.error });
      return jsonOut_({
        ok: true,
        updated_at: getServerSyncStamp_()
      });
    }

    // Khởi tạo lần đầu hoặc Đổi mã PIN (Bắt buộc xác thực PIN cũ nếu đã thiết lập)
    if (action === 'completeSetup') {
      ensureSchemas_();
      const cfg = getConfigObject_();
      const isAlreadySetup = String(cfg.setup_completed || '').toUpperCase() === 'TRUE' || Boolean(cfg.start_date);

      if (isAlreadySetup) {
        const oldPin = String(body.currentPin || body.pin || '').trim();
        if (!oldPin) {
          return jsonOut_({ ok: false, error: 'Ứng dụng đã được thiết lập. Vui lòng nhập mã PIN hiện tại để đổi PIN.' });
        }
        const auth = verifyPinWithLimit_(oldPin);
        if (!auth.ok) {
          return jsonOut_({ ok: false, error: auth.error });
        }
      }

      const setupPin = String(body.setupPin || '').trim();
      if (!/^\d{4}$/.test(setupPin)) {
        return jsonOut_({ ok: false, error: 'Mã PIN mới phải gồm đúng 4 chữ số' });
      }
      const name1 = String(body.name_1 || '').trim();
      const name2 = String(body.name_2 || '').trim();
      const startDate = String(body.start_date || '').trim();
      if (!name1 || !name2 || !startDate) {
        return jsonOut_({ ok: false, error: 'Vui lòng nhập đủ tên hai người và ngày yêu nhau' });
      }

      let avatar1Url = String(body.avatar_1_url || '');
      let avatar2Url = String(body.avatar_2_url || '');
      if (body.avatar_1_data) {
        avatar1Url = uploadBase64Image_(body.avatar_1_data, 'avatar_1.jpg');
      }
      if (body.avatar_2_data) {
        avatar2Url = uploadBase64Image_(body.avatar_2_data, 'avatar_2.jpg');
      }

      PropertiesService.getScriptProperties().setProperty('APP_PIN', setupPin);
      setConfigValues_({
        name_1: name1,
        name_2: name2,
        start_date: startDate,
        avatar_1: avatar1Url,
        avatar_2: avatar2Url,
        setup_completed: 'TRUE'
      });

      const stamp = touchServerSyncStamp_();
      const fullData = buildAppData_();
      return jsonOut_({
        ok: true,
        updated_at: stamp,
        config: fullData.config,
        memories: fullData.memories,
        album: fullData.album,
        bucketList: fullData.bucketList,
        letters: fullData.letters,
        daily: fullData.daily
      });
    }

    // Các thao tác còn lại đều bắt buộc xác thực PIN có chống dò
    const auth = verifyPinWithLimit_(pin);
    if (!auth.ok) {
      return jsonOut_({ ok: false, error: auth.error });
    }

    if (action === 'getAppData') {
      const data = buildAppData_();
      return jsonOut_({
        ok: true,
        updated_at: data.updated_at,
        config: data.config,
        memories: data.memories,
        album: data.album,
        bucketList: data.bucketList,
        letters: data.letters,
        daily: data.daily,
        food: data.food,
        notifications: data.notifications
      });
    }

    ensureSchemas_();

    if (action === 'uploadImage') {
      const url = uploadBase64Image_(body.dataUrl, body.fileName);
      return jsonOut_({ ok: true, url: url });
    }

    if (action === 'addMemory') {
      const payload = body.payload || {};
      const sheet = SS.getSheetByName('Memories');
      const id = 'mem_' + Date.now();
      const galleryArr = Array.isArray(payload.gallery_urls) ? payload.gallery_urls.filter(Boolean) : [];
      const coverUrl = payload.cover_url || galleryArr[0] || '';
      const extraGallery = galleryArr.filter(function (u) { return u !== coverUrl; });

      const row = [
        id,
        payload.date || todayStr_(),
        payload.title || 'Kỷ niệm mới',
        payload.content || '',
        payload.location || '',
        payload.tag || 'Kỷ niệm',
        coverUrl,
        extraGallery.join(',')
      ];
      sheet.appendRow(row);

      const addedPhotos = [];
      if (payload.syncAlbum) {
        const albumSheet = SS.getSheetByName('Album');
        const allImgs = [];
        if (coverUrl) allImgs.push(coverUrl);
        extraGallery.forEach(function (u) { allImgs.push(u); });

        allImgs.forEach(function (imgUrl, idx) {
          const photoObj = {
            id: 'img_' + Date.now() + '_' + idx,
            date: row[1],
            image_url: imgUrl,
            caption: row[2],
            memory_id: id
          };
          albumSheet.appendRow([photoObj.id, photoObj.date, photoObj.image_url, photoObj.caption, photoObj.memory_id]);
          addedPhotos.push(photoObj);
        });
      }

      appendSharedNotification_({
        tag: 'Kỷ niệm mới',
        title: payload.title || 'Kỷ niệm mới',
        body: (payload.date || todayStr_()) + (payload.location ? ' • ' + payload.location : ''),
        actionTab: 'timeline',
        senderDeviceId: body.device_id || ''
      });
      const stamp = touchServerSyncStamp_();
      return jsonOut_({
        ok: true,
        updated_at: stamp,
        memory: {
          id: row[0],
          date: row[1],
          title: row[2],
          content: row[3],
          location: row[4],
          tag: row[5],
          cover_url: row[6],
          gallery_urls: row[7]
        },
        addedPhotos: addedPhotos
      });
    }

    if (action === 'updateMemory') {
      const payload = body.payload || {};
      const targetId = String(payload.id || '').trim();
      if (!targetId) return jsonOut_({ ok: false, error: 'Thiếu ID kỷ niệm' });

      const sheet = SS.getSheetByName('Memories');
      if (!sheet || sheet.getLastRow() < 2) return jsonOut_({ ok: false, error: 'Không tìm thấy bảng Memories' });

      const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === targetId) {
          const rowNum = i + 2;
          const currentRow = sheet.getRange(rowNum, 1, 1, 8).getDisplayValues()[0];
          const updatedMemory = {
            id: targetId,
            date: payload.date !== undefined ? String(payload.date) : currentRow[1],
            title: payload.title !== undefined ? String(payload.title).trim() : currentRow[2],
            content: payload.content !== undefined ? String(payload.content).trim() : currentRow[3],
            location: payload.location !== undefined ? String(payload.location).trim() : currentRow[4],
            tag: payload.tag !== undefined ? String(payload.tag).trim() : currentRow[5],
            cover_url: currentRow[6],
            gallery_urls: currentRow[7]
          };
          sheet.getRange(rowNum, 2, 1, 5).setValues([[
            updatedMemory.date,
            updatedMemory.title,
            updatedMemory.content,
            updatedMemory.location,
            updatedMemory.tag
          ]]);
          const stamp = touchServerSyncStamp_();
          return jsonOut_({ ok: true, updated_at: stamp, memory: updatedMemory });
        }
      }
      return jsonOut_({ ok: false, error: 'Không tìm thấy kỷ niệm cần sửa' });
    }

    if (action === 'deleteMemory') {
      const deleted = deleteRowById_('Memories', body.id);
      const stamp = deleted ? touchServerSyncStamp_() : getServerSyncStamp_();
      return jsonOut_({ ok: deleted, updated_at: stamp, error: deleted ? null : 'Không tìm thấy kỷ niệm' });
    }

    if (action === 'addPhoto') {
      const payload = body.payload || {};
      const sheet = SS.getSheetByName('Album');
      const photo = {
        id: 'img_' + Date.now() + '_' + Math.floor(Math.random() * 1000),
        date: payload.date || todayStr_(),
        image_url: payload.image_url || '',
        caption: payload.caption || '',
        memory_id: payload.memory_id || ''
      };
      sheet.appendRow([photo.id, photo.date, photo.image_url, photo.caption, photo.memory_id]);
      const stamp = touchServerSyncStamp_();
      return jsonOut_({ ok: true, updated_at: stamp, photo: photo });
    }

    if (action === 'updatePhoto') {
      const payload = body.payload || {};
      const targetId = String(payload.id || '').trim();
      if (!targetId) return jsonOut_({ ok: false, error: 'Thiếu ID ảnh' });

      const sheet = SS.getSheetByName('Album');
      if (!sheet || sheet.getLastRow() < 2) return jsonOut_({ ok: false, error: 'Không tìm thấy bảng Album' });

      const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === targetId) {
          const rowNum = i + 2;
          const currentRow = sheet.getRange(rowNum, 1, 1, 5).getDisplayValues()[0];
          const updatedPhoto = {
            id: targetId,
            date: payload.date !== undefined ? String(payload.date) : currentRow[1],
            image_url: currentRow[2],
            caption: payload.caption !== undefined ? String(payload.caption).trim() : currentRow[3],
            memory_id: payload.memory_id !== undefined ? String(payload.memory_id) : currentRow[4]
          };
          sheet.getRange(rowNum, 2).setValue(updatedPhoto.date);
          sheet.getRange(rowNum, 4).setValue(updatedPhoto.caption);
          const stamp = touchServerSyncStamp_();
          return jsonOut_({ ok: true, updated_at: stamp, photo: updatedPhoto });
        }
      }
      return jsonOut_({ ok: false, error: 'Không tìm thấy ảnh cần sửa' });
    }

    if (action === 'deletePhoto') {
      const deleted = deleteRowById_('Album', body.id);
      const stamp = deleted ? touchServerSyncStamp_() : getServerSyncStamp_();
      return jsonOut_({ ok: deleted, updated_at: stamp, error: deleted ? null : 'Không tìm thấy ảnh' });
    }

    if (action === 'updateConfig') {
      const updates = body.updates || {};
      setConfigValues_(updates);
      const stamp = touchServerSyncStamp_();
      const cfg = getConfigObject_();
      cfg.updated_at = stamp;
      return jsonOut_({ ok: true, updated_at: stamp, config: cfg });
    }

    if (action === 'saveDaily') {
      const payload = body.payload || {};
      const sheet = SS.getSheetByName('Daily');
      const isoDate = String(payload.date || payload.isoDate || todayStr_()).trim();
      const sender = String(payload.sender || '').trim();
      const mood = String(payload.mood || '🥰 Hạnh phúc').trim();
      const note = String(payload.note || '').trim();
      const photoUrl = String(payload.photo_url || '').trim();
      const checkinsArr = Array.isArray(payload.checkins) ? payload.checkins.slice(0, 8) : [];
      const timeLabel = String(payload.timeLabel || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm')).trim();
      const updatedIso = nowIso_();

      const rows = sheet.getLastRow() >= 2 ? sheet.getDataRange().getDisplayValues() : [];
      let matchRowNum = -1;
      let entryId = String(payload.id || '').trim();

      for (let i = 1; i < rows.length; i++) {
        const rId = String(rows[i][0] || '');
        const rDate = String(rows[i][1] || '');
        const rSender = String(rows[i][2] || '');
        if ((entryId && rId === entryId) || (rDate === isoDate && rSender === sender)) {
          matchRowNum = i + 1;
          entryId = rId || ('dly_' + Date.now());
          break;
        }
      }

      if (!entryId) entryId = 'dly_' + Date.now();
      const rowData = [
        entryId,
        isoDate,
        sender,
        mood,
        note,
        photoUrl,
        JSON.stringify(checkinsArr),
        timeLabel,
        updatedIso
      ];

      if (matchRowNum > 0) {
        sheet.getRange(matchRowNum, 1, 1, 9).setValues([rowData]);
      } else {
        sheet.appendRow(rowData);
      }

      refreshLatestDailyConfig_();
      if (payload.notify !== false) {
        appendSharedNotification_({
          tag: 'Góc Daily',
          title: (sender || 'Người thương') + ' vừa cập nhật Daily',
          body: mood + (note ? ' • ' + note.slice(0, 90) : ' • Đã thêm khoảnh khắc mới ♥'),
          actionTab: 'daily',
          senderDeviceId: body.device_id || ''
        });
      }
      const stamp = touchServerSyncStamp_();
      const dailyList = parseDailySheet_();
      const cfg = getConfigObject_();
      cfg.updated_at = stamp;

      return jsonOut_({
        ok: true,
        updated_at: stamp,
        entry: {
          id: entryId,
          isoDate: isoDate,
          date: isoDate,
          sender: sender,
          mood: mood,
          note: note,
          photo_url: photoUrl,
          checkins: checkinsArr,
          timeLabel: timeLabel,
          updated_at: updatedIso,
          ts: Date.parse(updatedIso) || Date.now()
        },
        daily: dailyList,
        config: cfg
      });
    }

    if (action === 'deleteDaily') {
      const deleted = deleteRowById_('Daily', body.id);
      if (deleted) refreshLatestDailyConfig_();
      const stamp = deleted ? touchServerSyncStamp_() : getServerSyncStamp_();
      const dailyList = parseDailySheet_();
      const cfg = getConfigObject_();
      cfg.updated_at = stamp;
      return jsonOut_({
        ok: deleted,
        updated_at: stamp,
        daily: dailyList,
        config: cfg,
        error: deleted ? null : 'Không tìm thấy bài Daily cần xóa'
      });
    }

    if (action === 'addBucketItem') {
      const sheet = SS.getSheetByName('BucketList');
      const title = String(body.title || '').trim();
      if (!title) return jsonOut_({ ok: false, error: 'Nội dung trống' });
      const item = {
        id: 'bkt_' + Date.now(),
        title: title,
        done: false,
        created_at: todayStr_(),
        done_at: ''
      };
      sheet.appendRow([item.id, item.title, 'FALSE', item.created_at, '']);
      appendSharedNotification_({
        tag: 'Cùng làm',
        title: 'Thêm dự định mới: ' + item.title,
        body: 'Một điều mới hai đứa muốn cùng thực hiện ♥',
        actionTab: 'bucket',
        senderDeviceId: body.device_id || ''
      });
      const stamp = touchServerSyncStamp_();
      return jsonOut_({ ok: true, updated_at: stamp, item: item });
    }

    if (action === 'toggleBucketItem') {
      const sheet = SS.getSheetByName('BucketList');
      const rows = sheet.getDataRange().getDisplayValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(body.id)) {
          const nextDone = String(rows[i][2]).toUpperCase() !== 'TRUE';
          const doneAt = nextDone ? todayStr_() : '';
          sheet.getRange(i + 1, 3).setValue(nextDone ? 'TRUE' : 'FALSE');
          sheet.getRange(i + 1, 5).setValue(doneAt);
          if (nextDone) {
            appendSharedNotification_({
              tag: 'Cùng làm',
              title: 'Đã hoàn thành: ' + String(rows[i][1] || ''),
              body: 'Hai đứa vừa đóng dấu ĐÃ LÀM ♥',
              actionTab: 'bucket',
              senderDeviceId: body.device_id || ''
            });
          }
          const stamp = touchServerSyncStamp_();
          return jsonOut_({ ok: true, updated_at: stamp, done: nextDone, done_at: doneAt });
        }
      }
      return jsonOut_({ ok: false, error: 'Không tìm thấy mục' });
    }

    if (action === 'deleteBucketItem') {
      const deleted = deleteRowById_('BucketList', body.id);
      const stamp = deleted ? touchServerSyncStamp_() : getServerSyncStamp_();
      return jsonOut_({ ok: deleted, updated_at: stamp, error: deleted ? null : 'Không tìm thấy mục' });
    }

    if (action === 'addLetter') {
      const payload = body.payload || {};
      const title = String(payload.title || '').trim();
      const content = String(payload.content || '').trim();
      const unlockDate = String(payload.unlock_date || todayStr_()).trim();
      const sender = String(payload.sender || '').trim();

      if (!title || !content) {
        return jsonOut_({ ok: false, error: 'Vui lòng nhập đủ tiêu đề và nội dung tâm sự' });
      }

      const sheet = SS.getSheetByName('Letters');
      const letter = {
        id: 'ltr_' + Date.now(),
        created_at: todayStr_(),
        unlock_date: unlockDate,
        title: title,
        sender: sender,
        content: content
      };
      sheet.appendRow([
        letter.id,
        letter.created_at,
        letter.unlock_date,
        letter.title,
        letter.sender,
        letter.content
      ]);
      appendSharedNotification_({
        tag: 'Tâm sự mới',
        title: letter.title,
        body: 'Từ ' + (letter.sender || 'người thương') + ' • ' + content.slice(0, 90),
        actionTab: 'letters',
        letterId: letter.id,
        senderDeviceId: body.device_id || ''
      });
      const stamp = touchServerSyncStamp_();
      return jsonOut_({ ok: true, updated_at: stamp, letter: letter });
    }

    if (action === 'updateLetter') {
      const payload = body.payload || {};
      const targetId = String(payload.id || '').trim();
      if (!targetId) {
        return jsonOut_({ ok: false, error: 'Thiếu ID tâm sự' });
      }

      const sheet = SS.getSheetByName('Letters');
      if (!sheet || sheet.getLastRow() < 2) {
        return jsonOut_({ ok: false, error: 'Không tìm thấy bảng Letters' });
      }

      const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getDisplayValues();
      for (let i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === targetId) {
          const rowNum = i + 2;
          const currentRow = sheet.getRange(rowNum, 1, 1, 6).getDisplayValues()[0];
          const updated = {
            id: targetId,
            created_at: currentRow[1],
            unlock_date: payload.unlock_date !== undefined ? String(payload.unlock_date).trim() : currentRow[2],
            title: payload.title !== undefined ? String(payload.title).trim() : currentRow[3],
            sender: payload.sender !== undefined ? String(payload.sender).trim() : currentRow[4],
            content: payload.content !== undefined ? String(payload.content).trim() : currentRow[5]
          };
          if (!updated.title || !updated.content) {
            return jsonOut_({ ok: false, error: 'Vui lòng nhập đủ tiêu đề và nội dung tâm sự' });
          }
          sheet.getRange(rowNum, 3, 1, 4).setValues([[
            updated.unlock_date,
            updated.title,
            updated.sender,
            updated.content
          ]]);
          const stamp = touchServerSyncStamp_();
          return jsonOut_({ ok: true, updated_at: stamp, letter: updated });
        }
      }
      return jsonOut_({ ok: false, error: 'Không tìm thấy tâm sự' });
    }

    if (action === 'deleteLetter') {
      const deleted = deleteRowById_('Letters', body.id);
      const stamp = deleted ? touchServerSyncStamp_() : getServerSyncStamp_();
      return jsonOut_({ ok: deleted, updated_at: stamp, error: deleted ? null : 'Không tìm thấy tâm sự' });
    }

    if (action === 'saveFoodItem') {
      const payload = body.payload || {};
      const sheet = SS.getSheetByName('Food');
      const name = String(payload.name || '').trim();
      if (!name) return jsonOut_({ ok: false, error: 'Vui lòng nhập tên quán hoặc món ăn' });

      const entryId = String(payload.id || ('food_' + Date.now())).trim();
      const updatedIso = nowIso_();
      const hdr = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
      const fieldMap = {
        id: entryId,
        name: name,
        category: String(payload.category || '🍜 Món chính').trim(),
        address: String(payload.address || '').trim(),
        price: String(payload.price || '').trim(),
        coords: String(payload.coords || '').trim(),
        maps_url: String(payload.maps_url || '').trim(),
        rating: String(Number(payload.rating || 5) || 5),
        status: String(payload.status || 'tried').trim(),
        note: String(payload.note || '').trim(),
        photo_url: String(payload.photo_url || '').trim(),
        date: String(payload.date || todayStr_()).trim(),
        updated_at: updatedIso
      };
      const rowData = hdr.map(function (col) { return fieldMap[col] !== undefined ? fieldMap[col] : ''; });

      const rows = sheet.getLastRow() >= 2 ? sheet.getDataRange().getDisplayValues() : [];
      let matchRowNum = -1;
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0] || '') === entryId) {
          matchRowNum = i + 1;
          break;
        }
      }

      if (matchRowNum > 0) {
        sheet.getRange(matchRowNum, 1, 1, rowData.length).setValues([rowData]);
      } else {
        sheet.appendRow(rowData);
      }

      appendSharedNotification_({
        tag: 'Ăn uống',
        title: (matchRowNum > 0 ? 'Cập nhật quán: ' : 'Thêm quán ngon: ') + name,
        body: fieldMap.category + (fieldMap.address ? ' • ' + fieldMap.address : ''),
        actionTab: 'food',
        senderDeviceId: body.device_id || ''
      });

      const stamp = touchServerSyncStamp_();
      const foodList = parseFoodSheet_();
      return jsonOut_({
        ok: true,
        updated_at: stamp,
        food: foodList
      });
    }

    if (action === 'deleteFoodItem') {
      const deleted = deleteRowById_('Food', body.id);
      const stamp = deleted ? touchServerSyncStamp_() : getServerSyncStamp_();
      const foodList = parseFoodSheet_();
      return jsonOut_({
        ok: deleted,
        updated_at: stamp,
        food: foodList,
        error: deleted ? null : 'Không tìm thấy quán cần xóa'
      });
    }

    if (action === 'addNotification') {
      const payload = body.payload || {};
      const nid = appendSharedNotification_({
        tag: payload.tag || 'Thông báo',
        title: payload.title || '',
        body: payload.body || '',
        dateLabel: payload.dateLabel || '',
        actionTab: payload.actionTab || 'home',
        letterId: payload.letterId || '',
        senderDeviceId: body.device_id || payload.senderDeviceId || ''
      });
      const stamp = touchServerSyncStamp_();
      return jsonOut_({
        ok: true,
        id: nid,
        updated_at: stamp,
        notifications: parseNotificationsSheet_()
      });
    }

    if (action === 'clearNotifications') {
      const sheet = SS.getSheetByName('Notifications');
      if (sheet && sheet.getLastRow() >= 2) {
        sheet.deleteRows(2, sheet.getLastRow() - 1);
      }
      const stamp = touchServerSyncStamp_();
      return jsonOut_({ ok: true, updated_at: stamp, notifications: [] });
    }

    if (action === 'savePushSub') {
      const saved = upsertPushSub_(body.subscription || body.payload || {});
      return jsonOut_({ ok: saved, count: getPushSubsList_().length });
    }

    if (action === 'deletePushSub') {
      const deleted = deletePushSubByEndpoint_(body.endpoint || '');
      return jsonOut_({ ok: deleted });
    }

    if (action === 'getPushSubs') {
      return jsonOut_({
        ok: true,
        subscriptions: getPushSubsList_()
      });
    }

    return jsonOut_({ ok: false, error: 'Action POST không hợp lệ' });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
