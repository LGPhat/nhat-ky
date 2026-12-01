/**
 * NHẬT KÝ TÌNH YÊU - PHÁT & VY
 * JSON API cho frontend độc lập gọi qua fetch() (GET & POST).
 */

const SS = SpreadsheetApp.getActiveSpreadsheet();
const DEFAULT_PIN = '1234';
const FOLDER_NAME = 'PhatVy_LoveMemory_Photos';

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function setupDatabase() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('APP_PIN')) {
    props.setProperty('APP_PIN', DEFAULT_PIN);
  }
  const folder = getOrCreateFolder_();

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
      headers: ['id', 'title', 'done', 'created_at'],
      rows: []
    },
    Letters: {
      headers: ['id', 'created_at', 'unlock_date', 'title', 'sender', 'content'],
      rows: []
    }
  };

  Object.keys(schemas).forEach(function (name) {
    let sheet = SS.getSheetByName(name);
    if (!sheet) sheet = SS.insertSheet(name);
    if (sheet.getLastRow() === 0) {
      const cfg = schemas[name];
      sheet.appendRow(cfg.headers);
      sheet.getRange(1, 1, 1, cfg.headers.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
      if (cfg.rows.length > 0) {
        sheet.getRange(2, 1, cfg.rows.length, cfg.headers.length).setValues(cfg.rows);
      }
    }
  });

  const defaultSheet = SS.getSheetByName('Trang tính1') || SS.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0 && SS.getSheets().length > 1) {
    SS.deleteSheet(defaultSheet);
  }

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
      BucketList: [['id', 'title', 'done', 'created_at']],
      Letters: [['id', 'created_at', 'unlock_date', 'title', 'sender', 'content']]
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

    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function verifyPin_(pin) {
  const savedPin = PropertiesService.getScriptProperties().getProperty('APP_PIN') || DEFAULT_PIN;
  return String(pin || '').trim() === String(savedPin).trim();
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

function buildAppData_() {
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
      created_at: item.created_at
    };
  });
  const letters = sheetToObjects_('Letters').sort(function (a, b) {
    return String(a.unlock_date || '').localeCompare(String(b.unlock_date || ''));
  });

  return {
    config: getConfigObject_(),
    memories: memories,
    album: album,
    bucketList: bucketList,
    letters: letters
  };
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  const action = String(params.action || 'bootstrap');

  if (action === 'bootstrap') {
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

  if (action === 'getAppData') {
    const pin = String(params.pin || '');
    if (!verifyPin_(pin)) {
      return jsonOut_({ ok: false, error: 'Mã PIN chưa đúng' });
    }
    const data = buildAppData_();
    return jsonOut_({
      ok: true,
      config: data.config,
      memories: data.memories,
      album: data.album,
      bucketList: data.bucketList,
      letters: data.letters
    });
  }

  return jsonOut_({ ok: false, error: 'Action GET không hợp lệ' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String(body.action || '');
    const pin = String(body.pin || '');

    if (action === 'completeSetup') {
      const setupPin = String(body.setupPin || '').trim();
      if (!/^\d{4}$/.test(setupPin)) {
        return jsonOut_({ ok: false, error: 'Mã PIN phải gồm đúng 4 chữ số' });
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

      const fullData = buildAppData_();
      return jsonOut_({
        ok: true,
        config: fullData.config,
        memories: fullData.memories,
        album: fullData.album,
        bucketList: fullData.bucketList,
        letters: fullData.letters
      });
    }

    if (!verifyPin_(pin)) {
      return jsonOut_({ ok: false, error: 'Sai mã PIN' });
    }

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
        payload.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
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

      return jsonOut_({
        ok: true,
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
          return jsonOut_({ ok: true, memory: updatedMemory });
        }
      }
      return jsonOut_({ ok: false, error: 'Không tìm thấy kỷ niệm cần sửa' });
    }

    if (action === 'deleteMemory') {
      const deleted = deleteRowById_('Memories', body.id);
      return jsonOut_({ ok: deleted, error: deleted ? null : 'Không tìm thấy kỷ niệm' });
    }

    if (action === 'addPhoto') {
      const payload = body.payload || {};
      const sheet = SS.getSheetByName('Album');
      const photo = {
        id: 'img_' + Date.now(),
        date: payload.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        image_url: payload.image_url || '',
        caption: payload.caption || '',
        memory_id: payload.memory_id || ''
      };
      sheet.appendRow([photo.id, photo.date, photo.image_url, photo.caption, photo.memory_id]);
      return jsonOut_({ ok: true, photo: photo });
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
          return jsonOut_({ ok: true, photo: updatedPhoto });
        }
      }
      return jsonOut_({ ok: false, error: 'Không tìm thấy ảnh cần sửa' });
    }

    if (action === 'deletePhoto') {
      const deleted = deleteRowById_('Album', body.id);
      return jsonOut_({ ok: deleted, error: deleted ? null : 'Không tìm thấy ảnh' });
    }

    if (action === 'updateConfig') {
      setConfigValues_(body.updates || {});
      return jsonOut_({ ok: true, config: getConfigObject_() });
    }

    if (action === 'addBucketItem') {
      const sheet = SS.getSheetByName('BucketList');
      const title = String(body.title || '').trim();
      if (!title) return jsonOut_({ ok: false, error: 'Nội dung trống' });
      const item = {
        id: 'bkt_' + Date.now(),
        title: title,
        done: false,
        created_at: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')
      };
      sheet.appendRow([item.id, item.title, 'FALSE', item.created_at]);
      return jsonOut_({ ok: true, item: item });
    }

    if (action === 'toggleBucketItem') {
      const sheet = SS.getSheetByName('BucketList');
      const rows = sheet.getDataRange().getDisplayValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(body.id)) {
          const nextDone = String(rows[i][2]).toUpperCase() !== 'TRUE';
          sheet.getRange(i + 1, 3).setValue(nextDone ? 'TRUE' : 'FALSE');
          return jsonOut_({ ok: true, done: nextDone });
        }
      }
      return jsonOut_({ ok: false, error: 'Không tìm thấy mục' });
    }

    if (action === 'deleteBucketItem') {
      const deleted = deleteRowById_('BucketList', body.id);
      return jsonOut_({ ok: deleted, error: deleted ? null : 'Không tìm thấy mục' });
    }

    if (action === 'addLetter') {
      const payload = body.payload || {};
      const title = String(payload.title || '').trim();
      const content = String(payload.content || '').trim();
      const unlockDate = String(payload.unlock_date || '').trim();
      const sender = String(payload.sender || '').trim();

      if (!title || !content || !unlockDate) {
        return jsonOut_({ ok: false, error: 'Vui lòng nhập đủ tiêu đề, ngày mở và nội dung thư' });
      }

      const sheet = SS.getSheetByName('Letters');
      const letter = {
        id: 'ltr_' + Date.now(),
        created_at: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'),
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
      return jsonOut_({ ok: true, letter: letter });
    }

    if (action === 'deleteLetter') {
      const deleted = deleteRowById_('Letters', body.id);
      return jsonOut_({ ok: deleted, error: deleted ? null : 'Không tìm thấy thư' });
    }

    return jsonOut_({ ok: false, error: 'Action POST không hợp lệ' });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}