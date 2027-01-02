const FOLDER_NAME = 'ふたり家計簿_レシート';
const HEADERS = [
  'id',
  'date',
  'store',
  'amount',
  'category',
  'payer',
  'husbandRatio',
  'imageUrl',
  'items',
  'createdAt',
  'settledAt',
  'mainItem'
];

const SHOPPING_SHEET = '買い物';
const SHOPPING_HEADERS = ['id', 'text', 'createdAt'];
const PLAN_SHEET = '予定';
const PLAN_HEADERS = ['date', 'person', 'status', 'dinner'];
const PLAN_STATUSES = ['未定', '在宅', '出勤', '出張', '休み'];

// 合言葉は「プロジェクトの設定」→「スクリプト プロパティ」の PASSPHRASE に保存する
function getPassphrase_() {
  return String(PropertiesService.getScriptProperties().getProperty('PASSPHRASE') || '').trim();
}

function checkPassphrase_(input) {
  const passphrase = getPassphrase_();
  if (passphrase && String(input || '').trim() !== passphrase) {
    throw new Error('合言葉が違います。アプリの「設定」で確認してください');
  }
}

// 買い物と予定は、合言葉を設定するまで使えないようにする
function requirePassphraseConfigured_() {
  if (!getPassphrase_()) {
    throw new Error('GASのスクリプト プロパティに PASSPHRASE（合言葉）を設定してください');
  }
}

// 先頭の ' で、数式や日付に自動変換されるのを防ぐ（値には残らない）
function toText_(value) {
  return "'" + String(value);
}

function getNamedSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    getSheet_(); // 家計簿のシートを先に確定させる
    sheet = ss.insertSheet(name, ss.getSheets().length);
  }
  if (sheet.getLastRow() === 0) sheet.appendRow(headers);
  return sheet;
}

function readShopping_() {
  const sheet = getNamedSheet_(SHOPPING_SHEET, SHOPPING_HEADERS);
  return sheet.getDataRange().getValues().slice(1)
    .filter(row => row[0] !== '')
    .map(row => ({ id: String(row[0]), text: String(row[1]) }));
}

function readPlan_() {
  const sheet = getNamedSheet_(PLAN_SHEET, PLAN_HEADERS);
  return sheet.getDataRange().getValues().slice(1)
    .filter(row => row[0] !== '')
    .map(row => ({
      date: /^wd[0-6]$/.test(String(row[0])) ? String(row[0]) : getPurchaseDateSortKey_(row[0]),
      person: String(row[1]),
      status: String(row[2]),
      dinner: String(row[3]) !== 'なし'
    }));
}

function addShopping_(payload) {
  const text = String(payload.text || '').trim().slice(0, 200);
  if (!text) throw new Error('買うものが入力されていません');
  const id = String(payload.id || Utilities.getUuid());
  getNamedSheet_(SHOPPING_SHEET, SHOPPING_HEADERS)
    .appendRow([toText_(id), toText_(text), toText_(new Date().toISOString())]);
  return { ok: true, id: id };
}

function removeShopping_(payload) {
  const ids = (Array.isArray(payload.ids) ? payload.ids : []).map(String);
  const sheet = getNamedSheet_(SHOPPING_SHEET, SHOPPING_HEADERS);
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (ids.includes(String(values[i][0]))) sheet.deleteRow(i + 1);
  }
  return { ok: true };
}

// date は yyyy-MM-dd、または「いつもの曜日」を表す wd0(日)〜wd6(土)。
// remove が true の予定は消して「いつもの曜日」に戻す
function savePlan_(payload) {
  const entries = Array.isArray(payload.entries) ? payload.entries : [];
  const plan = {};
  readPlan_().forEach(row => { plan[row.date + '|' + row.person] = row; });
  entries.forEach(entry => {
    const date = String(entry.date);
    if (!/^(\d{4}-\d{2}-\d{2}|wd[0-6])$/.test(date) || !['夫', '妻'].includes(entry.person)) {
      throw new Error('予定の日付または人が正しくありません');
    }
    const key = date + '|' + entry.person;
    if (entry.remove) {
      delete plan[key];
      return;
    }
    if (!PLAN_STATUSES.includes(entry.status)) throw new Error('予定の種類が正しくありません');
    plan[key] = { date: date, person: entry.person, status: entry.status, dinner: entry.dinner !== false };
  });
  const rows = Object.keys(plan).sort().map(key => [
    toText_(plan[key].date), plan[key].person, plan[key].status, plan[key].dinner ? 'あり' : 'なし'
  ]);
  const sheet = getNamedSheet_(PLAN_SHEET, PLAN_HEADERS);
  const oldCount = sheet.getLastRow() - 1;
  if (rows.length) sheet.getRange(2, 1, rows.length, PLAN_HEADERS.length).setValues(rows);
  if (oldCount > rows.length) {
    sheet.getRange(rows.length + 2, 1, oldCount - rows.length, PLAN_HEADERS.length).clearContent();
  }
  return { ok: true };
}

function authorizeReceiptDrive() {
  getOrCreateImageFolder_();
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // シートの並び順が変わっても家計簿のシートを見失わないように、IDを覚えておく
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('EXPENSE_SHEET_ID');
  let sheet = ss.getSheets().find(s => String(s.getSheetId()) === savedId);
  if (!sheet) {
    sheet = ss.getSheets().find(s => ![SHOPPING_SHEET, PLAN_SHEET].includes(s.getName()));
    props.setProperty('EXPENSE_SHEET_ID', String(sheet.getSheetId()));
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
  } else if (sheet.getLastColumn() < HEADERS.length) {
    const lastColumn = sheet.getLastColumn();
    const existingHeaders = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(String);
    const missingHeaders = HEADERS.filter(header => !existingHeaders.includes(header));
    if (missingHeaders.length) {
      sheet.getRange(1, lastColumn + 1, 1, missingHeaders.length).setValues([missingHeaders]);
    }
  }
  return sheet;
}

function getOrCreateImageFolder_() {
  const folders = DriveApp.getFoldersByName(FOLDER_NAME);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(FOLDER_NAME);
}

function saveImageToDrive_(base64DataUrl, filename) {
  if (!base64DataUrl || !base64DataUrl.startsWith('data:image/')) return '';
  const parts = base64DataUrl.split(',');
  const mimeMatch = parts[0].match(/data:(.*?);base64/);
  const mimeType = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  const bytes = Utilities.base64Decode(parts[1]);
  const blob = Utilities.newBlob(bytes, mimeType, filename || ('receipt_' + Date.now() + '.jpg'));

  const folder = getOrCreateImageFolder_();
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/uc?export=view&id=' + file.getId();
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatToday_() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
}

function getPurchaseDateSortKey_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, 'Asia/Tokyo', 'yyyy-MM-dd');
  }
  const text = String(value || '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(text)) return text;
  const date = new Date(text);
  return isNaN(date.getTime())
    ? ''
    : Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy-MM-dd');
}

function getCreatedAtSortKey_(value) {
  return value instanceof Date ? value.toISOString() : String(value || '');
}

// 合言葉の設定前に使っていた読み取り方法。合言葉を設定すると使えなくなる
function doGet(e) {
  try {
    checkPassphrase_('');
    return listExpenses_();
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function listExpenses_() {
  try {
    const sheet = getSheet_();
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) {
      return jsonResponse_({ ok: true, items: [] });
    }
    const headers = values[0];
    const items = values.slice(1)
      .filter(row => row[0] !== '')
      .map(row => {
        const obj = {};
        headers.forEach((h, i) => {
          obj[h] = row[i];
        });
        if (obj.husbandRatio === '' || obj.husbandRatio === undefined || isNaN(Number(obj.husbandRatio))) {
          obj.husbandRatio = 75;
        } else {
          obj.husbandRatio = Number(obj.husbandRatio);
        }
        // Dateオブジェクトで返る場合も文字列化
        if (obj.settledAt instanceof Date) {
          obj.settledAt = Utilities.formatDate(obj.settledAt, 'Asia/Tokyo', 'yyyy-MM-dd');
        } else {
          obj.settledAt = obj.settledAt ? String(obj.settledAt) : '';
        }
        return obj;
      });
    items.sort((a, b) => {
      const dateOrder = getPurchaseDateSortKey_(b.date)
        .localeCompare(getPurchaseDateSortKey_(a.date));
      if (dateOrder !== 0) return dateOrder;
      return getCreatedAtSortKey_(b.createdAt)
        .localeCompare(getCreatedAtSortKey_(a.createdAt));
    });
    return jsonResponse_({ ok: true, items: items });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  let lock = null;
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action || 'add';
    checkPassphrase_(payload.passphrase);

    // ふたりが同時に操作しても行がずれないように、1件ずつ処理する
    lock = LockService.getScriptLock();
    lock.waitLock(20000);

    if (action === 'list') return listExpenses_();
    if (['home', 'shoppingAdd', 'shoppingRemove', 'planSave'].includes(action)) {
      requirePassphraseConfigured_();
      if (action === 'shoppingAdd') return jsonResponse_(addShopping_(payload));
      if (action === 'shoppingRemove') return jsonResponse_(removeShopping_(payload));
      if (action === 'planSave') return jsonResponse_(savePlan_(payload));
      return jsonResponse_({ ok: true, shopping: readShopping_(), plan: readPlan_() });
    }

    const sheet = getSheet_();

    if (action === 'add') {
      const data = payload.item || payload;
      const id = data.id || String(Date.now());
      const date = data.date || '';
      const store = data.store || '';
      const amount = Number(data.amount) || 0;
      const category = data.category || '食費';
      const payer = data.payer || '夫';

      const rawRatio = Number(data.husbandRatio);
      const husbandRatio = (data.husbandRatio !== '' && data.husbandRatio !== undefined && !isNaN(rawRatio))
        ? Math.min(100, Math.max(0, rawRatio))
        : 75;

      let imageUrl = data.imageUrl || '';
      if (data.imageBase64) {
        const savedUrl = saveImageToDrive_(
          data.imageBase64,
          (date || 'receipt') + '_' + id + '.jpg'
        );
        if (savedUrl) imageUrl = savedUrl;
      }

      const itemsStr = typeof data.items === 'string'
        ? data.items
        : JSON.stringify(data.items || []);

      const createdAt = data.createdAt || new Date().toISOString();
      const settledAt = data.settledAt ? String(data.settledAt) : '';

      sheet.appendRow([
        id,
        date,
        store,
        amount,
        category,
        payer,
        husbandRatio,
        imageUrl,
        itemsStr,
        createdAt,
        settledAt,
        data.mainItem || ''
      ]);

      return jsonResponse_({
        ok: true,
        id: id,
        husbandRatio: husbandRatio,
        imageUrl: imageUrl,
        settledAt: settledAt,
        mainItem: data.mainItem || ''
      });
    }

    if (action === 'update') {
      const id = String(payload.id || '');
      if (!id) throw new Error('更新対象のidが指定されていません');

      const values = sheet.getDataRange().getValues();
      const headers = values[0].map(String);
      const idCol = headers.indexOf('id');
      const imageCol = headers.indexOf('imageUrl');
      if (idCol < 0 || imageCol < 0) {
        throw new Error('id列またはimageUrl列が見つかりません');
      }

      const rowIndex = values.findIndex((row, index) =>
        index > 0 && String(row[idCol]) === id
      );
      if (rowIndex < 0) {
        return jsonResponse_({ ok: false, error: 'Not found' });
      }

      const updatedRow = values[rowIndex].slice();
      const setColumn = (name, value) => {
        const col = headers.indexOf(name);
        if (col < 0) throw new Error('列が見つかりません: ' + name);
        updatedRow[col] = value;
      };

      const date = payload.date || '';
      const rawRatio = Number(payload.husbandRatio);
      const husbandRatio =
        payload.husbandRatio !== '' &&
        payload.husbandRatio !== undefined &&
        !isNaN(rawRatio)
          ? Math.min(100, Math.max(0, rawRatio))
          : 75;

      let imageUrl = String(payload.imageUrl || updatedRow[imageCol] || '');
      if (payload.imageBase64) {
        const savedUrl = saveImageToDrive_(
          payload.imageBase64,
          (date || 'receipt') + '_' + id + '.jpg'
        );
        if (savedUrl) imageUrl = savedUrl;
      }

      const itemsStr = typeof payload.items === 'string'
        ? payload.items
        : JSON.stringify(payload.items || []);

      setColumn('date', date);
      setColumn('store', payload.store || '');
      setColumn('amount', Number(payload.amount) || 0);
      setColumn('category', payload.category || '食費');
      setColumn('payer', payload.payer || '夫');
      setColumn('husbandRatio', husbandRatio);
      setColumn('imageUrl', imageUrl);
      setColumn('items', itemsStr);
      setColumn('mainItem', payload.mainItem || '');

      sheet.getRange(rowIndex + 1, 1, 1, headers.length).setValues([updatedRow]);
      return jsonResponse_({ ok: true, id: id, imageUrl: imageUrl, mainItem: payload.mainItem || '' });
    }

    if (action === 'getImage') {
      const id = String(payload.id || '');
      if (!id) throw new Error('画像を取得する明細idが指定されていません');

      const values = sheet.getDataRange().getValues();
      const headers = values[0].map(String);
      const idCol = headers.indexOf('id');
      const imageCol = headers.indexOf('imageUrl');
      if (idCol < 0 || imageCol < 0) {
        throw new Error('id列またはimageUrl列が見つかりません');
      }

      const row = values.find((value, index) => index > 0 && String(value[idCol]) === id);
      if (!row || !row[imageCol]) {
        throw new Error('この明細に登録済み画像がありません');
      }

      const fileIdMatch = String(row[imageCol]).match(/(?:[?&]id=|\/d\/)([a-zA-Z0-9_-]+)/);
      if (!fileIdMatch) throw new Error('登録済み画像のGoogle Drive URLを読み取れません');
      const blob = DriveApp.getFileById(fileIdMatch[1]).getBlob();
      const mimeType = blob.getContentType();
      if (!mimeType || !mimeType.startsWith('image/')) {
        throw new Error('登録済みファイルが画像ではありません');
      }

      return jsonResponse_({
        ok: true,
        imageBase64: 'data:' + mimeType + ';base64,' + Utilities.base64Encode(blob.getBytes())
      });
    }

    if (action === 'settle' || action === 'unsettle') {
      const targetIds = Array.isArray(payload.ids)
        ? payload.ids.map(String)
        : [String(payload.id)];
      const settledDate = action === 'settle'
        ? (payload.settledAt || formatToday_())
        : '';

      const values = sheet.getDataRange().getValues();
      const headers = values[0];
      const settledColIdx = headers.indexOf('settledAt') >= 0 ? headers.indexOf('settledAt') : 10;
      let updatedCount = 0;

      for (let i = 1; i < values.length; i++) {
        if (targetIds.includes(String(values[i][0]))) {
          sheet.getRange(i + 1, settledColIdx + 1).setValue(settledDate);
          updatedCount++;
        }
      }
      return jsonResponse_({ ok: true, updatedCount: updatedCount, settledAt: settledDate });
    }

    if (action === 'delete') {
      const targetId = String(payload.id);
      const values = sheet.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === targetId) {
          sheet.deleteRow(i + 1);
          return jsonResponse_({ ok: true, deleted: targetId });
        }
      }
      return jsonResponse_({ ok: false, error: 'Not found' });
    }

    return jsonResponse_({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  } finally {
    if (lock) {
      SpreadsheetApp.flush();
      lock.releaseLock();
    }
  }
}
