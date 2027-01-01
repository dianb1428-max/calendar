/**
 * @OnlyCurrentDoc
 *
 * 普泉精舍 2027 線上行事曆：後端程式
 * 版本：v1.0（2027-01-01）
 *
 * 用途：讀取本試算表「活動」工作表，提供給網頁 Index.html 顯示，並把網頁上的狀態修改寫回。
 * 安裝：在試算表選「擴充功能 > Apps Script」，把本檔貼到 Code.gs（程式碼.gs）。
 * 權限：@OnlyCurrentDoc 讓程式只能存取這一份試算表，不能讀取雲端硬碟的其他檔案。
 */

/* ---------- 設定 ---------- */
const str工作表名稱 = '活動';
const str時區 = 'Asia/Taipei';
const arr類別清單 = ['中台活動', '中台培訓', '精舍活動', '精舍課程'];
const arr狀態清單 = ['', '已結束', '未結束', '已取消']; // 空白代表依日期自動判斷
const arr必要欄位 = ['編號', '開始日期', '結束日期', '類別', '日曆簡稱', '正式名稱', '狀態', '備註'];

/* ---------- 網頁入口 ----------
 * 以下三個函式由 Google 或網頁直接呼叫，因此使用英文名稱，以確保能被正確辨識。 */

/** v1.0 開啟網址時回傳行事曆網頁。 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('2027 行事曆｜普泉精舍')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** v1.0 網頁呼叫：取得全部活動。回傳 JSON 文字，避免日期與布林值在傳輸時變形。 */
function apiGetData() {
  return JSON.stringify(取得行事曆資料_());
}

/** v1.0 網頁呼叫：修改一筆活動的狀態，完成後回傳最新的全部活動。 */
function apiSetStatus(str編號, str新狀態) {
  更新活動狀態_(String(str編號), String(str新狀態));
  return JSON.stringify(取得行事曆資料_());
}

/* ---------- 資料處理 ---------- */

/**
 * v1.0 讀取「活動」工作表並逐列檢查。
 * 格式有誤的列不會中斷程式，而是收進「問題」清單，由網頁提示使用者修正。
 */
function 取得行事曆資料_() {
  const obj試算表 = SpreadsheetApp.getActiveSpreadsheet();
  const obj工作表 = 取得活動工作表_(obj試算表);
  補上缺少的編號_(obj工作表);

  const arr全部 = obj工作表.getDataRange().getValues();
  const obj欄位 = 建立欄位索引_(arr全部[0]);
  const str試算表時區 = obj試算表.getSpreadsheetTimeZone();
  const arr活動 = [];
  const arr問題 = [];

  for (let int列 = 1; int列 < arr全部.length; int列++) {
    const arr列 = arr全部[int列];
    const 取文字 = (str欄名) => String(arr列[obj欄位[str欄名]]).trim();
    const str正式名稱 = 取文字('正式名稱') || 取文字('日曆簡稱');
    const any開始 = arr列[obj欄位['開始日期']];
    const any結束 = arr列[obj欄位['結束日期']];

    // 整列沒有名稱也沒有日期，視為空白列
    if (!str正式名稱 && any開始 === '' && any結束 === '') continue;

    const str列標示 = '第 ' + (int列 + 1) + ' 列「' + (str正式名稱 || '未命名') + '」：';
    const str開始 = 轉為日期文字_(any開始, str試算表時區);
    const str結束 = any結束 === '' ? str開始 : 轉為日期文字_(any結束, str試算表時區);
    const str類別 = 取文字('類別');
    const str狀態 = 取文字('狀態');

    if (!str正式名稱) { arr問題.push(str列標示 + '沒有填寫名稱，未顯示。'); continue; }
    if (!str開始) { arr問題.push(str列標示 + '開始日期空白或格式有誤，未顯示。'); continue; }
    if (!str結束) { arr問題.push(str列標示 + '結束日期格式有誤，未顯示。'); continue; }
    if (str結束 < str開始) { arr問題.push(str列標示 + '結束日期早於開始日期，未顯示。'); continue; }
    if (arr類別清單.indexOf(str類別) < 0) { arr問題.push(str列標示 + '類別不在清單內，未顯示。'); continue; }
    if (arr狀態清單.indexOf(str狀態) < 0) arr問題.push(str列標示 + '狀態不在清單內，暫時依日期判斷。');

    arr活動.push({
      編號: 取文字('編號'),
      開始: str開始,
      結束: str結束,
      類別: str類別,
      簡稱: 取文字('日曆簡稱') || str正式名稱,
      名稱: str正式名稱,
      狀態: arr狀態清單.indexOf(str狀態) < 0 ? '' : str狀態,
      備註: 取文字('備註')
    });
  }

  return { 活動: arr活動, 問題: arr問題, 試算表網址: obj試算表.getUrl() };
}

/**
 * v1.0 把新狀態寫回試算表。
 * 依「編號」尋找，不依列號，所以試算表排序或插入列之後仍會改到正確的活動。
 */
function 更新活動狀態_(str編號, str新狀態) {
  if (arr狀態清單.indexOf(str新狀態) < 0) throw new Error('不支援的狀態：' + str新狀態);

  const obj鎖 = LockService.getScriptLock();
  if (!obj鎖.tryLock(10000)) throw new Error('試算表正在更新，請稍後再試一次。');
  try {
    const obj工作表 = 取得活動工作表_(SpreadsheetApp.getActiveSpreadsheet());
    const arr全部 = obj工作表.getDataRange().getValues();
    const obj欄位 = 建立欄位索引_(arr全部[0]);
    const int位置 = arr全部.findIndex((arr列, int列) =>
      int列 > 0 && String(arr列[obj欄位['編號']]).trim() === str編號);
    if (int位置 < 0) throw new Error('找不到這筆活動，可能已從試算表刪除，請重新載入。');
    obj工作表.getRange(int位置 + 1, obj欄位['狀態'] + 1).setValue(str新狀態);
    SpreadsheetApp.flush(); // 立即寫入，讓接著的讀取拿到新值
  } finally {
    obj鎖.releaseLock();
  }
}

/**
 * v1.0 為新增的活動編號，並修正複製列所造成的重複編號（保留第一筆，後面的重編）。
 */
function 補上缺少的編號_(obj工作表) {
  const arr待補 = 找出待編號的列_(obj工作表.getDataRange().getValues());
  if (arr待補.length === 0) return;

  const obj鎖 = LockService.getScriptLock();
  if (!obj鎖.tryLock(10000)) throw new Error('試算表正在更新，請稍後再試一次。');
  try {
    // 取得鎖之後重讀一次，避免兩個視窗同時編出相同號碼
    const arr全部 = obj工作表.getDataRange().getValues();
    const int編號欄 = 建立欄位索引_(arr全部[0])['編號'];
    let int最大號 = arr全部.slice(1).reduce((int目前, arr列) => {
      const arr符合 = String(arr列[int編號欄]).trim().match(/^A(\d+)$/);
      return arr符合 ? Math.max(int目前, Number(arr符合[1])) : int目前;
    }, 0);
    找出待編號的列_(arr全部).forEach((int列) => {
      int最大號++;
      obj工作表.getRange(int列 + 1, int編號欄 + 1).setValue('A' + String(int最大號).padStart(3, '0'));
    });
    SpreadsheetApp.flush();
  } finally {
    obj鎖.releaseLock();
  }
}

/** v1.0 找出有內容但沒有編號，或編號與前面重複的列（回傳陣列位置）。 */
function 找出待編號的列_(arr全部) {
  const obj欄位 = 建立欄位索引_(arr全部[0]);
  const set已用 = new Set();
  const arr結果 = [];
  for (let int列 = 1; int列 < arr全部.length; int列++) {
    const arr列 = arr全部[int列];
    const bool有內容 = ['開始日期', '日曆簡稱', '正式名稱'].some((str欄) => arr列[obj欄位[str欄]] !== '');
    if (!bool有內容) continue;
    const str編號 = String(arr列[obj欄位['編號']]).trim();
    if (!str編號 || set已用.has(str編號)) arr結果.push(int列);
    else set已用.add(str編號);
  }
  return arr結果;
}

/* ---------- 共用工具 ---------- */

/** v1.0 取得活動工作表，找不到時用中文說明原因。 */
function 取得活動工作表_(obj試算表) {
  const obj工作表 = obj試算表.getSheetByName(str工作表名稱);
  if (!obj工作表) throw new Error('找不到名為「' + str工作表名稱 + '」的工作表，請確認名稱沒有被改過。');
  return obj工作表;
}

/** v1.0 依標題列建立「欄名 → 位置」對照，欄位順序調動後仍可運作。 */
function 建立欄位索引_(arr標題) {
  const obj欄位 = {};
  arr標題.forEach((any標題, int欄) => { obj欄位[String(any標題).trim()] = int欄; });
  const arr缺少 = arr必要欄位.filter((str欄) => !(str欄 in obj欄位));
  if (arr缺少.length) throw new Error('「活動」工作表缺少欄位：' + arr缺少.join('、'));
  return obj欄位;
}

/** v1.0 把日期儲存格或 2027/3/14 這類文字轉為 2027-03-14；無法辨識時回傳空字串。 */
function 轉為日期文字_(any值, str試算表時區) {
  if (Object.prototype.toString.call(any值) === '[object Date]') {
    return isNaN(any值.getTime()) ? '' : Utilities.formatDate(any值, str試算表時區 || str時區, 'yyyy-MM-dd');
  }
  const arr符合 = String(any值).trim().match(/^(\d{4})[\/\-.](\d{1,2})[\/\-.](\d{1,2})$/);
  if (!arr符合) return '';
  const int年 = Number(arr符合[1]), int月 = Number(arr符合[2]), int日 = Number(arr符合[3]);
  const dat檢查 = new Date(Date.UTC(int年, int月 - 1, int日));
  // 排除 2/30 這類不存在的日期
  if (dat檢查.getUTCMonth() !== int月 - 1 || dat檢查.getUTCDate() !== int日) return '';
  return dat檢查.toISOString().slice(0, 10);
}
