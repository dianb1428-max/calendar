/**
 * @OnlyCurrentDoc
 *
 * 普泉精舍 2027 線上行事曆：後端程式
 * 版本：v1.3（2027-01-02：可在網頁新增、修改、刪除「私人行程」）
 *
 * 用途：讀取本試算表「活動」「法師班表」「調班」「待辦」工作表，提供給網頁 Index.html 顯示，並把網頁上的狀態修改寫回。
 * 安裝：在試算表選「擴充功能 > Apps Script」，把本檔貼到 Code.gs（程式碼.gs）。
 * 權限：@OnlyCurrentDoc 讓程式只能存取這一份試算表，不能讀取雲端硬碟的其他檔案。
 */

/* ---------- 設定 ---------- */
const str工作表名稱 = '活動';
const str時區 = 'Asia/Taipei';
const arr類別清單 = ['中台活動', '中台培訓', '精舍活動', '精舍課程', '私人行程'];
const arr狀態清單 = ['', '已結束', '未結束', '已取消']; // 空白代表依日期自動判斷
const str班表名稱 = '法師班表';
const str調班名稱 = '調班';
const arr班表欄位 = ['生效日', '結束日', '時間', '工作', '簡稱', '每天', '一', '二', '三', '四', '五', '六', '日', '隨堂顯示', '備註'];
const arr調班欄位 = ['日期', '結束日期', '班別', '原法師', '改由', '備註'];
const str待辦名稱 = '待辦';
const arr待辦欄位 = ['編號', '日期', '內容', '完成'];
const int待辦字數上限 = 500;
const str私人類別 = '私人行程'; // 網頁上只有這個類別可以新增、修改內容或刪除
const arr隨堂顯示清單 = ['', '有課才顯示', '依班表顯示'];
const arr必要欄位 = ['編號', '開始日期', '結束日期', '類別', '日曆簡稱', '正式名稱', '狀態', '備註'];

/* ---------- 網頁入口 ----------
 * 以下七個函式由 Google 或網頁直接呼叫，因此使用英文名稱，以確保能被正確辨識。 */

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

/** v1.0 網頁呼叫：新增或修改一筆待辦。同一編號重複送出時只會留下一筆。 */
function apiSaveTodo(str編號, str日期, str內容, bool完成) {
  儲存待辦_(String(str編號), String(str日期), String(str內容), bool完成 === true);
  return 'OK';
}

/** v1.0 網頁呼叫：刪除一筆待辦。已經不存在時視為完成。 */
function apiDeleteTodo(str編號) {
  刪除待辦_(String(str編號));
  return 'OK';
}

/** v1.0 網頁呼叫：新增或修改一筆私人行程，完成後回傳最新資料。同一編號重複送出時只會留下一筆。 */
function apiSavePrivate(str編號, str行程) {
  儲存私人行程_(String(str編號), JSON.parse(String(str行程)));
  return JSON.stringify(取得行事曆資料_());
}

/** v1.0 網頁呼叫：刪除一筆私人行程，完成後回傳最新資料。其他類別不會被刪除。 */
function apiDeletePrivate(str編號) {
  刪除私人行程_(String(str編號));
  return JSON.stringify(取得行事曆資料_());
}

/* ---------- 資料處理 ---------- */

/**
 * v1.1 讀取「活動」工作表並逐列檢查，再附上法師班表。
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

  const obj班表 = 取得班表_(obj試算表, str試算表時區, arr問題);
  const arr待辦 = 取得待辦_(obj試算表, str試算表時區, arr問題);
  return { 活動: arr活動, 班表: obj班表, 待辦: arr待辦, 問題: arr問題, 試算表網址: obj試算表.getUrl(), 可編輯私人行程: true };
}

/* ---------- 法師班表 ---------- */

/**
 * v1.0 讀取「法師班表」與「調班」。
 * 沒有「法師班表」工作表，或班表讀取失敗時，活動仍照常顯示，只在「問題」中說明。
 */
function 取得班表_(obj試算表, str試算表時區, arr問題) {
  const obj班表頁 = obj試算表.getSheetByName(str班表名稱);
  if (!obj班表頁) return null;
  try {
    const arr全部 = obj班表頁.getDataRange().getValues();
    // 第一列可指定月曆格子上要顯示哪位法師的班；留空就不顯示
    const arr首列 = arr全部[0].map((any值) => String(any值).trim()).filter((str值) => str值);
    const str顯示法師 = arr首列[0] === '月曆上顯示誰的班' ? (arr首列[1] || '') : '';
    return {
      顯示法師: str顯示法師,
      班次: 讀取班次_(arr全部, str試算表時區, arr問題),
      調班: 讀取調班_(obj試算表.getSheetByName(str調班名稱), str試算表時區, arr問題)
    };
  } catch (err) {
    arr問題.push('法師班表無法讀取，暫時不顯示：' + err.message);
    return null;
  }
}

/** v1.0 逐列讀取班次。一列是一個班，七天的負責法師放在「一」到「日」欄。 */
function 讀取班次_(arr全部, str試算表時區, arr問題) {
  const { int標題列, obj欄位 } = 尋找標題列_(arr全部, arr班表欄位, str班表名稱);
  const arr班次 = [];
  for (let int列 = int標題列 + 1; int列 < arr全部.length; int列++) {
    const arr列 = arr全部[int列];
    const 取文字 = (str欄名) => String(arr列[obj欄位[str欄名]]).trim();
    if (arr列.every((any值) => String(any值).trim() === '')) continue;

    const str列標示 = '「' + str班表名稱 + '」第 ' + (int列 + 1) + ' 列：';
    const str生效 = 轉為日期文字_(arr列[obj欄位['生效日']], str試算表時區);
    const str結束 = 轉為日期文字_(arr列[obj欄位['結束日']], str試算表時區);
    const str隨堂顯示 = 取文字('隨堂顯示');
    if (!str生效 || !str結束) { arr問題.push(str列標示 + '生效日或結束日空白或格式有誤，未顯示。'); continue; }
    if (str結束 < str生效) { arr問題.push(str列標示 + '結束日早於生效日，未顯示。'); continue; }
    if (!取文字('工作') || !取文字('簡稱')) { arr問題.push(str列標示 + '工作或簡稱沒有填寫，未顯示。'); continue; }
    if (arr隨堂顯示清單.indexOf(str隨堂顯示) < 0) arr問題.push(str列標示 + '隨堂顯示不在清單內，暫時依班表顯示。');

    arr班次.push({
      生效: str生效,
      結束: str結束,
      時間: 取文字('時間'),
      工作: 取文字('工作'),
      簡稱: 取文字('簡稱'),
      每天: 取文字('每天'),
      七天: ['日', '一', '二', '三', '四', '五', '六'].map(取文字), // 順序與網頁的星期編號相同，0 是星期日
      有課才顯示: str隨堂顯示 === '有課才顯示',
      依班表: str隨堂顯示 === '依班表顯示',
      備註: 取文字('備註')
    });
  }
  return arr班次;
}

/** v1.0 逐列讀取調班：在指定日期把「原法師」換成「改由」。班別留空代表當天全部的班。 */
function 讀取調班_(obj調班頁, str試算表時區, arr問題) {
  if (!obj調班頁) return [];
  const arr全部 = obj調班頁.getDataRange().getValues();
  const { int標題列, obj欄位 } = 尋找標題列_(arr全部, arr調班欄位, str調班名稱);
  const arr調班 = [];
  for (let int列 = int標題列 + 1; int列 < arr全部.length; int列++) {
    const arr列 = arr全部[int列];
    const 取文字 = (str欄名) => String(arr列[obj欄位[str欄名]]).trim();
    if (arr列.every((any值) => String(any值).trim() === '')) continue;

    const str列標示 = '「' + str調班名稱 + '」第 ' + (int列 + 1) + ' 列：';
    const str開始 = 轉為日期文字_(arr列[obj欄位['日期']], str試算表時區);
    const any結束 = arr列[obj欄位['結束日期']];
    const str結束 = any結束 === '' ? str開始 : 轉為日期文字_(any結束, str試算表時區);
    if (!str開始 || !str結束) { arr問題.push(str列標示 + '日期空白或格式有誤，沒有套用。'); continue; }
    if (str結束 < str開始) { arr問題.push(str列標示 + '結束日期早於日期，沒有套用。'); continue; }
    if (!取文字('原法師') || !取文字('改由')) { arr問題.push(str列標示 + '原法師或改由沒有填寫，沒有套用。'); continue; }

    arr調班.push({
      列標示: str列標示, 開始: str開始, 結束: str結束, 班別: 取文字('班別'),
      原法師: 取文字('原法師'), 改由: 取文字('改由'), 備註: 取文字('備註')
    });
  }
  return arr調班;
}

/** v1.0 找出含有全部必要欄名的標題列，標題上方可以放說明文字。 */
function 尋找標題列_(arr全部, arr欄名, str頁名) {
  const int標題列 = arr全部.findIndex((arr列) => {
    const arr文字 = arr列.map((any值) => String(any值).trim());
    return arr欄名.every((str欄) => arr文字.indexOf(str欄) >= 0);
  });
  if (int標題列 < 0) throw new Error('「' + str頁名 + '」找不到完整的標題列，需要的欄位：' + arr欄名.join('、'));
  const obj欄位 = {};
  arr全部[int標題列].forEach((any標題, int欄) => { obj欄位[String(any標題).trim()] = int欄; });
  return { int標題列: int標題列, obj欄位: obj欄位 };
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

/* ---------- 私人行程 ---------- */

/**
 * v1.0 依編號新增或修改「活動」工作表中的私人行程。
 * 時間寫在日曆簡稱的開頭，例如「14:00 拜訪」。狀態欄不在這裡修改。
 */
function 儲存私人行程_(str編號, obj行程) {
  const 整理 = (any值) => String(any值 === undefined || any值 === null ? '' : any值).replace(/\s+/g, ' ').trim();
  const str名稱 = 整理(obj行程.名稱), str時間 = 整理(obj行程.時間), str備註 = 整理(obj行程.備註);
  const str開始 = 整理(obj行程.開始), str結束 = 整理(obj行程.結束) || str開始;
  if (!/^[AP][\w-]{1,60}$/.test(str編號)) throw new Error('行程編號格式有誤，請重新載入。');
  if (!str名稱) throw new Error('請填寫行程名稱。');
  if (str名稱.length > 100) throw new Error('行程名稱請勿超過 100 個字。');
  if (str備註.length > 500) throw new Error('備註請勿超過 500 個字。');
  if (str時間 && !/^([01]\d|2[0-3]):[0-5]\d$/.test(str時間)) throw new Error('開始時間格式有誤。');
  if (轉為日期文字_(str開始, str時區) !== str開始 || 轉為日期文字_(str結束, str時區) !== str結束) throw new Error('日期格式有誤。');
  if (str結束 < str開始) throw new Error('結束日期不能早於開始日期。');
  const str簡稱 = (str時間 ? str時間 + ' ' : '') + str名稱;

  鎖定後執行_(() => {
    const obj試算表 = SpreadsheetApp.getActiveSpreadsheet();
    const obj工作表 = 取得活動工作表_(obj試算表);
    const arr全部 = obj工作表.getDataRange().getValues();
    const obj欄位 = 建立欄位索引_(arr全部[0]);
    const str試算表時區 = obj試算表.getSpreadsheetTimeZone();
    const 轉日期 = (str日) => Utilities.parseDate(str日, str試算表時區, 'yyyy-MM-dd');
    const 轉文字 = (str) => (str ? "'" + str : ''); // 開頭的單引號讓試算表一律當成文字，不會變成公式或日期
    const int位置 = 尋找私人行程列_(arr全部, obj欄位, str編號);
    const obj新值 = { 開始日期: 轉日期(str開始), 結束日期: 轉日期(str結束), 備註: 轉文字(str備註) };

    if (int位置 < 0) {
      if (!/^P/.test(str編號)) throw new Error('找不到這筆行程，可能已從試算表刪除，請重新載入。');
      Object.assign(obj新值, { 編號: str編號, 類別: str私人類別, 日曆簡稱: 轉文字(str簡稱), 正式名稱: 轉文字(str簡稱), 資料來源: '網頁新增' });
      const arr新列 = arr全部[0].map((any標題) => { const str欄 = String(any標題).trim(); return str欄 in obj新值 ? obj新值[str欄] : ''; });
      obj工作表.appendRow(arr新列);
      const int新列 = obj工作表.getLastRow();
      // 日期的顯示格式比照第一筆活動
      if (int新列 > 2) ['開始日期', '結束日期'].forEach((str欄) => {
        const int欄 = obj欄位[str欄] + 1;
        obj工作表.getRange(int新列, int欄).setNumberFormat(obj工作表.getRange(2, int欄).getNumberFormat());
      });
    } else {
      // 名稱與時間沒有改動時，保留試算表中較完整的正式名稱
      if (String(arr全部[int位置][obj欄位['日曆簡稱']]).trim() !== str簡稱) {
        obj新值['日曆簡稱'] = 轉文字(str簡稱);
        obj新值['正式名稱'] = 轉文字(str簡稱);
      }
      Object.keys(obj新值).forEach((str欄) => obj工作表.getRange(int位置 + 1, obj欄位[str欄] + 1).setValue(obj新值[str欄]));
    }
  });
}

/** v1.0 依編號刪除整列。已經不存在時視為完成。 */
function 刪除私人行程_(str編號) {
  鎖定後執行_(() => {
    const obj工作表 = 取得活動工作表_(SpreadsheetApp.getActiveSpreadsheet());
    const arr全部 = obj工作表.getDataRange().getValues();
    const int位置 = 尋找私人行程列_(arr全部, 建立欄位索引_(arr全部[0]), str編號);
    if (int位置 > 0) obj工作表.deleteRow(int位置 + 1);
  });
}

/** v1.0 依編號找列。找到的若不是私人行程就中止，避免從網頁改到或刪到中台、精舍的活動。 */
function 尋找私人行程列_(arr全部, obj欄位, str編號) {
  if (!str編號) throw new Error('行程編號是空白的，請重新載入。');
  const int位置 = arr全部.findIndex((arr列, int列) => int列 > 0 && String(arr列[obj欄位['編號']]).trim() === str編號);
  if (int位置 > 0 && String(arr全部[int位置][obj欄位['類別']]).trim() !== str私人類別) {
    throw new Error('這筆不是私人行程，請到試算表修改。');
  }
  return int位置;
}

/* ---------- 待辦事項 ---------- */

/**
 * v1.0 讀取「待辦」工作表。
 * 沒有這個工作表，或讀取失敗時回傳 null，網頁就不顯示待辦功能，活動不受影響。
 */
function 取得待辦_(obj試算表, str試算表時區, arr問題) {
  const obj待辦頁 = obj試算表.getSheetByName(str待辦名稱);
  if (!obj待辦頁) return null;
  try {
    補上待辦編號_(obj待辦頁);
    const arr全部 = obj待辦頁.getDataRange().getValues();
    const arr顯示 = obj待辦頁.getDataRange().getDisplayValues(); // 內容取畫面上的文字，避免「1/5」這類文字變成日期
    const { int標題列, obj欄位 } = 尋找標題列_(arr全部, arr待辦欄位, str待辦名稱);
    const arr待辦 = [];
    for (let int列 = int標題列 + 1; int列 < arr全部.length; int列++) {
      const str內容 = String(arr顯示[int列][obj欄位['內容']]).trim();
      if (!str內容) continue;
      const str日期 = 轉為日期文字_(arr全部[int列][obj欄位['日期']], str試算表時區);
      if (!str日期) {
        arr問題.push('「' + str待辦名稱 + '」第 ' + (int列 + 1) + ' 列：日期空白或格式有誤，未顯示。');
        continue;
      }
      const any完成 = arr全部[int列][obj欄位['完成']];
      arr待辦.push({
        編號: String(arr全部[int列][obj欄位['編號']]).trim(),
        日期: str日期,
        內容: str內容,
        完成: any完成 === true || /^(true|是|完成|v|✓)$/i.test(String(any完成).trim())
      });
    }
    return arr待辦;
  } catch (err) {
    arr問題.push('待辦事項無法讀取，暫時不顯示：' + err.message);
    return null;
  }
}

/** v1.0 依編號新增或修改一列。 */
function 儲存待辦_(str編號, str日期, str內容, bool完成) {
  const str整理後 = str內容.replace(/\s+/g, ' ').trim();
  if (!/^T[\w-]{6,60}$/.test(str編號)) throw new Error('待辦編號格式有誤，請重新載入。');
  if (轉為日期文字_(str日期, str時區) !== str日期) throw new Error('待辦日期格式有誤。');
  if (!str整理後) throw new Error('待辦內容是空白的。');
  if (str整理後.length > int待辦字數上限) throw new Error('待辦內容請勿超過 ' + int待辦字數上限 + ' 個字。');

  鎖定後執行_(() => {
    const obj試算表 = SpreadsheetApp.getActiveSpreadsheet();
    const obj待辦頁 = 取得待辦工作表_(obj試算表);
    const arr全部 = obj待辦頁.getDataRange().getValues();
    const { obj欄位 } = 尋找標題列_(arr全部, arr待辦欄位, str待辦名稱);
    const arr新列 = arr全部[0].map(() => '');
    arr新列[obj欄位['編號']] = str編號;
    arr新列[obj欄位['日期']] = Utilities.parseDate(str日期, obj試算表.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
    arr新列[obj欄位['內容']] = "'" + str整理後; // 開頭的單引號讓試算表一律當成文字，不會變成公式或日期
    arr新列[obj欄位['完成']] = bool完成;

    const int位置 = 尋找待辦列_(arr全部, obj欄位, str編號);
    if (int位置 < 0) {
      obj待辦頁.appendRow(arr新列);
      obj待辦頁.getRange(obj待辦頁.getLastRow(), obj欄位['完成'] + 1).insertCheckboxes().setValue(bool完成);
    } else {
      // 逐格寫入，不動使用者自行加上的其他欄位
      arr待辦欄位.forEach((str欄) => obj待辦頁.getRange(int位置 + 1, obj欄位[str欄] + 1).setValue(arr新列[obj欄位[str欄]]));
    }
  });
}

/** v1.0 依編號刪除整列。 */
function 刪除待辦_(str編號) {
  鎖定後執行_(() => {
    const obj待辦頁 = 取得待辦工作表_(SpreadsheetApp.getActiveSpreadsheet());
    const arr全部 = obj待辦頁.getDataRange().getValues();
    const { obj欄位 } = 尋找標題列_(arr全部, arr待辦欄位, str待辦名稱);
    const int位置 = 尋找待辦列_(arr全部, obj欄位, str編號);
    if (int位置 >= 0) obj待辦頁.deleteRow(int位置 + 1);
  });
}

/** v1.0 直接在試算表新增的待辦沒有編號，讀取時補上；複製列造成的重複編號也會重編。 */
function 補上待辦編號_(obj待辦頁) {
  const 找出待補 = () => {
    const arr全部 = obj待辦頁.getDataRange().getValues();
    const { int標題列, obj欄位 } = 尋找標題列_(arr全部, arr待辦欄位, str待辦名稱);
    const set已用 = new Set();
    const arr待補 = [];
    for (let int列 = int標題列 + 1; int列 < arr全部.length; int列++) {
      if (String(arr全部[int列][obj欄位['內容']]).trim() === '') continue;
      const str編號 = String(arr全部[int列][obj欄位['編號']]).trim();
      if (!/^T[\w-]{6,60}$/.test(str編號) || set已用.has(str編號)) arr待補.push(int列);
      else set已用.add(str編號);
    }
    return { arr待補: arr待補, int編號欄: obj欄位['編號'] };
  };
  if (!找出待補().arr待補.length) return;
  鎖定後執行_(() => {
    const { arr待補, int編號欄 } = 找出待補(); // 取得鎖之後重讀一次
    arr待補.forEach((int列) => obj待辦頁.getRange(int列 + 1, int編號欄 + 1).setValue('T' + Utilities.getUuid()));
  });
}

function 尋找待辦列_(arr全部, obj欄位, str編號) {
  return arr全部.findIndex((arr列) => String(arr列[obj欄位['編號']]).trim() === str編號);
}
function 取得待辦工作表_(obj試算表) {
  const obj待辦頁 = obj試算表.getSheetByName(str待辦名稱);
  if (!obj待辦頁) throw new Error('找不到名為「' + str待辦名稱 + '」的工作表，請確認名稱沒有被改過。');
  return obj待辦頁;
}

/* ---------- 共用工具 ---------- */

/** v1.0 取得鎖之後才執行，避免電腦與手機同時寫入。 */
function 鎖定後執行_(fn工作) {
  const obj鎖 = LockService.getScriptLock();
  if (!obj鎖.tryLock(10000)) throw new Error('試算表正在更新，請稍後再試一次。');
  try {
    fn工作();
    SpreadsheetApp.flush();
  } finally {
    obj鎖.releaseLock();
  }
}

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
