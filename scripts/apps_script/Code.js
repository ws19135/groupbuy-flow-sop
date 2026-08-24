/**
 * 團購｜廠商開團資料表　建置／改版
 *
 * 第一次建表單：執行 buildVendorForm
 * 表單題目有改：執行 rebuildVendorForm（會丟掉舊表單、產生新連結；有真實回應時會自動中止）
 * 只想看連結：  執行 showFormLinks
 */

var MASTER_ID = 'PUT_YOUR_MASTER_SHEET_ID_HERE'; // 團購作業主檔
var FOLDER_ID = 'PUT_YOUR_DRIVE_FOLDER_ID_HERE';            // 放所有檔案的 Drive 資料夾
var FORM_TITLE = '團購｜廠商開團資料表';

var FORM_DESC = [
  '感謝您與我們的團購合作。',
  '請填寫以下資訊，我們會依據您提供的內容安排試用與開團時程。',
  '',
  '※ 一團填一次就好，不必每個品項都填一份。',
  '　 同一批寄樣、同一檔期開團的品項算同一團；只有試用或開團時間不同時才需要分開填。',
  '※「開團品項名稱」請填這一團的代表品名，之後所有時程與結算都會以這個名稱對應，送出後請勿更改。',
  '　 這一團若還有其他品項，請在「產品優點」那題一起說明。'
].join('\n');

// [題目, 型別, 必填, 說明, 選項]　型別：text / para / date / radio / checkbox
var QUESTIONS = [
  ['廠商／品牌名稱', 'text', true, '消費者認得的名字，例如「某某品牌」'],
  ['公司名稱（開立發票用）', 'text', true,
   '開立發票的公司全名，例如「某某股份有限公司」。若與品牌名稱相同，再填一次即可。'],
  ['聯絡人', 'text', true, ''],
  ['聯絡方式（電話／LINE／Email）', 'text', true, ''],
  ['廠商官網', 'text', false, ''],

  ['開團品項名稱', 'text', true,
   '這一團的代表品名。一團填一次就好，其他品項寫在下面的「產品優點」即可。送出後請勿更改。'],
  ['這次開團的形式', 'checkbox', true,
   '可複選。同一批寄樣、同一檔期開團的算同一團，不用分開填。',
   ['單一品項', '組合商品', '多品項（同一團）']],
  ['品項與價格明細', 'para', false,
   '這一團若不只一個品項，請列出各品項的品名／原價／團購價，也可以直接貼價目表連結。'],
  ['品項介紹連結', 'text', true, '商品頁、簡報或任何看得到完整資訊的連結'],
  ['產品優點（希望被提出的賣點）', 'para', true,
   '請條列 3–5 點。若這一團有多個品項，請一併說明哪幾個品項想特別被點出來、各自的特點，' +
   '或這個品牌整體的特色。\n' +
   '如果有檢驗報告、認證或原廠文件，也歡迎一併附上連結——' +
   '這些資料能幫助案主在介紹時把優點講得更具體、更有說服力，對消費者來說也更容易安心下單。'],
  ['團購合作模式', 'checkbox', false, '可複選',
   ['社群圖文一則', '限動兩則', '社群開團 10 天']],

  ['商品原價', 'text', true,
   '組合商品或多品項請填「合計市價」；若各品項價格不一，可填區間（例：590–1,280）。'],
  ['團購價', 'text', true,
   '組合商品請填組合價；多品項可填區間，細項請填在上面的「品項與價格明細」。'],
  ['分潤／合作％', 'text', true, ''],

  ['試用品可寄出日', 'date', true, '我們會抓寄送 7 天、試用 14 天來排時程'],
  ['是否需要回收試用品', 'radio', true, '', ['是', '否']],
  ['若需回收，回收方式與期限', 'para', false, '誰負擔運費、幾天內回收'],

  ['預計可開團時期', 'text', false, '例：9 月中之後皆可'],
  ['結單日期如何計算', 'para', true, '例：結團後 7 天內結單、以後台報表為準'],
  ['其他合作但書', 'para', false, '例：不可與其他通路同價、指定文案不可修改、需保留審稿權'],
  ['備註', 'para', false, '']
];


/**
 * 主要入口：跑這個就對了。
 * 沒表單 → 建；題目有變更 → 自動重建；已是最新 → 只印連結。
 */
function buildVendorForm() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('FORM_ID');

  if (!id) { createForm_(props); return; }

  var form;
  try {
    form = FormApp.openById(id);
  } catch (e) {
    log_('舊表單已不存在，改為重新建立。');
    props.deleteProperty('FORM_ID');
    createForm_(props);
    return;
  }

  if (sameQuestions_(form)) {
    log_('表單題目已是最新版（共 ' + QUESTIONS.length + ' 題），沒有需要更動的地方。');
    showFormLinks();
    return;
  }

  log_('偵測到題目與程式碼不一致 → 自動重建表單…');
  rebuildVendorForm();
}


/** 現行表單的題目是否與 QUESTIONS 完全一致 */
function sameQuestions_(form) {
  var now = form.getItems().map(function (it) { return it.getTitle(); }).join('␟');
  var want = QUESTIONS.map(function (q) { return q[0]; }).join('␟');
  return now === want;
}


/**
 * 題目改版（建議用這個）：就地改現有表單的題目，**網址不變**。
 * 會把回應分頁重接一份乾淨的（舊的改名封存）。有真實回應時會中止。
 */
function updateFormQuestions() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('FORM_ID');
  if (!id) { log_('還沒有表單，請先執行 buildVendorForm。'); return; }

  var ss = SpreadsheetApp.openById(MASTER_ID);
  var oldTab = findResponseSheet_(ss);
  if (oldTab && oldTab.getLastRow() > 1) {
    log_('⚠️ 回應分頁已有 ' + (oldTab.getLastRow() - 1) + ' 筆真實回應，為避免對不上已中止。');
    log_('　 請先備份並清空「' + oldTab.getName() + '」再執行一次。');
    return;
  }

  var form = FormApp.openById(id);
  form.setDescription(FORM_DESC);
  form.getItems().forEach(function (it) { form.deleteItem(it); });
  QUESTIONS.forEach(function (q) { addQuestion_(form, q); });

  // 題目換了，回應分頁要重接一份乾淨的
  try {
    form.removeDestination();
    if (oldTab) {
      try { ss.deleteSheet(oldTab); }
      catch (e) { oldTab.setName('zz_作廢_' + oldTab.getName()).hideSheet(); }
    }
  } catch (e) { log_('（重接回應分頁時：' + e.message + '）'); }
  form.setDestination(FormApp.DestinationType.SPREADSHEET, MASTER_ID);

  log_('✅ 題目已更新（共 ' + QUESTIONS.length + ' 題），**表單網址不變**。');
  log_('給廠商填的連結：' + form.getPublishedUrl());
  log_('請告訴 Claude 重跑一次 build_nx.py，把①接到新的回應分頁。');
}


/** 題目改版：丟掉舊表單重建（會產生新網址，非必要不要用） */
function rebuildVendorForm() {
  var props = PropertiesService.getScriptProperties();
  var oldId = props.getProperty('FORM_ID');
  var ss = SpreadsheetApp.openById(MASTER_ID);

  // 保護：已經有廠商填過就不重建
  var oldTab = findResponseSheet_(ss);
  if (oldTab && oldTab.getLastRow() > 1) {
    log_('⚠️ 回應分頁已有 ' + (oldTab.getLastRow() - 1) + ' 筆真實回應，為避免資料遺失已中止。');
    log_('　 若確定要重建，請先自行備份並清空「' + oldTab.getName() + '」分頁再執行一次。');
    return;
  }

  if (oldId) {
    try { DriveApp.getFileById(oldId).setTrashed(true); log_('舊表單已移到垃圾桶。'); }
    catch (e) { log_('（舊表單刪除失敗，不影響：' + e.message + '）'); }
    props.deleteProperty('FORM_ID');
  }
  if (oldTab) { ss.deleteSheet(oldTab); log_('舊回應分頁已刪除。'); }

  createForm_(props);
}


function createForm_(props) {
  var form = FormApp.create(FORM_TITLE);
  form.setDescription(FORM_DESC);
  form.setRequireLogin(false);        // 廠商是外部人士，一定要關掉網域限制
  form.setCollectEmail(false);
  form.setAllowResponseEdits(true);
  form.setLimitOneResponsePerUser(false);
  form.setConfirmationMessage(
    '已收到，謝謝您！我們會依您提供的寄出日安排試用與開團時程，若有需要確認的地方會再與您聯繫。');

  QUESTIONS.forEach(function (q) { addQuestion_(form, q); });

  var destNote;
  try {
    form.setDestination(FormApp.DestinationType.SPREADSHEET, MASTER_ID);
    destNote = '回應已連結到「團購作業主檔」。';
  } catch (e) {
    var ss2 = SpreadsheetApp.create('廠商表單回應');
    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss2.getId());
    moveTo_(ss2.getId());
    destNote = '⚠️ 無法直接連到作業主檔（' + e.message + '），已另建回應表：' + ss2.getUrl();
  }

  moveTo_(form.getId());
  props.setProperty('FORM_ID', form.getId());

  log_('✅ 表單建立完成（共 ' + QUESTIONS.length + ' 題）');
  log_(destNote);
  log_('給廠商填的連結：' + form.getPublishedUrl());
  log_('編輯表單：' + form.getEditUrl());
}


/** 依 QUESTIONS 的一列規格，加一題到表單 */
function addQuestion_(form, q) {
  var title = q[0], kind = q[1], required = q[2], help = q[3], opts = q[4];
  var item;
  if (kind === 'text') {
    item = form.addTextItem();
  } else if (kind === 'para') {
    item = form.addParagraphTextItem();
  } else if (kind === 'date') {
    item = form.addDateItem().setIncludesYear(true);
  } else if (kind === 'radio') {
    item = form.addMultipleChoiceItem().setChoiceValues(opts);
  } else if (kind === 'checkbox') {
    item = form.addCheckboxItem().setChoiceValues(opts).showOtherOption(true);
  }
  item.setTitle(title).setRequired(required);
  if (help) item.setHelpText(help);
}


function findResponseSheet_(ss) {
  var hit = null;
  ss.getSheets().forEach(function (sh) {
    var n = sh.getName();
    if (n.indexOf('表單回覆') === 0 || n.indexOf('表單回應') === 0 ||
        n.indexOf('Form Responses') === 0) hit = sh;
  });
  return hit;
}

function moveTo_(fileId) {
  try {
    DriveApp.getFileById(fileId).moveTo(DriveApp.getFolderById(FOLDER_ID));
  } catch (e) {
    log_('（搬資料夾失敗，不影響使用：' + e.message + '）');
  }
}

function log_(msg) { Logger.log(msg); console.log(msg); }


/* ============================================================
 *  自動收件：表單送出時，若是①沒有的品項就自動新增一列
 *  安裝：執行一次 installIntakeTrigger（之後永久生效）
 *  移除：執行 removeIntakeTrigger
 * ============================================================ */

var SHEET_VENDOR = '廠商開團資料';
var Q_ITEM = '開團品項名稱';     // 表單題目
var COL_ITEM = '開團品項';       // ①欄名

function installIntakeTrigger() {
  removeIntakeTrigger();
  ScriptApp.newTrigger('onVendorFormSubmit')
    .forSpreadsheet(MASTER_ID)
    .onFormSubmit()
    .create();
  log_('✅ 自動收件已啟用：之後廠商填新品項，①會自動長出一列。');
}

function removeIntakeTrigger() {
  var n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'onVendorFormSubmit') {
      ScriptApp.deleteTrigger(t); n++;
    }
  });
  if (n) log_('已移除 ' + n + ' 個舊觸發器。');
}

function onVendorFormSubmit(e) {
  try {
    var name = '';
    if (e && e.namedValues && e.namedValues[Q_ITEM]) {
      name = String(e.namedValues[Q_ITEM][0] || '').trim();
    }
    if (!name) { log_('表單沒有「' + Q_ITEM + '」，略過。'); return; }

    var sh = SpreadsheetApp.openById(MASTER_ID).getSheetByName(SHEET_VENDOR);
    var hdr = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    var cItem = hdr.indexOf(COL_ITEM) + 1;
    if (!cItem) { log_('①找不到「' + COL_ITEM + '」欄，略過。'); return; }
    var cDate = hdr.indexOf('登記日期') + 1;
    var cStat = hdr.indexOf('資料狀態') + 1;

    var last = sh.getMaxRows() - 1;
    var col = sh.getRange(2, cItem, last, 1).getValues()
                .map(function (r) { return String(r[0] || '').trim(); });

    if (col.indexOf(name) >= 0) {
      log_('「' + name + '」已在①，資料自動帶入，不新增列。');
      return;
    }
    var i = col.indexOf('');
    if (i < 0) {
      log_('⚠️ ①已經沒有空列可以放「' + name + '」，請先加列或清掉不用的品項。');
      return;
    }
    var row = i + 2;
    sh.getRange(row, cItem).setValue(name);
    if (cDate) sh.getRange(row, cDate).setValue(new Date());
    if (cStat) sh.getRange(row, cStat).setValue('待補資料');
    log_('✅ 新品項「' + name + '」已寫進①第 ' + row + ' 列。');
  } catch (err) {
    log_('onVendorFormSubmit 失敗：' + err.message);
  }
}


function showFormLinks() {
  var id = PropertiesService.getScriptProperties().getProperty('FORM_ID');
  if (!id) { log_('還沒建立表單，請先執行 buildVendorForm'); return; }
  var f = FormApp.openById(id);
  log_('給廠商填的連結：' + f.getPublishedUrl());
  log_('編輯表單：' + f.getEditUrl());
}
