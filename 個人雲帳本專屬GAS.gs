/**
 * 個人雲帳本 Google Apps Script 後端
 * - 自動雲端備份：只備份分類與系統設定
 * - 手動完整備份：備份設定與帳目，另保留時間戳歷史檔
 * - 帳目同步：逐筆版本檢查、變更 ID 冪等確認、刪除 tombstone、不物理刪除歷史列
 */
// PERSONAL_LEDGER_GAS_VERSION_20261229_02
var PERSONAL_LEDGER_GAS_VERSION = '2026.12.29.2';
var SHEET_NAME = '記帳明細';
var TARGET_FOLDER_ID = '1iUslGpNnAn4JiP8sITqBSTc5RWWU_pTf';
var SETTINGS_BACKUP_FILE_NAME = '個人雲帳本_設定檔最新備份.json';
var FULL_BACKUP_FILE_NAME = '個人雲帳本_完整備份最新.json';
var TRANSIT_HANDOFF_FOLDER_NAME = '個人雲帳本_電子票證交接';
var TRANSIT_HANDOFF_FILE_PREFIX = '交接_';

var BASE_HEADERS = ['系統ID', '日期', '類型', '大分類', '小分類', '轉出帳戶', '轉入帳戶', '金額', '備註'];
var META_HEADERS = ['最後更新時間', '建立時間', '版本', '刪除時間', '最後同步變更ID'];
var ALL_HEADERS = BASE_HEADERS.concat(META_HEADERS);

function doPost(e) {
  var output = { status: 'success', message: '' };
  var lock = null;
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error('沒有接收到資料');
    var data = JSON.parse(e.postData.contents);
    if (!data.action) throw new Error('缺少 action 參數');

    if (data.action === 'auto_backup') {
      // 自動備份刻意只保存 cats/sets，永遠不把帳目寫進這個檔案。
      var rawSettings = data.backupData || data.data;
      if (!rawSettings) throw new Error('後端沒有收到要備份的設定內容');
      if (typeof rawSettings === 'string') rawSettings = JSON.parse(rawSettings);
      if (!rawSettings || typeof rawSettings !== 'object' || (!rawSettings.cats && !rawSettings.sets)) {
        throw new Error('設定備份格式不正確');
      }
      var settingsOnly = {
        schemaVersion: 2,
        backupType: 'settings',
        backupCreatedAt: new Date().toISOString(),
        cats: rawSettings.cats || null,
        sets: rawSettings.sets || null
      };
      var settingsJson = JSON.stringify(settingsOnly);
      var settingsFolder = DriveApp.getFolderById(TARGET_FOLDER_ID);
      upsertNamedFile_(settingsFolder, SETTINGS_BACKUP_FILE_NAME, settingsJson);
      output.message = '設定備份成功';
      output.backupKind = 'settings';
    }

    else if (data.action === 'full_backup') {
      var fullData = data.data;
      if (typeof fullData === 'string') fullData = JSON.parse(fullData);
      if (!fullData || !Array.isArray(fullData.db) || !fullData.cats || !fullData.sets) {
        throw new Error('完整備份必須包含 cats、sets 與 db 帳目陣列');
      }
      fullData.schemaVersion = 2;
      fullData.backupType = 'full';
      fullData.backupCreatedAt = new Date().toISOString();
      fullData.recordCount = fullData.db.length;
      var fullJson = JSON.stringify(fullData);
      var fullFolder = DriveApp.getFolderById(TARGET_FOLDER_ID);
      var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss_SSS');
      fullFolder.createFile('個人雲帳本_完整備份_' + stamp + '.json', fullJson, MimeType.PLAIN_TEXT);
      upsertNamedFile_(fullFolder, FULL_BACKUP_FILE_NAME, fullJson);
      output.message = '完整備份成功';
      output.backupKind = 'full';
      output.recordCount = fullData.db.length;
    }

    else if (data.action === 'restore_from_cloud') {
      var restoreFolder = DriveApp.getFolderById(TARGET_FOLDER_ID);
      var fullFile = newestFileByName_(restoreFolder, FULL_BACKUP_FILE_NAME);
      var settingsFile = newestFileByName_(restoreFolder, SETTINGS_BACKUP_FILE_NAME);
      // 最新手動完整備份優先；沒有完整備份時，仍支援既有舊版設定備份。
      var restoreFile = fullFile || settingsFile;
      if (!restoreFile) throw new Error('雲端找不到完整備份或舊版設定備份檔');
      output.data = restoreFile.getBlob().getDataAsString('UTF-8');
      output.backupKind = fullFile ? 'full' : 'settings';
      output.message = fullFile ? '完整備份讀取成功' : '舊版設定備份讀取成功';
    }

    else if (data.action === 'sync') {
      lock = LockService.getScriptLock();
      if (!lock.tryLock(10000)) throw new Error('雲端目前正在處理另一筆同步，請稍後重試');
      output = syncRecords_(data.data || []);
    }

    // 個人雲帳本與電子票證管家可能是兩個獨立安裝的 PWA；
    // 不依賴兩個 PWA 共用 localStorage，改由此 GAS 暫存及原子化管理交接請求。
    else if (data.action === 'create_transit_handoff') {
      output = createTransitHandoff_(data.request || {});
    }
    else if (data.action === 'get_transit_handoff') {
      output = getTransitHandoff_(data.requestId);
    }
    else if (data.action === 'claim_transit_handoff') {
      output = claimTransitHandoff_(data.requestId);
    }
    else if (data.action === 'complete_transit_handoff') {
      output = completeTransitHandoff_(data);
    }
    else if (data.action === 'update_transit_handoff_preview') {
      output = updateTransitHandoffPreview_(data);
    }
    else if (data.action === 'record_transit_deduction_result') {
      output = recordTransitDeductionResult_(data);
    }
    else if (data.action === 'mark_transit_handoff_needs_review') {
      output = markTransitHandoffNeedsReview_(data);
    }
    else if (data.action === 'cancel_transit_handoff') {
      output = cancelTransitHandoff_(data.requestId);
    }
    else if (data.action === 'release_transit_handoff') {
      output = releaseTransitHandoff_(data);
    }
    else if (data.action === 'reset_stale_transit_handoff') {
      output = resetStaleTransitHandoff_(data);
    }

    else {
      throw new Error('未知的動作：' + data.action);
    }
  } catch (error) {
    output = { status: 'error', message: error && error.message ? error.message : String(error) };
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (ignore) {}
    }
  }
  return ContentService.createTextOutput(JSON.stringify(output)).setMimeType(ContentService.MimeType.JSON);
}

/** 建立可讀取的交接檔名；Request ID 必須是不可猜測的 UUID/安全字元。 */
function transitHandoffFileName_(requestId) {
  var id = String(requestId || '');
  if (!/^[A-Za-z0-9_-]{12,128}$/.test(id)) throw new Error('電子票證交接識別碼格式錯誤');
  return TRANSIT_HANDOFF_FILE_PREFIX + id + '.json';
}

function withTransitHandoffLock_(callback) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('雲端交接服務忙碌中，請稍後再試');
  try { return callback(); }
  finally { try { lock.releaseLock(); } catch (ignore) {} }
}

function getTransitHandoffFolder_() {
  var parent = DriveApp.getFolderById(TARGET_FOLDER_ID);
  var folders = parent.getFoldersByName(TRANSIT_HANDOFF_FOLDER_NAME);
  return folders.hasNext() ? folders.next() : parent.createFolder(TRANSIT_HANDOFF_FOLDER_NAME);
}

function findTransitHandoffFile_(requestId) {
  var folder = getTransitHandoffFolder_();
  var files = folder.getFilesByName(transitHandoffFileName_(requestId));
  return files.hasNext() ? files.next() : null;
}

function readTransitHandoffFile_(requestId) {
  var file = findTransitHandoffFile_(requestId);
  if (!file) throw new Error('找不到這筆電子票證扣款交接資料');
  var request = JSON.parse(file.getBlob().getDataAsString('UTF-8'));
  if (!request || String(request.requestId) !== String(requestId) || request.source !== 'personal-cloud-ledger') {
    throw new Error('電子票證交接資料驗證失敗');
  }
  return { file: file, request: request };
}

function writeTransitHandoffFile_(file, request) {
  request.serverUpdatedAt = new Date().toISOString();
  file.setContent(JSON.stringify(request));
  return request;
}

function createTransitHandoff_(input) {
  return withTransitHandoffLock_(function() {
    var id = String(input.requestId || '');
    var fileName = transitHandoffFileName_(id);
    var sourceRecordId = String(input.sourceRecordId || '');
    var amount = Number(input.amount);
    var date = String(input.date || '');
    var timeZone = String(input.timeZone || 'tw');
    var memo = String(input.memo == null ? '' : input.memo);
    if (input.source !== 'personal-cloud-ledger') throw new Error('不接受的交接來源');
    if (!sourceRecordId || sourceRecordId.length > 160) throw new Error('來源帳目識別碼無效');
    if (!Number.isFinite(amount) || amount <= 0 || amount > 100000000) throw new Error('電子票證扣款金額無效');
    var match = date.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!match) throw new Error('電子票證扣款日期格式錯誤');
    var dt = new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])));
    if (dt.getUTCFullYear() !== Number(match[1]) || dt.getUTCMonth() !== Number(match[2]) - 1 || dt.getUTCDate() !== Number(match[3])) {
      throw new Error('電子票證扣款日期無效');
    }
    if (timeZone !== 'tw' && timeZone !== 'local') timeZone = 'tw';
    if (memo.length > 3000) throw new Error('項目說明過長，無法交接');

    var folder = getTransitHandoffFolder_();
    var existing = findTransitHandoffFile_(id);
    if (existing) {
      var old = JSON.parse(existing.getBlob().getDataAsString('UTF-8'));
      if (String(old.sourceRecordId) !== sourceRecordId || Number(old.amount) !== amount || String(old.date) !== date) {
        throw new Error('交接識別碼已存在，但內容不一致');
      }
      return { status: 'success', message: '交接請求已存在', data: old, alreadyExists: true };
    }
    var request = {
      requestId: id,
      source: 'personal-cloud-ledger',
      sourceRecordId: sourceRecordId,
      amount: amount,
      memo: memo,
      date: date,
      timeZone: timeZone,
      status: 'pending',
      createdAt: String(input.createdAt || new Date().toISOString()),
      serverCreatedAt: new Date().toISOString()
    };
    folder.createFile(fileName, JSON.stringify(request), MimeType.PLAIN_TEXT);
    return { status: 'success', message: '電子票證扣款交接已建立', data: request };
  });
}

function getTransitHandoff_(requestId) {
  var result = readTransitHandoffFile_(requestId);
  return { status: 'success', message: '交接資料讀取成功', data: result.request };
}

function claimTransitHandoff_(requestId) {
  return withTransitHandoffLock_(function() {
    var result = readTransitHandoffFile_(requestId);
    var request = result.request;
    if (request.status !== 'pending') {
      return { status: 'success', message: '此請求目前不可領取', claimed: false, data: request };
    }
    request.status = 'processing';
    request.processingAt = new Date().toISOString();
    request.claimToken = Utilities.getUuid();
    writeTransitHandoffFile_(result.file, request);
    return { status: 'success', message: '已取得本次扣款處理權', claimed: true, data: request, claimToken: request.claimToken };
  });
}

function completeTransitHandoff_(input) {
  return withTransitHandoffLock_(function() {
    var result = readTransitHandoffFile_(input.requestId);
    var request = result.request;
    if (request.status === 'completed') return { status: 'success', message: '此請求已完成', data: request, alreadyCompleted: true, apiVersion: PERSONAL_LEDGER_GAS_VERSION };
    if (request.status !== 'processing' || !input.claimToken || String(input.claimToken) !== String(request.claimToken)) {
      throw new Error('扣款處理權已失效，未更新交接完成狀態');
    }
    request.status = 'completed';
    request.completedAt = new Date().toISOString();
    request.transactionId = String(input.transactionId || '');
    request.cardId = String(input.cardId || '');
    request.cardName = String(input.cardName || '');
    request.completedAmount = Number(input.actualDeductedAmount || input.completedAmount || request.amount);
    request.actualDeductedAmount = Number(input.actualDeductedAmount || input.completedAmount || request.amount);
    if (!Number.isFinite(request.actualDeductedAmount) || request.actualDeductedAmount <= 0) throw new Error('實際扣款金額無效');
    // balance 為扣款前帳面餘額；balanceUpdatedAt 為該餘額資料時間，不代表晶片即時餘額。
    if (input.balance !== undefined && Number.isFinite(Number(input.balance))) request.balance = Number(input.balance);
    if (input.balanceUpdatedAt) request.balanceUpdatedAt = String(input.balanceUpdatedAt);
    if (input.finalBalance !== undefined && Number.isFinite(Number(input.finalBalance))) request.finalBalance = Number(input.finalBalance);
    if (input.actualAutoTopupAmount !== undefined && Number.isFinite(Number(input.actualAutoTopupAmount))) request.actualAutoTopupAmount = Number(input.actualAutoTopupAmount);
    if (input.estimatedAutoTopupAmount !== undefined && Number.isFinite(Number(input.estimatedAutoTopupAmount))) request.estimatedAutoTopupAmount = Number(input.estimatedAutoTopupAmount);
    if (input.estimatedBalanceAfterAutoTopup !== undefined && Number.isFinite(Number(input.estimatedBalanceAfterAutoTopup))) request.estimatedBalanceAfterAutoTopup = Number(input.estimatedBalanceAfterAutoTopup);
    request.completedDate = String(input.completedDate || request.date);
    writeTransitHandoffFile_(result.file, request);
    return { status: 'success', message: '交接已完成', data: request, apiVersion: PERSONAL_LEDGER_GAS_VERSION };
  });
}


/** 保存電子票證正式 API 的唯讀預估鏡像；只接受 previewOnly=true，不執行任何交易。 */
function updateTransitHandoffPreview_(input) {
  return withTransitHandoffLock_(function() {
    if (input.source !== 'personal-cloud-ledger') throw new Error('不接受的交接來源');
    var result = readTransitHandoffFile_(input.requestId);
    var request = result.request;
    if (request.status !== 'pending') throw new Error('交接已進入處理或結案狀態，不可更新預估');
    var preview = input.preview || {};
    var numeric = ['balanceBeforeDeduction','deductionAmount','balanceAfterDeduction','estimatedAutoTopupAmount','estimatedBalanceAfterAutoTopup'];
    if (preview.previewOnly !== true || String(preview.cardId || '') === '' || numeric.some(function(k) { return !isFinite(Number(preview[k])); })) {
      throw new Error('電子票證唯讀預估資料格式不正確');
    }
    if (Math.abs(Number(preview.deductionAmount) - Number(request.amount)) > 0.000001) throw new Error('預估扣款金額與原始支出不一致');
    request.lastPreview = {
      cardId: String(preview.cardId),
      balanceBeforeDeduction: Number(preview.balanceBeforeDeduction),
      deductionAmount: Number(preview.deductionAmount),
      balanceAfterDeduction: Number(preview.balanceAfterDeduction),
      autoTopupRequired: preview.autoTopupRequired === true,
      estimatedAutoTopupAmount: Number(preview.estimatedAutoTopupAmount),
      estimatedBalanceAfterAutoTopup: Number(preview.estimatedBalanceAfterAutoTopup),
      balanceUpdatedAt: String(preview.balanceUpdatedAt || ''),
      previewOnly: true,
      previewedAt: String(preview.previewedAt || new Date().toISOString())
    };
    writeTransitHandoffFile_(result.file, request);
    return { status: 'success', message: '正式預估鏡像已保存；沒有執行扣款或儲值', data: request };
  });
}

/** 只保存電子票證 API 回傳的實際成功收據；絕不由預估欄位推導實際交易。 */
function recordTransitDeductionResult_(input) {
  return withTransitHandoffLock_(function() {
    if (input.source !== 'personal-cloud-ledger') throw new Error('不接受的交接來源');
    var result = readTransitHandoffFile_(input.requestId);
    var request = result.request;
    var receipt = input.receipt || {};
    var required = ['transactionId','actualDeductedAmount','balanceBeforeDeduction','balanceAfterDeduction','actualAutoTopupAmount','autoTopupTransactionId','balanceBeforeAutoTopup','balanceAfterAutoTopup','finalBalance','balanceUpdatedAt','executedAt'];
    if (required.some(function(k) { return receipt[k] === undefined || receipt[k] === null; })) throw new Error('實際交易收據欄位不完整');
    if (String(receipt.requestId || '') !== String(input.requestId) || String(receipt.source || '') !== input.source) throw new Error('實際交易收據來源或 requestId 不一致');
    if (!String(receipt.transactionId || '') || !String(receipt.cardId || '') || !isFinite(Number(receipt.actualDeductedAmount)) || Number(receipt.actualDeductedAmount) <= 0 || Math.abs(Number(receipt.actualDeductedAmount) - Number(request.amount)) > 0.000001) throw new Error('實際扣款金額、卡片 ID 或交易 ID 無效');
    if (request.lastPreview && String(request.lastPreview.cardId || '') && String(request.lastPreview.cardId) !== String(receipt.cardId)) throw new Error('實際收據卡片與最後確認的預估卡片不一致');
    ['balanceBeforeDeduction','balanceAfterDeduction','actualAutoTopupAmount','balanceBeforeAutoTopup','balanceAfterAutoTopup','finalBalance'].forEach(function(k) { if (!isFinite(Number(receipt[k]))) throw new Error('實際交易收據數值欄位無效：' + k); });
    if (Number(receipt.actualAutoTopupAmount) > 0 && !String(receipt.autoTopupTransactionId || '')) throw new Error('實際有自動儲值但缺少儲值交易 ID');
    if (Number(receipt.actualAutoTopupAmount) === 0 && String(receipt.autoTopupTransactionId || '')) throw new Error('未自動儲值卻回傳儲值交易 ID');
    if (Math.abs(Number(receipt.finalBalance) - Number(receipt.balanceAfterAutoTopup)) > 0.000001) throw new Error('實際最終餘額與儲值後餘額不一致');
    if (!isFinite(Date.parse(String(receipt.balanceUpdatedAt || ''))) || !isFinite(Date.parse(String(receipt.executedAt || '')))) throw new Error('實際交易收據時間欄位無效');
    if (request.status === 'completed') {
      if (String(request.transactionId || '') !== String(receipt.transactionId)) throw new Error('此 requestId 已保存不同交易 ID，必須人工核對');
      return { status: 'success', alreadyCompleted: true, message: '實際交易收據已保存', data: request };
    }
    if (request.status === 'cancelled') throw new Error('已取消交接不可保存為完成');
    request.status = 'completed';
    request.completedAt = String(receipt.executedAt);
    request.transactionId = String(receipt.transactionId);
    request.cardId = String(receipt.cardId || '');
    request.actualDeductedAmount = Number(receipt.actualDeductedAmount);
    request.balanceBeforeDeduction = Number(receipt.balanceBeforeDeduction);
    request.balanceAfterDeduction = Number(receipt.balanceAfterDeduction);
    request.actualAutoTopupAmount = Number(receipt.actualAutoTopupAmount);
    request.autoTopupTransactionId = String(receipt.autoTopupTransactionId || '');
    request.balanceBeforeAutoTopup = Number(receipt.balanceBeforeAutoTopup);
    request.balanceAfterAutoTopup = Number(receipt.balanceAfterAutoTopup);
    request.finalBalance = Number(receipt.finalBalance);
    request.balanceUpdatedAt = String(receipt.balanceUpdatedAt);
    request.executedAt = String(receipt.executedAt);
    request.receipt = receipt;
    request.completedDate = String(receipt.completedDate || request.date);
    writeTransitHandoffFile_(result.file, request);
    return { status: 'success', message: '電子票證實際交易收據已保存', data: request, apiVersion: PERSONAL_LEDGER_GAS_VERSION };
  });
}

/** 逾時或結果不明時只標記核對，不推定成功／失敗，也不重新開放扣款。 */
function markTransitHandoffNeedsReview_(input) {
  return withTransitHandoffLock_(function() {
    if (input.source !== 'personal-cloud-ledger') throw new Error('不接受的交接來源');
    var result = readTransitHandoffFile_(input.requestId);
    var request = result.request;
    if (request.status === 'completed') return { status: 'success', alreadyCompleted: true, data: request };
    request.status = 'needs-review';
    request.outcome = String(input.outcome || 'unknown');
    request.needsReviewReason = String(input.reason || '電子票證扣款結果尚待人工核對').slice(0, 1000);
    request.needsReviewAt = new Date().toISOString();
    if (input.receipt && typeof input.receipt === 'object') request.unverifiedReceipt = input.receipt;
    writeTransitHandoffFile_(result.file, request);
    return { status: 'success', message: '已保存人工核對狀態；未重試扣款', data: request };
  });
}

function cancelTransitHandoff_(requestId) {
  return withTransitHandoffLock_(function() {
    var result = readTransitHandoffFile_(requestId);
    var request = result.request;
    if (request.status === 'cancelled') return { status: 'success', message: '此請求已取消', data: request };
    if (request.status !== 'pending') throw new Error('這筆扣款已進入處理程序，不能直接取消；請先確認電子票證交易紀錄');
    request.status = 'cancelled';
    request.cancelledAt = new Date().toISOString();
    writeTransitHandoffFile_(result.file, request);
    return { status: 'success', message: '扣款交接已取消', data: request };
  });
}

function releaseTransitHandoff_(input) {
  return withTransitHandoffLock_(function() {
    var result = readTransitHandoffFile_(input.requestId);
    var request = result.request;
    if (request.status === 'pending') return { status: 'success', message: '此請求已可重試', data: request };
    if (request.status !== 'processing' || !input.claimToken || String(input.claimToken) !== String(request.claimToken)) {
      throw new Error('無法釋放此扣款請求的處理權');
    }
    request.status = 'pending';
    request.processingAt = '';
    request.claimToken = '';
    request.lastError = String(input.lastError || '扣款尚未寫入交易紀錄，可重新嘗試').slice(0, 500);
    writeTransitHandoffFile_(result.file, request);
    return { status: 'success', message: '已釋放處理權，可重新嘗試', data: request };
  });
}

function resetStaleTransitHandoff_(input) {
  return withTransitHandoffLock_(function() {
    var result = readTransitHandoffFile_(input.requestId);
    var request = result.request;
    if (request.status !== 'processing') throw new Error('此請求不是處理中狀態');
    if (input.confirmNoTransaction !== true) throw new Error('必須先確認電子票證歷史紀錄沒有這筆扣款');
    var processingAt = new Date(request.processingAt || 0).getTime();
    var age = Date.now() - processingAt;
    if (!Number.isFinite(processingAt) || age < 5 * 60 * 1000) throw new Error('請求處理時間未超過 5 分鐘，暫時不能重新開放');
    request.status = 'pending';
    request.processingAt = '';
    request.claimToken = '';
    request.lastRecoveryAt = new Date().toISOString();
    writeTransitHandoffFile_(result.file, request);
    return { status: 'success', message: '已重新開放扣款請求', data: request };
  });
}

function upsertNamedFile_(folder, fileName, content) {
  var file = newestFileByName_(folder, fileName);
  if (file) file.setContent(content);
  else folder.createFile(fileName, content, MimeType.PLAIN_TEXT);
}

function newestFileByName_(folder, fileName) {
  var files = folder.getFilesByName(fileName);
  var newest = null;
  while (files.hasNext()) {
    var file = files.next();
    if (!newest || file.getLastUpdated().getTime() > newest.getLastUpdated().getTime()) newest = file;
  }
  return newest;
}

function syncRecords_(clientData) {
  if (!Array.isArray(clientData)) throw new Error('同步資料格式必須是陣列');
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('無法取得目前的 Google 試算表');
  var sheet = spreadsheet.getSheetByName(SHEET_NAME) || spreadsheet.insertSheet(SHEET_NAME);
  var columns = ensureHeaders_(sheet);
  var lastCol = sheet.getLastColumn();
  var syncedIds = [];
  var conflicts = [];
  var now = new Date().toISOString();

  var lastRow = sheet.getLastRow();
  var rows = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];
  var displays = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues() : [];
  var idRowMap = {};
  var idRecordMap = {};
  for (var i = 0; i < rows.length; i++) {
    var id = cellString_(rows[i][columns['系統ID']]);
    if (!id) continue;
    idRowMap[id] = i + 2;
    idRecordMap[id] = rowToRecord_(rows[i], displays[i], columns);
  }

  // 防止同一請求中出現同一 ID 多次，避免第二筆用過期版本再次覆寫。
  var seen = {};
  clientData.forEach(function(rec) {
    if (!rec || !rec.id) return;
    var id = String(rec.id);
    if (seen[id]) {
      conflicts.push({ id: id, reason: '同一同步請求內有重複系統 ID', serverRecord: idRecordMap[id] || null });
      return;
    }
    seen[id] = true;

    var rowNumber = idRowMap[id];
    var serverRec = idRecordMap[id];
    var mutationId = String(rec.mutationId || '');
    var incomingDeleted = String(rec.type) === 'deleted';

    if (rowNumber) {
      var serverVersion = Number(serverRec.serverVersion) || 1;
      // 回應遺失後重試同一 mutation：若雲端已套用該 mutation，直接確認成功，不重複寫入。
      if (mutationId && mutationId === String(serverRec.mutationId || '')) {
        syncedIds.push(id);
        return;
      }

      // 刪除 tombstone 永遠不能被舊的有效帳目復活。
      if (serverRec.type === 'deleted' && !incomingDeleted && rec.allowResurrect !== true) {
        conflicts.push({ id: id, reason: '此帳目已在雲端刪除，拒絕舊備份復活', serverRecord: serverRec });
        return;
      }

      var clientVersion = Number(rec.serverVersion);
      if (!Number.isFinite(clientVersion) || clientVersion !== serverVersion) {
        conflicts.push({ id: id, reason: '雲端版本已更新，未覆蓋雲端資料', serverRecord: serverRec });
        return;
      }

      // 同一個版本，才允許套用本機變更。刪除只標記墓碑，不物理刪除列。
      var newVersion = serverVersion + 1;
      var newRecord = normalizeIncomingRecord_(rec, serverRec, newVersion, now, incomingDeleted);
      writeRecord_(sheet, rowNumber, rows[rowNumber - 2], newRecord, columns);
      idRecordMap[id] = newRecord;
      rows[rowNumber - 2] = readRowValues_(sheet, rowNumber, lastCol);
      syncedIds.push(id);
    } else {
      // 新 ID 可新增；待同步刪除若尚未出現在雲端，仍建立 tombstone，防止備份日後復活。
      var newRecord = normalizeIncomingRecord_(rec, null, 1, now, incomingDeleted);
      var newRow = new Array(sheet.getLastColumn()).fill('');
      var nextRow = sheet.getLastRow() + 1;
      writeRecord_(sheet, nextRow, newRow, newRecord, columns);
      idRowMap[id] = nextRow;
      idRecordMap[id] = newRecord;
      syncedIds.push(id);
    }
  });

  SpreadsheetApp.flush();
  // 把最新資料重新讀回；回傳 active rows 和 tombstone IDs，供前端安全合併。
  lastRow = sheet.getLastRow();
  lastCol = sheet.getLastColumn();
  var finalRows = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];
  var finalDisplays = lastRow >= 2 ? sheet.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues() : [];
  var finalHeaders = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  var finalColumns = headerMap_(finalHeaders);
  var dataToReturn = [];
  var deletedIds = [];
  for (var j = 0; j < finalRows.length; j++) {
    var outRec = rowToRecord_(finalRows[j], finalDisplays[j], finalColumns);
    if (!outRec.id) continue;
    if (outRec.type === 'deleted') {
      deletedIds.push(outRec.id);
      try { sheet.hideRows(j + 2); } catch (ignoreHide) {} // 保留墓碑供防復活判斷，但在試算表畫面隱藏
    } else dataToReturn.push(outRec);
  }

  return {
    status: 'success',
    message: conflicts.length ? '同步完成，但有版本衝突；衝突紀錄未被覆蓋' : '同步成功',
    data: dataToReturn,
    syncedIds: uniqueStrings_(syncedIds),
    deletedIds: deletedIds,
    conflicts: conflicts
  };
}

function ensureHeaders_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, ALL_HEADERS.length).setValues([ALL_HEADERS]);
  } else {
    var lastCol = Math.max(sheet.getLastColumn(), 1);
    var values = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
    // 若已有舊版九欄或第十欄「最後更新時間」，只補缺少的欄位，不覆蓋既有資料。
    ALL_HEADERS.forEach(function(header) {
      if (values.indexOf(header) === -1) {
        var col = sheet.getLastColumn() + 1;
        sheet.getRange(1, col).setValue(header);
        values[col - 1] = header;
      }
    });
  }
  var finalCol = sheet.getLastColumn();
  var headers = sheet.getRange(1, 1, 1, finalCol).getDisplayValues()[0];
  var map = headerMap_(headers);
  ['最後更新時間', '建立時間', '刪除時間', '最後同步變更ID'].forEach(function(name) {
    if (map[name] !== undefined) sheet.getRange(2, map[name] + 1, Math.max(sheet.getMaxRows() - 1, 1), 1).setNumberFormat('@');
  });
  return map;
}

function headerMap_(headers) {
  var map = {};
  headers.forEach(function(h, idx) { if (h) map[String(h).trim()] = idx; });
  return map;
}

function normalizeIncomingRecord_(rec, serverRec, version, serverNow, isDeleted) {
  var id = String(rec.id);
  var createdAt = serverRec && serverRec.createdAt ? serverRec.createdAt : String(rec.createdAt || timestampFromId_(id) || '');
  return {
    id: id,
    date: String(rec.date || (serverRec && serverRec.date) || ''),
    type: isDeleted ? 'deleted' : String(rec.type || ''),
    mainCat: isDeleted ? (serverRec ? serverRec.mainCat : String(rec.mainCat || '')) : String(rec.mainCat || ''),
    subCat: isDeleted ? (serverRec ? serverRec.subCat : String(rec.subCat || '')) : String(rec.subCat || ''),
    account: isDeleted ? (serverRec ? serverRec.account : String(rec.account || '')) : String(rec.account || ''),
    toAccount: isDeleted ? (serverRec ? serverRec.toAccount : String(rec.toAccount || '')) : String(rec.toAccount || ''),
    amount: isDeleted ? (serverRec ? Number(serverRec.amount || 0) : Number(rec.amount || 0)) : Number(rec.amount || 0),
    note: isDeleted ? (serverRec ? serverRec.note : String(rec.note || '')) : String(rec.note || ''),
    createdAt: createdAt,
    updatedAt: serverNow,
    serverVersion: Number(version) || 1,
    deletedAt: isDeleted ? serverNow : '',
    mutationId: String(rec.mutationId || '')
  };
}

function writeRecord_(sheet, rowNumber, oldRow, rec, columns) {
  var lastCol = sheet.getLastColumn();
  var row = oldRow && oldRow.length ? oldRow.slice(0, lastCol) : new Array(lastCol).fill('');
  while (row.length < lastCol) row.push('');
  function set(label, value) { if (columns[label] !== undefined) row[columns[label]] = value; }
  set('系統ID', rec.id);
  set('日期', rec.date);
  set('類型', rec.type);
  set('大分類', rec.mainCat || '');
  set('小分類', rec.subCat || '');
  set('轉出帳戶', rec.account || '');
  set('轉入帳戶', rec.toAccount || '');
  set('金額', Number(rec.amount || 0));
  set('備註', safeSheetText_(rec.note || ''));
  set('最後更新時間', rec.updatedAt || '');
  set('建立時間', rec.createdAt || '');
  set('版本', Number(rec.serverVersion) || 1);
  set('刪除時間', rec.deletedAt || '');
  set('最後同步變更ID', rec.mutationId || '');
  var wasDeleted = !!(oldRow && columns['類型'] !== undefined && String(oldRow[columns['類型']]) === 'deleted');
  sheet.getRange(rowNumber, 1, 1, lastCol).setValues([row]);
  try {
    if (rec.type === 'deleted') sheet.hideRows(rowNumber);
    else if (wasDeleted) sheet.showRows(rowNumber);
  } catch (ignoreHide) {}
  ['最後更新時間', '建立時間', '刪除時間', '最後同步變更ID'].forEach(function(name) {
    if (columns[name] !== undefined) sheet.getRange(rowNumber, columns[name] + 1).setNumberFormat('@');
  });
}

function rowToRecord_(row, display, columns) {
  function val(name) { return columns[name] === undefined ? '' : row[columns[name]]; }
  function disp(name) { return columns[name] === undefined ? '' : display[columns[name]]; }
  var id = cellString_(val('系統ID'));
  var type = cellString_(val('類型'));
  var ver = Number(val('版本')) || 1; // 舊試算表尚未有版本欄位的紀錄視為初始版本 1
  var createdAt = cellString_(val('建立時間')) || timestampFromId_(id) || '';
  return {
    id: id,
    date: dateToYmd_(val('日期')),
    type: type,
    mainCat: cellString_(val('大分類')),
    subCat: cellString_(val('小分類')),
    account: cellString_(val('轉出帳戶')),
    toAccount: cellString_(val('轉入帳戶')),
    amount: Number(val('金額')) || 0,
    note: cellString_(disp('備註') || val('備註')),
    createdAt: createdAt,
    updatedAt: cellString_(val('最後更新時間')),
    serverVersion: ver,
    deletedAt: cellString_(val('刪除時間')),
    mutationId: cellString_(val('最後同步變更ID')),
    syncStatus: 'synced'
  };
}

function readRowValues_(sheet, rowNumber, lastCol) {
  return sheet.getRange(rowNumber, 1, 1, lastCol).getValues()[0];
}

function cellString_(value) {
  if (value === null || value === undefined) return '';
  if (value instanceof Date) return value.toISOString();
  return String(value);
}

function dateToYmd_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var s = cellString_(value);
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  return s.replace(/\//g, '-');
}

function timestampFromId_(id) {
  var match = String(id || '').match(/^c_(\d{13})$/);
  if (!match) return '';
  var millis = Number(match[1]);
  if (!isFinite(millis) || millis < 946684800000 || millis > Date.now() + 86400000) return '';
  return new Date(millis).toISOString();
}

function safeSheetText_(value) {
  var text = String(value === null || value === undefined ? '' : value);
  return /^[=+@\-]/.test(text) ? "'" + text : text;
}

function uniqueStrings_(arr) {
  var seen = {};
  return arr.filter(function(x) { x = String(x); if (seen[x]) return false; seen[x] = true; return true; }).map(String);
}

function testDrivePermission() {
  var folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
  var tempFile = folder.createFile('權限測試.txt', '測試寫入', MimeType.PLAIN_TEXT);
  Logger.log('成功連結資料夾，且成功寫入檔案：' + tempFile.getName());
  tempFile.setTrashed(true);
}
