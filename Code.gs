/**
 * 電子票證管家專屬 GAS
 * - 電子票證進階模式密碼驗證／修改
 * - 電子票證雲端備份／還原與模式狀態
 * - 個人／家用雲帳本與電子票證管家的交接 API
 * - 個人／家用雲帳本離線交易逐筆合併
 * - 安全取消與已完成交接清理
 * - 帳本扣款最新餘額、唯讀預估、原子化扣款、自動儲值與冪等結果查詢（v1.3.3，2026-12-31）
 *
 * 此專案只處理電子票證服務，不包含個人雲帳本或家用雲帳本本身的帳目 GAS。
 * 交接來源同時支援 personal-cloud-ledger 與 household-cloud-ledger。
 */

var TARGET_FOLDER_ID = "12DIJBSY1Ohrozklz2PfNwuwBOEZziShP";
var SOURCE_SHARED_FOLDER_ID_FOR_MIGRATION = "17UI-3zIvyL3cGeIUgvp2u_t9mHz-6z_e";

var TRANSIT_HANDOFF_FOLDER_NAME = "個人雲帳本_電子票證交接";
var TRANSIT_HANDOFF_FILE_PREFIX = "交接_";
var TRANSIT_HANDOFF_STALE_MINUTES = 5;
var TRANSIT_ADVANCED_PASSWORD_FILE = "電子票證管家_進階模式密碼.json";
var TRANSIT_CLOUD_BACKUP_FILE = "電子票證管家_雲端備份.json";
var TRANSIT_CLOUD_MODE_STATUS_FILE = "電子票證管家_雲端模式狀態.json";
var TRANSIT_GAS_VERSION = "1.3.3";

// v1.3.3：balances／preview 改為無全域 ScriptLock 的一致性唯讀快照；正式寫入流程保留原鎖。


function doGet() {
  return jsonOutput_({ status: "success", service: "transit-card-gas", version: TRANSIT_GAS_VERSION, message: "電子票證專屬 GAS 已啟動。" });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error("沒有收到請求資料");
    var data = JSON.parse(e.postData.contents);
    var folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
    var result = dispatchTransitRequest_(folder, data);
    return jsonOutput_(result);
  } catch (error) {
    var response = { status: "error", message: String(error && error.message ? error.message : error) };
    if (error && error.errorCode) response.errorCode = String(error.errorCode);
    if (error && typeof error.retryable === "boolean") response.retryable = error.retryable;
    return jsonOutput_(response);
  }
}

function dispatchTransitRequest_(folder, data) {
  data = data || {};
  var action = String(data.action || "");
  switch (action) {
    case "create_transit_handoff": return createTransitHandoff_(folder, data.request || {});
    case "find_transit_handoff_by_source_record": return findTransitHandoffBySourceRecord_(folder, data);
    case "get_transit_handoff": return getTransitHandoff_(folder, data);
    case "claim_transit_handoff": return claimTransitHandoff_(folder, data);
    case "complete_transit_handoff": return completeTransitHandoff_(folder, data);
    case "cancel_transit_handoff": return cancelTransitHandoff_(folder, data.requestId, data.source);
    case "delete_transit_handoff": return deleteTransitHandoff_(folder, data);
    case "purge_completed_transit_handoff": return purgeCompletedTransitHandoff_(folder, data);
    case "release_transit_handoff": return releaseTransitHandoff_(folder, data);
    case "reset_stale_transit_handoff": return resetStaleTransitHandoff_(folder, data);

    case "transit_cloud_backup": return transitCloudBackup_(folder, data);
    case "transit_cloud_restore": return transitCloudRestore_(folder);
    case "transit_cloud_merge_transactions": return transitCloudMergeLedgerTransactions_(folder, data);
    case "transit_cloud_mode_status": return transitCloudModeStatus_(folder, data);

    // 帳本扣款 API：卡片最新餘額、唯讀預估、原子化實際扣款及結果核對。
    case "transit_get_card_balances": return getTransitCardBalances_(folder, data);
    case "transit_preview_ledger_deduction": return previewTransitLedgerDeduction_(folder, data);
    case "transit_execute_ledger_deduction": return executeTransitLedgerDeduction_(folder, data);
    case "transit_get_ledger_deduction_result": return getTransitLedgerDeductionResult_(folder, data);

    case "transit_password_verify": return verifyTransitPassword_(folder, data.password);
    case "transit_password_change": return changeTransitPassword_(folder, data.currentPassword, data.newPassword);
    default: throw new Error("未知的電子票證 GAS action 指令：" + action);
  }
}


function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}


function withScriptLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}


function getFirstFileByName_(folder, name) {
  var files = folder.getFilesByName(name);
  return files.hasNext() ? files.next() : null;
}


function readJsonFile_(file) {
  if (!file) return null;
  var raw = file.getBlob().getDataAsString("UTF-8");
  if (!raw) return null;
  return JSON.parse(raw);
}


function verifyTransitPassword_(folder, suppliedPassword) {
  var password = String(suppliedPassword == null ? "" : suppliedPassword);
  if (!password) throw new Error("請輸入進階模式密碼。");
  return withScriptLock_(function () {
    var file = getFirstFileByName_(folder, TRANSIT_ADVANCED_PASSWORD_FILE);
    if (!file) {
      if (password !== "41927") throw new Error("首次使用請輸入預設密碼 41927。");
      var initial = { password: "41927", createdAt: new Date().toISOString(), updatedAt: new Date().toISOString() };
      folder.createFile(TRANSIT_ADVANCED_PASSWORD_FILE, JSON.stringify(initial), MimeType.PLAIN_TEXT);
      return { status: "success", initialized: true, message: "雲端進階模式密碼已完成首次設定。" };
    }
    var saved = readJsonFile_(file) || {};
    if (String(saved.password == null ? "" : saved.password) !== password) throw new Error("密碼錯誤。");
    return { status: "success", initialized: false, message: "雲端密碼驗證成功。" };
  });
}


function changeTransitPassword_(folder, currentPassword, newPassword) {
  var current = String(currentPassword == null ? "" : currentPassword);
  var next = String(newPassword == null ? "" : newPassword);
  if (!current) throw new Error("請輸入目前的雲端密碼。");
  if (!next || !next.trim()) throw new Error("新密碼不可空白。");
  if (next.length > 64) throw new Error("新密碼最多 64 個字元。");
  return withScriptLock_(function () {
    var file = getFirstFileByName_(folder, TRANSIT_ADVANCED_PASSWORD_FILE);
    if (!file) throw new Error("雲端密碼尚未初始化，請先使用預設密碼 41927 進入進階模式。");
    var saved = readJsonFile_(file) || {};
    if (String(saved.password == null ? "" : saved.password) !== current) throw new Error("目前密碼錯誤，無法修改。");
    saved.password = next;
    saved.updatedAt = new Date().toISOString();
    file.setContent(JSON.stringify(saved));
    return { status: "success", message: "雲端進階模式密碼已更新。" };
  });
}


function transitCloudBackup_(folder, data) {
  var backupData = data && data.backupData;
  if (backupData == null) throw new Error("沒有收到電子票證備份資料。");
  if (typeof backupData === "string") {
    try { backupData = JSON.parse(backupData); }
    catch (error) { throw new Error("電子票證備份資料不是有效的 JSON。"); }
  }
  if (!backupData || typeof backupData !== "object" ||
      !Array.isArray(backupData.cards) || !Array.isArray(backupData.transactions)) {
    throw new Error("電子票證備份資料格式不完整，必須包含 cards 與 transactions 陣列。");
  }

  var backupToSave = JSON.parse(JSON.stringify(backupData));
  backupToSave.cards = normalizeTransitCardsForWrite_(backupToSave.cards, "transit_cloud_backup 備份資料");
  return withScriptLock_(function () {
    var file = getFirstFileByName_(folder, TRANSIT_CLOUD_BACKUP_FILE);
    if (file) {
      var raw = file.getBlob().getDataAsString("UTF-8");
      var cloud;
      try { cloud = JSON.parse(raw); }
      catch (e) { throw new Error("既有電子票證雲端備份格式錯誤；為保護資料，本次沒有覆蓋。"); }
      if (!cloud || !Array.isArray(cloud.cards) || !Array.isArray(cloud.transactions)) {
        throw new Error("既有電子票證雲端備份不完整；為保護資料，本次沒有覆蓋。");
      }
      // 雲端已有無效餘額時允許唯讀餘額 API 提供逐卡診斷，但一般整包備份不得直接覆蓋或自動修補。
      // 使用者應先依診斷資訊人工確認來源資料，再另行處理備份。
      var cloudBalanceChecks = cloud.cards.map(function (card, index) {
        return { card: card, index: index, check: validateTransitCardBalance_(card) };
      });
      var invalidCloudBalance = cloudBalanceChecks.find(function (entry) { return !entry.check.valid; });
      if (invalidCloudBalance) {
        var invalidCloudCard = invalidCloudBalance.card;
        throw new Error("CLOUD_CARD_BALANCE_INVALID: 既有雲端 " + transitCardDiagnosticLabel_(invalidCloudCard, invalidCloudBalance.index) +
          ", balanceIssue=" + invalidCloudBalance.check.reason + ", balanceRawType=" + invalidCloudBalance.check.rawType +
          ", balanceRawValue=" + JSON.stringify(invalidCloudBalance.check.rawValue) +
          "；為避免未經確認覆蓋或修補雲端資料，本次備份已停止。逐卡診斷 API 仍可讀取此卡片。");
      }

      // 帳本可能剛把離線扣款寫入雲端，但票證管家另一個分頁仍拿著較早的記憶體快照。
      // 若新建的帳本交易比本次快照更新、而快照又不含該交易，就拒絕舊快照覆蓋；
      // 等票證管家重新讀取本機／雲端最新資料後再備份。只保護帳本來源交易，
      // 不改變票證管家原有手動刪除或編輯一般交易的行為。
      var incomingIds = {};
      var incomingRequests = {};
      backupData.transactions.forEach(function (tx) {
        if (!tx) return;
        if (tx.id != null) incomingIds[String(tx.id)] = tx;
        if (tx.externalRequestId) incomingRequests["扣款:" + String(tx.externalRequestId)] = tx;
        if (tx.externalTopupForRequestId) incomingRequests["儲值:" + String(tx.externalTopupForRequestId)] = tx;
      });
      var snapshotTime = Date.parse(backupData.lastBackupTime || "") || 0;
      cloud.transactions.forEach(function (tx) {
        if (!tx) return;
        // externalRequestId／externalTopupForRequestId 是帳本交接交易的識別依據；
        // 不只依賴 sourceApp 顯示文字，兼容舊版本使用「外部帳本」或未填來源名稱的紀錄。
        var requestId = String(tx.externalRequestId || tx.externalTopupForRequestId || "");
        if (!requestId) return;
        var key = String(tx.type || "") + ":" + requestId;
        if ((tx.id != null && incomingIds[String(tx.id)]) || incomingRequests[key]) return;
        // 帳本來源的實際扣款／自動儲值均屬真實交易；即使舊裝置的快照時間較新，
        // 只要本次備份缺少雲端既有交易，就必須拒絕覆蓋，不能讓完整備份流程刪掉真實交易。
        throw new Error("電子票證雲端已有帳本來源的真實扣款／自動儲值交易，但本次備份未包含該交易。為保護交易紀錄及餘額，已拒絕覆蓋；請先重新整理電子票證雲端資料後再備份。" );
      });
      // 扣款結果收據由電子票證專屬 GAS 建立，是逾時核對及冪等保護的依據。
      // 其他裝置若還原後只持有交易清單、沒有收據欄位，後續一般備份不得把既有收據洗掉。
      var serverReceipts = cloud.ledgerDeductionResults && typeof cloud.ledgerDeductionResults === "object"
        ? cloud.ledgerDeductionResults : {};
      var incomingReceipts = backupToSave.ledgerDeductionResults && typeof backupToSave.ledgerDeductionResults === "object"
        ? backupToSave.ledgerDeductionResults : {};
      var mergedReceipts = {};
      Object.keys(incomingReceipts).forEach(function (id) { mergedReceipts[id] = incomingReceipts[id]; });
      // 同 requestId 以伺服器已保存結果為準，避免舊裝置覆蓋最終收據。
      Object.keys(serverReceipts).forEach(function (id) { mergedReceipts[id] = serverReceipts[id]; });
      if (Object.keys(mergedReceipts).length) backupToSave.ledgerDeductionResults = mergedReceipts;
      file.setContent(JSON.stringify(backupToSave));
    } else {
      file = folder.createFile(TRANSIT_CLOUD_BACKUP_FILE, JSON.stringify(backupToSave), MimeType.PLAIN_TEXT);
    }
    return {
      status: "success",
      fileName: TRANSIT_CLOUD_BACKUP_FILE,
      modifiedAt: file.getLastUpdated().toISOString(),
      message: "電子票證管家雲端備份成功。"
    };
  });
}


function transitCloudRestore_(folder) {
  var file = getFirstFileByName_(folder, TRANSIT_CLOUD_BACKUP_FILE);
  if (!file) {
    return {
      status: "success",
      found: false,
      fileName: TRANSIT_CLOUD_BACKUP_FILE,
      message: "雲端尚無電子票證管家備份。"
    };
  }

  var raw = file.getBlob().getDataAsString("UTF-8");
  if (!raw) throw new Error("電子票證雲端備份檔是空的，已停止還原以保護本機資料。");
  var backupData;
  try { backupData = JSON.parse(raw); }
  catch (error) { throw new Error("電子票證雲端備份 JSON 格式錯誤，已停止還原以保護本機資料。"); }
  if (!backupData || typeof backupData !== "object" ||
      !Array.isArray(backupData.cards) || !Array.isArray(backupData.transactions)) {
    throw new Error("電子票證雲端備份格式不完整，已停止還原以保護本機資料。");
  }
  return {
    status: "success",
    found: true,
    data: backupData,
    modifiedAt: file.getLastUpdated().toISOString(),
    fileName: TRANSIT_CLOUD_BACKUP_FILE,
    message: "電子票證管家雲端備份讀取成功。"
  };
}


function transitCloudModeStatus_(folder, data) {
  var enabledProvided = data && typeof data.enabled === "boolean";
  return withScriptLock_(function () {
    var file = getFirstFileByName_(folder, TRANSIT_CLOUD_MODE_STATUS_FILE);
    if (enabledProvided) {
      var status = { enabled: data.enabled, updatedAt: new Date().toISOString() };
      var json = JSON.stringify(status);
      if (file) file.setContent(json);
      else file = folder.createFile(TRANSIT_CLOUD_MODE_STATUS_FILE, json, MimeType.PLAIN_TEXT);
      return { status: "success", enabled: status.enabled, updatedAt: status.updatedAt, message: "電子票證模式狀態已更新。" };
    }
    if (!file) return { status: "success", enabled: null, updatedAt: null, message: "尚未建立電子票證模式狀態。" };
    var saved = readJsonFile_(file) || {};
    return { status: "success", enabled: saved.enabled === true, updatedAt: saved.updatedAt || file.getLastUpdated().toISOString() };
  });
}


/**
 * 取得電子票證雲端快照。只讀取票證專屬備份檔，不讀取或修改帳本資料。
 */
function readTransitCloudSnapshot_(folder) {
  var file = getFirstFileByName_(folder, TRANSIT_CLOUD_BACKUP_FILE);
  if (!file) return { found: false, file: null, data: null, updatedAt: null };
  var raw = file.getBlob().getDataAsString("UTF-8");
  if (!raw) throw new Error("電子票證雲端備份是空的，無法提供餘額。");
  var data;
  try { data = JSON.parse(raw); }
  catch (e) { throw new Error("電子票證雲端備份 JSON 格式錯誤，無法提供餘額。"); }
  if (!data || !Array.isArray(data.cards) || !Array.isArray(data.transactions)) {
    throw new Error("電子票證雲端備份缺少 cards 或 transactions，無法提供餘額。");
  }
  var modifiedAt = file.getLastUpdated() ? file.getLastUpdated().toISOString() : new Date().toISOString();
  var parsedBackupTime = Date.parse(String(data.lastBackupTime || ""));
  var updatedAt = isFinite(parsedBackupTime) ? new Date(parsedBackupTime).toISOString() : modifiedAt;
  return { found: true, file: file, data: data, updatedAt: updatedAt, modifiedAt: modifiedAt };
}

/**
 * 取得雲端快照檔案的版本 metadata。僅呼叫 Drive 讀取方法，不使用 ScriptLock 或寫入資料。
 */
function getTransitCloudSnapshotMetadata_(folder) {
  var file = getFirstFileByName_(folder, TRANSIT_CLOUD_BACKUP_FILE);
  if (!file) return { found: false, file: null, fileId: "", modifiedAt: "", size: -1, token: "missing" };
  var modified = file.getLastUpdated();
  var modifiedAt = modified && typeof modified.toISOString === "function" ? modified.toISOString() : String(modified || "");
  var size = typeof file.getSize === "function" ? Number(file.getSize()) : -1;
  if (!isFinite(size)) size = -1;
  var fileId = String(file.getId());
  return {
    found: true,
    file: file,
    fileId: fileId,
    modifiedAt: modifiedAt,
    size: size,
    token: [fileId, modifiedAt, String(size)].join("|")
  };
}

/** SHA-256 token，讓帳本能比較 balances 與 preview 是否使用同一個快照版本。 */
function transitSnapshotSha256_(raw) {
  var digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(raw),
    Utilities.Charset.UTF_8
  );
  return digest.map(function (value) {
    var byteValue = (Number(value) + 256) % 256;
    var hex = byteValue.toString(16);
    return hex.length < 2 ? "0" + hex : hex;
  }).join("");
}

function createTransitSnapshotBusyError_(detail) {
  var error = createTransitDiagnosticError_(
    "CLOUD_SNAPSHOT_BUSY",
    "CLOUD_SNAPSHOT_BUSY: 電子票證雲端快照正在更新或目前無法完整讀取；" +
      String(detail || "請稍後重新取得餘額及預估。") +
      " 未使用舊快取代替正式餘額，請稍後重試。"
  );
  error.retryable = true;
  return error;
}

/**
 * balances／preview 專用的無鎖一致性讀取。
 * 最多讀取兩次；每次均比較讀取前後 fileId、modifiedAt、size，且在讀取後重新確認同名檔案仍指向同一檔案。
 * 不使用 CacheService／PropertiesService、不寫入 Drive、不改 backup timestamp，也不觸發資料遷移。
 */
function readTransitCloudSnapshotConsistent_(folder) {
  var lastIssue = "未知讀取錯誤";
  for (var attempt = 0; attempt < 2; attempt++) {
    var before;
    try {
      before = getTransitCloudSnapshotMetadata_(folder);
    } catch (metadataError) {
      lastIssue = "讀取前無法取得雲端備份檔 metadata：" + String(metadataError && metadataError.message || metadataError);
      continue;
    }

    if (!before.found) {
      // 再確認一次不存在，避免剛好與首次建檔的 createFile 競爭。
      var missingCheck;
      try { missingCheck = getTransitCloudSnapshotMetadata_(folder); }
      catch (missingError) {
        lastIssue = "確認雲端備份檔不存在時發生讀取錯誤。";
        continue;
      }
      if (!missingCheck.found) {
        return {
          found: false, file: null, data: null, updatedAt: null,
          modifiedAt: null, snapshotVersion: null
        };
      }
      lastIssue = "雲端備份檔在查詢期間剛建立。";
      continue;
    }

    var raw = "";
    var data = null;
    var parseIssue = "";
    try {
      raw = before.file.getBlob().getDataAsString("UTF-8");
      if (!raw) {
        parseIssue = "雲端備份 JSON 是空的或讀取不完整。";
      } else {
        try { data = JSON.parse(raw); }
        catch (jsonError) { parseIssue = "雲端備份 JSON 在讀取時無法解析。"; }
        if (!parseIssue && (!data || typeof data !== "object" || Array.isArray(data) ||
            !Array.isArray(data.cards) || !Array.isArray(data.transactions))) {
          parseIssue = "雲端備份缺少有效的 cards 或 transactions 陣列。";
        }
      }
    } catch (readError) {
      parseIssue = "讀取雲端備份內容時發生錯誤：" + String(readError && readError.message || readError);
    }

    var after;
    try {
      after = getTransitCloudSnapshotMetadata_(folder);
    } catch (afterError) {
      lastIssue = "讀取後無法重新取得雲端備份檔 metadata。";
      continue;
    }

    if (!after.found || before.token !== after.token) {
      lastIssue = "雲端備份檔在讀取前後發生變動（fileId／modifiedAt／size 不一致）。";
      continue;
    }

    if (parseIssue) {
      lastIssue = parseIssue;
      continue;
    }

    var parsedBackupTime = Date.parse(String(data.lastBackupTime || ""));
    var updatedAt = isFinite(parsedBackupTime) ? new Date(parsedBackupTime).toISOString() : after.modifiedAt;
    var snapshotVersion = transitSnapshotSha256_(after.fileId + "|" + after.token + "|" + raw);
    return {
      found: true,
      file: after.file,
      data: data,
      updatedAt: updatedAt,
      modifiedAt: after.modifiedAt,
      snapshotVersion: snapshotVersion
    };
  }
  throw createTransitSnapshotBusyError_(lastIssue + " 已自動重讀一次仍無法取得穩定快照。");
}

function validateTransitLedgerSource_(source) {
  var value = String(source || "");
  if (["personal-cloud-ledger", "household-cloud-ledger"].indexOf(value) < 0) {
    throw new Error("不接受的帳本來源。");
  }
  return value;
}

function validateTransitLedgerRequest_(backupFolder, input, allowedStatuses) {
  input = input || {};
  var source = validateTransitLedgerSource_(input.source);
  var requestId = String(input.requestId || "").trim();
  if (!/^[A-Za-z0-9_-]{12,128}$/.test(requestId)) throw new Error("帳本扣款 requestId 格式不正確。");
  var found = readTransitHandoffFile_(backupFolder, requestId, source);
  var request = found.request;
  if (allowedStatuses && allowedStatuses.indexOf(String(request.status || "")) < 0) {
    throw new Error("這筆帳本扣款目前狀態為「" + String(request.status || "未知") + "」，不可執行此操作。");
  }
  return { source: source, requestId: requestId, request: request, file: found.file };
}

function validateTransitLedgerAmount_(input, request) {
  var amount = Number(input.amount);
  if (!isFinite(amount) || amount <= 0 || amount > 100000000) throw new Error("扣款金額無效。");
  if (Math.abs(amount - Number(request.amount)) > 0.000001) {
    throw new Error("帳本傳入金額與雲端交接資料不一致，未執行扣款。");
  }
  return amount;
}

/**
 * 自動儲值唯一計算公式。預覽與正式扣款共用此函式，避免金額邊界出現差異。
 * B >= 0 不儲值；B < 0 時，以 500 元為單位向上補足，負數剛好為 500 倍數不額外多補。
 */
function calculateTransitAutoTopup_(afterDeduction) {
  afterDeduction = Number(afterDeduction);
  if (!isFinite(afterDeduction)) throw new Error("扣款後餘額不是有效數字。");
  var autoTopupAmount = afterDeduction < 0
    ? Math.ceil(Math.abs(afterDeduction) / 500) * 500
    : 0;
  return {
    autoTopupRequired: afterDeduction < 0,
    autoTopupAmount: autoTopupAmount,
    finalBalance: afterDeduction + autoTopupAmount
  };
}

/**
 * 卡片餘額唯一驗證器。
 * 0 與可轉換的十進位數字字串均有效；null／undefined／空字串／空白／非數字／非有限數字均無效。
 * 本 helper 只驗證與回傳診斷，不修改原始卡片。
 */
function validateTransitCardBalance_(card) {
  var hasBalance = !!(card && Object.prototype.hasOwnProperty.call(card, "balance"));
  var raw = hasBalance ? card.balance : undefined;
  var rawType = raw === null ? "null" : (Array.isArray(raw) ? "array" : typeof raw);
  var rawValue;
  if (raw === undefined) {
    rawValue = "[undefined]";
  } else if (raw === null) {
    rawValue = null;
  } else if (typeof raw === "number") {
    rawValue = isFinite(raw) ? raw : String(raw);
  } else if (typeof raw === "string") {
    rawValue = raw.length > 120 ? raw.substring(0, 117) + "..." : raw;
  } else {
    try { rawValue = JSON.stringify(raw); }
    catch (e) { rawValue = String(raw); }
    if (rawValue === undefined) rawValue = String(raw);
    rawValue = String(rawValue);
    if (rawValue.length > 120) rawValue = rawValue.substring(0, 117) + "...";
  }

  var reason = null;
  var numericValue = null;
  if (!hasBalance || raw === undefined || raw === null) {
    reason = "missing";
  } else if (typeof raw === "string") {
    var trimmed = raw.trim();
    if (!trimmed) {
      reason = "empty";
    } else if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(trimmed)) {
      reason = "not_numeric";
    } else {
      var converted = Number(trimmed);
      if (!isFinite(converted)) reason = "non_finite";
      else numericValue = converted;
    }
  } else if (typeof raw === "number") {
    if (!isFinite(raw)) reason = "non_finite";
    else numericValue = raw;
  } else {
    reason = "not_numeric";
  }

  return {
    valid: reason === null,
    numericValue: reason === null ? numericValue : null,
    rawType: rawType,
    rawValue: rawValue,
    reason: reason
  };
}

function transitCardDiagnosticLabel_(card, index) {
  var id = card && card.id != null ? String(card.id) : "";
  var name = card && card.name != null ? String(card.name) : "未命名卡片";
  if (name.length > 80) name = name.substring(0, 77) + "...";
  return "cardId=" + (id || "[missing]") + ", name=" + name + ", index=" + (Number(index) + 1);
}

/**
 * 寫入用途的卡片驗證：卡片 ID 必須存在，餘額必須通過共用驗證器。
 * 有效數字字串正規化為 number；無效值一律拒絕，不猜測、不改成 0。
 */
function normalizeTransitCardForWrite_(card, index, context) {
  if (!card || typeof card !== "object" || Array.isArray(card)) {
    throw new Error("CARD_DATA_INVALID: " + String(context || "卡片資料") + " 第 " + (Number(index) + 1) + " 張卡不是有效物件；已停止寫入。");
  }
  var cardId = card.id == null ? "" : String(card.id).trim();
  if (!cardId) {
    throw new Error("CARD_ID_INVALID: " + String(context || "卡片資料") + " 第 " + (Number(index) + 1) + " 張卡缺少有效 card.id；name=" + String(card.name || "未命名卡片") + "；已停止寫入。");
  }
  var check = validateTransitCardBalance_(card);
  if (!check.valid) {
    throw new Error("CARD_BALANCE_INVALID: " + String(context || "卡片資料") + " " + transitCardDiagnosticLabel_(card, index) +
      ", balanceIssue=" + check.reason + ", balanceRawType=" + check.rawType +
      ", balanceRawValue=" + JSON.stringify(check.rawValue) + "；已停止寫入，沒有自動修補餘額。");
  }
  var normalized = JSON.parse(JSON.stringify(card));
  normalized.balance = check.numericValue;
  return normalized;
}

function normalizeTransitCardsForWrite_(cards, context) {
  if (!Array.isArray(cards)) throw new Error("CARD_LIST_INVALID: " + String(context || "卡片資料") + " 必須是 cards 陣列。");
  return cards.map(function (card, index) {
    return normalizeTransitCardForWrite_(card, index, context);
  });
}

function createTransitDiagnosticError_(code, message) {
  var error = new Error(String(message || code));
  error.errorCode = String(code || "TRANSIT_ERROR");
  return error;
}

/**
 * 統一計算預估值。這個函式只做數學運算，不修改卡片或交易資料。
 * 新 API 唯一正式預估後餘額欄位為 estimatedBalanceAfterAutoTopup。
 */
function buildTransitDeductionPreview_(card, amount, snapshotUpdatedAt) {
  var balanceCheck = validateTransitCardBalance_(card);
  if (!balanceCheck.valid) {
    var cardId = String(card && card.id != null ? card.id : "[missing]");
    var cardName = String(card && card.name || "未命名卡片");
    var snapshotTime = String(snapshotUpdatedAt || "[unknown]");
    throw createTransitDiagnosticError_("INVALID_CARD_BALANCE",
      "CARD_BALANCE_INVALID: cardId=" + cardId + ", name=" + cardName +
      ", balanceIssue=" + balanceCheck.reason + ", balanceRawType=" + balanceCheck.rawType +
      ", balanceRawValue=" + JSON.stringify(balanceCheck.rawValue) +
      ", cloudSnapshotTime=" + snapshotTime + "；餘額無效，已停止預估；沒有修改交易、餘額或交接狀態。");
  }
  var balance = balanceCheck.numericValue;
  var afterDeduction = balance - amount;
  var calculation = calculateTransitAutoTopup_(afterDeduction);
  var updatedAt = String(snapshotUpdatedAt || card.balanceUpdatedAt || "");
  return {
    cardId: String(card.id),
    cardName: String(card.name || "未命名卡片"),
    balance: balance,
    balanceBeforeDeduction: balance,
    deductionAmount: amount,
    balanceAfterDeduction: afterDeduction,
    autoTopupRequired: calculation.autoTopupRequired,
    estimatedAutoTopupAmount: calculation.autoTopupAmount,
    estimatedBalanceAfterAutoTopup: calculation.finalBalance,
    balanceUpdatedAt: updatedAt,
    previewOnly: true
  };
}

/**
 * 帳本取得卡片餘額。必須帶有效交接來源與 requestId；回傳雲端快照時間。
 */
function getTransitCardBalances_(folder, input) {
  // 本 API 僅讀交接 JSON 與同一份雲端備份快照；不可使用全域 ScriptLock。
  // readTransitHandoffFile_ 亦已調整為資料夾不存在時不建立資料夾，確保整條呼叫鏈無寫入副作用。
  var handoff = validateTransitLedgerRequest_(folder, input, ["pending", "processing"]);
  var snapshot = readTransitCloudSnapshotConsistent_(folder);
  if (!snapshot.found) {
    return {
      status: "success", found: false, source: handoff.source, requestId: handoff.requestId,
      cards: [], dataUpdatedAt: null, modifiedAt: null, snapshotVersion: null,
      message: "電子票證尚無雲端備份，無法提供最新可用餘額。"
    };
  }
  var cards = snapshot.data.cards.map(function (card) {
    var balanceCheck = validateTransitCardBalance_(card);
    return {
      cardId: String(card && card.id != null ? card.id : ""),
      name: String(card && card.name || "未命名卡片"),
      type: String(card && card.type || ""),
      balance: balanceCheck.valid ? balanceCheck.numericValue : null,
      balanceValid: balanceCheck.valid,
      balanceIssue: balanceCheck.valid ? null : balanceCheck.reason,
      balanceRawType: balanceCheck.rawType,
      balanceRawValue: balanceCheck.rawValue,
      balanceUpdatedAt: String(snapshot.updatedAt || card && card.balanceUpdatedAt || "")
    };
  });
  return {
    status: "success",
    found: true,
    source: handoff.source,
    requestId: handoff.requestId,
    cards: cards,
    dataUpdatedAt: snapshot.updatedAt,
    modifiedAt: snapshot.modifiedAt,
    snapshotVersion: snapshot.snapshotVersion,
    message: "已讀取電子票證最新雲端餘額；本次僅查詢，沒有扣款或儲值。"
  };
}

/**
 * 唯讀扣款預覽。不建立交易、不更新餘額、不改變交接狀態，也不取得全域 ScriptLock。
 * 若呼叫端帶 expectedSnapshotVersion，可確保預覽與先前 balances 使用同一份快照。
 */
function previewTransitLedgerDeduction_(folder, input) {
  input = input || {};
  var handoff = validateTransitLedgerRequest_(folder, input, ["pending"]);
  var amount = validateTransitLedgerAmount_(input, handoff.request);
  var cardId = String(input.cardId == null ? "" : input.cardId).trim();
  if (!cardId) throw new Error("缺少 cardId，無法預估扣款。");
  var snapshot = readTransitCloudSnapshotConsistent_(folder);
  if (!snapshot.found) throw new Error("電子票證尚無雲端備份，無法預估扣款。");

  var expectedSnapshotVersion = String(input.expectedSnapshotVersion || "").trim();
  if (expectedSnapshotVersion && expectedSnapshotVersion !== snapshot.snapshotVersion) {
    var changedError = createTransitDiagnosticError_("CLOUD_SNAPSHOT_VERSION_CHANGED",
      "CLOUD_SNAPSHOT_VERSION_CHANGED: 餘額查詢與本次預估使用的雲端快照不同；請重新取得卡片餘額及預估後再確認。");
    changedError.retryable = true;
    throw changedError;
  }

  var card = snapshot.data.cards.find(function (item) { return item && String(item.id) === cardId; });
  if (!card) throw new Error("雲端找不到所選卡片，請重新整理卡片資料。");
  var preview = buildTransitDeductionPreview_(card, amount, snapshot.updatedAt);
  preview.snapshotVersion = snapshot.snapshotVersion;
  return {
    status: "success",
    source: handoff.source,
    requestId: handoff.requestId,
    preview: preview,
    snapshotVersion: snapshot.snapshotVersion,
    dataUpdatedAt: snapshot.updatedAt,
    modifiedAt: snapshot.modifiedAt,
    message: "扣款預估完成；本次沒有執行真實扣款或自動儲值。"
  };
}

function makeTransitLedgerTransactionId_(requestId, suffix) {
  return "ledger_" + String(requestId) + "_" + String(suffix);
}

function finishTransitHandoffFromReceipt_(handoffFile, request, receipt) {
  if (String(request.status || "") === "completed") return request;
  request.status = "completed";
  request.completedAt = String(receipt.executedAt || new Date().toISOString());
  request.transactionId = String(receipt.transactionId || "");
  request.cardId = String(receipt.cardId || "");
  request.cardName = String(receipt.cardName || "");
  request.completedAmount = Number(receipt.actualDeductedAmount || request.amount);
  request.completedDate = String(receipt.completedDate || request.date || "");
  request.executionResultVersion = 1;
  writeTransitHandoffFile_(handoffFile, request);
  return request;
}

function getExistingTransitDeductionResult_(snapshot, requestId) {
  if (!snapshot || !snapshot.data) return null;
  var results = snapshot.data.ledgerDeductionResults || {};
  if (results && results[requestId] && typeof results[requestId] === "object") return results[requestId];
  return null;
}

/**
 * GAS 原子化實際扣款。ScriptLock 內重新讀取餘額、檢查預估值、寫入扣款及自動儲值交易。
 * 相同 requestId 重送只回傳原結果，不會再扣款。
 */
function executeTransitLedgerDeduction_(folder, input) {
  input = input || {};
  return withScriptLock_(function () {
    var handoff = validateTransitLedgerRequest_(folder, input, ["processing", "completed", "needs_review"]);
    var request = handoff.request;
    var requestId = handoff.requestId;
    var source = handoff.source;
    var sourceRecordId = validateTransitSourceRecordId_(request.sourceRecordId);
    var amount = validateTransitLedgerAmount_(input, request);
    var cardId = String(input.cardId == null ? "" : input.cardId).trim();
    if (!cardId) throw new Error("缺少 cardId，未執行扣款。");
    var memo = String(input.memo == null ? request.memo || "" : input.memo);
    if (memo.length > 3000) throw new Error("消費明細過長，未執行扣款。");
    var claimToken = String(input.claimToken || "");

    var snapshot = readTransitCloudSnapshot_(folder);
    if (!snapshot.found) throw new Error("電子票證尚無雲端備份，未執行扣款。");

    // 同一 requestId 的完整正式收據優先：逾時重送必須回傳原結果，不受來源層防重影響。
    var savedReceipt = getExistingTransitDeductionResult_(snapshot, requestId);
    if (savedReceipt) {
      if (String(savedReceipt.source || "") !== source ||
          (savedReceipt.sourceRecordId != null && String(savedReceipt.sourceRecordId) !== sourceRecordId) ||
          String(savedReceipt.cardId || "") !== cardId ||
          Math.abs(Number(savedReceipt.actualDeductedAmount) - amount) > 0.000001) {
        throw new Error("同一 requestId 已有不同來源、支出、卡片或金額的扣款結果；為避免重複扣款，已停止。");
      }
      finishTransitHandoffFromReceipt_(handoff.file, request, savedReceipt);
      return {
        status: "success", executed: true, alreadyExecuted: true, outcome: "completed",
        receipt: savedReceipt, data: snapshot.data,
        message: "這筆扣款已執行；已回傳原交易結果，沒有再次扣款。"
      };
    }

    // 同 requestId 已有舊扣款但沒有新版完整收據，立即列人工核對，不能繼續或重新扣款。
    var oldDebit = snapshot.data.transactions.find(function (tx) {
      return tx && (String(tx.externalRequestId || "") === requestId || String(tx.id || "") === makeTransitLedgerTransactionId_(requestId, "debit"));
    });
    if (oldDebit) {
      var oldTopup = snapshot.data.transactions.find(function (tx) {
        return tx && (String(tx.externalTopupForRequestId || "") === requestId || String(tx.id || "") === makeTransitLedgerTransactionId_(requestId, "topup"));
      });
      markTransitHandoffNeedsReview_(handoff.file, request, "同 requestId 已有舊扣款交易，但沒有完整正式收據");
      return {
        status: "success", executed: false, alreadyExecuted: false, outcome: "needs_review",
        transactionId: String(oldDebit.id || ""), autoTopupTransactionId: oldTopup ? String(oldTopup.id || "") : "",
        sourceRecordId: sourceRecordId,
        message: "雲端已有這筆 requestId 的扣款交易，但沒有新版完整結果收據。系統已停止扣款，請人工核對。"
      };
    }

    if (request.status === "needs_review") {
      return { status: "success", executed: false, alreadyExecuted: false, outcome: "needs_review", sourceRecordId: sourceRecordId, message: "此請求已列入人工核對，不可再次扣款或儲值。" };
    }
    if (request.status !== "processing" || !claimToken || String(request.claimToken || "") !== claimToken) {
      throw new Error("扣款處理權不存在或已失效；未執行扣款。");
    }

    // 第二層唯一性：同一 source + sourceRecordId 不允許由其他 requestId 再執行。
    var sourceIndex = readTransitSourceRecordIndex_(folder, source, sourceRecordId, snapshot);
    var sourceConflict = getTransitSourceRecordConflict_(sourceIndex, requestId);
    if (sourceConflict) {
      if (sourceConflict.outcome === "already_deducted") {
        markTransitHandoffNeedsReview_(handoff.file, request, sourceConflict.message);
        return {
          status: "success", executed: false, alreadyExecuted: false, outcome: "already_deducted",
          sourceRecordId: sourceRecordId, conflictingRequestId: sourceConflict.requestId,
          receipt: sourceConflict.receipt,
          message: sourceConflict.message + "本次沒有新增扣款或自動儲值。"
        };
      }
      if (sourceConflict.outcome === "needs_review") {
        markTransitHandoffNeedsReview_(handoff.file, request, sourceConflict.message);
        return {
          status: "success", executed: false, alreadyExecuted: false, outcome: "needs_review",
          sourceRecordId: sourceRecordId, conflictingRequestId: sourceConflict.requestId || "",
          message: sourceConflict.message + "本次沒有新增扣款或自動儲值。"
        };
      }
      markTransitHandoffNeedsReview_(handoff.file, request, sourceConflict.message);
      return {
        status: "success", executed: false, alreadyExecuted: false, outcome: "duplicate_conflict",
        sourceRecordId: sourceRecordId, conflictingRequestId: sourceConflict.requestId || "",
        message: sourceConflict.message + "本次沒有新增扣款或自動儲值。"
      };
    }

    var card = snapshot.data.cards.find(function (item) { return item && String(item.id) === cardId; });
    if (!card) throw new Error("雲端找不到所選卡片，未執行扣款。");
    var preview = buildTransitDeductionPreview_(card, amount, snapshot.updatedAt);
    var expectedBalance = Number(input.expectedBalanceBeforeDeduction);
    if (!isFinite(expectedBalance)) throw new Error("缺少有效 expectedBalanceBeforeDeduction，未執行扣款。");
    if (Math.abs(expectedBalance - Number(preview.balanceBeforeDeduction)) > 0.000001) {
      return {
        status: "success", executed: false, alreadyExecuted: false, outcome: "balance_changed",
        preview: preview,
        message: "實際扣款前發現餘額已變動；沒有扣款或儲值，請重新確認最新預估。"
      };
    }

    var timestampInput = String(input.timestamp || "").trim();
    var timestampDate = timestampInput ? new Date(timestampInput) : new Date();
    if (!isFinite(timestampDate.getTime())) throw new Error("扣款交易時間格式錯誤，未執行扣款。");
    var ticketTimestamp = timestampDate.toISOString();
    var now = new Date().toISOString();
    var sourceApp = source === "personal-cloud-ledger" ? "個人雲帳本" : "家用雲帳本";
    var before = Number(preview.balanceBeforeDeduction);
    var afterDeduction = Number(preview.balanceAfterDeduction);
    var autoTopupAmount = Number(preview.estimatedAutoTopupAmount);
    var finalBalance = Number(preview.estimatedBalanceAfterAutoTopup);
    var debitId = makeTransitLedgerTransactionId_(requestId, "debit");
    var topupId = autoTopupAmount > 0 ? makeTransitLedgerTransactionId_(requestId, "topup") : "";
    var mainTx = {
      id: debitId,
      cardId: cardId,
      timestamp: ticketTimestamp,
      type: "扣款",
      amount: amount,
      memo: memo,
      externalRequestId: requestId,
      sourceRecordId: sourceRecordId,
      sourceApp: sourceApp,
      ledgerCreatedAt: now,
      balanceBeforeDeduction: before,
      balanceAfterDeduction: afterDeduction
    };
    var topupTx = null;
    if (autoTopupAmount > 0) {
      topupTx = {
        id: topupId,
        cardId: cardId,
        timestamp: new Date(timestampDate.getTime() - 1).toISOString(),
        type: "儲值",
        amount: autoTopupAmount,
        memo: "負數餘額自動儲值（每次 NT$500 或其倍數，依公式向上補足）",
        externalTopupForRequestId: requestId,
        sourceRecordId: sourceRecordId,
        sourceApp: sourceApp,
        ledgerCreatedAt: now,
        balanceBeforeAutoTopup: afterDeduction,
        balanceAfterAutoTopup: finalBalance
      };
    }

    snapshot.data.transactions.push(mainTx);
    if (topupTx) snapshot.data.transactions.push(topupTx);
    card.balance = finalBalance;
    card.balanceUpdatedAt = now;
    snapshot.data.ledgerDeductionResults = snapshot.data.ledgerDeductionResults || {};
    var receipt = {
      version: 1,
      outcome: "completed",
      source: source,
      requestId: requestId,
      sourceRecordId: sourceRecordId,
      cardId: cardId,
      cardName: String(card.name || "未命名卡片"),
      transactionId: debitId,
      actualDeductedAmount: amount,
      balanceBeforeDeduction: before,
      balanceAfterDeduction: afterDeduction,
      autoTopupTriggered: autoTopupAmount > 0,
      actualAutoTopupAmount: autoTopupAmount,
      autoTopupTransactionId: topupId,
      balanceBeforeAutoTopup: afterDeduction,
      balanceAfterAutoTopup: finalBalance,
      finalBalance: finalBalance,
      balanceUpdatedAt: now,
      completedDate: String(request.date || ""),
      memo: memo,
      executedAt: now
    };
    snapshot.data.ledgerDeductionResults[requestId] = receipt;
    snapshot.data.lastBackupTime = now;
    snapshot.data.lastLedgerDeductionAt = now;
    snapshot.data.advancedModeCloudVerified = true;
    snapshot.file.setContent(JSON.stringify(snapshot.data));

    finishTransitHandoffFromReceipt_(handoff.file, request, receipt);
    return {
      status: "success",
      executed: true,
      alreadyExecuted: false,
      outcome: "completed",
      receipt: receipt,
      data: snapshot.data,
      message: "電子票證扣款與必要的自動儲值已寫入雲端交易；已回傳實際餘額。"
    };
  });
}

/**
 * 查詢扣款結果。結果不明時只回報狀態，不會重送扣款或儲值。
 */
function getTransitLedgerDeductionResult_(folder, input) {
  return withScriptLock_(function () {
    var handoff = validateTransitLedgerRequest_(folder, input, ["pending", "processing", "completed", "needs_review"]);
    var snapshot = readTransitCloudSnapshot_(folder);
    if (!snapshot.found) {
      return { status: "success", found: false, outcome: handoff.request.status === "processing" ? "unknown" : "not_found", requestStatus: handoff.request.status, message: "尚無電子票證雲端備份可供核對。" };
    }
    var receipt = getExistingTransitDeductionResult_(snapshot, handoff.requestId);
    if (receipt) {
      finishTransitHandoffFromReceipt_(handoff.file, handoff.request, receipt);
      return { status: "success", found: true, outcome: "completed", receipt: receipt, data: snapshot.data, requestStatus: "completed", message: "已找到原扣款結果收據；沒有執行新的交易。" };
    }
    var oldDebit = snapshot.data.transactions.find(function (tx) {
      return tx && (String(tx.externalRequestId || "") === handoff.requestId || String(tx.id || "") === makeTransitLedgerTransactionId_(handoff.requestId, "debit"));
    });
    if (oldDebit) {
      return { status: "success", found: false, outcome: "needs_review", requestStatus: handoff.request.status, transactionId: String(oldDebit.id || ""), message: "雲端已有扣款交易，但缺少完整的新版結果收據；請人工核對，不可重試扣款。" };
    }
    if (String(handoff.request.status || "") === "processing") {
      return { status: "success", found: false, outcome: "unknown", requestStatus: "processing", message: "扣款處理狀態尚未能確認。請勿重複扣款，保留此請求等待人工核對。" };
    }
    if (String(handoff.request.status || "") === "needs_review") {
      return { status: "success", found: false, outcome: "needs_review", requestStatus: "needs_review", message: "此交接已列入人工核對；不可重新扣款或重新領取處理權。" };
    }
    return { status: "success", found: false, outcome: "not_found", requestStatus: handoff.request.status, message: "尚未找到這筆扣款交易；目前沒有新的扣款結果。" };
  });
}


function transitCloudMergeLedgerTransactions_(folder, data) {
  var source = String(data && data.source || "");
  if (source !== "personal-cloud-ledger" && source !== "household-cloud-ledger") {
    throw new Error("不接受的帳本扣款來源。");
  }
  var incoming = data && data.transactions;
  if (!Array.isArray(incoming) || incoming.length > 100) {
    throw new Error("待同步電子票證交易必須是 0 至 100 筆的陣列。");
  }
  if (incoming.length === 0 && !(data.seedSnapshot && Array.isArray(data.seedSnapshot.cards) && Array.isArray(data.seedSnapshot.transactions))) {
    throw new Error("沒有交易時，必須同時提供完整本機快照才能建立雲端基準。");
  }
  var seedCards = Array.isArray(data.seedCards) ? data.seedCards : [];
  var seedAdvanced = data.advancedModeCloudVerified === true;

  // 在進入鎖定區前先驗證每一筆交易的格式與來源。
  var checked = incoming.map(function (raw, index) {
    if (!raw || typeof raw !== "object") throw new Error("第 " + (index + 1) + " 筆交易格式錯誤。");
    var tx = JSON.parse(JSON.stringify(raw));
    var id = String(tx.id == null ? "" : tx.id).trim();
    var cardId = String(tx.cardId == null ? "" : tx.cardId).trim();
    var type = String(tx.type || "");
    var amount = Number(tx.amount);
    if (!id || id.length > 180 || !/^[A-Za-z0-9_-]+$/.test(id)) throw new Error("交易識別碼格式不正確。");
    if (!cardId || cardId.length > 180) throw new Error("交易缺少有效卡片識別碼。");
    if (["扣款", "儲值", "校正", "登錄"].indexOf(type) < 0) throw new Error("交易類型不支援，已停止同步以保護卡片餘額。");
    if (!isFinite(amount) || Math.abs(amount) > 100000000) throw new Error("交易金額無效。");
    if ((type === "扣款" || type === "儲值") && amount <= 0) throw new Error("扣款或儲值金額必須大於 0。");
    if (type === "校正" && amount === 0) throw new Error("餘額校正金額不可為 0。");
    if (!tx.timestamp || !isFinite(Date.parse(String(tx.timestamp)))) throw new Error("交易日期時間格式錯誤。");
    if (tx.externalRequestId) {
      var requestId = String(tx.externalRequestId || "");
      if (!/^[A-Za-z0-9_-]{12,180}$/.test(requestId)) throw new Error("扣款交易唯一請求識別碼格式不正確。");
      if (String(tx.sourceApp || "") && String(tx.sourceApp) !== (source === "personal-cloud-ledger" ? "個人雲帳本" : "家用雲帳本")) {
        throw new Error("扣款交易來源名稱與帳本來源不一致。");
      }
    }
    if (tx.externalTopupForRequestId && !/^[A-Za-z0-9_-]{12,180}$/.test(String(tx.externalTopupForRequestId))) {
      throw new Error("自動儲值交易缺少有效的原扣款識別碼。");
    }
    // 不信任前端的本機同步旗標，避免將 pending 狀態寫進雲端正式備份。
    delete tx.ledgerCloudPending;
    delete tx.localSyncStatus;
    delete tx._localOnly;
    return tx;
  });

  return withScriptLock_(function () {
    var modeFile = getFirstFileByName_(folder, TRANSIT_CLOUD_MODE_STATUS_FILE);
    if (!modeFile) throw new Error("尚未完成電子票證進階模式雲端驗證；請先在線上開啟電子票證管家並完成進階模式驗證。");
    var modeStatus = readJsonFile_(modeFile) || {};
    if (modeStatus.enabled !== true) throw new Error("電子票證雲端進階模式目前未啟用，暫停帳本扣款同步。");

    var file = getFirstFileByName_(folder, TRANSIT_CLOUD_BACKUP_FILE);
    var backup;
    if (file) {
      var raw = file.getBlob().getDataAsString("UTF-8");
      try { backup = JSON.parse(raw); } catch (e) { throw new Error("既有電子票證雲端備份格式錯誤，已停止合併以保護資料。"); }
      if (!backup || !Array.isArray(backup.cards) || !Array.isArray(backup.transactions)) {
        throw new Error("既有電子票證雲端備份不完整，已停止合併以保護資料。");
      }
    } else {
      // 首次雲端建檔時，使用本機完整快照作為基準。快照中的卡片餘額已經反映本機扣款，
      // 因此必須連同其交易一起 seed，不能只 seed 已扣款後的卡片餘額，再把同一扣款加算一次。
      var seedSnapshot = data && data.seedSnapshot;
      if (seedSnapshot && Array.isArray(seedSnapshot.cards) && Array.isArray(seedSnapshot.transactions)) {
        // 首次建立雲端基準也不可藉由 seedSnapshot 注入新的帳本正式扣款／自動儲值。
        // 這類交易只能由 transit_execute_ledger_deduction 原子化建立。
        var seedHasLedgerHandoffTransactions = seedSnapshot.transactions.some(function (tx) {
          return tx && (tx.externalRequestId || tx.externalTopupForRequestId);
        });
        if (seedHasLedgerHandoffTransactions) {
          throw new Error("首次建立雲端基準時，不能透過 seedSnapshot 建立新的帳本正式扣款或自動儲值；請使用 transit_execute_ledger_deduction。");
        }
        backup = JSON.parse(JSON.stringify(seedSnapshot));
        backup.cards = normalizeTransitCardsForWrite_(backup.cards, "transit_cloud_merge_transactions seedSnapshot");
        backup.transactions.forEach(function (tx) {
          if (!tx) return;
          delete tx.ledgerCloudPending;
          delete tx.localSyncStatus;
          delete tx._localOnly;
        });
        backup.advancedModeCloudVerified = true;
      } else {
        var safeCards = normalizeTransitCardsForWrite_(seedCards, "transit_cloud_merge_transactions seedCards");
        if (!safeCards.length) throw new Error("雲端尚無電子票證備份，而且本機沒有可用卡片快取；請先在線上開啟電子票證管家並完成卡片備份。");
        backup = { cards: safeCards, transactions: [], customOrder: safeCards.map(function (c) { return c.id; }), advancedModeCloudVerified: seedAdvanced };
      }
    }

    backup.cards = Array.isArray(backup.cards) ? backup.cards : [];
    backup.transactions = Array.isArray(backup.transactions) ? backup.transactions : [];
    var addedIds = [];
    var duplicateIds = [];
    var confirmedRequestIds = {};
    var existingIds = {};
    var existingIdRecords = {};
    var existingRequests = {};
    var existingRequestRecords = {};
    var existingTopups = {};
    var existingTopupRecords = {};

    backup.transactions.forEach(function (tx) {
      if (!tx) return;
      if (tx.id != null) { existingIds[String(tx.id)] = true; existingIdRecords[String(tx.id)] = tx; }
      if (tx.externalRequestId) { existingRequests[String(tx.externalRequestId)] = true; existingRequestRecords[String(tx.externalRequestId)] = tx; }
      if (tx.externalTopupForRequestId) { existingTopups[String(tx.externalTopupForRequestId)] = true; existingTopupRecords[String(tx.externalTopupForRequestId)] = tx; }
    });

    // 對雲端沒有的卡片才補入本機快取中的卡片設定；現有卡片名稱、餘額及設定不以舊快照覆蓋。
    // 若該卡是在離線期間新增，而且本機餘額已反映多筆本機交易，補卡時也一併帶入該卡交易歷史，
    // 避免以扣款後餘額作為起點又重複套用同一筆扣款。
    var seedSnapshotForCards = data && data.seedSnapshot;
    seedCards.forEach(function (seedCard, seedIndex) {
      if (!seedCard || typeof seedCard !== "object" || Array.isArray(seedCard)) {
        throw new Error("CARD_DATA_INVALID: transit_cloud_merge_transactions seedCards 第 " + (seedIndex + 1) + " 張卡不是有效物件；已停止合併。");
      }
      if (seedCard.id == null || !String(seedCard.id).trim()) {
        throw new Error("CARD_ID_INVALID: transit_cloud_merge_transactions seedCards 第 " + (seedIndex + 1) + " 張卡缺少有效 card.id；name=" + String(seedCard.name || "未命名卡片") + "；已停止合併。");
      }
      var existingCard = backup.cards.find(function (card) { return String(card.id) === String(seedCard.id); });
      var found = !!existingCard;
      // 異常標記屬於卡片本身。若本機在離線期間新增、修改或取消標記，
      // 隨後執行帳本交易逐筆合併時，也要把這個明確欄位同步到雲端；
      // 舊版前端沒有此欄位時則不覆蓋雲端既有資料。
      if (existingCard && Object.prototype.hasOwnProperty.call(seedCard, "abnormalNote")) {
        existingCard.abnormalNote = JSON.parse(JSON.stringify(seedCard.abnormalNote));
      }
      if (!found) {
        var normalizedSeedCard = normalizeTransitCardForWrite_(seedCard, seedIndex, "transit_cloud_merge_transactions seedCards 補卡");
        backup.cards.push(normalizedSeedCard);
        var localCardTransactions = seedSnapshotForCards && Array.isArray(seedSnapshotForCards.transactions)
          ? seedSnapshotForCards.transactions.filter(function (tx) { return tx && String(tx.cardId) === String(seedCard.id); })
          : [];
        if (localCardTransactions.some(function (tx) { return tx && (tx.externalRequestId || tx.externalTopupForRequestId); })) {
          throw new Error("不能透過新增卡片時的 seedSnapshot 補入新的帳本正式扣款或自動儲值；請使用 transit_execute_ledger_deduction。");
        }
        localCardTransactions.forEach(function (localTx) {
          var localTxId = String(localTx.id == null ? "" : localTx.id);
          if (!localTxId || existingIds[localTxId]) return;
          var cleanTx = JSON.parse(JSON.stringify(localTx));
          delete cleanTx.ledgerCloudPending;
          delete cleanTx.localSyncStatus;
          delete cleanTx._localOnly;
          backup.transactions.push(cleanTx);
          existingIds[localTxId] = true;
          if (cleanTx.externalRequestId) existingRequests[String(cleanTx.externalRequestId)] = true;
          if (cleanTx.externalTopupForRequestId) existingTopups[String(cleanTx.externalTopupForRequestId)] = true;
        });
      }
    });

    checked.forEach(function (tx) {
      var txId = String(tx.id);
      var reqId = String(tx.externalRequestId || tx.externalTopupForRequestId || "");
      var sameIdRecord = existingIdRecords[txId];
      var sameRequestRecord = tx.type === "扣款" ? existingRequestRecords[reqId] : existingTopupRecords[reqId];
      var duplicate = !!existingIds[txId] || (tx.type === "扣款" && !!existingRequests[reqId]) || (tx.type === "儲值" && !!existingTopups[reqId]);
      if (duplicate) {
        var prior = sameIdRecord || sameRequestRecord;
        if (prior && (String(prior.cardId) !== String(tx.cardId) || String(prior.type) !== String(tx.type) || Number(prior.amount) !== Number(tx.amount))) {
          throw new Error("相同扣款識別碼對應到不同卡片或金額；為避免錯誤扣款，已停止同步。");
        }
        duplicateIds.push(txId);
        if (reqId) confirmedRequestIds[reqId] = true;
        return;
      }

      // 本 API 僅保留舊資料冪等確認與一般離線交易合併用途；新的帳本正式扣款／自動儲值
      // 必須由 transit_execute_ledger_deduction 建立，避免透過舊合併 API 繞過即時餘額核對。
      if (tx.externalRequestId || tx.externalTopupForRequestId) {
        throw new Error("新的帳本正式扣款及其自動儲值，必須使用 transit_execute_ledger_deduction；舊合併 API 不會建立新的帳本扣款交易。");
      }

      var card = backup.cards.find(function (item) { return String(item.id) === String(tx.cardId); });
      if (!card) throw new Error("找不到交易所屬卡片「" + tx.cardId + "」，本次沒有寫入任何交易。請先同步卡片資料。");
      var currentBalanceCheck = validateTransitCardBalance_(card);
      if (!currentBalanceCheck.valid) {
        throw new Error("CARD_BALANCE_INVALID: transit_cloud_merge_transactions 卡片 cardId=" + String(card.id || tx.cardId) +
          ", name=" + String(card.name || tx.cardId) + ", balanceIssue=" + currentBalanceCheck.reason +
          ", balanceRawType=" + currentBalanceCheck.rawType + ", balanceRawValue=" + JSON.stringify(currentBalanceCheck.rawValue) +
          "；已停止合併，沒有寫入交易或調整餘額。");
      }
      var currentBalance = currentBalanceCheck.numericValue;
      if (tx.type === "扣款") card.balance = currentBalance - Number(tx.amount);
      else if (tx.type === "儲值" || tx.type === "校正") card.balance = currentBalance + Number(tx.amount);
      // 「登錄」只計算登錄筆數，不改變餘額。

      backup.transactions.push(tx);
      existingIds[txId] = true;
      existingIdRecords[txId] = tx;
      if (tx.externalRequestId) { existingRequests[String(tx.externalRequestId)] = true; existingRequestRecords[String(tx.externalRequestId)] = tx; }
      if (tx.externalTopupForRequestId) { existingTopups[String(tx.externalTopupForRequestId)] = true; existingTopupRecords[String(tx.externalTopupForRequestId)] = tx; }
      addedIds.push(txId);
      if (reqId) confirmedRequestIds[reqId] = true;
    });

    // 回傳雲端目前已包含的所有帳本交接 requestId；首次以本機快照建檔時，
    // 可能有其他筆待同步交易隨 seedSnapshot 一併進入雲端，也要一併清除本機待同步旗標。
    backup.transactions.forEach(function (tx) {
      if (!tx) return;
      if (tx.externalRequestId) confirmedRequestIds[String(tx.externalRequestId)] = true;
      if (tx.externalTopupForRequestId) confirmedRequestIds[String(tx.externalTopupForRequestId)] = true;
    });
    var now = new Date().toISOString();
    backup.lastBackupTime = now;
    backup.lastLedgerMergeAt = now;
    backup.advancedModeCloudVerified = true;
    var json = JSON.stringify(backup);
    if (file) file.setContent(json);
    else file = folder.createFile(TRANSIT_CLOUD_BACKUP_FILE, json, MimeType.PLAIN_TEXT);

    return {
      status: "success",
      data: backup,
      addedIds: addedIds,
      duplicateIds: duplicateIds,
      confirmedRequestIds: Object.keys(confirmedRequestIds),
      modifiedAt: file.getLastUpdated().toISOString(),
      message: "帳本扣款交易已逐筆合併；相同識別碼不會重複新增或重複調整餘額。"
    };
  });
}


function transitHandoffFileName_(requestId) {
  var id = String(requestId || "").trim();
  if (!/^[A-Za-z0-9_-]{12,128}$/.test(id)) throw new Error("電子票證交接識別碼格式錯誤。");
  return TRANSIT_HANDOFF_FILE_PREFIX + id + ".json";
}


function withTransitHandoffLock_(callback) {
  return withScriptLock_(callback);
}


function getTransitHandoffFolder_(backupFolder) {
  var folders = backupFolder.getFoldersByName(TRANSIT_HANDOFF_FOLDER_NAME);
  return folders.hasNext() ? folders.next() : backupFolder.createFolder(TRANSIT_HANDOFF_FOLDER_NAME);
}


function findTransitHandoffFile_(backupFolder, requestId) {
  // 純讀取流程不可因資料夾不存在而建立資料夾；建立交接時由 createTransitHandoff_ 明確負責建立。
  var folder = findSingleTransitChildFolder_(backupFolder, TRANSIT_HANDOFF_FOLDER_NAME, false);
  if (!folder) return null;
  var files = folder.getFilesByName(transitHandoffFileName_(requestId));
  while (files.hasNext()) {
    var file = files.next();
    if (file.isTrashed && file.isTrashed()) continue;
    return file;
  }
  return null;
}


function readTransitHandoffFile_(backupFolder, requestId, expectedSource) {
  var file = findTransitHandoffFile_(backupFolder, requestId);
  if (!file) throw new Error("找不到這筆電子票證扣款交接資料。");
  var request;
  try { request = JSON.parse(file.getBlob().getDataAsString("UTF-8")); }
  catch (e) { throw new Error("電子票證交接資料格式損毀，已停止處理。"); }
  var actualSource = String(request && request.source || "");
  if (!request || String(request.requestId) !== String(requestId) ||
      ["personal-cloud-ledger", "household-cloud-ledger"].indexOf(actualSource) < 0 ||
      (expectedSource && String(expectedSource) !== actualSource)) {
    throw new Error("電子票證交接資料驗證失敗，來源帳本不一致。");
  }
  return { file: file, request: request };
}


function writeTransitHandoffFile_(file, request) {
  request.serverUpdatedAt = new Date().toISOString();
  file.setContent(JSON.stringify(request));
  return request;
}

function normalizeTransitSource_(value) {
  var source = String(value || "").trim();
  if (source === "personal-cloud-ledger" || source === "個人雲帳本") return "personal-cloud-ledger";
  if (source === "household-cloud-ledger" || source === "家用雲帳本") return "household-cloud-ledger";
  return "";
}

function sourceFromTransitSourceApp_(value) {
  var label = String(value || "").trim();
  if (label === "個人雲帳本" || label === "personal-cloud-ledger") return "personal-cloud-ledger";
  if (label === "家用雲帳本" || label === "household-cloud-ledger") return "household-cloud-ledger";
  return "";
}

function validateTransitSourceRecordId_(value) {
  var id = String(value || "").trim();
  if (!id || id.length > 160) throw new Error("來源帳目識別碼無效。");
  return id;
}

function getTransitRequestIdFromTransaction_(tx) {
  if (!tx) return "";
  var id = String(tx.externalRequestId || tx.externalTopupForRequestId || "").trim();
  if (id) return id;
  var transactionId = String(tx.id || "");
  var match = transactionId.match(/^ledger_(.+)_(debit|topup)$/);
  return match ? match[1] : "";
}

/**
 * 依 source + sourceRecordId 蒐集交接、正式收據及正式交易。
 * 不建立資料夾、不寫入任何資料；可在交接 JSON 已 purge 後，透過收據／交易找回付款狀態。
 */
function readTransitSourceRecordIndex_(backupFolder, source, sourceRecordId, optSnapshot) {
  source = validateTransitLedgerSource_(source);
  sourceRecordId = validateTransitSourceRecordId_(sourceRecordId);
  var index = {
    source: source,
    sourceRecordId: sourceRecordId,
    handoffs: [],
    receipts: [],
    transactions: [],
    unreadableHandoffs: [],
    snapshotFound: false
  };
  var handoffFolder = findSingleTransitChildFolder_(backupFolder, TRANSIT_HANDOFF_FOLDER_NAME, false);
  var requestById = {};
  if (handoffFolder) {
    var files = handoffFolder.getFiles();
    while (files.hasNext()) {
      var file = files.next();
      if (file.isTrashed && file.isTrashed()) continue;
      var name = String(file.getName() || "");
      if (name.indexOf(TRANSIT_HANDOFF_FILE_PREFIX) !== 0 || !/\.json$/i.test(name)) continue;
      var request;
      try { request = JSON.parse(file.getBlob().getDataAsString("UTF-8")); }
      catch (e) {
        index.unreadableHandoffs.push(name);
        continue;
      }
      if (!request || typeof request !== "object") {
        index.unreadableHandoffs.push(name);
        continue;
      }
      var requestId = String(request.requestId || "").trim();
      if (requestId) requestById[requestId] = request;
      if (normalizeTransitSource_(request.source) === source &&
          String(request.sourceRecordId || "").trim() === sourceRecordId) {
        index.handoffs.push({ requestId: requestId, request: request, file: file });
      }
    }
  }

  var snapshot = optSnapshot || readTransitCloudSnapshot_(backupFolder);
  index.snapshotFound = !!(snapshot && snapshot.found);
  if (snapshot && snapshot.found) {
    var resultMap = snapshot.data.ledgerDeductionResults && typeof snapshot.data.ledgerDeductionResults === "object"
      ? snapshot.data.ledgerDeductionResults : {};
    var receiptByRequestId = {};
    Object.keys(resultMap).forEach(function (requestId) {
      var receipt = resultMap[requestId];
      if (!receipt || typeof receipt !== "object") return;
      receiptByRequestId[String(requestId)] = receipt;
      var receiptSource = normalizeTransitSource_(receipt.source) || normalizeTransitSource_(requestById[String(requestId)] && requestById[String(requestId)].source);
      var receiptRecordId = String(receipt.sourceRecordId || requestById[String(requestId)] && requestById[String(requestId)].sourceRecordId || "").trim();
      if (receiptSource === source && receiptRecordId === sourceRecordId) {
        index.receipts.push({ requestId: String(requestId), receipt: receipt });
      }
    });

    snapshot.data.transactions.forEach(function (tx) {
      if (!tx) return;
      var requestId = getTransitRequestIdFromTransaction_(tx);
      var relatedRequest = requestById[requestId];
      var relatedReceipt = receiptByRequestId[requestId];
      // 舊交易若未保存 sourceRecordId，可透過仍存在的交接檔或正式收據反查；
      // purge 後則由收據保留的 sourceRecordId 繼續辨識。
      var resolvedRecordId = String(tx.sourceRecordId || relatedReceipt && relatedReceipt.sourceRecordId || relatedRequest && relatedRequest.sourceRecordId || "").trim();
      if (resolvedRecordId !== sourceRecordId) return;
      var txSource = normalizeTransitSource_(tx.source) || sourceFromTransitSourceApp_(tx.sourceApp) ||
        normalizeTransitSource_(relatedReceipt && relatedReceipt.source) ||
        normalizeTransitSource_(relatedRequest && relatedRequest.source);
      if (txSource === source) {
        index.transactions.push({ requestId: requestId, transaction: tx });
      }
    });
  }

  var ids = {};
  index.handoffs.forEach(function (x) { if (x.requestId) ids[x.requestId] = true; });
  index.receipts.forEach(function (x) { if (x.requestId) ids[x.requestId] = true; });
  index.transactions.forEach(function (x) { if (x.requestId) ids[x.requestId] = true; });
  index.requestIds = Object.keys(ids);
  return index;
}

function evaluateTransitSourceRecordIndex_(index) {
  if (index.unreadableHandoffs.length) {
    return { outcome: "duplicate_conflict", requestStatus: "needs_review", requestId: "", message: "交接資料夾有無法讀取的交接檔；為避免同一支出重複扣款，暫停建立及執行。", conflictFiles: index.unreadableHandoffs };
  }
  if (index.requestIds.length > 1 || index.handoffs.length > 1 || index.receipts.length > 1) {
    return { outcome: "duplicate_conflict", requestStatus: "duplicate_conflict", requestId: "", requestIds: index.requestIds, message: "同一筆原始支出存在多個交接或交易識別碼，請人工核對。" };
  }
  if (index.receipts.length === 1) {
    var completed = index.receipts[0];
    return { outcome: "completed", requestStatus: "completed", requestId: completed.requestId, receipt: completed.receipt, message: "這筆原始支出已完成電子票證扣款。" };
  }
  if (index.transactions.length) {
    var txRequestId = index.transactions[0].requestId || "";
    return { outcome: "needs_review", requestStatus: "needs_review", requestId: txRequestId, transactions: index.transactions, message: "電子票證雲端已有這筆原始支出的交易，但沒有完整正式收據，必須人工核對，不可再次扣款。" };
  }
  if (index.handoffs.length === 1) {
    var item = index.handoffs[0];
    var status = String(item.request.status || "");
    if (status === "pending" || status === "processing" || status === "cancelled") {
      return { outcome: status, requestStatus: status, requestId: item.requestId, data: item.request, message: status === "pending" ? "這筆原始支出已有待處理交接。" : status === "processing" ? "這筆原始支出已有處理中的交接。" : "這筆原始支出的舊交接已標記取消，但尚未確認雲端刪除。" };
    }
    if (status === "completed") {
      return { outcome: "needs_review", requestStatus: status, requestId: item.requestId, data: item.request, message: "交接狀態顯示已完成，但找不到完整正式收據；請人工核對。" };
    }
    return { outcome: "needs_review", requestStatus: status || "unknown", requestId: item.requestId, data: item.request, message: "交接狀態無法辨識，請人工核對。" };
  }
  return { outcome: "not_found", requestStatus: "not_found", requestId: "", message: "找不到這筆原始支出的交接或正式扣款。" };
}

function findTransitHandoffBySourceRecord_(backupFolder, input) {
  input = input || {};
  var source = validateTransitLedgerSource_(input.source);
  var sourceRecordId = validateTransitSourceRecordId_(input.sourceRecordId);
  return withTransitHandoffLock_(function () {
    var index = readTransitSourceRecordIndex_(backupFolder, source, sourceRecordId);
    var state = evaluateTransitSourceRecordIndex_(index);
    var response = {
      status: "success",
      source: source,
      sourceRecordId: sourceRecordId,
      requestId: state.requestId || "",
      outcome: state.outcome,
      requestStatus: state.requestStatus,
      message: state.message
    };
    if (state.data) response.data = state.data;
    if (state.receipt) response.receipt = state.receipt;
    if (state.requestIds) response.requestIds = state.requestIds;
    if (state.conflictFiles) response.conflictFiles = state.conflictFiles;
    if (state.transactions) response.transactions = state.transactions.map(function (x) { return x.transaction; });
    return response;
  });
}

function getTransitSourceRecordConflict_(index, currentRequestId) {
  var otherReceipts = index.receipts.filter(function (x) { return x.requestId !== String(currentRequestId); });
  if (otherReceipts.length === 1) {
    return { outcome: "already_deducted", requestId: otherReceipts[0].requestId, receipt: otherReceipts[0].receipt, message: "同一筆原始支出已由另一個 requestId 完成正式扣款。" };
  }
  if (otherReceipts.length > 1) {
    return { outcome: "duplicate_conflict", message: "同一筆原始支出出現多份不同 requestId 的正式收據，必須人工核對。" };
  }
  if (index.unreadableHandoffs.length) {
    return { outcome: "duplicate_conflict", message: "交接資料夾含無法讀取的交接檔，必須先人工核對。" };
  }
  var otherIds = index.requestIds.filter(function (id) { return id !== String(currentRequestId); });
  var otherTransactions = index.transactions.filter(function (x) { return x.requestId !== String(currentRequestId); });
  if (otherTransactions.length) {
    return { outcome: "needs_review", requestId: otherTransactions[0].requestId, message: "同一筆原始支出已有另一個 requestId 的交易，但缺少完整收據。" };
  }
  if (index.handoffs.length > 1 || index.receipts.length > 1) {
    return { outcome: "duplicate_conflict", message: "同一 sourceRecordId 有多份交接檔或多份正式收據，必須先人工核對。" };
  }
  if (!otherIds.length) {
    // 沒有可辨識 requestId 的同來源交易也不能忽略。
    var unknownTx = index.transactions.filter(function (x) { return !x.requestId; });
    if (unknownTx.length) return { outcome: "needs_review", message: "找到無法關聯 requestId 的同來源支出交易，必須人工核對。" };
    return null;
  }
  var otherHandoffs = index.handoffs.filter(function (x) { return x.requestId !== String(currentRequestId); });
  if (otherHandoffs.length) {
    var status = String(otherHandoffs[0].request.status || "");
    if (status === "completed") return { outcome: "needs_review", requestId: otherHandoffs[0].requestId, message: "同一筆原始支出的另一個交接標示已完成，但沒有可核對的正式收據。" };
    return { outcome: "duplicate_conflict", requestId: otherHandoffs[0].requestId, message: "同一筆原始支出已有另一個有效交接，不能同時處理。" };
  }
  return null;
}

function markTransitHandoffNeedsReview_(file, request, reason) {
  request.status = "needs_review";
  request.claimToken = "";
  request.needsReviewAt = new Date().toISOString();
  request.lastError = String(reason || "同一筆原始支出存在重複或不明交易").slice(0, 500);
  writeTransitHandoffFile_(file, request);
  return request;
}


function createTransitHandoff_(backupFolder, input) {
  input = input || {};
  return withTransitHandoffLock_(function () {
    var id = String(input.requestId || "").trim();
    var fileName = transitHandoffFileName_(id);
    var sourceRecordId = validateTransitSourceRecordId_(input.sourceRecordId);
    var amount = Number(input.amount);
    var date = String(input.date || "").trim();
    var timeZone = String(input.timeZone || "tw");
    var memo = String(input.memo == null ? "" : input.memo);
    var source = validateTransitLedgerSource_(input.source);
    if (!Number.isFinite(amount) || amount <= 0 || amount > 100000000) throw new Error("電子票證扣款金額無效。");
    var match = date.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!match) throw new Error("電子票證扣款日期格式錯誤。");
    var dateCheck = new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3])));
    if (dateCheck.getUTCFullYear() !== Number(match[1]) || dateCheck.getUTCMonth() !== Number(match[2]) - 1 || dateCheck.getUTCDate() !== Number(match[3])) {
      throw new Error("電子票證扣款日期無效。");
    }
    if (timeZone !== "tw" && timeZone !== "local") timeZone = "tw";
    if (memo.length > 3000) throw new Error("項目說明過長，無法交接。");

    var existing = findTransitHandoffFile_(backupFolder, id);
    if (existing) {
      var old;
      try { old = JSON.parse(existing.getBlob().getDataAsString("UTF-8")); }
      catch (e) { throw new Error("同一交接識別碼已有資料，但檔案內容無法讀取。"); }
      if (String(old.source || "") !== source || String(old.sourceRecordId || "") !== sourceRecordId ||
          Number(old.amount) !== amount || String(old.date) !== date || String(old.memo || "") !== memo) {
        throw new Error("交接識別碼已存在，但來源支出、金額、日期或明細不一致；為避免錯誤扣款，已停止建立。");
      }
    }

    var index = readTransitSourceRecordIndex_(backupFolder, source, sourceRecordId);
    var state = evaluateTransitSourceRecordIndex_(index);
    if (state.outcome === "duplicate_conflict") {
      return { status: "success", created: false, reusedExisting: false, outcome: "duplicate_conflict", sourceRecordId: sourceRecordId, requestId: state.requestId || "", requestIds: state.requestIds || [], message: state.message };
    }
    if (state.outcome === "completed") {
      var completedResponse = { status: "success", created: false, reusedExisting: false, outcome: "completed", alreadyDeducted: true, sourceRecordId: sourceRecordId, requestId: state.requestId, receipt: state.receipt, message: "這筆帳本支出已完成電子票證扣款，不可建立新的扣款交接。" };
      if (existing && String(state.requestId || "") === id) {
        completedResponse.alreadyExists = true;
        completedResponse.data = old;
      }
      return completedResponse;
    }
    if (state.outcome === "needs_review") {
      var reviewResponse = { status: "success", created: false, reusedExisting: false, outcome: "needs_review", sourceRecordId: sourceRecordId, requestId: state.requestId || "", requestStatus: state.requestStatus, message: state.message };
      if (existing && String(state.requestId || "") === id) { reviewResponse.alreadyExists = true; reviewResponse.data = old; }
      return reviewResponse;
    }
    if (state.outcome === "processing") {
      return { status: "success", created: false, reusedExisting: false, outcome: "processing", sourceRecordId: sourceRecordId, requestId: state.requestId, requestStatus: "processing", data: state.data, message: "這筆帳本支出已有處理中的交接，請先查詢原 requestId，不可建立新請求。" };
    }
    if (state.outcome === "cancelled") {
      return { status: "success", created: false, reusedExisting: false, outcome: "cancelled", sourceRecordId: sourceRecordId, requestId: state.requestId, requestStatus: "cancelled", data: state.data, message: "原交接仍存在於雲端且標示取消；必須先完成安全刪除，才能重新建立交接。" };
    }
    if (state.outcome === "pending") {
      var pending = state.data;
      if (Number(pending.amount) !== amount || String(pending.date || "") !== date || String(pending.memo || "") !== memo) {
        return { status: "success", created: false, reusedExisting: false, outcome: "duplicate_conflict", sourceRecordId: sourceRecordId, requestId: state.requestId, data: pending, message: "原始支出已有待處理交接，但金額、日期或明細已改變；請先處理原交接，不可另建 requestId。" };
      }
      if (existing && String(pending.requestId) === id) {
        return { status: "success", message: "交接請求已存在", created: false, alreadyExists: true, reusedExisting: false, outcome: "pending", requestId: id, data: pending };
      }
      return { status: "success", message: "同一筆原始支出已有待處理交接，請沿用原 requestId", created: false, alreadyExists: true, reusedExisting: true, outcome: "pending", requestId: state.requestId, data: pending };
    }

    // 只有完全找不到交接、收據或正式交易，才可建立新的 requestId。
    var now = new Date().toISOString();
    var request = {
      requestId: id,
      source: source,
      sourceRecordId: sourceRecordId,
      amount: amount,
      memo: memo,
      date: date,
      timeZone: timeZone,
      status: "pending",
      createdAt: String(input.createdAt || now),
      serverCreatedAt: now
    };
    getTransitHandoffFolder_(backupFolder).createFile(fileName, JSON.stringify(request), MimeType.PLAIN_TEXT);
    return { status: "success", message: "電子票證扣款交接已建立", created: true, reusedExisting: false, outcome: "pending", requestId: id, data: request };
  });
}

function getTransitHandoff_(backupFolder, input) {
  // 舊版呼叫可能只傳 requestId；新版可同時帶 source 進行第二層來源核對。
  if (typeof input === "string") input = { requestId: input };
  input = input || {};
  var result = readTransitHandoffFile_(backupFolder, input.requestId, input.source);
  return { status: "success", message: "交接資料讀取成功", data: result.request };
}


function claimTransitHandoff_(backupFolder, input) {
  if (typeof input === "string") input = { requestId: input };
  input = input || {};
  return withTransitHandoffLock_(function () {
    var result = readTransitHandoffFile_(backupFolder, input.requestId, input.source);
    var request = result.request;
    if (request.status !== "pending") {
      return { status: "success", message: "此請求目前不可領取", claimed: false, outcome: request.status === "needs_review" ? "needs_review" : request.status, data: request };
    }
    var source = validateTransitLedgerSource_(request.source);
    var sourceRecordId = validateTransitSourceRecordId_(request.sourceRecordId);
    var index = readTransitSourceRecordIndex_(backupFolder, source, sourceRecordId);
    var sameRequestReceipt = index.receipts.find(function (x) { return x.requestId === String(request.requestId); });
    if (sameRequestReceipt) {
      finishTransitHandoffFromReceipt_(result.file, request, sameRequestReceipt.receipt);
      return { status: "success", message: "這筆支出已有正式扣款收據，不可再次領取", claimed: false, outcome: "completed", receipt: sameRequestReceipt.receipt, data: request };
    }
    var sameRequestTransaction = index.transactions.find(function (x) { return x.requestId === String(request.requestId); });
    if (sameRequestTransaction) {
      markTransitHandoffNeedsReview_(result.file, request, "此 requestId 已有交易但沒有完整收據");
      return { status: "success", message: "已找到舊交易但沒有完整收據，需人工核對", claimed: false, outcome: "needs_review", data: request };
    }
    var conflict = getTransitSourceRecordConflict_(index, request.requestId);
    if (conflict) {
      if (conflict.outcome === "needs_review" || conflict.outcome === "already_deducted") {
        markTransitHandoffNeedsReview_(result.file, request, conflict.message);
      }
      return { status: "success", message: conflict.message, claimed: false, outcome: conflict.outcome, conflictingRequestId: conflict.requestId || "", receipt: conflict.receipt || undefined, data: request };
    }
    request.status = "processing";
    request.processingAt = new Date().toISOString();
    request.claimToken = Utilities.getUuid();
    writeTransitHandoffFile_(result.file, request);
    return { status: "success", message: "已取得本次扣款處理權", claimed: true, outcome: "processing", data: request, claimToken: request.claimToken };
  });
}

function completeTransitHandoff_(backupFolder, input) {
  return withTransitHandoffLock_(function () {
    var result = readTransitHandoffFile_(backupFolder, input.requestId, input.source);
    var request = result.request;
    if (request.status === "completed") {
      return { status: "success", message: "此請求已完成", data: request, alreadyCompleted: true };
    }
    if (request.status !== "processing" || !input.claimToken || String(input.claimToken) !== String(request.claimToken)) {
      throw new Error("扣款處理權已失效，未更新交接完成狀態。");
    }
    request.status = "completed";
    request.completedAt = new Date().toISOString();
    request.transactionId = String(input.transactionId || "");
    request.cardId = String(input.cardId || "");
    request.cardName = String(input.cardName || "");
    request.completedAmount = Number(input.completedAmount || request.amount);
    request.completedDate = String(input.completedDate || request.date);
    writeTransitHandoffFile_(result.file, request);
    return { status: "success", message: "交接已完成", data: request };
  });
}


function deleteTransitHandoff_(backupFolder, input) {
  input = input || {};
  return withTransitHandoffLock_(function () {
    var requestId = String(input.requestId || "").trim();
    var fileName = transitHandoffFileName_(requestId);
    var expectedSource = validateTransitLedgerSource_(input.source || "personal-cloud-ledger");
    var handoffFolder = findSingleTransitChildFolder_(backupFolder, TRANSIT_HANDOFF_FOLDER_NAME, false);
    var file = null;
    if (handoffFolder) {
      var files = handoffFolder.getFilesByName(fileName);
      while (files.hasNext()) {
        var candidate = files.next();
        if (candidate.isTrashed && candidate.isTrashed()) continue;
        file = candidate;
        break;
      }
    }
    if (!file) {
      // 已不存在的交接仍須檢查同 requestId 的收據／交易；不可把正式交易當作已安全取消。
      var snapshotWhenMissing = readTransitCloudSnapshot_(backupFolder);
      if (snapshotWhenMissing.found) {
        var hasRequestTransaction = snapshotWhenMissing.data.transactions.some(function (tx) {
          return tx && (String(tx.externalRequestId || "") === requestId || String(tx.externalTopupForRequestId || "") === requestId ||
            String(tx.id || "") === makeTransitLedgerTransactionId_(requestId, "debit") || String(tx.id || "") === makeTransitLedgerTransactionId_(requestId, "topup"));
        });
        var missingReceipt = getExistingTransitDeductionResult_(snapshotWhenMissing, requestId);
        if (hasRequestTransaction || missingReceipt) throw new Error("此 requestId 已有正式交易或收據，不可刪除交接；請保留資料供核對。");
      }
      if (input.sourceRecordId) {
        var missingIndex = readTransitSourceRecordIndex_(backupFolder, expectedSource, input.sourceRecordId, snapshotWhenMissing);
        if (missingIndex.receipts.length || missingIndex.transactions.length || missingIndex.unreadableHandoffs.length) {
          throw new Error("同一 sourceRecordId 已存在正式交易、收據或無法核對的交接檔，不可刪除交接。");
        }
      }
      return { status: "success", message: "雲端交接檔已不存在", deleted: true, alreadyMissing: true, requestId: requestId };
    }

    var request;
    try { request = JSON.parse(file.getBlob().getDataAsString("UTF-8")); }
    catch (e) { throw new Error("雲端交接資料格式損毀，無法安全刪除；請先人工核對。"); }
    if (!request || String(request.requestId || "") !== requestId || String(request.source || "") !== expectedSource) {
      throw new Error("雲端交接資料與本次來源不一致，為避免誤刪，未執行刪除。");
    }
    var sourceRecordId = validateTransitSourceRecordId_(request.sourceRecordId);
    if (input.sourceRecordId && String(input.sourceRecordId) !== sourceRecordId) {
      throw new Error("傳入 sourceRecordId 與雲端交接資料不一致，未執行刪除。");
    }

    var snapshot = readTransitCloudSnapshot_(backupFolder);
    if (snapshot.found) {
      var hasExactRequestTransaction = snapshot.data.transactions.some(function (tx) {
        return tx && (String(tx.externalRequestId || "") === requestId || String(tx.externalTopupForRequestId || "") === requestId ||
          String(tx.id || "") === makeTransitLedgerTransactionId_(requestId, "debit") || String(tx.id || "") === makeTransitLedgerTransactionId_(requestId, "topup"));
      });
      if (hasExactRequestTransaction || getExistingTransitDeductionResult_(snapshot, requestId)) {
        throw new Error("電子票證雲端已找到此 requestId 的正式扣款、自動儲值或完整收據，不能刪除交接資料。");
      }
    }

    // 第三層檢查：即使交易屬於另一個 requestId，只要 source + sourceRecordId 相同也不得刪除。
    var sourceIndex = readTransitSourceRecordIndex_(backupFolder, expectedSource, sourceRecordId, snapshot);
    if (sourceIndex.unreadableHandoffs.length) {
      throw new Error("同一電子票證交接資料夾有無法讀取的紀錄；為避免誤刪，未刪除交接。");
    }
    if (sourceIndex.receipts.length || sourceIndex.transactions.length) {
      throw new Error("同一 sourceRecordId 已存在正式扣款交易或收據（可能由另一個 requestId 建立），不可刪除交接。");
    }

    var status = String(request.status || "");
    if (["pending", "cancelled"].indexOf(status) < 0 || request.claimToken || request.completedAt || request.transactionId) {
      throw new Error("這筆交接已進入扣款處理或已完成，不能直接刪除；請先核對電子票證交易。");
    }
    file.setTrashed(true);
    return { status: "success", message: "扣款交接資料已從雲端交接資料夾移除（已移至垃圾桶）", deleted: true, alreadyMissing: false, requestId: requestId, sourceRecordId: sourceRecordId };
  });
}

function purgeCompletedTransitHandoff_(backupFolder, input) {
  input = input || {};
  return withTransitHandoffLock_(function () {
    var requestId = String(input.requestId || "").trim();
    if (!requestId || requestId.length > 160) throw new Error("交接識別碼無效，未清除資料。");
    var expectedSource = String(input.source || "");
    if (["personal-cloud-ledger", "household-cloud-ledger"].indexOf(expectedSource) < 0) {
      throw new Error("不接受的交接來源，未清除資料。");
    }

    var folders = backupFolder.getFoldersByName(TRANSIT_HANDOFF_FOLDER_NAME);
    if (!folders.hasNext()) {
      return { status: "success", message: "雲端交接資料已不存在", deleted: true, alreadyMissing: true, requestId: requestId };
    }
    var handoffFolder = folders.next();
    var files = handoffFolder.getFilesByName(transitHandoffFileName_(requestId));
    if (!files.hasNext()) {
      return { status: "success", message: "雲端交接資料已不存在", deleted: true, alreadyMissing: true, requestId: requestId };
    }

    var file = files.next();
    var request;
    try { request = JSON.parse(file.getBlob().getDataAsString("UTF-8")); }
    catch (e) { throw new Error("雲端交接資料格式損毀，無法安全清除。"); }
    if (!request || String(request.requestId || "") !== requestId || String(request.source || "") !== expectedSource) {
      throw new Error("雲端交接資料與本次來源不一致，未清除資料。");
    }
    if (String(request.status || "") === "cancelled") {
      throw new Error("此交接曾標記為取消；為避免狀態衝突，保留資料供人工核對。");
    }

    // 完成同步後只清除交接請求 JSON；真正的電子票證扣款／自動儲值交易不會被修改。
    // 雲端備份中的實際扣款交易是結案依據；即使舊版交接狀態未寫回 completed，只要已確認交易仍可安全清除交接檔。
    var transitBackupFile = getFirstFileByName_(backupFolder, TRANSIT_CLOUD_BACKUP_FILE);
    if (!transitBackupFile) throw new Error("尚未找到電子票證雲端備份，暫不清除已完成交接。");
    var transitBackup;
    try { transitBackup = JSON.parse(transitBackupFile.getBlob().getDataAsString("UTF-8")); }
    catch (backupError) { throw new Error("電子票證雲端備份格式無法核對，暫不清除已完成交接。"); }
    if (!transitBackup || !Array.isArray(transitBackup.transactions)) {
      throw new Error("電子票證雲端備份缺少交易清單，暫不清除已完成交接。");
    }
    var transactionId = String(request.transactionId || "");
    var hasConfirmedDebit = transitBackup.transactions.some(function (tx) {
      return tx && (
        String(tx.id || "") === transactionId ||
        String(tx.externalRequestId || "") === requestId ||
        String(tx.id || "") === "ledger_" + requestId + "_debit"
      );
    });
    if (!hasConfirmedDebit) {
      throw new Error("電子票證雲端尚未找到這筆交接對應的扣款交易；保留交接資料供核對。");
    }

    file.setTrashed(true);
    return { status: "success", message: "已清除完成的交接資料；電子票證交易仍保留", deleted: true, alreadyMissing: false, requestId: requestId };
  });
}


function cancelTransitHandoff_(backupFolder, requestId, source) {
  return deleteTransitHandoff_(backupFolder, { requestId: requestId, source: source || "personal-cloud-ledger" });
}


function releaseTransitHandoff_(backupFolder, input) {
  return withTransitHandoffLock_(function () {
    var result = readTransitHandoffFile_(backupFolder, input.requestId, input.source);
    var request = result.request;
    if (request.status === "pending") return { status: "success", message: "此請求已可重試", data: request };
    if (request.status !== "processing" || !input.claimToken || String(input.claimToken) !== String(request.claimToken)) {
      throw new Error("無法釋放此扣款請求的處理權。");
    }
    request.status = "pending";
    request.processingAt = "";
    request.claimToken = "";
    request.lastError = String(input.lastError || "扣款尚未寫入交易紀錄，可重新嘗試").slice(0, 500);
    writeTransitHandoffFile_(result.file, request);
    return { status: "success", message: "已釋放處理權，可重新嘗試", data: request };
  });
}


function resetStaleTransitHandoff_(backupFolder, input) {
  return withTransitHandoffLock_(function () {
    var result = readTransitHandoffFile_(backupFolder, input.requestId, input.source);
    var request = result.request;
    if (request.status !== "processing") throw new Error("此請求不是處理中狀態。");
    if (input.confirmNoTransaction !== true) throw new Error("必須先確認電子票證歷史紀錄沒有這筆扣款。");
    var processingAt = new Date(request.processingAt || 0).getTime();
    var age = Date.now() - processingAt;
    var staleMs = TRANSIT_HANDOFF_STALE_MINUTES * 60 * 1000;
    if (!Number.isFinite(processingAt) || age < staleMs) {
      throw new Error("請求處理時間未超過 " + TRANSIT_HANDOFF_STALE_MINUTES + " 分鐘，暫時不能重新開放。");
    }
    request.status = "pending";
    request.processingAt = "";
    request.claimToken = "";
    request.lastRecoveryAt = new Date().toISOString();
    writeTransitHandoffFile_(result.file, request);
    return { status: "success", message: "已重新開放扣款請求", data: request };
  });
}


/**
 * 測試新電子票證專屬資料夾權限與目前資料狀態。
 * 執行結果會寫入 Apps Script 執行記錄；此函式不會修改或建立備份資料。
 */
function testTransitFolderAccess() {
  var folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
  var handoffFolder = findSingleTransitChildFolder_(folder, TRANSIT_HANDOFF_FOLDER_NAME, false);
  var handoffFileCount = 0;
  if (handoffFolder) {
    var files = handoffFolder.getFiles();
    while (files.hasNext()) { files.next(); handoffFileCount++; }
  }
  var result = {
    folderName: folder.getName(),
    folderId: folder.getId(),
    backupFileFound: !!getFirstFileByName_(folder, TRANSIT_CLOUD_BACKUP_FILE),
    advancedPasswordFileFound: !!getFirstFileByName_(folder, TRANSIT_ADVANCED_PASSWORD_FILE),
    cloudModeStatusFileFound: !!getFirstFileByName_(folder, TRANSIT_CLOUD_MODE_STATUS_FILE),
    handoffFolderFound: !!handoffFolder,
    handoffFileCount: handoffFileCount
  };
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

/**
 * 將舊共用 GAS 資料夾中的電子票證資料「複製」到新專屬資料夾。
 * 不會移動或刪除舊資料。已存在且內容相同的檔案會略過；同名但內容不同時中止，絕不覆寫。
 * 執行前請暫停個人雲帳本、家用雲帳本與電子票證管家的扣款／同步操作。
 */
function migrateTransitDataToDedicatedFolder() {
  if (String(TARGET_FOLDER_ID) === String(SOURCE_SHARED_FOLDER_ID_FOR_MIGRATION)) {
    throw new Error("來源與目的資料夾相同，已停止遷移。");
  }
  var sourceFolder = DriveApp.getFolderById(SOURCE_SHARED_FOLDER_ID_FOR_MIGRATION);
  var targetFolder = DriveApp.getFolderById(TARGET_FOLDER_ID);

  var result = withScriptLock_(function () {
    var fileSpecs = [
      { name: TRANSIT_ADVANCED_PASSWORD_FILE, required: true, type: "password" },
      { name: TRANSIT_CLOUD_BACKUP_FILE, required: true, type: "backup" },
      { name: TRANSIT_CLOUD_MODE_STATUS_FILE, required: false, type: "mode" }
    ];
    var fileResults = fileSpecs.map(function (spec) {
      return copyTransitJsonFileSafely_(sourceFolder, targetFolder, spec);
    });
    var handoffResult = copyTransitHandoffFolderSafely_(sourceFolder, targetFolder);
    return {
      status: "success",
      sourceFolderId: sourceFolder.getId(),
      targetFolderId: targetFolder.getId(),
      results: fileResults,
      handoffFolder: handoffResult,
      message: "電子票證資料複製遷移完成。舊共用資料夾中的原始檔案均予以保留。"
    };
  });
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

function findSingleTransitChildFolder_(parent, name, createIfMissing) {
  var folders = parent.getFoldersByName(name);
  var found = null;
  var count = 0;
  while (folders.hasNext()) { found = folders.next(); count++; }
  if (count > 1) throw new Error("資料夾「" + name + "」有多個同名項目，為避免複製錯誤已停止。");
  if (!found && createIfMissing) found = parent.createFolder(name);
  return found;
}

function getTransitFilesByName_(folder, name) {
  var it = folder.getFilesByName(name);
  var found = [];
  while (it.hasNext()) found.push(it.next());
  if (found.length > 1) throw new Error("檔案「" + name + "」有多個同名項目，為避免選錯資料已停止。");
  return found;
}

function validateTransitMigrationJson_(name, raw, type) {
  var obj;
  try { obj = JSON.parse(raw); }
  catch (e) { throw new Error("來源檔「" + name + "」不是有效 JSON，未複製。"); }
  if (!obj || typeof obj !== "object" || Array.isArray(obj)) throw new Error("來源檔「" + name + "」格式不正確，未複製。");
  if (type === "password" && (obj.password == null || String(obj.password) === "")) {
    throw new Error("來源進階模式密碼檔缺少 password 欄位，未複製。");
  }
  if (type === "backup" && (!Array.isArray(obj.cards) || !Array.isArray(obj.transactions))) {
    throw new Error("來源電子票證備份缺少 cards 或 transactions 陣列，未複製。");
  }
  if (type === "mode" && typeof obj.enabled !== "boolean") {
    throw new Error("來源電子票證雲端模式狀態檔缺少 enabled 布林值，未複製。");
  }
  return obj;
}

function copyTransitJsonFileSafely_(sourceFolder, targetFolder, spec) {
  var sourceFiles = getTransitFilesByName_(sourceFolder, spec.name);
  if (!sourceFiles.length) {
    if (spec.required) throw new Error("舊共用資料夾找不到必要檔案「" + spec.name + "」，已停止遷移。");
    return { fileName: spec.name, status: "not_found_in_source", sourceCount: 0 };
  }
  var sourceFile = sourceFiles[0];
  var sourceRaw = sourceFile.getBlob().getDataAsString("UTF-8");
  validateTransitMigrationJson_(spec.name, sourceRaw, spec.type);

  var targetFiles = getTransitFilesByName_(targetFolder, spec.name);
  if (targetFiles.length) {
    var targetRaw = targetFiles[0].getBlob().getDataAsString("UTF-8");
    if (targetRaw !== sourceRaw) {
      throw new Error("新資料夾已有不同內容的「" + spec.name + "」，為保護資料，沒有覆寫並已停止遷移。");
    }
    return {
      fileName: spec.name,
      status: "already_exists_same_content",
      sourceCount: 1,
      sourceLastUpdated: sourceFile.getLastUpdated().toISOString()
    };
  }

  var copied = sourceFile.makeCopy(spec.name, targetFolder);
  var copiedRaw = copied.getBlob().getDataAsString("UTF-8");
  if (copiedRaw !== sourceRaw) {
    copied.setTrashed(true);
    throw new Error("檔案「" + spec.name + "」複製後內容驗證不一致，已將不完整副本移至垃圾桶；原始檔保留。");
  }
  return {
    fileName: spec.name,
    status: "copied",
    sourceCount: 1,
    copiedSourceLastUpdated: sourceFile.getLastUpdated().toISOString()
  };
}

function assertNoRecentTransitProcessing_(handoffFolder) {
  var files = handoffFolder.getFiles();
  var now = Date.now();
  while (files.hasNext()) {
    var file = files.next();
    if (!/\.json$/i.test(file.getName())) continue;
    var request;
    try { request = JSON.parse(file.getBlob().getDataAsString("UTF-8")); }
    catch (e) { throw new Error("交接檔「" + file.getName() + "」內容無法解析；為避免遺漏資料，已停止遷移。"); }
    if (String(request.status || "") !== "processing") continue;
    var processingAt = Date.parse(request.processingAt || "");
    if (!processingAt || now - processingAt < TRANSIT_HANDOFF_STALE_MINUTES * 60 * 1000) {
      throw new Error("交接檔「" + file.getName() + "」目前仍在扣款處理中或處理時間無法確認。請暫停扣款，確認沒有進行中的交易後再執行遷移。");
    }
  }
}

function copyTransitHandoffFolderSafely_(sourceRoot, targetRoot) {
  var sourceHandoff = findSingleTransitChildFolder_(sourceRoot, TRANSIT_HANDOFF_FOLDER_NAME, false);
  if (!sourceHandoff) {
    return { folderName: TRANSIT_HANDOFF_FOLDER_NAME, status: "not_found_in_source", fileCount: 0, copiedCount: 0, alreadyExistsCount: 0 };
  }
  assertNoRecentTransitProcessing_(sourceHandoff);
  var targetHandoff = findSingleTransitChildFolder_(targetRoot, TRANSIT_HANDOFF_FOLDER_NAME, true);
  var counts = { copiedCount: 0, alreadyExistsCount: 0, folderCount: 0 };
  copyTransitFolderContentsRecursively_(sourceHandoff, targetHandoff, counts);
  return {
    folderName: TRANSIT_HANDOFF_FOLDER_NAME,
    status: "copied_or_verified",
    fileCount: counts.copiedCount + counts.alreadyExistsCount,
    copiedCount: counts.copiedCount,
    alreadyExistsCount: counts.alreadyExistsCount,
    subfolderCount: counts.folderCount
  };
}

function copyTransitFolderContentsRecursively_(sourceFolder, targetFolder, counts) {
  var files = sourceFolder.getFiles();
  while (files.hasNext()) {
    var sourceFile = files.next();
    var name = sourceFile.getName();
    var sourceRaw = sourceFile.getBlob().getDataAsString("UTF-8");
    if (/\.json$/i.test(name)) {
      try { JSON.parse(sourceRaw); }
      catch (e) { throw new Error("交接資料夾中的檔案「" + name + "」不是有效 JSON，未複製。"); }
    }
    var targetFiles = getTransitFilesByName_(targetFolder, name);
    if (targetFiles.length) {
      var targetRaw = targetFiles[0].getBlob().getDataAsString("UTF-8");
      if (targetRaw !== sourceRaw) throw new Error("新交接資料夾已有不同內容的「" + name + "」，為保護交接資料，沒有覆寫並已停止。");
      counts.alreadyExistsCount++;
    } else {
      var copied = sourceFile.makeCopy(name, targetFolder);
      if (copied.getBlob().getDataAsString("UTF-8") !== sourceRaw) {
        copied.setTrashed(true);
        throw new Error("交接檔「" + name + "」複製驗證失敗，已停止遷移。");
      }
      counts.copiedCount++;
    }
  }

  var folders = sourceFolder.getFolders();
  while (folders.hasNext()) {
    var sourceChild = folders.next();
    var targetChild = findSingleTransitChildFolder_(targetFolder, sourceChild.getName(), true);
    counts.folderCount++;
    copyTransitFolderContentsRecursively_(sourceChild, targetChild, counts);
  }
}

