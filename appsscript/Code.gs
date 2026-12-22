const SPREADSHEET_ID = '1zgaQ_vcITITIK3ojpg1XMM77KbVulNUPzOSuBOLRTzQ';
const SHEET_GID = 1921632740;
const INPUT_SHEET_GID = 439499376;
const MAX_INPUT_ROWS = 500;
const IMAGE_ATTACHMENT_PARENT_FOLDER_ID = '13hYU_SaXjZAB2jifScB7OAG_nrcfEpum';
const AUTO_SHEETS_EXPORT_FOLDER_ID = '1ZtdU3xXZbHqDWD2fRBmKE7C5MV-RAoyl';
const PERSISTENT_IMAGE_FOLDER_ID = '1PO1BODHk0_0Ux7vRHzbhtjgwRIZdSTZs';
const IMAGE_INDEX_PROPERTY_KEY = 'PERSISTENT_IMAGE_INDEX_SPREADSHEET_ID';
const IMAGE_INDEX_SHEET_NAME = 'Image Index';
const IMAGE_PARSER_VERSION = 12;
const IMAGE_EXPORT_SHEET_NAMES = ['写真の一括貼付ツール', '（添付）不具合写真'];
const IMAGE_EXPORT_VERSION = 'selected-image-sheets-v2';
const GOOGLE_SHEETS_MIME_TYPE = 'application/vnd.google-apps.spreadsheet';
const XLS_MIME_TYPE = 'application/vnd.ms-excel';
const XLSX_MIME_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const XLSM_MIME_TYPE = 'application/vnd.ms-excel.sheet.macroenabled.12';
const XLSB_MIME_TYPE = 'application/vnd.ms-excel.sheet.binary.macroenabled.12';
const IMAGE_ATTACHMENT_FOLDER_NAME = 'excel_attachments';
const IMAGE_FILES_PER_BATCH = 1;
const IMAGE_FOLDER_CACHE_KEY = 'image_attachment_folder_id_v1';
const IMAGE_FILES_CACHE_KEY = 'image_attachment_files_v3';
const IMAGE_SYNC_QUEUE_SHEET_NAME = 'Image Sync Queue';
const IMAGE_SYNC_QUEUE_TRIGGER_HANDLER = 'processImageSyncQueue_';
const IMAGE_SYNC_QUEUE_LEASE_KEY = 'IMAGE_SYNC_QUEUE_LEASE_UNTIL';
const IMAGE_SYNC_QUEUE_MAX_ATTEMPTS = 3;
const IMAGE_SYNC_QUEUE_BATCH_SIZE = 1;
const CLAIM_SYNC_TRIGGER_HANDLER = 'syncPendingClaimRows_';
const CLAIM_SYNC_START_ROW = 307;

function doGet(e) {
  const parameters = e && e.parameter ? e.parameter : {};
  if (parameters.format !== 'json' && parameters.download !== '1') {
    const page = HtmlService.createTemplateFromFile('index');
    page.appUrl = ScriptApp.getService().getUrl() || '';
    return page.evaluate()
      .setTitle('LIXIL - Quản lý claim vanning')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheets().find(item => item.getSheetId() === SHEET_GID);
    if (!sheet) {
      return jsonResponse({ error: 'Không tìm thấy sheet với gid=' + SHEET_GID }, e);
    }

    const range = sheet.getDataRange();
    const values = range.getDisplayValues();
    const richTextValues = range.getRichTextValues();
    const formulas = range.getFormulas();
    if (!values.length) {
      return jsonResponse({ source: spreadsheet.getUrl(), sheetName: sheet.getName(), columns: [], rows: [] }, e);
    }

    // 1. Tìm dòng tiêu đề thực sự (chứa Year, Invoice, Product, Picture)
    let headerRowIndex = 0;
    for (let r = 0; r < Math.min(5, values.length); r++) {
      const rowText = values[r].join(' ').toLowerCase();
      const nonEmptyCount = values[r].filter(c => String(c).trim() !== '').length;
      if ((rowText.includes('year') || rowText.includes('invoice') || rowText.includes('product') || rowText.includes('picture')) && nonEmptyCount >= 8) {
        headerRowIndex = r;
        break;
      }
    }

    const headerRow = values[headerRowIndex];
    const width = Math.max(...values.map(row => row.length));
    const columns = [];
    for (let i = 0; i < width; i++) {
      const rawName = (headerRow[i] || '').replace(/[\r\n]+/g, ' ').trim();
      columns.push(rawName || `Column ${i + 1}`);
    }

    // 2. Trích xuất dữ liệu các dòng
    const rows = [];
    for (let r = headerRowIndex + 1; r < values.length; r++) {
      const row = values[r];
      if (!row.some(val => String(val).trim() !== '')) continue;

      const item = {};
      const sheetRowNum = r + 1; // 1-indexed trong Google Sheet

      for (let c = 0; c < width; c++) {
        let val = row[c] || '';
        const colName = columns[c].toLowerCase();

        // Cột 20 (index 20 = Cột 21, Picture / Cột U)
        if (c === 20 || colName === 'picture') {
          let link = '';

          // A. Lấy link từ RichText (hyperlink gán trên chữ "Có" hoặc toàn ô)
          if (richTextValues[r] && richTextValues[r][c]) {
            const rt = richTextValues[r][c];
            link = rt.getLinkUrl() || '';
            if (!link && rt.getRuns) {
              const runs = rt.getRuns().map(run => run.getLinkUrl()).filter(Boolean);
              if (runs.length) link = runs[0];
            }
          }

          // B. Lấy link từ công thức =HYPERLINK("...", ...)
          if (!link && formulas[r] && formulas[r][c]) {
            const f = formulas[r][c];
            const match = f.match(/HYPERLINK\(\s*"([^"]+)"/i);
            if (match) link = match[1];
          }

          // C. Gán link nếu có, hoặc tạo link trực tiếp tới ô trên Sheet nếu là "Có"
          if (link) {
            val = link;
          } else if (val.toLowerCase() === 'có' || val.toLowerCase() === 'co') {
            val = `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/edit?gid=${SHEET_GID}#gid=${SHEET_GID}&range=U${sheetRowNum}`;
          } else if (!val || val.toLowerCase() === 'không' || val.toLowerCase() === 'khong') {
            val = 'Không';
          }
        }
        item[columns[c]] = val;
      }
      rows.push(item);
    }

    return jsonResponse({
      source: spreadsheet.getUrl(),
      sheetName: sheet.getName(),
      columns: columns,
      rows: rows
    }, e);
  } catch (err) {
    return jsonResponse({ error: err.toString() }, e);
  }
}

function jsonResponse(payload, e) {
  const output = ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
  if (e && e.parameter && e.parameter.download === '1') {
    output.downloadAsFile('data.json');
  }
  return output;
}

function doPost(e) {
  try {
    const origin = e && e.parameter ? String(e.parameter.origin || '') : '';
    if (!/^http:\/\/(127\.0\.0\.1|localhost):5001$/.test(origin)) {
      throw new Error('Nguồn gửi không được phép. Hãy gửi từ ứng dụng quản lý claim đang chạy trên máy.');
    }
    if (!e || !e.parameter || !e.parameter.payload) {
      throw new Error('Không nhận được dữ liệu gửi lên.');
    }
    const request = JSON.parse(e.parameter.payload);
    const result = processInputSubmission_(request.rows);
    result.origin = origin;
    return postMessageResponse_(result, e);
  } catch (error) {
    return postMessageResponse_({
      ok: false,
      message: String(error && error.message ? error.message : error),
      partialWrite: Boolean(error && error.partialWrite),
      createdMainRows: Number(error && error.createdMainRows || 0)
    }, e);
  }
}

function saveInputData(rows) {
  try {
    return processInputSubmission_(rows);
  } catch (error) {
    return {
      ok: false,
      message: String(error && error.message ? error.message : error),
      partialWrite: Boolean(error && error.partialWrite),
      createdMainRows: Number(error && error.createdMainRows || 0)
    };
  }
}

function processInputSubmission_(rows) {
  const email = requireLixilUser_();
  if (!Array.isArray(rows) || rows.length < 1 || rows.length > MAX_INPUT_ROWS) {
    throw new Error('Dữ liệu phải có từ 1 đến ' + MAX_INPUT_ROWS + ' dòng.');
  }
  const safeRows = rows.map((row, index) => {
    if (!Array.isArray(row) || row.length < 10) {
      throw new Error('Dòng ' + (index + 1) + ' thiếu các cột E:N.');
    }
    const phenomenon = String(row[8] || '').trim();
    if (phenomenon && ['Product KIZU', 'Carton box KIZU', 'Carton box smash', 'Other'].indexOf(phenomenon) === -1) {
      throw new Error('Dòng ' + (index + 1) + ': giá trị cột M không hợp lệ.');
    }
    return row.slice(0, 9).map(value => {
      const cell = String(value == null ? '' : value).trim();
      return cell.startsWith('=') ? "'" + cell : cell;
    });
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let appended = false;
  let appendedMainRows = 0;
  let writeStage = 'chuẩn bị ghi';
  let attemptedRange = null;
  let result;
  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const inputSheet = spreadsheet.getSheets().find(sheet => sheet.getSheetId() === INPUT_SHEET_GID);
    const mainSheet = spreadsheet.getSheets().find(sheet => sheet.getSheetId() === SHEET_GID);
    if (!inputSheet || !mainSheet) {
      throw new Error('Không tìm thấy tab nhập liệu hoặc tab dữ liệu chính trong Sheet.');
    }
    const linkUpdates = buildInputLinkUpdates_(mainSheet, rows);
    const inputRowsToAppend = filterDuplicateInputRows_(inputSheet, safeRows);
    const skippedDuplicateRows = safeRows.length - inputRowsToAppend.length;
    if (inputRowsToAppend.length) {
      const startRow = getNextInputRow_(inputSheet);
      writeStage = 'ghi tab nhập "' + inputSheet.getName() + '" vùng E' +
        startRow + ':M' + (startRow + inputRowsToAppend.length - 1);
      const inputRange = inputSheet.getRange(startRow, 5, inputRowsToAppend.length, 9);
      attemptedRange = inputRange;
      assertInputRangeEditable_(inputRange, inputSheet.getName());
      inputRange.setValues(inputRowsToAppend);
      appended = true;
      SpreadsheetApp.flush();
    }
    writeStage = 'tạo dòng claim mới trong tab "' + mainSheet.getName() + '"';
    appendedMainRows = appendNewClaimsToMainSheet_(mainSheet, linkUpdates.newClaims);
    writeStage = 'cập nhật cột U tab "' + mainSheet.getName() + '"';
    writeInputLinkUpdates_(mainSheet, linkUpdates.updates);
    SpreadsheetApp.flush();
    const mainSheetUpdated = appendedMainRows > 0 || linkUpdates.updates.size > 0;
    if (!mainSheetUpdated) {
      throw new Error('Không có dòng nào được tạo hoặc cập nhật trong Total Claim.');
    }
    appended = true;
    result = {
      ok: true,
      email: email,
      appendedRows: inputRowsToAppend.length,
      skippedDuplicateRows: skippedDuplicateRows,
      createdMainRows: appendedMainRows,
      updatedPictureCells: linkUpdates.updates.size,
      mainSheetUpdated: mainSheetUpdated,
      unmatchedInputRows: linkUpdates.unmatched
    };
  } catch (error) {
    error.message = 'Không thể ' + writeStage + '. ' +
      String(error && error.message ? error.message : error);
    if (attemptedRange && !appended) {
      error.message += ' ' + describeWriteAccess_(attemptedRange, email);
    }
    if (appendedMainRows) {
      error.message += ' Đã tạo ' + appendedMainRows + ' dòng claim mới trong tab dữ liệu chính.';
      error.createdMainRows = appendedMainRows;
    }
    error.partialWrite = appended;
    throw error;
  } finally {
    lock.releaseLock();
  }
  result.driveExport = exportInputGoogleSheets_(rows);
  return result;
}

function filterDuplicateInputRows_(sheet, rows) {
  const lastRow = sheet.getLastRow();
  const existingRows = lastRow > 1
    ? sheet.getRange(2, 5, lastRow - 1, 9).getDisplayValues()
    : [];
  const seenKeys = new Set();
  const makeKey = row => {
    const invoice = row.slice(1, 5)
      .map(value => String(value || '').trim())
      .filter(value => value && value !== '-')
      .join('');
    const product = String(row[5] || '').trim();
    if (!invoice || !product) return '';
    return normalizeInputDateMatch_(row[0]) + '|' +
      normalizeInputMatch_(invoice) + '|' + normalizeInputMatch_(product);
  };

  existingRows.forEach(row => {
    const key = makeKey(row);
    if (key) seenKeys.add(key);
  });

  return rows.filter(row => {
    const key = makeKey(row);
    if (!key || seenKeys.has(key)) return false;
    seenKeys.add(key);
    return true;
  });
}

function exportInputGoogleSheets_(rows, maxNewExports) {
  const sourceValues = rows
    .map(row => String(row && row[9] || '').trim())
    .filter(value => value && !/^(?:không|khong|no|false)$/i.test(value));
  const spreadsheetIds = Array.from(new Set(sourceValues
    .map(extractGoogleSpreadsheetId_)
    .filter(id => id && id !== SPREADSHEET_ID)));
  const result = {
    exportedFiles: [],
    skippedFiles: [],
    exportErrors: [],
    pendingFiles: 0,
    sourceCount: spreadsheetIds.length,
    unrecognizedLinks: Array.from(new Set(sourceValues.filter(value =>
      !extractGoogleSpreadsheetId_(value) &&
      !/^https:\/\/(?:www\.)?appsheet\.com\//i.test(value)
    )))
  };
  if (!spreadsheetIds.length) return result;

  let destination;
  try {
    destination = DriveApp.getFolderById(AUTO_SHEETS_EXPORT_FOLDER_ID);
    const token = ScriptApp.getOAuthToken();
    const properties = PropertiesService.getScriptProperties();
    let newExports = 0;
    let exportLimitReached = false;
    spreadsheetIds.forEach((sourceId, sourceIndex) => {
      if (exportLimitReached) return;
      if (maxNewExports != null && newExports >= maxNewExports) {
        result.pendingFiles += spreadsheetIds.length - sourceIndex;
        exportLimitReached = true;
        return;
      }
      try {
        const propertyKey = 'AUTO_SHEETS_EXPORT_' + sourceId;
        const sourceFile = DriveApp.getFileById(sourceId);
        const sourceMimeType = sourceFile.getMimeType();
        const normalizedSourceMimeType = String(sourceMimeType || '').toLowerCase();
        const sourceName = sourceFile.getName();
        const isGoogleSheet =
          normalizedSourceMimeType === GOOGLE_SHEETS_MIME_TYPE.toLowerCase();
        const isExcelFile = isSupportedExcelSource_(sourceName, normalizedSourceMimeType);
        if (!isGoogleSheet && !isExcelFile) {
          throw new Error(
            'Tệp "' + sourceName +
            '" không phải Google Sheets hoặc Excel .xls/.xlsx/.xlsm/.xlsb ' +
            '(MIME: ' + sourceMimeType + ').'
          );
        }
        const sourceUpdatedAt = String(sourceFile.getLastUpdated().getTime());
        if (isExcelFile && !isLegacyExcelFile_(sourceName)) {
          const sourceParents = sourceFile.getParents();
          while (sourceParents.hasNext()) {
            if (sourceParents.next().getId() === destination.getId()) {
              properties.setProperty(propertyKey, sourceId);
              properties.setProperty(propertyKey + '_UPDATED_AT', sourceUpdatedAt);
              properties.setProperty(propertyKey + '_EXPORT_VERSION', IMAGE_EXPORT_VERSION);
              result.skippedFiles.push(sourceName);
              return;
            }
          }
        }
        const previousFileId = properties.getProperty(propertyKey);
        let previousFile = null;
        if (previousFileId) {
          try {
            previousFile = DriveApp.getFileById(previousFileId);
            const parentFolders = previousFile.getParents();
            let isInDestination = false;
            while (parentFolders.hasNext()) {
              if (parentFolders.next().getId() === destination.getId()) {
                isInDestination = true;
                break;
              }
            }
            if (isInDestination && !previousFile.isTrashed() &&
              properties.getProperty(propertyKey + '_UPDATED_AT') === sourceUpdatedAt &&
              properties.getProperty(propertyKey + '_EXPORT_VERSION') === IMAGE_EXPORT_VERSION) {
              result.skippedFiles.push(previousFile.getName());
              return;
            }
          } catch (existingFileError) {
            properties.deleteProperty(propertyKey);
            properties.deleteProperty(propertyKey + '_UPDATED_AT');
            previousFile = null;
          }
        }
        let exportBlob;
        let fileName;
        let outputMimeType;
        let includedSheetNames = [];
        if (isGoogleSheet || isLegacyExcelFile_(sourceName)) {
          const exportResult = isGoogleSheet
            ? exportSelectedImageSheetsToXlsx_(sourceId, token)
            : exportLegacyExcelSheetsToXlsx_(sourceFile, token);
          fileName = sourceName.replace(/\.(xls|xlsx|xlsm|xlsb)$/i, '') + '.xlsx';
          exportBlob = exportResult.blob;
          includedSheetNames = exportResult.sheetNames;
          outputMimeType = XLSX_MIME_TYPE;
        } else {
          fileName = sourceName;
          exportBlob = sourceFile.getBlob();
          outputMimeType = sourceMimeType;
        }
        const exportBytes = exportBlob.getBytes();
        if (exportBytes.length < 4 || exportBytes[0] !== 0x50 ||
          exportBytes[1] !== 0x4b ||
          /text\/html|application\/json/i.test(exportBlob.getContentType())) {
          throw new Error('Nguồn không trả về dữ liệu Excel hợp lệ.');
        }
        const blob = exportBlob.setName(fileName).setContentType(outputMimeType);
        const exportedFile = destination.createFile(blob);
        exportedFile.setDescription(
          (isGoogleSheet ? 'Tự động xuất từ Google Sheets' : 'Sao chép file Excel') +
          ' nguồn ID: ' + sourceId +
          (includedSheetNames.length
            ? ' | Sheet: ' + includedSheetNames.join(', ')
            : '')
        );
        if (previousFile && previousFile.getId() !== sourceId &&
          !previousFile.isTrashed()) {
          previousFile.setTrashed(true);
        }
        properties.setProperty(propertyKey, exportedFile.getId());
        properties.setProperty(propertyKey + '_UPDATED_AT', sourceUpdatedAt);
        properties.setProperty(propertyKey + '_EXPORT_VERSION', IMAGE_EXPORT_VERSION);
        newExports++;
        result.exportedFiles.push(exportedFile.getName());
      } catch (error) {
        const rawMessage = String(error && error.message ? error.message : error);
        const message =
          /No item with the given ID could be found|does not have permission|access denied/i
            .test(rawMessage)
            ? 'Không truy cập được file nguồn: file có thể đã bị xóa hoặc tài khoản Apps Script chưa được cấp quyền. Hãy kiểm tra quyền chia sẻ với tài khoản đang chạy Web App.'
            : rawMessage;
        result.exportErrors.push({
          sourceId: sourceId,
          message: message
        });
        console.error('Không thể xử lý file nguồn ' + sourceId + ': ' + message);
      }
    });
  } catch (error) {
    const message = String(error && error.message ? error.message : error);
    result.exportErrors.push({ sourceId: '', message: message });
    console.error('Không thể truy cập thư mục xuất Google Sheets: ' + message);
  }
  if (result.exportedFiles.length) {
    CacheService.getScriptCache().remove(IMAGE_FILES_CACHE_KEY);
  }
  return result;
}

function exportSelectedImageSheetsToXlsx_(sourceId, token) {
  const sourceSpreadsheet = SpreadsheetApp.openById(sourceId);
  const selectedSheets = sourceSpreadsheet.getSheets().filter(sheet =>
    isRequiredImageExportSheetName_(sheet.getName())
  );
  if (!selectedSheets.length) {
    throw new Error('Không tìm thấy sheet cần xuất. Workbook phải có ít nhất một tab: ' +
      IMAGE_EXPORT_SHEET_NAMES.join(' hoặc ') + '.');
  }

  const temporarySpreadsheet = SpreadsheetApp.create('TEMP_IMAGE_EXPORT_' + sourceId);
  const temporaryId = temporarySpreadsheet.getId();
  try {
    const defaultSheet = temporarySpreadsheet.getSheets()[0];
    selectedSheets.forEach(sourceSheet => {
      const copiedSheet = sourceSheet.copyTo(temporarySpreadsheet);
      copiedSheet.setName(sourceSheet.getName());
      copiedSheet.showSheet();
    });
    temporarySpreadsheet.deleteSheet(defaultSheet);
    SpreadsheetApp.flush();

    const exportUrl = 'https://docs.google.com/spreadsheets/d/' +
      encodeURIComponent(temporaryId) + '/export?format=xlsx';
    const response = UrlFetchApp.fetch(exportUrl, {
      method: 'get',
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    });
    const status = response.getResponseCode();
    if (status !== 200) {
      throw new Error('Drive export workbook 2 sheet trả về HTTP ' + status + ': ' +
        response.getContentText().slice(0, 300));
    }
    return {
      blob: response.getBlob(),
      sheetNames: selectedSheets.map(sheet => sheet.getName())
    };
  } finally {
    DriveApp.getFileById(temporaryId).setTrashed(true);
  }
}

function exportLegacyExcelSheetsToXlsx_(sourceFile, token) {
  const convertedSpreadsheetId = convertLegacyExcelToGoogleSheets_(sourceFile, token);
  try {
    return exportSelectedImageSheetsToXlsx_(convertedSpreadsheetId, token);
  } finally {
    DriveApp.getFileById(convertedSpreadsheetId).setTrashed(true);
  }
}

function convertLegacyExcelToGoogleSheets_(sourceFile, token) {
  const mediaBlob = sourceFile.getBlob();
  const mediaBytes = mediaBlob.getBytes();
  const mediaType = excelMimeTypeForName_(sourceFile.getName());
  const metadata = JSON.stringify({
    name: 'TEMP_IMPORT_' + sourceFile.getName(),
    mimeType: GOOGLE_SHEETS_MIME_TYPE
  });
  const initiation = UrlFetchApp.fetch(
    'https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id,name,mimeType',
    {
      method: 'post',
      contentType: 'application/json; charset=UTF-8',
      headers: {
        Authorization: 'Bearer ' + token,
        'X-Upload-Content-Type': mediaType,
        'X-Upload-Content-Length': String(mediaBytes.length)
      },
      payload: metadata,
      muteHttpExceptions: true
    }
  );
  const initiationStatus = initiation.getResponseCode();
  const initiationHeaders = initiation.getHeaders();
  const uploadUrl = initiationHeaders.Location || initiationHeaders.location;
  if (initiationStatus < 200 || initiationStatus >= 300 || !uploadUrl) {
    throw new Error('Không khởi tạo được chuyển đổi ' + sourceFile.getName() +
      ' sang Google Sheets (HTTP ' + initiationStatus + '): ' +
      initiation.getContentText().slice(0, 300));
  }
  const response = UrlFetchApp.fetch(uploadUrl, {
    method: 'put',
    contentType: mediaType,
    headers: { Authorization: 'Bearer ' + token },
    payload: mediaBytes,
    muteHttpExceptions: true
  });
  const status = response.getResponseCode();
  let convertedFile;
  try {
    convertedFile = JSON.parse(response.getContentText());
  } catch (error) {
    throw new Error('Drive không trả JSON khi chuyển đổi ' + sourceFile.getName() +
      ' sang Google Sheets (HTTP ' + status + ').');
  }
  if (status < 200 || status >= 300 || !convertedFile.id) {
    throw new Error('Không chuyển đổi được ' + sourceFile.getName() +
      ' sang Google Sheets (HTTP ' + status + '): ' +
      String(convertedFile.error && convertedFile.error.message ||
        response.getContentText()).slice(0, 300));
  }
  return convertedFile.id;
}

function excelMimeTypeForName_(fileName) {
  const extension = String(fileName || '').match(/\.([^.]+)$/);
  const normalizedExtension = extension ? extension[1].toLowerCase() : '';
  const mimeTypes = {
    xls: XLS_MIME_TYPE,
    xlsx: XLSX_MIME_TYPE,
    xlsm: XLSM_MIME_TYPE,
    xlsb: XLSB_MIME_TYPE
  };
  return mimeTypes[normalizedExtension] || '';
}

function isSupportedExcelSource_(fileName, mimeType) {
  const expectedMimeType = excelMimeTypeForName_(fileName);
  if (!expectedMimeType) return false;
  const actualMimeType = String(mimeType || '').toLowerCase();
  return !actualMimeType || actualMimeType === expectedMimeType.toLowerCase() ||
    actualMimeType === 'application/octet-stream' ||
    actualMimeType === 'application/zip';
}

function isLegacyExcelFile_(fileName) {
  return /\.(xls|xlsb)$/i.test(String(fileName || ''));
}

function isRequiredImageExportSheetName_(name) {
  const normalizedName = String(name || '').normalize('NFKC')
    .replace(/\s+/g, '')
    .trim();
  if (normalizedName.indexOf('不具合写真') !== -1) return true;
  return IMAGE_EXPORT_SHEET_NAMES.some(sheetName =>
    String(sheetName).normalize('NFKC').replace(/\s+/g, '').trim() === normalizedName
  );
}

function extractGoogleSpreadsheetId_(value) {
  const url = String(value || '').trim();
  const spreadsheetMatch = url.match(
    /^https:\/\/(?:docs\.google\.com|sheets\.google\.com)\/spreadsheets\/(?:u\/\d+\/)?d\/([A-Za-z0-9_-]+)/i
  );
  if (spreadsheetMatch) return spreadsheetMatch[1];

  const driveMatch = url.match(
    /^https:\/\/drive\.google\.com\/(?:drive\/u\/\d+\/)?(?:file\/d\/|open\?(?:[^#]*&)?id=|uc\?(?:[^#]*&)?id=)([A-Za-z0-9_-]+)/i
  );
  return driveMatch ? driveMatch[1] : '';
}

function getNextInputRow_(sheet) {
  const lastSheetRow = sheet.getLastRow();
  if (lastSheetRow < 2) return 2;

  const inputValues = sheet.getRange(2, 5, lastSheetRow - 1, 9).getDisplayValues();
  for (let index = inputValues.length - 1; index >= 0; index--) {
    if (inputValues[index].some(value => String(value).trim() !== '')) {
      return index + 3;
    }
  }
  return 2;
}

function setupAutomaticClaimSync() {
  disableAutomaticClaimSync();
  Logger.log('Đã tắt đồng bộ quét nền. Claim mới được ghi trực tiếp khi gửi từ Web App.');
  return { ok: true, automaticBackfillDisabled: true };
}

function disableAutomaticClaimSync() {
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === CLAIM_SYNC_TRIGGER_HANDLER) {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  return { ok: true, automaticBackfillDisabled: true };
}

function backupAndRemoveExactDuplicateClaims() {
  requireLixilUser_();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheets().find(item => item.getSheetId() === SHEET_GID);
    if (!sheet) throw new Error('Không tìm thấy tab Total Claim.');

    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    if (lastRow < 2 || !lastColumn) {
      return { ok: true, duplicateRowsRemoved: 0, backupSheetName: '' };
    }

    const range = sheet.getRange(1, 1, lastRow, lastColumn);
    const values = range.getValues();
    const displayValues = range.getDisplayValues();
    const formulas = range.getFormulas();
    let headerRow = 1;
    for (let index = 0; index < Math.min(5, displayValues.length); index++) {
      const text = displayValues[index].join(' ').toLowerCase();
      const populated = displayValues[index].filter(value => String(value).trim()).length;
      if (/(year|invoice|product|picture)/.test(text) && populated >= 8) {
        headerRow = index + 1;
        break;
      }
    }

    const timeZone = spreadsheet.getSpreadsheetTimeZone();
    const firstRowsBySignature = new Map();
    const duplicateRows = [];
    for (let rowIndex = headerRow; rowIndex < values.length; rowIndex++) {
      const rowValues = values[rowIndex];
      const rowDisplay = displayValues[rowIndex];
      if (!rowDisplay.some(value => String(value).trim())) continue;

      const normalizedValues = rowValues.map(value =>
        value instanceof Date
          ? formatClaimDateForDisplay_(value, timeZone)
          : value
      );
      const signature = JSON.stringify({
        values: normalizedValues,
        formulas: formulas[rowIndex]
      });
      if (firstRowsBySignature.has(signature)) {
        duplicateRows.push(rowIndex + 1);
      } else {
        firstRowsBySignature.set(signature, rowIndex + 1);
      }
    }

    if (!duplicateRows.length) {
      return { ok: true, duplicateRowsRemoved: 0, backupSheetName: '' };
    }

    const backup = sheet.copyTo(spreadsheet);
    const timestamp = Utilities.formatDate(new Date(), timeZone, 'yyyyMMdd_HHmmss');
    const backupSheetName = ('Backup_TotalClaim_' + timestamp).slice(0, 99);
    backup.setName(backupSheetName);

    const groups = [];
    duplicateRows.sort((a, b) => a - b).forEach(rowNumber => {
      const previous = groups[groups.length - 1];
      if (previous && rowNumber === previous.startRow + previous.count) {
        previous.count++;
      } else {
        groups.push({ startRow: rowNumber, count: 1 });
      }
    });
    groups.reverse().forEach(group => {
      const deleteRange = sheet.getRange(group.startRow, 1, group.count, lastColumn);
      if (!deleteRange.canEdit()) {
        throw new Error(
          'Đã tạo bản sao lưu "' + backupSheetName +
          '" nhưng không có quyền xóa các dòng trùng tại hàng ' +
          group.startRow + '-' + (group.startRow + group.count - 1) + '.'
        );
      }
      sheet.deleteRows(group.startRow, group.count);
    });
    SpreadsheetApp.flush();

    const result = {
      ok: true,
      duplicateRowsRemoved: duplicateRows.length,
      backupSheetName: backupSheetName
    };
    Logger.log(JSON.stringify(result));
    return result;
  } finally {
    lock.releaseLock();
  }
}

function syncPendingClaimRows_() {
  disableAutomaticClaimSync();
  return { ok: true, appendedRows: 0, automaticBackfillDisabled: true };
}

function syncAndGetMainSheetSnapshot() {
  return getMainSheetSnapshot();
}

function getMainSheetSnapshot() {
  try {
    const email = requireLixilUser_();
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheets().find(item => item.getSheetId() === SHEET_GID);
    const inputSheet = spreadsheet.getSheets().find(item => item.getSheetId() === INPUT_SHEET_GID);
    if (!sheet || !inputSheet) throw new Error('Không tìm thấy tab Total Claim hoặc DATA Input (W/H).');
    const inputSnapshot = getLatestInputRowsSnapshot_(inputSheet);
    const range = sheet.getDataRange();
    const values = range.getDisplayValues();
    if (!values.length) {
      return {
        ok: true,
        email: email,
        sheetName: sheet.getName(),
        columns: [],
        rows: [],
        inputSnapshot: inputSnapshot,
        lastRow: sheet.getLastRow(),
        updatedAt: new Date().toISOString()
      };
    }

    let headerRowIndex = 0;
    for (let rowIndex = 0; rowIndex < Math.min(5, values.length); rowIndex++) {
      const rowText = values[rowIndex].join(' ').toLowerCase();
      const filled = values[rowIndex].filter(value => String(value).trim()).length;
      if (/(year|invoice|product|picture)/.test(rowText) && filled >= 8) {
        headerRowIndex = rowIndex;
        break;
      }
    }
    const width = Math.max.apply(null, values.map(row => row.length));
    const columns = Array.from({ length: width }, (_, columnIndex) => {
      const label = String(values[headerRowIndex][columnIndex] || '')
        .replace(/[\r\n]+/g, ' ').trim();
      return label || 'Column ' + (columnIndex + 1);
    });
    const dateColumnIndexes = new Set(columns.reduce((indexes, column, columnIndex) => {
      const normalized = normalizeInputMatch_(column);
      if (normalized.includes('DATE') || normalized.includes('NGAY') ||
        normalized.includes('OPEN')) indexes.push(columnIndex);
      return indexes;
    }, []));
    const rawDateValuesByColumn = new Map();
    const sortedDateColumnIndexes = Array.from(dateColumnIndexes).sort((left, right) => left - right);
    for (let index = 0; index < sortedDateColumnIndexes.length;) {
      const firstColumn = sortedDateColumnIndexes[index];
      let lastColumn = firstColumn;
      while (index + 1 < sortedDateColumnIndexes.length &&
        sortedDateColumnIndexes[index + 1] === lastColumn + 1) {
        index++;
        lastColumn = sortedDateColumnIndexes[index];
      }
      const dateValues = sheet.getRange(
        1, firstColumn + 1, values.length, lastColumn - firstColumn + 1
      ).getValues();
      for (let columnOffset = 0; columnOffset <= lastColumn - firstColumn; columnOffset++) {
        const columnValues = new Array(dateValues.length);
        for (let rowIndex = 0; rowIndex < dateValues.length; rowIndex++) {
          columnValues[rowIndex] = dateValues[rowIndex][columnOffset];
        }
        rawDateValuesByColumn.set(firstColumn + columnOffset, columnValues);
      }
      index++;
    }
    const spreadsheetTimeZone = spreadsheet.getSpreadsheetTimeZone();
    const linkColumns = [13, 20].filter(columnIndex => columnIndex < width);
    const linkData = {};
    linkColumns.forEach(columnIndex => {
      const linkRange = sheet.getRange(1, columnIndex + 1, values.length, 1);
      linkData[columnIndex] = {
        formulas: linkRange.getFormulas(),
        richText: linkRange.getRichTextValues()
      };
    });
    const rows = [];
    for (let rowIndex = headerRowIndex + 1; rowIndex < values.length; rowIndex++) {
      const rawRow = values[rowIndex];
      if (!rawRow.some(value => String(value).trim())) continue;
      const item = { __sheetRow: rowIndex + 1 };
      const appSheetLinks = new Set();
      for (let columnIndex = 0; columnIndex < width; columnIndex++) {
        let value = rawRow[columnIndex] || '';
        const label = columns[columnIndex].toLowerCase();
        if (dateColumnIndexes.has(columnIndex)) {
          const dateValues = rawDateValuesByColumn.get(columnIndex);
          const rawValue = dateValues && dateValues[rowIndex];
          value = formatClaimDateForDisplay_(rawValue, spreadsheetTimeZone) || value;
        }
        const columnLinks = linkData[columnIndex];
        const cell = columnLinks && columnLinks.richText[rowIndex] &&
          columnLinks.richText[rowIndex][0];
        let url = cell ? cell.getLinkUrl() || '' : '';
        if (!url && cell && cell.getRuns) {
          const links = cell.getRuns().map(run => run.getLinkUrl()).filter(Boolean);
          url = links[0] || '';
        }
        const formula = columnLinks && columnLinks.formulas[rowIndex]
          ? columnLinks.formulas[rowIndex][0] || ''
          : '';
        const formulaMatch = formula.match(/HYPERLINK\(\s*"([^"]+)"/i);
        if (!url && formulaMatch) url = formulaMatch[1];
        const cellUrls = new Set([url].concat(extractAppSheetUrls_(value), extractAppSheetUrls_(formula))
          .filter(Boolean));
        cellUrls.forEach(cellUrl => {
          if (isAppSheetUrl_(cellUrl)) appSheetLinks.add(cellUrl);
          if (isDirectAppSheetImageUrl_(cellUrl)) {
            if (!item.__appSheetImageUrls) item.__appSheetImageUrls = [];
            if (!item.__appSheetImageUrls.includes(cellUrl)) item.__appSheetImageUrls.push(cellUrl);
          }
        });
        if (columnIndex === 20 || label === 'picture') {
          if (url) value = url;
          else if (/^có$/i.test(value)) value =
            'https://docs.google.com/spreadsheets/d/' + SPREADSHEET_ID +
            '/edit?gid=' + SHEET_GID + '#gid=' + SHEET_GID + '&range=U' + (rowIndex + 1);
          else if (!value || /^không$/i.test(value)) value = 'Không';
        }
        item[columns[columnIndex]] = value;
      }
      item.__appSheetLinks = Array.from(appSheetLinks);
      rows.push(item);
    }
    return {
      ok: true,
      email: email,
      sheetName: sheet.getName(),
      columns: columns,
      rows: rows,
      inputSnapshot: inputSnapshot,
      lastRow: sheet.getLastRow(),
      updatedAt: new Date().toISOString()
    };
  } catch (error) {
    return { ok: false, message: String(error && error.message ? error.message : error) };
  }
}

function getLatestInputRowsSnapshot_(sheet) {
  const inputColumns = [
    'Open Date (DD/MM/YY)', 'Invoice No 1', 'Invoice No 2', 'Invoice No 3',
    'Invoice No 4', 'Product Code', 'Qty. (set)', 'Master', 'Phenomenon'
  ];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { sheetName: sheet.getName(), columns: inputColumns, rows: [] };
  }

  const values = sheet.getRange(2, 5, lastRow - 1, inputColumns.length).getDisplayValues();
  const rows = [];
  for (let index = values.length - 1; index >= 0 && rows.length < 10; index--) {
    if (!values[index].some(value => String(value).trim())) continue;
    const item = { __sheetRow: index + 2 };
    inputColumns.forEach((column, columnIndex) => {
      item[column] = values[index][columnIndex] || '';
    });
    rows.push(item);
  }
  return {
    sheetName: sheet.getName(),
    columns: inputColumns,
    rows: rows.reverse()
  };
}

function deleteInputClaimRecords(selections) {
  requireLixilUser_();
  if (!Array.isArray(selections) || selections.length < 1 || selections.length > 10) {
    throw new Error('Chọn từ 1 đến 10 dòng dữ liệu nguồn cần xóa.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const inputSheet = spreadsheet.getSheets().find(item => item.getSheetId() === INPUT_SHEET_GID);
    const mainSheet = spreadsheet.getSheets().find(item => item.getSheetId() === SHEET_GID);
    if (!inputSheet || !mainSheet) {
      throw new Error('Không tìm thấy tab DATA Input (W/H) hoặc Total Claim.');
    }

    const mainSchema = getMainSheetInputSchema_(mainSheet);
    const inputLastRow = inputSheet.getLastRow();
    const inputRows = inputLastRow >= 2
      ? inputSheet.getRange(2, 5, inputLastRow - 1, 9).getDisplayValues()
      : [];
    const expectedByRow = new Map();
    const selectedKeys = new Set();
    selections.forEach((selection, index) => {
      const rowNumber = Number(selection && selection.sheetRow);
      const invoice = String(selection && selection.invoice || '').trim();
      const product = String(selection && selection.product || '').trim();
      const date = String(selection && selection.date || '').trim();
      if (!Number.isInteger(rowNumber) || rowNumber < 2 ||
        rowNumber > inputLastRow || !invoice || !product || !date) {
        throw new Error('Thông tin dòng nguồn ' + (index + 1) +
          ' không hợp lệ; hãy tải lại dữ liệu.');
      }
      const key = [
        normalizeInputDateMatch_(date),
        normalizeInputMatch_(invoice),
        normalizeInputMatch_(product)
      ].join('|');
      if (expectedByRow.has(rowNumber) || selectedKeys.has(key)) {
        throw new Error('Có dòng nguồn hoặc claim bị chọn lặp; hãy tải lại và chọn lại.');
      }
      expectedByRow.set(rowNumber, { invoice: invoice, product: product, date: date, key: key });
      selectedKeys.add(key);
    });

    const selectedInputRows = Array.from(expectedByRow.keys()).sort((a, b) => a - b);
    selectedInputRows.forEach(rowNumber => {
      const expected = expectedByRow.get(rowNumber);
      const row = inputRows[rowNumber - 2];
      const invoice = row.slice(1, 5).map(value => String(value || '').trim())
        .filter(value => value && value !== '-').join('');
      const key = [
        normalizeInputDateMatch_(row[0]),
        normalizeInputMatch_(invoice),
        normalizeInputMatch_(row[5])
      ].join('|');
      if (key !== expected.key) {
        throw new Error('Dòng nguồn ' + rowNumber +
          ' đã thay đổi; hãy tải lại dữ liệu rồi chọn lại dòng cần xóa.');
      }
    });

    const mainLastRow = mainSheet.getLastRow();
    const mainValues = mainLastRow > mainSchema.headerRow
      ? mainSheet.getRange(
        mainSchema.headerRow + 1, 1,
        mainLastRow - mainSchema.headerRow, mainSchema.lastColumn
      ).getValues()
      : [];
    const spreadsheetTimeZone = spreadsheet.getSpreadsheetTimeZone();
    const mainRowsByKey = new Map();
    mainValues.forEach((row, index) => {
      const invoice = normalizeInputMatch_(row[mainSchema.invoiceColumn - 1]);
      const product = normalizeInputMatch_(row[mainSchema.productColumn - 1]);
      if (!invoice || !product) return;
      const key = [
        normalizeInputDateMatch_(
          formatClaimDateForDisplay_(row[mainSchema.dateColumn - 1], spreadsheetTimeZone)
        ),
        invoice,
        product
      ].join('|');
      if (!mainRowsByKey.has(key)) mainRowsByKey.set(key, []);
      mainRowsByKey.get(key).push(index + mainSchema.headerRow + 1);
    });

    const matchedMainRows = [];
    selectedKeys.forEach(key => {
      const matches = mainRowsByKey.get(key) || [];
      if (matches.length > 1) {
        throw new Error('Có ' + matches.length +
          ' dòng Total Claim cùng khớp với một dòng nguồn. Không xóa để tránh xóa nhầm.');
      }
      if (matches.length === 1) matchedMainRows.push(matches[0]);
    });

    const protectedInputRows = selectedInputRows.filter(rowNumber =>
      !inputSheet.getRange(rowNumber, 1, 1, inputSheet.getMaxColumns()).canEdit()
    );
    if (protectedInputRows.length) {
      throw new Error('Bạn không có quyền xóa dòng ' + protectedInputRows.join(', ') +
        ' trong tab DATA Input (W/H).');
    }
    const protectedMainRows = matchedMainRows.filter(rowNumber =>
      !mainSheet.getRange(rowNumber, 1, 1, mainSheet.getMaxColumns()).canEdit()
    );
    if (protectedMainRows.length) {
      throw new Error('Bạn không có quyền xóa claim ở dòng ' + protectedMainRows.join(', ') +
        ' trong tab Total Claim.');
    }

    matchedMainRows.sort((a, b) => b - a).forEach(rowNumber => mainSheet.deleteRow(rowNumber));
    selectedInputRows.sort((a, b) => b - a).forEach(rowNumber => inputSheet.deleteRow(rowNumber));
    SpreadsheetApp.flush();
    return {
      ok: true,
      deletedInputRows: selectedInputRows.length,
      deletedMainRows: matchedMainRows.length,
      message: 'Đã xóa ' + selectedInputRows.length + ' dòng trong DATA Input (W/H)' +
        (matchedMainRows.length
          ? ' và ' + matchedMainRows.length + ' claim khớp duy nhất trong Total Claim.'
          : '. Không có claim khớp duy nhất trong Total Claim.')
    };
  } finally {
    lock.releaseLock();
  }
}

function deleteClaimRecords(selections) {
  requireLixilUser_();
  if (!Array.isArray(selections) || selections.length < 1 || selections.length > 500) {
    throw new Error('Chọn từ 1 đến 500 dòng cần xóa.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const mainSheet = spreadsheet.getSheets().find(item => item.getSheetId() === SHEET_GID);
    const inputSheet = spreadsheet.getSheets().find(item => item.getSheetId() === INPUT_SHEET_GID);
    if (!mainSheet || !inputSheet) {
      throw new Error('Không tìm thấy tab Total Claim hoặc DATA Input (W/H).');
    }

    const schema = getMainSheetInputSchema_(mainSheet);
    const expectedByRow = new Map();
    selections.forEach((selection, index) => {
      const row = Number(selection && selection.sheetRow);
      const invoice = String(selection && selection.invoice || '').trim();
      const product = String(selection && selection.product || '').trim();
      const date = String(selection && selection.date || '').trim();
      if (!Number.isInteger(row) || row <= schema.headerRow ||
        !invoice || !product || !date) {
        throw new Error('Thông tin dòng ' + (index + 1) + ' không hợp lệ; hãy tải lại dữ liệu.');
      }
      if (expectedByRow.has(row)) {
        throw new Error('Dữ liệu gửi có số dòng bị lặp: ' + row + '.');
      }
      expectedByRow.set(row, {
        invoice: invoice,
        product: product,
        date: date,
        key: [
          normalizeInputDateMatch_(date),
          normalizeInputMatch_(invoice),
          normalizeInputMatch_(product)
        ].join('|')
      });
    });

    const lastMainRow = mainSheet.getLastRow();
    const selectedRows = Array.from(expectedByRow.keys()).sort((a, b) => a - b);
    if (selectedRows[selectedRows.length - 1] > lastMainRow) {
      throw new Error('Một hoặc nhiều dòng đã thay đổi. Hãy cập nhật dữ liệu rồi thử lại.');
    }
    const spreadsheetTimeZone = spreadsheet.getSpreadsheetTimeZone();
    const verifiedRows = selectedRows.map(rowNumber => {
      const expected = expectedByRow.get(rowNumber);
      const values = mainSheet.getRange(rowNumber, 1, 1, schema.lastColumn)
        .getValues()[0];
      const currentKey = [
        normalizeInputDateMatch_(
          formatClaimDateForDisplay_(values[schema.dateColumn - 1], spreadsheetTimeZone)
        ),
        normalizeInputMatch_(values[schema.invoiceColumn - 1]),
        normalizeInputMatch_(values[schema.productColumn - 1])
      ].join('|');
      if (currentKey !== expected.key) {
        throw new Error('Dòng ' + rowNumber +
          ' đã thay đổi. Hãy cập nhật dữ liệu rồi chọn lại dòng cần xóa.');
      }
      return { rowNumber: rowNumber, key: expected.key };
    });

    const inputLastRow = inputSheet.getLastRow();
    const inputValues = inputLastRow >= 2
      ? inputSheet.getRange(2, 5, inputLastRow - 1, 9).getDisplayValues()
      : [];
    const selectedKeys = new Set(verifiedRows.map(item => item.key));
    const matchingInputRows = [];
    inputValues.forEach((row, index) => {
      const inputInvoice = row.slice(1, 5).map(value => String(value || '').trim())
        .filter(Boolean).join('');
      const inputKey = [
        normalizeInputDateMatch_(row[0]),
        normalizeInputMatch_(inputInvoice),
        normalizeInputMatch_(row[5])
      ].join('|');
      if (selectedKeys.has(inputKey)) matchingInputRows.push(index + 2);
    });

    const protectedMainRows = verifiedRows
      .filter(item => !mainSheet.getRange(item.rowNumber, 1, 1, mainSheet.getMaxColumns()).canEdit())
      .map(item => item.rowNumber);
    if (protectedMainRows.length) {
      throw new Error('Bạn không có quyền xóa dòng ' +
        protectedMainRows.join(', ') + ' trong tab Total Claim.');
    }
    const protectedInputRows = matchingInputRows.filter(rowNumber =>
      !inputSheet.getRange(rowNumber, 1, 1, inputSheet.getMaxColumns()).canEdit()
    );
    if (protectedInputRows.length) {
      throw new Error('Bạn không có quyền xóa dòng nguồn ' +
        protectedInputRows.join(', ') + ' trong tab DATA Input (W/H).');
    }

    verifiedRows.sort((a, b) => b.rowNumber - a.rowNumber)
      .forEach(item => mainSheet.deleteRow(item.rowNumber));
    matchingInputRows.sort((a, b) => b - a).forEach(rowNumber => inputSheet.deleteRow(rowNumber));
    SpreadsheetApp.flush();
    return {
      ok: true,
      deletedMainRows: verifiedRows.length,
      deletedInputRows: matchingInputRows.length,
      message: 'Đã xóa ' + verifiedRows.length + ' claim' +
        (matchingInputRows.length
          ? ' và ' + matchingInputRows.length + ' dòng dữ liệu nguồn.'
          : '. Không tìm thấy dòng nguồn khớp trong DATA Input (W/H).')
    };
  } finally {
    lock.releaseLock();
  }
}

function exportPendingImageSheets(maxNewExports) {
  const snapshot = getMainSheetSnapshot();
  if (!snapshot.ok) {
    throw new Error(snapshot.message || 'Không đọc được dữ liệu để xuất Google Sheets.');
  }
  const normalized = value => String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  const pictureColumn = snapshot.columns.find(column =>
    normalized(column) === 'picture'
  ) || snapshot.columns[20];
  const rows = snapshot.rows.map(row => {
    const inputRow = Array(10).fill('');
    inputRow[9] = pictureColumn ? row[pictureColumn] || '' : '';
    return inputRow;
  });
  const exportFolder = DriveApp.getFolderById(AUTO_SHEETS_EXPORT_FOLDER_ID);
  const folderFiles = exportFolder.getFiles();
  while (folderFiles.hasNext()) {
    const file = folderFiles.next();
    if (!isLegacyExcelFile_(file.getName())) continue;
    const inputRow = Array(10).fill('');
    inputRow[9] = 'https://drive.google.com/open?id=' + file.getId();
    rows.push(inputRow);
  }
  const requestedLimit = Number(maxNewExports);
  const exportLimit = Number.isInteger(requestedLimit) && requestedLimit > 0
    ? requestedLimit
    : 10;
  return exportInputGoogleSheets_(rows, exportLimit);
}

function getDriveWorkbookManifestForLocalApi() {
  requireLixilUser_();
  const folder = DriveApp.getFolderById(AUTO_SHEETS_EXPORT_FOLDER_ID);
  const iterator = folder.getFiles();
  const files = [];
  while (iterator.hasNext()) {
    const file = iterator.next();
    const name = file.getName();
    const mimeType = String(file.getMimeType() || '').toLowerCase();
    const isExcelFile = /\.(xlsx|xlsm)$/i.test(name) &&
      [
        XLSX_MIME_TYPE.toLowerCase(),
        'application/vnd.ms-excel.sheet.macroenabled.12'
      ].indexOf(mimeType) !== -1;
    if (!isExcelFile) continue;
    files.push({
      id: file.getId(),
      name: name,
      size: file.getSize(),
      updatedAt: file.getLastUpdated().getTime(),
      mimeType: file.getMimeType()
    });
  }
  files.sort((left, right) =>
    right.updatedAt - left.updatedAt || left.name.localeCompare(right.name)
  );
  return { ok: true, files: files };
}

function getDriveWorkbookForLocalApi_(fileId) {
  requireLixilUser_();
  const id = String(fileId || '').trim();
  if (!/^[A-Za-z0-9_-]{10,}$/.test(id)) {
    throw new Error('ID workbook không hợp lệ.');
  }
  const file = DriveApp.getFileById(id);
  const parents = file.getParents();
  let isInExportFolder = false;
  while (parents.hasNext()) {
    if (parents.next().getId() === AUTO_SHEETS_EXPORT_FOLDER_ID) {
      isInExportFolder = true;
      break;
    }
  }
  if (!isInExportFolder) {
    throw new Error('Workbook không nằm trong thư mục Drive xuất đã cấu hình.');
  }
  const mimeType = String(file.getMimeType() || '');
  const lowerMimeType = mimeType.toLowerCase();
  const isExcelFile = /\.(xlsx|xlsm)$/i.test(file.getName()) &&
    [
      XLSX_MIME_TYPE.toLowerCase(),
      'application/vnd.ms-excel.sheet.macroenabled.12'
    ].indexOf(lowerMimeType) !== -1;
  if (!isExcelFile) {
    throw new Error('File trong thư mục không phải workbook .xlsx/.xlsm.');
  }
  return file;
}

function getDriveWorkbookPayloadForLocalApi(fileId) {
  const file = getDriveWorkbookForLocalApi_(fileId);
  const blob = file.getBlob();
  return {
    id: file.getId(),
    name: file.getName(),
    mimeType: file.getMimeType(),
    base64: Utilities.base64Encode(blob.getBytes())
  };
}

function getDriveWorkbookImageRecordsForSheetFallback(fileId) {
  const file = getDriveWorkbookForLocalApi_(fileId);
  const fileUrl = file.getUrl();
  const records = parseExcelImageRecords_(
    file.getBlob().setContentType('application/zip'),
    file.getName().replace(/\.(xlsx|xlsm)$/i, ''),
    fileUrl,
    fileUrl,
    file.getId()
  );
  return {
    ok: true,
    fileName: file.getName(),
    records: records
  };
}

function diagnoseImageSpreadsheet(sourceUrl) {
  const sourceId = extractGoogleSpreadsheetId_(sourceUrl);
  if (!sourceId) throw new Error('URL không phải Google Sheets hợp lệ.');

  const sourceFile = DriveApp.getFileById(sourceId);
  if (sourceFile.getMimeType() !== GOOGLE_SHEETS_MIME_TYPE) {
    throw new Error('Tệp nguồn không phải Google Sheets.');
  }
  const exportResult = exportInputGoogleSheets_([['', '', '', '', '', '', '', '', '', sourceUrl]], 1);
  const propertyKey = 'AUTO_SHEETS_EXPORT_' + sourceId;
  const exportedFileId = PropertiesService.getScriptProperties().getProperty(propertyKey);
  if (!exportedFileId) {
    const exportError = exportResult.exportErrors.map(item => item.message).join(' · ');
    throw new Error('Không tìm thấy file XLSX đã xuất.' +
      (exportError ? ' Lỗi export: ' + exportError : ''));
  }

  const exportedFile = DriveApp.getFileById(exportedFileId);
  const blob = exportedFile.getBlob().setContentType('application/zip');
  const entries = new Map(Utilities.unzip(blob).map(part => [part.getName(), part]));
  const workbook = parseXmlEntry_(entries, 'xl/workbook.xml');
  const sheetsNode = findXmlChild_(workbook.getRootElement(), 'sheets');
  const sheetNames = sheetsNode
    ? findXmlChildren_(sheetsNode, 'sheet').map(node => node.getAttribute('name').getValue())
    : [];
  const attachmentSheetFound = sheetNames.some(isAttachmentImageSheetName_);
  const drawingFiles = Array.from(entries.keys()).filter(path =>
    /^xl\/drawings\/drawing\d+\.xml$/i.test(path)
  );
  const embeddedImageFiles = Array.from(entries.keys()).filter(path =>
    /^xl\/media\//i.test(path)
  );
  const records = parseExcelImageRecords_(
    blob,
    exportedFile.getName().replace(/\.(xlsx|xlsm)$/i, ''),
    'https://drive.google.com/open?id=' + encodeURIComponent(exportedFileId),
    exportedFile.getUrl(),
    exportedFileId
  );
  const invoiceQuery = normalizedImageSearch_('VSE6841-1');
  const matchingRecords = records.filter(record =>
    normalizedImageSearch_([
      record.details && record.details['Invoice No'],
      record.details && record.details['Product Code'],
      record.details && record.details['Report No'],
      record.group_name
    ].join(' ')).includes(invoiceQuery) ||
    normalizedImageSearch_(normalizeInvoiceAlias_(
      record.details && record.details['Invoice No']
    )).includes(invoiceQuery)
  );
  return {
    source: {
      id: sourceId,
      name: sourceFile.getName(),
      mimeType: sourceFile.getMimeType(),
      updatedAt: sourceFile.getLastUpdated().toISOString()
    },
    export: {
      fileId: exportedFileId,
      name: exportedFile.getName(),
      size: exportedFile.getSize(),
      exportedOrReused: exportResult.exportedFiles.length > 0
    },
    workbook: {
      sheetNames: sheetNames,
      attachmentSheetFound: attachmentSheetFound,
      drawingCount: drawingFiles.length,
      embeddedImageCount: embeddedImageFiles.length
    },
    parser: {
      parsedGroups: records.length,
      matchingGroupsForVSE6841_1: matchingRecords.length,
      matchingDetails: matchingRecords.slice(0, 5).map(record => record.details)
    },
    exportErrors: exportResult.exportErrors
  };
}



function getPersistentImageIndexSheet_() {
  const properties = PropertiesService.getScriptProperties();
  const storedId = properties.getProperty(IMAGE_INDEX_PROPERTY_KEY);
  if (storedId) {
    try {
      const spreadsheet = SpreadsheetApp.openById(storedId);
      const sheet = spreadsheet.getSheetByName(IMAGE_INDEX_SHEET_NAME);
      if (sheet) return sheet;
    } catch (error) {
      console.warn('Không mở được Sheet chỉ mục ảnh cũ; sẽ tạo lại: ' +
        String(error && error.message ? error.message : error));
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const currentId = properties.getProperty(IMAGE_INDEX_PROPERTY_KEY);
    if (currentId) {
      try {
        const existing = SpreadsheetApp.openById(currentId)
          .getSheetByName(IMAGE_INDEX_SHEET_NAME);
        if (existing) return existing;
      } catch (error) {
        console.warn('Sheet chỉ mục ảnh cần được tạo lại: ' +
          String(error && error.message ? error.message : error));
      }
    }

    const folder = DriveApp.getFolderById(PERSISTENT_IMAGE_FOLDER_ID);
    const spreadsheet = SpreadsheetApp.create('LIXIL - Persistent Image Index');
    const spreadsheetFile = DriveApp.getFileById(spreadsheet.getId());
    spreadsheetFile.moveTo(folder);
    let sheet = spreadsheet.getSheetByName(IMAGE_INDEX_SHEET_NAME);
    if (!sheet) sheet = spreadsheet.insertSheet(IMAGE_INDEX_SHEET_NAME);
    sheet.getRange(1, 1, 1, 8).setValues([[
      'sourceFileId',
      'sourceUpdatedAt',
      'sourceSize',
      'parserVersion',
      'batchId',
      'recordJson',
      'imageFileIdsJson',
      'storedAt'
    ]]);
    properties.setProperty(IMAGE_INDEX_PROPERTY_KEY, spreadsheet.getId());
    return sheet;
  } finally {
    lock.releaseLock();
  }
}

function readPersistentImageRecords_(files) {
  const sheet = getPersistentImageIndexSheet_();
  const values = sheet.getDataRange().getValues();
  const expected = new Map(files.map(file => [file.id, file]));
  const latestBatchByFile = new Map();
  const minCompatibleVersion = 8;
  const forceReindexBefore = Number(
    PropertiesService.getScriptProperties().getProperty('FORCE_REINDEX_BEFORE_TS')
  ) || 0;
  for (let index = 1; index < values.length; index++) {
    const row = values[index];
    const file = expected.get(String(row[0] || ''));
    const version = Number(row[3]);
    const storedAtMs = Date.parse(String(row[7] || '')) || 0;
    if (!file || Number(row[1]) !== Number(file.updatedAt) ||
      Number(row[2]) !== Number(file.size) ||
      !Number.isFinite(version) || version < minCompatibleVersion || version > IMAGE_PARSER_VERSION ||
      (forceReindexBefore && storedAtMs < forceReindexBefore)) {
      continue;
    }
    const batchId = String(row[4] || '');
    const latest = latestBatchByFile.get(file.id);
    if (!latest || version > latest.version || (version === latest.version && batchId > latest.batchId)) {
      latestBatchByFile.set(file.id, { version: version, batchId: batchId });
    }
  }

  const recordsByFile = new Map();
  for (let index = 1; index < values.length; index++) {
    const row = values[index];
    const fileId = String(row[0] || '');
    const file = expected.get(fileId);
    const latest = latestBatchByFile.get(fileId);
    if (!file || !latest || Number(row[1]) !== Number(file.updatedAt) ||
      Number(row[2]) !== Number(file.size) || Number(row[3]) !== latest.version ||
      String(row[4] || '') !== latest.batchId) {
      continue;
    }
    const record = JSON.parse(String(row[5] || '{}'));
    if (!recordsByFile.has(fileId)) recordsByFile.set(fileId, []);
    if (record.__processedMarker === true) continue;
    const details = record.details || {};
    const isWestIncomplete = latest.version < IMAGE_PARSER_VERSION && (
      /WEST/i.test(String(details.Warehouse || '')) &&
      (!details['Invoice No'] || !details['Product Code'] || /^\d+-\d+$/.test(String(details['Product Code'] || '')))
    );
    if (isWestIncomplete) {
      recordsByFile.set(fileId, null);
      continue;
    }
    if (recordsByFile.get(fileId) === null) continue;
    const imageIds = JSON.parse(String(row[6] || '[]'));
    // Dùng tham số export=view để lấy luồng dữ liệu (stream) ảnh trực tiếp
    // ĐOẠN MỚI CHUẨN
    const imageUrls = imageIds.map(id =>
      // Dùng link thumbnail chuẩn của Google, sz=w500 để lấy kích thước rộng 500px, đủ nét cho khung ảnh
      'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w500'
    );
    record.image_urls = imageUrls;
    record.image_url = imageUrls[0] || '';
    record.image_original_urls = imageIds.map(id =>
      // Ảnh gốc dùng tham số s0 (size 0) để lấy ảnh chất lượng cao nhất khi click phóng to
      'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=s0'
    );
    recordsByFile.get(fileId).push(record);
  }
  const recordsByFileOut = new Map();
  recordsByFile.forEach((value, key) => {
    if (value !== null) recordsByFileOut.set(key, value);
  });
  return recordsByFileOut;
}

function getImageDatabaseSnapshot(maxRecords, includeAppSheet, refresh, fileIds, persist, search, cacheOnly) {
  requireLixilUser_();
  const errors = [];
  const allFiles = getImageAttachmentFiles_(errors, refresh === true);
  const requestedIds = Array.isArray(fileIds)
    ? new Set(fileIds.map(id => String(id || '').trim()).filter(Boolean))
    : null;
  if (requestedIds && requestedIds.size > 2000) {
    throw new Error('Danh sách workbook cần đồng bộ vượt quá 2.000 file.');
  }
  if (requestedIds && Array.from(requestedIds).some(id =>
    !/^[A-Za-z0-9_-]{10,}$/.test(id)
  )) {
    throw new Error('Danh sách workbook chứa ID file không hợp lệ.');
  }
  const files = requestedIds
    ? allFiles.filter(file => requestedIds.has(file.id))
    : allFiles;
  const availableIds = new Set(allFiles.map(file => file.id));
  if (requestedIds) {
    requestedIds.forEach(id => {
      if (!availableIds.has(id)) errors.push(id + ': không còn trong thư mục ảnh Drive.');
    });
  }

  const recordsByFile = readPersistentImageRecords_(files);
  const records = [];
  const processedFileIds = [];
  const persistentFileIds = [];
  files.forEach(file => {
    const cachedRecords = recordsByFile.get(file.id);
    if (cachedRecords) {
      records.push.apply(records, cachedRecords);
      processedFileIds.push(file.id);
      persistentFileIds.push(file.id);
      return;
    }
    if (cacheOnly === true) return;

    try {
      const driveFile = DriveApp.getFileById(file.id);
      const parsedRecords = parseExcelImageRecords_(
        driveFile.getBlob().setContentType('application/zip'),
        driveFile.getName().replace(/\.(xlsx|xlsm)$/i, ''),
        driveFile.getUrl(),
        driveFile.getUrl(),
        driveFile.getId()
      );
      const savedRecords = persistExcelImageRecords_(file, parsedRecords);
      records.push.apply(records, savedRecords);
      processedFileIds.push(file.id);
      persistentFileIds.push(file.id);
    } catch (error) {
      errors.push(file.name + ': ' +
        String(error && error.message ? error.message : error));
    }
  });
  if (includeAppSheet === true) {
    const snapshot = getMainSheetSnapshot();
    if (!snapshot || snapshot.ok !== true) {
      errors.push('Không đọc được ảnh AppSheet: ' +
        String(snapshot && snapshot.message || 'Không nhận được dữ liệu Sheet.'));
    } else {
      const findColumn = pattern =>
        snapshot.columns.find(column => pattern.test(String(column || ''))) || '';
      const pictureColumn = findColumn(/picture/i);
      const columnMap = {
        invoiceColumn: findColumn(/invoice/i),
        productColumn: findColumn(/product\s*(?:code|no)|商品コード|商品バーコード/i),
        openDateColumn: findColumn(/open\s*date/i),
        containerColumn: findColumn(/container\s*no/i),
        defectQtyColumn: findColumn(/defect\s*qty/i),
        reportColumn: findColumn(/report\s*no/i),
        warehouseColumn: findColumn(/warehouse/i)
      };
      records.push.apply(
        records,
        getAppSheetImageRecords_(snapshot, pictureColumn, columnMap)
      );
    }
  }

  return {
    ok: errors.length === 0,
    records: records,
    errors: errors,
    processedFileIds: processedFileIds,
    persistentFileIds: persistentFileIds,
    totalFiles: files.length
  };
}

function persistExcelImageRecords_(sourceFile, records) {
  const sheet = getPersistentImageIndexSheet_();
  const createdFileIds = [];
  let indexCommitted = false;
  const lock = LockService.getScriptLock();
  let lockAcquired = false;
  try {
    const folder = DriveApp.getFolderById(PERSISTENT_IMAGE_FOLDER_ID);
    const batchId = Date.now() + '_' + Utilities.getUuid();
    const storedAt = new Date().toISOString();
    const rowsToAppend = [];
    const hashToFileId = new Map();
    const outputRecords = records.map((record, recordIndex) => {
      const imageIds = [];
      const imageUrls = record.image_urls || (record.image_url ? [record.image_url] : []);
      const imageHashes = Array.isArray(record.image_hashes) ? record.image_hashes : [];
      imageUrls.forEach((dataUrl, imageIndex) => {
        const match = String(dataUrl).match(/^data:([^;]+);base64,([\s\S]+)$/);
        if (!match) {
          throw new Error('Ảnh trong workbook không có định dạng base64 hợp lệ.');
        }
        const mimeType = match[1];
        const decodedBytes = Utilities.base64Decode(match[2]);
        const imageHash = imageHashes[imageIndex] || computeImageSha256_(decodedBytes);
        const existingId = hashToFileId.get(imageHash);
        if (existingId) {
          if (imageIds.indexOf(existingId) === -1) imageIds.push(existingId);
          return;
        }
        const extension = imageExtensionFromMimeType_(mimeType);
        const fileName = [
          safeImageFilePart_(sourceFile.id),
          safeImageFilePart_(record.details && record.details['Invoice No']),
          safeImageFilePart_(record.details && record.details['Product Code']),
          String(recordIndex + 1),
          String(imageIndex + 1)
        ].filter(Boolean).join('_') + '.' + extension;
        const imageFile = folder.createFile(
          Utilities.newBlob(decodedBytes, mimeType, fileName)
        );
        const createdId = imageFile.getId();
        hashToFileId.set(imageHash, createdId);
        createdFileIds.push(createdId);
        imageIds.push(createdId);
      });
      const storedRecord = Object.assign({}, record, {
        image_urls: [],
        image_url: '',
        image_original_urls: []
      });
      delete storedRecord.image_hashes;
      rowsToAppend.push([
        sourceFile.id,
        Number(sourceFile.updatedAt),
        Number(sourceFile.size),
        IMAGE_PARSER_VERSION,
        batchId,
        JSON.stringify(storedRecord),
        JSON.stringify(imageIds),
        storedAt
      ]);
      const thumbnails = imageIds.map(id =>
        'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w500'
      );

      return Object.assign({}, record, {
        image_urls: thumbnails,
        image_url: thumbnails[0] || '',
        image_original_urls: imageIds.map(id =>
          'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=s0'
        )
      });
    });

    if (!rowsToAppend.length) {
      rowsToAppend.push([
        sourceFile.id,
        Number(sourceFile.updatedAt),
        Number(sourceFile.size),
        IMAGE_PARSER_VERSION,
        batchId,
        JSON.stringify({ __processedMarker: true }),
        '[]',
        storedAt
      ]);
    }

    lock.waitLock(30000);
    lockAcquired = true;
    const indexValues = sheet.getDataRange().getValues();
    const oldRows = [];
    for (let index = 1; index < indexValues.length; index++) {
      if (String(indexValues[index][0] || '') === sourceFile.id) oldRows.push(index + 1);
    }
    if (rowsToAppend.length) {
      const firstNewRow = sheet.getLastRow() + 1;
      sheet.getRange(firstNewRow, 1, rowsToAppend.length, 8).setValues(rowsToAppend);
      indexCommitted = true;
    }
    if (oldRows.length) {
      let cursor = oldRows.length - 1;
      while (cursor >= 0) {
        let startRow = oldRows[cursor];
        let endRow = startRow;
        cursor--;
        while (cursor >= 0 && oldRows[cursor] === startRow - 1) {
          startRow = oldRows[cursor];
          cursor--;
        }
        try {
          sheet.deleteRows(startRow, endRow - startRow + 1);
        } catch (error) {
          console.warn('Không xóa được dòng chỉ mục ảnh cũ: ' +
            String(error && error.message ? error.message : error));
        }
      }
      let trashedCount = 0;
      oldRows.forEach(rowNumber => {
        if (trashedCount >= 10) return;
        try {
          const previousImageIds = JSON.parse(String(indexValues[rowNumber - 1][6] || '[]'));
          previousImageIds.forEach(id => {
            if (trashedCount >= 10) return;
            if (createdFileIds.indexOf(id) === -1) {
              try {
                DriveApp.getFileById(id).setTrashed(true);
                trashedCount++;
              } catch (error) { }
            }
          });
        } catch (error) { }
      });
    }
    return outputRecords;
  } catch (error) {
    if (!indexCommitted) {
      createdFileIds.forEach(id => {
        try {
          DriveApp.getFileById(id).setTrashed(true);
        } catch (cleanupError) {
          console.warn('Không dọn được ảnh tạo dở ' + id + ': ' +
            String(cleanupError && cleanupError.message ? cleanupError.message : cleanupError));
        }
      });
    }
    throw error;
  } finally {
    if (lockAcquired) lock.releaseLock();
  }
}

function safeImageFilePart_(value) {
  return String(value || '').trim().replace(/[^A-Za-z0-9_-]+/g, '_').slice(0, 70);
}

function imageExtensionFromMimeType_(mimeType) {
  const extensions = {
    'image/jpeg': 'jpg',
    'image/png': 'png',
    'image/gif': 'gif',
    'image/bmp': 'bmp',
    'image/webp': 'webp',
    'image/tiff': 'tif'
  };
  return extensions[mimeType] || 'jpg';
}

function getImageAttachmentManifest(refresh) {
  requireLixilUser_();
  const errors = [];
  const files = getImageAttachmentFiles_(errors, refresh === true);
  return {
    ok: errors.length === 0,
    fileManifest: files.map(file => ({
      id: file.id,
      name: file.name,
      updatedAt: file.updatedAt,
      size: file.size
    })),
    errors: errors
  };
}

function isVerifiedPersistentImageFile_(fileId) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'pimg_ok_' + fileId;
  const cached = cache.get(cacheKey);
  if (cached === '1') return true;
  if (cached === '0') return false;
  const file = DriveApp.getFileById(fileId);
  const parents = file.getParents();
  let isPersistentImage = false;
  while (parents.hasNext()) {
    if (parents.next().getId() === PERSISTENT_IMAGE_FOLDER_ID) {
      isPersistentImage = true;
      break;
    }
  }
  const valid = isPersistentImage && /^image\//i.test(file.getMimeType());
  cache.put(cacheKey, valid ? '1' : '0', 21600);
  return valid;
}

function getImageBase64DataUrl(fileId) {
  requireLixilUser_();
  const id = String(fileId || '').trim();
  if (!/^[A-Za-z0-9_-]{10,}$/.test(id)) {
    throw new Error('ID ảnh không hợp lệ.');
  }
  if (!isVerifiedPersistentImageFile_(id)) {
    throw new Error('File không phải ảnh trong kho ảnh đã lưu.');
  }
  const response = UrlFetchApp.fetch(
    'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=s0',
    {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    }
  );
  const status = response.getResponseCode();
  if (status < 200 || status >= 300) {
    throw new Error('Drive trả về mã HTTP ' + status + '.');
  }
  const blob = response.getBlob();
  const mimeType = String(blob.getContentType() || '').split(';')[0].trim();
  if (!/^image\/[a-z0-9.+-]+$/i.test(mimeType)) {
    throw new Error('Drive không trả về dữ liệu ảnh hợp lệ.');
  }
  return 'data:' + mimeType + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

function getImagePreviewDataUrls(fileIds) {
  requireLixilUser_();
  if (!Array.isArray(fileIds) || fileIds.length > 24) {
    throw new Error('Danh sách ảnh xem trước không hợp lệ.');
  }

  const dataUrls = {};
  const errors = {};
  const uniqueIds = Array.from(new Set(fileIds.map(id => String(id || '').trim())));
  const validIds = [];
  uniqueIds.forEach(id => {
    if (!/^[A-Za-z0-9_-]{10,}$/.test(id)) {
      errors[id] = 'ID file không hợp lệ.';
      return;
    }
    try {
      if (!isVerifiedPersistentImageFile_(id)) {
        errors[id] = 'File không phải ảnh trong kho ảnh đã lưu.';
        return;
      }
      validIds.push(id);
    } catch (error) {
      errors[id] = String(error && error.message ? error.message : error);
    }
  });

  if (validIds.length) {
    const authHeader = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
    const requests = validIds.map(id => ({
      url: 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(id) + '&sz=w500',
      headers: authHeader,
      muteHttpExceptions: true
    }));
    const responses = UrlFetchApp.fetchAll(requests);
    responses.forEach((response, index) => {
      const id = validIds[index];
      try {
        const status = response.getResponseCode();
        if (status < 200 || status >= 300) {
          throw new Error('Drive trả về mã HTTP ' + status + '.');
        }
        const blob = response.getBlob();
        const mimeType = String(blob.getContentType() || '').split(';')[0].trim();
        if (!/^image\/[a-z0-9.+-]+$/i.test(mimeType)) {
          throw new Error('Drive không trả về dữ liệu ảnh hợp lệ.');
        }
        dataUrls[id] = 'data:' + mimeType + ';base64,' +
          Utilities.base64Encode(blob.getBytes());
      } catch (error) {
        errors[id] = String(error && error.message ? error.message : error);
      }
    });
  }
  return { dataUrls: dataUrls, errors: errors };
}

function resetImageSyncQueueForFullRescan() {
  requireLixilUser_();
  const properties = PropertiesService.getScriptProperties();
  properties.setProperty('FORCE_REINDEX_BEFORE_TS', String(Date.now()));
  properties.deleteProperty(IMAGE_SYNC_QUEUE_LEASE_KEY);
  CacheService.getScriptCache().remove(IMAGE_FILES_CACHE_KEY);
  const sheet = getImageSyncQueueSheet_();
  const lock = LockService.getScriptLock();
  if (lock.tryLock(8000)) {
    try {
      const lastRow = sheet.getLastRow();
      if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, 8).clearContent();
    } finally {
      lock.releaseLock();
    }
  }
  return { ok: true };
}

function enqueueImageSyncQueue(fileManifest) {
  requireLixilUser_();
  if (!Array.isArray(fileManifest) || fileManifest.length > 2000) {
    throw new Error('Danh sách đồng bộ ảnh không hợp lệ.');
  }
  const files = fileManifest.map(file => {
    const id = String(file && file.id || '').trim();
    if (!/^[A-Za-z0-9_-]{10,}$/.test(id)) {
      throw new Error('Danh sách đồng bộ chứa ID file không hợp lệ.');
    }
    return {
      id: id,
      name: String(file.name || '').slice(0, 250),
      updatedAt: Number(file.updatedAt) || 0,
      size: Number(file.size) || 0
    };
  });

  const sheet = getImageSyncQueueSheet_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) {
    return { ok: true, busy: true, queuedFiles: files.length };
  }
  try {
    const previousRows = sheet.getDataRange().getValues().slice(1);
    const previousByKey = new Map(previousRows.map(row => [
      String(row[0]) + '|' + Number(row[2]) + '|' + Number(row[3]), row
    ]));
    const now = Date.now();
    const requestedKeys = new Set(files.map(file =>
      file.id + '|' + file.updatedAt + '|' + file.size
    ));
    const rows = files.map(file => {
      const key = file.id + '|' + file.updatedAt + '|' + file.size;
      const existing = previousByKey.get(key);
      if (existing && existing[4] !== 'ERROR' &&
        !(existing[4] === 'PROCESSING' && now - Number(existing[7]) > 10 * 60 * 1000)) {
        return existing.slice(0, 8);
      }
      return [file.id, file.name, file.updatedAt, file.size, 'PENDING', 0, '', now];
    });
    previousRows.forEach(row => {
      const key = String(row[0]) + '|' + Number(row[2]) + '|' + Number(row[3]);
      const status = String(row[4] || '');
      if (!requestedKeys.has(key) && (status === 'PENDING' || status === 'PROCESSING')) {
        rows.push(row.slice(0, 8));
      }
    });
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, 8).clearContent();
    if (rows.length) sheet.getRange(2, 1, rows.length, 8).setValues(rows);
    if (rows.some(row => row[4] === 'PENDING' || row[4] === 'PROCESSING')) {
      ensureImageSyncQueueTrigger_();
    }
    else removeImageSyncQueueTriggers_();
    return { ok: true, queuedFiles: rows.length };
  } finally {
    lock.releaseLock();
  }
}

function getImageSyncQueueStatus() {
  requireLixilUser_();
  const sheet = getImageSyncQueueSheet_();
  const values = sheet.getDataRange().getValues().slice(1);
  const files = values.filter(row => row[0]).map(row => ({
    id: String(row[0]),
    name: String(row[1] || ''),
    updatedAt: Number(row[2]) || 0,
    size: Number(row[3]) || 0,
    status: String(row[4] || 'PENDING'),
    attempts: Number(row[5]) || 0,
    error: String(row[6] || '')
  }));
  return {
    ok: true,
    files: files,
    total: files.length,
    done: files.filter(file => file.status === 'DONE').length,
    pending: files.filter(file => file.status === 'PENDING').length,
    processing: files.filter(file => file.status === 'PROCESSING').length,
    failed: files.filter(file => file.status === 'ERROR').length
  };
}

function processImageSyncQueueNow() {
  requireLixilUser_();
  return processImageSyncQueue_(15000);
}

function processImageSyncQueue_(timeBudgetMs) {
  const properties = PropertiesService.getScriptProperties();
  const sheet = getImageSyncQueueSheet_();
  const budgetMs = Number(timeBudgetMs) > 0 ? Number(timeBudgetMs) : 240000;
  const startedAt = Date.now();
  const batchLimit = 1;
  let processedTotal = 0;

  while (Date.now() - startedAt < budgetMs) {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) break;
    let batch;
    try {
      const leaseUntil = Number(properties.getProperty(IMAGE_SYNC_QUEUE_LEASE_KEY)) || 0;
      if (processedTotal === 0 && leaseUntil > Date.now()) {
        return { ok: true, busy: true, processed: 0 };
      }
      properties.setProperty(
        IMAGE_SYNC_QUEUE_LEASE_KEY,
        String(Date.now() + 45000)
      );
      const values = sheet.getDataRange().getValues();
      const now = Date.now();
      batch = [];
      for (let index = 1; index < values.length && batch.length < batchLimit; index++) {
        const row = values[index];
        const status = String(row[4] || '');
        const updatedAt = Number(row[7]) || 0;
        const staleProcessing = status === 'PROCESSING' && now - updatedAt > 90 * 1000;
        if (status !== 'PENDING' && !staleProcessing) continue;
        row[4] = 'PROCESSING';
        row[5] = (Number(row[5]) || 0) + 1;
        row[6] = '';
        row[7] = now;
        batch.push({
          rowNumber: index + 1,
          id: String(row[0]),
          name: String(row[1] || ''),
          updatedAt: Number(row[2]) || 0,
          size: Number(row[3]) || 0,
          attempts: Number(row[5])
        });
      }
      if (batch.length) {
        sheet.getRange(2, 1, values.length - 1, 8).setValues(values.slice(1));
      } else {
        const activeProcessing = values.slice(1).some(row =>
          row[4] === 'PROCESSING' && now - (Number(row[7]) || 0) <= 10 * 60 * 1000
        );
        properties.deleteProperty(IMAGE_SYNC_QUEUE_LEASE_KEY);
        if (!activeProcessing) removeImageSyncQueueTriggers_();
        break;
      }
    } finally {
      lock.releaseLock();
    }

    let result = null;
    let fatalError = '';
    try {
      result = getImageDatabaseSnapshot(
        0, false, false, batch.map(file => file.id), false, ''
      );
    } catch (error) {
      fatalError = String(error && error.message ? error.message : error);
    }

    let hasMorePending = false;
    try {
      const persistedIds = new Set(result && result.persistentFileIds || []);
      const processedIds = new Set(result && result.processedFileIds || []);
      const errors = result && result.errors || [];
      const queueLock = LockService.getScriptLock();
      if (!queueLock.tryLock(8000)) {
        break;
      }
      try {
        const values = sheet.getDataRange().getValues();
        const rowsByKey = new Map();
        values.slice(1).forEach((row, index) => {
          rowsByKey.set(String(row[0]) + '|' + Number(row[2]) + '|' + Number(row[3]), {
            row: row,
            rowNumber: index + 2
          });
        });
        batch.forEach(file => {
          const entry = rowsByKey.get(file.id + '|' + file.updatedAt + '|' + file.size);
          if (!entry || entry.row[4] !== 'PROCESSING') return;
          if (processedIds.has(file.id) && persistedIds.has(file.id)) {
            entry.row[4] = 'DONE';
            entry.row[6] = '';
          } else {
            const fileError = errors.find(message => String(message).indexOf(file.name) !== -1);
            const errorMessage = fatalError || fileError ||
              'Chưa lưu được ảnh và chỉ mục vào Drive.';
            entry.row[6] = String(errorMessage).slice(0, 1000);
            const permanentError =
              /No item with the given ID could be found|does not have permission|access denied/i
                .test(errorMessage);
            entry.row[4] = permanentError ||
              Number(entry.row[5]) >= IMAGE_SYNC_QUEUE_MAX_ATTEMPTS
              ? 'ERROR'
              : 'PENDING';
          }
          entry.row[7] = Date.now();
        });
        if (values.length > 1) {
          sheet.getRange(2, 1, values.length - 1, 8).setValues(values.slice(1));
        }
        hasMorePending = values.slice(1).some(row => row[4] === 'PENDING');
        const hasWork = values.slice(1).some(row =>
          row[4] === 'PENDING' || row[4] === 'PROCESSING'
        );
        if (!hasWork) removeImageSyncQueueTriggers_();
      } finally {
        queueLock.releaseLock();
      }
    } finally {
      properties.deleteProperty(IMAGE_SYNC_QUEUE_LEASE_KEY);
    }
    processedTotal += batch.length;
    if (!hasMorePending) break;
  }
  return { ok: true, processed: processedTotal };
}

function getImageSyncQueueSheet_() {
  const indexSheet = getPersistentImageIndexSheet_();
  const spreadsheet = indexSheet.getParent();
  let sheet = spreadsheet.getSheetByName(IMAGE_SYNC_QUEUE_SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(IMAGE_SYNC_QUEUE_SHEET_NAME);
    sheet.getRange(1, 1, 1, 8).setValues([[
      'fileId', 'fileName', 'updatedAt', 'size', 'status', 'attempts', 'error', 'updated'
    ]]);
  }
  return sheet;
}

function ensureImageSyncQueueTrigger_() {
  const exists = ScriptApp.getProjectTriggers().some(trigger =>
    trigger.getHandlerFunction() === IMAGE_SYNC_QUEUE_TRIGGER_HANDLER
  );
  if (!exists) {
    ScriptApp.newTrigger(IMAGE_SYNC_QUEUE_TRIGGER_HANDLER)
      .timeBased()
      .everyMinutes(1)
      .create();
  }
}

function removeImageSyncQueueTriggers_() {
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === IMAGE_SYNC_QUEUE_TRIGGER_HANDLER) {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}


function getAppSheetImageRecords_(snapshot, pictureColumn, columnMap) {
  const groups = new Map();
  snapshot.rows.forEach((row, index) => {
    const pictureUrl = String(row[pictureColumn] || '').trim();
    const imageUrls = new Set(row.__appSheetImageUrls || []);
    if (isDirectAppSheetImageUrl_(pictureUrl)) imageUrls.add(pictureUrl);
    const appLinks = new Set(row.__appSheetLinks || []);
    if (isAppSheetUrl_(pictureUrl)) appLinks.add(pictureUrl);
    if (!imageUrls.size && !appLinks.size) return;
    const details = {
      'Invoice No Claim': columnMap.invoiceColumn ? row[columnMap.invoiceColumn] || '' : '',
      'Product Code': columnMap.productColumn ? row[columnMap.productColumn] || '' : '',
      'Open Date': columnMap.openDateColumn ? row[columnMap.openDateColumn] || '' : '',
      'Container No': columnMap.containerColumn ? row[columnMap.containerColumn] || '' : '',
      'Defect Qty': columnMap.defectQtyColumn ? row[columnMap.defectQtyColumn] || '' : '',
      'Report No': columnMap.reportColumn ? row[columnMap.reportColumn] || '' : '',
      'Warehouse': columnMap.warehouseColumn ? row[columnMap.warehouseColumn] || '' : ''
    };
    const key = normalizeImageKey_(details['Invoice No Claim']) + '|' +
      normalizeImageKey_(details['Product Code']);
    const groupKey = key === '|' ? 'row-' + (row.__sheetRow || index) : key;
    if (!groups.has(groupKey)) {
      groups.set(groupKey, {
        id: 'appsheet-' + (row.__sheetRow || index + 1),
        source: 'AppSheet',
        source_updated_at: snapshot.updatedAt || '',
        claim_row: row.__sheetRow || index + 1,
        source_url: Array.from(appLinks)[0] || Array.from(imageUrls)[0] || '',
        source_urls: [],
        image_urls: [],
        details: details
      });
    }
    const group = groups.get(groupKey);
    appLinks.forEach(url => {
      if (!group.source_urls.includes(url)) group.source_urls.push(url);
    });
    imageUrls.forEach(imageUrl => {
      if (!group.source_urls.includes(imageUrl)) group.source_urls.push(imageUrl);
      if (group.image_urls.length < 4 && !group.image_urls.includes(imageUrl)) {
        group.image_urls.push(imageUrl);
      }
    });
  });
  return Array.from(groups.values()).map(group => {
    group.image_url = group.image_urls[0] || '';
    group.group_name = buildImageGroupName_(group.details);
    return group;
  });
}

function normalizeImageKey_(value) {
  return String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');
}

function normalizedImageSearch_(value) {
  return String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function getImageAttachmentFiles_(errors, refresh) {
  try {
    const cache = CacheService.getScriptCache();
    if (refresh) cache.remove(IMAGE_FILES_CACHE_KEY);
    const cached = cache.get(IMAGE_FILES_CACHE_KEY);
    if (cached) return JSON.parse(cached);

    const folders = [];
    try {
      folders.push(getImageAttachmentFolder_());
    } catch (error) {
      errors.push('Không truy cập được thư mục excel_attachments: ' +
        String(error && error.message ? error.message : error));
    }
    try {
      folders.push(DriveApp.getFolderById(AUTO_SHEETS_EXPORT_FOLDER_ID));
    } catch (error) {
      errors.push('Không truy cập được thư mục xuất Google Sheets: ' +
        String(error && error.message ? error.message : error));
    }
    const filesById = new Map();
    folders.forEach(folder => {
      try {
        const iterator = folder.getFiles();
        while (iterator.hasNext()) {
          const file = iterator.next();
          if (/\.(xlsx|xlsm)$/i.test(file.getName())) {
            filesById.set(file.getId(), {
              id: file.getId(),
              name: file.getName(),
              updatedAt: file.getLastUpdated().getTime(),
              size: file.getSize()
            });
          }
        }
      } catch (error) {
        errors.push('Không đọc được file trong thư mục "' + folder.getName() + '": ' +
          String(error && error.message ? error.message : error));
      }
    });
    const files = Array.from(filesById.values());
    files.sort((left, right) =>
      right.updatedAt - left.updatedAt || left.name.localeCompare(right.name)
    );
    try {
      cache.put(IMAGE_FILES_CACHE_KEY, JSON.stringify(files), 600);
    } catch (cacheError) {
      console.warn('Không cache được danh sách file Excel: ' + cacheError.message);
    }
    return files;
  } catch (error) {
    errors.push('Không tìm thấy/không truy cập được thư mục excel_attachments bên trong thư mục Drive tổng đã cấu hình: ' +
      String(error && error.message ? error.message : error));
    return [];
  }
}

function authorizeImageAttachmentAccess() {
  const folder = getImageAttachmentFolder_();
  const firstFile = folder.getFiles();
  return {
    ok: true,
    folderName: folder.getName(),
    hasFiles: firstFile.hasNext()
  };
}

function getImageAttachmentFolder_() {
  const cache = CacheService.getScriptCache();
  const cachedId = cache.get(IMAGE_FOLDER_CACHE_KEY);
  if (cachedId) {
    try {
      const cachedFolder = DriveApp.getFolderById(cachedId);
      if (cachedFolder.getName() === IMAGE_ATTACHMENT_FOLDER_NAME) return cachedFolder;
    } catch (error) {
      cache.remove(IMAGE_FOLDER_CACHE_KEY);
    }
  }
  const root = DriveApp.getFolderById(IMAGE_ATTACHMENT_PARENT_FOLDER_ID);
  if (root.getName() === IMAGE_ATTACHMENT_FOLDER_NAME) {
    cache.put(IMAGE_FOLDER_CACHE_KEY, root.getId(), 21600);
    return root;
  }

  const pending = [root];
  while (pending.length) {
    const folder = pending.shift();
    const matches = folder.getFoldersByName(IMAGE_ATTACHMENT_FOLDER_NAME);
    if (matches.hasNext()) {
      const match = matches.next();
      cache.put(IMAGE_FOLDER_CACHE_KEY, match.getId(), 21600);
      return match;
    }

    const children = folder.getFolders();
    while (children.hasNext()) pending.push(children.next());
  }
  throw new Error('Không có thư mục "' + IMAGE_ATTACHMENT_FOLDER_NAME +
    '" bên trong thư mục Drive tổng đã cấu hình.');
}

function isDirectAppSheetImageUrl_(url) {
  return /^https:\/\/(?:www\.)?appsheet\.com\/(?:image\/getimageurl|template\/gettablefileurl)(?:[?#]|$)/i.test(url) ||
    (/^https:\/\/[^/]*appsheet[^/]*\//i.test(url) &&
      /(?:\.(?:png|jpe?g|gif|webp|bmp)(?:[?#]|$)|[?&](?:fileName|filename)=[^&#]+\.(?:png|jpe?g|gif|webp|bmp)(?:[&#]|$))/i.test(url));
}

function extractAppSheetUrls_(value) {
  const text = String(value || '');
  const matches = text.match(/https:\/\/(?:www\.)?appsheet\.com\/[^\s"'<>]+/gi) || [];
  return matches.map(url => url.replace(/[),.;\]}]+$/g, ''));
}

function isAppSheetUrl_(url) {
  return /^https:\/\/(?:www\.)?appsheet\.com\//i.test(String(url || '').trim());
}

function isAttachmentImageSheetName_(name) {
  if (isRequiredImageExportSheetName_(name)) return true;
  const compactName = String(name || '').normalize('NFKC').replace(/[\s()（）_\-]/g, '');
  return /不具合写真/.test(compactName) ||
    /添付.*(?:不具合|写真|画像)|不具合.*(?:写真|画像)|(?:写真|画像).*不具合/.test(compactName) ||
    isDefectReportFormSheetName_(compactName);
}

function isDefectReportFormSheetName_(name) {
  return /商品不具合報告書/.test(String(name || ''));
}

function isBulkPhotoToolSheetName_(name) {
  return String(name || '').normalize('NFKC').replace(/\s+/g, '').trim() === '写真の一括貼付ツール';
}

function getDriveWorkbookSourceId_(driveFileId) {
  if (!driveFileId) return '';
  try {
    const desc = String(DriveApp.getFileById(driveFileId).getDescription() || '');
    const match = desc.match(/nguồn ID:\s*([A-Za-z0-9_-]+)/i);
    if (match) return match[1];
  } catch (error) {
    console.warn('Không đọc được description của workbook ' + driveFileId + ': ' +
      String(error && error.message ? error.message : error));
  }
  return driveFileId;
}

function extractDateDmyFromFileName_(fileName) {
  const text = String(fileName || '');
  const match = text.match(/(?:^|[^0-9])(2\d)(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])(?:[^0-9]|$)/);
  if (!match) return '';
  return match[3] + '/' + match[2] + '/20' + match[1];
}

let executionMainSheetSnapshot_ = null;

function getLinkedClaimRowsForWorkbook_(driveFileId, fileName) {
  if (!executionMainSheetSnapshot_) {
    executionMainSheetSnapshot_ = getMainSheetSnapshot();
  }
  const snapshot = executionMainSheetSnapshot_;
  if (!snapshot || snapshot.ok !== true || !Array.isArray(snapshot.rows)) {
    return { rows: [], westRows: [], columns: {} };
  }
  const findColExactOrPattern = (exactNames, pattern) => {
    const normalizedTargets = exactNames.map(name => normalizeInputMatch_(name));
    const exactMatch = snapshot.columns.find(column =>
      normalizedTargets.indexOf(normalizeInputMatch_(column)) !== -1
    );
    if (exactMatch) return exactMatch;
    return snapshot.columns.find(column => pattern.test(String(column || ''))) || '';
  };
  const columns = {
    picture: findColExactOrPattern(['Picture'], /picture/i) || snapshot.columns[20] || '',
    product: findColExactOrPattern(
      ['Product', 'Product Code', '商品コード', '商品バーコード'],
      /product\s*(?:code|no)|^product$|商品コード|商品バーコード/i
    ),
    warehouse: findColExactOrPattern(
      ['Ware House', 'Warehouse', 'W/H', 'Kho'],
      /ware\s*house|w\/h/i
    ),
    invoice: findColExactOrPattern(
      ['Invoice No Claim', 'Invoice No', 'Invoice'],
      /invoice/i
    ),
    openDate: findColExactOrPattern(
      ['Ngày Nhật mở cont', 'Open Date'],
      /ngày\s*nhật\s*mở\s*cont|open\s*date/i
    ),
    container: findColExactOrPattern(['Container No'], /container\s*no/i),
    defectQty: findColExactOrPattern(["Q'ty", 'Qty', 'Defect Qty'], /^q'?ty$|defect\s*qty/i),
    reportNo: findColExactOrPattern(['Report No'], /report\s*no/i),
    lineName: findColExactOrPattern(['Line Name'], /line\s*name/i)
  };
  const sourceId = getDriveWorkbookSourceId_(driveFileId);
  const matchIds = new Set([driveFileId, sourceId].filter(Boolean));
  const linkedRows = snapshot.rows.filter(row => {
    const picVal = String(columns.picture ? row[columns.picture] || '' : '');
    if (!picVal) return false;
    const extracted = extractGoogleSpreadsheetId_(picVal);
    return matchIds.has(extracted) || Array.from(matchIds).some(id => picVal.indexOf(id) !== -1);
  });
  const targetDate = extractDateDmyFromFileName_(fileName);
  const westRows = snapshot.rows.filter(row => {
    const wh = String(columns.warehouse ? row[columns.warehouse] || '' : '').trim().toUpperCase();
    return wh === 'W' || wh === 'WEST';
  });
  if (targetDate && columns.openDate) {
    westRows.sort((left, right) => {
      const leftMatch = formatOpenDateDmy_(left[columns.openDate]) === targetDate ? 0 : 1;
      const rightMatch = formatOpenDateDmy_(right[columns.openDate]) === targetDate ? 0 : 1;
      return leftMatch - rightMatch;
    });
  }
  return { rows: linkedRows, westRows: westRows, columns: columns };
}

function extractTextFromImageOcr_(bytes, mimeType) {
  const token = ScriptApp.getOAuthToken();
  const boundary = '-------LixilOcrBoundary' + Utilities.getUuid().replace(/-/g, '');
  const metadata = JSON.stringify({
    title: 'TEMP_OCR_' + Date.now(),
    mimeType: mimeType || 'image/jpeg'
  });
  const prefix = Utilities.newBlob(
    '--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
    metadata + '\r\n--' + boundary + '\r\nContent-Type: ' + (mimeType || 'image/jpeg') +
    '\r\nContent-Transfer-Encoding: base64\r\n\r\n'
  ).getBytes();
  const base64Body = Utilities.newBlob(Utilities.base64Encode(bytes)).getBytes();
  const suffix = Utilities.newBlob('\r\n--' + boundary + '--\r\n').getBytes();
  const payload = prefix.concat(base64Body, suffix);
  let ocrFileId = '';
  try {
    const uploadResponse = UrlFetchApp.fetch(
      'https://www.googleapis.com/upload/drive/v2/files?uploadType=multipart&ocr=true&ocrLanguage=ja',
      {
        method: 'post',
        contentType: 'multipart/related; boundary=' + boundary,
        payload: payload,
        headers: { Authorization: 'Bearer ' + token },
        muteHttpExceptions: true
      }
    );
    if (uploadResponse.getResponseCode() < 200 || uploadResponse.getResponseCode() >= 300) {
      return '';
    }
    const created = JSON.parse(uploadResponse.getContentText() || '{}');
    ocrFileId = created.id || '';
    if (!ocrFileId) return '';
    const exportResponse = UrlFetchApp.fetch(
      'https://www.googleapis.com/drive/v2/files/' + encodeURIComponent(ocrFileId) +
      '/export?mimeType=text/plain',
      {
        headers: { Authorization: 'Bearer ' + token },
        muteHttpExceptions: true
      }
    );
    if (exportResponse.getResponseCode() < 200 || exportResponse.getResponseCode() >= 300) {
      return '';
    }
    return String(exportResponse.getContentText() || '');
  } catch (error) {
    console.warn('OCR ảnh thất bại: ' + String(error && error.message ? error.message : error));
    return '';
  } finally {
    if (ocrFileId) {
      try {
        UrlFetchApp.fetch(
          'https://www.googleapis.com/drive/v2/files/' + encodeURIComponent(ocrFileId),
          {
            method: 'delete',
            headers: { Authorization: 'Bearer ' + token },
            muteHttpExceptions: true
          }
        );
      } catch (cleanupError) { }
    }
  }
}

function normalizeOcrFuzzyKey_(value) {
  return normalizeImageKey_(value)
    .replace(/O/g, '0')
    .replace(/[IL]/g, '1')
    .replace(/S/g, '5')
    .replace(/B/g, '8')
    .replace(/Z/g, '2');
}

function matchProductCodeInRows_(rawText, exactOcr, fuzzyOcr, rows, productCol) {
  if (!productCol || !rows || !rows.length || !exactOcr) return null;
  const sortedRows = rows.slice().sort((left, right) =>
    normalizeImageKey_(right[productCol]).length - normalizeImageKey_(left[productCol]).length
  );
  for (let i = 0; i < sortedRows.length; i++) {
    const code = normalizeImageKey_(sortedRows[i][productCol]);
    if (code.length >= 4 && exactOcr.indexOf(code) !== -1) {
      return { row: sortedRows[i], productCode: String(sortedRows[i][productCol] || '').trim() };
    }
  }
  for (let i = 0; i < sortedRows.length; i++) {
    const fuzzyCode = normalizeOcrFuzzyKey_(sortedRows[i][productCol]);
    if (fuzzyCode.length >= 5 && fuzzyOcr.indexOf(fuzzyCode) !== -1) {
      return { row: sortedRows[i], productCode: String(sortedRows[i][productCol] || '').trim() };
    }
  }
  return null;
}

function matchBulkPhotoProductFromOcr_(ocrText, linkedData) {
  const rawText = String(ocrText || '');
  const exactOcr = normalizeImageKey_(rawText);
  const fuzzyOcr = normalizeOcrFuzzyKey_(rawText);
  const productCol = linkedData.columns && linkedData.columns.product;
  const linkedMatch = matchProductCodeInRows_(
    rawText, exactOcr, fuzzyOcr, linkedData.rows, productCol
  );
  if (linkedMatch) return linkedMatch;
  const westMatch = matchProductCodeInRows_(
    rawText, exactOcr, fuzzyOcr, linkedData.westRows, productCol
  );
  if (westMatch) return westMatch;
  const tokenMatch = rawText.toUpperCase().match(/\b[A-Z][A-Z0-9]{0,3}-[A-Z0-9]{3,6}-[A-Z0-9]{2,6}\b/);
  return {
    row: null,
    productCode: tokenMatch ? tokenMatch[0] : ''
  };
}

function extractBatchTextFromImagesOcr_(items) {
  if (!items || !items.length) return [];
  const token = ScriptApp.getOAuthToken();
  const authHeader = { Authorization: 'Bearer ' + token };
  const uploadRequests = items.map(item => {
    const boundary = '-------LixilOcrBoundary' + Utilities.getUuid().replace(/-/g, '');
    const metadata = JSON.stringify({
      title: 'TEMP_OCR_' + Date.now(),
      mimeType: item.mimeType || 'image/jpeg'
    });
    const prefix = Utilities.newBlob(
      '--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' +
      metadata + '\r\n--' + boundary + '\r\nContent-Type: ' + (item.mimeType || 'image/jpeg') +
      '\r\nContent-Transfer-Encoding: base64\r\n\r\n'
    ).getBytes();
    const base64Body = Utilities.newBlob(Utilities.base64Encode(item.bytes)).getBytes();
    const suffix = Utilities.newBlob('\r\n--' + boundary + '--\r\n').getBytes();
    return {
      url: 'https://www.googleapis.com/upload/drive/v2/files?uploadType=multipart&ocr=true&ocrLanguage=ja',
      method: 'post',
      contentType: 'multipart/related; boundary=' + boundary,
      payload: prefix.concat(base64Body, suffix),
      headers: authHeader,
      muteHttpExceptions: true
    };
  });
  const docIds = items.map(() => '');
  const results = items.map(() => '');
  try {
    const uploadResponses = UrlFetchApp.fetchAll(uploadRequests);
    const exportRequests = [];
    const exportIndices = [];
    uploadResponses.forEach((response, index) => {
      if (response.getResponseCode() < 200 || response.getResponseCode() >= 300) return;
      try {
        const created = JSON.parse(response.getContentText() || '{}');
        if (created.id) {
          docIds[index] = created.id;
          exportRequests.push({
            url: 'https://www.googleapis.com/drive/v2/files/' + encodeURIComponent(created.id) +
              '/export?mimeType=text/plain',
            headers: authHeader,
            muteHttpExceptions: true
          });
          exportIndices.push(index);
        }
      } catch (e) { }
    });
    if (exportRequests.length) {
      const exportResponses = UrlFetchApp.fetchAll(exportRequests);
      exportResponses.forEach((response, i) => {
        if (response.getResponseCode() >= 200 && response.getResponseCode() < 300) {
          results[exportIndices[i]] = String(response.getContentText() || '');
        }
      });
    }
  } catch (error) {
    console.warn('Batch OCR thất bại: ' + String(error && error.message ? error.message : error));
  } finally {
    const deleteRequests = docIds.filter(Boolean).map(id => ({
      url: 'https://www.googleapis.com/drive/v2/files/' + encodeURIComponent(id),
      method: 'delete',
      headers: authHeader,
      muteHttpExceptions: true
    }));
    if (deleteRequests.length) {
      try {
        UrlFetchApp.fetchAll(deleteRequests);
      } catch (e) { }
    }
  }
  return results;
}

function parseBulkPhotoToolSheet_(
  entries, drawingPath, drawingRels, fileName, sourceUrl, driveFileUrl, driveFileId, output, sheetErrors
) {
  const drawingXml = parseXmlEntry_(entries, drawingPath);
  const anchors = [];
  drawingXml.getRootElement().getChildren().forEach(anchor => {
    const from = findXmlChild_(anchor, 'from');
    const to = findXmlChild_(anchor, 'to');
    const rowNode = from && findXmlChild_(from, 'row');
    const colNode = from && findXmlChild_(from, 'col');
    const toRowNode = to && findXmlChild_(to, 'row');
    const blip = findXmlDescendant_(anchor, 'blip');
    const embed = blip && blip.getAttribute('embed', XmlService.getNamespace(
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ));
    const mediaPath = embed && drawingRels[embed.getValue()];
    const media = mediaPath && entries.get(mediaPath);
    if (!rowNode || !media) return;
    const fromRow = Number(rowNode.getText());
    const toRow = toRowNode ? Number(toRowNode.getText()) : fromRow;
    const anchorRow = (Number.isFinite(toRow) && toRow >= fromRow)
      ? Math.round((fromRow + toRow) / 2) + 1
      : fromRow + 1;
    const anchorCol = colNode ? Number(colNode.getText()) || 0 : 0;
    anchors.push({
      anchorRow: anchorRow,
      anchorCol: anchorCol,
      mediaPath: mediaPath,
      media: media
    });
  });
  if (!anchors.length) {
    throw new Error('Không tìm thấy ảnh nhúng trong tab 写真の一括貼付ツール.');
  }
  anchors.sort((left, right) =>
    (left.anchorRow - right.anchorRow) || (left.anchorCol - right.anchorCol)
  );
  const linkedData = getLinkedClaimRowsForWorkbook_(driveFileId, fileName);
  const cols = linkedData.columns || {};
  const ocrInputs = anchors.map(item => ({
    bytes: item.media.getBytes(),
    mimeType: imageMimeType_(item.mediaPath)
  }));
  const ocrTexts = extractBatchTextFromImagesOcr_(ocrInputs);
  const anchorMatches = anchors.map((item, idx) =>
    matchBulkPhotoProductFromOcr_(ocrTexts[idx] || '', linkedData)
  );
  const groups = [];
  anchors.forEach((item, idx) => {
    const itemMatch = anchorMatches[idx];
    const itemCodeKey = normalizeImageKey_(itemMatch.productCode);
    const lastGroup = groups[groups.length - 1];
    const sameRowBand = lastGroup && item.anchorRow === lastGroup.row;
    const lastCodeKey = lastGroup ? normalizeImageKey_(lastGroup.matched.productCode) : '';
    const isNewProductLabel = Boolean(itemCodeKey && lastCodeKey && itemCodeKey !== lastCodeKey);
    if (sameRowBand && !isNewProductLabel && lastGroup.items.length < 12) {
      lastGroup.items.push(item);
      if (!lastGroup.matched.row && itemMatch.row) {
        lastGroup.matched = itemMatch;
      } else if (!lastGroup.matched.productCode && itemMatch.productCode) {
        lastGroup.matched = itemMatch;
      }
    } else {
      groups.push({ row: item.anchorRow, items: [item], matched: itemMatch });
    }
  });
  const usedLinkedRows = new Set();
  groups.forEach(group => {
    if (group.matched && group.matched.row) usedLinkedRows.add(group.matched.row);
  });
  groups.forEach((band, bandIndex) => {
    const matched = band.matched || { row: null, productCode: '' };
    let matchedRow = matched.row;
    if (!matchedRow && linkedData.rows.length) {
      if (linkedData.rows.length === 1) {
        matchedRow = linkedData.rows[0];
      } else {
        const nextUnused = linkedData.rows.find(row => !usedLinkedRows.has(row));
        if (nextUnused) {
          matchedRow = nextUnused;
          usedLinkedRows.add(nextUnused);
        }
      }
    }
    const details = {};
    if (matchedRow) {
      if (cols.reportNo && matchedRow[cols.reportNo]) details['Report No'] = String(matchedRow[cols.reportNo]).trim();
      if (cols.openDate && matchedRow[cols.openDate]) details['Open Date'] = formatOpenDateDmy_(String(matchedRow[cols.openDate]).trim());
      if (cols.warehouse && matchedRow[cols.warehouse]) details['Warehouse'] = warehouseName_(String(matchedRow[cols.warehouse]).trim()) || 'WEST';
      else details['Warehouse'] = 'WEST';
      if (cols.invoice && matchedRow[cols.invoice]) details['Invoice No'] = String(matchedRow[cols.invoice]).trim();
      if (cols.container && matchedRow[cols.container]) details['Container No'] = String(matchedRow[cols.container]).trim();
      const finalProduct = matched.productCode || (cols.product && matchedRow[cols.product] ? String(matchedRow[cols.product]).trim() : '');
      if (finalProduct) details['Product Code'] = finalProduct;
      if (cols.defectQty && matchedRow[cols.defectQty] !== '' && matchedRow[cols.defectQty] != null) {
        details['Defect Qty'] = String(matchedRow[cols.defectQty]).trim();
      }
      if (cols.lineName && matchedRow[cols.lineName]) details['Line Name'] = String(matchedRow[cols.lineName]).trim();
    } else {
      details['Warehouse'] = 'WEST';
      if (matched.productCode) details['Product Code'] = matched.productCode;
      sheetErrors.push('Hàng ảnh ' + band.row + ' (写真の一括貼付ツール): chưa khớp được dòng input' +
        (matched.productCode ? ' cho mã ' + matched.productCode : ' (không đọc được mã sản phẩm từ ảnh)') + '.');
    }
    const imageUrls = [];
    const imageHashes = [];
    const seenHashes = new Set();
    band.items.forEach(item => {
      if (imageUrls.length >= 12) return;
      const bytes = item.media.getBytes();
      const hash = computeImageSha256_(bytes);
      if (seenHashes.has(hash)) return;
      seenHashes.add(hash);
      imageHashes.push(hash);
      imageUrls.push('data:' + imageMimeType_(item.mediaPath) + ';base64,' + Utilities.base64Encode(bytes));
    });
    if (!imageUrls.length) return;
    output.push({
      id: 'xlsx-' + fileName + '-bulk-' + band.row + '-' + (bandIndex + 1),
      source: 'Google Sheet XLSX',
      source_file_id: driveFileId || '',
      claim_row: String(band.row),
      source_url: sourceUrl,
      source_urls: [sourceUrl, driveFileUrl].filter(Boolean),
      image_urls: imageUrls,
      image_hashes: imageHashes,
      image_url: imageUrls[0],
      group_name: buildImageGroupName_(details),
      details: details
    });
  });
}

function parseExcelImageRecords_(workbookBlob, fileName, sourceUrl, driveFileUrl, driveFileId) {
  const parts = Utilities.unzip(workbookBlob);
  const entries = new Map(parts.map(part => [part.getName(), part]));
  const workbook = parseXmlEntry_(entries, 'xl/workbook.xml');
  const workbookRels = parseRelationships_(entries, 'xl/_rels/workbook.xml.rels');
  let sharedStrings = null;
  const namespaces = {
    main: XmlService.getNamespace('http://schemas.openxmlformats.org/spreadsheetml/2006/main'),
    officeRel: XmlService.getNamespace('http://schemas.openxmlformats.org/officeDocument/2006/relationships')
  };
  const sheetsNode = findXmlChild_(workbook.getRootElement(), 'sheets');
  if (!sheetsNode) throw new Error('Workbook không có danh sách sheet.');
  const output = [];
  const worksheetNodes = findXmlChildren_(sheetsNode, 'sheet');
  const sheetNames = worksheetNodes.map(sheetNode =>
    String(sheetNode.getAttribute('name').getValue())
  );
  const attachmentSheets = worksheetNodes.filter(sheetNode =>
    isAttachmentImageSheetName_(sheetNode.getAttribute('name').getValue())
  );
  if (!attachmentSheets.length) {
    throw new Error('添付画像のsheetが見つかりません。Workbook内のsheet: ' +
      sheetNames.join(', '));
  }
  const sheetErrors = [];
  attachmentSheets.forEach(sheetNode => {
    const sheetName = String(sheetNode.getAttribute('name').getValue());
    try {
      if (sharedStrings === null) sharedStrings = parseSharedStrings_(entries);
      const relationshipId = sheetNode.getAttribute('id', namespaces.officeRel);
      const sheetPath = relationshipId && workbookRels[relationshipId.getValue()];
      if (!sheetPath) {
        throw new Error('Sheet "' + sheetName + '" không có relationship tới worksheet.');
      }
      const sheetXml = parseXmlEntry_(entries, sheetPath);
      const sheetRelsPath = relationshipFilePath_(sheetPath);
      const sheetRels = parseRelationships_(entries, sheetRelsPath);
      const drawingNode = findXmlChild_(sheetXml.getRootElement(), 'drawing');
      if (!drawingNode) {
        return;
      }
      const drawingId = drawingNode.getAttribute('id', namespaces.officeRel);
      const drawingPath = drawingId && sheetRels[drawingId.getValue()];
      if (!drawingPath) {
        throw new Error('Không tìm thấy drawing relationship trong sheet "' + sheetName + '".');
      }
      const drawingRels = parseRelationships_(entries, relationshipFilePath_(drawingPath));
      const rowsByNumber = parseWorksheetRows_(sheetXml.getRootElement(), sharedStrings);
      const reportRows = Object.keys(rowsByNumber).map(Number).filter(rowNumber => {
        const rowText = rowsByNumber[rowNumber].join(' ');
        const isReportHeading =
          /Report\s*(?:No\.?|№|Number)|不具合報告|報告\s*(?:No\.?|№)/i.test(rowText);
        const isFormTitleOnly = /商品不具合報告書/.test(rowText) &&
          !/Report\s*(?:No\.?|№|Number)|不具合報告\s*(?:No\.?|№|番号)|報告\s*(?:No\.?|№|番号)/i
            .test(rowText);
        return isReportHeading && !isFormTitleOnly;
      }).sort((a, b) => a - b);
      const worksheetRowNumbers = Object.keys(rowsByNumber).map(Number);
      const lastWorksheetRow = Math.max.apply(null, worksheetRowNumbers);
      const productCodeRows = worksheetRowNumbers.filter(rowNumber =>
        /product\s*(?:code|no)|商品コード/i.test(
          rowsByNumber[rowNumber].map(value => String(value || '')).join(' ')
        )
      ).sort((a, b) => a - b);
      const invoiceRows = worksheetRowNumbers.filter(rowNumber =>
        /invoice|i\/v/i.test(
          rowsByNumber[rowNumber].map(value => String(value || '')).join(' ')
        )
      ).sort((a, b) => a - b);
      if (!reportRows.length && !invoiceRows.length && !productCodeRows.length) {
        if (isBulkPhotoToolSheetName_(sheetName)) {
          parseBulkPhotoToolSheet_(
            entries, drawingPath, drawingRels, fileName, sourceUrl, driveFileUrl, driveFileId, output, sheetErrors
          );
          return;
        }
        parseBulkPhotoToolSheet_(
          entries, drawingPath, drawingRels, fileName, sourceUrl, driveFileUrl, driveFileId, output, sheetErrors
        );
        return;
      }
      let sectionStarts = [];
      if (productCodeRows.length > reportRows.length && productCodeRows.length > 1) {
        sectionStarts = productCodeRows;
      } else if (reportRows.length > 1) {
        sectionStarts = reportRows;
      } else if (invoiceRows.length > 1) {
        sectionStarts = invoiceRows;
      } else if (productCodeRows.length) {
        sectionStarts = productCodeRows;
      } else if (invoiceRows.length) {
        sectionStarts = invoiceRows;
      } else if (reportRows.length) {
        sectionStarts = reportRows;
      } else {
        throw new Error('Không tìm thấy Invoice No hoặc Product Code để tách claim trong sheet "' +
          sheetName + '".');
      }
      sectionStarts = Array.from(new Set(sectionStarts)).sort((a, b) => a - b);
      const detailsByReportRow = new Map();
      const grouped = new Map();
      const warnedClaimStarts = new Set();
      const drawingXml = parseXmlEntry_(entries, drawingPath);
      const parsedAnchors = [];
      const mediaHashByPath = new Map();
      const mediaPathCounts = new Map();
      drawingXml.getRootElement().getChildren().forEach(anchor => {
        const from = findXmlChild_(anchor, 'from');
        const to = findXmlChild_(anchor, 'to');
        const rowNode = from && findXmlChild_(from, 'row');
        const colNode = from && findXmlChild_(from, 'col');
        const toRowNode = to && findXmlChild_(to, 'row');
        const blip = findXmlDescendant_(anchor, 'blip');
        const embed = blip && blip.getAttribute('embed', XmlService.getNamespace(
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        ));
        const mediaPath = embed && drawingRels[embed.getValue()];
        const media = mediaPath && entries.get(mediaPath);
        if (!rowNode || !media) return;
        const fromRow = Number(rowNode.getText());
        const toRow = toRowNode ? Number(toRowNode.getText()) : fromRow;
        const anchorRow = (Number.isFinite(toRow) && toRow >= fromRow)
          ? Math.round((fromRow + toRow) / 2) + 1
          : fromRow + 1;
        const anchorCol = colNode ? Number(colNode.getText()) || 0 : 0;
        mediaPathCounts.set(mediaPath, (mediaPathCounts.get(mediaPath) || 0) + 1);
        parsedAnchors.push({
          anchorRow: anchorRow,
          anchorCol: anchorCol,
          mediaPath: mediaPath,
          media: media
        });
      });
      parsedAnchors.sort((left, right) =>
        (left.anchorRow - right.anchorRow) || (left.anchorCol - right.anchorCol)
      );
      parsedAnchors.forEach(item => {
        const anchorRow = item.anchorRow;
        if (anchorRow < sectionStarts[0]) return;
        let low = 0;
        let high = sectionStarts.length - 1;
        let sectionIndex = -1;
        while (low <= high) {
          const middle = (low + high) >> 1;
          if (sectionStarts[middle] <= anchorRow) {
            sectionIndex = middle;
            low = middle + 1;
          } else {
            high = middle - 1;
          }
        }
        if (sectionIndex < 0) return;
        const sectionPosition = sectionIndex;
        const startRow = sectionStarts[sectionPosition];
        const endRow = sectionPosition + 1 < sectionStarts.length
          ? sectionStarts[sectionPosition + 1] - 1
          : lastWorksheetRow;
        let details = detailsByReportRow.get(startRow);
        if (!details) {
          details = parseAttachmentDetails_(rowsByNumber, startRow, endRow);
          const previousInvoiceRow = findPreviousWorksheetRow_(invoiceRows, startRow);
          const previousProductRow = findPreviousWorksheetRow_(productCodeRows, startRow);
          if (!details['Invoice No'] && previousInvoiceRow) {
            details['Invoice No'] =
              parseAttachmentDetails_(rowsByNumber, previousInvoiceRow, previousInvoiceRow)['Invoice No'] || '';
          }
          if (!details['Product Code'] && previousProductRow) {
            details['Product Code'] =
              parseAttachmentDetails_(rowsByNumber, previousProductRow, previousProductRow)['Product Code'] || '';
          }
          detailsByReportRow.set(startRow, details);
        }
        const invoiceKey = normalizeImageKey_(details['Invoice No']);
        const productKey = normalizeImageKey_(details['Product Code']);
        const claimKey = invoiceKey && productKey
          ? invoiceKey + '|' + productKey
          : 'incomplete-claim-' + startRow;
        if ((!invoiceKey || !productKey) && !warnedClaimStarts.has(startRow)) {
          warnedClaimStarts.add(startRow);
          sheetErrors.push(
            'Không đủ cả Invoice No và Product Code để ghép ảnh cho vùng bắt đầu tại dòng ' +
            startRow + '.'
          );
        }
        const groupKey = fileName + '|' + claimKey;
        if (!grouped.has(groupKey)) {
          grouped.set(groupKey, {
            id: fileName + '-' + startRow,
            details: Object.assign({}, details),
            image_urls: [],
            image_hashes: [],
            image_url_set: new Set()
          });
        } else {
          const existingDetails = grouped.get(groupKey).details;
          Object.keys(details).forEach(key => {
            if (!existingDetails[key] && details[key]) existingDetails[key] = details[key];
          });
        }
        const group = grouped.get(groupKey);
        if (group.image_urls.length >= 12) return;
        let mediaBytes = null;
        let mediaHash = mediaHashByPath.get(item.mediaPath);
        if (!mediaHash) {
          mediaBytes = item.media.getBytes();
          mediaHash = computeImageSha256_(mediaBytes);
          mediaHashByPath.set(item.mediaPath, mediaHash);
        }
        if (group.image_url_set.has(mediaHash)) return;
        if (!mediaBytes) mediaBytes = item.media.getBytes();
        const contentType = imageMimeType_(item.mediaPath);
        const imageDataUrl = 'data:' + contentType + ';base64,' +
          Utilities.base64Encode(mediaBytes);
        group.image_url_set.add(mediaHash);
        group.image_hashes.push(mediaHash);
        group.image_urls.push(imageDataUrl);
      });
      grouped.forEach(group => {
        if (!group.image_urls.length) return;
        const details = group.details;
        const warehouse = warehouseName_(details.Warehouse);
        const groupName = buildImageGroupName_(details);
        output.push({
          id: 'xlsx-' + group.id,
          source: 'Google Sheet XLSX',
          source_file_id: driveFileId || '',
          claim_row: group.id.split('-').pop(),
          source_url: sourceUrl,
          source_urls: [sourceUrl, driveFileUrl].filter(Boolean),
          image_urls: group.image_urls,
          image_hashes: group.image_hashes,
          image_url: group.image_urls[0],
          group_name: groupName,
          details: Object.assign({}, details, {
            Warehouse: warehouse
          })
        });
      });
    } catch (error) {
      sheetErrors.push('Sheet "' + sheetName + '": ' +
        String(error && error.message ? error.message : error));
    }
  });
  const records = deduplicateExcelImageRecords_(output);
  if (!records.length) {
    throw new Error('Không đọc được ảnh từ sheet phù hợp trong workbook.' +
      (sheetErrors.length ? ' ' + sheetErrors.join(' · ') : ' Không ánh xạ được ảnh vào dòng Report No.'));
  }
  if (sheetErrors.length) {
    records[0].parser_warnings = sheetErrors;
    console.warn('Workbook "' + fileName + '" có sheet không đọc được: ' +
      sheetErrors.join(' · '));
  }
  return records;
}

function warehouseName_(value) {
  const names = {
    E: 'EAST',
    K: 'OKABE',
    W: 'WEST',
    N: 'MINAKUCHI',
    M: 'OKAYAMA/MIDDLE',
    S: 'SOUTH'
  };
  const code = String(value || '').trim().toUpperCase();
  if (!code || code === 'UNKNOWN') return '';
  return names[code] || value;
}

function warehouseAbbreviation_(value) {
  const warehouse = String(value || '').trim().toUpperCase();
  if (!warehouse || warehouse === 'UNKNOWN') return '';
  const aliases = {
    EAST: 'E',
    OKABE: 'K',
    WEST: 'W',
    MINAKUCHI: 'N',
    'OKAYAMA/MIDDLE': 'M',
    OKAYAMA: 'M',
    SOUTH: 'S',
    DALIAN: 'D',
    '大連': 'D',
    'タイ': 'T',
    THAILAND: 'T',
    THAI: 'T',
    'ベトナム': 'V',
    VIETNAM: 'V'
  };
  if (aliases[warehouse]) return aliases[warehouse];
  if (/^[A-Z]$/.test(warehouse)) return warehouse;
  const words = warehouse.match(/[A-Z0-9]+/g);
  if (words && words.length > 1) {
    return words.map(word => word.charAt(0)).join('');
  }
  return words ? words[0].charAt(0) : '';
}

function buildImageGroupName_(details) {
  const record = details || {};
  const parts = [
    warehouseAbbreviation_(record.Warehouse),
    record['Product Code'] || record['商品コード'] || record['商品バーコード'],
    formatOpenDateDmy_(record['Open Date'])
  ].map(value => String(value || '').trim())
    .filter(value => value && !/^UNKNOWN$/i.test(value));
  return parts.join('-') || 'Ảnh đính kèm';
}

function formatOpenDateDmy_(value) {
  const text = String(value || '').trim();
  if (!text) return '';
  let match = text.match(/^(20\d{2})年(\d{1,2})月(\d{1,2})日$/);
  if (!match) match = text.match(/^(20\d{2})[-/.](\d{1,2})[-/.](\d{1,2})$/);
  if (match) return padDatePart_(match[3]) + '/' + padDatePart_(match[2]) + '/' + match[1];
  match = text.match(/^(\d{1,2})[/.](\d{1,2})[/.](\d{2,4})$/);
  if (match) {
    let year = Number(match[3]);
    if (year < 100) year += year < 80 ? 2000 : 1900;
    return padDatePart_(match[1]) + '/' + padDatePart_(match[2]) + '/' + year;
  }
  return text;
}

function padDatePart_(value) {
  return ('0' + String(value)).slice(-2);
}

function computeImageSha256_(bytes) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  return digest.map(byte => ('0' + ((byte & 0xff).toString(16))).slice(-2)).join('');
}

function deduplicateExcelImageRecords_(records) {
  const mergedByClaim = new Map();
  records.forEach(record => {
    const details = record.details || {};
    const invoiceKey = normalizeImageKey_(details['Invoice No']);
    const productKey = normalizeImageKey_(details['Product Code']);
    const claimKey = invoiceKey && productKey
      ? invoiceKey + '|' + productKey
      : record.id;
    let merged = mergedByClaim.get(claimKey);
    if (!merged) {
      merged = Object.assign({}, record, {
        details: Object.assign({}, details),
        image_urls: [],
        image_hashes: []
      });
      mergedByClaim.set(claimKey, merged);
    } else {
      Object.keys(details).forEach(key => {
        if (!merged.details[key] && details[key]) merged.details[key] = details[key];
      });
      if ((!merged.group_name || /UNKNOWN/i.test(merged.group_name)) && record.group_name) {
        merged.group_name = record.group_name;
      }
    }
    const hashes = Array.isArray(record.image_hashes) ? record.image_hashes : [];
    (record.image_urls || (record.image_url ? [record.image_url] : [])).forEach((url, index) => {
      const hashKey = hashes[index] || url;
      if (url && !merged.image_hashes.includes(hashKey) && !merged.image_urls.includes(url)) {
        merged.image_urls.push(url);
        merged.image_hashes.push(hashKey);
      }
    });
  });

  const seenImages = new Map();
  const deduplicated = [];
  Array.from(mergedByClaim.values()).forEach(record => {
    const uniqueUrls = [];
    const uniqueHashes = [];
    record.image_urls.forEach((url, index) => {
      const dedupeKey = (record.image_hashes && record.image_hashes[index]) || url;
      const existing = seenImages.get(dedupeKey);
      if (existing) {
        Object.keys(record.details).forEach(key => {
          if (!existing.details[key] && record.details[key]) {
            existing.details[key] = record.details[key];
          }
        });
        return;
      }
      seenImages.set(dedupeKey, record);
      uniqueUrls.push(url);
      uniqueHashes.push(dedupeKey);
    });
    if (!uniqueUrls.length) return;
    record.image_urls = uniqueUrls;
    record.image_hashes = uniqueHashes;
    record.image_url = uniqueUrls[0];
    if (!record.details.Warehouse || String(record.details.Warehouse).toUpperCase() === 'UNKNOWN') {
      delete record.details.Warehouse;
    }
    deduplicated.push(record);
  });
  deduplicated.forEach(record => {
    record.group_name = buildImageGroupName_(record.details);
  });
  return deduplicated;
}

function parseXmlEntry_(entries, path) {
  const blob = entries.get(normalizeZipPath_(path));
  if (!blob) throw new Error('Thiếu thành phần Excel: ' + path);
  return XmlService.parse(blob.getDataAsString('UTF-8'));
}

function parseRelationships_(entries, path) {
  const normalizedPath = normalizeZipPath_(path);
  const blob = entries.get(normalizedPath);
  if (!blob) return {};
  const root = XmlService.parse(blob.getDataAsString('UTF-8')).getRootElement();
  const basePath = normalizedPath.substring(0, normalizedPath.lastIndexOf('/') + 1)
    .replace(/_rels\/$/, '');
  const relations = {};
  findXmlChildren_(root, 'Relationship').forEach(node => {
    const id = node.getAttribute('Id');
    const target = node.getAttribute('Target');
    if (id && target) relations[id.getValue()] = normalizeZipPath_(basePath + target.getValue());
  });
  return relations;
}

function parseSharedStrings_(entries) {
  const blob = entries.get('xl/sharedStrings.xml');
  if (!blob) return [];
  const root = XmlService.parse(blob.getDataAsString('UTF-8')).getRootElement();
  return findXmlChildren_(root, 'si').map(item =>
    findXmlDescendants_(item, 't').map(node => node.getText()).join('')
  );
}

function parseWorksheetRows_(root, sharedStrings) {
  const rows = {};
  findXmlDescendants_(root, 'row').forEach(rowNode => {
    const rowAttribute = rowNode.getAttribute('r');
    if (!rowAttribute) return;
    const rowNumber = Number(rowAttribute.getValue());
    const values = [];
    findXmlChildren_(rowNode, 'c').forEach(cell => {
      const reference = cell.getAttribute('r');
      if (!reference) return;
      const columnIndex = columnIndexFromCellReference_(reference.getValue());
      const typeAttribute = cell.getAttribute('t');
      const type = typeAttribute ? typeAttribute.getValue() : '';
      let value = '';
      if (type === 'inlineStr') {
        value = findXmlDescendants_(cell, 't').map(node => node.getText()).join('');
      } else {
        const valueNode = findXmlChild_(cell, 'v');
        if (valueNode) {
          value = valueNode.getText();
          if (type === 's') value = sharedStrings[Number(value)] || '';
        }
      }
      values[columnIndex] = value;
    });
    rows[rowNumber] = values;
  });
  return rows;
}

function parseAttachmentDetails_(rows, startRow, endRow) {
  const values = {};
  for (let rowNumber = startRow; rowNumber <= endRow; rowNumber++) {
    const row = rows[rowNumber] || [];
    const label = row.slice(0, 3).map(value => String(value || '')).join(' ').trim();
    if (!label) continue;
    let value = '';
    for (let column = 3; column < row.length; column++) {
      if (row[column] != null && String(row[column]).trim()) {
        value = String(row[column]).trim();
        break;
      }
    }
    if (!value) continue;
    if (/report|不具合報告/i.test(label)) values['Report No'] = normalizeExcelQuantity_(value);
    else if (/open\s*date|デバン日/i.test(label)) values['Open Date'] = normalizeExcelDate_(value);
    else if (/invoice|i\/v/i.test(label)) values['Invoice No'] = value;
    else if (/container\s*(?:№|no|number)|コンテナ(?:№|番号)/i.test(label)) values['Container No'] = value;
    else if (/defect\s*(?:qty|quantity)|不具合数量/i.test(label)) values['Defect Qty'] = normalizeExcelQuantity_(value);
    else if (/product\s*(?:code|no)|商品コード/i.test(label)) values['Product Code'] = value;
    else if (/warehouse|倉庫/i.test(label)) values.Warehouse = value;
  }
  const warehouseSource = [
    values['Invoice No'],
    values['Container No'],
    values['Product Code']
  ].join(' ');
  const warehouse = warehouseSource.match(/VS([A-Za-z])/i);
  if (!values.Warehouse && warehouse) values.Warehouse = warehouse[1].toUpperCase();
  return values;
}

function findPreviousWorksheetRow_(rowNumbers, beforeRow) {
  let low = 0;
  let high = rowNumbers.length - 1;
  let previousRow = null;
  while (low <= high) {
    const middle = (low + high) >> 1;
    if (rowNumbers[middle] < beforeRow) {
      previousRow = rowNumbers[middle];
      low = middle + 1;
    } else {
      high = middle - 1;
    }
  }
  return previousRow;
}

function normalizeExcelQuantity_(value) {
  return String(value || '').replace(/^(-?\d+)\.0+$/, '$1');
}

function normalizeExcelDate_(value) {
  const text = String(value || '').trim();
  if (/^\d+(?:\.0+)?$/.test(text)) {
    const date = new Date(Date.UTC(1899, 11, 30) + Number(text) * 86400000);
    return Utilities.formatDate(date, 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy');
  }
  const japaneseDate = text.match(/^(\d{4})年(\d{1,2})月(\d{1,2})日$/);
  if (japaneseDate) {
    return ('0' + japaneseDate[3]).slice(-2) + '/' +
      ('0' + japaneseDate[2]).slice(-2) + '/' + japaneseDate[1];
  }
  const isoDate = text.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (isoDate) {
    return ('0' + isoDate[3]).slice(-2) + '/' +
      ('0' + isoDate[2]).slice(-2) + '/' + isoDate[1];
  }
  return text;
}

function findXmlChild_(node, name) {
  return node.getChildren().find(child => child.getName() === name) || null;
}

function findXmlChildren_(node, name) {
  return node.getChildren().filter(child => child.getName() === name);
}

function findXmlDescendant_(node, name) {
  if (node.getName() === name) return node;
  for (const child of node.getChildren()) {
    const result = findXmlDescendant_(child, name);
    if (result) return result;
  }
  return null;
}

function findXmlDescendants_(node, name) {
  const result = [];
  if (node.getName() === name) result.push(node);
  node.getChildren().forEach(child => result.push.apply(result, findXmlDescendants_(child, name)));
  return result;
}

function relationshipFilePath_(path) {
  const slash = path.lastIndexOf('/');
  return path.substring(0, slash + 1) + '_rels/' + path.substring(slash + 1) + '.rels';
}

function normalizeZipPath_(path) {
  const segments = [];
  String(path).split('/').forEach(segment => {
    if (!segment || segment === '.') return;
    if (segment === '..') segments.pop();
    else segments.push(segment);
  });
  return segments.join('/');
}

function columnIndexFromCellReference_(reference) {
  const letters = String(reference).match(/^[A-Z]+/i);
  if (!letters) return 0;
  return letters[0].toUpperCase().split('').reduce((index, letter) =>
    index * 26 + letter.charCodeAt(0) - 64, 0
  ) - 1;
}

function imageMimeType_(path) {
  const extension = String(path).split('.').pop().toLowerCase();
  return ({
    png: 'image/png',
    gif: 'image/gif',
    bmp: 'image/bmp',
    webp: 'image/webp',
    tif: 'image/tiff',
    tiff: 'image/tiff'
  })[extension] || 'image/jpeg';
}

function saveMainSheetData(payload) {
  const email = requireLixilUser_();
  if (!payload || !Array.isArray(payload.columns) || !Array.isArray(payload.rows)) {
    throw new Error('Dữ liệu bảng không hợp lệ.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const snapshot = getMainSheetSnapshot();
    if (!snapshot.ok) throw new Error(snapshot.message || 'Không đọc được Sheet.');
    if (JSON.stringify(payload.columns) !== JSON.stringify(snapshot.columns)) {
      throw new Error('Cấu trúc cột trên Sheet đã thay đổi. Hãy tải lại dữ liệu trước khi lưu.');
    }

    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheets().find(item => item.getSheetId() === SHEET_GID);
    if (!sheet) throw new Error('Không tìm thấy tab dữ liệu chính.');
    const existingByRow = new Map(snapshot.rows.map(row => [Number(row.__sheetRow), row]));
    const requestedRows = new Set();
    const pending = [];
    let nextAppendRow = sheet.getLastRow() + 1;

    payload.rows.forEach((row, rowIndex) => {
      if (!row || typeof row !== 'object') {
        throw new Error('Dòng ' + (rowIndex + 1) + ' không hợp lệ.');
      }
      const requestedRow = Number(row.__sheetRow);
      const sheetRow = Number.isInteger(requestedRow) && requestedRow > 0
        ? requestedRow
        : nextAppendRow++;
      if (requestedRows.has(sheetRow)) {
        throw new Error('Dữ liệu gửi có dòng Sheet bị lặp: ' + sheetRow + '.');
      }
      requestedRows.add(sheetRow);
      const current = existingByRow.get(sheetRow);
      const changes = [];
      payload.columns.forEach((column, columnIndex) => {
        if (columnIndex === 20) return;
        const value = String(row[column] == null ? '' : row[column]);
        if (current && String(current[column] == null ? '' : current[column]) === value) return;
        if (!current && !value) return;
        changes.push({ column: columnIndex + 1, value: value.startsWith('=') ? "'" + value : value });
      });
      if (changes.length) pending.push({ row: sheetRow, changes: changes });
    });

    pending.forEach(update => {
      let start = 0;
      while (start < update.changes.length) {
        let end = start + 1;
        while (end < update.changes.length &&
          update.changes[end].column === update.changes[end - 1].column + 1) end++;
        const cells = update.changes.slice(start, end);
        sheet.getRange(update.row, cells[0].column, 1, cells.length)
          .setValues([cells.map(cell => cell.value)]);
        start = end;
      }
    });
    return Object.assign({}, getMainSheetSnapshot(), {
      email: email,
      updated_at: new Date().toISOString()
    });
  } finally {
    lock.releaseLock();
  }
}

function saveMainSheetChanges(changes) {
  const email = requireLixilUser_();
  if (!Array.isArray(changes) || changes.length < 1 || changes.length > 500) {
    throw new Error('Chọn từ 1 đến 500 ô cần lưu.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = spreadsheet.getSheets().find(item => item.getSheetId() === SHEET_GID);
    if (!sheet) throw new Error('Không tìm thấy tab dữ liệu chính.');

    const lastRow = sheet.getLastRow();
    const headers = sheet.getRange(1, 1, Math.max(1, Math.min(5, lastRow)), sheet.getLastColumn())
      .getDisplayValues();
    let headerIndex = 0;
    for (let index = 0; index < headers.length; index++) {
      const rowText = headers[index].join(' ').toLowerCase();
      const populated = headers[index].filter(value => String(value).trim()).length;
      if (/(year|invoice|product|picture)/.test(rowText) && populated >= 8) {
        headerIndex = index;
        break;
      }
    }
    const columns = headers[headerIndex].map((value, index) =>
      String(value || '').replace(/[\r\n]+/g, ' ').trim() || 'Column ' + (index + 1)
    );
    const columnIndexes = new Map(columns.map((column, index) => [column, index + 1]));
    const changesByRow = new Map();

    changes.forEach((change, index) => {
      const row = Number(change && change.sheetRow);
      if (!Number.isInteger(row) || row < headerIndex + 2 || row > lastRow) {
        throw new Error('Thay đổi thứ ' + (index + 1) + ' chỉ được áp dụng cho dòng dữ liệu hiện có.');
      }
      if (!change.values || typeof change.values !== 'object' || Array.isArray(change.values)) {
        throw new Error('Dữ liệu chỉnh sửa ở dòng ' + row + ' không hợp lệ.');
      }
      Object.keys(change.values).forEach(column => {
        const columnNumber = columnIndexes.get(column);
        if (!columnNumber) throw new Error('Không tìm thấy cột "' + column + '".');
        if (columnNumber === 21) throw new Error('Cột U được quản lý riêng và không thể sửa tại tab Quản lý dữ liệu.');
        const value = String(change.values[column] == null ? '' : change.values[column]);
        const safeValue = value.startsWith('=') ? "'" + value : value;
        if (!changesByRow.has(row)) changesByRow.set(row, new Map());
        changesByRow.get(row).set(columnNumber, safeValue);
      });
    });

    changesByRow.forEach((rowChanges, row) => {
      const columnsToWrite = Array.from(rowChanges.keys()).sort((a, b) => a - b);
      let start = 0;
      while (start < columnsToWrite.length) {
        let end = start + 1;
        while (end < columnsToWrite.length &&
          columnsToWrite[end] === columnsToWrite[end - 1] + 1) end++;
        const group = columnsToWrite.slice(start, end);
        const range = sheet.getRange(row, group[0], 1, group.length);
        range.setValues([group.map(column => rowChanges.get(column))]);
        start = end;
      }
    });

    return { ok: true, email: email, updatedCells: changesByRow.size };
  } finally {
    lock.releaseLock();
  }
}

function requireLixilUser_() {
  const email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email || !email.endsWith('@lixil.com')) {
    throw new Error('Không xác minh được tài khoản LIXIL. Trong Deploy, chọn Execute as: User accessing the web app và giới hạn quyền truy cập trong LIXIL.');
  }
  return email;
}

function getCurrentUserIdentity() {
  return { ok: true, email: requireLixilUser_() };
}

function buildInputLinkUpdates_(mainSheet, rows) {
  const schema = getMainSheetInputSchema_(mainSheet);
  const lastRow = mainSheet.getLastRow();
  const records = lastRow > schema.headerRow
    ? mainSheet.getRange(schema.headerRow + 1, 1, lastRow - schema.headerRow, schema.lastColumn)
      .getDisplayValues()
    : [];
  const matchedRowsByKey = new Map();
  const matchedRowsByPair = new Map();
  const matchedRowsByInvoiceAlias = new Map();
  const matchedRowsByInvoiceAliasPair = new Map();
  records.forEach((record, index) => {
    const rawInvoice = String(record[schema.invoiceColumn - 1] || '').trim();
    const invoice = normalizeInputMatch_(rawInvoice);
    const product = normalizeInputMatch_(record[schema.productColumn - 1]);
    const dateKey = normalizeInputDateMatch_(record[schema.dateColumn - 1]);
    if (!invoice || !product) return;
    const key = invoice + '|' + product + '|' + dateKey;
    if (!matchedRowsByKey.has(key)) matchedRowsByKey.set(key, []);
    matchedRowsByKey.get(key).push(index + schema.headerRow + 1);
    const pairKey = invoice + '|' + product;
    if (!matchedRowsByPair.has(pairKey)) matchedRowsByPair.set(pairKey, []);
    matchedRowsByPair.get(pairKey).push(index + schema.headerRow + 1);

    const alias = normalizeInvoiceAlias_(rawInvoice) + '|' + product + '|' + dateKey;
    if (!matchedRowsByInvoiceAlias.has(alias)) {
      matchedRowsByInvoiceAlias.set(alias, { keys: new Set(), rows: [] });
    }
    const aliasEntry = matchedRowsByInvoiceAlias.get(alias);
    aliasEntry.keys.add(key);
    aliasEntry.rows.push(index + schema.headerRow + 1);
    const aliasPair = normalizeInvoiceAlias_(rawInvoice) + '|' + product;
    if (!matchedRowsByInvoiceAliasPair.has(aliasPair)) {
      matchedRowsByInvoiceAliasPair.set(aliasPair, { keys: new Set(), rows: [] });
    }
    const aliasPairEntry = matchedRowsByInvoiceAliasPair.get(aliasPair);
    aliasPairEntry.keys.add(key);
    aliasPairEntry.rows.push(index + schema.headerRow + 1);
  });

  const updates = new Map();
  const unmatched = [];
  const newClaims = [];
  rows.forEach((row, index) => {
    if (!Array.isArray(row) || row.length < 10) {
      throw new Error('Dòng ' + (index + 1) + ' thiếu các cột E:N.');
    }
    const product = String(row[5] || '').trim();
    const invoiceParts = row.slice(1, 5).map(value => String(value || '').trim());
    const invoices = invoiceParts.filter(value => value && value !== '-');
    const link = String(row[9] || '').trim();
    if (!product || !invoices.length) {
      throw new Error('Dòng ' + (index + 1) + ': cần Product Code ở cột J và ít nhất một Invoice No ở cột F:I.');
    }
    if (link && !isSupportedInputLink_(link)) {
      throw new Error('Dòng ' + (index + 1) + ': link phải là Google Sheets hoặc AppSheet dùng HTTPS.');
    }

    const productKey = normalizeInputMatch_(product);
    const dateKey = normalizeInputDateMatch_(row[0]);
    const individualMatches = invoices.map(invoice => ({
      invoice: invoice,
      rows: dateKey
        ? matchedRowsByKey.get(normalizeInputMatch_(invoice) + '|' + productKey + '|' + dateKey) || []
        : matchedRowsByPair.get(normalizeInputMatch_(invoice) + '|' + productKey) || []
    }));
    let resolvedInvoices;

    if (individualMatches.every(match => match.rows.length)) {
      resolvedInvoices = individualMatches;
    } else {
      const combinedInvoice = invoiceParts.filter(Boolean).join('');
      const exactKey = normalizeInputMatch_(combinedInvoice) + '|' + productKey + '|' + dateKey;
      let combinedRows = dateKey
        ? matchedRowsByKey.get(exactKey) || []
        : matchedRowsByPair.get(normalizeInputMatch_(combinedInvoice) + '|' + productKey) || [];
      if (!combinedRows.length) {
        const aliasKey = normalizeInvoiceAlias_(combinedInvoice) + '|' + productKey + '|' + dateKey;
        const aliasEntry = dateKey
          ? matchedRowsByInvoiceAlias.get(aliasKey)
          : matchedRowsByInvoiceAliasPair.get(normalizeInvoiceAlias_(combinedInvoice) + '|' + productKey);
        if (aliasEntry && aliasEntry.keys.size === 1) {
          combinedRows = aliasEntry.rows;
        } else if (aliasEntry && aliasEntry.keys.size > 1) {
          throw new Error('Dòng ' + (index + 1) + ': Invoice "' + combinedInvoice +
            '" khớp nhiều Invoice khác nhau trong Sheet sau khi chuẩn hóa số 0 ở cuối. Hãy nhập chính xác Invoice No.');
        }
      }
      if (!combinedRows.length) {
        newClaims.push({
          invoice: combinedInvoice,
          product: product,
          date: row[0],
          quantity: row[6],
          master: row[7],
          phenomenon: row[8],
          link: link
        });
        return;
      }
      resolvedInvoices = [{ invoice: combinedInvoice, rows: combinedRows }];
    }

    resolvedInvoices.forEach(match => {
      const matchingRows = match.rows;
      matchingRows.forEach(sheetRow => {
        const value = link
          ? '=HYPERLINK("' + link.replace(/"/g, '""') + '","Có")'
          : '="Không"';
        if (updates.has(sheetRow) && updates.get(sheetRow) !== value) {
          throw new Error('Có nhiều link khác nhau cho cùng một Invoice/Product. Hãy thống nhất link trong lô.');
        }
        updates.set(sheetRow, value);
      });
    });
  });
  return { updates: updates, unmatched: unmatched, newClaims: newClaims };
}

function getMainSheetInputSchema_(sheet) {
  const lastRow = sheet.getLastRow();
  const lastColumn = sheet.getLastColumn();
  if (!lastColumn) throw new Error('Tab dữ liệu chính chưa có tiêu đề.');
  const headerValues = sheet.getRange(1, 1, Math.max(1, Math.min(5, lastRow)), lastColumn)
    .getDisplayValues();
  let headerOffset = -1;
  for (let index = 0; index < headerValues.length; index++) {
    const text = headerValues[index].join(' ').toLowerCase();
    const populated = headerValues[index].filter(value => String(value).trim()).length;
    if (/(year|invoice|product|picture)/.test(text) && populated >= 8) {
      headerOffset = index;
      break;
    }
  }
  if (headerOffset < 0) throw new Error('Không tìm thấy hàng tiêu đề của tab dữ liệu chính.');

  const headers = headerValues[headerOffset].map(value => normalizeInputMatch_(value));
  const findColumn = aliases => {
    for (const alias of aliases) {
      const column = headers.indexOf(normalizeInputMatch_(alias));
      if (column >= 0) return column + 1;
    }
    return 0;
  };
  const schema = {
    headerRow: headerOffset + 1,
    lastColumn: lastColumn,
    yearColumn: findColumn(['Year']),
    monthColumn: findColumn(['Month Rece']),
    dateColumn: findColumn(['Ngày VN nhận Claim']),
    openDateColumn: findColumn(['Ngày Nhật mở cont', 'Open Date']),
    lineNameColumn: findColumn(['Line Name']),
    tyCartonColumn: findColumn(['Dòng TY', 'TY Carton']),
    invoiceColumn: findColumn(['Invoice No Claim']),
    productColumn: findColumn(['Product']),
    typeSpColumn: findColumn(['TYPE SP', 'TY Line']),
    quantityColumn: findColumn(["Q'ty"]),
    phenomenonColumn: findColumn(['Claim JP']),
    masterColumn: findColumn(['Defect JP', 'Master']),
    pictureColumn: findColumn(['Picture'])
  };
  ['dateColumn', 'invoiceColumn', 'productColumn', 'pictureColumn'].forEach(key => {
    if (!schema[key]) throw new Error('Không tìm thấy cột bắt buộc "' + key + '" trong tab dữ liệu chính.');
  });
  return schema;
}

function appendNewClaimsToMainSheet_(sheet, claims) {
  if (!claims.length) return 0;
  const schema = getMainSheetInputSchema_(sheet);
  const spreadsheet = sheet.getParent();
  const extSheet = spreadsheet.getSheetByName('Copy of EXT');
  const extLastRow = extSheet ? extSheet.getLastRow() : 0;
  const extRows = extSheet && extLastRow > 1
    ? extSheet.getRange(2, 1, extLastRow - 1, Math.max(6, extSheet.getLastColumn()))
      .getValues()
    : [];
  const extMap = new Map();
  extRows.forEach(row => {
    const key = normalizeInputMatch_(row[2]);
    if (key) {
      extMap.set(key, {
        lineName: row[4] || '',
        groupName: String(row[5] || '').trim().toLowerCase()
      });
    }
  });
  const spreadsheetTimeZone = sheet.getParent().getSpreadsheetTimeZone();
  const lastRow = sheet.getLastRow();
  const existingRows = lastRow > schema.headerRow
    ? sheet.getRange(
      schema.headerRow + 1, 1, lastRow - schema.headerRow, schema.lastColumn
    ).getValues()
    : [];
  const existingKeys = new Set();
  existingRows.forEach(row => {
    const invoice = normalizeInputMatch_(row[schema.invoiceColumn - 1]);
    const product = normalizeInputMatch_(row[schema.productColumn - 1]);
    if (!invoice || !product) return;
    existingKeys.add([
      normalizeInputDateMatch_(
        formatClaimDateForDisplay_(row[schema.dateColumn - 1], spreadsheetTimeZone)
      ),
      invoice,
      product
    ].join('|'));
  });

  const uniqueClaims = new Map();
  claims.forEach(claim => {
    const key = normalizeInputMatch_(claim.invoice) + '|' +
      normalizeInputMatch_(claim.product) + '|' + normalizeInputDateMatch_(claim.date);
    const existingKey = [
      normalizeInputDateMatch_(claim.date),
      normalizeInputMatch_(claim.invoice),
      normalizeInputMatch_(claim.product)
    ].join('|');
    if (existingKeys.has(existingKey)) return;
    const previous = uniqueClaims.get(key);
    if (previous && previous.link !== claim.link) {
      throw new Error('Có nhiều link khác nhau cho cùng một claim mới. Hãy thống nhất link trong lô.');
    }
    if (!previous) {
      uniqueClaims.set(key, claim);
      existingKeys.add(existingKey);
    }
  });

  const rows = Array.from(uniqueClaims.values()).map(claim => {
    const values = Array(schema.lastColumn).fill('');
    const parsedDate = parseInputClaimDate_(claim.date);
    const safeCell = value => {
      const text = String(value == null ? '' : value).trim();
      return text.startsWith('=') ? "'" + text : text;
    };
    if (schema.dateColumn) {
      values[schema.dateColumn - 1] = parsedDate || safeCell(claim.date);
    }
    if (schema.openDateColumn) {
      values[schema.openDateColumn - 1] = parsedDate || safeCell(claim.date);
    }
    if (parsedDate && schema.yearColumn) {
      const year = parsedDate.getFullYear() + (parsedDate.getMonth() >= 3 ? 1 : 0);
      values[schema.yearColumn - 1] = 'FYE' + year;
    }
    if (parsedDate && schema.monthColumn) {
      values[schema.monthColumn - 1] = ('0' + (parsedDate.getMonth() + 1)).slice(-2);
    }
    values[schema.invoiceColumn - 1] = safeCell(claim.invoice);
    values[schema.productColumn - 1] = safeCell(claim.product);
    const extInfo = extMap.get(normalizeInputMatch_(claim.product));
    const isFence = Boolean(extInfo && extInfo.groupName === 'fence');
    if (schema.lineNameColumn && extInfo) {
      values[schema.lineNameColumn - 1] = safeCell(extInfo.lineName);
    }
    if (schema.tyCartonColumn) {
      values[schema.tyCartonColumn - 1] = isFence ? 'Carton TY31' : 'Carton TY11';
    }
    if (schema.typeSpColumn) {
      values[schema.typeSpColumn - 1] = isFence ? 'TY31' : 'TY11';
    }
    if (schema.quantityColumn) values[schema.quantityColumn - 1] = safeCell(claim.quantity);
    if (schema.phenomenonColumn) values[schema.phenomenonColumn - 1] = safeCell(claim.phenomenon);
    if (schema.masterColumn) values[schema.masterColumn - 1] = safeCell(claim.master);
    const detailColumn = schema.lastColumn >= 22 ? 22 : 0;
    if (detailColumn && claim.phenomenon) {
      values[detailColumn - 1] = safeCell(claim.phenomenon);
    }
    values[schema.pictureColumn - 1] = claim.link
      ? '=HYPERLINK("' + claim.link.replace(/"/g, '""') + '","Có")'
      : '="Không"';
    return values;
  });
  if (!rows.length) return 0;
  const startRow = sheet.getLastRow() + 1;
  const range = sheet.getRange(startRow, 1, rows.length, schema.lastColumn);
  assertInputRangeEditable_(range, sheet.getName());
  const dateColumns = [schema.dateColumn, schema.openDateColumn].filter(Boolean);
  if (dateColumns.length) {
    const firstDateColumn = Math.min.apply(null, dateColumns);
    const lastDateColumn = Math.max.apply(null, dateColumns);
    const dateRange = sheet.getRange(
      startRow, firstDateColumn, rows.length, lastDateColumn - firstDateColumn + 1
    );
    assertInputRangeEditable_(dateRange, sheet.getName());
    dateRange.setNumberFormat('dd/MM/yyyy');
  }
  range.setValues(rows);
  return rows.length;
}

function normalizeInputDateMatch_(value) {
  const parsed = parseInputClaimDate_(value);
  if (parsed) {
    return parsed.getFullYear() + ('0' + (parsed.getMonth() + 1)).slice(-2) +
      ('0' + parsed.getDate()).slice(-2);
  }
  return normalizeInputMatch_(value);
}

function formatClaimDateForDisplay_(value, timeZone) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, timeZone || Session.getScriptTimeZone(), 'dd/MM/yyyy');
  }
  return String(value == null ? '' : value).trim();
}

function parseInputClaimDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    const dateParts = Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd')
      .split('-').map(Number);
    return new Date(dateParts[0], dateParts[1] - 1, dateParts[2], 12);
  }
  const text = String(value || '').trim();
  let match = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2}|\d{4})$/);
  if (match) {
    let year = Number(match[3]);
    if (year < 100) year += year >= 70 ? 1900 : 2000;
    const date = new Date(year, Number(match[2]) - 1, Number(match[1]), 12);
    if (date.getFullYear() === year && date.getMonth() === Number(match[2]) - 1 &&
      date.getDate() === Number(match[1])) return date;
    return null;
  }
  match = text.match(/^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/);
  if (!match) return null;
  const date = new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]), 12);
  return date.getFullYear() === Number(match[1]) &&
    date.getMonth() === Number(match[2]) - 1 && date.getDate() === Number(match[3])
    ? date
    : null;
}

function writeInputLinkUpdates_(sheet, updates) {
  const rows = Array.from(updates.keys()).sort((a, b) => a - b);
  if (!rows.length) return;
  let rangeStart = rows[0];
  let formulas = [[updates.get(rangeStart)]];
  let previous = rangeStart;
  rows.slice(1).forEach(row => {
    if (row === previous + 1) {
      formulas.push([updates.get(row)]);
    } else {
      const range = sheet.getRange(rangeStart, 21, formulas.length, 1);
      assertInputRangeEditable_(range, sheet.getName());
      range.setFormulas(formulas);
      rangeStart = row;
      formulas = [[updates.get(row)]];
    }
    previous = row;
  });
  const range = sheet.getRange(rangeStart, 21, formulas.length, 1);
  assertInputRangeEditable_(range, sheet.getName());
  range.setFormulas(formulas);
}

function assertInputRangeEditable_(range, sheetName) {
  if (range.canEdit()) return;
  throw new Error(
    'Tài khoản Apps Script không có quyền sửa vùng "' + sheetName + '!"' +
    range.getA1Notation() + '.'
  );
}

function describeWriteAccess_(range, activeEmail) {
  try {
    const sheet = range.getSheet();
    const target = {
      firstRow: range.getRow(),
      lastRow: range.getLastRow(),
      firstColumn: range.getColumn(),
      lastColumn: range.getLastColumn()
    };
    const protections = [];

    [SpreadsheetApp.ProtectionType.SHEET, SpreadsheetApp.ProtectionType.RANGE].forEach(type => {
      sheet.getProtections(type).forEach(protection => {
        const protectedRange = protection.getRange();
        if (!protectedRange) return;
        const overlaps = protectedRange.getRow() <= target.lastRow &&
          protectedRange.getLastRow() >= target.firstRow &&
          protectedRange.getColumn() <= target.lastColumn &&
          protectedRange.getLastColumn() >= target.firstColumn;
        if (!overlaps) return;
        const editors = protection.getEditors().map(user => user.getEmail()).filter(Boolean);
        const exceptions = type === SpreadsheetApp.ProtectionType.SHEET
          ? protection.getUnprotectedRanges().map(item => item.getA1Notation())
          : [];
        protections.push({
          type: type === SpreadsheetApp.ProtectionType.SHEET ? 'SHEET' : 'RANGE',
          range: protectedRange.getA1Notation(),
          warningOnly: protection.isWarningOnly(),
          editors: editors,
          unprotectedRanges: exceptions
        });
      });
    });

    return 'Chẩn đoán quyền: tài khoản LIXIL đã xác thực=' + activeEmail +
      '; canEdit=' + range.canEdit() +
      '; quy tắc bảo vệ giao với vùng=' + JSON.stringify(protections) + '.';
  } catch (diagnosticError) {
    return 'Không đọc được chẩn đoán quyền: ' +
      String(diagnosticError && diagnosticError.message ? diagnosticError.message : diagnosticError);
  }
}

function normalizeInputMatch_(value) {
  return String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');
}

function normalizeInvoiceAlias_(value) {
  return String(value || '')
    .trim()
    .replace(/[-‐‑‒–—]\s*0*([1-9]\d*)\s*$/, '-$1')
    .replace(/[-‐‑‒–—]/g, '-')
    .replace(/\s+/g, '')
    .toUpperCase();
}

function isSupportedInputLink_(value) {
  const match = String(value || '').match(/^https:\/\/([^/?#]+)(\/[^?#]*)?/i);
  if (!match) return false;
  const host = match[1].toLowerCase();
  const path = match[2] || '';
  const isGoogleSheet = (host === 'docs.google.com' || host === 'sheets.google.com')
    && path.indexOf('/spreadsheets/') !== -1;
  const isAppSheet = host === 'appsheet.com' || host.endsWith('.appsheet.com');
  return isGoogleSheet || isAppSheet;
}

function postMessageResponse_(result, event) {
  const origin = event && event.parameter ? String(event.parameter.origin || '') : '';
  const payload = JSON.stringify(result).replace(/</g, '\\u003c');
  const safeOrigin = JSON.stringify(origin);
  return HtmlService.createHtmlOutput(
    '<!doctype html><meta charset="utf-8"><script>' +
    'if(window.opener){window.opener.postMessage({type:"lixil-sheet-submit-result",payload:' +
    payload + '},' + safeOrigin + ');}window.close();' +
    '</script><p>Đã xử lý yêu cầu. Có thể đóng cửa sổ này.</p>'
  );
}
