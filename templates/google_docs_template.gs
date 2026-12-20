/**
 * Google Docs Template Merger & Drive PDF Exporter (Apps Script V8).
 *
 * Clones a master Google Doc template (never mutating the master!), replaces
 * {{PLACEHOLDER}} tokens safely with escaped regex, applies optional RTL
 * direction for Arabic paragraphs, saves/closes before export, and outputs PDF.
 *
 * Required Script Properties (Project Settings > Script Properties — zero secrets in code):
 *   TEMPLATE_DOC_ID   - Master Google Doc ID
 *   OUTPUT_FOLDER_ID  - Destination Google Drive folder ID
 */

function generatePdfFromTemplate(record, isRtl) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var props = PropertiesService.getScriptProperties();
    var templateId = props.getProperty('TEMPLATE_DOC_ID');
    var folderId = props.getProperty('OUTPUT_FOLDER_ID');
    if (!templateId || !folderId) {
      throw new Error('Missing TEMPLATE_DOC_ID or OUTPUT_FOLDER_ID in Script Properties.');
    }

    var safeName = String(record.fileName || 'Document')
      .replace(/[\\/:*?"<>|]/g, '_')
      .trim()
      .slice(0, 80);

    var folder = DriveApp.getFolderById(folderId);
    var copyFile = DriveApp.getFileById(templateId).makeCopy(safeName, folder);
    var doc = DocumentApp.openById(copyFile.getId());
    var body = doc.getBody();
    var header = doc.getHeader();
    var footer = doc.getFooter();

    var tokens = record.tokens || {};
    Object.keys(tokens).forEach(function (key) {
      var pattern = '\\{\\{' + escapeRegExp_(key) + '\\}\\}';
      var value = tokens[key] === null || tokens[key] === undefined ? '' : String(tokens[key]);
      body.replaceText(pattern, value);
      if (header) header.replaceText(pattern, value);
      if (footer) footer.replaceText(pattern, value);
    });

    if (isRtl) {
      var paragraphs = body.getParagraphs();
      paragraphs.forEach(function (p) {
        p.setAlignment(DocumentApp.HorizontalAlignment.RIGHT);
        if (typeof p.setRightToLeft === 'function') {
          p.setRightToLeft(true);
        }
      });
    }

    // Critical: flush changes before converting to PDF so {{TOKENS}} never leak!
    doc.saveAndClose();

    var pdfBlob = copyFile.getAs(MimeType.PDF).setName(safeName + '.pdf');
    var pdfFile = folder.createFile(pdfBlob);

    if (record.trashWorkingCopy !== false) {
      copyFile.setTrashed(true);
    }

    return {
      pdfId: pdfFile.getId(),
      pdfUrl: pdfFile.getUrl(),
      fileName: pdfFile.getName()
    };
  } finally {
    lock.releaseLock();
  }
}

function batchGenerateFromSheet(sheetName, isRtl) {
  var startedMs = Date.now();
  var maxRunMs = 240000; // Stop gracefully at 4 min (under 6-min Apps Script cap)
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName || 'BatchQueue');
  if (!sheet) throw new Error('Sheet not found: ' + sheetName);

  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  var headers = values[0].map(function (h) { return String(h).trim(); });
  var statusCol = headers.indexOf('PDF_URL');
  var results = [];

  for (var r = 1; r < values.length; r++) {
    if (Date.now() - startedMs > maxRunMs) break; // Resume on next trigger
    if (statusCol >= 0 && values[r][statusCol]) continue; // Idempotent skip
    var tokens = {};
    headers.forEach(function (h, c) {
      if (h && h !== 'PDF_URL') tokens[h] = values[r][c];
    });
    var stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyyMMdd');
    var res = generatePdfFromTemplate({
      fileName: (tokens.RefCode || ('Row_' + (r + 1))) + '_' + stamp,
      tokens: tokens,
      trashWorkingCopy: true
    }, Boolean(isRtl));
    if (statusCol >= 0) {
      sheet.getRange(r + 1, statusCol + 1).setValue(res.pdfUrl);
    }
    results.push(res);
  }
  return results;
}

function escapeRegExp_(text) {
  return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
