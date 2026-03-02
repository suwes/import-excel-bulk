/**
 * Code.gs
 * Patch lengkap: perbaikan header mismatch, kolom Source File, chunked writes,
 * convertAndExtract, writeHeaderIfNeeded.
 *
 * REQUIRE: Advanced Drive Service (Drive API) enabled for convertAndExtract to work.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Import Excel')
    .addItem('Open Import Popup', 'showImportPopup')
    .toUi ? SpreadsheetApp.getUi().addMenu('Import Excel', [{name:'Open Import Popup', functionName:'showImportPopup'}]) : SpreadsheetApp.getUi().createMenu('Import Excel').addItem('Open Import Popup', 'showImportPopup').addToUi();
}

function showImportPopup() {
  var html = HtmlService.createHtmlOutputFromFile('Index')
      .setWidth(980)
      .setHeight(720);
  SpreadsheetApp.getUi().showModalDialog(html, 'Import Excel — Popup');
}

/**
 * Backward-compatible: single large payload writer (kept for compatibility).
 * Will pad/truncate each row to expectedCols (header.length + 1 for Source File) if provided in options.expectedCols.
 */
function processParsedData(parsedArray, options, filters) {
  try {
    if (!parsedArray || !parsedArray.length || !Array.isArray(parsedArray[0])) {
      return { ok:false, message: 'Data tidak valid (bukan array 2D).' };
    }
    options = options || {};
    var includeHeader = (options.includeHeader === undefined) ? true : !!options.includeHeader;

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { ok:false, message: 'Spreadsheet aktif tidak ditemukan.' };

    // Apply drop columns BEFORE filters
    var processed = dropColumnsFromAoa(parsedArray, options.columnsToDrop || []);
    // apply filters on server (AND)
    var filtered = applyFiltersServer(processed, filters);

    // Determine expected columns based on header
    var header = filtered[0] || [];
    var expectedCols = header.length + 1; // +1 for "Source File" column
    // build headerOut
    var headerOut = header.slice();
    headerOut.push('Source File');

    // Prepare rows to write (include or exclude header)
    var rowsToWrite = [];
    if (includeHeader) rowsToWrite.push(padRow(headerOut, expectedCols));
    for (var i = 1; i < filtered.length; i++) {
      var r = filtered[i].slice();
      // if no source info in this mode, put empty
      r.push('');
      rowsToWrite.push(padRow(r, expectedCols));
    }

    // Write using chunked writer to avoid timeouts
    var writeResult = writeRowsChunkFull(rowsToWrite, options, expectedCols);
    return writeResult;

  } catch (e) {
    return { ok:false, message: e && e.message ? e.message : String(e) };
  }
}

/**
 * Convert base64 file via Drive API to Google Sheet and return 2D array.
 * Requires Advanced Drive Service enabled.
 */
function convertAndExtract(base64Data, filename, sheetNameChoice) {
  try {
    if (!base64Data) throw new Error('No file payload.');
    var bytes = Utilities.base64Decode(base64Data);
    var blob = Utilities.newBlob(bytes, 'application/octet-stream', filename);

    var resource = {
      title: filename
    };
    // convert: true — requires Advanced Drive Service
    var inserted = Drive.Files.insert(resource, blob, { convert: true });
    if (!inserted || !inserted.id) throw new Error('Drive conversion failed or returned no id.');
    var ss = SpreadsheetApp.openById(inserted.id);
    var sheet = null;
    if (sheetNameChoice) sheet = ss.getSheetByName(sheetNameChoice);
    if (!sheet) sheet = ss.getSheets()[0];
    var data = sheet.getDataRange().getValues();

    try { Drive.Files.remove(inserted.id); } catch(e) { /* ignore */ }

    return data;
  } catch (e) {
    throw e;
  }
}

/**
 * writeRowsChunk(rows, options)
 * Used by client chunked workflow. Appends/inserts/overwrites chunk of rows.
 * Ensures rows are padded/truncated to expectedCols if provided (or infer from first row).
 */
function writeRowsChunk(rows, options) {
  try {
    if (!rows || !rows.length) return { ok:true, writtenRows:0 };
    options = options || {};
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = options.targetSheetName ? ss.getSheetByName(options.targetSheetName) : ss.getActiveSheet();
    if (!sheet && options.targetSheetName) sheet = ss.insertSheet(options.targetSheetName);
    if (!sheet) sheet = ss.getActiveSheet();

    var startCol = options.startCol ? Math.max(1, Math.floor(options.startCol)) : 1;
    var mode = options.mode || 'append';
    var numRows = rows.length;
    var numCols = rows[0].length;

    // If expectedCols provided, pad each row accordingly
    var expectedCols = options.expectedCols || numCols;
    var normalized = rows.map(function(r){ return padRow(r, expectedCols); });

    if (mode === 'append') {
      var writeRow = Math.max(1, sheet.getLastRow() + 1);
      ensureSheetSize(sheet, writeRow + normalized.length - 1, startCol + expectedCols - 1);
      sheet.getRange(writeRow, startCol, normalized.length, expectedCols).setValues(normalized);
      return { ok:true, writtenRows: normalized.length, writtenCols: expectedCols, targetSheet: sheet.getName() };
    }

    if (mode === 'insertAt') {
      var startRow = options.startRow ? Math.max(1, Math.floor(options.startRow)) : 1;
      sheet.insertRowsBefore(startRow, normalized.length);
      ensureSheetSize(sheet, startRow + normalized.length - 1, startCol + expectedCols - 1);
      sheet.getRange(startRow, startCol, normalized.length, expectedCols).setValues(normalized);
      return { ok:true, writtenRows: normalized.length, writtenCols: expectedCols, targetSheet: sheet.getName() };
    }

    // overwrite at startRow/startCol
    var startRow = options.startRow ? Math.max(1, Math.floor(options.startRow)) : 1;
    ensureSheetSize(sheet, startRow + normalized.length - 1, startCol + expectedCols - 1);
    sheet.getRange(startRow, startCol, normalized.length, expectedCols).setValues(normalized);
    return { ok:true, writtenRows: normalized.length, writtenCols: expectedCols, targetSheet: sheet.getName() };

  } catch (e) {
    return { ok:false, message: e && e.message ? e.message : String(e) };
  }
}

/**
 * writeRowsChunkFull - helper for processParsedData to write many rows in chunks,
 * and ensure header is present if includeHeader true.
 */
function writeRowsChunkFull(rows, options, expectedCols) {
  try {
    options = options || {};
    options.expectedCols = expectedCols || (rows[0] ? rows[0].length : 0);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = options.targetSheetName ? ss.getSheetByName(options.targetSheetName) : ss.getActiveSheet();
    if (!sheet && options.targetSheetName) sheet = ss.insertSheet(options.targetSheetName);
    if (!sheet) sheet = ss.getActiveSheet();

    // If mode append & includeHeader true, write header only if sheet empty
    if (options.mode === 'append' && options.includeHeader && rows.length>0) {
      var headerRow = rows[0];
      if (sheet.getLastRow() === 0) {
        ensureSheetSize(sheet, 1, options.startCol + expectedCols - 1);
        sheet.getRange(1, options.startCol || 1, 1, expectedCols).setValues([padRow(headerRow, expectedCols)]);
        // then remove header from rows to write body
        rows = rows.slice(1);
      } else {
        // if not empty and skipHeaderWhenAppending true, remove header from rows to write
        if (options.skipHeaderWhenAppending && rows.length>0) rows = rows.slice(1);
      }
    }

    // chunked writing
    var maxRowsPerBatch = 10000;
    var written = 0;
    for (var i=0;i<rows.length;i+=maxRowsPerBatch) {
      var chunk = rows.slice(i, i+maxRowsPerBatch);
      var res = writeRowsChunk(chunk, options);
      if (!res.ok) return res;
      written += res.writtenRows;
    }
    return { ok:true, writtenRows: written, writtenCols: expectedCols, targetSheet: sheet.getName() };
  } catch (e) {
    return { ok:false, message: e && e.message ? e.message : String(e) };
  }
}

/* ----------------- helpers ----------------- */

function padRow(row, len) {
  var out = (row || []).slice();
  for (var i = out.length; i < len; i++) out.push('');
  if (out.length > len) out = out.slice(0, len);
  return out;
}

function ensureSheetSize(sheet, minRows, minCols) {
  if (sheet.getMaxRows() < minRows) sheet.insertRowsAfter(sheet.getMaxRows(), minRows - sheet.getMaxRows());
  if (sheet.getMaxColumns() < minCols) sheet.insertColumnsAfter(sheet.getMaxColumns(), minCols - sheet.getMaxColumns());
}

function dropColumnsFromAoa(values, columnsToDrop) {
  if (!columnsToDrop || columnsToDrop.length === 0) return values;
  var header = values[0].map(function(h){ return (h === null || h === undefined) ? '' : h.toString(); });
  var dropIdxSet = {};
  columnsToDrop.forEach(function(c) {
    if (c === null || c === undefined || c === '') return;
    if (!isNaN(c) && String(c).trim() !== '') {
      var idx = parseInt(c, 10) - 1;
      if (idx >= 0 && idx < header.length) dropIdxSet[idx] = true;
    } else {
      var found = header.indexOf(String(c));
      if (found !== -1) dropIdxSet[found] = true;
    }
  });
  var indices = Object.keys(dropIdxSet).map(function(x){ return parseInt(x,10); }).sort(function(a,b){return a-b;});
  if (indices.length === 0) return values;
  return values.map(function(row){
    var newRow = [];
    for (var i=0;i<row.length;i++){
      if (!dropIdxSet[i]) newRow.push(row[i]);
    }
    return newRow;
  });
}

/**
 * applyFiltersServer - supports multi-column spec like 'Province|Region' or '1|2'
 * and robust normalization (lowercase + remove diacritics).
 */
function applyFiltersServer(values, filters) {
  if (!filters || filters.length === 0) return values;
  var header = values[0].map(function(h){ return (h === null || h === undefined) ? '' : h.toString(); });
  var rows = values.slice(1);

  var parseToDate = function(v) {
    if (v instanceof Date) return v;
    if (typeof v === 'number') return new Date(v);
    if (!v) return null;
    var d = new Date(v);
    return isNaN(d.getTime()) ? null : d;
  };

  function normalizeStr(s) {
    if (s === null || s === undefined) return '';
    try {
      return String(s).toLowerCase().trim().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    } catch(e) {
      return String(s).toLowerCase().trim();
    }
  }

  var filterFuncs = filters.map(function(f) {
    var colSpec = f.column;
    var colSpecs = [];
    if (Array.isArray(colSpec)) {
      colSpecs = colSpec.slice();
    } else if (typeof colSpec === 'string' && colSpec.indexOf('|') !== -1) {
      colSpecs = colSpec.split('|').map(function(s){ return s.trim(); }).filter(Boolean);
    } else {
      colSpecs = [colSpec];
    }

    var colIdxList = [];
    for (var ii=0; ii<colSpecs.length; ii++) {
      var c = colSpecs[ii];
      if (typeof c === 'number' || (!isNaN(c) && String(c).trim() !== '')) {
        var idx = parseInt(c,10) - 1;
        if (idx >= 0 && idx < header.length) colIdxList.push(idx);
      } else {
        var found = header.indexOf(String(c));
        if (found !== -1) colIdxList.push(found);
      }
    }
    if (colIdxList.length === 0) throw new Error("Column '" + f.column + "' tidak ditemukan pada header: " + header.join(', '));

    var op = (f.op || '=').toString().toLowerCase();
    var val = f.value;

    function testCell(cell) {
      var cellStr = cell === null || cell === undefined ? '' : cell.toString();
      var valStr = val === null || val === undefined ? '' : (typeof val === 'object' ? JSON.stringify(val) : val.toString());

      // date exact
      if (op === 'date_on') {
        var cd = parseToDate(cell);
        var vd = parseToDate(val);
        if (!cd || !vd) return false;
        return cd.getFullYear() === vd.getFullYear() && cd.getMonth() === vd.getMonth() && cd.getDate() === vd.getDate();
      }
      // date between
      if (op === 'date_between') {
        var cd2 = parseToDate(cell);
        var from = parseToDate(val && val.from);
        var to = parseToDate(val && val.to);
        if (!cd2) return false;
        if (from && cd2 < from) return false;
        if (to && cd2 > to) return false;
        return true;
      }

      // numeric / date comparisons
      if (['>', '<', '>=', '<='].indexOf(op) !== -1) {
        var cellNum = parseFloat(cell);
        var valNum = parseFloat(val);
        if (!isNaN(cellNum) && !isNaN(valNum)) {
          switch(op) {
            case '>': return cellNum > valNum;
            case '<': return cellNum < valNum;
            case '>=': return cellNum >= valNum;
            case '<=': return cellNum <= valNum;
          }
        }
        var cd3 = parseToDate(cell);
        var vd3 = parseToDate(val);
        if (cd3 && vd3) {
          switch(op) {
            case '>': return cd3.getTime() > vd3.getTime();
            case '<': return cd3.getTime() < vd3.getTime();
            case '>=': return cd3.getTime() >= vd3.getTime();
            case '<=': return cd3.getTime() <= vd3.getTime();
          }
        }
        var cellS = normalizeStr(cellStr);
        var valS = normalizeStr(valStr);
        switch(op) {
          case '>': return cellS > valS;
          case '<': return cellS < valS;
          case '>=': return cellS >= valS;
          case '<=': return cellS <= valS;
        }
      }

      // support explicit null checks and "is not null" variants
      // treat empty string, null, undefined as NULL
      var isNull = (cell === null || cell === undefined || String(cell).trim() === '');
      // common op values that mention null or not-null
      if (op.indexOf('null') !== -1) {
        // op contains 'null'
        if (op.indexOf('not') !== -1 || op.indexOf('!') !== -1 || op.indexOf('<>') !== -1) {
          return !isNull;
        } else {
          return isNull;
        }
      }
      // also support operators passed as explicit flags like '<>' meaning not null
      if (op === '<>' || op === '!=' || op === '!null' || op === 'notnull' || op === 'isnotnull' || op === 'is_not_null' || op === 'is not null' || op === 'not null') {
        return !isNull;
      }
      if (op === '==' || op === '=' ) {
        // normal equality handled below
      }

      var nCell = normalizeStr(cellStr);
      var nVal = normalizeStr(valStr);

      switch(op) {
        case '=': return cell == val;
        case '!=': return cell != val;
        case 'contains': return nCell.indexOf(nVal) !== -1;
        case 'notcontains': return nCell.indexOf(nVal) === -1;
        case 'startswith': return nCell.indexOf(nVal) === 0;
        case 'endswith': return nCell.slice(-nVal.length) === nVal;
        case 'in':
          var arr = Array.isArray(val) ? val : (valStr.split(',').map(function(s){return s.trim();}));
          var narr = arr.map(function(x){ return normalizeStr(x); });
          return narr.indexOf(nCell) !== -1;
        default:
          throw new Error("Operator filter tidak dikenali: " + op);
      }
    }

    return function(row) {
      for (var j=0;j<colIdxList.length;j++){
        var ci = colIdxList[j];
        var cell = row[ci];
        try {
          if (testCell(cell)) return true;
        } catch(e) {
          continue;
        }
      }
      return false;
    };
  });

  var filteredRows = rows.filter(function(r) {
    for (var i=0;i<filterFuncs.length;i++){
      if (!filterFuncs[i](r)) return false;
    }
    return true;
  });

  return [header].concat(filteredRows);
}
