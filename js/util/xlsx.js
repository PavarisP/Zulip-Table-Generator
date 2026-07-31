/* Shared .xlsx workbook reader — pure browser, no libraries.
 *
 * An .xlsx file is a ZIP of XML parts. We inflate it with the browser's built-in
 * DecompressionStream and parse the XML with DOMParser, so nothing is uploaded
 * and no third-party dependency is needed.
 *
 * Public API:
 *   XlsxReader.readWorkbook(arrayBuffer) -> Promise<[{ name, rows }]>
 *     name : the sheet's tab name (as shown in Excel)
 *     rows : a dense 2D array of cell strings (row-major, gaps filled with "")
 *
 * Numbers are returned as their stored text; cells whose style is a date/time
 * format are converted to an ISO-style "YYYY-MM-DD[ HH:MM]" string.
 *
 * Throws if the browser lacks DecompressionStream or the file isn't a valid ZIP.
 */
(function (global) {
  "use strict";

  var RELS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

  // Built-in Excel number-format ids that are dates/times (ECMA-376 §18.8.30).
  var BUILTIN_DATE_FMT = {};
  [14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
    45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58].forEach(function (id) {
    BUILTIN_DATE_FMT[id] = true;
  });

  function pad2(n) { return (n < 10 ? "0" : "") + n; }

  // Inflate a raw DEFLATE buffer using the browser's DecompressionStream.
  async function inflateRaw(bytes) {
    var stream = new Blob([bytes]).stream()
      .pipeThrough(new DecompressionStream("deflate-raw"));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  // Minimal ZIP reader — returns { entryName: Uint8Array }.
  async function unzip(arrayBuffer) {
    var dv = new DataView(arrayBuffer);
    var u8 = new Uint8Array(arrayBuffer);

    var eocd = -1;
    for (var i = u8.length - 22; i >= 0; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error("Not a valid .xlsx file (ZIP end record not found).");

    var count = dv.getUint16(eocd + 10, true);
    var off = dv.getUint32(eocd + 16, true);
    var files = {};
    var dec = new TextDecoder();

    for (var n = 0; n < count; n++) {
      if (dv.getUint32(off, true) !== 0x02014b50) break;   // central-dir header
      var method = dv.getUint16(off + 10, true);
      var compSize = dv.getUint32(off + 20, true);
      var nameLen = dv.getUint16(off + 28, true);
      var extraLen = dv.getUint16(off + 30, true);
      var cmntLen = dv.getUint16(off + 32, true);
      var localOff = dv.getUint32(off + 42, true);
      var name = dec.decode(u8.subarray(off + 46, off + 46 + nameLen));

      var lNameLen = dv.getUint16(localOff + 26, true);
      var lExtraLen = dv.getUint16(localOff + 28, true);
      var dataStart = localOff + 30 + lNameLen + lExtraLen;
      var comp = u8.subarray(dataStart, dataStart + compSize);

      files[name] = method === 0 ? comp : await inflateRaw(comp);
      off += 46 + nameLen + extraLen + cmntLen;
    }
    return files;
  }

  function parseXml(files, name, dec) {
    if (!files[name]) return null;
    return new DOMParser().parseFromString(dec.decode(files[name]), "application/xml");
  }

  // "B12" -> 1 (0-based column index); -1 if no column letters present.
  function colToIndex(ref) {
    var letters = (ref || "").replace(/[0-9]+/g, "");
    if (!letters) return -1;
    var idx = 0;
    for (var i = 0; i < letters.length; i++) {
      idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    return idx - 1;
  }

  // A format code is a date/time if — after removing literals — it uses date/time
  // tokens (y, d, h, s, or a month token like "mmm").
  function fmtIsDate(code) {
    if (!code) return false;
    var f = code.replace(/\\./g, "").replace(/"[^"]*"/g, "").replace(/\[[^\]]*\]/g, "");
    return /[ydhs]/i.test(f) || /m{3,}/i.test(f);
  }

  // Set of cellXfs indices (a cell's `s` attribute) whose format is a date.
  function dateStyleSet(files, dec) {
    var set = {};
    var doc = parseXml(files, "xl/styles.xml", dec);
    if (!doc) return set;

    // Custom number formats: numFmtId -> whether it's a date format.
    var customIsDate = {};
    var numFmts = doc.getElementsByTagName("numFmt");
    for (var i = 0; i < numFmts.length; i++) {
      var id = parseInt(numFmts[i].getAttribute("numFmtId"), 10);
      customIsDate[id] = fmtIsDate(numFmts[i].getAttribute("formatCode"));
    }

    var cellXfs = doc.getElementsByTagName("cellXfs")[0];
    if (!cellXfs) return set;
    var xfs = cellXfs.getElementsByTagName("xf");
    for (var x = 0; x < xfs.length; x++) {
      var fmtId = parseInt(xfs[x].getAttribute("numFmtId") || "0", 10);
      if (BUILTIN_DATE_FMT[fmtId] || customIsDate[fmtId]) set[x] = true;
    }
    return set;
  }

  // Excel serial date -> "YYYY-MM-DD" (adds " HH:MM[:SS]" when a time part exists).
  // 25569 = days between the Excel epoch (with its 1900 leap-year quirk) and Unix.
  function serialToDate(serial) {
    var ms = Math.round((serial - 25569) * 86400) * 1000;
    var d = new Date(ms);
    if (isNaN(d.getTime())) return String(serial);
    var out = d.getUTCFullYear() + "-" + pad2(d.getUTCMonth() + 1) + "-" + pad2(d.getUTCDate());
    if (serial - Math.floor(serial) > 1e-9) {
      out += " " + pad2(d.getUTCHours()) + ":" + pad2(d.getUTCMinutes());
      if (d.getUTCSeconds()) out += ":" + pad2(d.getUTCSeconds());
    }
    return out;
  }

  function readSharedStrings(files, dec) {
    var sst = [];
    var doc = parseXml(files, "xl/sharedStrings.xml", dec);
    if (!doc) return sst;
    var sis = doc.getElementsByTagName("si");
    for (var i = 0; i < sis.length; i++) {
      var ts = sis[i].getElementsByTagName("t");
      var text = "";
      if (ts.length) { for (var j = 0; j < ts.length; j++) text += ts[j].textContent; }
      else text = sis[i].textContent;
      sst.push(text);
    }
    return sst;
  }

  function cellValue(c, sst, dateStyles) {
    var t = c.getAttribute("t");
    var v, i;
    if (t === "s") {
      v = c.getElementsByTagName("v")[0];
      return v ? (sst[parseInt(v.textContent, 10)] || "") : "";
    }
    if (t === "inlineStr") {
      var ts = c.getElementsByTagName("t");
      var text = "";
      for (i = 0; i < ts.length; i++) text += ts[i].textContent;
      return text;
    }
    if (t === "str") {                     // formula result (string)
      v = c.getElementsByTagName("v")[0];
      return v ? v.textContent : "";
    }
    if (t === "b") {                        // boolean
      v = c.getElementsByTagName("v")[0];
      return v && v.textContent === "1" ? "TRUE" : "FALSE";
    }
    // number (or date, when the cell's style is a date format)
    v = c.getElementsByTagName("v")[0];
    var raw = v ? v.textContent : "";
    var s = c.getAttribute("s");
    if (raw !== "" && s != null && dateStyles[parseInt(s, 10)] && !isNaN(parseFloat(raw))) {
      return serialToDate(parseFloat(raw));
    }
    return raw;
  }

  function readSheetGrid(doc, sst, dateStyles) {
    var rows = [];
    var rowEls = doc.getElementsByTagName("row");
    for (var r = 0; r < rowEls.length; r++) {
      var cellEls = rowEls[r].getElementsByTagName("c");
      var sparse = [];
      var maxIdx = -1;
      for (var c = 0; c < cellEls.length; c++) {
        var ci = colToIndex(cellEls[c].getAttribute("r"));
        if (ci < 0) ci = maxIdx + 1;       // no ref → next column
        sparse[ci] = cellValue(cellEls[c], sst, dateStyles);
        if (ci > maxIdx) maxIdx = ci;
      }
      var dense = [];
      for (var k = 0; k <= maxIdx; k++) dense.push(sparse[k] == null ? "" : sparse[k]);
      rows.push(dense);
    }
    // Drop trailing all-empty rows.
    while (rows.length && rows[rows.length - 1].every(function (x) { return x === ""; })) {
      rows.pop();
    }
    return rows;
  }

  function worksheetPathsInOrder(files) {
    return Object.keys(files)
      .filter(function (n) { return /^xl\/worksheets\/sheet\d+\.xml$/.test(n); })
      .sort(function (a, b) {
        return (parseInt(a.match(/\d+/), 10) || 0) - (parseInt(b.match(/\d+/), 10) || 0);
      });
  }

  async function readWorkbook(arrayBuffer) {
    if (typeof DecompressionStream === "undefined") {
      throw new Error("This browser can’t open .xlsx files. Try Google Chrome or Microsoft Edge.");
    }
    var files = await unzip(arrayBuffer);
    var dec = new TextDecoder("utf-8");

    var sst = readSharedStrings(files, dec);
    var dateStyles = dateStyleSet(files, dec);
    var fallbackPaths = worksheetPathsInOrder(files);

    var sheets = [];
    var wb = parseXml(files, "xl/workbook.xml", dec);
    var rels = parseXml(files, "xl/_rels/workbook.xml.rels", dec);
    var relMap = {};
    if (rels) {
      var relEls = rels.getElementsByTagName("Relationship");
      for (var i = 0; i < relEls.length; i++) {
        relMap[relEls[i].getAttribute("Id")] = relEls[i].getAttribute("Target");
      }
    }

    if (wb) {
      var sheetEls = wb.getElementsByTagName("sheet");   // in workbook (tab) order
      for (var s = 0; s < sheetEls.length; s++) {
        var el = sheetEls[s];
        var name = el.getAttribute("name") || ("Sheet" + (s + 1));
        var rid = el.getAttribute("r:id") || el.getAttributeNS(RELS_NS, "id");
        var path = null;
        var target = rid && relMap[rid];
        if (target) {
          target = target.replace(/^\.\//, "");
          path = target.charAt(0) === "/" ? target.slice(1) : "xl/" + target;
        }
        if (!path || !files[path]) path = fallbackPaths[s];   // resolve by position
        if (path && files[path]) {
          var doc = parseXml(files, path, dec);
          sheets.push({ name: name, rows: readSheetGrid(doc, sst, dateStyles) });
        }
      }
    }

    // Fallback: no workbook.xml sheet list — read worksheets by file order.
    if (!sheets.length) {
      for (var p = 0; p < fallbackPaths.length; p++) {
        var d = parseXml(files, fallbackPaths[p], dec);
        sheets.push({ name: "Sheet" + (p + 1), rows: readSheetGrid(d, sst, dateStyles) });
      }
    }

    if (!sheets.length) throw new Error("No worksheets found in the workbook.");
    return sheets;
  }

  global.XlsxReader = { readWorkbook: readWorkbook };
})(window);
