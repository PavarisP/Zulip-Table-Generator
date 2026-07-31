/* CSV / Excel → Zulip Table — client-side converter.
 *
 * Three ways to get a table:
 *   • Upload CSV   — read a .csv locally (never uploaded).
 *   • Upload Excel — read a .xlsx locally; pick which sheets to convert, each
 *                    becomes its own output tab named after the sheet.
 *   • Build        — type a table by hand in an editable grid.
 * All feed the same pipeline that emits a GitHub-flavoured Markdown table ready
 * to paste into Zulip (Zulip requires the `| --- |` header-separator row).
 *
 * .xlsx parsing is delegated to the shared XlsxReader util (js/util/xlsx.js),
 * which must be loaded before this file.
 * In-cell newlines are collapsed to a single space — Zulip table rows can't span
 * lines, and <br> is stripped by many Zulip installs, so collapsing is the one
 * mode that always renders correctly.
 */
(function () {
  "use strict";

  var mode = "upload";              // "upload" | "build"
  var rawText = "";                 // last-loaded CSV text (upload / CSV)
  var csvSheetName = "CSV";         // tab name for a single CSV table
  var workbookSheets = null;        // [{name, rows}] once an .xlsx is loaded
  var sheetSelected = {};           // sheet name -> included in the output?
  var gridData = starterGrid();     // 2D array of cell strings (build mode)
  var activeSheet = 0;              // index into the output sheet list
  var activeTab = "preview";        // "preview" | "source"
  var lastMarkdown = "";            // active sheet's Markdown (for Copy)

  var $ = function (id) { return document.getElementById(id); };
  var hasHeader = function () { return $("cz-header").checked; };

  function starterGrid() {
    return [
      ["Column 1", "Column 2", "Column 3"],
      ["", "", ""],
      ["", "", ""]
    ];
  }

  // ── CSV parsing (RFC 4180: quotes, "" escapes, delimiters/newlines in quotes) ──
  function detectDelimiter(text) {
    var firstLine = "", inQ = false;
    for (var i = 0; i < text.length; i++) {
      var c = text[i];
      if (c === '"') inQ = !inQ;
      else if ((c === "\n" || c === "\r") && !inQ) break;
      firstLine += c;
    }
    var best = ",", bestCount = -1;
    [",", ";", "\t", "|"].forEach(function (d) {
      var count = firstLine.split(d).length - 1;
      if (count > bestCount) { bestCount = count; best = d; }
    });
    return best;
  }

  function parseCSV(text, delim) {
    var rows = [], row = [], field = "", inQ = false, i = 0;
    while (i < text.length) {
      var c = text[i];
      if (inQ) {
        if (c === '"') {
          if (text[i + 1] === '"') { field += '"'; i += 2; continue; }
          inQ = false; i++; continue;
        }
        field += c; i++; continue;
      }
      if (c === '"') { inQ = true; i++; continue; }
      if (c === delim) { row.push(field); field = ""; i++; continue; }
      if (c === "\r") { i++; continue; }
      if (c === "\n") { row.push(field); rows.push(row); row = []; field = ""; i++; continue; }
      field += c; i++;
    }
    row.push(field); rows.push(row);
    while (rows.length && rows[rows.length - 1].every(function (v) { return v === ""; })) {
      rows.pop();
    }
    return rows;
  }

  function currentDelim() {
    var sel = $("cz-delim").value;
    return sel === "auto" ? detectDelimiter(rawText) : sel === "tab" ? "\t" : sel;
  }

  // ── Cell helpers ──
  function mdCell(value) {
    return String(value == null ? "" : value)
      .replace(/\|/g, "\\|")          // escape pipes so they don't break the table
      .replace(/\s*\r?\n\s*/g, " ")   // collapse in-cell newlines to a single space
      .replace(/^\s+|\s+$/g, "");     // trim
  }
  function oneLine(value) {
    return String(value == null ? "" : value).replace(/\s*\r?\n\s*/g, " ");
  }
  function sepCell(align) {
    switch (align) {
      case "center": return ":--:";
      case "right": return "---:";
      default: return "---";   // "none" = left-aligned (Zulip's default)
    }
  }
  function colCount(rows) {
    return rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
  }

  function buildMarkdown(rows, header, align) {
    var cols = colCount(rows);
    if (cols === 0) return "";
    var headerRow, body;
    if (header) { headerRow = rows[0].slice(); body = rows.slice(1); }
    else {
      headerRow = [];
      for (var k = 0; k < cols; k++) headerRow.push("Column " + (k + 1));
      body = rows;
    }
    var pad = function (r) { var a = r.slice(); while (a.length < cols) a.push(""); return a; };

    var lines = [];
    lines.push("| " + pad(headerRow).map(mdCell).join(" | ") + " |");
    var sep = [];
    for (var s = 0; s < cols; s++) sep.push(sepCell(align));
    lines.push("| " + sep.join(" | ") + " |");
    body.forEach(function (r) { lines.push("| " + pad(r).map(mdCell).join(" | ") + " |"); });
    return lines.join("\n");
  }

  // ── Rendered preview (mirrors how Zulip shows the table) ──
  function buildPreview(rows, header) {
    var cols = colCount(rows);
    var table = document.createElement("table");
    table.className = "cz-table";
    var headerRow, body;
    if (header) { headerRow = rows[0]; body = rows.slice(1); }
    else {
      headerRow = [];
      for (var k = 0; k < cols; k++) headerRow.push("Column " + (k + 1));
      body = rows;
    }
    // Cells use textContent (never innerHTML) so table data can't inject markup.
    var thead = document.createElement("thead");
    var htr = document.createElement("tr");
    for (var c = 0; c < cols; c++) {
      var th = document.createElement("th");
      th.textContent = oneLine(headerRow[c]);
      htr.appendChild(th);
    }
    thead.appendChild(htr);
    table.appendChild(thead);

    var tbody = document.createElement("tbody");
    body.forEach(function (r) {
      var tr = document.createElement("tr");
      for (var c2 = 0; c2 < cols; c2++) {
        var td = document.createElement("td");
        td.textContent = oneLine(r[c2]);
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    });
    table.appendChild(tbody);
    return table;
  }

  // ── Markdown source view with light syntax colouring ──
  function renderSource(md) {
    var pre = document.createElement("pre");
    pre.className = "cz-md";
    md.split("\n").forEach(function (line) {
      var isSep = /^\|[\s:|-]+\|$/.test(line);
      for (var i = 0; i < line.length; i++) {
        var ch = line[i];
        if (ch === "\\" && line[i + 1] === "|") {
          var esc = document.createElement("span");
          esc.className = "cz-esc"; esc.textContent = "\\|";
          pre.appendChild(esc); i++; continue;
        }
        var span = document.createElement("span");
        if (ch === "|") span.className = "cz-pipe";
        else if (isSep && (ch === "-" || ch === ":")) span.className = "cz-sep";
        span.textContent = ch;
        pre.appendChild(span);
      }
      pre.appendChild(document.createTextNode("\n"));
    });
    return pre;
  }

  function showEmpty(out) {
    var e = document.createElement("div");
    e.className = "cz-empty";
    var icon = document.createElement("div");
    icon.className = "cz-empty-icon"; icon.textContent = "🗒️";
    var p = document.createElement("p");
    p.textContent = "Choose or drop a .csv or .xlsx file to see the Zulip table.";
    e.appendChild(icon); e.appendChild(p);
    out.appendChild(e);
  }

  // ── The tables to show, per input mode: [{name, rows}] ──
  function sheetsForOutput() {
    if (mode === "build") return [{ name: "Table", rows: gridData }];
    if (workbookSheets) {
      return workbookSheets.filter(function (s) { return sheetSelected[s.name]; });
    }
    if (!rawText.trim()) return [];
    return [{ name: csvSheetName, rows: parseCSV(rawText, currentDelim()) }];
  }

  function statLabel(rows) {
    var cols = colCount(rows);
    var dataRows = hasHeader() ? Math.max(0, rows.length - 1) : rows.length;
    var base = cols + " col" + (cols === 1 ? "" : "s") + " × " +
               dataRows + " row" + (dataRows === 1 ? "" : "s");
    if (mode === "upload" && !workbookSheets && rawText.trim()) {
      var d = currentDelim();
      base += "  ·  delim “" + (d === "\t" ? "tab" : d) + "”";
    }
    return base;
  }

  // ── Output sheet tabs (xlsx: one per selected sheet) ──
  function renderSheetBar(sheets) {
    var bar = $("cz-sheet-bar");
    bar.innerHTML = "";
    if (sheets.length <= 1) { bar.hidden = true; return; }
    bar.hidden = false;
    sheets.forEach(function (s, i) {
      var b = document.createElement("button");
      b.type = "button";
      b.className = "cz-sheet-tab" + (i === activeSheet ? " active" : "");
      b.textContent = s.name;
      b.addEventListener("click", function () { activeSheet = i; reprocess(); });
      bar.appendChild(b);
    });
  }

  // ── Main pipeline: gather sheets → build active → render ──
  function reprocess() {
    var out = $("cz-out-body");
    out.innerHTML = "";
    var sheets = sheetsForOutput();
    if (activeSheet >= sheets.length) activeSheet = 0;
    renderSheetBar(sheets);

    if (!sheets.length) {
      showEmpty(out);
      $("cz-stat").textContent = "—";
      $("cz-copy").disabled = true;
      lastMarkdown = "";
      return;
    }

    var active = sheets[activeSheet];
    var header = hasHeader();

    lastMarkdown = buildMarkdown(active.rows, header, $("cz-align").value);
    $("cz-copy").disabled = !lastMarkdown;
    $("cz-stat").textContent = statLabel(active.rows);

    if (activeTab === "preview") out.appendChild(buildPreview(active.rows, header));
    else out.appendChild(renderSource(lastMarkdown));
  }

  // ── Excel sheet picker (input chips) ──
  function renderSheetChips() {
    var box = $("cz-sheets");
    var chips = $("cz-chips");
    chips.innerHTML = "";
    if (!workbookSheets || workbookSheets.length <= 1) { box.hidden = true; return; }
    box.hidden = false;
    workbookSheets.forEach(function (s) {
      var b = document.createElement("button");
      b.type = "button";
      b.className = "cz-chip" + (sheetSelected[s.name] ? " on" : "");
      b.textContent = s.name;
      b.setAttribute("aria-pressed", sheetSelected[s.name] ? "true" : "false");
      b.addEventListener("click", function () { toggleSheet(s.name, b); });
      chips.appendChild(b);
    });
  }

  function toggleSheet(name, btn) {
    var selected = workbookSheets.filter(function (s) { return sheetSelected[s.name]; }).length;
    if (sheetSelected[name] && selected <= 1) return;   // keep at least one selected
    sheetSelected[name] = !sheetSelected[name];
    btn.classList.toggle("on", sheetSelected[name]);
    btn.setAttribute("aria-pressed", sheetSelected[name] ? "true" : "false");
    activeSheet = 0;
    reprocess();
  }

  function updateDelimVisibility() {
    // Delimiter only matters when parsing a raw CSV in upload mode.
    $("cz-opt-delim").hidden = (mode !== "upload") || !!workbookSheets;
  }

  // ── Build-mode grid rendering ──
  function normaliseGrid() {
    var cols = Math.max(1, colCount(gridData));
    if (!gridData.length) gridData.push([]);
    gridData.forEach(function (r) { while (r.length < cols) r.push(""); });
  }

  function renderGrid() {
    normaliseGrid();
    var wrap = $("cz-grid");
    wrap.innerHTML = "";
    var cols = colCount(gridData);
    var header = hasHeader();

    var table = document.createElement("table");
    table.className = "cz-grid-table";

    var thead = document.createElement("thead");
    var ctr = document.createElement("tr");
    var corner = document.createElement("th");
    corner.className = "cz-corner";
    ctr.appendChild(corner);
    for (var c = 0; c < cols; c++) {
      var th = document.createElement("th");
      th.className = "cz-colctl";
      th.appendChild(makeDelBtn("Delete column", cols <= 1, deleteCol, c));
      ctr.appendChild(th);
    }
    thead.appendChild(ctr);
    table.appendChild(thead);

    var tbody = document.createElement("tbody");
    gridData.forEach(function (row, r) {
      var tr = document.createElement("tr");
      var rc = document.createElement("td");
      rc.className = "cz-rowctl";
      rc.appendChild(makeDelBtn("Delete row", gridData.length <= 1, deleteRow, r));
      tr.appendChild(rc);

      for (var c2 = 0; c2 < cols; c2++) {
        var td = document.createElement("td");
        var inp = document.createElement("input");
        inp.type = "text";
        inp.value = row[c2] == null ? "" : row[c2];
        if (r === 0 && header) inp.className = "cz-head-input";
        inp.setAttribute("aria-label", "Row " + (r + 1) + " column " + (c2 + 1));
        bindCellInput(inp, r, c2);
        td.appendChild(inp);
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    });
    table.appendChild(tbody);
    wrap.appendChild(table);
  }

  function makeDelBtn(title, disabled, handler, index) {
    var btn = document.createElement("button");
    btn.type = "button";
    btn.className = "cz-cell-del";
    btn.title = title;
    btn.textContent = "×";
    btn.disabled = disabled;
    btn.addEventListener("click", function () { handler(index); });
    return btn;
  }

  function bindCellInput(inp, r, c) {
    inp.addEventListener("input", function () { gridData[r][c] = inp.value; reprocess(); });
  }

  function addRow() {
    var cols = colCount(gridData);
    var row = [];
    for (var c = 0; c < cols; c++) row.push("");
    gridData.push(row);
    renderGrid(); reprocess();
  }

  function addColumn() {
    var newIndex = colCount(gridData);
    gridData.forEach(function (row, r) {
      row.push(r === 0 && hasHeader() ? "Column " + (newIndex + 1) : "");
    });
    renderGrid(); reprocess();
  }

  function deleteRow(index) {
    if (gridData.length <= 1) return;
    gridData.splice(index, 1);
    renderGrid(); reprocess();
  }

  function deleteCol(index) {
    if (colCount(gridData) <= 1) return;
    gridData.forEach(function (row) { row.splice(index, 1); });
    renderGrid(); reprocess();
  }

  // ── Mode switch ──
  function setMode(m) {
    mode = m;
    $("cz-mode-upload-btn").classList.toggle("active", m === "upload");
    $("cz-mode-build-btn").classList.toggle("active", m === "build");
    $("cz-mode-upload-btn").setAttribute("aria-selected", m === "upload");
    $("cz-mode-build-btn").setAttribute("aria-selected", m === "build");
    $("cz-mode-upload").hidden = m !== "upload";
    $("cz-mode-build").hidden = m !== "build";
    updateDelimVisibility();
    if (m === "build") renderGrid();
    reprocess();
  }

  // ── Output preview/source toggle ──
  function setTab(tab) {
    activeTab = tab;
    $("cz-tab-preview").classList.toggle("active", tab === "preview");
    $("cz-tab-source").classList.toggle("active", tab === "source");
    reprocess();
  }

  // ── File loading (picker + drag-drop): branch on .xlsx vs CSV/text ──
  function loadFile(file) {
    if (!file) return;
    var name = file.name || "";
    var isXlsx = /\.xlsx$/i.test(name) ||
                 (file.type || "").indexOf("spreadsheetml") !== -1;

    if (isXlsx) {
      $("cz-file-name").textContent = "⏳ Reading " + name + " …";
      file.arrayBuffer()
        .then(function (buf) { return XlsxReader.readWorkbook(buf); })
        .then(function (sheets) {
          workbookSheets = sheets;
          rawText = "";
          sheetSelected = {};
          sheets.forEach(function (s) { sheetSelected[s.name] = true; });
          activeSheet = 0;
          $("cz-file-name").textContent = "✓ " + name +
            " (" + sheets.length + " sheet" + (sheets.length === 1 ? "" : "s") + ")";
          updateDelimVisibility();
          renderSheetChips();
          reprocess();
        })
        .catch(function (err) {
          workbookSheets = null;
          updateDelimVisibility();
          renderSheetChips();
          $("cz-file-name").textContent = "⚠ " +
            (err && err.message ? err.message : "Could not read that .xlsx file.");
          reprocess();
        });
      return;
    }

    var reader = new FileReader();
    reader.onload = function () {
      rawText = String(reader.result);
      workbookSheets = null;
      csvSheetName = name.replace(/\.[^.]+$/, "") || "CSV";
      activeSheet = 0;
      $("cz-file-name").textContent = "✓ " + name;
      updateDelimVisibility();
      renderSheetChips();
      reprocess();
    };
    reader.onerror = function () {
      $("cz-file-name").textContent = "Could not read that file. Try re-saving it as CSV.";
    };
    reader.readAsText(file);
  }

  // ── Copy the active sheet's Markdown (with execCommand fallback) ──
  function copyMarkdown() {
    var btn = $("cz-copy");
    var label = $("cz-copy-label");
    var done = function () {
      btn.classList.add("done");
      label.textContent = "Copied!";
      setTimeout(function () { btn.classList.remove("done"); label.textContent = "Copy Markdown"; }, 1600);
    };
    var fallback = function () {
      var ta = document.createElement("textarea");
      ta.value = lastMarkdown;
      ta.style.position = "fixed"; ta.style.opacity = "0";
      document.body.appendChild(ta); ta.select();
      try { document.execCommand("copy"); done(); } catch (err) { /* ignore */ }
      document.body.removeChild(ta);
    };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(lastMarkdown).then(done, fallback);
    } else {
      fallback();
    }
  }

  var SAMPLE_CSV =
    'Name,Role,Notes\n' +
    '"Ada Lovelace",Engineer,"First programmer\nWorks on the Analytical Engine"\n' +
    '"Alan Turing",Researcher,"Codebreaker | cryptography"\n' +
    '"Grace Hopper",Rear Admiral,"Coined ""debugging""; built the first compiler"';

  function sampleGrid() {
    return [
      ["Task", "Owner", "Status"],
      ["Design review", "Ada", "Done"],
      ["Ship v1.0", "Grace", "In progress"]
    ];
  }

  function loadSample() {
    if (mode === "build") {
      gridData = sampleGrid();
      renderGrid();
    } else {
      rawText = SAMPLE_CSV;
      workbookSheets = null;
      sheetSelected = {};
      csvSheetName = "sample";
      activeSheet = 0;
      $("cz-file-name").textContent = "✓ sample.csv";
      updateDelimVisibility();
      renderSheetChips();
    }
    reprocess();
  }

  function clearInput() {
    if (mode === "build") {
      gridData = starterGrid();
      renderGrid();
    } else {
      rawText = "";
      workbookSheets = null;
      sheetSelected = {};
      activeSheet = 0;
      $("cz-file").value = "";
      $("cz-file-name").textContent = "";
      updateDelimVisibility();
      renderSheetChips();
    }
    reprocess();
  }

  // ── Wire everything up once the DOM is ready ──
  function init() {
    var drop = $("cz-drop");
    var fileInput = $("cz-file");

    drop.addEventListener("click", function () { fileInput.click(); });
    drop.addEventListener("keydown", function (e) {
      if (e.key === "Enter" || e.key === " ") { e.preventDefault(); fileInput.click(); }
    });
    fileInput.addEventListener("change", function () { loadFile(this.files[0]); });

    ["dragenter", "dragover"].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add("over"); });
    });
    ["dragleave", "drop"].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove("over"); });
    });
    drop.addEventListener("drop", function (e) {
      if (e.dataTransfer.files && e.dataTransfer.files[0]) loadFile(e.dataTransfer.files[0]);
    });

    $("cz-mode-upload-btn").addEventListener("click", function () { setMode("upload"); });
    $("cz-mode-build-btn").addEventListener("click", function () { setMode("build"); });
    $("cz-add-row").addEventListener("click", addRow);
    $("cz-add-col").addEventListener("click", addColumn);

    $("cz-delim").addEventListener("change", reprocess);
    $("cz-align").addEventListener("change", reprocess);
    $("cz-header").addEventListener("change", function () {
      if (mode === "build") renderGrid();
      reprocess();
    });
    $("cz-tab-preview").addEventListener("click", function () { setTab("preview"); });
    $("cz-tab-source").addEventListener("click", function () { setTab("source"); });
    $("cz-copy").addEventListener("click", copyMarkdown);
    $("cz-sample").addEventListener("click", loadSample);
    $("cz-clear").addEventListener("click", clearInput);

    renderGrid();               // prepare the (hidden) build grid
    updateDelimVisibility();
    reprocess();
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
