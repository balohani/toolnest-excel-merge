/*!
 * ToolNest Excel Merge (web) v1.1.0 - MIT License
 * https://github.com/balohani/toolnest-excel-merge
 *
 * Merges Excel (.xlsx/.xlsm) and CSV/TSV files - and every sheet inside them -
 * into one sheet, matching columns by header name. Runs entirely in the
 * browser: files are never uploaded.
 *
 * Embed:
 *   <div id="toolnest-merge" data-lang="ko"></div>   (data-hide-title="1" hides the built-in title)
 *   <script src="https://cdn.jsdelivr.net/gh/balohani/toolnest-excel-merge@main/web/toolnest-merge.js"></script>
 * ExcelJS is loaded from the same folder (vendor/exceljs.min.js) on first use.
 */
(function () {
  "use strict";
  var VERSION = "1.1.0";

  // ------------------------------------------------------------------ i18n
  var T = {
    ko: {
      out_name: "합친결과", sheet_merged: "합친결과", sheet_excluded: "제외된행", sheet_report: "작업요약",
      col_file: "원본파일", col_sheet: "원본시트", col_row: "원본행",
      rep_header: ["파일", "시트", "머리글 행", "합친 행 수", "제외한 행 수", "메모"],
      note_no_header: "머리글을 찾지 못해 건너뜀", note_empty: "빈 시트", note_read_fail: "읽기 실패: ",
      note_encoding: "인코딩 ",
      ui_title: "엑셀·CSV 파일 합치기",
      ui_drop: "여기에 파일을 끌어다 놓거나",
      ui_pick_files: "파일 선택", ui_pick_folder: "폴더 선택",
      ui_selected: "개 파일 선택됨", ui_clear: "비우기",
      ui_opt_totals: "합계·소계 행은 빼고 따로 모으기",
      ui_opt_source: "맨 앞에 원본 파일명·시트명 붙이기",
      ui_opt_row: "원본 행 번호도 붙이기",
      ui_run: "합치기", ui_running: "합치는 중…",
      ui_download: "결과 파일 다운로드",
      ui_done: "완료: {files}개 파일에서 {rows}행을 합쳤어요. (제외한 행 {ex}개)",
      ui_none: "합칠 파일을 먼저 선택해 주세요. (.xlsx .xlsm .csv .tsv)",
      ui_xls: "옛날 .xls 파일은 엑셀에서 .xlsx로 다시 저장한 뒤 넣어 주세요: ",
      ui_skip: "지원하지 않는 형식이라 건너뜀: ",
      ui_privacy: "파일은 이 브라우저 안에서만 처리됩니다. 서버로 업로드하지 않아요.",
      ui_loading: "준비 중…", ui_error: "오류가 났어요: "
    },
    en: {
      out_name: "Merged", sheet_merged: "Merged", sheet_excluded: "Excluded rows", sheet_report: "Report",
      col_file: "Source file", col_sheet: "Source sheet", col_row: "Source row",
      rep_header: ["File", "Sheet", "Header row", "Rows merged", "Rows excluded", "Note"],
      note_no_header: "No header row found, skipped", note_empty: "Empty sheet", note_read_fail: "Could not read: ",
      note_encoding: "Encoding ",
      ui_title: "Merge Excel & CSV files",
      ui_drop: "Drop files here, or",
      ui_pick_files: "Choose files", ui_pick_folder: "Choose folder",
      ui_selected: " file(s) selected", ui_clear: "Clear",
      ui_opt_totals: "Move Total / Subtotal rows to a separate sheet",
      ui_opt_source: "Add source file and sheet name columns",
      ui_opt_row: "Also add the source row number",
      ui_run: "Merge", ui_running: "Merging…",
      ui_download: "Download result",
      ui_done: "Done: merged {rows} rows from {files} file(s). ({ex} rows excluded)",
      ui_none: "Please choose files first. (.xlsx .xlsm .csv .tsv)",
      ui_xls: "Old .xls files: please re-save as .xlsx in Excel first: ",
      ui_skip: "Unsupported format, skipped: ",
      ui_privacy: "Files are processed in this browser only. Nothing is uploaded.",
      ui_loading: "Loading…", ui_error: "Something went wrong: "
    },
    ja: {
      out_name: "結合結果", sheet_merged: "結合結果", sheet_excluded: "除外した行", sheet_report: "処理結果",
      col_file: "元ファイル", col_sheet: "元シート", col_row: "元の行",
      rep_header: ["ファイル", "シート", "見出し行", "結合した行数", "除外した行数", "メモ"],
      note_no_header: "見出し行が見つからないためスキップ", note_empty: "空のシート", note_read_fail: "読み込み失敗: ",
      note_encoding: "文字コード ",
      ui_title: "Excel・CSVファイルを結合",
      ui_drop: "ここにファイルをドラッグ&ドロップ、または",
      ui_pick_files: "ファイルを選択", ui_pick_folder: "フォルダーを選択",
      ui_selected: " 個のファイルを選択中", ui_clear: "クリア",
      ui_opt_totals: "合計・小計の行は別シートに分ける",
      ui_opt_source: "先頭に元のファイル名・シート名を付ける",
      ui_opt_row: "元の行番号も付ける",
      ui_run: "結合する", ui_running: "結合中…",
      ui_download: "結果ファイルをダウンロード",
      ui_done: "完了:{files} 個のファイルから {rows} 行を結合しました。(除外 {ex} 行)",
      ui_none: "先にファイルを選んでください。(.xlsx .xlsm .csv .tsv)",
      ui_xls: "古い .xls はExcelで .xlsx に保存し直してください: ",
      ui_skip: "非対応の形式のためスキップ: ",
      ui_privacy: "ファイルはこのブラウザ内だけで処理されます。サーバーには送信しません。",
      ui_loading: "準備中…", ui_error: "エラーが発生しました: "
    }
  };

  var TOTAL_WORDS = new Set(["합계", "총계", "소계", "총합계", "누계", "total", "totals", "subtotal", "sub-total",
    "grandtotal", "sum", "合計", "小計", "総計", "総合計", "計"]);

  // ------------------------------------------------------------------ helpers
  function norm(v) {
    if (v === null || v === undefined) return "";
    return String(v).normalize("NFKC").replace(/\s+/g, "").toLowerCase();
  }
  function isBlank(v) { return v === null || v === undefined || (typeof v === "string" && v.trim() === ""); }

  var NUM_RE = /^[+-]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$/;
  var DATE_RE = /^(\d{4})[-/.年]\s?(\d{1,2})[-/.月]\s?(\d{1,2})日?\.?$/;

  function coerceCsvValue(v) {
    if (v === null || v === undefined) return null;
    var s = v.trim();
    if (s === "") return null;
    var n = s.normalize("NFKC");
    var m = DATE_RE.exec(n);
    if (m) {
      var y = +m[1], mo = +m[2], d = +m[3];
      var dt = new Date(Date.UTC(y, mo - 1, d));
      if (dt.getUTCMonth() === mo - 1 && dt.getUTCDate() === d) return dt;
      return s;
    }
    if (!NUM_RE.test(n)) return s;
    var digits = n.replace(/^[+-]/, "").split(".")[0].replace(/,/g, "");
    if (digits.length > 1 && digits.charAt(0) === "0") return s; // leading-zero codes
    if (digits.length > 15) return s; // beyond Excel precision
    var num = parseFloat(n.replace(/,/g, ""));
    return isNaN(num) ? s : num;
  }

  function isTotalRow(row) {
    for (var i = 0; i < Math.min(4, row.length); i++) {
      if (typeof row[i] === "string" && TOTAL_WORDS.has(norm(row[i]))) return row[i];
    }
    return null;
  }

  function findHeaderRow(rows) {
    var widths = rows.slice(0, 200).map(function (r) { return r.filter(function (v) { return !isBlank(v); }).length; });
    var dataWidth = Math.max.apply(null, widths.concat([0]));
    if (dataWidth === 0) return null;
    var scan = rows.slice(0, 20);
    for (var i = 0; i < scan.length; i++) {
      var filled = scan[i].filter(function (v) { return !isBlank(v); });
      if (filled.length < Math.max(2, Math.floor(dataWidth * 0.6))) continue;
      var textCells = filled.filter(function (v) {
        return typeof v === "string" && !NUM_RE.test(v.trim().normalize("NFKC"));
      }).length;
      if (textCells >= Math.max(2, Math.floor(filled.length * 0.7))) return i;
    }
    return dataWidth === 1 ? 0 : null;
  }

  // ---------- encoding detection (Korean CP949 vs Japanese Shift_JIS vs UTF-8)
  var COMMON_HANGUL = null; // the 2,350 KS X 1001 syllables
  function commonHangul() {
    if (COMMON_HANGUL) return COMMON_HANGUL;
    COMMON_HANGUL = new Set();
    var dec = new TextDecoder("euc-kr");
    var buf = new Uint8Array(2);
    for (var lead = 0xB0; lead <= 0xC8; lead++) {
      for (var trail = 0xA1; trail <= 0xFE; trail++) {
        buf[0] = lead; buf[1] = trail;
        var ch = dec.decode(buf);
        if (ch.length === 1) COMMON_HANGUL.add(ch);
      }
    }
    return COMMON_HANGUL;
  }
  function plausibility(text) {
    var set = commonHangul(), score = 0;
    for (var i = 0; i < text.length; i++) {
      var ch = text.charAt(i), o = text.charCodeAt(i);
      if (o >= 0xAC00 && o <= 0xD7A3) score += set.has(ch) ? 1 : -2;
      else if (o >= 0x3040 && o <= 0x30FF) score += 1.5;
      else if (o >= 0xFF61 && o <= 0xFF9F) score -= 1;
      else if (o >= 0x4E00 && o <= 0x9FFF) score += 0.3;
      else if (o === 0xFFFD || (o >= 0x80 && o <= 0x9F)) score -= 3;
    }
    return score;
  }
  function decodeBytes(bytes) {
    if (bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF)
      return { text: new TextDecoder("utf-8").decode(bytes.subarray(3)), enc: "utf-8-sig" };
    if ((bytes[0] === 0xFF && bytes[1] === 0xFE) || (bytes[0] === 0xFE && bytes[1] === 0xFF))
      return { text: new TextDecoder(bytes[0] === 0xFF ? "utf-16le" : "utf-16be").decode(bytes.subarray(2)), enc: "utf-16" };
    try { return { text: new TextDecoder("utf-8", { fatal: true }).decode(bytes), enc: "utf-8" }; } catch (e) { /* not utf-8 */ }
    var best = null;
    [["euc-kr", "cp949"], ["shift_jis", "cp932"]].forEach(function (p) {
      var txt;
      try { txt = new TextDecoder(p[0], { fatal: true }).decode(bytes); } catch (e) { return; }
      var s = plausibility(txt);
      if (!best || s > best.s) best = { s: s, text: txt, enc: p[1] };
    });
    if (best) return { text: best.text, enc: best.enc };
    return { text: new TextDecoder("windows-1252").decode(bytes), enc: "latin-1" };
  }

  function sniffDelimiter(text, fileName) {
    var first = text.split(/\r?\n/).slice(0, 5).join("\n");
    var best = ",", bestCount = 0;
    [",", "\t", ";", "|"].forEach(function (d) {
      var c = first.split(d).length - 1;
      if (c > bestCount) { best = d; bestCount = c; }
    });
    if (bestCount === 0 && /\.tsv$/i.test(fileName)) return "\t";
    return best;
  }

  function parseCsv(text, delim) {
    var rows = [], row = [], field = "", inQ = false, i = 0, c;
    while (i < text.length) {
      c = text.charAt(i);
      if (inQ) {
        if (c === '"') {
          if (text.charAt(i + 1) === '"') { field += '"'; i += 2; continue; }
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
    if (field !== "" || row.length) { row.push(field); rows.push(row); }
    return rows;
  }

  // ---------- readers
  function cellValue(v) {
    if (v === null || v === undefined) return null;
    if (v instanceof Date) return v;
    if (typeof v === "object") {
      if (v.richText) return v.richText.map(function (t) { return t.text; }).join("");
      if ("result" in v) return v.result === undefined ? null : cellValue(v.result);
      if (v.text !== undefined) return v.text;
      if (v.error) return v.error;
      return null;
    }
    return v;
  }

  function readXlsx(ExcelJS, file, buf) {
    var wb = new ExcelJS.Workbook();
    return wb.xlsx.load(buf).then(function () {
      return wb.worksheets.map(function (ws) {
        var rows = [];
        ws.eachRow({ includeEmpty: true }, function (r, n) {
          var vals = r.values || [];
          var arr = [];
          for (var j = 1; j < vals.length; j++) arr.push(cellValue(vals[j]));
          while (rows.length < n - 1) rows.push([]);
          rows.push(arr);
        });
        return { file: file.name, sheet: ws.name, rows: rows, note: "" };
      });
    });
  }

  function readCsv(file, buf, t) {
    var d = decodeBytes(new Uint8Array(buf));
    var delim = sniffDelimiter(d.text, file.name);
    var rows = parseCsv(d.text, delim).map(function (r) { return r.map(coerceCsvValue); });
    return [{ file: file.name, sheet: file.name.replace(/\.[^.]+$/, ""), rows: rows, note: t.note_encoding + d.enc }];
  }

  // ---------- merge
  function mergeSheets(sheets, opt) {
    var columns = [], colIndex = new Map(), merged = [], excluded = [], report = [];
    sheets.forEach(function (sd) {
      if (sd.error) { report.push([sd.file, null, null, 0, 0, sd.error]); return; }
      var rows = sd.rows;
      if (!rows.some(function (r) { return r.some(function (v) { return !isBlank(v); }); })) {
        report.push([sd.file, sd.sheet, null, 0, 0, opt.t.note_empty]); return;
      }
      var h = findHeaderRow(rows);
      if (h === null) { report.push([sd.file, sd.sheet, null, 0, 0, opt.t.note_no_header]); return; }
      var header = rows[h], mapping = new Map(), seen = new Map();
      header.forEach(function (hv, ci) {
        if (isBlank(hv)) return;
        var base = norm(hv), cnt = (seen.get(base) || 0) + 1, key = base, display = String(hv).trim();
        seen.set(base, cnt);
        if (cnt > 1) { key = base + "#" + cnt; display = display + " (" + cnt + ")"; }
        if (!colIndex.has(key)) { colIndex.set(key, columns.length); columns.push(display); }
        mapping.set(ci, colIndex.get(key));
      });
      var nM = 0, nE = 0;
      for (var ri = h + 1; ri < rows.length; ri++) {
        var r = rows[ri] || [];
        if (r.every(isBlank)) continue;
        var rec = new Map();
        r.forEach(function (v, ci) { if (mapping.has(ci) && !isBlank(v)) rec.set(mapping.get(ci), v); });
        var label = opt.excludeTotals ? isTotalRow(r) : null;
        if (label) {
          var hasLabel = false;
          rec.forEach(function (v) { if (v === label) hasLabel = true; });
          if (!hasLabel && mapping.size) {
            var first = Math.min.apply(null, Array.from(mapping.values()));
            if (!rec.has(first)) rec.set(first, label);
          }
          excluded.push([sd.file, sd.sheet, ri + 1, rec]); nE++; continue;
        }
        if (rec.size) { merged.push([sd.file, sd.sheet, ri + 1, rec]); nM++; }
      }
      report.push([sd.file, sd.sheet, h + 1, nM, nE, sd.note || null]);
    });
    return { columns: columns, merged: merged, excluded: excluded, report: report };
  }

  function styleHeader(ws, n) {
    var row = ws.getRow(1);
    for (var c = 1; c <= n; c++) {
      var cell = row.getCell(c);
      cell.font = { bold: true };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEDEDED" } };
      var len = String(cell.value || "").length;
      ws.getColumn(c).width = Math.max(10, Math.min(40, len * 2 + 4));
    }
    ws.views = [{ state: "frozen", ySplit: 1 }];
  }

  function dateFormat(ws) {
    ws.eachRow(function (row, n) {
      if (n === 1) return;
      row.eachCell(function (cell) {
        var v = cell.value;
        if (v instanceof Date && v.getUTCHours() === 0 && v.getUTCMinutes() === 0 && v.getUTCSeconds() === 0)
          cell.numFmt = "yyyy-mm-dd";
      });
    });
  }

  function buildWorkbook(ExcelJS, res, opt) {
    var t = opt.t, wb = new ExcelJS.Workbook();
    var ws = wb.addWorksheet(t.sheet_merged);
    var src = [];
    if (opt.addSource) { src = [t.col_file, t.col_sheet]; if (opt.addRow) src.push(t.col_row); }
    ws.addRow(src.concat(res.columns));
    res.merged.forEach(function (m) {
      var pre = opt.addSource ? [m[0], m[1]].concat(opt.addRow ? [m[2]] : []) : [];
      var vals = res.columns.map(function (_, i) { return m[3].has(i) ? m[3].get(i) : null; });
      ws.addRow(pre.concat(vals));
    });
    styleHeader(ws, src.length + res.columns.length);
    dateFormat(ws);
    if (res.excluded.length) {
      var we = wb.addWorksheet(t.sheet_excluded);
      we.addRow([t.col_file, t.col_sheet, t.col_row].concat(res.columns));
      res.excluded.forEach(function (m) {
        we.addRow([m[0], m[1], m[2]].concat(res.columns.map(function (_, i) { return m[3].has(i) ? m[3].get(i) : null; })));
      });
      styleHeader(we, 3 + res.columns.length);
      dateFormat(we);
    }
    var wr = wb.addWorksheet(t.sheet_report);
    wr.addRow(t.rep_header);
    res.report.forEach(function (r) { wr.addRow(r); });
    styleHeader(wr, t.rep_header.length);
    wr.addRow([]);
    wr.addRow(["ToolNest Excel Merge (web) v" + VERSION]);
    return wb;
  }

  function stamp() {
    var d = new Date(), p = function (n) { return (n < 10 ? "0" : "") + n; };
    return d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + "_" + p(d.getHours()) + p(d.getMinutes()) + p(d.getSeconds());
  }

  function readAll(ExcelJS, files, t, log) {
    var sheets = [], skipped = 0;
    var jobs = files.map(function (f) {
      var low = f.name.toLowerCase();
      if (low.indexOf("~$") === 0) { skipped++; return Promise.resolve(); }
      if (/\.xls$/.test(low)) { log(t.ui_xls + f.name); skipped++; return Promise.resolve(); }
      if (!/\.(xlsx|xlsm|csv|tsv)$/.test(low)) { log(t.ui_skip + f.name); skipped++; return Promise.resolve(); }
      return f.arrayBuffer().then(function (buf) {
        if (/\.(xlsx|xlsm)$/.test(low)) return readXlsx(ExcelJS, f, buf);
        return readCsv(f, buf, t);
      }).then(function (list) { return { name: f.name, list: list }; }, function (e) {
        return { name: f.name, list: [{ file: f.name, error: t.note_read_fail + (e && e.message ? e.message : e) }] };
      });
    });
    return Promise.all(jobs).then(function (results) {
      results.filter(Boolean)
        .sort(function (a, b) { return a.name.localeCompare(b.name); })
        .forEach(function (r) { sheets = sheets.concat(r.list); });
      return sheets;
    });
  }

  /** Public API (also used by tests). Returns a Promise of {blob, fileName, merged, excluded, files}. */
  function mergeFiles(files, options) {
    var lang = (options && options.lang) || "ko";
    var t = T[lang] || T.en;
    var opt = {
      t: t,
      excludeTotals: !options || options.excludeTotals !== false,
      addSource: !options || options.addSource !== false,
      addRow: !!(options && options.addRow)
    };
    var log = (options && options.log) || function () {};
    return loadExcelJS().then(function (ExcelJS) {
      return readAll(ExcelJS, Array.from(files), t, log).then(function (sheets) {
        var res = mergeSheets(sheets, opt);
        var wb = buildWorkbook(ExcelJS, res, opt);
        return wb.xlsx.writeBuffer().then(function (buf) {
          var fileCount = new Set(sheets.map(function (s) { return s.file; })).size;
          return {
            blob: new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }),
            fileName: t.out_name + "_" + stamp() + ".xlsx",
            merged: res.merged.length, excluded: res.excluded.length, files: fileCount
          };
        });
      });
    });
  }

  // ------------------------------------------------------------------ loader
  var scriptBase = (function () {
    var s = document.currentScript;
    return s && s.src ? s.src.replace(/[^/]*$/, "") : "";
  })();
  var excelPromise = null;
  function loadExcelJS() {
    if (window.ExcelJS) return Promise.resolve(window.ExcelJS);
    if (excelPromise) return excelPromise;
    excelPromise = new Promise(function (resolve, reject) {
      var s = document.createElement("script");
      s.src = scriptBase + "vendor/exceljs.min.js";
      s.onload = function () { resolve(window.ExcelJS); };
      s.onerror = function () { excelPromise = null; reject(new Error("ExcelJS load failed")); };
      document.head.appendChild(s);
    });
    return excelPromise;
  }

  // ------------------------------------------------------------------ UI
  var CSS =
    ".tnm{max-width:720px;margin:0 auto;border:1px solid #e5e7eb;border-radius:14px;padding:18px;background:#fff;font-size:15px;line-height:1.6;color:#1f2937;box-sizing:border-box}" +
    ".tnm *{box-sizing:border-box}" +
    ".tnm-t{font-weight:700;font-size:18px;margin:0 0 12px}" +
    ".tnm-drop{border:2px dashed #cbd5e1;border-radius:12px;padding:22px 12px;text-align:center;background:#f8fafc;transition:background .15s}" +
    ".tnm-drop.on{background:#eef2ff;border-color:#2563eb}" +
    ".tnm-drop p{margin:0 0 10px;color:#6b7280}" +
    ".tnm-btn2{display:inline-block;margin:4px;padding:9px 14px;border:1px solid #cbd5e1;border-radius:8px;background:#fff;color:#1f2937;font-size:14px;cursor:pointer}" +
    ".tnm-list{margin:10px 0 0;font-size:13px;color:#374151;max-height:120px;overflow:auto;text-align:left}" +
    ".tnm-opts{margin:14px 0 4px}" +
    ".tnm-opts label{display:block;margin:6px 0;cursor:pointer}" +
    ".tnm-opts input{margin-right:8px;vertical-align:middle}" +
    ".tnm-run{display:block;width:100%;max-width:340px;margin:14px auto 0;padding:14px;border:0;border-radius:10px;background:#2563eb;color:#fff;font-size:17px;font-weight:700;cursor:pointer}" +
    ".tnm-run:disabled{background:#93c5fd;cursor:default}" +
    ".tnm-dl{display:none;width:100%;max-width:340px;margin:12px auto 0;padding:13px;border-radius:10px;background:#16a34a;color:#fff !important;text-align:center;font-weight:700;text-decoration:none !important}" +
    ".tnm-log{margin:12px 0 0;font-size:13px;color:#374151;white-space:pre-wrap}" +
    ".tnm-priv{margin:12px 0 0;font-size:12px;color:#6b7280;text-align:center}";

  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text !== undefined) e.textContent = text;
    return e;
  }

  function mount(root) {
    if (root.__tnm) return;
    root.__tnm = true;
    var lang = root.getAttribute("data-lang") || (navigator.language || "en").slice(0, 2);
    if (!T[lang]) lang = "en";
    var t = T[lang], files = [], lastUrl = null;

    if (!document.getElementById("tnm-style")) {
      var st = document.createElement("style");
      st.id = "tnm-style"; st.textContent = CSS;
      document.head.appendChild(st);
    }
    var box = el("div", "tnm");
    if (root.getAttribute("data-hide-title") !== "1") box.appendChild(el("p", "tnm-t", t.ui_title));

    var drop = el("div", "tnm-drop");
    drop.appendChild(el("p", null, t.ui_drop));
    var inFiles = el("input"); inFiles.type = "file"; inFiles.multiple = true; inFiles.accept = ".xlsx,.xlsm,.csv,.tsv,.xls"; inFiles.style.display = "none";
    var inDir = el("input"); inDir.type = "file"; inDir.multiple = true; inDir.setAttribute("webkitdirectory", ""); inDir.style.display = "none";
    var bFiles = el("button", "tnm-btn2", t.ui_pick_files); bFiles.type = "button";
    var bDir = el("button", "tnm-btn2", t.ui_pick_folder); bDir.type = "button";
    var bClear = el("button", "tnm-btn2", t.ui_clear); bClear.type = "button"; bClear.style.display = "none";
    var list = el("div", "tnm-list");
    [bFiles, bDir, bClear, inFiles, inDir, list].forEach(function (x) { drop.appendChild(x); });
    box.appendChild(drop);

    var opts = el("div", "tnm-opts");
    function check(label, on) {
      var l = el("label"), c = el("input"); c.type = "checkbox"; c.checked = on;
      l.appendChild(c); l.appendChild(document.createTextNode(label)); opts.appendChild(l); return c;
    }
    var cTot = check(t.ui_opt_totals, true), cSrc = check(t.ui_opt_source, true), cRow = check(t.ui_opt_row, false);
    box.appendChild(opts);

    var run = el("button", "tnm-run", t.ui_run); run.type = "button";
    var dl = el("a", "tnm-dl", t.ui_download);
    var log = el("div", "tnm-log");
    box.appendChild(run); box.appendChild(dl); box.appendChild(log);
    box.appendChild(el("p", "tnm-priv", t.ui_privacy));
    root.appendChild(box);

    function setFiles(arr) {
      files = arr.filter(function (f) { return /\.(xlsx|xlsm|csv|tsv|xls)$/i.test(f.name) && f.name.indexOf("~$") !== 0; });
      list.textContent = files.length ? files.length + t.ui_selected + "\n" + files.map(function (f) { return "· " + f.name; }).join("\n") : "";
      list.style.whiteSpace = "pre-wrap";
      bClear.style.display = files.length ? "inline-block" : "none";
      dl.style.display = "none"; log.textContent = "";
    }
    bFiles.onclick = function () { inFiles.click(); };
    bDir.onclick = function () { inDir.click(); };
    bClear.onclick = function () { inFiles.value = ""; inDir.value = ""; setFiles([]); };
    inFiles.onchange = function () { setFiles(Array.from(inFiles.files)); };
    inDir.onchange = function () { setFiles(Array.from(inDir.files)); };
    ["dragenter", "dragover"].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add("on"); });
    });
    ["dragleave", "drop"].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove("on"); });
    });
    drop.addEventListener("drop", function (e) { setFiles(Array.from(e.dataTransfer.files || [])); });

    run.onclick = function () {
      if (!files.length) { log.textContent = t.ui_none; return; }
      run.disabled = true; run.textContent = t.ui_running; log.textContent = ""; dl.style.display = "none";
      var lines = [];
      mergeFiles(files, {
        lang: lang, excludeTotals: cTot.checked, addSource: cSrc.checked, addRow: cRow.checked,
        log: function (m) { lines.push(m); log.textContent = lines.join("\n"); }
      }).then(function (r) {
        if (lastUrl) URL.revokeObjectURL(lastUrl);
        lastUrl = URL.createObjectURL(r.blob);
        dl.href = lastUrl; dl.download = r.fileName; dl.style.display = "block";
        lines.push(t.ui_done.replace("{files}", r.files).replace("{rows}", r.merged).replace("{ex}", r.excluded));
        log.textContent = lines.join("\n");
      }).catch(function (e) {
        lines.push(t.ui_error + (e && e.message ? e.message : e));
        log.textContent = lines.join("\n");
      }).then(function () { run.disabled = false; run.textContent = t.ui_run; });
    };
  }

  window.ToolNestMerge = { version: VERSION, mergeFiles: mergeFiles, mount: mount, _decodeBytes: decodeBytes, _coerce: coerceCsvValue };
  function init() {
    var nodes = document.querySelectorAll("#toolnest-merge, .toolnest-merge");
    for (var i = 0; i < nodes.length; i++) mount(nodes[i]);
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init); else init();
})();
