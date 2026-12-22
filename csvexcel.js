// CSV を、値を変えずに Excel ファイル(.xlsx)にする。ブラウザと Node の両方で動く。
(function (root) {
  "use strict";

  var MAX_ROWS = 1048576, MAX_COLS = 16384, MAX_CHARS = 32767;

  // BOM があれば従う。なければ UTF-8、読めなければ Shift_JIS
  function decode(bytes) {
    if (bytes[0] === 0xFF && bytes[1] === 0xFE) return { text: new TextDecoder("utf-16le").decode(bytes), encoding: "UTF-16" };
    try {
      return { text: new TextDecoder("utf-8", { fatal: true }).decode(bytes), encoding: "UTF-8" };
    } catch (e) {
      return { text: new TextDecoder("shift_jis").decode(bytes), encoding: "Shift_JIS" };
    }
  }

  // RFC 4180 の CSV(引用符の中の改行・カンマ・"" に対応)。区切りはカンマかタブ
  function parse(text) {
    var first = text.split(/\r?\n/, 1)[0];
    var delim = first.indexOf("\t") >= 0 && first.indexOf(",") < 0 ? "\t" : ",";
    var rows = [], row = [], f = "", q = false, i = 0, c;
    while (i < text.length) {
      c = text[i];
      if (q) {
        if (c === '"') {
          if (text[i + 1] === '"') { f += '"'; i += 2; continue; }
          q = false; i++; continue;
        }
        f += c; i++; continue;
      }
      if (c === '"' && f === "") { q = true; i++; continue; }
      if (c === delim) { row.push(f); f = ""; i++; continue; }
      if (c === "\r" || c === "\n") {
        row.push(f); f = "";
        rows.push(row); row = [];
        if (c === "\r" && text[i + 1] === "\n") i++;
        i++; continue;
      }
      f += c; i++;
    }
    if (f !== "" || row.length) { row.push(f); rows.push(row); }
    return rows.filter(function (r) { return !(r.length === 1 && r[0] === ""); });
  }

  // 数値として入れても値が変わらないか(Excel が正しく持てるのは 15 桁まで)
  function isSafeNumber(v) {
    return /^-?(0|[1-9]\d*)(\.\d+)?$/.test(v) && v.replace(/\D/g, "").length <= 15;
  }

  // そのまま Excel で開くと変わってしまう理由。変わらなければ ""
  function risk(v) {
    if (/^-?0\d+(\.\d+)?$/.test(v)) return "先頭の 0 が消える";
    if (/^-?\d+$/.test(v) && v.replace(/\D/g, "").length > 15) return "16 桁目から先が 0 になる";
    if (/^\d{1,2}[-\/]\d{1,2}$/.test(v)) return "日付に変わる";
    if (/^\d+(\.\d+)?[eE][+-]?\d+$/.test(v)) return "指数の数値に変わる";
    return "";
  }

  // 列ごとに、数値か文字かを決める。1 つでも数値にできない値があれば列ごと文字にする
  function columns(rows, header) {
    var width = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
    var body = header ? rows.slice(1) : rows, out = [];
    for (var c = 0; c < width; c++) {
      var filled = 0, num = true, why = "", example = "", count = 0;
      for (var r = 0; r < body.length; r++) {
        var v = body[r][c];
        if (v === undefined || v === "") continue;
        filled++;
        if (!isSafeNumber(v)) num = false;
        var k = risk(v);
        if (k) { count++; if (!why) { why = k; example = v; } }
      }
      var name = header && rows[0][c] ? rows[0][c] : "列" + (c + 1);
      out.push({ name: name, type: filled && num ? "number" : "text", risk: why, example: example, count: count });
    }
    return out;
  }

  function xml(s) {
    return String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, "")
      .replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; })
      .replace(/\r\n?/g, "\n");
  }

  function colName(i) {
    var s = "";
    for (i++; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s;
    return s;
  }

  function displayWidth(v) {
    var w = 0;
    for (var i = 0; i < v.length && w < 50; i++) w += v.charCodeAt(i) > 255 ? 2 : 1;
    return w;
  }

  function sheetXml(rows, cols, header) {
    var widths = cols.map(function () { return 8; });
    var data = rows.map(function (row, r) {
      var cells = row.map(function (v, c) {
        if (v === "") return "";
        if (v.length > MAX_CHARS) throw new Error((r + 1) + "行目に、Excel の 1 セルの上限(32,767 字)を超える値があります");
        if (r < 1000) widths[c] = Math.max(widths[c], displayWidth(v) + 2);
        var ref = colName(c) + (r + 1), head = header && r === 0;
        if (!head && cols[c].type === "number" && isSafeNumber(v)) return '<c r="' + ref + '"><v>' + v + "</v></c>";
        return '<c r="' + ref + '" s="' + (head ? 2 : 1) + '" t="inlineStr"><is><t xml:space="preserve">' + xml(v) + "</t></is></c>";
      }).join("");
      return '<row r="' + (r + 1) + '">' + cells + "</row>";
    }).join("");
    var pane = header ? '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' : "";
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView workbookViewId="0">' + pane + "</sheetView></sheetViews>" +
      // 文字の列は、あとから手で入力した値も文字のままになるよう列にも書式を付ける
      "<cols>" + cols.map(function (c, i) {
        return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + widths[i] + '" customWidth="1"' + (c.type === "text" ? ' style="1"' : "") + "/>";
      }).join("") + "</cols><sheetData>" + data + "</sheetData>" +
      // 「数値が文字列として保存されています」の緑の印を出さない
      '<ignoredErrors><ignoredError sqref="A1:' + colName(cols.length - 1) + rows.length + '" numberStoredAsText="1"/></ignoredErrors></worksheet>';
  }

  var CRC = (function () {
    var t = [];
    for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
    return t;
  })();
  function crc32(b) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 255] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  // 圧縮なしの ZIP
  function zip(files) {
    var enc = new TextEncoder(), parts = [], central = [], offset = 0, centralSize = 0;
    files.forEach(function (f) {
      var name = enc.encode(f[0]), data = enc.encode(f[1]), crc = crc32(data);
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(12, 0x21, true);
      h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, name.length, true);
      var d = new DataView(new ArrayBuffer(46));
      d.setUint32(0, 0x02014b50, true); d.setUint16(4, 20, true); d.setUint16(6, 20, true); d.setUint16(14, 0x21, true);
      d.setUint32(16, crc, true); d.setUint32(20, data.length, true); d.setUint32(24, data.length, true); d.setUint16(28, name.length, true);
      d.setUint32(42, offset, true);
      parts.push(new Uint8Array(h.buffer), name, data);
      central.push(new Uint8Array(d.buffer), name);
      offset += 30 + name.length + data.length; centralSize += 46 + name.length;
    });
    var e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
    e.setUint32(12, centralSize, true); e.setUint32(16, offset, true);
    var all = parts.concat(central, [new Uint8Array(e.buffer)]);
    var out = new Uint8Array(offset + centralSize + 22), p = 0;
    all.forEach(function (b) { out.set(b, p); p += b.length; });
    return out;
  }

  // rows と columns() の結果から .xlsx の中身(Uint8Array)を作る
  function toXlsx(rows, cols, header) {
    if (!rows.length) throw new Error("中身が空です");
    if (rows.length > MAX_ROWS) throw new Error("Excel の行数の上限(1,048,576 行)を超えています");
    if (cols.length > MAX_COLS) throw new Error("Excel の列数の上限(16,384 列)を超えています");
    var H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    var M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    var R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    var T = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    var P = "http://schemas.openxmlformats.org/package/2006/";
    return zip([
      ["[Content_Types].xml", H + '<Types xmlns="' + P + 'content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="' + T + 'sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="' + T + 'worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="' + T + 'styles+xml"/></Types>'],
      ["_rels/.rels", H + '<Relationships xmlns="' + P + 'relationships"><Relationship Id="rId1" Type="' + R + '/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ["xl/workbook.xml", H + '<workbook xmlns="' + M + '" xmlns:r="' + R + '"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'],
      ["xl/_rels/workbook.xml.rels", H + '<Relationships xmlns="' + P + 'relationships"><Relationship Id="rId1" Type="' + R + '/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="' + R + '/styles" Target="styles.xml"/></Relationships>'],
      ["xl/styles.xml", H + '<styleSheet xmlns="' + M + '"><fonts count="2"><font><sz val="11"/><name val="Yu Gothic"/></font><font><b/><sz val="11"/><name val="Yu Gothic"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="49" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'],
      ["xl/worksheets/sheet1.xml", sheetXml(rows, cols, header)]
    ]);
  }

  var api = { decode: decode, parse: parse, isSafeNumber: isSafeNumber, risk: risk, columns: columns, colName: colName, toXlsx: toXlsx };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.CsvExcel = api;
})(this);
