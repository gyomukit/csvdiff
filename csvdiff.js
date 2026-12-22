// 2つの CSV を、列名と目印の列(キー)で突き合わせて違いを出す。ブラウザと Node の両方で動く。
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.CsvDiff = factory();
})(this, function () {
  "use strict";

  // 見出しの空欄は「列3」、同じ名前は「金額(2)」にする
  function names(row) {
    var used = Object.create(null);
    return row.map(function (h, i) {
      var base = String(h).trim() || "列" + (i + 1), k = base, n = 1;
      while (used[k]) k = base + "(" + (++n) + ")";
      used[k] = true;
      return k;
    });
  }

  function table(rows) {
    var width = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
    var head = rows[0].slice();
    while (head.length < width) head.push("");
    return { header: names(head), body: rows.slice(1) };
  }

  function common(a, b) { return a.header.filter(function (h) { return b.header.indexOf(h) >= 0; }); }

  // 目印に向く列: 両方のファイルで空欄も重複もない、いちばん左の列。なければ ""
  function guessKey(a, b) {
    var ok = function (t, h) {
      var c = t.header.indexOf(h), seen = new Set();
      return t.body.every(function (r) {
        var v = (r[c] || "").trim();
        if (!v || seen.has(v)) return false;
        seen.add(v); return true;
      });
    };
    return common(a, b).filter(function (h) { return ok(a, h) && ok(b, h); })[0] || "";
  }

  /**
   * a, b: table() の結果 / keys: 目印の列名(空なら行全体で比べる) / opts.trim: 前後の空白の違いを無視
   * 返り値: { header, rows: [{ type: "add"|"del"|"mod"|"same", cells: [{ a, b, changed }] }], count, notes }
   */
  function diff(a, b, keys, opts) {
    var trim = !!(opts && opts.trim), notes = [], shared = common(a, b);
    var onlyA = a.header.filter(function (h) { return shared.indexOf(h) < 0; });
    var onlyB = b.header.filter(function (h) { return shared.indexOf(h) < 0; });
    if (!shared.length) throw new Error("同じ名前の列が1つもないため比べられません。1行目が見出しになっているか確かめてください。");
    if (onlyA.length) notes.push("前のファイルにだけある列は比べていません: " + onlyA.join("、"));
    if (onlyB.length) notes.push("後のファイルにだけある列は比べていません: " + onlyB.join("、"));

    var norm = function (v) { v = v === undefined ? "" : v; return trim ? v.trim() : v; };
    var ia = shared.map(function (h) { return a.header.indexOf(h); }), ib = shared.map(function (h) { return b.header.indexOf(h); });
    var use = keys.length ? keys : shared;
    var dup = 0;
    // 同じ目印が何度も出るときは、出てきた順に組にする
    var index = function (t) {
      var cols = use.map(function (h) { return t.header.indexOf(h); }), seen = new Map();
      return t.body.map(function (r) {
        var k = JSON.stringify(cols.map(function (c) { return norm(r[c]); })), n = (seen.get(k) || 0) + 1;
        seen.set(k, n);
        if (n > 1) dup++;
        return k + "#" + n;
      });
    };
    var ka = index(a), kb = index(b), posB = new Map(), posA = new Set(ka);
    kb.forEach(function (k, i) { posB.set(k, i); });
    if (dup && keys.length) notes.push("目印の列に同じ値が " + dup + " 行ありました。出てきた順に組にしたので、結果がずれることがあります。目印の列を足してみてください。");

    var count = { add: 0, del: 0, mod: 0, same: 0 }, rows = [];
    var push = function (ra, rb) {
      var any = false, cells = shared.map(function (h, i) {
        var va = ra ? (ra[ia[i]] || "") : "", vb = rb ? (rb[ib[i]] || "") : "", ch = !!(ra && rb) && norm(va) !== norm(vb);
        if (ch) any = true;
        return { a: va, b: vb, changed: ch };
      });
      var type = !ra ? "add" : !rb ? "del" : any ? "mod" : "same";
      count[type]++;
      rows.push({ type: type, cells: cells });
    };
    // 後のファイルの並びを基本に、なくなった行は前のファイルでの位置に近いところへ入れる
    var ai = 0, flush = function (end) { for (; ai < end; ai++) if (!posB.has(ka[ai])) push(a.body[ai], null); };
    var whereA = new Map(); ka.forEach(function (k, i) { whereA.set(k, i); });
    kb.forEach(function (k, i) {
      if (posA.has(k)) { var at = whereA.get(k); if (at >= ai) flush(at); push(a.body[at], b.body[i]); }
      else push(null, b.body[i]);
    });
    flush(ka.length);
    return { header: shared, rows: rows, count: count, notes: notes };
  }

  var LABEL = { add: "増えた", del: "なくなった", mod: "変わった", same: "同じ" };

  // 保存用の表。変わったところは「前 → 後」
  function toRows(result, types) {
    return [["違い", "変わった列"].concat(result.header)].concat(result.rows.filter(function (r) { return types.indexOf(r.type) >= 0; }).map(function (r) {
      var changed = result.header.filter(function (h, i) { return r.cells[i].changed; }).join("、");
      return [LABEL[r.type], changed].concat(r.cells.map(function (c) {
        return c.changed ? (c.a || "(空)") + " → " + (c.b || "(空)") : r.type === "del" ? c.a : c.b;
      }));
    }));
  }

  return { table: table, common: common, guessKey: guessKey, diff: diff, toRows: toRows, LABEL: LABEL };
});
