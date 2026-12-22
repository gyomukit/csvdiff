// node test.js
const assert = require("assert");
const D = require("./csvdiff.js"), C = require("./csvexcel.js");
let n = 0;
const t = (name, fn) => { fn(); n++; };
const T = s => D.table(C.parse(s));
const kinds = r => r.rows.map(x => x.type).join(",");

const a = T("番号,名前,金額\n001,佐藤,100\n002,鈴木,200\n003,田中,300\n");
const b = T("番号,金額,名前\n001,100,佐藤\n003,350,田中\n004,400,高橋\n");
t("目印の列を選ぶ", () => {
  assert.strictEqual(D.guessKey(a, b), "番号");
  assert.strictEqual(D.guessKey(T("部署,名前\n営業,佐藤\n営業,鈴木\n"), T("部署,名前\n営業,佐藤\n")), "名前");
  assert.strictEqual(D.guessKey(T("x\n1\n1\n"), T("x\n1\n")), "");
});
t("増減と変更(列の順番が違っても)", () => {
  const r = D.diff(a, b, ["番号"]);
  assert.deepStrictEqual(r.count, { add: 1, del: 1, mod: 1, same: 1 });
  assert.strictEqual(kinds(r), "same,del,mod,add");
  assert.deepStrictEqual(r.rows[2].cells.map(c => c.changed), [false, false, true]);
  assert.deepStrictEqual(D.toRows(r, ["mod", "del"]), [["違い", "変わった列", "番号", "名前", "金額"], ["なくなった", "", "002", "鈴木", "200"], ["変わった", "金額", "003", "田中", "300 → 350"]]);
});
t("並べ替えただけなら違いなし", () => {
  const r = D.diff(T("k,v\n1,a\n2,b\n3,c\n"), T("k,v\n3,c\n1,a\n2,b\n"), ["k"]);
  assert.deepStrictEqual(r.count, { add: 0, del: 0, mod: 0, same: 3 });
});
t("行全体で比べる(同じ行の個数も見る)", () => {
  const r = D.diff(T("x,y\n1,1\n1,1\n2,2\n"), T("x,y\n1,1\n3,3\n"), []);
  assert.deepStrictEqual(r.count, { add: 1, del: 2, mod: 0, same: 1 });
  assert.strictEqual(r.notes.length, 0);
});
t("空白の違い", () => {
  const x = T("k,v\n1,a\n"), y = T("k,v\n1 ,a \n");
  assert.strictEqual(D.diff(x, y, ["k"], { trim: true }).count.same, 1);
  assert.strictEqual(D.diff(x, y, ["k"], { trim: false }).count.add, 1);
});
t("複数の目印・重複の知らせ・片方だけの列", () => {
  const x = T("店,日,額\nA,1,10\nA,2,20\n"), y = T("店,日,額,備考\nA,1,10\nA,2,25,x\n");
  assert.strictEqual(D.diff(x, y, ["店", "日"]).count.mod, 1);
  const r = D.diff(x, y, ["店"]);
  assert.strictEqual(r.notes.length, 2);
});
t("見出しの空欄と重複、比べられないとき", () => {
  assert.deepStrictEqual(T("a,,a,a(2)\n1,2,3,4,5\n").header, ["a", "列2", "a(2)", "a(2)(2)", "列5"]);
  assert.throws(() => D.diff(T("a\n1\n"), T("b\n1\n"), []));
});
t("数えもれがない(ランダム)", () => {
  for (let k = 0; k < 3000; k++) {
    const mk = () => D.table([["k", "v"]].concat(Array.from({ length: Math.floor(Math.random() * 12) }, () => [String(Math.floor(Math.random() * 8)), String(Math.floor(Math.random() * 3))])));
    const x = mk(), y = mk(), c = D.diff(x, y, Math.random() < .5 ? ["k"] : []).count;
    assert.strictEqual(c.del + c.mod + c.same, x.body.length);
    assert.strictEqual(c.add + c.mod + c.same, y.body.length);
  }
});
t("10万行", () => {
  const mk = d => D.table([["k", "v"]].concat(Array.from({ length: 100000 }, (_, i) => [String(i), String(i % 1000 ? i : i + d)])));
  const s = Date.now(), r = D.diff(mk(0), mk(1), ["k"]);
  assert.strictEqual(r.count.mod, 100);
  assert.ok(Date.now() - s < 5000);
});
console.log(n + " 件すべて通りました");
