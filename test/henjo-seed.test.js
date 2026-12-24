// 提出済み Excel（2026/12/7 第1回）の反映と、敷地境界杭変状計測コアのテスト
// 実行: node test/henjo-seed.test.js
const assert = require('assert');
const C = require('../henjo-core.js');
const K = C.KyokaiCore;

// ---------- 水辺：未入力の端末には第1回がそのまま入る ----------
let s = C.createState();
assert.strictEqual(C.applySeeds(s).length, 1);
assert.strictEqual(s.rounds[0].date, '2026-12-07');
assert.strictEqual(C.importSummary(s, 1).status, '✓取込完了');
assert.strictEqual(C.importSummary(s, 1).reflectedText, '反映 26点');
assert.deepStrictEqual(C.roundAlerts(s, 1), { warn: 0, limit: 0 });
// 管理表PDF（2026/12/7）の値
const d = (name) => ['x', 'y', 'z'].map(c => C.cellCalc(s, 1, C.findPoint(name), c).dInit);
assert.deepStrictEqual(d('BM-2'), [4, -1, 0]);
assert.deepStrictEqual(d('ML1-1'), [-1, 3, -2]);
assert.deepStrictEqual(d('ML3-1'), [-6, 0, 0]);
assert.deepStrictEqual(d('ML7-2'), [-4, -1, 0]);
assert.deepStrictEqual(d('ML8-2'), [-1, -2, 0]);
assert.deepStrictEqual(d('ML1-3'), [-2, 3, -4]);   // 補助点-3
assert.strictEqual(C.cellCalc(s, 1, C.findPoint('ML1-1'), 'z').dirInit, '↓');
// 2回目の起動では何もしない（消去後に勝手に戻らない）
s.rounds[0] = C.emptyRound();
assert.strictEqual(C.applySeeds(s).length, 0);
assert.strictEqual(C.getValue(s, 1, 'BM-1', 'x'), null);

// ---------- 入力済みの値は上書きしない ----------
// 一部だけ入力済みで値が一致 → 残りを補う
s = C.createState();
s.rounds[0].date = '2026-12-07';
C.setManual(s, 1, 'ML1-1', 'x', -147795.341);
assert.strictEqual(C.applySeeds(s).length, 1);
assert.strictEqual(C.getValue(s, 1, 'ML8-1', 'z'), 8.035);
assert.strictEqual(s.rounds[0].src['ML1-1'].x, 'manual');
// 値が違う → 触らず、選択待ちにする
s = C.createState();
C.setManual(s, 1, 'ML1-1', 'x', -147795.300);
s.rounds[0].remarks = '試し入力';
assert.strictEqual(C.applySeeds(s).length, 0);
assert.deepStrictEqual(s.seedConflicts, [1]);
assert.strictEqual(C.getValue(s, 1, 'ML1-1', 'x'), -147795.300);
assert.strictEqual(C.getValue(s, 1, 'BM-1', 'x'), null);
const keep = JSON.parse(JSON.stringify(s));
C.resolveSeed(keep, 1, false);
assert.strictEqual(C.getValue(keep, 1, 'ML1-1', 'x'), -147795.300);
assert.deepStrictEqual(keep.seedConflicts, []);
C.resolveSeed(s, 1, true);
assert.strictEqual(C.getValue(s, 1, 'ML1-1', 'x'), -147795.341);
assert.strictEqual(s.rounds[0].date, '2026-12-07');
assert.strictEqual(s.rounds[0].remarks, '試し入力');
// 計測日だけ別の日が入っている → 選択待ち
s = C.createState(); s.rounds[0].date = '2026-11-20';
C.applySeeds(s);
assert.deepStrictEqual(s.seedConflicts, [1]);
// 亡失（空欄）を手入力した点は「違う」とみなす
s = C.createState(); C.setManual(s, 1, 'ML1-1', 'x', null);
C.applySeeds(s);
assert.deepStrictEqual(s.seedConflicts, [1]);
// 旧版の保存データ（seedRev なし）でも動く
s = C.createState(); delete s.seedRev; delete s.seedConflicts;
s = C.normalizeState(JSON.parse(JSON.stringify(s)));
assert.strictEqual(C.applySeeds(s).length, 1);

// ---------- 敷地境界杭 ----------
assert.strictEqual(K.ALL_POINTS.length, 9);
assert.deepStrictEqual(K.COMPS, ['x', 'y']);
let k = K.createState();
K.applySeeds(k);
assert.strictEqual(k.initDate, '2026-10-24');
assert.strictEqual(K.importSummary(k, 1).status, '✓取込完了');
// 変状計測タブ（第1回）の 初期値との差・方向
const expect = {
    '501': [-6, '↓', 4, '→'], 'K42': [-2, '↓', 1, '→'], 'B6-80': [-4, '↓', 0, '-'], 'B6-43': [0, '-', -2, '←'],
    'B6-42': [-5, '↓', -5, '←'], 'B6-41': [-5, '↓', -5, '←'], 'B6-40': [-4, '↓', -4, '←'], 'K41': [-2, '↓', -2, '←'], 'KK2': [-3, '↓', -2, '←']
};
Object.keys(expect).forEach(n => {
    const p = K.findPoint(n), x = K.cellCalc(k, 1, p, 'x'), y = K.cellCalc(k, 1, p, 'y');
    assert.deepStrictEqual([x.dInit, x.dirInit, y.dInit, y.dirInit], expect[n], n);
    assert.strictEqual(x.level + y.level, '');   // 管理基準が未設定 → 色判定なし
});
// 第2回：前回との差は直前回から。点名の並びは自由、Z 列があっても無視
K.applyImport(k, 2, 'KK2\t-148283.880\t-51751.448\nA01,1,501,-148127.418,-51577.325,6.270,');
assert.strictEqual(K.cellCalc(k, 2, K.findPoint('KK2'), 'x').dPrev, 4);
assert.strictEqual(K.cellCalc(k, 2, K.findPoint('501'), 'x').dPrev, -2);
assert.strictEqual(K.cellCalc(k, 2, K.findPoint('501'), 'y').dPrev, 1);
assert.strictEqual(K.getValue(k, 2, '501', 'z'), null);
assert.strictEqual(K.importSummary(k, 2).notImportedText, '未取込 7点');
// 差は 0.1mm まで（ROUND(,1)）
K.setManual(k, 3, 'K42', 'x', -148158.9374);
assert.strictEqual(K.cellCalc(k, 3, K.findPoint('K42'), 'x').dInit, -2.4);
// 管理基準を設定すれば判定・基準線が有効になる
k.settings.xyWarn = 5; k.settings.xyLimit = 6;
assert.strictEqual(K.cellCalc(k, 1, K.findPoint('501'), 'x').level, 'limit');
assert.strictEqual(K.cellCalc(k, 1, K.findPoint('B6-42'), 'x').level, 'warn');
assert.strictEqual(K.graphSeries(k, K.findPoint('501')).xyP[0], 6);
assert.strictEqual(K.graphSeries(k, K.findPoint('501')).zP[0], null);
// Excel「読取」タブへの貼付
assert.strictEqual(K.toTSV(k, 1).split('\r\n')[0], '501\t-148127.416\t-51577.326');
assert.strictEqual(K.toTSV(k, 1).split('\r\n').length, 9);
// 印刷は9回分
assert.strictEqual(K.printStart(k, 'latest'), 1);
// 2つのコアは独立（点名・設定が混ざらない）
assert.strictEqual(C.findPoint('501'), null);
assert.strictEqual(K.findPoint('ML1-1'), null);
assert.strictEqual(C.DEFAULT_SETTINGS.xyWarn, 10);

console.log('henjo-seed: all tests passed');
