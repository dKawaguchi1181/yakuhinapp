// 薬品在庫・出納帳 Code.gs
const API_KEY = 'yakuhin'; // アプリ側(index.html)の KEY と同じ文字にする
const SH = {M: '薬品マスタ', L: '出納記録', MO: '月次', YR: '年次'};
const TZ = 'Asia/Tokyo';
const SEED = [ // 名前, 単位, 区分, 開始在庫（2026/11/30の在庫表）
  ['アストップ200','l','消毒剤',66],['ヘルミンG','l','消毒剤',123],['バイオソルブ','l','消毒剤',23.5],
  ['オキシリンクP','l','消毒剤',19.6],['オキシリンクSP','l','消毒剤',8],['タナベゾール','l','消毒剤',34],
  ['ビオトーク','l','消毒剤',20],['グルタプラス','l','消毒剤',59],['ビネパワー','l','消毒剤',16],
  ['KOUKIリキッド','l','消毒剤',14],['ネグホン','kg','殺虫剤',5],['ボルホ','kg','殺虫剤',16],
  ['ゴッシュ','l','殺虫剤',5],['サンマコー水和剤','kg','殺虫剤',5],['トヨダン','l','殺虫剤',0],
  ['フォームアップ','l','発泡・拡散',0],['KMフォーム ライトスター','l','発泡・拡散',31.5],
  ['ビタミン ニューノン','l','ビタミン・生菌剤',0],['B-act','kg','ビタミン・生菌剤',1.9],
  ['ビオスリー','kg','ビタミン・生菌剤',8.2],['除草剤','l','除草剤',0]];

/* ---- 初期設定：1回だけ実行 ---- */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);
  const get = n => ss.getSheetByName(n) || ss.insertSheet(n);
  const m = get(SH.M), l = get(SH.L), mo = get(SH.MO), yr = get(SH.YR);
  if (m.getLastRow() < 2) {
    m.getRange(1, 1, 1, 7).setValues([['薬品名','単位','区分','並び順','使用中','開始在庫','現在庫']]);
    m.getRange(2, 1, SEED.length, 6).setValues(SEED.map((r, i) => [r[0], r[1], r[2], i + 1, true, r[3]]));
  }
  m.getRange('E2:E200').insertCheckboxes();
  m.getRange(2, 7, 199, 1).setFormulas([...Array(199)].map((_, i) => ['=IF(A' + (i + 2) + '="","",F' + (i + 2) + '+' + S(i + 2, '入庫', '', 'A') + '-' + S(i + 2, '出庫', '', 'A') + '+' + S(i + 2, '調整', '', 'A') + ')']));
  m.setFrozenRows(1);
  if (l.getLastRow() < 1) l.getRange(1, 1, 1, 10).setValues([['ID','日付','薬品名','区分','量(調整は差)','実在庫(調整)','メモ','入力者','登録日時','有効']]);
  l.getRange('B:B').setNumberFormat('yyyy/mm/dd'); l.setFrozenRows(1);
  // 月次：B1の月初日を変えると表が切り替わる
  mo.getRange('A1:B1').setValues([['対象月（月初日）', new Date(new Date().getFullYear(), new Date().getMonth(), 1)]]);
  mo.getRange('B1').setNumberFormat('yyyy/mm');
  mo.getRange('A3:G3').setValues([['薬品名','単位','前回残','入庫量','出庫量','調整','今月残']]);
  const R = [...Array(100)].map((_, i) => {
    const r = i + 4, mr = i + 2, nm = '$A' + r;
    const pre = ",'出納記録'!$B:$B,\"<\"&$B$1", cur = ",'出納記録'!$B:$B,\">=\"&$B$1,'出納記録'!$B:$B,\"<\"&EDATE($B$1,1)";
    return ["=IF('薬品マスタ'!E" + mr + "=TRUE,'薬品マスタ'!A" + mr + ',"")',
      '=IF(' + nm + '="","",\'薬品マスタ\'!B' + mr + ')',
      '=IF(' + nm + '="","",\'薬品マスタ\'!F' + mr + '+' + S(r, '入庫', pre) + '-' + S(r, '出庫', pre) + '+' + S(r, '調整', pre) + ')',
      '=IF(' + nm + '="","",' + S(r, '入庫', cur) + ')', '=IF(' + nm + '="","",' + S(r, '出庫', cur) + ')',
      '=IF(' + nm + '="","",' + S(r, '調整', cur) + ')', '=IF(' + nm + '="","",C' + r + '+D' + r + '-E' + r + '+F' + r + ')'];
  });
  mo.getRange(4, 1, 100, 7).setFormulas(R); mo.setFrozenRows(3);
  // 年次：B1の年を変えると切り替わる。各月の出庫量・年間入庫・年末残
  yr.getRange('A1:B1').setValues([['対象年', new Date().getFullYear()]]);
  yr.getRange(3, 1, 1, 17).setValues([['薬品名','単位',1,2,3,4,5,6,7,8,9,10,11,12,'出庫計','入庫計','年末残']]);
  const Y = [...Array(100)].map((_, i) => {
    const r = i + 4, mr = i + 2, nm = '$A' + r, row = ["=IF('薬品マスタ'!E" + mr + "=TRUE,'薬品マスタ'!A" + mr + ',"")', '=IF(' + nm + '="","",\'薬品マスタ\'!B' + mr + ')'];
    for (let k = 1; k <= 12; k++) row.push('=IF(' + nm + '="","",' + S(r, '出庫', ",'出納記録'!$B:$B,\">=\"&DATE($B$1," + k + ",1),'出納記録'!$B:$B,\"<\"&DATE($B$1," + (k + 1) + ",1)") + ')');
    const yy = ",'出納記録'!$B:$B,\">=\"&DATE($B$1,1,1),'出納記録'!$B:$B,\"<\"&DATE($B$1+1,1,1)", ye = ",'出納記録'!$B:$B,\"<\"&DATE($B$1+1,1,1)";
    row.push('=IF(' + nm + '="","",SUM(C' + r + ':N' + r + '))', '=IF(' + nm + '="","",' + S(r, '入庫', yy) + ')',
      '=IF(' + nm + '="","",\'薬品マスタ\'!F' + mr + '+' + S(r, '入庫', ye) + '-' + S(r, '出庫', ye) + '+' + S(r, '調整', ye) + ')');
    return row;
  });
  yr.getRange(4, 1, 100, 17).setFormulas(Y); yr.setFrozenRows(3);
}
// 出納記録をSUMIFSで集計する式（r行目の薬品名をA列から参照）
function S(r, t, extra, col) {
  return "SUMIFS('出納記録'!$E:$E,'出納記録'!$C:$C,$A" + r + ",'出納記録'!$D:$D,\"" + t + "\",'出納記録'!$J:$J,TRUE" + (extra || '') + ')';
}

/* ---- API ---- */
function doGet() { return ContentService.createTextOutput('薬品在庫API OK'); }
function doPost(e) {
  let q; try { q = JSON.parse(e.postData.contents); } catch (x) { return out_({ok: false, err: 'bad request'}); }
  if (q.key !== API_KEY) return out_({ok: false, err: 'auth'});
  try { return out_({ok: true, res: sync_(q.ops || []), ctx: ctx_()}); }
  catch (x) { return out_({ok: false, err: String(x)}); }
}
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const r2 = n => Math.round(n * 100) / 100;
const ds_ = d => d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : String(d);
function ctx_() {
  const ss = SpreadsheetApp.getActive();
  const items = ss.getSheetByName(SH.M).getDataRange().getValues().slice(1).filter(r => r[0] && r[4] === true)
    .map(r => ({n: r[0], u: r[1], c: r[2], o: r[3], b: Number(r[5]) || 0}));
  const logs = ss.getSheetByName(SH.L).getDataRange().getValues().slice(1).filter(r => r[0] && r[9] === true)
    .map(r => ({id: String(r[0]), d: ds_(r[1]), i: r[2], t: r[3], a: Number(r[4]), n: String(r[6] || ''), ts: +new Date(r[8])}));
  return {items, logs};
}
// アプリからの未送信操作（add / void）を順に処理。IDで二重登録を防ぐ
function sync_(ops) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(SH.L);
    const rows = sh.getDataRange().getValues().slice(1), pos = {}, stock = {};
    ss.getSheetByName(SH.M).getDataRange().getValues().slice(1).forEach(r => { if (r[0]) stock[r[0]] = Number(r[5]) || 0; });
    const sg = (t, a) => t === '出庫' ? -a : a;
    rows.forEach((r, k) => { if (r[0]) { pos[r[0]] = k + 2; if (r[9] === true && r[2] in stock) stock[r[2]] = r2(stock[r[2]] + sg(r[3], Number(r[4]))); } });
    const add = [], res = [];
    ops.forEach(o => {
      if (o.op === 'add') {
        if (pos[o.id]) return res.push({id: o.id, ok: true});
        if (!(o.i in stock)) return res.push({id: o.id, ok: false, err: o.i + ' は薬品マスタにありません'});
        const t = {in: '入庫', out: '出庫', adj: '調整'}[o.t], p = o.d.split('-');
        const a = o.t === 'adj' ? r2(Number(o.act) - stock[o.i]) : Number(o.a);
        if (o.t === 'adj' && a === 0) return res.push({id: o.id, ok: true});
        add.push([o.id, new Date(+p[0], p[1] - 1, +p[2]), o.i, t, a, o.t === 'adj' ? Number(o.act) : '', o.n || '', o.who || '', new Date(), true]);
        pos[o.id] = -1; stock[o.i] = r2(stock[o.i] + sg(t, a)); res.push({id: o.id, ok: true});
      } else if (o.op === 'void') {
        const k = pos[o.id]; if (!(k > 0)) return res.push({id: o.id, ok: true});
        const r = rows[k - 2]; if (r[9] === true) { sh.getRange(k, 10).setValue(false); if (r[2] in stock) stock[r[2]] = r2(stock[r[2]] - sg(r[3], Number(r[4]))); }
        res.push({id: o.id, ok: true});
      }
    });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 10).setValues(add);
    SpreadsheetApp.flush();
    return res;
  } finally { lock.releaseLock(); }
}
