/**
 * 喊單網站用的 Google 試算表程式
 * 放在試算表的「擴充功能 → Apps Script」裡，部署成「網頁應用程式」。
 *
 * 試算表格式（「接單」工作表，第 3 列開始）：
 *   A 商品  B 款式／角色  C 買家  D 售價 … J 備註
 *   K 完整品名  L 商品名  M 分類（娃／小物）  N 圖片網址  O 可多人喊（勾選）
 * 「每人總計」B1 = 每件訂金
 */
const SHEET = '接單';
const SUMMARY = '每人總計';
const FIRST = 3;
const MAX_QTY = 10;

function readRows_(sh) {
  const last = sh.getLastRow();
  if (last < FIRST) return [];
  const v = sh.getRange(FIRST, 1, last - FIRST + 1, 15).getValues();
  return v.map((r, i) => ({
    row: FIRST + i,
    style: String(r[1]).trim(),
    buyer: String(r[2]).trim(),
    prod: String(r[11]).trim(),
    cat: String(r[12]).trim(),
    img: String(r[13]).trim(),
    multi: r[14] === true
  })).filter(r => r.prod && r.prod !== r.cat);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

function deposit_(ss) {
  const v = Number(ss.getSheetByName(SUMMARY).getRange('B1').getValue());
  return isNaN(v) ? 0 : v;
}

function doGet() {
  const ss = SpreadsheetApp.getActive();
  const rows = readRows_(ss.getSheetByName(SHEET));
  const groups = [];
  const byKey = {};
  rows.forEach(r => {
    const key = r.cat + '|' + r.prod;
    let p = byKey[key];
    if (!p) {
      let g = groups.find(x => x.cat === r.cat);
      if (!g) { g = { cat: r.cat, products: [] }; groups.push(g); }
      p = byKey[key] = { name: r.prod, img: '', multi: false, opts: [] };
      g.products.push(p);
    }
    if (!p.img && /^https:\/\//.test(r.img)) p.img = r.img;
    if (r.buyer === '') {
      if (r.multi) p.multi = true;
      if (!p.opts.includes(r.style)) p.opts.push(r.style);
    }
  });
  groups.forEach(g => { g.products = g.products.filter(p => p.opts.length); });
  return json_({
    title: ss.getName(),
    deposit: deposit_(ss),
    groups: groups.filter(g => g.products.length)
  });
}

function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: '資料格式錯誤' }); }
  const tid = String(data.tid || '').trim().replace(/^@/, '');
  if (!/^[A-Za-z0-9._]{1,30}$/.test(tid)) return json_({ ok: false, error: '脆帳號格式不對，只能有英文、數字、底線和點' });
  const items = Array.isArray(data.items) ? data.items.slice(0, 40) : [];
  if (!items.length) return json_({ ok: false, error: '還沒有選商品' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ ok: false, error: '現在太多人同時喊單，請稍等幾秒再送一次' });
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(SHEET);
    const now = Utilities.formatDate(new Date(), 'Asia/Taipei', 'M/d HH:mm');
    const done = [], failed = [];
    let count = 0;
    items.forEach(it => {
      const prod = String(it.prod || ''), style = String(it.style || '');
      const label = style ? prod + ' ' + style : prod;
      const r = readRows_(sh).find(x => x.prod === prod && x.style === style && x.buyer === '');
      if (!r) { failed.push(label); return; }
      if (r.multi) {
        const q = Math.max(1, Math.min(MAX_QTY, parseInt(it.qty, 10) || 1));
        sh.insertRowsBefore(r.row, q);
        const tpl = r.row + q;
        const src = sh.getRange(tpl, 1, 1, 15);
        for (let k = 0; k < q; k++) {
          const row = r.row + k;
          src.copyTo(sh.getRange(row, 1, 1, 15));
          sh.getRange(row, 3).setValue("'" + tid);
          sh.getRange(row, 4).setFormula('=D' + tpl);
          sh.getRange(row, 10).setValue('網站喊單 ' + now);
          sh.getRange(row, 15).setValue(false);
        }
        count += q;
        done.push(label + (q > 1 ? ' × ' + q : ''));
      } else {
        sh.getRange(r.row, 3).setValue("'" + tid);
        sh.getRange(r.row, 10).setValue('網站喊單 ' + now);
        count += 1;
        done.push(label);
      }
    });
    SpreadsheetApp.flush();
    const dep = deposit_(ss);
    return json_({ ok: done.length > 0, tid: tid, items: done, failed: failed, count: count, deposit: count * dep, per: dep });
  } finally {
    lock.releaseLock();
  }
}
