/**
 * 五波三段看大盤：試算表定時更新 ＋ 個股資料服務
 *
 * 一、定時更新（每 5 分鐘）
 *   盤中（平日 9:00～14:40）：改寫「控制」分頁的 B1 讓試算表重抓，並預先抓好大盤、常用股票、
 *   最近有人查過的股票，放進快取，網頁打開約 1 秒就有資料。
 *   盤後：快取保留 6 小時，只補沒有快取的代碼。
 *   安裝：函式選單選 installTrigger → 執行 → 授權一次。停用：執行 removeTrigger。
 *
 * 二、個股資料服務（網頁輸入股票代碼時使用）
 *   網頁呼叫 .../exec?code=2330 ，這裡向證交所抓近 15 個月日成交資料與盤中報價，
 *   整理成 JSON 回傳。過去月份存在「個股快取」分頁，之後不用重抓。
 *   部署：右上「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *         執行身分：我；誰可以存取：所有人 → 部署 → 複製「網頁應用程式網址」。
 *   支援上市（證交所）與上櫃（櫃買中心）股票、ETF；第一次查詢時自動判斷市場並記住。
 *   每日資料：[日期, 開, 高, 低, 收, 均價]，均價 = 成交金額 ÷ 成交量。
 */

const CONTROL_SHEET = '控制';
const CACHE_SHEET = '個股快取';
const MONTHS = 15;
const TZ = 'Asia/Taipei';

/* ---------- 一、定時更新 ---------- */
const WARM = ['TAIEX', '2330', '2317', '2454', '0050'];

function inSession(now) {
  const day = Number(Utilities.formatDate(now, TZ, 'u')); // 1 = 週一 … 7 = 週日
  const hhmm = Number(Utilities.formatDate(now, TZ, 'HHmm'));
  return day <= 5 && hhmm >= 900 && hhmm <= 1440;
}

function tick() {
  const now = new Date();
  const live = inSession(now);
  if (live) bump();
  if (blocked()) return; // 證交所正在擋，先休息
  const codes = (live ? WARM.concat(recentCodes()) : WARM).filter((c, i, a) => a.indexOf(c) === i);
  codes.forEach((c, i) => {
    if (i && live) Utilities.sleep(1000); // 不要一次打太多請求給證交所
    if (blocked()) return;
    try { getSymbol(c, live); } catch (err) { console.log(c + ' ' + err); }
  });
}

/* 證交所擋請求時（回傳網頁而不是資料），10 分鐘內不再去抓 */
/* 今天收盤資料公布的時間（台北 14:35），用來判斷本月快取夠不夠新 */
function closeTime(now) {
  const d = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  const t = new Date(d + 'T14:35:00+08:00').getTime();
  return now.getTime() < t ? t - 86400000 : t; // 還沒到今天收盤，就看昨天收盤
}
function blocked(m) { return CacheService.getScriptCache().get(m === 'otc' ? 'tpex_block' : 'twse_block') === '1'; } // 證交所、櫃買中心分開計算
function markBlocked(m) { CacheService.getScriptCache().put(m === 'otc' ? 'tpex_block' : 'twse_block', '1', 600); }

function bump() {
  const now = new Date();
  const sh = SpreadsheetApp.getActive().getSheetByName(CONTROL_SHEET);
  sh.getRange('B1').setValue(String(now.getTime()));
  sh.getRange('B3').setValue(Utilities.formatDate(now, TZ, 'yyyy/MM/dd HH:mm'));
}

function installTrigger() {
  removeTrigger();
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(5).create();
  tick();
}
function removeTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => ['bump', 'tick'].indexOf(t.getHandlerFunction()) >= 0)
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/* 最近有人查過的代碼（最多 10 個），定時預先抓好 */
function rememberCode(code) {
  if (code === 'TAIEX' || WARM.indexOf(code) >= 0) return;
  const p = PropertiesService.getScriptProperties();
  const list = recentCodes().filter(c => c !== code);
  list.unshift(code);
  p.setProperty('recent', list.slice(0, 10).join(','));
}
function recentCodes() {
  const v = PropertiesService.getScriptProperties().getProperty('recent');
  return v ? v.split(',').filter(Boolean) : [];
}

/* ---------- 二、個股資料服務 ---------- */
function doGet(e) {
  const code = String((e && e.parameter && e.parameter.code) || '').trim().toUpperCase();
  let out;
  try {
    if (!/^(TAIEX|[0-9]{4,6}[A-Z]?)$/.test(code)) throw new Error('bad_code');
    out = getSymbol(code, false);
    if (out.ok) rememberCode(code);
  } catch (err) {
    out = { ok: false, code: code, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function getSymbol(code, force) {
  const cache = CacheService.getScriptCache();
  const hot = force ? null : cache.get('sym2:' + code);
  if (hot) return JSON.parse(hot);

  // 同一時間只讓一個請求去抓證交所，避免被擋
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('busy');
  try {
    const again = force ? null : cache.get('sym2:' + code);
    if (again) return JSON.parse(again);

    const now = new Date();
    const thisMonth = Utilities.formatDate(now, TZ, 'yyyyMM');
    const mkt = getMarket(code, thisMonth);
    if (!mkt) throw new Error(blocked('tse') || blocked('otc') ? 'busy' : 'no_data');
    const store = cacheSheet();
    const stored = readStore(store, code);
    let rows = [], name = code === 'TAIEX' ? '加權指數' : '', fetched = 0;
    const missing = [];
    let fails = 0;

    for (let k = MONTHS - 1; k >= 0; k--) {
      const d = new Date(now.getFullYear(), now.getMonth() - k, 1);
      const ym = Utilities.formatDate(d, TZ, 'yyyyMM');
      let month = ym !== thisMonth ? stored[ym] : null;
      if (!month && ym === thisMonth && !inSession(now)) { // 收盤後，今天 14:35 之後抓過的本月資料就不用重抓
        const c = cache.get('cur2:' + code);
        if (c) { const o = JSON.parse(c); if (o.at && o.at >= closeTime(now)) month = o; }
      }
      if (!month && (fails >= 2 || blocked(mkt))) { // 證交所連續失敗或正在擋：先用現有資料，下次再補
        if (ym === thisMonth) { const c = cache.get('cur2:' + code); if (c) month = JSON.parse(c); }
        if (!month) { missing.push(ym); continue; }
      }
      if (!month) {
        for (let t = 0; t < 2 && !month && !blocked(mkt); t++) {
          if (fetched > 0 || t > 0) Utilities.sleep(t ? 3000 : 1500); // 證交所會擋太密集的請求
          month = fetchMonth(code, ym, mkt);
          fetched++;
        }
        if (month && ym !== thisMonth) writeStore(store, code, ym, month); // 沒有資料的月份也記下，不再重抓
        if (month && ym === thisMonth) { month.at = Date.now(); cache.put('cur2:' + code, JSON.stringify(month), 21600); }
        if (!month && ym === thisMonth) { const c = cache.get('cur2:' + code); if (c) month = JSON.parse(c); }
        fails = month ? 0 : fails + 1;
      }
      if (month) {
        rows = rows.concat(month.rows);
        if (month.name) name = month.name;
      } else missing.push(ym);
    }
    if (!rows.length) throw new Error(missing.length ? 'busy' : 'no_data');

    const out = {
      ok: true, code: code, name: name, market: mkt, rows: rows, missing: missing,
      intra: (inSession(now) && !blocked(mkt)) ? fetchIntra(code, mkt) : null, fetched: Utilities.formatDate(now, TZ, "yyyy-MM-dd'T'HH:mm:ssXXX")
    };
    // 盤中留 6 分鐘（定時更新每 5 分鐘會刷新），盤後留 6 小時
    if (!missing.length) cache.put('sym2:' + code, JSON.stringify(out), inSession(now) ? 360 : 21600);
    return out;
  } finally {
    lock.releaseLock();
  }
}

/** 判斷上市（tse）或上櫃（otc），結果記在指令碼屬性裡 */
function getMarket(code, ym) {
  if (code === 'TAIEX') return 'tse';
  const p = PropertiesService.getScriptProperties();
  const known = p.getProperty('mkt:' + code);
  if (known) return known;
  for (const m of ['tse', 'otc']) {
    if (blocked(m)) continue;
    const month = fetchMonth(code, ym, m) || fetchMonth(code, prevYm(ym), m);
    if (month && month.rows.length) { p.setProperty('mkt:' + code, m); return m; }
    Utilities.sleep(800);
  }
  return null;
}
function prevYm(ym) {
  const y = Number(ym.slice(0, 4)), m = Number(ym.slice(4));
  return m === 1 ? (y - 1) + '12' : y + ('0' + (m - 1)).slice(-2);
}

/** 一個月的日資料：[[yyyy-mm-dd, 開, 高, 低, 收, 均價], ...]；查無資料回傳 {rows: []}，連線失敗回傳 null */
function fetchMonth(code, ym, mkt) {
  const otc = mkt === 'otc';
  const url = code === 'TAIEX'
    ? 'https://www.twse.com.tw/rwd/zh/TAIEX/MI_5MINS_HIST?date=' + ym + '01&response=json'
    : otc
      ? 'https://www.tpex.org.tw/www/zh-tw/afterTrading/tradingStock?code=' + code + '&date=' + ym.slice(0, 4) + '/' + ym.slice(4) + '/01&response=json'
      : 'https://www.twse.com.tw/rwd/zh/afterTrading/STOCK_DAY?date=' + ym + '01&stockNo=' + code + '&response=json';
  let res;
  const t0 = Date.now();
  try { res = UrlFetchApp.fetch(url, { muteHttpExceptions: true }); } catch (err) { if (Date.now() - t0 > 15000) markBlocked(mkt); return null; } // 連線錯誤時回 null，外層會重試
  if (Date.now() - t0 > 15000) markBlocked(mkt); // 拖很久才回應，視同封鎖
  const text = res.getResponseCode() === 200 ? res.getContentText() : '';
  if (!text || /^\s*</.test(text) || /SECURITY REASONS/i.test(text)) { if (/SECURITY|<html/i.test(text) || res.getResponseCode() === 403) markBlocked(mkt); return null; }
  let j;
  try { j = JSON.parse(text); } catch (err) { return null; }
  const num = s => parseFloat(String(s).replace(/,/g, ''));
  const day = s => {
    const m = String(s).trim().match(/^(\d{2,4})\/(\d{1,2})\/(\d{1,2})$/);
    return m ? (Number(m[1]) + 1911) + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : null;
  };
  const rows = [];
  let name = '';
  if (otc) {
    const t = (j.tables || [])[0];
    if (String(j.stat).toLowerCase() !== 'ok' || !t || !t.data) return { rows: [], name: '' };
    name = String(j.name || '');
    t.data.forEach(r => {
      const d = day(r[0]); if (!d) return;
      const v = [num(r[3]), num(r[4]), num(r[5]), num(r[6])];
      if (v.some(x => !isFinite(x) || x <= 0)) return; // 停牌或無成交
      const vol = num(r[1]), amt = num(r[2]); // 張、仟元
      rows.push([d].concat(v, [vol > 0 ? Math.round(amt / vol * 100) / 100 : null]));
    });
  } else {
    if (j.stat !== 'OK' || !j.data) return { rows: [], name: '' };
    const f = j.fields || [];
    const col = n => f.indexOf(n);
    const idx = code === 'TAIEX'
      ? [col('開盤指數'), col('最高指數'), col('最低指數'), col('收盤指數')]
      : [col('開盤價'), col('最高價'), col('最低價'), col('收盤價')];
    const iv = col('成交股數'), ia = col('成交金額');
    j.data.forEach(r => {
      const d = day(r[0]); if (!d) return;
      const v = idx.map(i => num(r[i]));
      if (v.some(x => !isFinite(x) || x <= 0)) return;
      const vol = iv >= 0 ? num(r[iv]) : NaN, amt = ia >= 0 ? num(r[ia]) : NaN;
      rows.push([d].concat(v, [vol > 0 && isFinite(amt) ? Math.round(amt / vol * 100) / 100 : null]));
    });
    if (code !== 'TAIEX' && j.title) {
      const t = String(j.title).replace(/\s+/g, ' ').match(/\d{4,6}[A-Z]?\s+(\S+)/);
      if (t) name = t[1];
    }
  }
  return { rows: rows, name: name };
}

/** 盤中報價：{date, t, o, h, l, z, y}，沒有成交時回傳 null */
function fetchIntra(code, mkt) {
  const ch = code === 'TAIEX' ? 'tse_t00.tw' : (mkt === 'otc' ? 'otc_' : 'tse_') + code + '.tw';
  try {
    const res = UrlFetchApp.fetch('https://mis.twse.com.tw/stock/api/getStockInfo.jsp?json=1&delay=0&ex_ch=' + ch, { muteHttpExceptions: true });
    const a = (JSON.parse(res.getContentText()).msgArray || [])[0];
    if (!a || !/^\d{8}$/.test(a.d || '')) return null;
    const n = s => { const x = parseFloat(String(s || '').split('_')[0]); return isFinite(x) && x > 0 ? x : null; };
    const z = n(a.z) || n((a.b || '').split('_')[0]); // 沒有成交價時用最佳買價
    const r = { date: a.d.slice(0, 4) + '-' + a.d.slice(4, 6) + '-' + a.d.slice(6), t: String(a.t || '').slice(0, 5), o: n(a.o), h: n(a.h), l: n(a.l), z: z, y: n(a.y) };
    return (r.o && r.h && r.l && r.z) ? r : null;
  } catch (err) { return null; }
}

/* 過去月份存在試算表裡：A 代碼、B 年月、C JSON */
function cacheSheet() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(CACHE_SHEET) || ss.insertSheet(CACHE_SHEET);
}
function readStore(sh, code) {
  const out = {};
  const n = sh.getLastRow();
  if (!n) return out;
  sh.getRange(1, 1, n, 3).getValues().forEach(r => {
    if (String(r[0]) === 's:' + code) { try { out[String(r[1])] = JSON.parse(r[2]); } catch (err) {} }
  });
  return out;
}
function writeStore(sh, code, ym, month) {
  if (readStore(sh, code)[String(ym)]) return;
  sh.appendRow(['s:' + code, String(ym), JSON.stringify(month)]);
}

/** 在編輯器裡按「執行」可以先測一次：結果看「執行紀錄」 */
function testStock() {
  ['2330', '6488'].forEach(c => {
    try {
      const r = getSymbol(c, true);
      Logger.log(c + ' ' + r.name + '（' + r.market + '）' + r.rows.length + ' 筆，缺 ' + r.missing.length + ' 個月，最新 ' + JSON.stringify(r.rows[r.rows.length - 1]));
    } catch (err) { Logger.log(c + ' 失敗：' + err.message); }
  });
}
