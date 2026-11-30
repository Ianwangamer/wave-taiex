/**
 * 五波三段看大盤：試算表定時更新 ＋ 個股資料服務
 *
 * 一、定時更新（大盤）
 *   平日 9:00～14:40（台北時間）每 5 分鐘改寫「控制」分頁的 B1，
 *   讓「盤中」與「大盤日資料」本月的匯入公式重新向證交所抓資料。
 *   安裝：函式選單選 installTrigger → 執行 → 授權一次。停用：執行 removeTrigger。
 *
 * 二、個股資料服務（網頁輸入股票代碼時使用）
 *   網頁呼叫 .../exec?code=2330 ，這裡向證交所抓近 15 個月日成交資料與盤中報價，
 *   整理成 JSON 回傳。過去月份存在「個股快取」分頁，之後不用重抓。
 *   部署：右上「部署」→「新增部署作業」→ 類型選「網頁應用程式」
 *         執行身分：我；誰可以存取：所有人 → 部署 → 複製「網頁應用程式網址」。
 *   目前只支援上市股票與 ETF（證交所），上櫃股票之後再加。
 */

const CONTROL_SHEET = '控制';
const CACHE_SHEET = '個股快取';
const MONTHS = 15;
const TZ = 'Asia/Taipei';

/* ---------- 一、定時更新 ---------- */
function bump() {
  const now = new Date();
  const day = Number(Utilities.formatDate(now, TZ, 'u')); // 1 = 週一 … 7 = 週日
  const hhmm = Number(Utilities.formatDate(now, TZ, 'HHmm'));
  if (day > 5 || hhmm < 900 || hhmm > 1440) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(CONTROL_SHEET);
  sh.getRange('B1').setValue(String(now.getTime()));
  sh.getRange('B3').setValue(Utilities.formatDate(now, TZ, 'yyyy/MM/dd HH:mm'));
}
function installTrigger() {
  removeTrigger();
  ScriptApp.newTrigger('bump').timeBased().everyMinutes(5).create();
  bump();
}
function removeTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'bump')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/* ---------- 二、個股資料服務 ---------- */
function doGet(e) {
  const code = String((e && e.parameter && e.parameter.code) || '').trim().toUpperCase();
  let out;
  try {
    if (!/^(TAIEX|[0-9]{4,6}[A-Z]?)$/.test(code)) throw new Error('bad_code');
    out = getSymbol(code);
  } catch (err) {
    out = { ok: false, code: code, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function getSymbol(code) {
  const cache = CacheService.getScriptCache();
  const hot = cache.get('sym:' + code);
  if (hot) return JSON.parse(hot);

  // 同一時間只讓一個請求去抓證交所，避免被擋
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) throw new Error('busy');
  try {
    const again = cache.get('sym:' + code);
    if (again) return JSON.parse(again);

    const now = new Date();
    const thisMonth = Utilities.formatDate(now, TZ, 'yyyyMM');
    const store = cacheSheet();
    const stored = readStore(store, code);
    let rows = [], name = code === 'TAIEX' ? '加權指數' : '', fetched = 0;
    const missing = [];

    for (let k = MONTHS - 1; k >= 0; k--) {
      const d = new Date(now.getFullYear(), now.getMonth() - k, 1);
      const ym = Utilities.formatDate(d, TZ, 'yyyyMM');
      let month = ym !== thisMonth ? stored[ym] : null;
      if (!month) {
        for (let t = 0; t < 3 && !month; t++) {
          if (fetched > 0 || t > 0) Utilities.sleep(t ? 4000 * t : 1500); // 證交所會擋太密集的請求
          month = fetchMonth(code, ym);
          fetched++;
        }
        if (month && ym !== thisMonth && month.rows.length) writeStore(store, code, ym, month);
      }
      if (month) {
        rows = rows.concat(month.rows);
        if (month.name) name = month.name;
      } else missing.push(ym);
    }
    if (!rows.length) throw new Error(missing.length ? 'busy' : 'no_data');

    const out = {
      ok: true, code: code, name: name, market: 'tse', rows: rows, missing: missing,
      intra: fetchIntra(code), fetched: Utilities.formatDate(now, TZ, "yyyy-MM-dd'T'HH:mm:ssXXX")
    };
    if (!missing.length) cache.put('sym:' + code, JSON.stringify(out), 300); // 5 分鐘
    return out;
  } finally {
    lock.releaseLock();
  }
}

/** 一個月的日資料：[[yyyy-mm-dd, 開, 高, 低, 收], ...] */
function fetchMonth(code, ym) {
  const url = code === 'TAIEX'
    ? 'https://www.twse.com.tw/rwd/zh/TAIEX/MI_5MINS_HIST?date=' + ym + '01&response=json'
    : 'https://www.twse.com.tw/rwd/zh/afterTrading/STOCK_DAY?date=' + ym + '01&stockNo=' + code + '&response=json';
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return null;
  let j;
  try { j = JSON.parse(res.getContentText()); } catch (err) { return null; }
  if (j.stat !== 'OK' || !j.data) return { rows: [], name: '' };
  const f = j.fields || [];
  const col = n => f.indexOf(n);
  const io = code === 'TAIEX' ? col('開盤指數') : col('開盤價');
  const ih = code === 'TAIEX' ? col('最高指數') : col('最高價');
  const il = code === 'TAIEX' ? col('最低指數') : col('最低價');
  const ic = code === 'TAIEX' ? col('收盤指數') : col('收盤價');
  const num = s => parseFloat(String(s).replace(/,/g, ''));
  const rows = [];
  j.data.forEach(r => {
    const m = String(r[0]).match(/^(\d{2,4})\/(\d{1,2})\/(\d{1,2})$/);
    if (!m) return;
    const y = Number(m[1]) + 1911;
    const v = [num(r[io]), num(r[ih]), num(r[il]), num(r[ic])];
    if (v.some(x => !isFinite(x) || x <= 0)) return; // 停牌或無成交
    rows.push([y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2)].concat(v));
  });
  let name = '';
  if (code !== 'TAIEX' && j.title) {
    const t = String(j.title).replace(/\s+/g, ' ').match(/\d{4,6}[A-Z]?\s+(\S+)/);
    if (t) name = t[1];
  }
  return { rows: rows, name: name };
}

/** 盤中報價：{date, t, o, h, l, z, y}，沒有成交時回傳 null */
function fetchIntra(code) {
  const ch = code === 'TAIEX' ? 'tse_t00.tw' : 'tse_' + code + '.tw';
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
  const r = getSymbol('2330');
  Logger.log(r.name + ' ' + r.rows.length + ' 筆，最新 ' + JSON.stringify(r.rows[r.rows.length - 1]) + ' 盤中 ' + JSON.stringify(r.intra));
}
