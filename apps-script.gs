/**
 * 五波三段看大盤：試算表定時更新
 *
 * 作用：平日 9:00～14:40（台北時間）每 5 分鐘改寫「控制」分頁的 B1，
 * 讓「盤中」與「大盤日資料」本月的匯入公式重新向證交所抓資料。
 *
 * 安裝：
 * 1. 在試算表選「擴充功能」→「Apps Script」，把這整份程式碼貼上並儲存。
 * 2. 上方函式選單選 installTrigger，按「執行」，依提示授權一次。
 * 3. 之後不用管它。要停用就執行 removeTrigger。
 */

const CONTROL_SHEET = '控制';
const CONTROL_CELL = 'B1';
const STAMP_CELL = 'B3';

function bump() {
  const now = new Date();
  const tz = 'Asia/Taipei';
  const day = Number(Utilities.formatDate(now, tz, 'u')); // 1 = 週一 … 7 = 週日
  const hhmm = Number(Utilities.formatDate(now, tz, 'HHmm'));
  if (day > 5 || hhmm < 900 || hhmm > 1440) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(CONTROL_SHEET);
  sh.getRange(CONTROL_CELL).setValue(String(now.getTime()));
  sh.getRange(STAMP_CELL).setValue(Utilities.formatDate(now, tz, 'yyyy/MM/dd HH:mm'));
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
