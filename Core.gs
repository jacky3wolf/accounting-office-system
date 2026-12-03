// Core.gs：基礎工具、修改紀錄
// ===== 基礎工具 =====
var SS_ = null;
function ss_() { return SS_ || (SS_ = SpreadsheetApp.getActiveSpreadsheet()); } // 同一次執行只取一次試算表
var CC_ = null;
function cget_(k) { try { CC_ = CC_ || CacheService.getScriptCache(); return CC_.get(k); } catch (e) { return null; } }
function cput_(k, sec, v) { try { CC_ = CC_ || CacheService.getScriptCache(); CC_.put(k, String(v == null ? '1' : v), sec); } catch (e) {} }
function sh_() {
  var s = ss_().getSheets()[0];
  if (s.getLastRow() === 0) {
    s.getRange('A:H').setNumberFormat('@');
    s.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
function tab_(name, head) {
  var ss = ss_(), s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, s.getMaxRows(), Math.max(head.length, s.getMaxColumns())).setNumberFormat('@');
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
function T_(name) {
  if (name === '申報進度' || name === '收費') { // 舊版格式自動改名保留，另建新版
    var s = ss_().getSheetByName(name);
    if (s && s.getLastColumn() > 0) {
      var h = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
      var old = name === '申報進度'
        ? (h.indexOf('期別') > -1 || h.some(function (x) { return /^扣繳\/二代健保 \d+月$/.test(x); }))
        : h.indexOf('金額') > -1;
      if (old) s.setName(name + '_舊版_' + Utilities.formatDate(new Date(), TZ, 'MMddHHmm'));
    }
  }
  return tab_(name, TABS[name]);
}
function chk_(n) { if (n !== '申報進度' && n !== '收費' && n !== '提醒' && n !== '停業資料' && n !== '其他收費' && n !== '工商文件' && n !== '工商範本' && n !== '工商案件' && n !== '工商清單' && n !== '基金會' && n !== '基金會名單' && n !== '報價單' && n !== '固定事項' && n !== '匯款對照' && n !== '常用網站') throw new Error('不允許的分頁'); }
function ncol_(s) {
  var h = s.getRange(1, 1, 1, Math.max(s.getLastColumn(), 1)).getValues()[0];
  var n = h.length;
  while (n > 0 && String(h[n - 1]).trim() === '') n--;
  return n;
}
function ensureHeader_(s, name) {
  var ck = 'eh|' + s.getName() + '|' + name; // 欄位確認過就一小時內不再重讀標題列
  var hit = cget_(ck);
  if (hit) return Number(hit);
  var n = ncol_(s), h = s.getRange(1, 1, 1, n).getValues()[0];
  for (var i = 0; i < n; i++) if (String(h[i]).trim() === name) { cput_(ck, 3600, i + 1); return i + 1; }
  if (s.getMaxColumns() < n + 1) s.insertColumnAfter(s.getMaxColumns());
  s.getRange(1, n + 1).setNumberFormat('@').setValue(name).setFontWeight('bold');
  return n + 1;
}
function findRow_(s, code) {
  var last = s.getLastRow();
  if (last < 2) return 0;
  var c = s.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (var i = 0; i < c.length; i++) if (String(c[i][0]).trim() === String(code).trim()) return i + 2;
  return 0;
}
function pad_(v, n) { var o = []; for (var i = 0; i < n; i++) o.push(v[i] == null ? '' : String(v[i])); return o; }

// ===== 修改紀錄 =====
function log_(rows) {
  if (!rows.length) return;
  var s = T_('修改紀錄'), t = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  var out = rows.map(function (r) { return [t].concat(r); });
  var rg = s.getRange(s.getLastRow() + 1, 1, out.length, 6);
  rg.setNumberFormat('@');
  rg.setValues(out);
}
function mask_(h, v) { return /密碼|身分證/.test(h) ? (v ? '（已隱藏）' : '') : v; }
function diff_(action, code, heads, oldv, newv, skip) {
  var out = [];
  for (var i = skip || 0; i < heads.length; i++) {
    var o = oldv && oldv[i] != null ? String(oldv[i]) : '', n = newv[i] != null ? String(newv[i]) : '';
    if (o !== n) out.push([action, code, heads[i], mask_(heads[i], o), mask_(heads[i], n)]);
  }
  return out;
}
function getLog() {
  var s = T_('修改紀錄'), last = s.getLastRow();
  if (last < 2) return [];
  var from = Math.max(2, last - 299);
  return s.getRange(from, 1, last - from + 1, 6).getDisplayValues().reverse();
}
