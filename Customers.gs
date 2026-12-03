// Customers.gs：客戶列表、詳細資料、營業狀態
// ===== 客戶列表 =====
function getAll() {
  var s = sh_();
  if (String(s.getRange(1, 2).getValue()).trim() === '客戶') s.getRange(1, 2).setValue('簡稱'); // 第 2 欄＝簡稱
  ensureHeader_(s, '分類'); // 分類／標籤欄，沒有就自動補在最右邊
  ensureHeader_(s, '全稱');
  ensureHeader_(s, '型態'); // 客戶型態（有限公司／股份有限公司／獨資行號…），新增工商案件時用來挑範本
  ensureHeader_(s, '標準記帳費'); ensureHeader_(s, '加收期別'); ensureHeader_(s, '預設自繳'); // 收費頁「依設定產生本期」用
  ensureHeader_(s, '營業狀態'); // 營業／停業，空白視為營業 // 公司全稱（請款單用），沒有就自動補在最右邊
  var n = ncol_(s);
  var headers = s.getRange(1, 1, 1, n).getDisplayValues()[0].map(function (h, i) {
    return String(h).trim() || ('欄' + (i + 1));
  });
  var last = s.getLastRow(), rows = [];
  if (last > 1) {
    s.getRange(2, 1, last - 1, n).getDisplayValues().forEach(function (r, i) {
      if (r.join('').trim() !== '') rows.push({ row: i + 2, v: r });
    });
  }
  return { headers: headers, rows: rows };
}
function saveRow(row, vals) {
  var s = sh_(), n = ncol_(s), r = row || (s.getLastRow() + 1);
  var heads = s.getRange(1, 1, 1, n).getDisplayValues()[0];
  var old = row ? s.getRange(r, 1, 1, n).getDisplayValues()[0] : null;
  var out = pad_(vals, n);
  var rg = s.getRange(r, 1, 1, n);
  rg.setNumberFormat('@');
  rg.setValues([out]);
  log_(row ? diff_('修改客戶', out[0], heads, old, out) : [['新增客戶', out[0], '客戶', '', out[1]]]);
  return getAll();
}
function deleteRow(row) {
  var s = sh_(), n = ncol_(s), v = s.getRange(row, 1, 1, n).getDisplayValues()[0];
  s.deleteRow(row);
  log_([['刪除客戶', v[0], '客戶', v[1], '']]);
  return getAll();
}
function replaceAll(headers, list) {
  var s = sh_(), n = headers.length;
  var all = [headers].concat(list.map(function (r) { return pad_(r, n); }));
  if (s.getMaxColumns() < n) s.insertColumnsAfter(s.getMaxColumns(), n - s.getMaxColumns());
  if (s.getMaxRows() < all.length) s.insertRowsAfter(s.getMaxRows(), all.length - s.getMaxRows());
  s.clearContents();
  var rg = s.getRange(1, 1, all.length, n);
  rg.setNumberFormat('@');
  rg.setValues(all);
  s.getRange(1, 1, 1, n).setFontWeight('bold');
  s.setFrozenRows(1);
  log_([['匯入CSV', '', '全部資料', '', list.length + ' 筆']]);
  return getAll();
}

// ===== 詳細資料 =====
function getDetail(code) {
  var d = tab_(DSHEET, DHEAD);
  ensureHeader_(d, '資料夾連結');
  ensureHeader_(d, '數位櫃台帳號'); ensureHeader_(d, '數位櫃台密碼'); // 內政部數位櫃台（只有協會用）；舊表沒有就補在最右邊
  var n = ncol_(d);
  var heads = d.getRange(1, 1, 1, n).getDisplayValues()[0];
  var r = findRow_(d, code);
  var vals = r ? d.getRange(r, 1, 1, n).getDisplayValues()[0] : [];
  return { code: code, heads: heads, vals: vals };
}
function saveDetail(code, vals) {
  var d = tab_(DSHEET, DHEAD), n = ncol_(d);
  var heads = d.getRange(1, 1, 1, n).getDisplayValues()[0];
  var fr = findRow_(d, code), r = fr || (d.getLastRow() + 1);
  var old = fr ? d.getRange(r, 1, 1, n).getDisplayValues()[0] : null;
  var out = pad_(vals, n); out[0] = code;
  var rg = d.getRange(r, 1, 1, n);
  rg.setNumberFormat('@');
  rg.setValues([out]);
  log_(diff_('修改詳細資料', code, heads, old, out, 1));
  return getDetail(code);
}
function createFolder(code, name) {
  var it = DriveApp.getFoldersByName('客戶資料夾');
  var root = it.hasNext() ? it.next() : DriveApp.createFolder('客戶資料夾');
  var f = root.createFolder(code + ' ' + name);
  var d = tab_(DSHEET, DHEAD), col = ensureHeader_(d, '資料夾連結');
  var r = findRow_(d, code);
  if (!r) { r = d.getLastRow() + 1; d.getRange(r, 1).setNumberFormat('@').setValue(code); }
  d.getRange(r, col).setNumberFormat('@').setValue(f.getUrl());
  log_([['建立資料夾', code, '資料夾連結', '', f.getUrl()]]);
  return getDetail(code);
}


// ===== 停業資料連動：稅籍編號／負責人／身分證／電話／EMAIL／登記地址 直接讀客戶詳細資料 =====
function getSuspendLink() {
  var d = tab_(DSHEET, DHEAD), n = ncol_(d), last = d.getLastRow(), out = {};
  if (last < 2) return out;
  var ix = {};
  d.getRange(1, 1, 1, n).getDisplayValues()[0].forEach(function (h, i) { ix[h] = i; });
  var g = function (r, h) { return ix[h] == null ? '' : String(r[ix[h]] || '').trim(); };
  d.getRange(2, 1, last - 1, n).getDisplayValues().forEach(function (r) {
    var c = String(r[0]).trim();
    if (c) out[c] = { tax: g(r, '稅籍編號'), own: g(r, '負責人'), id: g(r, '負責人身分證'), tel: g(r, '公司電話'), mail: g(r, 'EMAIL'), addr: g(r, '登記地址') };
  });
  return out;
}

// ===== 營業狀態（營業／停業／歇業／已轉出）：停業的資料併在客戶裡一起維護 =====
// 歇業、已轉出＝不再處理：不產生收費、申報進度、提醒、欠款都不再算（資料保留，改回營業就恢復）
var SUS_ITEM = '國稅局停業（到期需展延）';
function offSet_(heads, rows) {
  var i = heads ? heads.indexOf('營業狀態') : -1, o = {};
  if (i < 0) return o;
  rows.forEach(function (r) { var s = String(r.v[i] || '').trim(); if (s === '歇業' || s === '已轉出') o[r.v[0]] = 1; });
  return o;
}
function statusCol_(s) { return ensureHeader_(s, '營業狀態'); }
function setStatus_(code, status) {
  var s = sh_(), col = statusCol_(s), r = findRow_(s, code);
  if (!r) return;
  var rg = s.getRange(r, col), old = rg.getDisplayValue();
  if (old !== status) { rg.setNumberFormat('@').setValue(status); log_([['修改客戶', code, '營業狀態', old, status]]); }
}
// 舊的「停業資料」有紀錄、但客戶還沒標狀態的，一次補上「停業」（只補空白，不蓋掉已填的）
function migrateSuspend_() {
  if (cget_('migSus')) return;
  cput_('migSus', 600); // 十分鐘內只檢查一次
  var ss = ss_(), t = ss.getSheetByName('停業資料');
  if (!t || t.getLastRow() < 2) return;
  var codes = {};
  t.getRange(2, 1, t.getLastRow() - 1, 1).getDisplayValues().forEach(function (r) { var c = String(r[0]).trim(); if (c) codes[c] = 1; });
  var s = sh_(), col = statusCol_(s), last = s.getLastRow();
  if (last < 2) return;
  var vals = s.getRange(2, 1, last - 1, col).getDisplayValues();
  vals.forEach(function (r, i) {
    var c = String(r[0]).trim();
    if (codes[c] && !String(r[col - 1]).trim()) s.getRange(i + 2, col).setNumberFormat('@').setValue('停業');
  });
}
function saveSuspend(code, status, vals) {
  code = String(code || '').trim();
  if (!code) throw new Error('請填客戶代號');
  var t = listTab('停業資料'), ex = null;
  t.rows.forEach(function (r) { if (r.v[0] === code) ex = r; });
  var rem = listTab('提醒'), rr = null;
  rem.rows.forEach(function (r) { if (r.v[0] === code && r.v[1] === SUS_ITEM) rr = r; });
  if (status === '停業') {
    var v = (vals || []).slice(); v[0] = code;
    saveTabRowCore_('停業資料', ex ? ex.row : 0, v);
    var end = String(v[16] || '');
    if (end) {
      if (rr) { if (rr.v[2] !== end) { var nv = rr.v.slice(); nv[2] = end; nv[5] = ''; saveTabRowCore_('提醒', rr.row, nv); } }
      else saveTabRowCore_('提醒', 0, [code, SUS_ITEM, end, '7', '由客戶資料「停業」自動建立；展延申請後日期會跟著更新']);
    }
    setStatus_(code, '停業');
  } else if (status === '歇業') {
    var v2 = (ex ? ex.v : []).slice(); v2[0] = code; v2[17] = (vals || [])[17] || '';
    saveTabRowCore_('停業資料', ex ? ex.row : 0, v2);
    if (rr) deleteTabRow('提醒', rr.row);
    setStatus_(code, '歇業');
  } else if (status === '已轉出') {
    if (rr) deleteTabRow('提醒', rr.row);
    setStatus_(code, '已轉出');
  } else {
    if (rr) deleteTabRow('提醒', rr.row); // 改回營業就收掉停業提醒（停業資料保留）
    setStatus_(code, '營業');
  }
  return { sus: listTab('停業資料'), rem: listTab('提醒'), cust: getAll() };
}

