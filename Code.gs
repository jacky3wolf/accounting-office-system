var TZ = 'Asia/Taipei';
var HEAD = ['代號','簡稱','統編','聯絡人','連絡電話','傳真','EMAIL','備註'];
var DSHEET = '詳細資料', SSHEET = '股東';
var DHEAD = ['代號','稅籍編號','負責人','負責人身分證','資本額','營業項目','登記地址','公司電話','EMAIL','聯絡人','聯絡地址','股權申報平台帳號','股權申報平台密碼','電子發票平台帳號','電子發票平台密碼','工商憑證帳號','工商憑證密碼','健保投保單位代號','健保局聯絡人員','勞保投保單位代號','勞保局聯絡人員'];
var SHEAD = ['代號','編號','姓名','出生日期','身分證','出資額','比例'];
var TABS = {
  '申報進度': [],
  '收費': ['代號','期別','營業稅稅款','記帳費','已收款','備註','自繳','收款日'],
  '提醒': ['代號','項目','到期日','提前天數','備註','已完成'],
  '停業資料': ['代號','稅籍編號','郵遞區號','鄉鎮市區','村里','街道','負責人','身分證','戶籍地','電話','分機','傳真','EMAIL','手機','分局','停業起','停業迄','歇業日'],
  '報價單': ['單號','日期','客戶','案件','資本額','有效期限','項目','備忘','記帳月費','月數','狀態','客戶代號','公司型態','案件編號','須知'],
  '其他收費': ['代號','歸期','日期','類別','項目','金額','自繳','備註'],
  '工商文件': ['代號','文件類別','文件名稱','文號','核准日期','到期日','狀態','檔案連結','備註'],
  '工商範本': ['案件類型','文件名稱','主管機關','說明','表單連結','步驟'],
  '工商案件': ['案件編號','代號','案件類型','狀態','收件日','送件日','核准日','文號','備註','特許審核送審日'],
  '工商清單': ['案件編號','文件名稱','已備齊','備註','表單連結','步驟'],
  '基金會': ['代號','主管機關','屆次','任期起','任期止','備註'],
  '基金會名單': ['代號','職稱','姓名','備註'],
  '修改紀錄': ['時間','動作','代號','欄位','舊值','新值']
};

var PER = ['1-2','3-4','5-6','7-8','9-10','11-12'];
function progHead_() {
  var h = ['代號','年度'];
  PER.forEach(function (p) { h.push('營業稅 ' + p + '月'); });
  h.push('扣繳/二代健保', '營所稅', '備註');
  return h;
}
TABS['申報進度'] = progHead_();

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('客戶資料管理系統')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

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
function chk_(n) { if (n !== '申報進度' && n !== '收費' && n !== '提醒' && n !== '停業資料' && n !== '其他收費' && n !== '工商文件' && n !== '工商範本' && n !== '工商案件' && n !== '工商清單' && n !== '基金會' && n !== '基金會名單' && n !== '報價單') throw new Error('不允許的分頁'); }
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

// ===== 客戶列表 =====
function getAll() {
  var s = sh_();
  if (String(s.getRange(1, 2).getValue()).trim() === '客戶') s.getRange(1, 2).setValue('簡稱'); // 第 2 欄＝簡稱
  ensureHeader_(s, '分類'); // 分類／標籤欄，沒有就自動補在最右邊
  ensureHeader_(s, '全稱');
  ensureHeader_(s, '型態'); // 客戶型態（有限公司／股份有限公司／獨資行號…），新增工商案件時用來挑範本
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

// ===== 詳細資料、股東 =====
function getDetail(code) {
  var d = tab_(DSHEET, DHEAD);
  ensureHeader_(d, '資料夾連結');
  recalc_(code); // 先把股東比例依出資額自動算好
  var n = ncol_(d);
  var heads = d.getRange(1, 1, 1, n).getDisplayValues()[0];
  var r = findRow_(d, code);
  var vals = r ? d.getRange(r, 1, 1, n).getDisplayValues()[0] : [];
  var sh = tab_(SSHEET, SHEAD), m = ncol_(sh);
  var sheads = sh.getRange(1, 1, 1, m).getDisplayValues()[0], srows = [], last = sh.getLastRow();
  if (last > 1) {
    sh.getRange(2, 1, last - 1, m).getDisplayValues().forEach(function (x, i) {
      if (String(x[0]).trim() === String(code).trim()) srows.push({ row: i + 2, v: x });
    });
  }
  return { code: code, heads: heads, vals: vals, sheads: sheads, srows: srows };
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
function saveShareholder(code, row, vals) {
  var s = tab_(SSHEET, SHEAD), n = ncol_(s), r = row || (s.getLastRow() + 1);
  var heads = s.getRange(1, 1, 1, n).getDisplayValues()[0];
  var old = row ? s.getRange(r, 1, 1, n).getDisplayValues()[0] : null;
  var out = pad_(vals, n); out[0] = code;
  var rg = s.getRange(r, 1, 1, n);
  rg.setNumberFormat('@');
  rg.setValues([out]);
  log_(diff_(row ? '修改股東' : '新增股東', code, heads, old, out, 1));
  return getDetail(code);
}
function deleteShareholder(code, row) {
  var s = tab_(SSHEET, SHEAD), n = ncol_(s), v = s.getRange(row, 1, 1, n).getDisplayValues()[0];
  s.deleteRow(row);
  log_([['刪除股東', code, '姓名', v[2], '']]);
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

// ===== 營業狀態（營業／停業）：停業的資料併在客戶裡一起維護 =====
var SUS_ITEM = '國稅局停業（到期需展延）';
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
  } else {
    if (rr) deleteTabRow('提醒', rr.row); // 改回營業就收掉停業提醒（停業資料保留）
    setStatus_(code, '營業');
  }
  return { sus: listTab('停業資料'), rem: listTab('提醒'), cust: getAll() };
}

// ===== 申報進度／收費／提醒（共用的讀寫）=====
function listTab(name) {
  chk_(name);
  var s = T_(name);
  if (name === '收費') { ensureHeader_(s, '自繳'); ensureHeader_(s, '收款日'); } // 舊的收費分頁沒有這欄就自動補上
  if (name === '提醒') ensureHeader_(s, '已完成');
  if (name === '工商案件') ensureHeader_(s, '特許審核送審日');
  if (name === '停業資料') { ensureHeader_(s, '停業起'); ensureHeader_(s, '停業迄'); ensureHeader_(s, '歇業日'); }
  if (name === '工商範本' || name === '工商清單') ensureHeader_(s, '步驟'); // 舊分頁沒有「步驟」欄就自動補上
  var n = ncol_(s), last = s.getLastRow(), rows = [];
  var heads = s.getRange(1, 1, 1, n).getDisplayValues()[0];
  if (last > 1) {
    s.getRange(2, 1, last - 1, n).getDisplayValues().forEach(function (r, i) {
      if (r.join('').trim() !== '') rows.push({ row: i + 2, v: r });
    });
  }
  return { name: name, heads: heads, rows: rows };
}
function saveTabRowCore_(name, row, vals) {
  chk_(name);
  var s = T_(name);
  if (name === '收費') { ensureHeader_(s, '自繳'); ensureHeader_(s, '收款日'); }
  if (name === '提醒') ensureHeader_(s, '已完成');
  if (name === '工商案件') ensureHeader_(s, '特許審核送審日');
  if (name === '停業資料') { ensureHeader_(s, '停業起'); ensureHeader_(s, '停業迄'); ensureHeader_(s, '歇業日'); }
  if (name === '工商範本' || name === '工商清單') ensureHeader_(s, '步驟');
  var n = ncol_(s), r = row || (s.getLastRow() + 1);
  var heads = s.getRange(1, 1, 1, n).getDisplayValues()[0];
  var old = row ? s.getRange(r, 1, 1, n).getDisplayValues()[0] : null;
  var out = pad_(vals, n);
  var rg = s.getRange(r, 1, 1, n);
  rg.setNumberFormat('@');
  rg.setValues([out]);
  var withPeriod = (name === '申報進度' || name === '收費');
  var d = diff_(name, out[0], heads, old, out, withPeriod ? 2 : 1);
  if (withPeriod) d.forEach(function (x) { x[2] = out[1] + ' ' + x[2]; });
  if (name === '工商文件') d.forEach(function (x) { x[2] = out[2] + ' ' + x[2]; }); // 欄位前面加上文件名稱
  if (name === '工商範本' || name === '工商清單') d.forEach(function (x) { x[2] = out[1] + ' ' + x[2]; });
  log_(d);
  return { row: r, v: out };
}
function saveTabRow(name, row, vals) {
  saveTabRowCore_(name, row, vals);
  return name === '申報進度' ? getProgress() : listTab(name);
}
function saveTabRowLite(name, row, vals) { return saveTabRowCore_(name, row, vals); } // 只回傳這一列，比較快
function deleteTabRow(name, row) {
  chk_(name);
  var s = T_(name), n = ncol_(s), v = s.getRange(row, 1, 1, n).getDisplayValues()[0];
  s.deleteRow(row);
  log_([['刪除' + name, v[0], '', v.slice(1).join(' / '), '']]);
  return listTab(name);
}
function addCol(name, title) {
  chk_(name);
  ensureHeader_(T_(name), String(title).trim());
  log_([['新增欄位', '', name, '', title]]);
  return listTab(name);
}
function copyFees(from, to) { // 只複製記帳費，營業稅稅款每期不同、不複製
  var s = T_('收費'), t = listTab('收費'), have = {}, add = [], n = ncol_(s);
  t.rows.forEach(function (r) { if (r.v[1] === to) have[r.v[0]] = 1; });
  var si = t.heads.indexOf('自繳');
  t.rows.forEach(function (r) {
    var self = si > -1 && r.v[si];
    if (r.v[1] === from && !have[r.v[0]] && (r.v[3] || self)) {
      var a = pad_([r.v[0], to, '', r.v[3]], n);
      if (self) a[si] = '✔';
      add.push(a);
    }
  });
  if (add.length) {
    var rg = s.getRange(s.getLastRow() + 1, 1, add.length, n);
    rg.setNumberFormat('@');
    rg.setValues(add);
    log_([['收費', '', '複製上期記帳費', from + ' → ' + to, add.length + ' 筆']]);
  }
  return listTab('收費');
}

// ===== 到期提醒（Email）=====
function dueList_() { return dueFrom_(getAll().rows, listTab('提醒')); }
function dueFrom_(cust, rem) {
  var names = {};
  cust.forEach(function (r) { names[r.v[0]] = r.v[1]; });
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var out = [];
  rem.rows.forEach(function (r) {
    var m = String(r.v[2]).match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (!m || String(r.v[5] || '').trim()) return; // 已完成的不再提醒
    var days = Math.round((new Date(+m[1], m[2] - 1, +m[3]) - today) / 86400000);
    var lead = parseInt(r.v[3], 10); if (isNaN(lead)) lead = 14;
    if (days <= lead) out.push({ code: r.v[0], name: names[r.v[0]] || '', item: r.v[1], date: r.v[2], days: days, note: r.v[4] });
  });
  out.sort(function (a, b) { return a.days - b.days; });
  return out;
}
function rocD_(s) { var m = String(s).match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/); return m ? '民國' + (m[1] - 1911) + '年' + (+m[2]) + '月' + (+m[3]) + '日' : s; }
function checkReminders() { // 每天由觸發條件執行
  var l = dueList_().filter(function (x) {
    if (x.item === '國稅局停業（到期需展延）') return x.days === 7; // 停業提醒：只在剛好剩 7 天那天寄一次
    if (/^基金會/.test(x.item)) return [60, 30, 14, 7, 0].indexOf(x.days) > -1 || (x.days < 0 && (-x.days) % 7 === 0); // 基金會：剩 60/30/14/7/0 天各寄一次，逾期每週寄一次
    return true;
  });
  if (!l.length) return 0;
  var body = l.map(function (x) {
    var t = x.days < 0 ? '【已逾期 ' + (-x.days) + ' 天】' : x.days === 0 ? '【今天到期】' : '【' + x.days + ' 天後到期】';
    return t + ' ' + rocD_(x.date) + ' ' + x.name + '（' + x.code + '）' + x.item + (x.note ? ' － ' + x.note : '');
  }).join('\n');
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), '客戶提醒：' + l.length + ' 項即將到期或已逾期', body);
  return l.length;
}
function sendTestReminder() { return checkReminders(); }
function authorizeMail() { // 手動執行一次，用來授權「寄信」權限，並寄一封測試信給自己
  var me = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail(me, '授權測試', '寄信權限已授權，可以刪除這封信。');
  return me;
}
function enableDailyReminder() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'checkReminders') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('checkReminders').timeBased().everyDays(1).atHour(8).create();
  try { CacheService.getScriptCache().remove('remOn'); } catch (e) {}
  return true;
}
function reminderStatus() {
  var c = cget_('remOn');
  if (c) return c === '1';
  var on = reminderStatus_();
  try { CacheService.getScriptCache().put('remOn', on ? '1' : '0', 300); } catch (e) {}
  return on;
}
function reminderStatus_() {
  return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'checkReminders'; });
}

// ===== 申報進度：自動判斷要顯示哪一年度、哪些欄位已到期 =====
function progSpec_() {
  var now = new Date(), y0 = now.getFullYear(), m0 = now.getMonth() + 1;
  var wy = m0 >= 3 ? y0 : y0 - 1;   // 營業稅：看目前進行中的那一年（1、2 月還在處理去年最後一期）
  var py = y0 - 1;                  // 扣繳/二代健保（隔年 1 月）、營所稅（隔年 5 月）處理的都是上一年度
  var spec = [];
  PER.forEach(function (p, k) {
    spec.push({ h: '營業稅 ' + p + '月', lab: p + '月', g: '營業稅 ' + wy + ' 年', year: wy, rel: wy < y0 || (2 * k + 2) < m0,
      pkey: wy + '-' + ('0' + (2 * k + 1)).slice(-2) + '~' + ('0' + (2 * k + 2)).slice(-2) + '月' }); // pkey = 收費分頁的期別
  });
  spec.push({ h: '扣繳/二代健保', lab: '', g: '扣繳/二代健保（' + py + ' 年度）', year: py, rel: true });
  spec.push({ h: '營所稅', lab: '', g: '營所稅（' + py + ' 年度）', year: py, rel: m0 >= 5 });
  return spec;
}
function getProgress(f) {
  var t = listTab('申報進度');
  t.spec = progSpec_().map(function (c) { c.i = t.heads.indexOf(c.h); return c; });
  f = f || listTab('收費'); // 營業稅金額的來源是「收費」分頁，這裡只是讀出來顯示
  t.fees = f.rows; t.feeHeads = f.heads;
  return t;
}

// 在申報進度填營業稅金額 → 直接寫進「收費」分頁該客戶、該期的「營業稅稅款」
function saveTaxCore_(code, period, amount) {
  var s = T_('收費');
  ensureHeader_(s, '自繳');
  var n = ncol_(s), last = s.getLastRow();
  var heads = s.getRange(1, 1, 1, n).getDisplayValues()[0], ti = heads.indexOf('營業稅稅款');
  if (ti < 0) throw new Error('收費分頁找不到「營業稅稅款」欄');
  var r = 0;
  if (last > 1) s.getRange(2, 1, last - 1, 2).getDisplayValues().forEach(function (x, i) {
    if (!r && String(x[0]).trim() === String(code).trim() && x[1] === period) r = i + 2;
  });
  var old = r ? s.getRange(r, 1, 1, n).getDisplayValues()[0] : null;
  var out = old ? old.slice() : pad_([code, period], n);
  out[ti] = String(amount == null ? '' : amount).trim();
  if (!r && !out[ti]) return null;
  if (!r) r = last + 1;
  var rg = s.getRange(r, 1, 1, n);
  rg.setNumberFormat('@');
  rg.setValues([out]);
  log_(diff_('收費', code, heads, old, out, 2).map(function (x) { x[2] = period + ' ' + x[2]; return x; }));
  return { row: r, v: out };
}
function saveTax(code, period, amount) { saveTaxCore_(code, period, amount); return getProgress(); }
function saveTaxLite(code, period, amount) { return saveTaxCore_(code, period, amount); }

// ===== 歡迎畫面摘要 =====
function summaryFrom_(cust, p, f, rem) {
  var by = {};
  p.rows.forEach(function (r) { by[r.v[0] + '|' + r.v[1]] = r.v; });
  var pend = 0;
  cust.forEach(function (c) {
    var bad = p.spec.some(function (x) {
      var r = by[c.v[0] + '|' + x.year];
      return x.rel && x.i >= 0 && !(r && r[x.i]);
    });
    if (bad) pend++;
  });
  var unpaid = 0, cnt = 0, si = f.heads.indexOf('自繳');
  f.rows.forEach(function (r) {
    var tax = (si > -1 && r.v[si]) ? 0 : (parseFloat(String(r.v[2]).replace(/,/g, '')) || 0); // 自繳不計營業稅稅款
    var a = tax + (parseFloat(String(r.v[3]).replace(/,/g, '')) || 0);
    if (a > 0 && !r.v[4]) { unpaid += a; cnt++; }
  });
  var due = dueFrom_(cust, rem);
  return { customers: cust.length, period: '', pending: pend, unpaid: unpaid, unpaidCnt: cnt, due: due.slice(0, 5), dueCnt: due.length, reminderOn: reminderStatus() };
}
function getSummary(period) {
  var c = getAll(), f = listTab('收費');
  return summaryFrom_(c.rows, getProgress(f), f, listTab('提醒'));
}
// 一次把網頁需要的資料全部讀回來（每張工作表只讀一次）
function getBundle() {
  migrateSuspend_();
  var c = getAll(), f = listTab('收費'), r = listTab('提醒'), p = getProgress(f);
  return { cust: c, prog: p, fee: f, rem: r, sum: summaryFrom_(c.rows, p, f, r) };
}

// ===== 股東出資比例自動計算：比例 = 出資額 ÷ 資本額（沒填資本額就用股東出資額合計）=====
function num_(x) { return parseFloat(String(x || '').replace(/[,%\s]/g, '')) || 0; }
function recalc_(code) {
  var sh = tab_(SSHEET, SHEAD), m = ncol_(sh), last = sh.getLastRow();
  if (last < 2) return;
  var heads = sh.getRange(1, 1, 1, m).getDisplayValues()[0], ai = -1, bi = -1;
  heads.forEach(function (h, i) { if (/出資額/.test(h)) ai = i; if (/比例/.test(h)) bi = i; });
  if (ai < 0 || bi < 0) return;
  var d = tab_(DSHEET, DHEAD), dn = ncol_(d), ci = -1;
  d.getRange(1, 1, 1, dn).getDisplayValues()[0].forEach(function (h, i) { if (/資本額/.test(h)) ci = i; });
  var dr = findRow_(d, code), cap = (dr && ci >= 0) ? num_(d.getRange(dr, ci + 1).getDisplayValue()) : 0;
  var mine = [], sum = 0;
  sh.getRange(2, 1, last - 1, m).getDisplayValues().forEach(function (r, i) {
    if (String(r[0]).trim() === String(code).trim()) { var a = num_(r[ai]); sum += a; mine.push({ row: i + 2, a: a, old: r[bi] }); }
  });
  var den = cap > 0 ? cap : sum;
  mine.forEach(function (x) {
    var t = den > 0 ? (Math.round(x.a / den * 10000) / 100) + '%' : '';
    if (t !== x.old) sh.getRange(x.row, bi + 1).setNumberFormat('@').setValue(t);
  });
}

// ===== 請款設定（事務所抬頭、匯款資訊）=====
var SETKEYS = ['事務所名稱','統一編號','電話','地址','匯款銀行','匯款帳號','戶名','請款備註','受託人姓名','受託人地址','受託人身分證','受託人電話','代收人地址','受託人EMAIL'];
function settingsSheet_() {
  var s = ss_().getSheetByName('設定');
  if (!s) {
    s = tab_('設定', ['項目', '內容']);
    s.getRange(2, 1, SETKEYS.length, 1).setValues(SETKEYS.map(function (k) { return [k]; }));
  }
  return s;
}
function getSettings() {
  var s = settingsSheet_(), last = s.getLastRow(), o = {};
  if (last > 1) s.getRange(2, 1, last - 1, 2).getDisplayValues().forEach(function (r) { o[r[0]] = r[1]; });
  return o;
}
function saveSettings(o) {
  var s = settingsSheet_();
  s.getRange(2, 1, SETKEYS.length, 2).setNumberFormat('@').setValues(SETKEYS.map(function (k) { return [k, String(o[k] || '')]; }));
  log_([['修改設定', '', '請款設定', '', '']]); // 不記錄內容
  return getSettings();
}

// ===== 401/403 申報書匯入：寫入收費的營業稅稅款（自繳也照寫），並可順便標記申報完成 =====
function mergeNote_(old, note) {
  var base = String(old || '').replace(/；?本期留抵 [\d,]+ 元/, '').replace(/^；/, '');
  return note ? (base ? base + '；' + note : note) : base;
}
function markTaxDone_(code, period) {
  var m = String(period).match(/^(\d{4})-(\d{2})~(\d{2})月$/);
  if (!m) return;
  var k = (parseInt(m[2], 10) - 1) / 2;
  if (k % 1) return;
  var s = T_('申報進度'), n = ncol_(s), heads = s.getRange(1, 1, 1, n).getDisplayValues()[0];
  var ci = heads.indexOf('營業稅 ' + PER[k] + '月');
  if (ci < 0) return;
  var last = s.getLastRow(), r = 0;
  if (last > 1) s.getRange(2, 1, last - 1, 2).getDisplayValues().forEach(function (x, i) {
    if (!r && String(x[0]).trim() === String(code).trim() && x[1] === m[1]) r = i + 2;
  });
  var old = r ? s.getRange(r, 1, 1, n).getDisplayValues()[0] : null;
  if (old && old[ci]) return;
  var out = old ? old.slice() : pad_([code, m[1]], n);
  out[ci] = '✔';
  if (!r) r = last + 1;
  var rg = s.getRange(r, 1, 1, n);
  rg.setNumberFormat('@');
  rg.setValues([out]);
  log_([['申報進度', code, m[1] + ' ' + heads[ci], '', '✔']]);
}
function applyTaxBatch(items) {
  var s = T_('收費');
  ensureHeader_(s, '自繳');
  var n = ncol_(s), heads = s.getRange(1, 1, 1, n).getDisplayValues()[0];
  var ti = heads.indexOf('營業稅稅款'), ni = heads.indexOf('備註');
  if (ti < 0) throw new Error('收費分頁找不到「營業稅稅款」欄');
  var last = s.getLastRow(), rows = last > 1 ? s.getRange(2, 1, last - 1, n).getDisplayValues() : [];
  var logs = [];
  items.forEach(function (it) {
    var idx = -1;
    rows.forEach(function (r, i) { if (idx < 0 && String(r[0]).trim() === String(it.code).trim() && r[1] === it.period) idx = i; });
    var old = idx >= 0 ? rows[idx].slice() : null;
    var out = old ? old.slice() : pad_([it.code, it.period], n);
    out[ti] = String(it.tax || '');
    if (ni > -1) out[ni] = mergeNote_(out[ni], it.note);
    if (idx < 0) { rows.push(out); idx = rows.length - 1; } else rows[idx] = out;
    var rg = s.getRange(idx + 2, 1, 1, n);
    rg.setNumberFormat('@');
    rg.setValues([out]);
    diff_('匯入申報書', it.code, heads, old, out, 2).forEach(function (x) { x[2] = it.period + ' ' + x[2]; logs.push(x); });
    if (it.mark) markTaxDone_(it.code, it.period);
  });
  log_(logs);
  return getProgress();
}

// ===== 工商案件：範本（每種案件類型需要哪些文件）→ 案件 → 案件的文件清單 =====
function getCaseBundle() {
  return { c: listTab('工商案件'), k: listTab('工商清單'), t: listTab('工商範本') };
}
// 建立案件：可一次選多個案件類型。產生案件編號，並把各類型的範本項目複製成這個案件的文件清單
function shortT_(t) { return String(t).replace(/^(股份|有限|法人|基金會|獨資|合夥|社團|協會)｜/, ''); }
function createCase(code, types, note) {
  var list = (Object.prototype.toString.call(types) === '[object Array]' ? types : String(types).split(/[,，、]/)).map(function (x) { return String(x).trim(); }).filter(Boolean);
  var cs = T_('工商案件'), ck = T_('工商清單'), tp = listTab('工商範本');
  var d0 = new Date(), day = (Number(Utilities.formatDate(d0, TZ, 'yyyy')) - 1911) + Utilities.formatDate(d0, TZ, 'MMdd'), n = 1, last = cs.getLastRow(); // 案件編號用民國年
  if (last > 1) cs.getRange(2, 1, last - 1, 1).getDisplayValues().forEach(function (r) { if (String(r[0]).indexOf(day) === 0) n++; });
  var id = day + '-' + ('0' + n).slice(-2), nc = ncol_(cs), multi = list.length > 1;
  var label = list.map(shortT_).join('、');
  var row = pad_([id, code, label, '準備文件中', Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), '', '', '', note || ''], nc);
  var rg = cs.getRange(cs.getLastRow() + 1, 1, 1, nc);
  rg.setNumberFormat('@');
  rg.setValues([row]);
  var nk = ncol_(ck), out = [], seen = {};
  var merge = multi; // 同時辦多項：相同名稱的文件只列一次（說明不同時分項標註）
  if (merge) {
    var byName = {}, order = [];
    list.forEach(function (type) {
      var sh = shortT_(type);
      tp.rows.filter(function (r) { return r.v[0] === type; }).forEach(function (r) {
        var nm = r.v[1], g = byName[nm];
        if (!g) { g = byName[nm] = { nm: nm, link: r.v[4], step: r.v[5] || '', who: r.v[2], ds: [] }; order.push(g); }
        g.ds.push({ sh: sh, d: r.v[3] || '' });
      });
    });
    order.forEach(function (g) {
      var uniq = {}, ds = g.ds.filter(function (x) { return x.d && !uniq[x.d] && (uniq[x.d] = 1); }), txt;
      if (ds.length <= 1) txt = ds.length ? ds[0].d : '';
      else txt = ds.map(function (x) { return '【' + g.ds.filter(function (y) { return y.d === x.d; }).map(function (y) { return y.sh; }).join('、') + '】' + x.d; }).join('\n');
      out.push(pad_([id, g.nm, '', [g.who, txt].filter(Boolean).join('：'), g.link, g.step], nk));
    });
  } else list.forEach(function (type) {
    var sh = shortT_(type).replace(/^變更登記-/, '');
    tp.rows.filter(function (r) { return r.v[0] === type; }).forEach(function (r) {
      var nm = r.v[1];
      if (seen[nm]) nm = nm + '（' + sh + (seen[nm] > 1 ? seen[nm] : '') + '）';
      seen[r.v[1]] = (seen[r.v[1]] || 0) + 1;
      var st = multi ? '【' + sh + '】' + (r.v[5] || '') : r.v[5];
      out.push(pad_([id, nm, '', [r.v[2], r.v[3]].filter(Boolean).join('：'), r.v[4], st], nk));
    });
  });
  if (out.length) {
    var rg2 = ck.getRange(ck.getLastRow() + 1, 1, out.length, nk);
    rg2.setNumberFormat('@');
    rg2.setValues(out);
  }
  log_([['新增工商案件', code, label, '', id + '（' + out.length + ' 項文件）']]);
  var bd = getCaseBundle();
  bd.id = id;
  return bd;
}
function deleteCase(id) {
  var ck = T_('工商清單'), cs = T_('工商案件'), i, n = 0, lk = ck.getLastRow(), lc = cs.getLastRow();
  if (lk > 1) {
    var ids = ck.getRange(2, 1, lk - 1, 1).getDisplayValues();
    for (i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) { ck.deleteRow(i + 2); n++; }
  }
  if (lc > 1) {
    var cid = cs.getRange(2, 1, lc - 1, 1).getDisplayValues();
    for (i = cid.length - 1; i >= 0; i--) if (String(cid[i][0]) === String(id)) { cs.deleteRow(i + 2); break; }
  }
  log_([['刪除工商案件', '', id, '', n + ' 項文件']]);
  return getCaseBundle();
}
// 加入內建範本（依步驟分組）：設立登記 + 股份有限公司各種變更登記（整理自臺北市公司登記主題網「應備文件」頁面）。
// 已經有的類型不會重複加入。實際要備哪些文件，請依個案和主管機關最新規定，在「範本」頁面增刪修改
var U_ = 'https://tcooc-co.gov.taipei/cp.aspx?n=';
var F_APP = '公司變更登記申請書|正本1份', F_TAB = '變更登記表|2份；打字或電腦以黑色列印清楚，數字用阿拉伯數字，不得折疊、挖補、浮貼或塗改';
var FEE_ = 'NT$1,000；以網路方式申請每件減收 300 元';
var CHAR_ = '章程影本|非閉鎖／閉鎖擇一', MIN_ = '股東會議事錄影本|須載明常會或臨時會', BRD_ = '董事會議事錄（或董事同意書）影本';
var KID_ = '本案營業項目含 F209060（文教、樂器、育樂用品零售業）：須附「自助選物販賣事業（夾娃娃機）聲明書」1 紙', PRE_ = '新增營業項目或變更所在地：須先辦理「營業場所預先查詢」，並附符合土地使用分區與建築管理規定的查詢結果';
// [類型, 官網網址尾段, 表單（null＝申請書＋變更登記表）, 附繳文件, 規費, 其他注意事項]
var SEEDQ_ = [
  ['變更登記-名稱變更', '4D3037250836E5CE&s=C0A2AFE387D32641', null, [CHAR_, MIN_], FEE_, []],
  ['變更登記-修正章程', '4AF6E8B2C09D5D7E&s=A1EC904500DFE504', null, [CHAR_, MIN_], FEE_, []],
  ['變更登記-所營事業', 'B039E9E93680B91F&s=F39B35B59A5FD07E', null, [CHAR_, MIN_], FEE_, [KID_, PRE_, '新增「休閒活動場館業」：依臺北市休閒活動場館業營業場所登記審查作業要點辦理']],
  ['變更登記-變更地址', '62EE6D3C096AAC2F&s=D96B376406F0F252', null, ['章程影本|非閉鎖／閉鎖擇一；同縣市遷址免附', MIN_, BRD_, '建物所有權人同意書影本及所有權證明文件影本|同意書須載明同意提供使用的公司名稱；建物為公司自有或附租賃契約影本者，免附同意書'], FEE_, [KID_, PRE_]],
  ['變更登記-改選董監事', '680D56179CF450B1&s=868E9610F05AD832', null, [MIN_, BRD_, '董事、監察人及董事長願任同意書', '董監事資格及身分證明文件影本'], 'NT$1,000', []],
  ['變更登記-補選董監事', 'ECA792C73340CB1D&s=CAA11AD976FE64B3', null, [MIN_, BRD_ + '|董事長、副董事長、常務董事不變者免附', '新任董事、監察人及董事長願任同意書影本', '新任董事及監察人資格及身分證明文件影本|曾檢送且身分資料無變更者免附'], 'NT$1,000', []],
  ['變更登記-董監事解任', '2C48544C11A1865D&s=63429AC2DF15C012', null, ['股東會議事錄影本|經股東會解任者檢附；須載明常會或臨時會', '辭（解）任證明文件影本|死亡者免附'], 'NT$1,000', []],
  ['變更登記-法人股東改派代表人', '78B96106C63BEB67&s=E64D1AA06CEEE50D', null, ['新任董事、監察人及董事長願任同意書影本', '新任董事及監察人資格及身分證明文件影本|曾檢送且身分資料無變更者免附'], 'NT$1,000', []],
  ['變更登記-董監事姓名地址變更', '7BF2F52A639FB6FB&s=04466BE73DAFAC54', null, ['董監事、臨時管理人、重整人、重整監督人資格及身分證明文件影本'], FEE_, []],
  ['變更登記-改選董事長', '4A0B3CB641F1B952&s=9FE490D47FF44915', null, ['股東會議事錄影本|須載明常會或臨時會；原已擔任董事者免附', '董事會議事錄（或董事同意書）影本', '董監事或其他負責人身分證明文件影本|已擔任董事者免附', '董監事願任同意書影本|已擔任董事者免附；董事長另須加附董事長願任同意書影本'], FEE_, []],
  ['董事監察人持股變動報備', '8DE3FC7C6AF0B9AB&s=8303B89B5850C7DE', ['股份有限公司董事、監察人持股變動報備申請書|正本1份', F_TAB], [], '官網未列規費', []],
  ['經理人委任登記', 'F9D94F49A90E16B0&s=FC6ADCD4F13F1DB8', null, [BRD_.replace('（或董事同意書）', '或董事同意書'), '經理人資格及身分證明文件影本|先前已檢送且身分資料未變更者免附'], FEE_, []],
  ['經理人解任登記', 'B7EF1ECB267ED397&s=B82F7C1F8E070164', null, ['董事會議事錄或董事同意書影本|經董事會解任者檢附', '辭（解）任證明文件影本|辭職者檢附；死亡者免附'], FEE_, []],
  ['經理人姓名地址變更登記', 'EF98CD818087D2F7&s=E6B9EB1853778A85', null, ['經理人身分證明文件影本'], FEE_, []],
  ['增資變更登記', '7F0B91E5726F0626&s=678286DE2E5D23B1', ['公司增資變更登記申請書|正本1份', F_TAB], ['章程影本|不涉及修章者免附；非閉鎖／閉鎖擇一', '股東會議事錄影本|不涉及修章者免附；須載明常會或臨時會', BRD_, '會計師資本額查核報告書'], '依實收資本額，每新臺幣 4,000 元計 1 元；僅發行新股或未達 1,000 元者以 1,000 元計；網路申請減收 300 元', []],
  ['減資變更登記', 'E9D7B859DFEC212A&s=A5C08AF88D116F67', null, ['章程影本|不涉及修章者免附；非閉鎖／閉鎖擇一', '股東會議事錄影本|須載明常會或臨時會', '董事會議事錄或董事同意書影本', '會計師資本額查核報告書及其附件'], FEE_.replace('NT$1,000；以網路方式申請每件減收 300 元', 'NT$1,000；網路申請每件減收 300 元'), []],
  ['停業登記', 'D9A90E131DB9261A&s=E5DE37F08F041B4E', ['公司延展開業、停業、復業登記申請書|正本1份'], ['董事會議事錄（或董事同意書）影本|二擇一'], '官網未列規費', []],
  ['復業登記', '6556F476BBF89B4F&s=C829F9B881F9123A', ['公司延展開業、停業、復業登記申請書|正本1份'], ['董事會議事錄或董事同意書影本'], '官網未列規費', [KID_, '復業登記：依臺北市休閒活動場館業營業場所登記審查作業要點辦理（休閒活動場館業）']],
  ['延展開業登記', '6E49251C56440DC3&s=D9BD53784B73F2A1', ['公司延展開業、停業、復業登記申請書|正本1份'], [], '官網未列規費', []],
  ['解散登記', '3BBDF49CB6D73AFB&s=2217E36D9F517F66', ['公司解散登記申請書|正本1份', F_TAB], [MIN_], '官網未列規費', []],
  ['所在地門牌整編', 'C245944BD629C4DA&s=F6978C199639CA57', ['公司所在地門牌整編申請書|正本1份'], [], '官網未列規費', []],
  ['印鑑變更核備', 'F59729F554E86F3B', ['公司及負責人印鑑變更報備申請書件（股份）|官網提供 odt／pdf 下載'], [], '官網未列規費', []]
];
// ===== 有限公司（整理自臺北市公司登記主題網「有限公司登記」各項應備文件）=====
var AGR_ = '股東同意書影本', LIM_ = '股東為無行為能力人：由法定代理人出具同意書；限制行為能力人：同意書須經法定代理人允許';
var FEEC_ = '依實收資本額，每新臺幣 4,000 元計 1 元；未達 1,000 元者以 1,000 元計；網路申請每件減收 300 元';
var SEEDL_ = [
  ['變更登記-名稱變更', '91943BF35DEF618C&s=A4D4DAF69F100699', null, ['章程影本', AGR_], FEE_, []],
  ['變更登記-修正章程', 'EE99D3E31067801A&s=D77EF62CDA332908', null, ['章程影本', AGR_], FEE_, [PRE_]],
  ['變更登記-所營事業', 'A9C8E84DA0F28E44&s=97FDB2CB0EE0A32F', null, ['章程影本', AGR_], FEE_, [KID_, PRE_, '新增「休閒活動場館業」：依臺北市休閒活動場館業營業場所登記審查作業要點辦理']],
  ['變更登記-股東出資轉讓／改推董事', '5A63D90910D8AF0A&s=D419A527063CFA5E', null, ['章程影本|僅改推董事而不需修章者免附', '股東同意書影本、董事同意書影本|無董事長者免附董事同意書', '董事願任同意書影本|董事已在股東同意書中同意者免附', '股東資格及身分證明文件影本|曾檢送且身分資料未變更者免附；股東為本國公司或經認許的外國公司者免附', '董事或其他負責人資格及身分證明文件影本|曾檢送且資料未變更者免附；改推董事及董事長時另附原負責人身分證影本'], 'NT$1,000', ['併案辦理股東出資轉讓、改推董事、修正章程，或併辦公司名稱／印鑑變更報備：股東同意書須加蓋原負責人備查印鑑；印鑑遺失者，附原負責人簽名或蓋章的切結書正本']],
  ['變更登記-變更地址', '4AA3AF59A88B94D6&s=FDE7CBC6C4F5A4BA', null, ['章程影本|未涉及修章者免附', '股東同意書影本|同一縣市且已附董事同意書者免附；不同縣市須修正章程，附全體股東同意書影本', '董事同意書影本|同一縣市且已附股東同意書者免附', '建物所有權人同意書影本及所有權證明文件影本|同意書須載明同意提供使用的公司名稱；建物為公司自有或附租賃契約影本者，免附同意書'], FEE_, [KID_, PRE_, '申請遷址、復業或新增「休閒活動場館業」：依臺北市休閒活動場館業營業場所登記審查作業要點辦理']],
  ['經理人委任登記', 'A5115721FEC1812F&s=70FA2CC770F4CBAF', null, [AGR_, '經理人資格及身分證明文件影本|先前已檢送且身分資料未變更者免附'], FEE_, []],
  ['經理人解任登記', '273D22B93D05F87D&s=9654C92466D7009A', null, [AGR_ + '|已附辭職證明文件影本者免附', '辭職證明文件影本|辭職者檢附'], FEE_, []],
  ['經理人姓名地址變更登記', '3E6EDBF81AB88014&s=0C2FA7A5FCFF5C8B', null, ['經理人身分證明文件影本'], FEE_, []],
  ['增資變更登記', 'F405CD7A4FA69267&s=E92FA1B93E61467C', ['公司增資變更登記申請書|正本1份', F_TAB], ['章程影本', AGR_, '會計師資本額查核報告書', '股東資格及身分證明文件影本|新增股東需附；股東為本國公司或已登記外國公司者免附'], FEEC_, []],
  ['減資變更登記', 'c52aef574c67ba6d&s=B924D321BAF08090', null, ['章程影本', AGR_, '會計師資本額查核報告書'], FEE_, []],
  ['停業登記', '6932AE0BCC3CF961&s=42B717B0B01BEB50', ['公司延展開業、停業、復業登記申請書|正本1份'], [], '官網未列規費', []],
  ['復業登記', '74C2D3FB77EF523D&s=7C2252A23BEFCCD1', ['公司延展開業、停業、復業登記申請書|正本1份'], [], '官網未列規費', [KID_, '復業登記：依臺北市休閒活動場館業營業場所登記審查作業要點辦理（休閒活動場館業）']],
  ['延展開業登記', 'D90CE844095989F8&s=8BF5F4586411C5D7', ['公司延展開業、停業、復業登記申請書|正本1份'], [], '官網未列規費', []],
  ['解散登記', 'AD1BACB462B6459A&s=1CAF55556BEAFE26', ['公司解散登記申請書|正本1份', F_TAB], [AGR_], '官網未列規費', []],
  ['變更組織為股份有限公司', '65A8B58A64D3B7C3&s=0414078288CA3D49', ['公司變更組織申請書|正本1份', '股份有限公司變更登記表|2份；打字或電腦以黑色列印清楚，數字用阿拉伯數字，不得折疊、挖補、浮貼或塗改'], ['章程影本', '股東同意書影本、董事同意書影本|無董事長者免附董事同意書', '董事願任同意書影本|董事已在股東同意書中同意者免附', '建物所有權人同意書影本及所有權證明文件影本|公司自有建物或已附租賃契約影本者，免附同意書', '會計師資本額查核報告書', '股東資格及身分證明文件影本|股東為本國公司或已登記外國公司者免附', '董事資格及身分證明文件影本'], FEEC_, [KID_, PRE_]],
  ['所在地門牌整編', '59E6C98BEFF612EB&s=279720F289E15540', ['公司所在地門牌整編申請書|正本1份'], [], '官網未列規費', []],
  ['印鑑變更核備', '', ['公司及負責人印鑑變更報備申請書件（有限）|官網提供 odt／pdf 下載'], [], '官網未列規費', []]
];
// ===== 基金會：董事改選等案件的範本（依使用者提供的實際文件整理）=====
// [類型, [[步驟, 對象, [項目|說明, ...]], ...]]
var FND_ = [
  ['基金會｜董事改選', [
    ['1. 開會前', '基金會', ['確認任期屆滿日與開會日期|任期屆滿前 1 個月系統會提醒；函報主管機關備查要留時間', '董事會開會通知書（寄各董事）|議程：改選董事、推選董事長；若同時提報次年度業務計畫及預算，一併列入', '函報主管機關：開會備查（附開會通知書）|比照以往的函，引用財團法人法第 45 條；以往大約在開會前 2 週發文', '委託書|董事無法出席時備用']],
    ['2. 開會當天', '董事會', ['舊屆最後一次董事會：簽到簿', '舊屆最後一次董事會：會議紀錄', '新屆第一次董事會：簽到簿', '新屆第一次董事會：會議紀錄（推選董事長）', '願任同意書（董事、監察人）|全體合併填列於同一張，各人親自簽名；任期起迄要填', '董事長願任同意書|董事長另外再填一份', '三親等切結書|全體董事（含監察人）簽；抬頭是主管機關', '印鑑對照表|法人圖記加每位董事的簽名式及印鑑；任期起迄、提出日期要填', '董事名冊|學經歷、現職等；身分證、住址等個資不放進本系統']],
    ['3. 送主管機關（各一式四份）', '主管機關', ['送件函：報請改選備查|附件各一式四份，請主管機關核備後退回二份', '附件：法人章程', '附件：新舊兩屆議事錄（含簽到表）', '附件：董事名冊', '附件：願任同意書（董事、董事長）', '附件：三親等切結書、印鑑對照表', '主管機關核備退回二份|記下收回日期與文號（可填在案件的「文號」欄）']],
    ['4. 法院法人變更登記', '法院', ['送件明細封面', '法人登記聲請書（共三頁）', '舊屆議事錄及簽到表（主管機關核備後）', '新屆議事錄及簽到表', '董事長及董事願任同意書', '三親等切結書', '董事名冊', '董事身分證影本', '董事印鑑對照表', '法人章程', '前一屆法人登記證書影本', '委託書', '領回新的法人登記證書']],
    ['5. 辦完後', '基金會', ['更新系統「基金會」資料的屆次與任期|系統會自動重設任期屆滿提醒', '新法人登記證書影本存檔']]
  ]],
  ['基金會｜年度業務計畫及預算（年底）', [
    ['1. 擬定與開會', '基金會', ['擬定隔年度業務計畫及預算書表', '董事會開會通知書|議案：隔年度業務計畫及預算', '簽到簿', '會議紀錄|經董事會通過']],
    ['2. 送主管機關', '主管機關', ['送件函及業務計畫、預算書表|以往做法是另案送核備查', '主管機關回函|記下文號']],
    ['3. 辦完後', '基金會', ['到「提醒」頁，在該項按「已辦」|提醒會順延到明年']]
  ]],
  ['基金會｜年度業務報告及決算（5-6月）', [
    ['1. 編製與開會', '基金會', ['編製上一年度業務報告及決算書表', '董事會開會通知書|議案：上一年度業務報告及決算', '簽到簿', '會議紀錄|經董事會通過']],
    ['2. 送主管機關', '主管機關', ['依主管機關規定送備查|各機關要求不同，請依實際情形，在範本頁修改', '主管機關回函|記下文號']],
    ['3. 辦完後', '基金會', ['到「提醒」頁，在該項按「已辦」|提醒會順延到明年']]
  ]]
];
// 案件類型命名：「股份｜」開頭只給股份有限公司看，「有限｜」開頭只給有限公司看，沒有前綴的（例如設立登記）所有公司都看得到
function seedTemplates() {
  var s = T_('工商範本'); ensureHeader_(s, '步驟');
  var n = ncol_(s), last = s.getLastRow(), have = {};
  if (last > 1) {
    var oldN = {}; SEEDQ_.forEach(function (q) { oldN[q[0]] = 1; });
    var c0 = s.getRange(2, 1, last - 1, 1), vals = c0.getDisplayValues(), ch = false;
    vals.forEach(function (r) { if (oldN[r[0]]) { r[0] = '股份｜' + r[0]; ch = true; } have[r[0]] = 1; });
    if (ch) { c0.setNumberFormat('@'); c0.setValues(vals); }
  }
  var g = '公司登記主管機關', rows = [];
  function add(type, step, d, link) { var p = String(d).split('|'); rows.push(pad_([type, p[0], g, p[1] || '', link || '', step], n)); }
  if (!have['設立登記']) {
    [['1. 主管機關', '公司登記主管機關', ['公司名稱預查核定書', '公司章程、股東同意書 / 董事會議事錄', '身分證明文件影本', '建物所有權人同意書及影本 (或租約)', '會計師資本額查核報告書', '土地使用分區預查核定書', '設立登記表 (2份)', '工商憑證申請書']],
     ['2-1. 國稅局 - 營業登記', '國稅局', ['核准公文', '公司章程', '租賃契約書影本', '設立登記表', '營業登記申請書']],
     ['2-2. 國稅局 - 申請購票證', '國稅局', ['負責人簽名 (親筆簽名於領用購票證申請書)', '攜帶國稅局核准公文 前往領取']],
     ['3. 股權登記平台', '股權登記平台', ['登錄公司負責人及主要股東資訊 (CTP 平台)', '確認於設立登記核准後 15 日內完成']],
     ['4. 勞健保設立', '勞保／健保', ['勞保/健保投保單位成立申請書', '負責人身分證影本', '公司核准函及登記表影本']],
     ['5. 電子發票平台', '電子發票平台', ['申請電子發票字軌號碼', '電子發票平台(大平台)帳號註冊']],
     ['6. 食品業者登錄', '食品業者登錄平台', ['非登不可 (食品業者登錄平台) 帳號申請', '輸入業者基本資料與營業項目']]
    ].forEach(function (st) { st[2].forEach(function (d) { rows.push(pad_(['設立登記', d, st[1], '', '', st[0]], n)); }); });
  }
  [['股份｜', SEEDQ_], ['有限｜', SEEDL_]].forEach(function (grp) {
    grp[1].forEach(function (q) {
      var ty = grp[0] + q[0];
      if (have[ty]) return;
      var link = q[1] ? U_ + q[1] : '', forms = q[2] || [F_APP, F_TAB], notes = q[5];
      if (grp[0] === '有限｜' && q[3].join().indexOf('股東') > -1) notes = notes.concat([LIM_]);
      forms.forEach(function (d) { add(ty, '1. 申請書表', d); });
      q[3].concat(['其他文件影本|依個案需要']).forEach(function (d) { add(ty, '2. 附繳文件', d); });
      add(ty, '3. 規費與注意事項', '規費|' + q[4]);
      notes.forEach(function (d) { add(ty, '3. 規費與注意事項', d); });
      add(ty, '3. 規費與注意事項', '委託會計師或律師代理|加附委託書 1 份');
      add(ty, '3. 規費與注意事項', '依法應先經主管機關許可者|附許可文件影本，無則免送');
      if (link) add(ty, '3. 規費與注意事項', '官網說明（臺北市公司登記主題網）|本範本整理自官網「應備文件」，以官網最新公告為準', link);
    });
  });
  FND_.forEach(function (q) {
    if (have[q[0]]) return;
    q[1].forEach(function (st) { st[2].forEach(function (d) { var p = String(d).split('|'); rows.push(pad_([q[0], p[0], st[1], p[1] || '', '', st[0]], n)); }); });
  });
  if (!rows.length) return getCaseBundle();
  var rg = s.getRange(last + 1, 1, rows.length, n);
  rg.setNumberFormat('@');
  rg.setValues(rows);
  log_([['加入內建範本', '', '工商範本', '', rows.length + ' 項']]);
  return getCaseBundle();
}

// ===== 每月未收款彙整（寄 Email 給自己；沒有未收款就不寄）=====
function unpaidList_() {
  var c = getAll(), f = listTab('收費'), si = f.heads.indexOf('自繳'), ni = f.heads.indexOf('備註');
  var names = {}, order = {};
  c.rows.forEach(function (r, i) { names[r.v[0]] = r.v[1]; order[r.v[0]] = i; });
  var by = {}, codes = [];
  f.rows.forEach(function (r) {
    var tax = (si > -1 && r.v[si]) ? 0 : (parseFloat(String(r.v[2]).replace(/,/g, '')) || 0);
    var a = tax + (parseFloat(String(r.v[3]).replace(/,/g, '')) || 0);
    if (!(a > 0) || r.v[4]) return;
    var k = r.v[0];
    if (!by[k]) { by[k] = []; codes.push(k); }
    by[k].push({ period: r.v[1], amt: a, note: ni > -1 ? r.v[ni] : '' });
  });
  codes.sort(function (a, b) { return (order[a] == null ? 9999 : order[a]) - (order[b] == null ? 9999 : order[b]); });
  return codes.map(function (k) {
    var tot = by[k].reduce(function (s, x) { return s + x.amt; }, 0);
    return { code: k, name: names[k] || '', items: by[k], total: tot };
  });
}
function money_(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }
function monthlyUnpaid() { // 每月 1 號由觸發條件執行
  var l = unpaidList_();
  if (!l.length) return 0;
  var all = l.reduce(function (s, x) { return s + x.total; }, 0), n = 0;
  var body = l.map(function (x) {
    n += x.items.length;
    return x.name + '（' + x.code + '）　小計 ' + money_(x.total) + ' 元\n' + x.items.map(function (i) {
      return '　　' + i.period + '　' + money_(i.amt) + ' 元' + (i.note ? '　' + i.note : '');
    }).join('\n');
  }).join('\n\n');
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), '未收款彙整：' + l.length + ' 家客戶，共 ' + money_(all) + ' 元',
    '截至 ' + rocD_(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')) + '，尚未收款 ' + n + ' 筆：\n\n' + body + '\n\n合計 ' + money_(all) + ' 元');
  return l.length;
}

// 安裝每月 1 號早上 9 點寄未收款的觸發條件（備份改由 enableDailyBackup 負責）
function enableMonthlyUnpaid() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'monthlyUnpaid') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('monthlyUnpaid').timeBased().onMonthDay(1).atHour(9).create();
  return true;
}

// ===== 基金會資料（主管機關、屆次、任期、董事監察人名單）＋ 自動建立提醒 =====
var FR_TERM = '基金會董事任期屆滿（需改選）', FR_PLAN = '基金會：年底董事會通過隔年度業務計畫及預算', FR_ACT = '基金會：5-6月董事會通過上年度業務報告及決算';
function nextMD_(m, d) {
  var t = new Date(); t.setHours(0, 0, 0, 0);
  var y = t.getFullYear(); if (new Date(y, m - 1, d) < t) y++;
  return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
}
function getFoundation() { return { f: listTab('基金會'), r: listTab('基金會名單') }; }
function syncFoundationRem_(code, end) {
  var t = listTab('提醒'), have = {};
  t.rows.forEach(function (r) { if (r.v[0] === code) have[r.v[1]] = r; });
  function up(item, date, lead, note, force) {
    var r = have[item];
    if (r) { if (force && date && r.v[2] !== date) { var v = r.v.slice(); v[2] = date; v[5] = ''; saveTabRowCore_('提醒', r.row, v); } return; }
    if (!date) return;
    saveTabRowCore_('提醒', 0, [code, item, date, String(lead), note]);
  }
  up(FR_TERM, end, 30, '由「基金會」資料自動建立；改選完成後，到「工商案件→基金會」更新任期，提醒日期會跟著改', true);
  up(FR_PLAN, nextMD_(12, 31), 60, '自動建立；辦完在這裡按「已辦」，會順延到明年', false);
  up(FR_ACT, nextMD_(6, 30), 60, '自動建立；辦完在這裡按「已辦」，會順延到明年', false);
}
function saveFoundation(code, rec, roster) {
  code = String(code || '').trim();
  if (!code) throw new Error('請填客戶代號');
  var t = listTab('基金會'), ex = null;
  t.rows.forEach(function (r) { if (r.v[0] === code) ex = r; });
  saveTabRowCore_('基金會', ex ? ex.row : 0, [code].concat(rec));
  var s = T_('基金會名單'), nc = ncol_(s), last = s.getLastRow(), i;
  if (last > 1) {
    var ids = s.getRange(2, 1, last - 1, 1).getDisplayValues();
    for (i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === code) s.deleteRow(i + 2);
  }
  var rows = (roster || []).filter(function (r) { return String(r[1] || '').trim(); }).map(function (r) {
    return pad_([code, String(r[0] || '').trim(), String(r[1]).trim(), String(r[2] || '').trim()], nc);
  });
  if (rows.length) {
    var rg = s.getRange(s.getLastRow() + 1, 1, rows.length, nc);
    rg.setNumberFormat('@');
    rg.setValues(rows);
  }
  log_([['基金會名單', code, '董事監察人名單', '', rows.length + ' 人']]);
  syncFoundationRem_(code, String(rec[3] || ''));
  return { f: listTab('基金會'), r: listTab('基金會名單'), rem: listTab('提醒') };
}
function deleteFoundation(code) {
  code = String(code || '').trim();
  var s = T_('基金會'), n = s.getLastRow(), i;
  if (n > 1) { var a = s.getRange(2, 1, n - 1, 1).getDisplayValues(); for (i = a.length - 1; i >= 0; i--) if (String(a[i][0]) === code) s.deleteRow(i + 2); }
  var r = T_('基金會名單'); n = r.getLastRow();
  if (n > 1) { var b = r.getRange(2, 1, n - 1, 1).getDisplayValues(); for (i = b.length - 1; i >= 0; i--) if (String(b[i][0]) === code) r.deleteRow(i + 2); }
  var m = T_('提醒'); n = m.getLastRow();
  if (n > 1) { var c = m.getRange(2, 1, n - 1, 2).getDisplayValues(); for (i = c.length - 1; i >= 0; i--) if (String(c[i][0]) === code && /^基金會/.test(c[i][1])) m.deleteRow(i + 2); }
  log_([['刪除基金會資料', code, '', '', '']]);
  return { f: listTab('基金會'), r: listTab('基金會名單'), rem: listTab('提醒') };
}


// ===== 寄請款單／收據（PDF 附件）=====
// 只有按「寄出」才會寄；收件人由使用者在畫面上確認，並自動副本給自己
var PDF_CSS_ = '.iqsheet{width:100%;border:2px solid #000}.iqsheet table{width:100%;border-collapse:collapse;table-layout:fixed}.iqsheet td{border:1px solid #000;padding:3px 6px;font-size:13px;height:24px;vertical-align:middle}'
  + '.iqtitle td{border:none;text-align:center;font-size:24px;letter-spacing:12px;padding:8px 0 4px}.iqinfo td{border:none;height:28px}.iqinfo .iqnm{font-size:15px}.iqhd td{background:#eeeeee;text-align:center}'
  + '.iqn{text-align:right}.iqx{text-align:center;width:34px}.iqsub{padding-left:18px}.iqtot td{font-weight:bold}.iqmsg td{border:none;height:22px;font-size:14px}.iqlbl{text-align:center;width:24px;font-size:12px}'
  + '.iqfoot td{border:none;font-size:11px;line-height:1.5}.iqsign{text-align:right}.iqfirm{border-top:1px solid #000;text-align:center;font-size:11px;padding-top:5px}';
function sendDoc(o) {
  var to = String(o.to || '').split(/[,;，；\s]+/).filter(Boolean);
  if (!to.length || to.length > 3) throw new Error('收件人請填 1～3 個 Email');
  to.forEach(function (a) { if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(a)) throw new Error('Email 格式不對：' + a); });
  var html = String(o.html || ''), subject = String(o.subject || '').slice(0, 200), body = String(o.body || '');
  if (!html || html.length > 200000) throw new Error('文件內容是空的或太大');
  if (!subject) throw new Error('主旨不能空白');
  var name = String(o.filename || '文件').replace(/[\\\/:*?"<>|]/g, '').slice(0, 80) || '文件';
  var doc = '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' + PDF_CSS_ + '</style></head><body>' + html + '</body></html>';
  var pdf = HtmlService.createHtmlOutput(doc).getBlob().getAs('application/pdf').setName(name + '.pdf');
  var me = Session.getEffectiveUser().getEmail(), firm = '';
  try { firm = getSettings()['事務所名稱'] || ''; } catch (e) {}
  var opt = { to: to.join(','), subject: subject, body: body, attachments: [pdf] };
  if (firm) opt.name = firm;
  if (to.map(function (x) { return x.toLowerCase(); }).indexOf(String(me).toLowerCase()) < 0) opt.cc = me;
  MailApp.sendEmail(opt);
  log_([['寄出' + (o.kind === 'receipt' ? '收據' : o.kind === 'quote' ? '報價單' : '請款單'), String(o.code || ''), 'Email', '', to.join(',') + '｜' + subject]]);
  return { ok: true, to: to, cc: opt.cc || '' };
}

// ===== 自動備份 =====
// 每天把整份試算表複製一份到雲端硬碟「客戶資料備份」資料夾，只留最近 BK_KEEP 份，更舊的丟垃圾桶（30 天後 Google 自動清）
var BK_KEEP = 14, BK_FOLDER = '客戶資料備份';
function backupNow() {
  var f = DriveApp.getFoldersByName(BK_FOLDER);
  var folder = f.hasNext() ? f.next() : DriveApp.createFolder(BK_FOLDER);
  var ss = ss_();
  var stamp = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmm');
  DriveApp.getFileById(ss.getId()).makeCopy('備份_' + stamp + '_' + ss.getName(), folder);
  var list = [], it = folder.getFiles();
  while (it.hasNext()) { var x = it.next(); if (x.getName().indexOf('備份_') === 0) list.push(x); }
  list.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  for (var i = BK_KEEP; i < list.length; i++) list[i].setTrashed(true);
  return '已備份，資料夾內保留 ' + Math.min(list.length, BK_KEEP) + ' 份';
}
// 在編輯器選這個函式按執行一次：授權雲端硬碟＋設定每天凌晨 3 點自動備份＋立刻備份一次
function enableDailyBackup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { var h = t.getHandlerFunction(); if (h === 'backupNow' || h === 'weeklyBackup') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('backupNow').timeBased().everyDays(1).atHour(3).create();
  return backupNow();
}
