// Fees.gs：收費、申報進度、請款設定、401/403 匯入
// ===== 依客戶資料的收費設定，一次產生某一期的記帳費、自繳、加收 =====
function numA_(v) { var x = parseFloat(String(v == null ? '' : v).replace(/,/g, '')); return isNaN(x) ? 0 : x; }
function generateFees(per) {
  var m = /^(\d{4})-(\d{2})~(\d{2})月$/.exec(String(per));
  if (!m) throw new Error('期別格式不對');
  var pc = (+m[2]) + '-' + (+m[3]);
  var all = getAll(), H = all.headers;
  var iF = H.indexOf('標準記帳費'), iX = H.indexOf('加收期別'), iS = H.indexOf('預設自繳'), iT = H.indexOf('營業狀態');
  var fe = listTab('收費'), ex = listTab('其他收費');
  var s1 = T_('收費'), s2 = T_('其他收費'), n1 = ncol_(s1), n2 = ncol_(s2);
  var si = fe.heads.indexOf('自繳');
  var feeRow = {}, haveFee = {}, newFee = [], newEx = [], filled = 0, skip = 0, sus = 0;
  fe.rows.forEach(function (r) { if (r.v[1] === per) feeRow[r.v[0]] = r; });
  ex.rows.forEach(function (r) { if (r.v[1] === per && r.v[3] === '扣繳申報費') haveFee[r.v[0]] = 1; });
  all.rows.forEach(function (d) {
    var code = String(d.v[0] || '').trim(), fee = numA_(iF > -1 ? d.v[iF] : ''), self = iS > -1 && String(d.v[iS] || '').trim() === '是';
    var xs = iX > -1 ? String(d.v[iX] || '').replace(/\s/g, '').split(/[,，、]/) : [];
    if (!code || (!fee && !self)) return;
    var st = iT > -1 ? String(d.v[iT] || '').trim() : '';
    if (st === '停業' || st === '歇業' || st === '已轉出') { sus++; return; }
    var r = feeRow[code];
    if (!r) {
      var a = pad_([code, per, '', fee ? String(fee) : ''], n1);
      if (self && si > -1) a[si] = '✔';
      newFee.push(a);
    } else if (r.row) {
      var did = false;
      if (fee && String(r.v[3] || '').trim() === '') { s1.getRange(r.row, 4).setNumberFormat('@').setValue(String(fee)); did = true; }
      if (self && si > -1 && String(r.v[si] || '').trim() === '' && String(r.v[2] || '').trim() === '' && String(r.v[3] || '').trim() === '') { s1.getRange(r.row, si + 1).setNumberFormat('@').setValue('✔'); did = true; }
      if (did) filled++; else skip++;
    }
    if (fee && xs.indexOf(pc) > -1 && !haveFee[code]) {
      haveFee[code] = 1;
      newEx.push(pad_([code, per, '', '扣繳申報費', '扣繳申報費', String(Math.round(fee / 2)), '', ''], n2));
    }
  });
  if (newFee.length) { var g1 = s1.getRange(s1.getLastRow() + 1, 1, newFee.length, n1); g1.setNumberFormat('@'); g1.setValues(newFee); }
  if (newEx.length) { var g2 = s2.getRange(s2.getLastRow() + 1, 1, newEx.length, n2); g2.setNumberFormat('@'); g2.setValues(newEx); }
  if (newFee.length + filled + newEx.length) log_([['收費', '', '依設定產生本期', per, '新增 ' + newFee.length + ' 家、補填 ' + filled + ' 家、加收 ' + newEx.length + ' 家']]);
  return { fee: listTab('收費'), ex: listTab('其他收費'), nn: newFee.length, nf: filled, nx: newEx.length, skip: skip, sus: sus };
}

// ===== 申報進度：自動判斷要顯示哪一年度、哪些欄位已到期 =====
// yr＝使用者指定的年度（西元）：這一年的營業稅、扣繳/二代健保、營所稅、暫繳全部一起看；沒指定就自動看目前在處理的
function progSpec_(yr) {
  var now = new Date(), y0 = now.getFullYear(), m0 = now.getMonth() + 1;
  var wy = yr || (m0 >= 3 ? y0 : y0 - 1);   // 營業稅：看目前進行中的那一年（1、2 月還在處理去年最後一期）
  var py = yr || (y0 - 1);                  // 扣繳/二代健保（隔年 1 月）、營所稅（隔年 5 月）處理的都是上一年度
  var yy = yr || y0;                        // 暫繳：當年 9 月
  var spec = [];
  PER.forEach(function (p, k) {
    spec.push({ h: '營業稅 ' + p + '月', lab: p + '月', g: '營業稅 ' + wy + ' 年', year: wy, rel: wy < y0 || (wy === y0 && (2 * k + 2) < m0),
      pkey: wy + '-' + ('0' + (2 * k + 1)).slice(-2) + '~' + ('0' + (2 * k + 2)).slice(-2) + '月' }); // pkey = 收費分頁的期別
  });
  spec.push({ h: '扣繳/二代健保', lab: '', g: '扣繳/二代健保（' + py + ' 年度）', year: py, rel: py < y0 });
  spec.push({ h: '營所稅', lab: '', g: '營所稅（' + py + ' 年度）', year: py, rel: py + 1 < y0 || (py + 1 === y0 && m0 >= 5) });
  // 暫繳：每年 9 月申報（營利事業），稅款記在「其他收費」的 9-10 月（類別＝暫繳稅款），請款單會自動帶出
  spec.push({ h: '營所稅暫繳', lab: '', g: '營所稅暫繳（' + yy + ' 年）', year: yy, rel: yy < y0 || (yy === y0 && m0 >= 9), prov: yy + '-09~10月' });
  return spec;
}
// 暫繳只有營利事業要報：型態是有限公司、股份有限公司（或還沒填型態）才算
function provOk_(c, heads) {
  var i = heads ? heads.indexOf('型態') : -1, k = i < 0 ? '' : String(c.v[i] || '').trim();
  return k === '' || k === '有限公司' || k === '股份有限公司';
}
// 在申報進度填暫繳稅額 → 寫進「其他收費」：該客戶 9-10 月、類別「暫繳稅款」（空白＝刪掉）
function saveProv(code, year, amount) {
  var s = T_('其他收費'), per = year + '-09~10月', n = ncol_(s), last = s.getLastRow(), r = 0;
  var heads = s.getRange(1, 1, 1, n).getDisplayValues()[0];
  if (last > 1) s.getRange(2, 1, last - 1, 4).getDisplayValues().forEach(function (x, i) {
    if (!r && String(x[0]).trim() === String(code).trim() && x[1] === per && x[3] === '暫繳稅款') r = i + 2;
  });
  var a = String(amount == null ? '' : amount).trim();
  if (!a) { if (r) { var o0 = s.getRange(r, 1, 1, n).getDisplayValues()[0]; s.deleteRow(r); log_([['其他收費', code, '暫繳稅款', o0[5], '']]); } return listTab('其他收費'); }
  var old = r ? s.getRange(r, 1, 1, n).getDisplayValues()[0] : null;
  var out = old ? old.slice() : pad_([code, per, '', '暫繳稅款', '營所稅暫繳稅款'], n);
  out[5] = a;
  if (!r) r = last + 1;
  var rg = s.getRange(r, 1, 1, n);
  rg.setNumberFormat('@');
  rg.setValues([out]);
  log_(diff_('其他收費', code, heads, old, out, 2).map(function (x) { x[2] = per + ' ' + x[2]; return x; }));
  return listTab('其他收費');
}
function getProgress(f, yr) {
  yr = +yr; if (!(yr >= 2000 && yr <= 2100)) yr = 0;
  ensureHeader_(T_('申報進度'), '營所稅暫繳');
  var t = listTab('申報進度');
  t.sel = yr;
  t.spec = progSpec_(yr).map(function (c) { c.i = t.heads.indexOf(c.h); return c; });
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

// ===== 請款設定（事務所抬頭、匯款資訊）=====
var SETKEYS = ['事務所名稱','統一編號','電話','地址','匯款銀行','匯款帳號','戶名','請款備註','受託人姓名','受託人地址','受託人身分證','受託人電話','代收人地址'];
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
