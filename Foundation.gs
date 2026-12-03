// Foundation.gs：非營利事業的理監事資料（基金會＝董事、監察人；協會＝理事、監事）
// ===== 理監事資料（主管機關、屆次、任期、名單）＋ 自動建立提醒；資料表沿用「基金會」「基金會名單」兩個分頁 =====
var FR_TERM = '基金會董事任期屆滿（需改選）', SA_TERM = '協會理監事任期屆滿（需改選）', FR_PLAN = '基金會：年底董事會通過隔年度業務計畫及預算', FR_ACT = '基金會：5-6月董事會通過上年度業務報告及決算';
function nextMD_(m, d) {
  var t = new Date(); t.setHours(0, 0, 0, 0);
  var y = t.getFullYear(); if (new Date(y, m - 1, d) < t) y++;
  return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
}
function getFoundation() { return { f: listTab('基金會'), r: listTab('基金會名單') }; }
function syncFoundationRem_(code, end, roster) {
  // 名單裡只有理事、監事（沒有董事、監察人）→ 協會，只建任期屆滿提醒；其餘照基金會處理（再加年度計畫預算、決算提醒）
  var titles = (roster || []).map(function (r) { return String(r[0] || ''); }).join('|');
  var assoc = /理事|監事/.test(titles) && !/董事|監察/.test(titles);
  var t = listTab('提醒'), have = {};
  t.rows.forEach(function (r) { if (r.v[0] === code) have[r.v[1]] = r; });
  function up(item, date, lead, note, force) {
    var r = have[item];
    if (r) { if (force && date && r.v[2] !== date) { var v = r.v.slice(); v[2] = date; v[5] = ''; saveTabRowCore_('提醒', r.row, v); } return; }
    if (!date) return;
    saveTabRowCore_('提醒', 0, [code, item, date, String(lead), note]);
  }
  up(assoc ? SA_TERM : FR_TERM, end, 30, '由客戶「理監事」資料自動建立；改選完成後，到該客戶詳細資料的「理監事」頁更新任期，提醒日期會跟著改', true);
  if (assoc) return;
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
  log_([['基金會名單', code, '理監事名單', '', rows.length + ' 人']]);
  syncFoundationRem_(code, String(rec[3] || ''), roster);
  return { f: listTab('基金會'), r: listTab('基金會名單'), rem: listTab('提醒') };
}
function deleteFoundation(code) {
  code = String(code || '').trim();
  var s = T_('基金會'), n = s.getLastRow(), i;
  if (n > 1) { var a = s.getRange(2, 1, n - 1, 1).getDisplayValues(); for (i = a.length - 1; i >= 0; i--) if (String(a[i][0]) === code) s.deleteRow(i + 2); }
  var r = T_('基金會名單'); n = r.getLastRow();
  if (n > 1) { var b = r.getRange(2, 1, n - 1, 1).getDisplayValues(); for (i = b.length - 1; i >= 0; i--) if (String(b[i][0]) === code) r.deleteRow(i + 2); }
  var m = T_('提醒'); n = m.getLastRow();
  if (n > 1) { var c = m.getRange(2, 1, n - 1, 2).getDisplayValues(); for (i = c.length - 1; i >= 0; i--) if (String(c[i][0]) === code && /^(基金會|協會)/.test(c[i][1])) m.deleteRow(i + 2); }
  log_([['刪除理監事資料', code, '', '', '']]);
  return { f: listTab('基金會'), r: listTab('基金會名單'), rem: listTab('提醒') };
}
