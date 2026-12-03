// Reminders.gs：提醒、固定事項、歡迎畫面
// ===== 到期提醒（Email）=====
function dueList_() { var c = getAll(); return dueFrom_(c.rows, listTab('提醒'), c.headers); }
function dueFrom_(cust, rem, heads) {
  var names = {}, off = offSet_(heads, cust);
  cust.forEach(function (r) { names[r.v[0]] = r.v[1]; });
  names[FIXCODE_] = '固定事項';
  var today = new Date(); today.setHours(0, 0, 0, 0);
  var out = [];
  rem.rows.forEach(function (r) {
    var m = String(r.v[2]).match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (!m || String(r.v[5] || '').trim()) return; // 已完成的不再提醒
    if (off[r.v[0]]) return; // 歇業、已轉出的客戶不再提醒
    var days = Math.round((new Date(+m[1], m[2] - 1, +m[3]) - today) / 86400000);
    var lead = parseInt(r.v[3], 10); if (isNaN(lead)) lead = 14;
    if (days <= lead) out.push({ code: r.v[0], name: names[r.v[0]] || '', item: r.v[1], date: r.v[2], days: days, note: r.v[4] });
  });
  out.sort(function (a, b) { return a.days - b.days; });
  return out;
}
// ===== 事務所固定事項（每年、每月固定要做的事）=====
// 規則放在「固定事項」分頁；系統會自動在「提醒」建出接下來 13 個月內每一期的事項（代號＝事務所），開始日起就會顯示，到截止日。
// 每一期各自按「已完成」；某一期日期要改（例如遇過年延後），直接編輯那一筆提醒即可。
var FIXCODE_ = '事務所';
function fixDefaults_() {
  return [['網購發票', '單數月', '', '20', '月底', '', '是'],
          ['公司法22-1年度申報', '每年', '3', '1', '月底', '', '是'],
          ['扣繳、二代健保', '每年', '1', '1', '月底', '遇過年等連假，到期日會順延：請直接編輯當期那一筆提醒的到期日', '是'],
          ['暫繳', '每年', '9', '1', '月底', '', '是'],
          ['營所稅、綜所稅', '每年', '5', '1', '月底', '', '是']];
}
function fixIso_(y, m, d) { return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2); }
function fixOcc_(r, y, m) { // 這條規則在 y 年 m 月有沒有一期；有就回傳 {start, due}
  var f = String(r[1]).trim(), mo = parseInt(r[2], 10);
  if (f === '每年') { if (mo !== m) return null; }
  else if (f === '單數月') { if (m % 2 !== 1) return null; }
  else if (f === '雙數月') { if (m % 2 !== 0) return null; }
  else if (f !== '每月') return null;
  var last = new Date(y, m, 0).getDate();
  var sd = parseInt(r[3], 10); if (isNaN(sd) || sd < 1) sd = 1; if (sd > last) sd = last;
  var ed = String(r[4]).trim() === '月底' || String(r[4]).trim() === '' ? last : parseInt(r[4], 10);
  if (isNaN(ed) || ed < 1) ed = last; if (ed > last) ed = last;
  if (ed < sd) ed = sd;
  return { start: fixIso_(y, m, sd), due: fixIso_(y, m, ed) };
}
function syncFixed_() {
  if (cget_('fixSync')) return;
  cput_('fixSync', 600, 1);
  var rs = T_('固定事項'), rem = T_('提醒');
  ensureHeader_(rem, '已完成');
  var P = null, seeded = false, gen = {};
  try { P = PropertiesService.getScriptProperties(); seeded = !!P.getProperty('fixSeeded'); gen = JSON.parse(P.getProperty('fixGen') || '{}'); } catch (e) { P = null; }
  var rn = ncol_(rs), rl = rs.getLastRow();
  if (rl < 2 && !seeded) { // 第一次：放入預設規則（只做一次，之後你刪光也不會再補）
    var d = fixDefaults_().map(function (x) { return pad_(x, rn); });
    var g = rs.getRange(2, 1, d.length, rn); g.setNumberFormat('@'); g.setValues(d); rl = 1 + d.length;
    try { if (P) P.setProperty('fixSeeded', '1'); } catch (e) {}
  } else if (P && !seeded && rl >= 2) { try { P.setProperty('fixSeeded', '1'); } catch (e) {} }
  if (rl < 2) return;
  var rules = rs.getRange(2, 1, rl - 1, rn).getDisplayValues().filter(function (r) { return String(r[0]).trim() && String(r[6]).trim() !== '否'; });
  var en = ncol_(rem), el = rem.getLastRow(), have = {};
  if (el > 1) rem.getRange(2, 1, el - 1, 2).getDisplayValues().forEach(function (r) { if (r[0] === FIXCODE_) have[r[1]] = 1; });
  var tz = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd').split('-'), y0 = +tz[0], m0 = +tz[1], t0 = new Date(y0, m0 - 1, +tz[2]);
  var out = [];
  rules.forEach(function (r) {
    for (var k = 0; k < 14; k++) {
      var y = y0 + Math.floor((m0 - 1 + k) / 12), m = (m0 - 1 + k) % 12 + 1, o = fixOcc_(r, y, m);
      if (!o) continue;
      var dm = o.due.split('-'); if (new Date(+dm[0], +dm[1] - 1, +dm[2]) < t0) continue; // 已經過去的期別不補
      var item = String(r[0]).trim() + '（' + (y - 1911) + '年' + m + '月）', key = FIXCODE_ + '|' + item;
      if (have[item] || gen[key]) continue;
      var sm = o.start.split('-'), lead = Math.max(1, Math.round((new Date(+dm[0], +dm[1] - 1, +dm[2]) - new Date(+sm[0], +sm[1] - 1, +sm[2])) / 86400000));
      out.push(pad_([FIXCODE_, item, o.due, String(lead), '固定事項' + (String(r[5]).trim() ? '：' + r[5] : ''), ''], en));
      gen[key] = 1;
    }
  });
  if (out.length) {
    var rg = rem.getRange(el + 1, 1, out.length, en); rg.setNumberFormat('@'); rg.setValues(out);
    try { if (P) P.setProperty('fixGen', JSON.stringify(gen)); } catch (e) {}
  }
}
function rocD_(s) { var m = String(s).match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/); return m ? '民國' + (m[1] - 1911) + '年' + (+m[2]) + '月' + (+m[3]) + '日' : s; }
function checkReminders() { // 每天由觸發條件執行
  try { syncFixed_(); } catch (e) {}
  var l = dueList_().filter(function (x) {
    if (x.item === '國稅局停業（到期需展延）') return x.days === 7; // 停業提醒：只在剛好剩 7 天那天寄一次
    if (x.code === FIXCODE_) return [14, 7, 3, 0].indexOf(x.days) > -1 || (x.days < 0 && (-x.days) % 7 === 0); // 事務所固定事項：剩 14/7/3/0 天各寄一次，逾期每週寄一次
    if (/^(基金會|協會)/.test(x.item)) return [60, 30, 14, 7, 0].indexOf(x.days) > -1 || (x.days < 0 && (-x.days) % 7 === 0); // 基金會、協會：剩 60/30/14/7/0 天各寄一次，逾期每週寄一次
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

// ===== 歡迎畫面摘要 =====
function summaryFrom_(cust, p, f, rem, heads) {
  var by = {}, off = offSet_(heads, cust), nOff = Object.keys(off).length;
  p.rows.forEach(function (r) { by[r.v[0] + '|' + r.v[1]] = r.v; });
  var pend = 0;
  cust.forEach(function (c) {
    if (off[c.v[0]]) return;
    var bad = p.spec.some(function (x) {
      var r = by[c.v[0] + '|' + x.year];
      if (x.prov && !provOk_(c, heads)) return false;
      return x.rel && x.i >= 0 && !(r && r[x.i]);
    });
    if (bad) pend++;
  });
  var unpaid = 0, cnt = 0, si = f.heads.indexOf('自繳');
  f.rows.forEach(function (r) {
    if (off[r.v[0]]) return;
    var tax = (si > -1 && r.v[si]) ? 0 : (parseFloat(String(r.v[2]).replace(/,/g, '')) || 0); // 自繳不計營業稅稅款
    var a = tax + (parseFloat(String(r.v[3]).replace(/,/g, '')) || 0);
    if (a > 0 && !r.v[4]) { unpaid += a; cnt++; }
  });
  var due = dueFrom_(cust, rem, heads);
  return { customers: cust.length - nOff, period: '', pending: pend, unpaid: unpaid, unpaidCnt: cnt, due: due.slice(0, 5), dueCnt: due.length, reminderOn: reminderStatus() };
}
function getSummary(period) {
  var c = getAll(), f = listTab('收費');
  return summaryFrom_(c.rows, getProgress(f), f, listTab('提醒'), c.headers);
}
// 一次把網頁需要的資料全部讀回來（每張工作表只讀一次）
function getBundle() {
  migrateSuspend_();
  var c = getAll(), f = listTab('收費'), r = listTab('提醒'), p = getProgress(f);
  return { cust: c, prog: p, fee: f, rem: r, sum: summaryFrom_(c.rows, p, f, r, c.headers) };
}
