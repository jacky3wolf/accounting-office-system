// MailBackup.gs：每月未收款、寄請款單／收據、自動備份
// ===== 每月未收款彙整（寄 Email 給自己；沒有未收款就不寄）=====
function unpaidList_() {
  var c = getAll(), f = listTab('收費'), si = f.heads.indexOf('自繳'), ni = f.heads.indexOf('備註');
  var names = {}, order = {}, off = offSet_(c.headers, c.rows);
  c.rows.forEach(function (r, i) { names[r.v[0]] = r.v[1]; order[r.v[0]] = i; });
  var by = {}, codes = [];
  f.rows.forEach(function (r) {
    var tax = (si > -1 && r.v[si]) ? 0 : (parseFloat(String(r.v[2]).replace(/,/g, '')) || 0);
    var a = tax + (parseFloat(String(r.v[3]).replace(/,/g, '')) || 0);
    if (!(a > 0) || r.v[4] || off[r.v[0]]) return;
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
