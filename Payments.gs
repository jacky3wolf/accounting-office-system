// Payments.gs：匯款對照（銀行帳號後五碼／匯款戶名 → 客戶代號）
// 「識別」欄放帳號後五碼或匯款戶名文字；同一個識別可以對到好幾個客戶（一個老闆好幾間公司）
function savePayMap(pairs) {
  var s = T_('匯款對照'), last = s.getLastRow(), have = {};
  if (last > 1) s.getRange(2, 1, last - 1, 2).getDisplayValues().forEach(function (r) { have[r[0] + '|' + r[1]] = 1; });
  var add = [];
  (pairs || []).forEach(function (p) {
    var a = String(p[0] || '').trim(), b = String(p[1] || '').trim(), k = a + '|' + b;
    if (!a || !b || have[k]) return;
    have[k] = 1; add.push([a, b, String(p[2] || '')]);
  });
  if (add.length) {
    var rg = s.getRange(last + 1, 1, add.length, 3);
    rg.setNumberFormat('@'); rg.setValues(add);
    log_([['匯款對照', '', '新增', '', add.length + ' 筆']]);
  }
  return listTab('匯款對照');
}
