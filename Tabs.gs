// Tabs.gs：共用的分頁讀寫（申報進度／收費／提醒…）
// ===== 申報進度／收費／提醒（共用的讀寫）=====
// 第一次打開「常用網站」時放入預設的網站與電話（只放一次；之後你刪掉的不會再出現）
function linksSeed_(s) {
  var P = PropertiesService.getScriptProperties();
  if (P.getProperty('linksSeeded') === '1') return;
  if (s.getLastRow() <= 1) {
    var rows = [["國稅", "財政部臺北國稅局", "https://www.ntbt.gov.tw/", "02-2311-3711", "臺北市萬華區中華路1段2號", ""], ["國稅", "臺北國稅局 士林稽徵所", "https://www.ntbt.gov.tw/", "02-2831-5171", "臺北市士林區美崙街43號（服務管理、綜所稅）；文林路546號3樓（營業稅、營所稅）", ""], ["國稅", "財政部北區國稅局", "https://www.ntbna.gov.tw/", "03-339-6789", "", "新北、基隆、桃園、新竹、宜蘭、花蓮"], ["國稅", "北區國稅局 板橋分局", "https://www.ntbna.gov.tw/", "02-2968-3569", "", "板橋、土城、鶯歌、樹林、三峽"], ["國稅", "北區國稅局 三重稽徵所", "https://www.ntbna.gov.tw/", "02-8287-3300", "", "三重、蘆洲"], ["國稅", "北區國稅局 新莊稽徵所", "https://www.ntbna.gov.tw/", "", "", "新莊、泰山、林口、五股"], ["國稅", "北區國稅局 中和稽徵所", "https://www.ntbna.gov.tw/", "02-2243-6789", "", "中和、永和"], ["國稅", "北區國稅局 新店稽徵所", "https://www.ntbna.gov.tw/", "02-2918-2010", "", "新店、石碇、深坑、坪林、烏來"], ["國稅", "北區國稅局 汐止稽徵所", "https://www.ntbna.gov.tw/", "02-2648-6301", "", "汐止"], ["國稅", "北區國稅局 淡水稽徵所", "https://www.ntbna.gov.tw/", "02-2625-1532", "", "淡水、三芝、石門、金山、萬里、八里"], ["國稅", "北區國稅局 基隆分局", "https://www.ntbna.gov.tw/", "02-2433-1900", "", "仁愛、中山、安樂、七堵、暖暖"], ["國稅", "財政部稅務入口網（電子申報繳稅）", "https://www.etax.nat.gov.tw/", "0800-000-321", "", "國稅疑難問題免付費電話"], ["國稅", "財政部電子發票整合服務平台", "https://www.einvoice.nat.gov.tw/", "0800-521-988", "", ""], ["國稅", "財政部賦稅署", "https://www.dot.gov.tw/", "02-2322-8000", "臺北市文山區羅斯福路6段142巷1號", ""], ["國稅", "財政部印刷廠（統一發票）", "http://www.ppmof.gov.tw/", "", "", ""], ["法院", "司法院", "https://www.judicial.gov.tw/", "", "", ""], ["法院", "司法院 裁判書查詢", "https://judgment.judicial.gov.tw/", "", "", ""], ["法院", "臺灣士林地方法院", "https://sld.judicial.gov.tw/", "02-2831-2321", "臺北市士林區士東路190號", "法人登記在登記處"], ["法院", "臺灣臺北地方法院", "https://tpd.judicial.gov.tw/", "", "", ""], ["法院", "臺灣新北地方法院", "https://pcd.judicial.gov.tw/", "", "", ""], ["法院", "新北地院 板橋院區（少年、家事）", "https://pcd.judicial.gov.tw/", "02-2961-7322", "新北市板橋區民生路1段30巷1號", ""], ["法院", "新北地院 租賃院區（民事執行處、非訟中心、公證處）", "https://pcd.judicial.gov.tw/", "02-2261-6714", "新北市土城區青雲路152號6樓", ""], ["臺北市", "臺北市政府", "https://www.gov.taipei/", "1999", "臺北市信義區市府路1號", "市民熱線 1999"], ["臺北市", "臺北市商業處（公司／商業登記）", "https://tcooc-co.gov.taipei/", "", "", "登記服務櫃檯週一至週五 8:30–17:30"], ["臺北市", "臺北市政府產業發展局", "https://www.gov.taipei/", "02-8789-7158", "臺北市信義區吳興街600巷109號", ""], ["臺北市", "營業場所預先查詢系統", "https://www.businesslocationinfo.gov.taipei/BLBQS/", "", "", ""], ["臺北市", "臺北市法規查詢系統", "https://www.laws.taipei.gov.tw/", "", "", ""], ["臺北市", "臺北市政府公報", "https://gazette.gov.taipei/", "", "", ""], ["新北市", "新北市政府", "https://www.ntpc.gov.tw/", "02-2960-3456", "", "市府總機"], ["新北市", "新北市政府經濟發展局（公司／商業登記）", "https://www.economic.ntpc.gov.tw/", "02-2960-3456#5349", "", "傳真 02-2969-0293；公司登記信箱 ac1501@ntpc.gov.tw；商業及工廠登記信箱 an0722@ntpc.gov.tw"], ["勞健保", "勞動部勞工保險局", "https://www.bli.gov.tw/", "02-2396-1266", "臺北市中正區羅斯福路1段4號", "勞保 e 化服務 https://edesk.bli.gov.tw/na/"], ["勞健保", "衛生福利部中央健康保險署", "https://www.nhi.gov.tw/", "", "", ""], ["其他", "經濟部商工登記公示資料查詢", "https://findbiz.nat.gov.tw/", "", "", ""], ["其他", "全國法規資料庫", "https://law.moj.gov.tw/", "", "", ""], ["其他", "內政部", "https://www.moi.gov.tw/", "", "", "協會設立、變更（數位櫃台）"]];
    var rg = s.getRange(2, 1, rows.length, 6);
    rg.setNumberFormat('@');
    rg.setValues(rows);
  }
  P.setProperty('linksSeeded', '1');
}
function listTab(name) {
  chk_(name);
  var s = T_(name);
  if (name === '常用網站') linksSeed_(s);
  if (name === '收費') { ensureHeader_(s, '自繳'); ensureHeader_(s, '收款日'); } // 舊的收費分頁沒有這欄就自動補上
  if (name === '提醒') { ensureHeader_(s, '已完成'); syncFixed_(); }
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
  if (name === '固定事項') { try { CacheService.getScriptCache().remove('fixSync'); } catch (e) {} }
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
  if (name === '固定事項') { try { CacheService.getScriptCache().remove('fixSync'); } catch (e) {} }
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
