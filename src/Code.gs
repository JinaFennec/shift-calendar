/**
 * シフト管理カレンダー
 * Created by Jina, 2026
 */

var SRC_SHEET = '_内部データ';
var VIEW_SHEET = '出席カレンダー';
var START_COL_SRC = 4;
var FUTURE_MONTHS_AHEAD = 2;
var WEEKDAYS = ['日','月','火','水','木','金','土'];
var BLOCK_W = 8;
var BLOCK_H = 15;
var MONTHS_PER_ROW = 4;
var MONTH_ROWS = 3;
var GRID_START_ROW = 8;
var GRID_START_COL = 2;
var HOLIDAY_CAL_ID = 'ja.japanese#holiday@group.v.calendar.google.com';
var HEADER_BG = '#455A64';
var HEADER_FG = '#ffffff';
var MONTH_TITLE_BG = '#37474F';
var WEEKDAY_HEADER_BG = '#eceff1';
var T = { FONT: 'Noto Sans JP', INK: '#1F2937', MUTED: '#6B7280', ACCENT: '#1698AB', ACCENT_SOFT: '#E3F3F5', LINE: '#E5E7EB', HEAD_BG: '#F8FAFC', OFF: '#E5E5E5', SUN: '#DC2626', SAT: '#2563EB', ST_O: '#B7EBE3', ST_X: '#D4D4D4', ST_ABS: '#FCA5A5', ST_LATE: '#FED7AA', ST_ADD: '#FEF08A', ST_PAID: '#DDD6FE' };

function setupAll() {
setupDataSheet();
setupView();
}

function setupDataSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SRC_SHEET);
  if (!sh) {
  sh = ss.insertSheet(SRC_SHEET);
  sh.getRange(1,1).setValue('名前');
  sh.getRange(1,2).setValue('部');
  sh.getRange(1,3).setValue('基本勤務時間');
  var roster = [
  {name:'田中', team:'Aチーム'},
  {name:'佐藤', team:'Bチーム'},
  {name:'高橋', team:'Cチーム'}
  ];
  roster.forEach(function(p, i){
  sh.getRange(2+i, 1).setValue(p.name);
  sh.getRange(2+i, 2).setValue(p.team);
  sh.getRange(2+i, 3).setValue('10:00-19:00');
  });

}
var today = new Date();
var start = new Date(today.getFullYear(), today.getMonth(), 1);
var end = new Date(today.getFullYear(), today.getMonth() + FUTURE_MONTHS_AHEAD + 1, 0);
writeDateColumns(sh, start, end);
sh.autoResizeColumns(1, 3);
sh.hideSheet();
SpreadsheetApp.flush();
}

function getRosterLabels(src) {
  // 名前の一覧（_内部データのA列、2行目から）。部は7行目に別で表示するので名前だけ
  var last = src.getLastRow();
  if (last < 2) return [];
  return src.getRange(2, 1, last - 1, 1).getDisplayValues().map(function(r) { return String(r[0]).trim(); });
}

function findRosterIndex(names, input) {
  // 大文字小文字、全角半角、空白の違いを無視して名前を探す（例：jina と JIna）
  function norm(s) { return String(s || '').normalize('NFKC').replace(/\s/g, '').toLowerCase(); }
  var key = norm(input);
  if (!key) return -1;
  for (var i = 0; i < names.length; i++) if (norm(names[i]) === key) return i;
  return -1;
}

function getActiveNames(src) {
  // アーカイブ（以前は「退職」）のメモが付いていない人だけ
  var names = getRosterLabels(src);
  if (!names.length) return [];
  var notes = src.getRange(2, 1, names.length, 1).getNotes();
  return names.filter(function(n, i) { return n && !isArchived_(notes[i][0]); });
}

function refreshNameDropdown() {
  // 名前のドロップダウンを_内部データから作り直す
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var view = ss.getSheetByName(VIEW_SHEET);
  var src = ss.getSheetByName(SRC_SHEET);
  if (!view || !src) return;
  var names = getActiveNames(src);
  if (!names.length) return;
  view.getRange('B3').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(names, true).build());
}

function addEmployee() {
  var ui = SpreadsheetApp.getUi();
  var src = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SRC_SHEET);
  var r1 = ui.prompt('従業員を追加　1/3', '名前を入力してください。', ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  var name = r1.getResponseText().trim();
  if (!name) { ui.alert('名前が空です。'); return; }
  if (findRosterIndex(getRosterLabels(src), name) !== -1) { ui.alert('「' + name + '」はすでに登録されています。'); return; }
  var r2 = ui.prompt('従業員を追加　2/3', '部を入力してください。例：A部　空欄でも登録できます。', ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  var r3 = ui.prompt('従業員を追加　3/3', '基本勤務時間を入力してください。例：10:00-19:00', ui.ButtonSet.OK_CANCEL);
  if (r3.getSelectedButton() !== ui.Button.OK) return;
  var row = getRosterLabels(src).length + 2;
  src.getRange(row, 1, 1, 3).clearNote().setFontColor(null).setNumberFormat('@').setValues([[name, r2.getResponseText().trim(), r3.getResponseText().trim()]]);
  refreshNameDropdown();
  ui.alert('「' + name + '」を追加しました。名前のリストから選べます。');
}

function editEmployee() {
  // ボタンで変更する項目を選べる画面を開く
  var html = HtmlService.createHtmlOutput(EDIT_DIALOG_HTML).setWidth(440).setHeight(430);
  SpreadsheetApp.getUi().showModalDialog(html, '従業員の情報を変更');
}

function getEmployeeListForDialog() {
  var src = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SRC_SHEET);
  var names = getRosterLabels(src);
  if (!names.length) return [];
  var vals = src.getRange(2, 1, names.length, 3).getDisplayValues();
  var notes = src.getRange(2, 1, names.length, 1).getNotes();
  var out = [];
  for (var i = 0; i < names.length; i++) {
    if (!names[i] || isArchived_(notes[i][0])) continue;
    out.push({ row: i + 2, name: vals[i][0], dept: vals[i][1], hours: vals[i][2] });
  }
  return out;
}

function saveEmployeeEdit(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var src = ss.getSheetByName(SRC_SHEET);
  var names = getRosterLabels(src);
  var idx = p.row - 2;
  var cur = src.getRange(p.row, 1, 1, 3).getDisplayValues()[0];
  if (cur[0] !== p.oldName) throw new Error('データが変わっています。画面を閉じて開き直してください。');
  var newName = p.name != null ? String(p.name).trim() : cur[0];
  if (!newName) throw new Error('名前が空です。');
  var dup = findRosterIndex(names, newName);
  if (dup !== -1 && dup !== idx) throw new Error('「' + newName + '」はすでに登録されています。');
  var newDept = p.dept != null ? String(p.dept).trim() : cur[1];
  var newHours = p.hours != null ? String(p.hours).trim() : cur[2];
  src.getRange(p.row, 1, 1, 3).setNumberFormat('@').setValues([[newName, newDept, newHours]]);
  refreshNameDropdown();
  var view = ss.getSheetByName(VIEW_SHEET);
  if (view && view.getRange('B3').getValue() === cur[0]) {
    view.getRange('B3').setValue(newName);
    drawInfoRow(view, [newName, newDept, newHours]);
  }
  return '保存しました：' + newName + '　' + (newDept || '部なし') + '　' + newHours;
}

function retireEmployee() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var src = ss.getSheetByName(SRC_SHEET);
  var r = ui.prompt('従業員をアーカイブする', 'アーカイブする人の名前を入力してください。出席の記録は残り、名前のリストからだけ外れます。', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var name = r.getResponseText().trim();
  var rnames = getRosterLabels(src);
  var idx = findRosterIndex(rnames, name);
  if (idx === -1) { ui.alert('「' + name + '」が見つかりません。'); return; }
  name = rnames[idx];
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd');
  src.getRange(idx + 2, 1).setNote('アーカイブ ' + today).setFontColor('#9CA3AF');
  refreshNameDropdown();
  var view = ss.getSheetByName(VIEW_SHEET);
  if (view && view.getRange('B3').getValue() === name) {
    view.getRange('B3').setValue('');
    renderYearView('', getYearCell(view).getValue());
  }
  ui.alert('「' + name + '」をアーカイブしました。出席の記録は残ります。');
}

function drawInfoRow(view, info) {
  // 7行目：部（3マス）、名前（3マス）、基本勤務時間を別々のセルに表示
  var row = view.getRange(7, 1, 1, 14);
  row.breakApart();
  row.clearContent().setBackground(null).setFontWeight('normal').setFontStyle('normal').setFontFamily(T.FONT).setVerticalAlignment('middle');
  if (!info) {
    view.getRange(7, 1).setValue('従業員を選択してください').setFontColor(T.MUTED).setFontSize(10).setHorizontalAlignment('left');
    return;
  }
  view.getRange(7, 1, 1, 3).merge();
  view.getRange(7, 4, 1, 3).merge();
  view.getRange(7, 7, 1, 8).merge();
  view.getRange(7, 1).setValue(info[1]).setBackground(info[1] ? '#333333' : null).setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10).setHorizontalAlignment('center');
  view.getRange(7, 4).setValue(info[0]).setFontColor('#333333').setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center');
  view.getRange(7, 7).setValue('基本勤務時間　' + info[2]).setFontColor('#4A4A4A').setFontSize(10).setHorizontalAlignment('left');
}

function writeDateColumns(sh, start, end) {
var lastCol = Math.max(sh.getLastColumn(), START_COL_SRC - 1);
var existing = {};
if (lastCol >= START_COL_SRC) {
var vals = sh.getRange(1, START_COL_SRC, 1, lastCol - START_COL_SRC + 1).getValues()[0];
vals.forEach(function(v){ if (v instanceof Date) existing[dateKey(v)] = true; });
}
var col = lastCol + 1;
for (var d = new Date(start); d <= end; d.setDate(d.getDate()+1)) {
var key = dateKey(d);
if (existing[key]) continue;
var cell = sh.getRange(1, col);
cell.setValue(new Date(d));
cell.setNumberFormat('m/d(aaa)');
var wd = d.getDay();
if (wd === 0) cell.setFontColor('#cc0000');
if (wd === 6) cell.setFontColor('#1155cc');
col++;
}
}

function dateKey(d) {
return d.getFullYear() + '-' + d.getMonth() + '-' + d.getDate();
}

function ensureFutureMonths() {
var ss = SpreadsheetApp.getActiveSpreadsheet();
var sh = ss.getSheetByName(SRC_SHEET);
if (!sh) return;
var today = new Date();
var start = new Date(today.getFullYear(), today.getMonth(), 1);
var end = new Date(today.getFullYear(), today.getMonth() + FUTURE_MONTHS_AHEAD + 1, 0);
writeDateColumns(sh, start, end);
SpreadsheetApp.flush();
}

function saveStatus(name, date, status) {
var ss = SpreadsheetApp.getActiveSpreadsheet();
var sh = ss.getSheetByName(SRC_SHEET);
if (!sh) return;
var names = getRosterLabels(sh);
var rowIdx = names.indexOf(name);
var row;
if (rowIdx === -1) {
row = sh.getLastRow() + 1;
sh.getRange(row, 1).setValue(name);
} else {
row = 2 + rowIdx;
}
var lastCol = Math.max(sh.getLastColumn(), START_COL_SRC - 1);
var col = -1;
if (lastCol >= START_COL_SRC) {
var vals = sh.getRange(1, START_COL_SRC, 1, lastCol - START_COL_SRC + 1).getValues()[0];
for (var i = 0; i < vals.length; i++) {
var v = vals[i];
if (v instanceof Date && dateKey(v) === dateKey(date)) { col = START_COL_SRC + i; break; }
}
}
if (col === -1) {
col = lastCol + 1;
var cell = sh.getRange(1, col);
cell.setValue(new Date(date));
cell.setNumberFormat('m/d(aaa)');
var wd = date.getDay();
if (wd === 0) cell.setFontColor('#cc0000');
if (wd === 6) cell.setFontColor('#1155cc');
}
sh.getRange(row, col).setValue(status);
}

function clearGridValidation(view) {
  for (var m = 0; m < 12; m++) {
  var blockCol = GRID_START_COL + (m % MONTHS_PER_ROW) * BLOCK_W;
  var blockRow = GRID_START_ROW + Math.floor(m/MONTHS_PER_ROW) * BLOCK_H;
  for (var wk = 0; wk < 6; wk++) {
  var rowIdx = blockRow + 3 + wk*2;
  view.getRange(rowIdx, blockCol, 1, 7).clearDataValidations();
  }
  }
  }

function applyStatusStyle(dateCell, statusCell, status) {
  var bg = null;
  if (status === '×') bg = T.ST_X;
  else if (status === '欠') bg = T.ST_ABS;
  else if (status === '遅') bg = T.ST_LATE;
  else if (status === '追') bg = T.ST_ADD;
  else if (status === '有') bg = T.ST_PAID;
  else if (status) bg = T.ST_O;
  dateCell.setBackground(bg);
  statusCell.setBackground(bg);
}

function setupView() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var src = ss.getSheetByName(SRC_SHEET);
  if (!src) { setupDataSheet(); src = ss.getSheetByName(SRC_SHEET); }
  var old = ss.getSheetByName(VIEW_SHEET);
  // 表示中のシートが1枚だけでも作り直せるよう、先に新しいシートを作ってから古い方を消す
  if (old) old.setName(VIEW_SHEET + '_old');
  var sh = ss.insertSheet(VIEW_SHEET, 0);
  if (old) ss.deleteSheet(old);
  sh.setHiddenGridlines(true);
  var gridCols = BLOCK_W * MONTHS_PER_ROW + 2;
  var totalCols = (GRID_START_COL - 1) + gridCols;
  if (sh.getMaxColumns() < totalCols) sh.insertColumnsAfter(sh.getMaxColumns(), totalCols - sh.getMaxColumns());
  var ruleRow = GRID_START_ROW + BLOCK_H * MONTH_ROWS + 1;
  if (sh.getMaxRows() < ruleRow + 30) sh.insertRowsAfter(sh.getMaxRows(), ruleRow + 30 - sh.getMaxRows());
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setFontFamily(T.FONT).setFontColor(T.INK).setFontSize(10).setVerticalAlignment('middle');
  sh.setColumnWidths(GRID_START_COL, gridCols, 30);
  for (var mc = 0; mc < MONTHS_PER_ROW; mc++) {
    sh.setColumnWidths(GRID_START_COL + mc * BLOCK_W, 7, 32);
    if (mc < MONTHS_PER_ROW - 1) sh.setColumnWidth(GRID_START_COL + mc * BLOCK_W + 7, 22);
  }
  sh.setColumnWidth(1, 56);
  sh.setTabColor(T.ACCENT);

  // タイトル
  // ロゴ画像（LOGO_B64 が空の時は表示しない）
  // 列の境界線ぶん表示幅が少し広がるので、その分も足してシート幅いっぱいにする
  sh.setColumnWidth(1, 56);
  var logoW = 25;
  for (var ci = 1; ci <= totalCols; ci++) logoW += sh.getColumnWidth(ci);
  var logoH = Math.round(logoW * 89 / 1951);
  sh.setRowHeight(1, logoH);
  if (LOGO_B64) {
    var logoBlob = Utilities.newBlob(Utilities.base64Decode(LOGO_B64), 'image/jpeg', 'attendance_logo.jpg');
    sh.insertImage(logoBlob, 1, 1).setWidth(logoW).setHeight(logoH);
  }
  sh.setRowHeight(2, 28);
  sh.getRange(2, 1, 1, totalCols).setBackground('#F4F4F4');
  sh.getRange('A2').setValue('月末25日までにシフト記入　|　欠勤は1週間前まで　|　追勤は前日まで　|　時間指定はセルにコメント追記').setFontSize(9).setFontColor('#6B6B6B');
  sh.getRange(2, 1, 1, totalCols).setBorder(null, null, true, null, null, null, T.ACCENT, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // 名前と年（Geminiで調整したデザインに合わせる）
  sh.setRowHeight(3, 30);
  sh.setRowHeight(4, 30);
  sh.getRange(3, 1, 2, 1).merge().setValue('名前').setBackground('#333333').setFontSize(10).setFontWeight('bold').setFontColor('#FFFFFF').setHorizontalAlignment('center')
    .setBorder(true, true, true, true, null, null, '#333333', SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(3, 2, 2, 4).merge().setBackground('#FFFFFF').setFontSize(12).setFontWeight('bold').setFontColor('#333333').setHorizontalAlignment('center')
    .setBorder(true, true, true, true, null, null, T.ACCENT, SpreadsheetApp.BorderStyle.SOLID);
  var now = new Date();
  var startYear = new Date(now.getFullYear(), now.getMonth() + 1, 1).getFullYear();
  sh.getRange(3, 6, 2, totalCols - 5).merge().setBackground('#F4F4F4').setFontSize(18).setFontWeight('bold').setFontColor('#1698AB').setHorizontalAlignment('center')
    .setNumberFormat('0"年"').setValue(startYear);
  sh.setRowHeight(5, 10);
  sh.setRowHeight(6, 10);

  // 選択中の人
  sh.setRowHeight(7, 30);
  sh.getRange(7, 1, 1, totalCols).setBorder(null, null, true, null, null, null, T.LINE, SpreadsheetApp.BorderStyle.SOLID);
  sh.setRowHeights(GRID_START_ROW, BLOCK_H * MONTH_ROWS, 21);

  // 使い方と勤怠ルール
  var guide = [
    ['title', '使い方と勤怠ルール'],
    ['h', '【入力のしかた】'],
    ['p', '1. 上の「名前」で自分の名前を選ぶと、1年分のカレンダーが表示されます。'],
    ['p', '2. 年は、入力する翌月の年が自動で表示されます。別の年を見る時は、年の数字を書き換えてください。'],
    ['p', '3. 日付のすぐ下のマスで ▼ から記号を選ぶか、記号を直接入力します。マスの色が自動で変わります。'],
    ['p', '4. 入力を取り消す時は、そのマスを選んでDeleteキーを押します。'],
    ['p', '5. 毎月25日までに、翌月分のシフトを入力してください。'],
    ['h', '【記号の意味】'],
    ['sym', '○', T.ST_O, '出勤日　o と入力しても ○ になります'],
    ['sym', '×', T.ST_X, '出勤できない日　x と入力しても × になります'],
    ['sym', '欠', T.ST_ABS, '欠勤'],
    ['sym', '遅', T.ST_LATE, '遅刻'],
    ['sym', '追', T.ST_ADD, '追加出勤'],
    ['sym', '有', T.ST_PAID, '有給'],
    ['sym', '', T.OFF, '土日、祝日、会社の休日'],
    ['h', '【勤怠ルール】'],
    ['p', '1. 出勤できない日は、該当日の1週間前までに連絡してください。1週間を切ってからの連絡は欠勤扱いになります。'],
    ['p', '2. 追勤は、前日までに連絡してください。'],
    ['p', '3. 皆勤手当は、25日のシフト確定後に変更していない人が対象です。']
  ];
  var gr = ruleRow;
  guide.forEach(function(it) {
    var cell = sh.getRange(gr, 1);
    if (it[0] === 'title') {
      sh.setRowHeight(gr, 34);
      cell.setValue(it[1]).setFontSize(12).setFontWeight('bold').setBackground('#333333').setFontColor('#FFFFFF');
      sh.getRange(gr, 1, 1, totalCols).setBorder(null, null, true, null, null, null, T.ACCENT, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    } else if (it[0] === 'h') {
      sh.setRowHeight(gr, 30);
      cell.setValue(it[1]).setFontSize(10).setFontWeight('bold').setBackground('#FFFFFF').setFontColor('#333333');
      sh.getRange(gr, 1, 1, totalCols).setBorder(null, null, true, null, null, null, '#1698AB', SpreadsheetApp.BorderStyle.SOLID);
    } else if (it[0] === 'p') {
      sh.setRowHeight(gr, 22);
      cell.setValue(it[1]).setFontSize(10).setFontColor('#4A4A4A');
    } else {
      sh.setRowHeight(gr, 24);
      cell.setValue(it[1]).setBackground(it[2]).setFontWeight('bold').setHorizontalAlignment('center')
        .setBorder(true, true, true, true, null, null, T.LINE, SpreadsheetApp.BorderStyle.SOLID);
      sh.getRange(gr, 2).setValue(it[3]).setFontSize(10).setFontColor('#4A4A4A');
    }
    // 説明の行はAI列まで結合する（記号の行は説明部分だけ）
    if (it[0] === 'sym') sh.getRange(gr, 2, 1, totalCols - 1).merge();
    else sh.getRange(gr, 1, 1, totalCols).merge();
    gr++;
  });

  refreshNameDropdown();
  sh.setFrozenRows(4);
  sh.setFrozenColumns(0);
  renderYearView('', startYear);
  sh.activate();
}

function onEdit(e) {
var sh = e.range.getSheet();
if (sh.getName() !== VIEW_SHEET) return;
var a1 = e.range.getCell(1, 1).getA1Notation();
  // 7行目の部（A7）や基本勤務時間（G7）を直接書き換えたら、_内部データにも保存する
  if (a1 === 'A7' || a1 === 'G7') {
    var pn = sh.getRange('B3').getValue();
    if (!pn) return;
    var src7 = e.source.getSheetByName(SRC_SHEET);
    var idx7 = getRosterLabels(src7).indexOf(pn);
    if (idx7 === -1) return;
    var val7 = String(e.range.getValue() || '').trim();
    if (a1 === 'A7') src7.getRange(idx7 + 2, 2).setValue(val7);
    else src7.getRange(idx7 + 2, 3).setNumberFormat('@').setValue(val7.replace(/^基本勤務時間[\s　]*/, ''));
    drawInfoRow(sh, src7.getRange(idx7 + 2, 1, 1, 3).getDisplayValues()[0]);
    return;
  }
if (a1 === 'B3' || a1 === getYearCell(sh).getA1Notation()) {
var name = sh.getRange('B3').getValue();
var year = getYearCell(sh).getValue();
if (!year) return;
renderYearView(name, year);
return;
}
if (e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;
var row = e.range.getRow();
var col = e.range.getColumn();
if (row < GRID_START_ROW || col < GRID_START_COL) return;
var colOffset = col - GRID_START_COL;
var rowOffset = row - GRID_START_ROW;
var monthCol = Math.floor(colOffset / BLOCK_W);
var monthRow = Math.floor(rowOffset / BLOCK_H);
if (monthCol < 0 || monthCol >= MONTHS_PER_ROW || monthRow < 0 || monthRow >= MONTH_ROWS) return;
var monthIdx = monthRow * MONTHS_PER_ROW + monthCol;
var blockCol = GRID_START_COL + monthCol * BLOCK_W;
var blockRow = GRID_START_ROW + monthRow * BLOCK_H;
var localRow = row - blockRow;
var localCol = col - blockCol;
if (localCol < 0 || localCol > 6) return;
if (localCol === 0 || localCol === 6) {
  // 土日は「追」だけ入力できる
  var wv = String(e.range.getValue() || '').trim();
  var isSt = localRow >= 3 && (localRow - 3) % 2 === 0;
  if (!isSt || (wv !== '' && wv !== '追')) { if (wv !== '') e.range.setValue(''); return; }
}
if (localRow < 3 || (localRow - 3) % 2 !== 0) return;
var weekNum = (localRow - 3) / 2;
var weekdayIdx = localCol;

var pName = sh.getRange('B3').getValue();
var pYear = getYearCell(sh).getValue();
if (!pName || !pYear) { e.range.setValue(''); return; }

var firstDate = new Date(pYear, monthIdx, 1);
var firstWeekday = firstDate.getDay();
var daysInMonth = new Date(pYear, monthIdx+1, 0).getDate();
var d = weekNum*7 + weekdayIdx - firstWeekday + 1;
if (d < 1 || d > daysInMonth) return;

var targetDate = new Date(pYear, monthIdx, d);
var raw = e.range.getValue();
var status = (raw === '' || raw === null || raw === undefined) ? '' : String(raw).trim();
  status = normStatus(status);
  if (status !== ((raw === null || raw === undefined) ? '' : String(raw))) e.range.setValue(status);

saveStatus(pName, targetDate, status);

var dateCell = sh.getRange(blockRow+2+weekNum*2, blockCol+weekdayIdx);
applyStatusStyle(dateCell, e.range, status);
  if (!status) {
    var hol = getOffDays(pYear);
    var wd = targetDate.getDay();
    if (wd === 0 || wd === 6 || hol[pYear + '-' + monthIdx + '-' + d]) { dateCell.setBackground(T.OFF); e.range.setBackground(T.OFF); }
  }
}

// シート上部の「出席自動化」メニューは使用終了（ウェブアプリの「管理」タブで同じことができる）

function refreshView() {
var ss = SpreadsheetApp.getActiveSpreadsheet();
var sh = ss.getSheetByName(VIEW_SHEET);
renderYearView(sh.getRange('B3').getValue(), getYearCell(sh).getValue());
}

function installTriggers() {
ScriptApp.getProjectTriggers().forEach(function(t){
if (t.getHandlerFunction() === 'ensureFutureMonths') ScriptApp.deleteTrigger(t);
});
ScriptApp.newTrigger('ensureFutureMonths').timeBased().onMonthDay(1).atHour(3).create();
SpreadsheetApp.getUi().alert('毎月1日の午前3時に来月の日付を自動作成するよう設定しました。');
}

function getJapanHolidays(year) {
  // 祝日を計算で求める（APIや権限が不要なので、年を変えた瞬間にも反映される）
  var y = year;
  var map = {};
  function key(dt) { return dt.getFullYear() + '-' + dt.getMonth() + '-' + dt.getDate(); }
  function add(m, d, name) { map[y + '-' + m + '-' + d] = name; }
  function nthMonday(m, n) {
    var first = new Date(y, m, 1).getDay();
    return 1 + ((8 - first) % 7) + (n - 1) * 7;
  }
  var base = y - 1980;
  var spring = Math.floor(20.8431 + 0.242194 * base - Math.floor(base / 4));
  var autumn = Math.floor(23.2488 + 0.242194 * base - Math.floor(base / 4));
  add(0, 1, '元日');
  add(0, nthMonday(0, 2), '成人の日');
  add(1, 11, '建国記念の日');
  add(1, 23, '天皇誕生日');
  add(2, spring, '春分の日');
  add(3, 29, '昭和の日');
  add(4, 3, '憲法記念日');
  add(4, 4, 'みどりの日');
  add(4, 5, 'こどもの日');
  add(6, nthMonday(6, 3), '海の日');
  add(7, 11, '山の日');
  add(8, nthMonday(8, 3), '敬老の日');
  add(8, autumn, '秋分の日');
  add(9, nthMonday(9, 2), 'スポーツの日');
  add(10, 3, '文化の日');
  add(10, 23, '勤労感謝の日');
  // 国民の休日：祝日に挟まれた平日
  for (var t = new Date(y, 0, 2); t.getFullYear() === y; t.setDate(t.getDate() + 1)) {
    var prev = new Date(y, t.getMonth(), t.getDate() - 1);
    var next = new Date(y, t.getMonth(), t.getDate() + 1);
    if (!map[key(t)] && t.getDay() !== 0 && map[key(prev)] && map[key(next)]) map[key(t)] = '国民の休日';
  }
  // 振替休日：祝日が日曜なら、次の祝日でない日
  Object.keys(map).forEach(function(k) {
    var p = k.split('-');
    var dt = new Date(Number(p[0]), Number(p[1]), Number(p[2]));
    if (dt.getDay() !== 0) return;
    var sub = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate() + 1);
    while (map[key(sub)]) sub.setDate(sub.getDate() + 1);
    map[key(sub)] = '振替休日';
  });
  return map;
}

function renderYearView(name, year) {
  // 同時に何人かが操作しても表示が混ざらないよう、1回ずつ順番に描画する
  var lock = LockService.getDocumentLock();
  lock.waitLock(25000);
  try {
    renderYearViewInner(name, year);
  } finally {
    lock.releaseLock();
  }
}

function renderYearViewInner(name, year) {
  // 配列でまとめて書き込む（高速）。名前が空なら空のカレンダーを表示
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var view = ss.getSheetByName(VIEW_SHEET);
  var src = ss.getSheetByName(SRC_SHEET);
  var R = BLOCK_H * MONTH_ROWS;
  var C = BLOCK_W * MONTHS_PER_ROW;
  // 下の説明欄（54行目〜）の結合や色を消さないよう、カレンダーの範囲だけ消す
  view.getRange(GRID_START_ROW, GRID_START_COL, R, C).clearContent().clearFormat().clearNote();
  var srcRowIdx = name ? getRosterLabels(src).indexOf(name) : -1;
  var dateRow = [], statusRow = [], noteRow = [];
  drawInfoRow(view, srcRowIdx === -1 ? null : src.getRange(2 + srcRowIdx, 1, 1, 3).getDisplayValues()[0]);
  if (srcRowIdx === -1) {
  } else {
    var srcRow = 2 + srcRowIdx;
    var width = src.getLastColumn() - START_COL_SRC + 1;
    if (width > 0) {
      dateRow = src.getRange(1, START_COL_SRC, 1, width).getValues()[0];
      var sr = src.getRange(srcRow, START_COL_SRC, 1, width);
      statusRow = sr.getValues()[0];
      noteRow = sr.getNotes()[0];
    }
  }
  var byDate = {};
  for (var i = 0; i < dateRow.length; i++) {
    var dv = dateRow[i];
    if (dv instanceof Date) byDate[dv.getFullYear() + '-' + dv.getMonth() + '-' + dv.getDate()] = i;
  }
  var holidays = getOffDays(year);
  var keys = ['vals', 'bgs', 'fcs', 'fws', 'fss', 'has', 'notes', 'dvs'];
  var defs = ['', null, T.INK, 'normal', 10, 'center', '', null];
  var g = {};
  keys.forEach(function(k, ki) {
    g[k] = [];
    for (var r = 0; r < R; r++) { var row = []; for (var c = 0; c < C; c++) row.push(defs[ki]); g[k].push(row); }
  });
  var blocks = [];
  for (var mo = 0; mo < 12; mo++) {
    var r0 = Math.floor(mo / MONTHS_PER_ROW) * BLOCK_H;
    var c0 = (mo % MONTHS_PER_ROW) * BLOCK_W;
    blocks.push([r0, c0, drawMonth(g, r0, c0, mo, year, byDate, statusRow, noteRow, holidays)]);
  }
  var grid = view.getRange(GRID_START_ROW, GRID_START_COL, R, C);
  grid.setFontFamily(T.FONT).setVerticalAlignment('middle');
  grid.setValues(g.vals);
  grid.setBackgrounds(g.bgs);
  grid.setFontColors(g.fcs);
  grid.setFontWeights(g.fws);
  grid.setFontSizes(g.fss);
  grid.setHorizontalAlignments(g.has);
  grid.setNotes(g.notes);
  blocks.forEach(function(b) {
    var top = GRID_START_ROW + b[0];
    var left = GRID_START_COL + b[1];
    view.getRange(top, left, 1, 7).setBorder(null, null, true, null, null, null, T.ACCENT, SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    view.getRange(top + 1, left, 1 + b[2] * 2, 7).setBorder(true, true, true, true, true, null, T.LINE, SpreadsheetApp.BorderStyle.SOLID);
    for (var w = 0; w < b[2]; w++) {
      view.getRange(top + 2 + w * 2, left, 2, 7).setBorder(true, null, null, null, true, null, T.LINE, SpreadsheetApp.BorderStyle.SOLID);
    }
  });
  // 日付の下（入力マス）にドロップダウン。名前が選ばれている時だけ、土日以外のマスに付ける
  if (srcRowIdx !== -1) {
    var dvRule = SpreadsheetApp.newDataValidation().requireValueInList(['○', '×', '欠', '遅', '追', '有'], true).setAllowInvalid(true).build();
    var dvRuleWe = SpreadsheetApp.newDataValidation().requireValueInList(['追'], true).setAllowInvalid(true).build();
    for (var rr = 0; rr < R; rr++) for (var cc = 0; cc < C; cc++) if (g.dvs[rr][cc] === 1) g.dvs[rr][cc] = dvRule; else if (g.dvs[rr][cc] === 2) g.dvs[rr][cc] = dvRuleWe;
  }
  else { for (var rr2 = 0; rr2 < R; rr2++) for (var cc2 = 0; cc2 < C; cc2++) g.dvs[rr2][cc2] = null; }
  grid.setDataValidations(g.dvs);
}

function drawMonth(g, r0, c0, monthIdx, year, byDate, statusRow, noteRow, holidays) {
  g.vals[r0][c0] = (monthIdx + 1) + '月';
  g.fws[r0][c0] = 'bold';
  g.fcs[r0][c0] = T.ACCENT;
  g.fss[r0][c0] = 12;
  g.has[r0][c0] = 'left';
  for (var w = 0; w < 7; w++) {
    g.bgs[r0 + 1][c0 + w] = T.HEAD_BG;
    g.vals[r0 + 1][c0 + w] = WEEKDAYS[w];
    g.fws[r0 + 1][c0 + w] = 'bold';
    g.fss[r0 + 1][c0 + w] = 9;
    g.fcs[r0 + 1][c0 + w] = w === 0 ? T.SUN : (w === 6 ? T.SAT : T.MUTED);
  }
  var firstWeekday = new Date(year, monthIdx, 1).getDay();
  var daysInMonth = new Date(year, monthIdx + 1, 0).getDate();
  var weeksUsed = Math.ceil((firstWeekday + daysInMonth) / 7);
  for (var d = 1; d <= daysInMonth; d++) {
    var weekdayIdx = (firstWeekday + d - 1) % 7;
    var weekNum = Math.floor((firstWeekday + d - 1) / 7);
    var dr = r0 + 2 + weekNum * 2;
    var sr = dr + 1;
    var col = c0 + weekdayIdx;
    var k = year + '-' + monthIdx + '-' + d;
    var idx = byDate.hasOwnProperty(k) ? byDate[k] : -1;
    var status = idx === -1 ? '' : statusRow[idx];
    status = (status === null || status === undefined) ? '' : String(status).trim();
    status = normStatus(status);
    var note = idx === -1 ? '' : (noteRow[idx] || '');
    var holidayName = holidays[k];
    var isOffDay = (weekdayIdx === 0 || weekdayIdx === 6 || !!holidayName);
    var textColor = T.INK;
    if (weekdayIdx === 6) textColor = T.SAT;
    if (weekdayIdx === 0 || holidayName) textColor = T.SUN;
    var bg;
    if (!status) bg = isOffDay ? T.OFF : null;
    else if (status === '×') bg = T.ST_X;
  else if (status === '欠') bg = T.ST_ABS;
    else if (status === '遅') bg = T.ST_LATE;
    else if (status === '追') bg = T.ST_ADD;
    else if (status === '有') bg = T.ST_PAID;
    else bg = T.ST_O;
    g.vals[dr][col] = d; g.fws[dr][col] = 'bold'; g.fcs[dr][col] = textColor; g.bgs[dr][col] = bg; g.notes[dr][col] = holidayName || '';
    g.dvs[sr][col] = (weekdayIdx !== 0 && weekdayIdx !== 6) ? 1 : 2;
    g.vals[sr][col] = status; g.fcs[sr][col] = T.INK; g.bgs[sr][col] = bg; g.notes[sr][col] = note;
  }
  return weeksUsed;
}

function resetView() {
  // 開いた時は誰も選択されていない状態で、翌月が属する年の空カレンダーを表示
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VIEW_SHEET);
  if (!sh) return;
  var now = new Date();
  var y = new Date(now.getFullYear(), now.getMonth() + 1, 1).getFullYear();
  refreshNameDropdown();
  sh.getRange('B3').setValue('');
  getYearCell(sh).setValue(y);
  renderYearView('', y);
  sh.activate();
}

function normStatus(s) {
  // o や x など、似た記号を ○ と × にそろえる
  var t = String(s || '').trim();
  if (['o', 'O', 'ｏ', 'Ｏ', '〇', '○', '◯'].indexOf(t) >= 0) return '○';
  if (['x', 'X', 'ｘ', 'Ｘ', '×', '✕', '✖', 'バツ'].indexOf(t) >= 0) return '×';
  return t;
}

function getYearCell(sh) {
  // 年のセル。結合されていれば結合範囲の左上を返す
  var r = sh.getRange(3, 13);
  var mr = r.getMergedRanges();
  return mr.length ? mr[0].getCell(1, 1) : r;
}

// 従業員の情報を変更する画面
// ===== ウェブアプリ版（各自のブラウザで開くので、同時に入力しても混ざらない） =====
var SS_ID = 'YOUR_SPREADSHEET_ID'; // 使うスプレッドシートのID

function doGet(e) {
  if (e && e.parameter && e.parameter.test === '1') {
    if (!wa_isAdmin_()) return HtmlService.createHtmlOutput('管理者だけが使えます。');
    return HtmlService.createHtmlOutputFromFile('Test').setTitle('同時入力テスト');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('シフト管理カレンダー')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function wa_readSrc_() {
  var sh = SpreadsheetApp.openById(SS_ID).getSheetByName(SRC_SHEET);
  var vals = sh.getDataRange().getValues();
  var all = sh.getDataRange().getNotes();
  var notes = all.map(function(r) { return [r[0]]; });
  return { sh: sh, vals: vals, notes: notes, all: all };
}

// 名前のセルのメモが「アーカイブ」か、以前の「退職」で始まる人は一覧から外す
function isArchived_(note) {
  var s = String(note || '');
  return s.indexOf('アーカイブ') === 0 || s.indexOf('退職') === 0;
}

function wa_people_(src) {
  // アーカイブ（以前は「退職」）のメモが付いていない人だけ
  var out = [];
  for (var r = 1; r < src.vals.length; r++) {
    var name = String(src.vals[r][0] || '').trim();
    if (!name) continue;
    if (isArchived_(src.notes[r][0])) continue;
    out.push({ row: r, name: name, dept: String(src.vals[r][1] || '').trim(), hours: String(src.vals[r][2] || '').trim() });
  }
  return out;
}

function wa_cols_(src, year, month) {
  // 見出しの日付から列を探す。month を省略すると1年分（キーは 月-日）
  var map = {};
  var head = src.vals[0];
  for (var c = START_COL_SRC - 1; c < head.length; c++) {
    var h = head[c];
    if (!(h instanceof Date) || h.getFullYear() !== year) continue;
    if (month === undefined) map[h.getMonth() + '-' + h.getDate()] = c;
    else if (h.getMonth() === month) map[h.getDate()] = c;
  }
  return map;
}

function wa_val_(v) {
  return normStatus(v === null || v === undefined ? '' : String(v).trim());
}

function wa_getInit(saved) {
  var src = wa_readSrc_();
  var now = new Date();
  var next = new Date(now.getFullYear(), now.getMonth() + 1, 1);
  var out = {
    names: wa_people_(src).map(function(p) { return { name: p.name, dept: p.dept, hours: p.hours }; }),
    today: now.getFullYear() + '-' + now.getMonth() + '-' + now.getDate(),
    year: next.getFullYear(),
    cy: now.getFullYear(),
    cm: now.getMonth(),
    isAdmin: wa_isAdmin_()
  };
  // 前回選んだ名前があれば、その人のカレンダーも一緒に返す（読み込みを1回で済ませる）
  if (saved) {
    try { out.person = { name: String(saved), year: out.year, data: wa_personData_(src, String(saved), out.year) }; } catch (er) {}
  }
  try { out.online = wa_touch_(); } catch (er) { out.online = []; }
  return out;
}

function wa_personData_(src, name, year) {
  var p = wa_people_(src).filter(function(x) { return x.name === name; })[0];
  if (!p) throw new Error('名前が見つかりません。');
  var cols = wa_cols_(src, year);
  var st = {};
  var mm = {};
  for (var k in cols) {
    var v = wa_val_(src.vals[p.row][cols[k]]); if (v) st[k] = v;
    var n = String(src.all[p.row][cols[k]] || '').trim(); if (n) mm[k] = n;
  }
  var off = {};
  var od = getOffDays(year);
  for (var key in od) { var q = key.split('-'); off[q[1] + '-' + q[2]] = od[key]; }
  return { status: st, memo: mm, off: off };
}

function wa_getPerson(name, year) {
  return wa_personData_(wa_readSrc_(), name, year);
}

// ---------- 今使っている人 ----------
// 画面を開いている人が20秒ごとに知らせる。1分間知らせがない人は一覧から外す
function wa_ping() {
  return wa_touch_();
}

function wa_touch_() {
  var me = wa_me_();
  var cache = CacheService.getScriptCache();
  var now = Date.now();
  var map = {};
  try { map = JSON.parse(cache.get('ONLINE') || '{}'); } catch (er) { map = {}; }
  if (me) map[me] = now;
  var live = {};
  for (var k in map) if (now - map[k] < 60000) live[k] = map[k];
  cache.put('ONLINE', JSON.stringify(live), 600);
  var em = wa_emails_(), rev = {}, an = wa_adminNames_();
  for (var n in em) if (em[n]) rev[String(em[n]).toLowerCase()] = n;
  return Object.keys(live).sort().map(function(e) {
    return { name: rev[e] || an[e] || e.split('@')[0], me: e === me };
  });
}

function wa_getMonth(year, month) {
  var src = wa_readSrc_();
  var cols = wa_cols_(src, year, month);
  var people = wa_people_(src).map(function(p) {
    var st = {};
    var mm = {};
    for (var d in cols) {
      var v = wa_val_(src.vals[p.row][cols[d]]); if (v) st[d] = v;
      var n = String(src.all[p.row][cols[d]] || '').trim(); if (n) mm[d] = n;
    }
    return { name: p.name, dept: p.dept, st: st, mm: mm };
  });
  var off = {};
  var od = getOffDays(year);
  for (var key in od) { var q = key.split('-'); if (Number(q[1]) === month) off[q[2]] = od[key]; }
  return { people: people, off: off };
}

function wa_save(name, year, month, day, status) {
  var r = wa_saveBatch(name, [{ y: year, m: month, d: day, st: status }])[0];
  if (!r.ok) throw new Error(r.err);
  return r.st;
}

function wa_saveBatch(name, items) {
  // まとめて保存する。違うマスへの書き込みはロックなしで同時に進むので、待ち行列にならない
  if (!items || !items.length) return [];
  var sh = SpreadsheetApp.openById(SS_ID).getSheetByName(SRC_SHEET);
  var nameRange = sh.getRange(1, 1, sh.getLastRow(), 1);
  var names = nameRange.getDisplayValues(), notes = nameRange.getNotes();
  var row = -1;
  for (var r = 1; r < names.length; r++) {
    if (String(names[r][0]).trim() === name && !isArchived_(notes[r][0])) { row = r + 1; break; }
  }
  if (row === -1) throw new Error('名前が見つかりません。');
  var head = wa_headMap_(sh);
  var out = [];
  items.forEach(function(it) {
    // st があれば記号を、memo があればメモ（セルのメモ）を保存する。メモだけの保存もできる
    var hasSt = it.st !== undefined && it.st !== null;
    var hasMemo = it.memo !== undefined && it.memo !== null;
    var st = hasSt ? normStatus(String(it.st).trim()) : '';
    if (hasSt && ['', '○', '×', '欠', '遅', '追', '有'].indexOf(st) === -1) { out.push({ ok: false, err: '使えない記号です。' }); return; }
    var date = new Date(it.y, it.m, it.d), wd = date.getDay();
    if (hasSt && (wd === 0 || wd === 6) && st !== '' && st !== '追') { out.push({ ok: false, err: '土日は「追」だけ入力できます。' }); return; }
    var col = head[dateKey(date)];
    if (!col) { head = wa_ensureMonth_(sh, it.y, it.m); col = head[dateKey(date)]; }
    var cell = sh.getRange(row, col);
    if (hasSt) cell.setValue(st);
    var memo = '';
    if (hasMemo) { memo = String(it.memo).replace(/\s+/g, ' ').trim().slice(0, 100); cell.setNote(memo); }
    out.push({ ok: true, st: st, memo: memo });
  });
  return out;
}

function wa_headMap_(sh) {
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0], map = {};
  for (var c = START_COL_SRC - 1; c < head.length; c++) if (head[c] instanceof Date) map[dateKey(head[c])] = c + 1;
  return map;
}

function wa_ensureMonth_(sh, y, m) {
  // 日付の列を作る時だけロックする。同じ日付の列が二重にできないように、ロックの中でもう一度確かめる
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var map = wa_headMap_(sh), days = new Date(y, m + 1, 0).getDate(), missing = false;
    for (var d = 1; d <= days; d++) if (!map[dateKey(new Date(y, m, d))]) { missing = true; break; }
    if (missing) {
      writeDateColumns(sh, new Date(y, m, 1), new Date(y, m, days));
      SpreadsheetApp.flush();
      map = wa_headMap_(sh);
    }
    return map;
  } finally {
    lock.releaseLock();
  }
}

// ===== ウェブアプリの管理機能（管理者として登録した人だけ使える） =====
function wa_me_() {
  return String(Session.getActiveUser().getEmail() || '').toLowerCase();
}

function wa_owner_() {
  return String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
}

function wa_admins_() {
  // 管理者の一覧。ウェブアプリの持ち主はいつも管理者
  var raw = PropertiesService.getScriptProperties().getProperty('ADMINS');
  var list = raw ? JSON.parse(raw) : [];
  var owner = wa_owner_();
  if (owner && list.indexOf(owner) === -1) list.unshift(owner);
  return list;
}

function wa_isAdmin_() {
  var me = wa_me_();
  return !!me && wa_admins_().indexOf(me) !== -1;
}

function wa_needAdmin_() {
  if (!wa_isAdmin_()) throw new Error('管理者だけが使える機能です。');
}

function wa_withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function wa_getYearSummary(year) {
  // 年間集計：人ごと、月ごとに [○, ×, 欠, 遅, 追] の数を返す
  wa_needAdmin_();
  var src = wa_readSrc_();
  var cols = wa_cols_(src, year);
  var idx = { '○': 0, '×': 1, '欠': 2, '遅': 3, '追': 4, '有': 5 };
  var people = wa_people_(src).map(function(p) {
    var months = [];
    for (var i = 0; i < 12; i++) months.push([0, 0, 0, 0, 0, 0]);
    for (var k in cols) {
      var v = wa_val_(src.vals[p.row][cols[k]]);
      if (idx.hasOwnProperty(v)) months[Number(k.split('-')[0])][idx[v]]++;
    }
    return { name: p.name, dept: p.dept, m: months };
  });
  return { people: people };
}

function wa_getYearAll(year) {
  // ダウンロード用：全員の1年分の記号とメモ
  wa_needAdmin_();
  var src = wa_readSrc_();
  var cols = wa_cols_(src, year);
  var people = wa_people_(src).map(function(p) {
    var st = {}, mm = {};
    for (var k in cols) {
      var v = wa_val_(src.vals[p.row][cols[k]]); if (v) st[k] = v;
      var n = String(src.all[p.row][cols[k]] || '').trim(); if (n) mm[k] = n;
    }
    return { name: p.name, dept: p.dept, st: st, mm: mm };
  });
  var off = {};
  var od = getOffDays(year);
  for (var key in od) { var q = key.split('-'); off[q[1] + '-' + q[2]] = od[key]; }
  return { people: people, off: off };
}

function wa_adminData() {
  wa_needAdmin_();
  var src = wa_readSrc_(), em = wa_emails_();
  return {
    people: wa_people_(src).map(function(p) { return { row: p.row + 1, name: p.name, dept: p.dept, hours: p.hours, email: em[p.name] || '' }; }),
    notifyMode: notifyMode_(),
    holidays: getCompanyHolidaysForDialog(),
    admins: wa_admins_(),
    adminNames: wa_adminNames_(),
    owner: wa_owner_(),
    me: wa_me_()
  };
}

function wa_addEmployee(p) {
  wa_needAdmin_();
  var name = String(p.name || '').trim();
  if (!name) throw new Error('名前を入力してください。');
  var newEmail = wa_cleanEmail_(p.email);
  return wa_withLock_(function() {
    var src = SpreadsheetApp.openById(SS_ID).getSheetByName(SRC_SHEET);
    var names = getRosterLabels(src);
    if (findRosterIndex(names, name) !== -1) throw new Error('「' + name + '」はすでに登録されています。');
    var row = names.length + 2;
    src.getRange(row, 1, 1, 3).clearNote().setFontColor(null).setNumberFormat('@')
      .setValues([[name, String(p.dept || '').trim(), String(p.hours || '').trim()]]);
    refreshNameDropdown();
    if (newEmail) { var em = wa_emails_(); em[name] = newEmail; wa_saveEmails_(em); }
    return '「' + name + '」を追加しました。';
  });
}

function wa_editEmployee(p) {
  wa_needAdmin_();
  var newEmail = p.email != null ? wa_cleanEmail_(p.email) : null;
  return wa_withLock_(function() {
    var t = saveEmployeeEdit(p);
    var newName = p.name != null ? String(p.name).trim() : p.oldName;
    if (newEmail !== null || newName !== p.oldName) {
      var em = wa_emails_(), keep = newEmail !== null ? newEmail : (em[p.oldName] || '');
      delete em[p.oldName];
      if (keep) em[newName] = keep;
      wa_saveEmails_(em);
    }
    return t;
  });
}

// ===== Slack 通知用のメールアドレス（スクリプト プロパティ EMAILS に 名前: メール で保存） =====
function wa_emails_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('EMAILS') || '{}'); } catch (e) { return {}; }
}
function wa_saveEmails_(m) { PropertiesService.getScriptProperties().setProperty('EMAILS', JSON.stringify(m)); }
function wa_cleanEmail_(e) {
  e = String(e || '').trim().toLowerCase();
  if (e && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) throw new Error('メールアドレスの形が正しくありません。');
  return e;
}

function wa_retireEmployee(name) {
  wa_needAdmin_();
  return wa_withLock_(function() {
    var ss = SpreadsheetApp.openById(SS_ID);
    var src = ss.getSheetByName(SRC_SHEET);
    var idx = getRosterLabels(src).indexOf(name);
    if (idx === -1) throw new Error('「' + name + '」が見つかりません。');
    var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy/MM/dd');
    src.getRange(idx + 2, 1).setNote('アーカイブ ' + today).setFontColor('#9CA3AF');
    refreshNameDropdown();
    var view = ss.getSheetByName(VIEW_SHEET);
    if (view && view.getRange('B3').getValue() === name) {
      view.getRange('B3').setValue('');
      renderYearView('', getYearCell(view).getValue());
    }
    return '「' + name + '」をアーカイブしました。出席の記録は残ります。';
  });
}

function wa_addCompanyHoliday(p) {
  wa_needAdmin_();
  return wa_withLock_(function() { return addCompanyHoliday(p); });
}

function wa_deleteCompanyHoliday(row) {
  wa_needAdmin_();
  return wa_withLock_(function() { return deleteCompanyHoliday(row); });
}

function wa_setAdmins(list, addNames) {
  wa_needAdmin_();
  var owner = wa_owner_();
  var clean = [];
  (list || []).forEach(function(e) {
    e = String(e || '').trim().toLowerCase();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) throw new Error('メールアドレスの形が正しくありません：' + e);
    if (e !== owner && clean.indexOf(e) === -1) clean.push(e);
  });
  PropertiesService.getScriptProperties().setProperty('ADMINS', JSON.stringify(clean));
  // 管理者の名前。外した人の名前は消す
  var names = wa_adminNames_(), keep = {};
  for (var k in (addNames || {})) names[String(k).toLowerCase()] = wa_cleanName_(addNames[k]);
  for (var e2 in names) if (names[e2] && (e2 === owner || clean.indexOf(e2) !== -1)) keep[e2] = names[e2];
  wa_saveAdminNames_(keep);
  return wa_admins_();
}

function wa_adminNames_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('ADMIN_NAMES') || '{}'); } catch (er) { return {}; }
}
function wa_saveAdminNames_(m) { PropertiesService.getScriptProperties().setProperty('ADMIN_NAMES', JSON.stringify(m)); }
function wa_cleanName_(s) { return String(s || '').replace(/\s+/g, ' ').trim().slice(0, 30); }

function wa_setAdminName(email, name) {
  wa_needAdmin_();
  email = String(email || '').trim().toLowerCase();
  if (wa_admins_().indexOf(email) === -1) throw new Error('管理者に登録されていません。');
  var names = wa_adminNames_();
  name = wa_cleanName_(name);
  if (name) names[email] = name; else delete names[email];
  wa_saveAdminNames_(names);
  return names;
}

// ===== 同時入力テスト用（2030年のデータだけを使う。テスト後に削除する） =====
var TEST_YEAR = 2030;

function wa_testColumns() {
  wa_needAdmin_();
  var sh = SpreadsheetApp.openById(SS_ID).getSheetByName(SRC_SHEET);
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var cols = 0, keys = {};
  head.forEach(function(h) { if (h instanceof Date && h.getFullYear() === TEST_YEAR) { cols++; keys[dateKey(h)] = 1; } });
  return { columns: cols, distinctDates: Object.keys(keys).length };
}

function wa_testCleanup() {
  wa_needAdmin_();
  return wa_withLock_(function() {
    var sh = SpreadsheetApp.openById(SS_ID).getSheetByName(SRC_SHEET);
    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    var n = 0;
    for (var c = head.length - 1; c >= START_COL_SRC - 1; c--) {
      if (head[c] instanceof Date && head[c].getFullYear() === TEST_YEAR) { sh.deleteColumn(c + 1); n++; }
    }
    return n;
  });
}

// ===== 会社の休日（年末年始など）。メニューから毎年設定する =====
var COMPANY_SHEET = '_会社休日';

function ymdParts_(val, tz) {
  // セルの値（日付または 2026/12/26 のような文字）を [年, 月(0始まり), 日] にする
  if (val instanceof Date) {
    var p = Utilities.formatDate(val, tz, 'yyyy-M-d').split('-');
    return [Number(p[0]), Number(p[1]) - 1, Number(p[2])];
  }
  var mm = String(val || '').trim().match(/^(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  return mm ? [Number(mm[1]), Number(mm[2]) - 1, Number(mm[3])] : null;
}

function getCompanyHolidayList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(COMPANY_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  var tz = ss.getSpreadsheetTimeZone();
  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  var out = [];
  vals.forEach(function(r, i) {
    var s = ymdParts_(r[0], tz);
    if (!s) return;
    var e = ymdParts_(r[1], tz) || s;
    var sd = new Date(s[0], s[1], s[2]), ed = new Date(e[0], e[1], e[2]);
    if (ed < sd) { var tmp = sd; sd = ed; ed = tmp; }
    out.push({ row: i + 2, start: sd, end: ed, name: String(r[2] || '').trim() || '会社休日' });
  });
  return out;
}

function getOffDays(year) {
  // 祝日に会社の休日を足したもの。キーは 年-月(0始まり)-日
  var map = getJapanHolidays(year);
  getCompanyHolidayList().forEach(function(h) {
    var n = 0;
    for (var d = new Date(h.start); d <= h.end && n < 400; d.setDate(d.getDate() + 1), n++) {
      if (d.getFullYear() !== year) continue;
      var k = d.getFullYear() + '-' + d.getMonth() + '-' + d.getDate();
      map[k] = map[k] ? map[k] + '、' + h.name : h.name;
    }
  });
  return map;
}

function companyHolidayDialog() {
  var html = HtmlService.createHtmlOutput(COMPANY_DIALOG_HTML).setWidth(440).setHeight(470);
  SpreadsheetApp.getUi().showModalDialog(html, '会社の休日を設定');
}

function getCompanyHolidaysForDialog() {
  function f(d) { return d.getFullYear() + '/' + ('0' + (d.getMonth() + 1)).slice(-2) + '/' + ('0' + d.getDate()).slice(-2); }
  return getCompanyHolidayList().map(function(h) {
    return { row: h.row, start: f(h.start), end: f(h.end), name: h.name };
  }).sort(function(a, b) { return a.start < b.start ? -1 : a.start > b.start ? 1 : 0; });
}

function addCompanyHoliday(p) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s = ymdParts_(p.start), e = ymdParts_(p.end || p.start);
  if (!s || !e) throw new Error('日付を入力してください。');
  var sd = new Date(s[0], s[1], s[2]), ed = new Date(e[0], e[1], e[2]);
  if (ed < sd) throw new Error('終了日が開始日より前になっています。');
  if ((ed - sd) / 86400000 > 60) throw new Error('期間が長すぎます。60日以内で入力してください。');
  function f(d) { return d.getFullYear() + '/' + ('0' + (d.getMonth() + 1)).slice(-2) + '/' + ('0' + d.getDate()).slice(-2); }
  var sh = ss.getSheetByName(COMPANY_SHEET);
  if (!sh) {
    sh = ss.insertSheet(COMPANY_SHEET);
    sh.getRange(1, 1, 1, 3).setValues([['開始日', '終了日', '名前']]).setFontWeight('bold');
    sh.hideSheet();
  }
  var row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 3).setNumberFormat('@').setValues([[f(sd), f(ed), String(p.name || '').trim() || '会社休日']]);
  refreshAfterCompanyHoliday_();
  return getCompanyHolidaysForDialog();
}

function deleteCompanyHoliday(row) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(COMPANY_SHEET);
  if (sh && row >= 2 && row <= sh.getLastRow()) sh.deleteRow(row);
  refreshAfterCompanyHoliday_();
  return getCompanyHolidaysForDialog();
}

function refreshAfterCompanyHoliday_() {
  var view = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(VIEW_SHEET);
  if (!view) return;
  var y = getYearCell(view).getValue();
  if (y) renderYearView(view.getRange('B3').getValue(), y);
  view.activate();
}

var COMPANY_DIALOG_HTML = '<!DOCTYPE html><html><head><base target="_top"><style>'
  + 'body{font-family:"Noto Sans JP",sans-serif;font-size:13px;color:#1F2937;margin:0;padding:4px 6px}'
  + 'label{display:block;font-weight:bold;font-size:12px;margin:10px 0 4px}'
  + 'input{box-sizing:border-box;width:100%;padding:7px 8px;border:1px solid #D1D5DB;border-radius:6px;font-size:13px;font-family:inherit}'
  + '.row{display:flex;gap:8px}.row>div{flex:1}'
  + '.btn{border:none;border-radius:6px;padding:8px 16px;font-weight:bold;cursor:pointer;font-family:inherit;font-size:13px}'
  + '.add{background:#1698AB;color:#fff;margin-top:12px;width:100%}.btn:disabled{opacity:.6;cursor:default}'
  + '#list{border-top:1px solid #E5E7EB;max-height:170px;overflow:auto}'
  + '.item{display:flex;align-items:center;justify-content:space-between;padding:7px 2px;border-bottom:1px solid #E5E7EB}'
  + '.d{font-weight:bold}.n{color:#6B7280;font-size:12px}'
  + '.del{background:#fff;border:1px solid #DC2626;color:#DC2626;padding:4px 10px;font-size:12px}'
  + '.empty{color:#9CA3AF;padding:10px 2px}#msg{min-height:18px;margin-top:8px;font-size:12px}'
  + '.foot{text-align:right;margin-top:12px}.close{background:#fff;border:1px solid #D1D5DB;color:#333}'
  + '</style></head><body>'
  + '<div class="row"><div><label>開始日</label><input type="date" id="s"></div><div><label>終了日</label><input type="date" id="e"></div></div>'
  + '<label>名前</label><input type="text" id="n" placeholder="例：年末年始休暇">'
  + '<button class="btn add" id="add">追加</button><div id="msg"></div>'
  + '<label>登録済みの会社の休日</label><div id="list"><div class="empty">読み込み中…</div></div>'
  + '<div class="foot"><button class="btn close" onclick="google.script.host.close()">閉じる</button></div>'
  + '<script>'
  + 'var m=document.getElementById("msg");'
  + 'function show(d){var l=document.getElementById("list");l.innerHTML="";if(!d.length){l.innerHTML="<div class=\'empty\'>まだ登録されていません</div>";return;}'
  + 'd.forEach(function(h){var it=document.createElement("div");it.className="item";var t=document.createElement("div");'
  + 'var a=document.createElement("div");a.className="d";a.textContent=h.start+(h.end!==h.start?" 〜 "+h.end:"");'
  + 'var b=document.createElement("div");b.className="n";b.textContent=h.name;t.appendChild(a);t.appendChild(b);'
  + 'var x=document.createElement("button");x.className="btn del";x.textContent="削除";'
  + 'x.onclick=function(){x.disabled=true;m.style.color="#333";m.textContent="削除中…";'
  + 'google.script.run.withSuccessHandler(function(r){show(r);m.style.color="#1698AB";m.textContent="削除しました："+h.name;})'
  + '.withFailureHandler(function(er){x.disabled=false;m.style.color="#DC2626";m.textContent=er.message;}).deleteCompanyHoliday(h.row);};'
  + 'it.appendChild(t);it.appendChild(x);l.appendChild(it);});}'
  + 'document.getElementById("s").onchange=function(){var e=document.getElementById("e");if(!e.value)e.value=this.value;};'
  + 'document.getElementById("add").onclick=function(){var s=document.getElementById("s").value,e=document.getElementById("e").value||s,n=document.getElementById("n").value;'
  + 'if(!s){m.style.color="#DC2626";m.textContent="開始日を入力してください。";return;}'
  + 'var btn=this;btn.disabled=true;m.style.color="#333";m.textContent="保存中…";'
  + 'google.script.run.withSuccessHandler(function(r){show(r);btn.disabled=false;m.style.color="#1698AB";m.textContent="追加しました。カレンダーにも反映しました。";'
  + 'document.getElementById("s").value="";document.getElementById("e").value="";document.getElementById("n").value="";})'
  + '.withFailureHandler(function(er){btn.disabled=false;m.style.color="#DC2626";m.textContent=er.message;})'
  + '.addCompanyHoliday({start:s,end:e,name:n});};'
  + 'google.script.run.withSuccessHandler(show).getCompanyHolidaysForDialog();'
  + '</scr' + 'ipt></body></html>';

var EDIT_DIALOG_HTML = `<!DOCTYPE html><html><head><base target="_top"><style>
body{font-family:'Noto Sans JP',sans-serif;color:#333;margin:0;padding:4px 16px 16px;font-size:13px}
label{display:block;font-weight:bold;margin:12px 0 6px}
select,input{width:100%;box-sizing:border-box;padding:8px;border:1px solid #ccc;border-radius:6px;font-size:14px}
.btns{display:flex;gap:8px}
.tg{flex:1;padding:10px 0;border:1px solid #1698AB;background:#fff;color:#1698AB;border-radius:6px;cursor:pointer;font-weight:bold;font-size:13px}
.tg.on{background:#1698AB;color:#fff}
.field{display:none}
.cur{color:#888;font-size:12px;margin-top:4px}
.foot{margin-top:18px;display:flex;justify-content:flex-end;gap:8px}
.save{background:#333;color:#fff;border:none;padding:10px 18px;border-radius:6px;cursor:pointer;font-weight:bold}
.cancel{background:#fff;border:1px solid #ccc;padding:10px 18px;border-radius:6px;cursor:pointer}
.msg{margin-top:10px;color:#D64545;min-height:18px}
</style></head><body>
<label>変更する人</label>
<select id="who"><option value="">読み込み中…</option></select>
<label>変更する項目（押した項目だけ変わります）</label>
<div class="btns"><button class="tg" data-f="name">名前</button><button class="tg" data-f="dept">部</button><button class="tg" data-f="hours">基本勤務時間</button></div>
<div class="field" id="f-name"><label>新しい名前</label><input id="name"><div class="cur" id="c-name"></div></div>
<div class="field" id="f-dept"><label>新しい部</label><input id="dept" list="depts"><datalist id="depts"></datalist><div class="cur" id="c-dept"></div></div>
<div class="field" id="f-hours"><label>新しい基本勤務時間</label><input id="hours" placeholder="例：10:00-19:00"><div class="cur" id="c-hours"></div></div>
<div class="msg" id="msg"></div>
<div class="foot"><button class="cancel" onclick="google.script.host.close()">キャンセル</button><button class="save" id="save">保存</button></div>
<script>
var list=[];var on={};
function cur(){var r=document.getElementById('who').value;for(var i=0;i<list.length;i++){if(String(list[i].row)===r)return list[i];}return null;}
function fill(){var p=cur();['name','dept','hours'].forEach(function(f){document.getElementById(f).value=p?p[f]:'';document.getElementById('c-'+f).textContent=p?('今：'+(p[f]||'なし')):'';});}
function load(sel){google.script.run.withSuccessHandler(function(d){list=d;var s=document.getElementById('who');s.innerHTML='<option value="">選んでください</option>';var depts={};d.forEach(function(p){var o=document.createElement('option');o.value=p.row;o.textContent=p.name+(p.dept?'　（'+p.dept+'）':'');s.appendChild(o);if(p.dept)depts[p.dept]=1;});var dl=document.getElementById('depts');dl.innerHTML='';Object.keys(depts).forEach(function(k){var o=document.createElement('option');o.value=k;dl.appendChild(o);});if(sel){s.value=String(sel);fill();}}).getEmployeeListForDialog();}
load();
document.getElementById('who').onchange=fill;
document.querySelectorAll('.tg').forEach(function(b){b.onclick=function(){var f=b.getAttribute('data-f');on[f]=!on[f];b.classList.toggle('on',on[f]);document.getElementById('f-'+f).style.display=on[f]?'block':'none';};});
document.getElementById('save').onclick=function(){var p=cur();var m=document.getElementById('msg');if(!p){m.textContent='変更する人を選んでください。';return;}if(!on.name&&!on.dept&&!on.hours){m.textContent='変更する項目を押してください。';return;}var pl={row:p.row,oldName:p.name};['name','dept','hours'].forEach(function(f){if(on[f])pl[f]=document.getElementById(f).value;});var btn=this;btn.disabled=true;m.style.color='#333';m.textContent='保存中…';google.script.run.withSuccessHandler(function(t){m.style.color='#1698AB';m.textContent=t;btn.disabled=false;load(p.row);}).withFailureHandler(function(e){btn.disabled=false;m.style.color='#D64545';m.textContent=e.message;}).saveEmployeeEdit(pl);};
</script></body></html>`;

// シフト管理カレンダーのロゴ画像（JPEG, base64）
var LOGO_B64 = ''; // シート上部に表示するロゴ画像（JPEG, base64）。空ならロゴなし


// ===== Slack の未入力通知（ワークフローの Webhook に email と text を送ると、その人に DM が届く） =====
function slackHook_() { return PropertiesService.getScriptProperties().getProperty('SLACK_HOOK') || ''; }
function slackSend_(email, text) {
  var url = slackHook_();
  if (!url) throw new Error('Slack の通知先が設定されていません。');
  var res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify({ email: email, text: text }), muteHttpExceptions: true });
  return res.getResponseCode();
}
function slackTest() {
  // 最初に一度だけ実行する。通知先を保存して、実行した本人にテストの DM を送る
  var p = PropertiesService.getScriptProperties();
  // 通知先 URL はスクリプト プロパティ SLACK_HOOK に保存済み
  var code = slackSend_(Session.getEffectiveUser().getEmail(), '出席カレンダーからのテスト通知です。このメッセージが届いていれば、Slack 通知の設定は完了しています。');
  Logger.log('Slack 応答コード: ' + code);
}


// ===== シフト未入力の Slack 通知 =====
// 毎朝10時ごろ dailyNotify が動き、今日が「25日より前の最後の平日」なら来月の未入力者に知らせる
var WEBAPP_URL = 'YOUR_WEB_APP_URL'; // デプロイ後のウェブアプリのURL

function notifyDay_(y, m) {
  // 25日より前の最後の平日（土日、祝日、会社の休日を除く）
  var off = getOffDays(y);
  for (var d = 24; d >= 1; d--) {
    var wd = new Date(y, m, d).getDay();
    if (wd === 0 || wd === 6 || off[y + '-' + m + '-' + d]) continue;
    return d;
  }
  return 0;
}
function notifyMode_() { return PropertiesService.getScriptProperties().getProperty('NOTIFY_MODE') === 'live' ? 'live' : 'test'; }

function dailyNotify() {
  var now = new Date();
  if (notifyDay_(now.getFullYear(), now.getMonth()) !== now.getDate()) return;
  sendShiftReminders_();
}

// 以下はエディタから手で実行する
function setupNotifyTrigger() {
  // 毎朝10時台に dailyNotify を動かす。何度実行しても1つだけになる
  ScriptApp.getProjectTriggers().forEach(function(t) { if (t.getHandlerFunction() === 'dailyNotify') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyNotify').timeBased().everyDays(1).atHour(10).create();
  Logger.log('毎朝10時の自動実行を設定しました。今の送信モード: ' + notifyMode_());
}
function notifyTestNow() {
  // 日付に関係なく今すぐ送る。テストモードの間は作成者にだけ届く
  Logger.log(sendShiftReminders_().join('\n'));
}
function notifyGoLive() { PropertiesService.getScriptProperties().setProperty('NOTIFY_MODE', 'live'); Logger.log('本番モードにしました。'); }
function notifyBackToTest() { PropertiesService.getScriptProperties().setProperty('NOTIFY_MODE', 'test'); Logger.log('テストモードにしました。'); }

function sendShiftReminders_() {
  var now = new Date(), next = new Date(now.getFullYear(), now.getMonth() + 1, 1);
  var y = next.getFullYear(), m = next.getMonth(), label = (m + 1) + '月';
  var src = wa_readSrc_(), cols = wa_cols_(src, y, m), em = wa_emails_();
  var test = notifyMode_() !== 'live', owner = wa_owner_(), log = [];
  var people = wa_people_(src);
  var missing = people.filter(function(p) {
    for (var d in cols) if (wa_val_(src.vals[p.row][cols[d]])) return false;
    return true;
  });
  function send(to, text, who) {
    if (test) { text = '【テスト】本来の宛先：' + who + '\n\n' + text; to = owner; }
    log.push(who + ' → ' + slackSend_(to, text));
  }
  // 本人へ
  var msg = label + 'のシフトがまだ入力されていません。\n25日までにシフト管理カレンダーで入力してください。\n' + WEBAPP_URL;
  var pc = 0;
  missing.forEach(function(p) {
    var e = em[p.name];
    if (!e) return;
    if (test && pc >= 2) return;  // テストでは2通まで
    pc++;
    send(e, msg, p.name);
  });
  // 管理者へ（従業員一覧に自分のメールがあればその部だけ、なければ全員分）
  var nameByEmail = {}, deptOf = {};
  for (var n in em) nameByEmail[em[n]] = n;
  people.forEach(function(p) { deptOf[p.name] = p.dept; });
  wa_admins_().forEach(function(a) {
    var self = nameByEmail[String(a).toLowerCase()], dept = self ? deptOf[self] : '';
    var list = missing.filter(function(p) { return !dept || p.dept === dept; });
    if (!list.length) return;
    var text = label + 'のシフト未入力：' + (dept || '全員') + '\n' + list.map(function(p) { return p.name + (em[p.name] ? '' : '（メール未登録）'); }).join('\n') + '\n\n' + WEBAPP_URL;
    send(a, text, a + '（管理者）');
  });
  if (!log.length) log.push('送る相手がいませんでした。');
  return log;
}
