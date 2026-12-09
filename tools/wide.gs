var ID = '1ZGfmylJ04APhmLA5EVt0O6bdSfR0g5HspSk6LQfSUBU';
var BASE = 'https://raw.githubusercontent.com/oliverzindev/cr-fotos/main/brands/';
var W = [270, 140, 130, 140, 140];
var CODES = [['Camisetas', 'cam'], ['TÊNIS', 'ten'], ['Moletons', 'mol'], ['Casacos', 'cas'], ['Acessórios', 'ace'], ['eletrônicos', 'ele']];
// Cada execução trata UMA aba: alinha a lista com o topo (A:E) e, nas abas de categoria, troca o índice de marcas por cartões.
function run() {
  var ss = SpreadsheetApp.openById(ID), P = PropertiesService.getScriptProperties();
  var tmp = ss.getSheetByName('tmp_logos'); if (tmp) ss.deleteSheet(tmp);
  var done = JSON.parse(P.getProperty('wideDone') || '[]'), mainGid = +P.getProperty('mainGid');
  var menus = JSON.parse(P.getProperty('menus') || '{}');
  var tabs = ss.getSheets().filter(function (s) { return !s.isSheetHidden() && s.getName().indexOf('base · ') !== 0 && done.indexOf(s.getSheetId()) < 0; });
  if (!tabs.length) { Logger.log('tudo feito'); return; }
  var sh = tabs[0], g = sh.getSheetId(), isMain = g === mainGid;
  if (sh.getMaxColumns() < 5) sh.insertColumnAfter(4);
  W.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  [1, 2, 3].forEach(function (r) { var x = sh.getRange(r, 1, 1, 5); x.breakApart(); x.merge(); });
  sh.getRange(1, 1, 1, 5).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, Math.round(820 * 720 / 2400) + 2);
  sh.getRange(2, 1, 1, 5).setBackground('#2e5bff');
  sh.getRange(3, 1, 1, 5).setBackground(isMain ? '#000000' : '#121316');
  // início da lista (linha "USE CTRL+F")
  var colA = sh.getRange(1, 1, Math.min(sh.getMaxRows(), 80), 1).getDisplayValues(), P0 = null;
  for (var i = 0; i < colA.length; i++) if (/CTRL\+F/.test(colA[i][0])) { P0 = i + 1; break; }
  if (!P0) throw 'sem linha CTRL+F';
  var n = sh.getMaxRows() - P0 + 1;
  sh.getRange(P0, 1, n, 5).breakApart();
  sh.getRange(P0, 4, n, 1).moveTo(sh.getRange(P0, 5));
  sh.getRange(P0, 3, n, 1).moveTo(sh.getRange(P0, 4));
  sh.getRange(P0, 2, n, 2).mergeAcross();
  var v = sh.getRange(P0, 1, n, 5).getDisplayValues(), f = sh.getRange(P0, 1, n, 1).getFormulas();
  for (var k = 0; k < n; k++) {
    if (!v[k][3] && !v[k][4] && (v[k][0] || f[k][0])) sh.getRange(P0 + k, 1, 1, 5).merge();
  }
  sh.getRange(P0, 2, n, 2).setHorizontalAlignment('center');
  var delta = 0, s1 = null;
  if (isMain) {
    for (var r = 4; r <= 11; r++) sh.setRowHeight(r, 110);
  } else {
    var mr = menus[g];
    if (mr) {
      var code = null; CODES.forEach(function (c) { if (sh.getName().indexOf(c[0]) >= 0) code = c[1]; });
      var s0 = mr[0]; s1 = mr[1];
      var rt = sh.getRange(s0, 1, s1 - s0 + 1, 4).getRichTextValues(), items = [];
      rt.forEach(function (l) { l.forEach(function (x) { var t = x.getText().trim(); if (t) items.push([t, x.getLinkUrl()]); }); });
      var R = Math.ceil(items.length / 2), oldN = s1 - s0 + 1, newN = 1 + R;
      delta = newN - oldN;
      sh.getRange(s0, 1, oldN, 5).breakApart();
      if (delta > 0) sh.insertRowsAfter(s1, delta); else if (delta < 0) sh.deleteRows(s0, -delta);
      var blk = sh.getRange(s0, 1, newN, 5); blk.clear();
      blk.setBackground('#000000').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
      sh.getRange(s0, 1, 1, 5).merge().setValue('clique em "ABRIR" para ir à marca')
        .setFontFamily('Space Mono').setFontWeight('bold').setFontSize(11).setFontColor('#ffffff');
      sh.setRowHeight(s0, 30);
      var st = SpreadsheetApp.newTextStyle().setForegroundColor('#ffffff').setBold(true).setUnderline(true).setFontFamily('Russo One').setFontSize(13).build();
      var shift = function (u) {
        var m = u && u.match(/^#gid=(\d+)&range=([A-Z]+)(\d+)$/);
        if (!m || +m[1] !== g) return u;
        var row = +m[3]; return '#gid=' + g + '&range=A' + (row > s1 ? row + delta : row);
      };
      var abrir = function (u) { var b = SpreadsheetApp.newRichTextValue().setText('ABRIR\n➔').setTextStyle(st); if (u) b.setLinkUrl(shift(u)); return b.build(); };
      var img = function (k) { var nn = ('0' + (k + 1)).slice(-2); return SpreadsheetApp.newCellImage().setSourceUrl(BASE + code + '/' + nn + '.png').setAltTextTitle(items[k][0]).build(); };
      for (var i = 0; i < R; i++) {
        var r = s0 + 1 + i, L = i, Rr = R + i;
        sh.getRange(r, 1).setValue(img(L));
        sh.getRange(r, 2).setRichTextValue(abrir(items[L][1]));
        sh.getRange(r, 3, 1, 2).merge();
        if (Rr < items.length) { sh.getRange(r, 3).setValue(img(Rr)); sh.getRange(r, 5).setRichTextValue(abrir(items[Rr][1])); }
        sh.setRowHeight(r, 110);
      }
      sh.getRange(s0 + 1, 2, R, 1).setFontColor('#ffffff'); sh.getRange(s0 + 1, 5, R, 1).setFontColor('#ffffff');
      delete menus[g]; P.setProperty('menus', JSON.stringify(menus));
      // cartões da página inicial que apontam para esta aba
      var main = ss.getSheets().filter(function (s) { return s.getSheetId() === mainGid; })[0], fixed = 0;
      [2, 5].forEach(function (c) {
        var rg = main.getRange(4, c, 8, 1), xs = rg.getRichTextValues();
        xs = xs.map(function (l) {
          var x = l[0], u = x.getLinkUrl(), nu = shift(u);
          if (u && nu !== u) { fixed++; return [x.copy().setLinkUrl(nu).build()]; } return [x];
        });
        rg.setRichTextValues(xs);
      });
      Logger.log('cartões=' + items.length + ' delta=' + delta + ' links da inicial ajustados=' + fixed);
    }
  }
  done.push(g); P.setProperty('wideDone', JSON.stringify(done));
  Logger.log('feito: ' + sh.getName());
}
