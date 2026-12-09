var ID = '1ZGfmylJ04APhmLA5EVt0O6bdSfR0g5HspSk6LQfSUBU';
// Põe todos os botões "ABRIR" em branco (texto e célula), mantendo o link.
function run() {
  var st = SpreadsheetApp.newTextStyle().setForegroundColor('#ffffff').setBold(true).setUnderline(true).setFontFamily('Russo One').setFontSize(13).build();
  var n = 0, log = [];
  SpreadsheetApp.openById(ID).getSheets().forEach(function (sh) {
    if (sh.isSheetHidden() || sh.getName().indexOf('base · ') === 0) return;
    var R = Math.min(sh.getMaxRows(), 60), rg = sh.getRange(1, 1, R, 5), rt = rg.getRichTextValues(), k = 0;
    for (var r = 0; r < R; r++) for (var c = 0; c < 5; c++) {
      var x = rt[r][c]; if (x.getText().indexOf('ABRIR') !== 0) continue;
      var u = x.getLinkUrl(); if (!u) x.getRuns().forEach(function (q) { if (!u && q.getLinkUrl()) u = q.getLinkUrl(); });
      var b = SpreadsheetApp.newRichTextValue().setText(x.getText()).setTextStyle(st); if (u) b.setLinkUrl(u);
      sh.getRange(r + 1, c + 1).setRichTextValue(b.build()).setFontColor('#ffffff'); k++;
    }
    n += k; log.push(sh.getName() + '=' + k);
  });
  Logger.log('botões=' + n + ' | ' + log.join(', '));
}
