var ID = '1ZGfmylJ04APhmLA5EVt0O6bdSfR0g5HspSk6LQfSUBU';
// Deixa o "ABRIR ➔" dos cartões em branco (como o DIRECT da planilha antiga), mantendo o link.
function run() {
  var P = PropertiesService.getScriptProperties(), g = +P.getProperty('mainGid');
  var sh = SpreadsheetApp.openById(ID).getSheets().filter(function (s) { return s.getSheetId() === g; })[0];
  var st = SpreadsheetApp.newTextStyle().setForegroundColor('#ffffff').setBold(true).setUnderline(true).setFontFamily('Russo One').setFontSize(15).build();
  var n = 0;
  for (var r = 4; r <= 19; r++) {
    var c = sh.getRange(r, 1, 1, 4).getRichTextValues()[0];
    for (var k = 2; k < 4; k++) {
      if (c[k].getText().indexOf('ABRIR') === 0) {
        var u = c[k].getLinkUrl();
        var b = SpreadsheetApp.newRichTextValue().setText(c[k].getText()).setTextStyle(st);
        if (u) b.setLinkUrl(u);
        sh.getRange(r, k + 1).setRichTextValue(b.build()); n++;
      }
    }
  }
  Logger.log('abrir=' + n);
}
