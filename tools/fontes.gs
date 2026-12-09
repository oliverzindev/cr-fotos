var ID = '1ZGfmylJ04APhmLA5EVt0O6bdSfR0g5HspSk6LQfSUBU';
var BANNER2 = 'https://raw.githubusercontent.com/oliverzindev/cr-fotos/main/banners/banner-poncidonio-v2.png';
// Letra nova: Chakra Petch (quadrada, legível) no texto e Russo One nas faixas e cabeçalhos. Troca também o banner.
function run() {
  var ss = SpreadsheetApp.openById(ID), log = [];
  ss.getSheets().forEach(function (sh) {
    if (sh.isSheetHidden() || sh.getName().indexOf('base · ') === 0) return;
    var n = sh.getMaxRows(), all = sh.getRange(1, 1, n, 4);
    all.setFontFamily('Chakra Petch');
    var bg = sh.getRange(1, 1, n, 1).getBackgrounds(), t = 0;
    for (var r = 0; r < n; r++) {
      var c = String(bg[r][0]).toLowerCase();
      if (c === '#2e5bff' || c === '#121316') { sh.getRange(r + 1, 1, 1, 4).setFontFamily('Russo One'); t++; }
    }
    sh.getRange(1, 1).setValue(SpreadsheetApp.newCellImage().setSourceUrl(BANNER2).setAltTextTitle('Banner Poncidonio Finds').build());
    log.push(sh.getName() + ' faixas=' + t);
  });
  Logger.log(log.join('\n'));
}
