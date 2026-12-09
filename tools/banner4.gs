var ID = '1ZGfmylJ04APhmLA5EVt0O6bdSfR0g5HspSk6LQfSUBU';
var B = 'https://raw.githubusercontent.com/oliverzindev/cr-fotos/main/banners/banner-poncidonio-v4.png';
// Troca só o banner (linha 1) e centra-o na largura do layout. Não mexe na linha do código nem em mais nada.
function run() {
  var n = 0;
  SpreadsheetApp.openById(ID).getSheets().forEach(function (sh) {
    if (sh.isSheetHidden() || sh.getName().indexOf('base · ') === 0) return;
    var w = 0; for (var c = 1; c <= 4; c++) w += sh.getColumnWidth(c);
    var a = sh.getRange(1, 1);
    a.setValue(SpreadsheetApp.newCellImage().setSourceUrl(B).setAltTextTitle('Banner Poncidonio Finds').build());
    sh.getRange(1, 1, 1, 4).setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.setRowHeight(1, Math.round(w * 720 / 2400) + 2);
    n++;
  });
  Logger.log('banner v4 em ' + n + ' abas');
}
