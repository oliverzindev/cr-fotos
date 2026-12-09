var ID = '1ZGfmylJ04APhmLA5EVt0O6bdSfR0g5HspSk6LQfSUBU';
var B = 'https://raw.githubusercontent.com/oliverzindev/cr-fotos/main/banners/banner-poncidonio-v3.png';
// Troca só o banner (versão com detalhes escuros) em todas as abas visíveis.
function run() {
  var n = 0;
  SpreadsheetApp.openById(ID).getSheets().forEach(function (sh) {
    if (sh.isSheetHidden() || sh.getName().indexOf('base · ') === 0) return;
    sh.getRange(1, 1).setValue(SpreadsheetApp.newCellImage().setSourceUrl(B).setAltTextTitle('Banner Poncidonio Finds').build()); n++;
  });
  Logger.log('banner trocado em ' + n + ' abas');
}
