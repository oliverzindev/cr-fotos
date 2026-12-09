var ID = '1ZGfmylJ04APhmLA5EVt0O6bdSfR0g5HspSk6LQfSUBU';
var BASE = 'https://raw.githubusercontent.com/oliverzindev/cr-fotos/main/cards2/';
var FILES = ['01-maisvendidos','02-tenis','03-camisetas','04-shorts','05-moletons','06-calcas','07-casacos','08-techfleece',
  '09-conjuntos','10-acessorios','11-bolsas','12-perfumes','13-relogios','14-eletronicos','15-futebol','16-feminino'];
// Cartões em 2 colunas (cartão | ABRIR | cartão | ABRIR), como a planilha antiga. Só mexe no topo da aba principal.
function run() {
  var P = PropertiesService.getScriptProperties(), g = +P.getProperty('mainGid');
  var sh = SpreadsheetApp.openById(ID).getSheets().filter(function (s) { return s.getSheetId() === g; })[0];
  if (sh.getMaxColumns() > 4) throw 'já está em 2 colunas';
  // links atuais dos 15 cartões (linhas 4-18) e do cartão largo (linha 19)
  var links = [];
  for (var r = 4; r <= 19; r++) {
    var rt = sh.getRange(r, 1, 1, 4).getRichTextValues()[0], u = null;
    rt.forEach(function (x) { if (!u && x.getText().indexOf('ABRIR') === 0) u = x.getLinkUrl(); });
    links.push(u);
  }
  links = [null].concat(links.slice(0, 15));
  sh.insertColumnAfter(4);
  [250, 140, 110, 140, 140].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  // topo em A:E
  [1, 2, 3].forEach(function (r) { sh.getRange(r, 1, 1, 5).breakApart(); sh.getRange(r, 1, 1, 5).merge(); });
  sh.getRange(1, 1, 1, 5).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setRowHeight(1, Math.round(780 * 720 / 2400) + 2);
  sh.getRange(2, 1, 1, 5).setBackground('#2e5bff');
  sh.getRange(3, 1).setValue('clique em "ABRIR" para ir à categoria');
  sh.getRange(3, 1, 1, 5).setBackground('#000000').setFontColor('#ffffff').setFontFamily('Space Mono').setFontWeight('bold').setFontSize(11)
    .setBorder(true, null, true, null, null, null, '#ffffff', SpreadsheetApp.BorderStyle.SOLID);
  // grelha de cartões: 8 linhas
  var old = sh.getRange(4, 1, 16, 5); old.breakApart(); old.clear();
  sh.deleteRows(12, 8);
  var blk = sh.getRange(4, 1, 8, 5);
  blk.setBackground('#000000').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true)
     .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
  var st = SpreadsheetApp.newTextStyle().setForegroundColor('#ffffff').setBold(true).setUnderline(true).setFontFamily('Russo One').setFontSize(13).build();
  var abrir = function (u) { var b = SpreadsheetApp.newRichTextValue().setText('ABRIR\n➔').setTextStyle(st); if (u) b.setLinkUrl(u); return b.build(); };
  var img = function (f) { return SpreadsheetApp.newCellImage().setSourceUrl(BASE + f + '.png').setAltTextTitle(f).build(); };
  for (var i = 0; i < 8; i++) {
    var r = 4 + i, L = i, R = 8 + i;
    sh.getRange(r, 1).setValue(img(FILES[L]));
    sh.getRange(r, 2).setRichTextValue(abrir(links[L]));
    sh.getRange(r, 3, 1, 2).merge(); sh.getRange(r, 3).setValue(img(FILES[R]));
    sh.getRange(r, 5).setRichTextValue(abrir(links[R]));
    sh.setRowHeight(r, 102);
  }
  blk.setFontColor('#ffffff');
  // coluna E nas linhas de produtos: fundo neutro
  var n = sh.getMaxRows();
  sh.getRange(12, 5, n - 11, 1).setBackground('#ffffff').setBorder(false, false, false, false, false, false);
  // link do cartão MAIS VENDIDOS -> faixa MAIS VENDIDOS
  var v = sh.getRange(12, 1, n - 11, 1).getDisplayValues(), alvo = null;
  for (var k = 0; k < v.length; k++) if (/MAIS VENDIDOS/.test(v[k][0])) { alvo = 12 + k; break; }
  if (alvo) sh.getRange(4, 2).setRichTextValue(abrir('#gid=' + g + '&range=A' + alvo));
  Logger.log('grelha ok, maisVendidos=A' + alvo + ' links=' + links.filter(String).length);
}
