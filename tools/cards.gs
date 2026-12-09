var ID = '1ZGfmylJ04APhmLA5EVt0O6bdSfR0g5HspSk6LQfSUBU';
var BASE = 'https://raw.githubusercontent.com/oliverzindev/cr-fotos/main/cards/';
// [ficheiro, texto do menu antigo cujo link o cartão herda]
var CARDS = [['01-tenis','TÊNIS'],['02-camisetas','CAMISETAS'],['03-shorts','SHORTS'],['04-moletons','MOLETONS'],['05-calcas','CALÇAS'],
  ['06-casacos','JAQUETAS'],['07-techfleece','TECH FLEECE'],['08-conjuntos','CONJUNTOS'],['09-acessorios','ACESSÓRIOS'],['10-bolsas','BOLSAS'],
  ['11-perfumes','PERFUMES'],['12-relogios','RELÓGIOS'],['13-eletronicos','ELETRÔNICOS'],['14-futebol','FUTEBOL'],['15-feminino','FEMININO']];
// Troca o menu de texto da aba principal por cartões com imagem + "ABRIR ➔" (estilo da planilha antiga).
function run() {
  var ss = SpreadsheetApp.openById(ID), P = PropertiesService.getScriptProperties();
  var mainGid = +P.getProperty('mainGid'), menus = JSON.parse(P.getProperty('menus'));
  var sh = ss.getSheets().filter(function (s) { return s.getSheetId() === mainGid; })[0];
  var mr = menus[mainGid]; if (!mr) throw 'menu já foi trocado';
  var s0 = mr[0], s1 = mr[1];
  var rt = sh.getRange(s0, 1, s1 - s0 + 1, 4).getRichTextValues(), url = {};
  rt.forEach(function (l) { l.forEach(function (x) { var t = x.getText().trim(), u = x.getLinkUrl(); if (t && u && !url[t]) url[t] = u; }); });
  sh.getRange(s0, 1, s1 - s0 + 1, 4).breakApart();
  sh.deleteRows(s0, s1 - s0 + 1);
  var n = CARDS.length + 1;
  sh.insertRowsBefore(s0, n);
  var blk = sh.getRange(s0, 1, n, 4);
  blk.clearFormat().setBackground('#0b0b0f').setFontFamily('Russo One').setFontColor('#ffffff').setFontSize(15)
     .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true)
     .setBorder(true, true, true, true, true, true, '#0b0b0f', SpreadsheetApp.BorderStyle.SOLID);
  var abrir = function (u) {
    var b = SpreadsheetApp.newRichTextValue().setText('ABRIR\n➔');
    if (u) b.setLinkUrl(u);
    return b.build();
  };
  var miss = [];
  CARDS.forEach(function (c, k) {
    var r = s0 + k;
    sh.getRange(r, 1, 1, 2).merge();
    sh.getRange(r, 3, 1, 2).merge();
    sh.getRange(r, 1).setValue(SpreadsheetApp.newCellImage().setSourceUrl(BASE + c[0] + '.png').setAltTextTitle(c[1]).build());
    if (!url[c[1]]) miss.push(c[1]);
    sh.getRange(r, 3).setRichTextValue(abrir(url[c[1]]));
    sh.setRowHeight(r, 152);
  });
  // cartão grande MAIS VENDIDOS
  var rb = s0 + CARDS.length;
  sh.getRange(rb, 1, 1, 3).merge();
  sh.getRange(rb, 1).setValue(SpreadsheetApp.newCellImage().setSourceUrl(BASE + '00-maisvendidos.png').setAltTextTitle('MAIS VENDIDOS').build());
  sh.setRowHeight(rb, 118);
  var vals = sh.getRange(rb + 1, 1, sh.getLastRow() - rb, 1).getDisplayValues(), alvo = null;
  for (var i = 0; i < vals.length; i++) if (/MAIS VENDIDOS/.test(vals[i][0])) { alvo = rb + 1 + i; break; }
  sh.getRange(rb, 4).setRichTextValue(abrir(alvo ? '#gid=' + mainGid + '&range=A' + alvo : null));
  sh.getRange(3, 1).setValue('CATEGORIAS  ·  CLIQUE EM ABRIR ➔');
  delete menus[mainGid]; P.setProperty('menus', JSON.stringify(menus));
  Logger.log('cartões=' + CARDS.length + ' sem link=' + miss.join(',') + ' maisVendidos=A' + alvo);
}
