function dry() {
  var ss = SpreadsheetApp.openById(ID), out = [];
  ss.getSheets().forEach(function (sh) {
    if (sh.isSheetHidden()) return;
    var d = parse(sh), ps = d.items.filter(function (x) { return x.t === 'p'; });
    var secs = d.items.filter(function (x) { return x.t === 'sec'; });
    var nl = ps.filter(function (p) { return p.link && p.link.getLinkUrl() || (p.link && p.link.getRuns().some(function(x){return x.getLinkUrl();})); }).length;
    var ci = ps.filter(function (p) { return p.img && typeof p.img === 'object'; }).length;
    var lf = ps.filter(function (p) { return p.linkF; }); var noL = ps.filter(function (p) { return !p.link && !p.linkF; });
    out.push(sh.getName() + ' prod=' + ps.length + ' comLink=' + nl + ' cellImg=' + ci + ' linkF=' + lf.length + (lf[0] ? '(' + lf[0].linkF.slice(0, 60) + ')' : '') + ' semLink=' + noL.length + (noL[0] ? '(' + noL[0].name.slice(0, 30) + ')' : '') + ' sec=' + secs.length + ' menu=' + d.menu.length +
      ' | ' + secs.slice(0, 6).map(function (x) { return x.row + ':' + (x.title || 'logo'); }).join(', ') + ' | ex: ' + (ps[0] ? ps[0].name + ' ' + ps[0].price + ' ' + String(ps[0].img).slice(0, 40) : ''));
  });
  Logger.log(out.join('\n'));
}

// Layout estilo Rodrigo: um produto por linha (PRODUTO | IMAGEM | LINK | PREÇO).
// Cada execução reconstrói UMA aba. A aba original fica escondida como "base · <nome>"
// e continua a ser a fonte: os links são copiados tal e qual e os preços apontam para ela.
var ID = '1ZGfmylJ04APhmLA5EVt0O6bdSfR0g5HspSk6LQfSUBU';
var BANNER = 'https://raw.githubusercontent.com/oliverzindev/cr-fotos/main/banners/banner-poncidonio.png';
var K = { carv: '#121316', blue: '#2e5bff', deep: '#1f44e0', ice: '#a9c0ff', ink: '#f5f8ff', l1: '#eef2ff', l2: '#dce5ff' };
var W = [230, 150, 100, 140];

function run() {
  var ss = SpreadsheetApp.openById(ID), P = PropertiesService.getScriptProperties();
  var done = JSON.parse(P.getProperty('done') || '[]');
  var todo = ss.getSheets().filter(function (s) {
    return !s.isSheetHidden() && s.getName().indexOf('base · ') !== 0 && done.indexOf(s.getName()) < 0;
  });
  if (!todo.length) { links(); return; }
  var old = todo[0], name = old.getName(), oldGid = old.getSheetId();
  var isMain = done.length === 0;
  var d = parse(old);
  var code = isMain ? old.getRange('B2').getRichTextValue() : null;
  if (isMain) P.setProperty('code', JSON.stringify({ t: code.getText(), u: code.getLinkUrl() || (code.getRuns()[0] && code.getRuns()[0].getLinkUrl()) }));
  var codeInfo = JSON.parse(P.getProperty('code'));
  var baseName = 'base · ' + name;
  old.setName(baseName);
  var sh = ss.insertSheet(name, old.getIndex() - 1);
  try { build_(ss, P, old, sh, d, name, baseName, oldGid, isMain, codeInfo, done); }
  catch (e) { ss.deleteSheet(sh); old.setName(name); old.showSheet(); throw e; }
}

function build_(ss, P, old, sh, d, name, baseName, oldGid, isMain, codeInfo, done) {
  var newGid = sh.getSheetId();
  if (isMain) P.setProperty('mainGid', String(newGid));
  var mainGid = P.getProperty('mainGid');
  var q = "'" + baseName.replace(/'/g, "''") + "'!";

  // ---- montar linhas
  var rows = []; // {type, ...}
  rows.push({ t: 'banner' });
  rows.push({ t: 'code' });
  rows.push({ t: isMain ? 'bar' : 'back', text: isMain ? 'CATEGORIAS' : '⬅ VOLTAR AO MENU' });
  var menuStart = rows.length + 1, menu = d.menu;
  for (var i = 0; i < menu.length; i += 4) rows.push({ t: 'menu', cells: menu.slice(i, i + 4) });
  var menuEnd = rows.length;
  rows.push({ t: 'hint', text: 'USE CTRL+F PARA PESQUISAR' });
  rows.push({ t: 'head' });
  var pairs = [], keys = {};
  d.items.forEach(function (it) {
    rows.push(it);
    var nr = rows.length;
    if (it.t === 'sec') { pairs.push([it.row, nr]); (it.keys || []).forEach(function (k) { keys[k] = nr; }); }
    else if (it.first) pairs.push([it.row, nr]);
  });
  var N = rows.length;

  // ---- tamanho da folha
  if (sh.getMaxRows() < N) sh.insertRowsAfter(sh.getMaxRows(), N - sh.getMaxRows());
  if (sh.getMaxRows() > N) sh.deleteRows(N + 1, sh.getMaxRows() - N);
  if (sh.getMaxColumns() > 4) sh.deleteColumns(5, sh.getMaxColumns() - 4);
  for (var c = 0; c < 4; c++) sh.setColumnWidth(c + 1, W[c]);
  sh.setHiddenGridlines(true);

  // ---- valores
  var vals = [], rts = [];
  var plain = function (s) { return SpreadsheetApp.newRichTextValue().setText(s || '').build(); };
  rows.forEach(function (r) {
    var v = ['', '', '', ''], rt = null;
    if (r.t === 'bar' || r.t === 'hint') v[0] = r.text;
    else if (r.t === 'head') v = ['PRODUTO', 'IMAGEM', 'LINK', 'PREÇO'];
    else if (r.t === 'sec') v[0] = r.title || (r.logo || '');
    else if (r.t === 'p') { v[0] = /^[=+\-@]/.test(r.name) ? "'" + r.name : r.name; v[1] = (typeof r.img === 'string') ? r.img : ''; v[3] = '=' + q + r.price; }
    vals.push(v);
  });
  sh.getRange(1, 1, N, 4).setValues(vals);
  rows.forEach(function (r, k) {
    if (r.t === 'p' && r.img && typeof r.img === 'object') {
      try { sh.getRange(k + 1, 2).setValue(r.img.toBuilder().build()); } catch (e) {
        try { var u = r.img.getContentUrl(); if (u) sh.getRange(k + 1, 2).setFormula('=IMAGE("' + u + '")'); } catch (e2) {}
      }
    }
  });
  // banner
  sh.getRange(1, 1, 1, 4).merge();
  sh.getRange(1, 1).setValue(SpreadsheetApp.newCellImage().setSourceUrl(BANNER).setAltTextTitle('Banner Poncidonio Finds').build());
  // código
  sh.getRange(2, 1, 1, 4).merge();
  sh.getRange(2, 1).setRichTextValue(SpreadsheetApp.newRichTextValue().setText(codeInfo.t).setLinkUrl(codeInfo.u).build());
  // voltar
  sh.getRange(3, 1, 1, 4).merge();
  if (!isMain) {
    sh.getRange(3, 1).setRichTextValue(SpreadsheetApp.newRichTextValue().setText('⬅ VOLTAR AO MENU').setLinkUrl('#gid=' + mainGid).build());
  }
  // menu (links internos, remapeados depois)
  if (menuEnd >= menuStart) {
    var m = [];
    for (var r = menuStart; r <= menuEnd; r++) {
      var cells = rows[r - 1].cells, line = [];
      for (var c = 0; c < 4; c++) {
        var x = cells[c];
        line.push(x ? SpreadsheetApp.newRichTextValue().setText(x.text).setLinkUrl(x.url).build() : plain(''));
      }
      m.push(line);
    }
    sh.getRange(menuStart, 1, menuEnd - menuStart + 1, 4).setRichTextValues(m);
  }
  // coluna LINK dos produtos (cópia exata do texto rico com o link original)
  var first = rows.length - d.items.length + 1;
  var col = d.items.map(function (it) { return [it.t === 'p' && it.link ? it.link : plain('')]; });
  if (col.length) sh.getRange(first, 3, col.length, 1).setRichTextValues(col);
  d.items.forEach(function (it, k) { if (it.t === 'p' && it.linkF) sh.getRange(first + k, 3).setFormula(it.linkF); });

  // ---- formato
  var all = sh.getRange(1, 1, N, 4);
  all.setFontFamily('Archivo').setVerticalAlignment('middle').setHorizontalAlignment('center').setWrap(true).setFontColor(K.carv).setFontSize(10);
  sh.setRowHeight(1, Math.round(610 * 0.3));
  sh.getRange(2, 1, 1, 4).setBackground(K.blue).setFontColor('#ffffff').setFontWeight('bold').setFontSize(13);
  sh.setRowHeight(2, 40);
  sh.getRange(3, 1, 1, 4).setBackground(K.carv).setFontColor('#ffffff').setFontWeight('bold').setFontSize(12);
  sh.setRowHeight(3, 36);
  if (menuEnd >= menuStart) {
    sh.getRange(menuStart, 1, menuEnd - menuStart + 1, 4).setBackground(K.ink).setFontColor(K.blue).setFontWeight('bold').setFontSize(10)
      .setBorder(true, true, true, true, true, true, K.l2, SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeights(menuStart, menuEnd - menuStart + 1, 32);
  }
  var hr = menuEnd + 1;
  sh.getRange(hr, 1, 1, 4).merge().setFontColor(K.deep).setFontWeight('bold').setFontSize(11);
  sh.setRowHeight(hr, 34);
  sh.getRange(hr + 1, 1, 1, 4).setBackground(K.carv).setFontColor('#ffffff').setFontWeight('bold').setFontSize(10);
  sh.setRowHeight(hr + 1, 34);
  if (d.items.length) {
    var nI = d.items.length;
    sh.setRowHeights(first, nI, 110);
    sh.getRange(first, 1, nI, 1).setBackground(K.ink).setFontWeight('bold');
    sh.getRange(first, 2, nI, 1).setBackground('#ffffff');
    sh.getRange(first, 3, nI, 1).setBackground(K.l2).setFontColor(K.blue).setFontWeight('bold').setFontSize(12);
    sh.getRange(first, 4, nI, 1).setBackground(K.l1).setFontColor(K.deep).setFontWeight('bold');
    sh.getRange(first, 1, nI, 4).setBorder(true, true, true, true, true, true, K.l2, SpreadsheetApp.BorderStyle.SOLID);
    d.items.forEach(function (it, k) {
      if (it.t !== 'sec') return;
      var r = first + k, g = sh.getRange(r, 1, 1, 4).merge();
      if (it.title) { g.setBackground(K.blue).setFontColor('#ffffff').setFontWeight('bold').setFontSize(15); sh.setRowHeight(r, 46); }
      else { g.setBackground('#ffffff'); sh.setRowHeight(r, 80); }
    });
  }
  sh.setTabColor(K.blue);
  old.hideSheet();

  var maps = JSON.parse(P.getProperty('maps') || '{}');
  maps[oldGid] = { g: newGid, p: pairs, k: keys };
  P.setProperty('maps', JSON.stringify(maps));
  var menus = JSON.parse(P.getProperty('menus') || '{}');
  if (menuEnd >= menuStart) menus[newGid] = [menuStart, menuEnd];
  P.setProperty('menus', JSON.stringify(menus));
  done.push(name); P.setProperty('done', JSON.stringify(done));
  Logger.log('feito: ' + name + ' produtos=' + d.items.filter(function (x) { return x.t === 'p'; }).length +
    ' secções=' + d.items.filter(function (x) { return x.t === 'sec'; }).length + ' menu=' + menu.length + ' linhas=' + N);
}

function colL(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

function parse(sh) {
  var nr = sh.getLastRow(), nc = sh.getLastColumn(), rg = sh.getRange(1, 1, nr, nc);
  var disp = rg.getDisplayValues(), form = rg.getFormulas(), rt = rg.getRichTextValues(), vals = rg.getValues();
  var gid = sh.getSheetId();
  var linkOf = function (x) {
    if (!x) return null; var u = x.getLinkUrl(); if (u) return u;
    var runs = x.getRuns(); for (var i = 0; i < runs.length; i++) if (runs[i].getLinkUrl()) return runs[i].getLinkUrl();
    return null;
  };
  var isHead = function (r) { return disp[r].indexOf('PRODUTO') >= 0; };
  var h0 = -1; for (var r = 0; r < nr; r++) if (isHead(r)) { h0 = r; break; }
  // menu / índice: links internos acima do primeiro cabeçalho
  var menu = [], idx = {};
  for (var r = 0; r < (h0 < 0 ? nr : h0); r++) for (var c = 0; c < nc; c++) {
    var u = linkOf(rt[r][c]), t = disp[r][c].replace(/\s+/g, ' ').trim();
    if (u && u.indexOf('#gid=') === 0 && t) {
      menu.push({ text: t, url: u });
      var mm = u.match(/#gid=(\d+)&range=[A-Z]+(\d+)/);
      if (mm && mm[1] == gid) { var row = +mm[2]; (idx[row] = idx[row] || []).push(t); }
    }
  }
  var idxRows = Object.keys(idx).map(Number).sort(function (a, b) { return a - b; });
  var items = [], groups = null, ip = 0, lastSec = false;
  var start = 0;
  for (var r = 0; r < (h0 < 0 ? nr : h0); r++) for (var c = 0; c < nc; c++) {
    var tx = disp[r][c];
    if ((linkOf(rt[r][c]) || '').indexOf('#gid=') === 0 || /CTRL\+F|MENU INTERATIVO|CÓDIGO/.test(tx)) start = r + 1;
  }
  var setGroups = function (r) {
    groups = [];
    for (var c = 0; c < nc; c++) if (disp[r][c] === 'PRODUTO') {
      var g = { n: c };
      for (var k = c + 1; k < Math.min(nc, c + 6); k++) {
        var hd = disp[r][k].toUpperCase();
        if (hd === 'PRODUTO') break;
        if (hd.indexOf('LINK') === 0 && g.l == null) g.l = k;
        else if (hd.indexOf('PREÇO') === 0 && g.p == null) g.p = k;
        else if (hd.indexOf('IMAGEM') === 0 && g.i == null) g.i = k;
      }
      groups.push(g);
    }
  };
  for (var r = start; r < nr; r++) {
    if (isHead(r)) { setGroups(r); continue; }
    var prods = [];
    (groups || []).forEach(function (g, gi) {
      var end = gi + 1 < groups.length ? groups[gi + 1].n : Math.min(nc, g.n + 6);
      var name = disp[r][g.n].trim(), lk = null, lrt = null, lF = '', pc = null, img = '';
      for (var k = g.n + 1; k < end; k++) {
        var f = form[r][k], u = linkOf(rt[r][k]);
        var hm = f && f.match(/^=HYPERLINK\(\s*"([^"]+)"\s*[;,]\s*"([^"]*)"\s*\)$/i);
        if (!lk && u && !f) { lk = u; lrt = rt[r][k]; }
        else if (!lk && hm) { lk = hm[1]; lrt = SpreadsheetApp.newRichTextValue().setText(hm[2] || 'LINK').setLinkUrl(hm[1]).build(); }
        else if (!lk && f && /^=HYPERLINK/i.test(f)) { lk = 'F'; lF = f; }
        else if (!img && f && /^=IMAGE\(/i.test(f)) img = f;
        else if (!img && vals[r][k] && typeof vals[r][k] === 'object') img = vals[r][k];
        else if (pc == null && (f || /\$|€/.test(disp[r][k])) && disp[r][k]) pc = k;
      }
      if (!lk && !(name && (pc != null || img))) return;
      prods.push({ t: 'p', row: r + 1, name: name, link: lrt, linkF: lF, img: img,
        price: pc != null ? colL(pc + 1) + (r + 1) : null });
    });
    if (prods.length) {
      // secções do índice cujo alvo já chegou
      var names = [], ks = [];
      while (ip < idxRows.length && idxRows[ip] <= r + 1) { names = names.concat(idx[idxRows[ip]]); ks.push(gid + ':' + idxRows[ip]); ip++; }
      if (names.length) {
        if (lastSec && items[items.length - 1].t === 'sec' && !items[items.length - 1].fromIdx) items.pop();
        items.push({ t: 'sec', row: r + 1, title: names.join(' · '), keys: ks, fromIdx: true });
      }
      prods[0].first = true;
      prods.forEach(function (p) { if (!p.price) p.price = null; items.push(p); });
      lastSec = false;
      continue;
    }
    // linha sem produtos: título em texto ou logótipo
    var title = '', logo = '';
    for (var c = 0; c < nc; c++) {
      var t = disp[r][c].trim();
      if (t && !title && t.indexOf('CTRL+F') < 0) title = t;
      if (!logo && /^=IMAGE\(/i.test(form[r][c])) logo = form[r][c];
    }
    if (!title && !logo) continue;
    if (title && (!/[A-Za-zÀ-ú]/.test(title) || title.length > 60)) { title = ''; if (!logo) continue; }
    if (sh.isRowHiddenByUser(r + 1)) continue;
    if (lastSec) continue; // evita duas faixas seguidas
    items.push({ t: 'sec', row: r + 1, title: title, logo: title ? '' : logo, keys: [gid + ':' + (r + 1)] });
    lastSec = true;
  }
  // tira faixa final sem produtos
  while (items.length && items[items.length - 1].t === 'sec') items.pop();
  // preço vazio -> sem fórmula
  items.forEach(function (it) { if (it.t === 'p' && !it.price) it.price = 'Z1'; });
  return { menu: menu, items: items };
}

function links() {
  var ss = SpreadsheetApp.openById(ID), P = PropertiesService.getScriptProperties();
  var maps = JSON.parse(P.getProperty('maps') || '{}'), menus = JSON.parse(P.getProperty('menus') || '{}');
  var fix = function (u) {
    var m = u.match(/^#gid=(\d+)(?:&range=([A-Z]+)(\d+))?/);
    if (!m || !maps[m[1]]) return u;
    var mp = maps[m[1]], g = mp.g;
    if (!m[3]) return '#gid=' + g;
    var row = +m[3], nr = mp.k[m[1] + ':' + row];
    if (!nr) { var best = null; mp.p.forEach(function (pr) { if (pr[0] <= row && (!best || pr[0] > best[0])) best = pr; }); nr = best ? best[1] : 1; }
    return '#gid=' + g + '&range=A' + nr;
  };
  var n = 0;
  ss.getSheets().forEach(function (sh) {
    var mr = menus[sh.getSheetId()]; if (!mr) return;
    var rg = sh.getRange(mr[0], 1, mr[1] - mr[0] + 1, 4), rt = rg.getRichTextValues();
    rt = rt.map(function (line) {
      return line.map(function (x) {
        var u = x.getLinkUrl(); if (!u) return x; n++;
        return x.copy().setLinkUrl(fix(u)).build();
      });
    });
    rg.setRichTextValues(rt);
  });
  P.setProperty('linksDone', '1');
  Logger.log('links internos atualizados: ' + n);
}

function reset() { PropertiesService.getScriptProperties().deleteAllProperties(); }
