var ID = '1ZGfmylJ04APhmLA5EVt0O6bdSfR0g5HspSk6LQfSUBU';
var CODES = {'cam':'Camisetas','ten':'TÊNIS','mol':'Moletons','cas':'Casacos','ace':'Acessórios','ele':'eletrônicos'};
// Lista os logótipos das marcas (das abas "base") numa aba temporária "tmp_logos".
function run() {
  var ss = SpreadsheetApp.openById(ID), out = [['code', 'name', 'url']];
  ss.getSheets().forEach(function (sh) {
    var nm = sh.getName(); if (nm.indexOf('base · ') !== 0) return;
    var code = null; for (var c in CODES) if (nm.indexOf(CODES[c]) >= 0) code = c;
    if (!code) return;
    var nr = Math.min(sh.getLastRow(), 40), nc = sh.getLastColumn(), rg = sh.getRange(1, 1, nr, nc);
    var disp = rg.getDisplayValues(), form = rg.getFormulas(), rt = rg.getRichTextValues(), vals = rg.getValues();
    var h0 = nr; for (var r = 0; r < nr; r++) if (disp[r].indexOf('PRODUTO') >= 0) { h0 = r; break; }
    for (var r = 0; r < h0; r++) for (var c = 0; c < nc; c++) {
      var x = rt[r][c], u = x.getLinkUrl(); if (!u) x.getRuns().forEach(function (q) { if (!u && q.getLinkUrl()) u = q.getLinkUrl(); });
      var t = disp[r][c].replace(/\s+/g, ' ').trim();
      if (!u || u.indexOf('#gid=') !== 0 || !t) continue;
      var img = '';
      for (var b = 1; b <= 2 && !img; b++) {
        if (r - b < 0) break;
        var f = form[r - b][c], m = f && f.match(/IMAGE\(\s*"([^"]+)"/i);
        if (m) img = m[1];
        else if (vals[r - b][c] && typeof vals[r - b][c] === 'object') { try { img = vals[r - b][c].getContentUrl() || ''; } catch (e) {} }
      }
      out.push([code, t, img]);
    }
  });
  var tmp = ss.getSheetByName('tmp_logos') || ss.insertSheet('tmp_logos');
  tmp.clear(); tmp.getRange(1, 1, out.length, 3).setValues(out);
  Logger.log('logos=' + (out.length - 1) + ' gid=' + tmp.getSheetId());
}
function apagar() { var ss = SpreadsheetApp.openById(ID), t = ss.getSheetByName('tmp_logos'); if (t) ss.deleteSheet(t); }
