// Google Sheet > Uzantılar > Apps Script. "Dağıt > Web uygulaması", erişim: Herkes.
function doPost(e) {
  const kilit = LockService.getScriptLock();
  kilit.waitLock(20000);
  try {
    const v = JSON.parse(e.postData.contents);
    const s = SpreadsheetApp.getActive().getSheetByName("veri") || SpreadsheetApp.getActive().insertSheet("veri");
    if (s.getLastRow() === 0) s.appendRow(["oturum","surum","tur","butce","harcama","kalan","sureSn","urun_kodu","grup","ambalaj","fiyat","adet","ekran_sirasi"]);
    const kayitli = s.getLastRow() > 1 && s.getRange(2,1,s.getLastRow()-1,1).createTextFinder(v.oturum).matchEntireCell(true).findNext();
    if (!kayitli) {
      const satirlar = [];
      v.donemler.forEach(d => d.urunler.forEach(u => satirlar.push([v.oturum,v.surum,d.tur,d.butce,d.harcama,d.kalan,d.sureSn,u.kod,u.grup,u.ambalaj,u.fiyat,u.adet,v.sira.indexOf(u.kod)+1])));
      const eksik = s.getLastRow() + satirlar.length - s.getMaxRows();
      if (eksik > 0) s.insertRowsAfter(s.getMaxRows(), eksik);
      s.getRange(s.getLastRow()+1,1,satirlar.length,satirlar[0].length).setValues(satirlar);
    }
    return ContentService.createTextOutput(JSON.stringify({ok:true})).setMimeType(ContentService.MimeType.JSON);
  } finally { kilit.releaseLock(); }
}
