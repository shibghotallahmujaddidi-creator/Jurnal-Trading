// Tempel di Google Sheet: Extensions > Apps Script. Ganti TOKEN, lalu Deploy > New deployment > Web app
// (Execute as: Me, Who has access: Anyone). Salin URL yang berakhiran /exec ke tab Setelan di aplikasi.
const TOKEN = 'GANTI_DENGAN_TOKEN_RAHASIA_KAMU';
const NAMA = 'Jurnal App';
const HEAD = ['No','Tanggal','Trade ke- (hari ini)','Nama koin','Hasil trade sebelumnya','Emosi sebelum entry','Gambar area entry?','Stop & target tertulis?','Size (SOL)','Stop loss (%)','Target (%)','R:R','Hasil akhir (%)','Fee total (SOL)','PnL bersih (SOL)','Win / Loss','Keluar sesuai rencana?','Size sesuai aturan?','Jeda 30 menit dilakukan?','Skor disiplin (0-5)','Alasan entry','Catatan / pelajaran','ID','JSON'];
function sh_(){const ss=SpreadsheetApp.getActiveSpreadsheet();let s=ss.getSheetByName(NAMA);
  if(!s){s=ss.insertSheet(NAMA);s.appendRow(HEAD);s.setFrozenRows(1);s.getRange(1,1,1,HEAD.length).setFontWeight('bold');
    s.getRange('J:K').setNumberFormat('0%');s.getRange('M:M').setNumberFormat('0.0%')}return s}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function doPost(e){const b=JSON.parse(e.postData.contents);if(b.token!==TOKEN)return out_({ok:false});
  const s=sh_(),L=s.getLastRow(),ids=L>1?s.getRange(2,23,L-1,1).getValues().flat():[];
  b.rows.forEach(r=>{const i=ids.indexOf(r[22]);if(i>=0)s.getRange(i+2,1,1,r.length).setValues([r]);else{s.appendRow(r);ids.push(r[22])}});
  return out_({ok:true,n:b.rows.length})}
function doGet(e){if(e.parameter.token!==TOKEN)return out_({ok:false});
  const s=sh_(),L=s.getLastRow();return out_({ok:true,rows:L>1?s.getRange(2,24,L-1,1).getValues().flat().filter(String).map(JSON.parse):[]})}
