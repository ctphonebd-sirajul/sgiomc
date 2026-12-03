function doPost(e){
  var d=JSON.parse(e.postData.contents),ss=SpreadsheetApp.getActiveSpreadsheet();
  ['income','expense'].forEach(function(t){
    var sh=ss.getSheetByName(t)||ss.insertSheet(t);
    if(sh.getLastRow()==0)sh.appendRow(['id','তারিখ','নম্বর','খাত','টাকা','বিবরণ']);
    var ids=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,1).getValues().map(function(r){return String(r[0])}):[];
    (d[t]||[]).forEach(function(r){
      var row=[r.id,r.date,r.no,r.cat,r.amount,r.note||''],i=ids.indexOf(String(r.id));
      if(i>=0)sh.getRange(i+2,1,1,6).setValues([row]);else{sh.appendRow(row);ids.push(String(r.id));}
    });
  });
  return ContentService.createTextOutput('ok');
}
