// Google Sheet me 2 tabs banayen: "STIs" (STIs_data.csv import karen) aur "Submissions" (khud ban jayegi)
const FOLDER_NAME = 'STI_Check_Images';
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet(e){ try{ return out_({ok:true,rows:getSTIs(e.parameter.emis||'')}); }catch(x){ return out_({ok:false,error:x.message}); } }
function doPost(e){ try{ const p=JSON.parse(e.postData.contents); return out_({ok:true,sub:saveCheck(p.sr,p.emis,p.checkNo,p.date,p.img)}); }catch(x){ return out_({ok:false,error:x.message}); } }
function ss_(){ return SpreadsheetApp.getActiveSpreadsheet(); }
function subSheet_(){
  let s=ss_().getSheetByName('Submissions');
  if(!s){ s=ss_().insertSheet('Submissions'); s.appendRow(['Sr','EMIS','Name','CNIC','CheckNo','CheckDate','ImageURL','Time']); }
  return s;
}
function getSTIs(emis){
  emis=String(emis).trim();
  const v=ss_().getSheetByName('STIs').getDataRange().getValues(); const h=v.shift();
  const subs={}; subSheet_().getDataRange().getValues().slice(1).forEach(r=>subs[r[0]]={checkNo:r[4],date:r[5],url:r[6]});
  const rows=v.filter(r=>String(r[3]).trim()===emis).map(r=>({sr:r[0],name:r[1],cnic:r[2],emis:String(r[3]),school:r[4],desig:r[5],stipend:r[6],sub:subs[r[0]]||null}));
  return rows;
}
function saveCheck(sr,emis,checkNo,date,b64){
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const st=getSTIs(emis).find(x=>String(x.sr)===String(sr)); if(!st) throw new Error('Record nahi mila');
    if(!checkNo||!date||!b64) throw new Error('Check number, date aur tasveer zaroori hain');
    const it=DriveApp.getFoldersByName(FOLDER_NAME); const folder=it.hasNext()?it.next():DriveApp.createFolder(FOLDER_NAME);
    const blob=Utilities.newBlob(Utilities.base64Decode(b64),'image/jpeg',emis+'_'+st.sr+'_'+st.name+'.jpg');
    const f=folder.createFile(blob); f.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);
    const s=subSheet_(); const v=s.getDataRange().getValues(); let idx=-1;
    for(let i=1;i<v.length;i++) if(String(v[i][0])===String(sr)){idx=i+1;break;}
    const row=[st.sr,st.emis,st.name,st.cnic,String(checkNo),date,f.getUrl(),new Date()];
    if(idx>0) s.getRange(idx,1,1,8).setValues([row]); else s.appendRow(row);
    return {checkNo:String(checkNo),date:date,url:f.getUrl()};
  } finally { lock.releaseLock(); }
}
