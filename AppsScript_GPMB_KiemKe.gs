// === GOOGLE APPS SCRIPT – dùng chung cho App web GPMB và App Kiểm kê điện thoại ===
const KK_FOLDER = 'GPMB_Anh_KiemKe';
const HH_COLS = ['code','name','cccd','phone','phone2','address','village','map','plot','project','device','surveyor','updated'];
const AS_COLS = ['id','code','household','type','landKind','name','qty','unit','desc','quality','price','photo','lat','lng','acc','date','surveyor','device','updated'];

function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}

function doGet(e){
  const a = (e.parameter||{}).action;
  if(a==='ping') return out_({ok:true,time:new Date().toISOString()});
  if(a==='pull'){
    const data = JSON.parse(PropertiesService.getScriptProperties().getProperty('GPMB_DATA')||'{}');
    return out_({ok:true,data:data});
  }
  return out_({ok:false,error:'Hành động không hợp lệ'});
}

function doPost(e){
  const lock = LockService.getScriptLock();
  try{
    lock.waitLock(30000);
    const req = JSON.parse(e.postData.contents);
    if(req.action==='appendKiemKe') return out_(appendKiemKe_(req));
    const props = PropertiesService.getScriptProperties();
    let data = JSON.parse(props.getProperty('GPMB_DATA')||'{}');
    if(req.action==='syncAll') data = req.data;
    else if(req.action==='syncSheet') data[req.sheet] = req.data;
    else throw new Error('Hành động không hợp lệ');
    props.setProperty('GPMB_DATA', JSON.stringify(data));
    writeSheets_(data);
    return out_({ok:true});
  }catch(err){
    return out_({ok:false,error:String(err.message||err)});
  }finally{
    try{lock.releaseLock();}catch(_){}
  }
}

function writeSheets_(data){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for(const key in data){
    const rows = data[key];
    if(!Array.isArray(rows) || rows.length===0) continue;
    let sh = ss.getSheetByName(key) || ss.insertSheet(key);
    const headers = Object.keys(rows[0]);
    const values = [headers].concat(rows.map(r=>headers.map(h=>r[h]==null?'':r[h])));
    sh.clear();
    sh.getRange(1,1,values.length,headers.length).setValues(values);
    sh.getRange(1,1,1,headers.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
}

// --- App kiểm kê điện thoại: ghi thêm/cập nhật theo khóa, KHÔNG ghi đè dữ liệu của máy khác ---
function appendKiemKe_(req){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const folder = getFolder_(KK_FOLDER);
  upsert_(ss,'KK_households',HH_COLS,req.households||[],'code');
  const rows = (req.assets||[]).map(function(a){
    if(a.photoData){
      const m = String(a.photoData).match(/^data:(image\/\w+);base64,(.+)$/);
      if(m){
        const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], (a.code||a.id)+'.jpg');
        a.photo = folder.createFile(blob).getUrl();   // mặc định chỉ người có quyền trên Drive mới xem được
      }
      delete a.photoData;
    }
    return a;
  });
  upsert_(ss,'KK_assets',AS_COLS,rows,'id');
  return {ok:true,households:(req.households||[]).length,assets:rows.length};
}

function getFolder_(name){
  const it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

function upsert_(ss,name,cols,rows,keyCol){
  if(!rows.length) return;
  let sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if(sh.getLastRow()===0){
    sh.getRange(1,1,1,cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const keyIdx = cols.indexOf(keyCol);
  const last = sh.getLastRow();
  const existing = {};
  if(last>1){
    sh.getRange(2,keyIdx+1,last-1,1).getValues().forEach(function(r,i){existing[String(r[0])]=i+2;});
  }
  const add = [];
  rows.forEach(function(r){
    const vals = cols.map(function(c){return r[c]==null?'':r[c];});
    const at = existing[String(r[keyCol])];
    if(at) sh.getRange(at,1,1,cols.length).setValues([vals]); else add.push(vals);
  });
  if(add.length) sh.getRange(sh.getLastRow()+1,1,add.length,cols.length).setValues(add);
}
