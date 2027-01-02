// PAAGRICO x ASEAN Pickleball — registrations, approvals and results (Google Apps Script)
const PIN = 'change-this-pin';          // <-- CHANGE THIS: your organizer/admin passcode
const CAP = 64;
const H = ['ID','Date','Team','Player 1','Player 2','Country','Phone','Email','Type','Original Code','Team Code','Fee','Status','Slot'];

function sheet_(n, head){ const ss=SpreadsheetApp.getActive(); let s=ss.getSheetByName(n); if(!s){ s=ss.insertSheet(n); s.appendRow(head);} return s; }
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function rows_(){ const v=sheet_('Registrations',H).getDataRange().getValues(); v.shift();
  return v.map((r,i)=>({row:i+2,id:String(r[0]),date:r[1],team:r[2],p1:r[3],p2:r[4],country:r[5],phone:String(r[6]),email:r[7],wild:r[8]==='Wild Card',oldCode:r[9],code:r[10],fee:r[11],status:r[12],slot:r[13]||0})); }
function results_(){ const v=sheet_('Results',['Key','A','B']).getDataRange().getValues(); v.shift(); const o={}; v.forEach(r=>o[r[0]]={a:r[1],b:r[2]}); return o; }

function doGet(e){
  const p=e.parameter||{};
  if(p.action==='admin'){ return p.pin===PIN ? out_({teams:rows_()}) : out_({error:'pin'}); }
  // public: approved teams only, no phone/email
  const teams=rows_().filter(t=>t.status==='Approved').sort((a,b)=>a.slot-b.slot)
    .map(t=>({team:t.team,country:t.country,code:t.code,wild:t.wild,oldCode:t.oldCode,slot:t.slot}));
  return out_({teams:teams,results:results_()});
}

function doPost(e){
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{
    const d=JSON.parse(e.postData.contents);
    if(d.action==='register'){
      const all=rows_();
      const main=all.filter(t=>!t.wild&&t.status==='Approved').length;
      if(!d.wild && main>=CAP) return out_({error:'full'});
      if(!d.team||!d.p1||!d.p2||!d.email) return out_({error:'Missing details'});
      let code; do{ code='PAG-S1-'+String(Math.floor(10000+Math.random()*90000))+(d.wild?'-WC':''); }while(all.some(t=>t.code===code));
      sheet_('Registrations',H).appendRow([Date.now(),new Date(),d.team,d.p1,d.p2,d.country,"'"+d.phone,d.email,d.wild?'Wild Card':'Main Draw',d.oldCode||'',code,d.fee,'Pending','']);
      try{ MailApp.sendEmail(Session.getEffectiveUser().getEmail(),'New pickleball registration: '+d.team,'Team '+d.team+' ('+code+') is waiting for payment approval.'); }catch(x){}
      return out_({ok:true,code:code});
    }
    if(d.pin!==PIN) return out_({error:'pin'});
    if(d.action==='setStatus'){
      const all=rows_(), t=all.find(r=>r.id===String(d.id)); if(!t) return out_({error:'not found'});
      const s=sheet_('Registrations',H);
      s.getRange(t.row,13).setValue(d.status);
      if(d.status==='Approved' && !t.wild && !t.slot){
        const slot=Math.max(0,...all.filter(r=>!r.wild).map(r=>r.slot))+1;
        if(slot>CAP) return out_({error:'Bracket is full (64)'});
        s.getRange(t.row,14).setValue(slot);
      }
      return out_({ok:true});
    }
    if(d.action==='saveResult'||d.action==='clearResult'){
      const s=sheet_('Results',['Key','A','B']), v=s.getDataRange().getValues(); let at=0;
      for(let i=1;i<v.length;i++) if(v[i][0]===d.key) at=i+1;
      if(d.action==='clearResult'){ if(at) s.deleteRow(at); }
      else if(at) s.getRange(at,2,1,2).setValues([[d.a,d.b]]); else s.appendRow([d.key,d.a,d.b]);
      return out_({ok:true});
    }
    return out_({error:'unknown action'});
  } finally { lock.releaseLock(); }
}
