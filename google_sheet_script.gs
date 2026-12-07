// Fitter Meter Replacement - Google Sheet Apps Script (v3: login + roles)
// Deploy: Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone
var SALT='SNGPL';
var DEFAULT_USERS=[['Muhammad Jabran','admin','142536'],['Tariq','store','445566'],['Jawad Ayub','fitter','147258'],['Hafiz Zahid','fitter','456789'],['Aqib Shehzad','fitter','369258'],['Adeel','fitter','987456'],['Jameel','fitter',''],['Abdul Jabbar Cs Chakwal','fitter',''],['Tahir Majeed CC Khewra','fitter',''],['Moeed Shah Cc Choa Saiden shah','fitter','']];
var REP=['Key','Fitter','ID','Account ID','Consumer Name','Address','TBS','Old Meter No','Old Reading','New Meter No','Reason','Replacement Date','Old Return Date','Updated'];
var ISS=['Key','Fitter','ID','Meter No','Box','Issue Date','Status','Updated'];

function norm_(v){return String(v||'').trim().toLowerCase().replace(/\s+/g,' ')}
function hash_(name,pin){
  var b=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,SALT+'|'+norm_(name)+'|'+String(pin),Utilities.Charset.UTF_8);
  return b.map(function(x){return ('0'+(x&0xFF).toString(16)).slice(-2)}).join('');
}
function sheet_(n,h,textCols,hideFirst){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),s=ss.getSheetByName(n);
  if(!s){
    s=ss.insertSheet(n);s.appendRow(h);s.setFrozenRows(1);
    if(textCols)s.getRange(1,1,s.getMaxRows(),textCols).setNumberFormat('@');
    if(hideFirst)s.hideColumns(1);
    return {s:s,created:true};
  }
  return {s:s,created:false};
}
function init_(){
  sheet_('Assign',['Fitter','From','To','Date','Note'],5);
  var u=sheet_('Users',['Name','Role (admin / store / fitter)','PIN'],3);
  if(u.created)DEFAULT_USERS.forEach(function(r){u.s.appendRow(r)});
  sheet_('ACL',['Account ID','Consumer Name','Address','Meter No / Badge','TBS'],5);
  var c=sheet_('Config',['Key','Value'],2);
  if(c.created)c.s.appendRow(['ACL Version','1']);
  sheet_('Replaced',REP,13,true);
  sheet_('Received',ISS,7,true);
}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function fmtD_(v){
  if(v instanceof Date)return Utilities.formatDate(v,Session.getScriptTimeZone(),'dd-MM-yyyy');
  return String(v||'').trim();
}
function users_(){
  var s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users'),r=[];
  if(s&&s.getLastRow()>1)s.getRange(2,1,s.getLastRow()-1,3).getValues().forEach(function(x,i){
    var n=String(x[0]).trim();if(n)r.push({n:n,r:norm_(x[1]),p:String(x[2]).trim(),row:i+2});
  });
  return r;
}
function auth_(n,h,roles){
  var nn=norm_(n),u=users_().filter(function(x){return norm_(x.n)===nn})[0];
  if(!u||!u.p||!h)return null;
  if(hash_(u.n,u.p)!==h)return null;
  if(roles&&roles.indexOf(u.r)<0)return null;
  return u;
}
function aclv_(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),a=ss.getSheetByName('ACL'),c=ss.getSheetByName('Config');
  var n=a?Math.max(0,a.getLastRow()-1):0,v=(c&&c.getLastRow()>1)?String(c.getRange(2,2).getValue()):'1';
  return n+'|'+v;
}
function fitters_(){return users_().filter(function(u){return u.r==='fitter'}).map(function(u){return u.n})}
function expand_(f,t){
  f=String(f).replace(/\D/g,'');t=String(t).replace(/\D/g,'');
  if(!f)return [];
  var n=t?(+t-+f+1):1;if(n<1||n>2000)n=1;
  var a=[];for(var k=0;k<n;k++)a.push(String(+f+k).padStart(f.length,'0'));
  return a;
}
function assigned_(name){
  var s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assign'),items=[],nm=norm_(name);
  if(!s||s.getLastRow()<2||!nm)return items;
  s.getRange(2,1,s.getLastRow()-1,4).getValues().forEach(function(r,i){
    if(norm_(r[0])!==nm)return;
    var d=fmtD_(r[3]);
    expand_(r[1],r[2]).forEach(function(m){items.push({m:m,d:d,b:'R'+(i+2)})});
  });
  return items;
}
function summary_(){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),map={},order=[];
  fitters_().forEach(function(n){map[norm_(n)]={f:n,as:0,rp:0,ret:0};order.push(norm_(n))});
  function g(n){var k=norm_(n);if(!map[k]){map[k]={f:n,as:0,rp:0,ret:0};order.push(k)}return map[k]}
  var a=ss.getSheetByName('Assign');
  if(a&&a.getLastRow()>1)a.getRange(2,1,a.getLastRow()-1,3).getValues().forEach(function(r){if(String(r[0]).trim())g(r[0]).as+=expand_(r[1],r[2]).length});
  var p=ss.getSheetByName('Replaced');
  if(p&&p.getLastRow()>1)p.getRange(2,1,p.getLastRow()-1,13).getValues().forEach(function(r){if(String(r[1]).trim()){var x=g(r[1]);x.rp++;if(String(r[12]).trim())x.ret++}});
  return order.map(function(k){var x=map[k];return {f:x.f,as:x.as,rp:x.rp,held:Math.max(0,x.as-x.rp),ret:x.ret,pend:x.rp-x.ret}});
}
function dkey_(v){var m=/^(\d{2})-(\d{2})-(\d{4})$/.exec(String(v||''));return m?m[3]+m[2]+m[1]:''}
function report_(from,to){
  var ss=SpreadsheetApp.getActiveSpreadsheet(),map={},asg={},fk=dkey_(from),tk=dkey_(to);
  var a=ss.getSheetByName('Assign');
  if(a&&a.getLastRow()>1)a.getRange(2,1,a.getLastRow()-1,3).getValues().forEach(function(r){var f=String(r[0]).trim();if(f)asg[f]=(asg[f]||0)+expand_(r[1],r[2]).length});
  var p=ss.getSheetByName('Replaced');
  if(p&&p.getLastRow()>1)p.getRange(2,1,p.getLastRow()-1,13).getValues().forEach(function(r){
    var f=String(r[1]).trim();if(!f)return;
    var d=dkey_(fmtD_(r[11]));
    if(fk&&d&&d<fk)return;if(tk&&d&&d>tk)return;
    var t=String(r[6]).trim()||'(TBS not found)',k=f+'|'+t;
    if(!map[k])map[k]={f:f,t:t,rp:0,ret:0};
    map[k].rp++;if(String(r[12]).trim())map[k].ret++;
  });
  return {rows:Object.keys(map).map(function(k){return map[k]}),as:asg};
}
function doGet(e){
  init_();
  var p=(e&&e.parameter)||{},a=p.action||'ping';
  try{
    if(a==='ping')return out_({ok:true,msg:'ready'});
    if(a==='users')return out_({ok:true,users:users_().map(function(u){return {n:u.n,r:u.r,h:u.p?hash_(u.n,u.p):''}})});
    var u=auth_(p.auth,p.ah);
    if(!u)return out_({ok:false,error:'auth'});
    var staff=(u.r==='admin'||u.r==='store');
    if(a==='assigned'){
      if(!staff&&norm_(p.fitter)!==norm_(u.n))return out_({ok:false,error:'denied'});
      return out_({ok:true,items:assigned_(p.fitter),fitters:fitters_(),aclv:aclv_()});
    }
    if(a==='acl'){
      var s=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ACL'),total=Math.max(0,s.getLastRow()-1),from=+p.from||0,cnt=+p.count||4000,rows=[];
      if(from<total)rows=s.getRange(2+from,1,Math.min(cnt,total-from),5).getValues().map(function(r){return r.map(function(x){return String(x==null?'':x).trim()})});
      return out_({ok:true,rows:rows,total:total});
    }
    if(a==='restore'){
      if(!staff&&norm_(p.fitter)!==norm_(u.n))return out_({ok:false,error:'denied'});
      var ss=SpreadsheetApp.getActiveSpreadsheet(),nm=norm_(p.fitter),res={ok:true,rep:[],iss:[]};
      [['Replaced','rep',10],['Received','iss',4]].forEach(function(c){
        var s2=ss.getSheetByName(c[0]);if(!s2||s2.getLastRow()<2)return;
        s2.getRange(2,1,s2.getLastRow()-1,3+c[2]).getValues().forEach(function(r){
          if(norm_(r[1])===nm)res[c[1]].push({id:String(r[2]),v:r.slice(3,3+c[2]).map(function(x){return fmtD_(x)})});
        });
      });
      return out_(res);
    }
    if(!staff)return out_({ok:false,error:'denied'});
    if(a==='assignlist'){
      var as=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assign'),rows2=[];
      if(as.getLastRow()>1){
        var from2=Math.max(2,as.getLastRow()-59);
        as.getRange(from2,1,as.getLastRow()-from2+1,5).getValues().forEach(function(r,i){rows2.push({row:from2+i,fitter:String(r[0]),from:String(r[1]),to:String(r[2]),date:fmtD_(r[3]),note:String(r[4])})});
      }
      return out_({ok:true,rows:rows2.reverse()});
    }
    if(a==='summary')return out_({ok:true,rows:summary_()});
    if(a==='report'){var rr=report_(p.from,p.to);return out_({ok:true,rows:rr.rows,as:rr.as})}
    if(a==='allusers'){
      if(u.r!=='admin')return out_({ok:false,error:'denied'});
      return out_({ok:true,users:users_().map(function(x){return {n:x.n,r:x.r,p:x.p}})});
    }
    return out_({ok:false,error:'unknown'});
  }catch(err){return out_({ok:false,error:String(err)})}
}
function doPost(e){
  var lock=LockService.getScriptLock();lock.waitLock(25000);
  try{
    init_();
    var d=JSON.parse(e.postData.contents),au=d.auth||{},u=auth_(au.n,au.h);
    if(!u)return out_({ok:false,error:'auth'});
    var staff=(u.r==='admin'||u.r==='store'),ss=SpreadsheetApp.getActiveSpreadsheet();
    if(d.act==='assign'){
      if(!staff)return out_({ok:false,error:'denied'});
      var as=ss.getSheetByName('Assign');
      as.appendRow([String(d.fitter),String(d.from),String(d.to||''),String(d.date||''),'by '+u.n]);
      return out_({ok:true});
    }
    if(d.act==='unassign'){
      if(!staff)return out_({ok:false,error:'denied'});
      var as2=ss.getSheetByName('Assign'),r=+d.row;
      if(r>=2&&r<=as2.getLastRow()&&norm_(as2.getRange(r,1).getValue())===norm_(d.fitter))as2.deleteRow(r);
      return out_({ok:true});
    }
    if(d.act==='setuser'||d.act==='deluser'){
      if(u.r!=='admin')return out_({ok:false,error:'denied'});
      var us=ss.getSheetByName('Users'),all=users_(),nn=norm_(d.name),cur=all.filter(function(x){return norm_(x.n)===nn})[0];
      if(d.act==='setuser'){
        var role=norm_(d.role),pin=String(d.pin||'').replace(/\D/g,'');
        if(['admin','store','fitter'].indexOf(role)<0||String(d.name||'').trim()==='')return out_({ok:false,error:'bad'});
        if(pin&&(pin.length<4||pin.length>8))return out_({ok:false,error:'pin'});
        if(cur){
          us.getRange(cur.row,1,1,2).setValues([[String(d.name).trim(),role]]);
          if(pin)us.getRange(cur.row,3).setValue(pin);
        }else us.appendRow([String(d.name).trim(),role,pin]);
      }else{
        if(!cur)return out_({ok:true});
        var admins=all.filter(function(x){return x.r==='admin'});
        if(cur.r==='admin'&&admins.length<=1)return out_({ok:false,error:'lastadmin'});
        us.deleteRow(cur.row);
      }
      return out_({ok:true});
    }
    // fitter data push
    var f=d.fitter||'',now=new Date();
    if(!staff&&norm_(f)!==norm_(u.n))return out_({ok:false,error:'denied'});
    var S={rep:ss.getSheetByName('Replaced'),iss:ss.getSheetByName('Received')};
    ['rep','iss'].forEach(function(t){
      var s=S[t],last=s.getLastRow(),idx={};
      if(last>1)s.getRange(2,1,last-1,1).getValues().forEach(function(r,i){idx[String(r[0])]=i+2});
      (d.up||[]).filter(function(o){return o.t===t}).forEach(function(o){
        var k=f+'|'+o.id,row=[k,f,o.id].concat(o.v,[now]);
        if(idx[k]){s.getRange(idx[k],1,1,row.length).setValues([row])}
        else{s.appendRow(row);idx[k]=s.getLastRow()}
      });
      (d.del||[]).filter(function(o){return o.t===t}).map(function(o){return idx[f+'|'+o.id]}).filter(Boolean).sort(function(a,b){return b-a}).forEach(function(r){s.deleteRow(r)});
    });
    return out_({ok:true});
  }catch(err){return out_({ok:false,error:String(err)})}
  finally{lock.releaseLock()}
}
