/*
خطوات التفعيل (مرة واحدة):
1) افتح sheets.new لإنشاء جدول Google جديد (سمّه "طلبات المتجر").
2) من القائمة: الإضافات (Extensions) ← Apps Script.
3) احذف الكود الموجود والصق هذا الملف كله مكانه.
4) غيّر قيمة KEY في السطر التالي إلى كلمة سر خاصة بك (حروف وأرقام).
5) اضغط Deploy ← New deployment ← النوع: Web app.
   - Execute as: Me
   - Who has access: Anyone
   ثم Deploy ووافق على الأذونات.
6) انسخ رابط Web app (ينتهي بـ /exec) وألصقه في admin.html ← الإعدادات ← «رابط استقبال الطلبات».
7) نزّل data.js المحدث وارفعه على الاستضافة. ثم في تبويب «الطلبات» اكتب نفس كلمة السر.
ملاحظة: إذا عدلت الكود لاحقا اعمل Deploy ← Manage deployments ← Edit ← New version.
*/
const KEY='MOSSAB000'; // نفس كلمة السر المستخدمة في لوحة التحكم

/* ===== النشر التلقائي على صفحة فيسبوك =====
أضف في Project Settings ← Script properties خاصيتين:
FB_PAGE_ID = رقم صفحتك
FB_TOKEN   = رمز وصول الصفحة (Page Access Token)
لا تكتب الرمز داخل الكود. */
const FB_VER='v26.0';
function fbPageToken(base,tok){
  // يحوّل رمز مستخدم النظام إلى رمز الصفحة (Page token). إن كان الرمز أصلا رمز صفحة يرجع الرمز نفسه.
  try{
    const r=JSON.parse(UrlFetchApp.fetch(base+'?fields=access_token&access_token='+encodeURIComponent(tok),{muteHttpExceptions:true}).getContentText());
    if(r.access_token)return {t:r.access_token};
    return {t:tok,err:(r.error&&r.error.message)||''};
  }catch(x){return {t:tok,err:String(x)}}
}
function fbPost(d){
  const P=PropertiesService.getScriptProperties(),tok0=String(P.getProperty('FB_TOKEN')||'').trim(),pid=String(P.getProperty('FB_PAGE_ID')||'').trim();
  if(!tok0||!pid)return {ok:false,error:'setup'};
  const base='https://graph.facebook.com/'+FB_VER+'/'+pid,msg=String(d.message||'').slice(0,5000);
  if(!msg)return {ok:false,error:'empty'};
  const pt=fbPageToken(base,tok0),tok=pt.t;
  const ids=[],imgs=(Array.isArray(d.images)?d.images:[]).slice(0,6);let lastErr='';
  imgs.forEach(function(s){
    const m=String(s).match(/^data:(.+?);base64,(.+)$/);if(!m)return;
    try{
      const blob=Utilities.newBlob(Utilities.base64Decode(m[2]),m[1],'p.jpg');
      const r=JSON.parse(UrlFetchApp.fetch(base+'/photos',{method:'post',payload:{source:blob,published:'false',access_token:tok},muteHttpExceptions:true}).getContentText());
      if(r.id)ids.push(r.id);else lastErr=(r.error&&r.error.message)||'photo';
    }catch(x){lastErr=String(x)}
  });
  if(imgs.length&&!ids.length)return {ok:false,error:'تعذر رفع الصور: '+lastErr};
  const pl={message:msg,access_token:tok};
  ids.forEach(function(id,i){pl['attached_media['+i+']']=JSON.stringify({media_fbid:id})});
  const r=JSON.parse(UrlFetchApp.fetch(base+'/feed',{method:'post',payload:pl,muteHttpExceptions:true}).getContentText());
  return r.id?{ok:true,id:r.id,photos:ids.length,total:imgs.length}:{ok:false,error:(r.error&&r.error.message)||'facebook'};
}
function sh(){
  const s=SpreadsheetApp.getActiveSpreadsheet();
  let t=s.getSheetByName('Orders');
  if(!t){t=s.insertSheet('Orders');t.appendRow(['id','date','name','phone','location','product','size','color','qty','total','status']);t.getRange('D:D').setNumberFormat('@')}
  return t;
}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function doPost(e){
  let d;try{d=JSON.parse(e.postData.contents)}catch(x){return out({ok:false})}
  const t=sh();
  if(d.action==='done'){
    if(d.key!==KEY)return out({ok:false});
    const v=t.getDataRange().getValues();
    for(let i=1;i<v.length;i++)if(String(v[i][0])===String(d.id)){t.getRange(i+1,11).setValue('تم التواصل');break}
    return out({ok:true});
  }
  if(d.action==='fbpost'){
    if(d.key!==KEY)return out({ok:false,error:'key'});
    return out(fbPost(d));
  }
  if(d.action==='status'){
    if(d.key!==KEY)return out({ok:false});
    const ok=['جديد','تم التواصل','تم الارسال','تم الاستلام','رجوع','رفض'];
    if(ok.indexOf(d.status)<0)return out({ok:false});
    const v=t.getDataRange().getValues();
    for(let i=1;i<v.length;i++)if(String(v[i][0])===String(d.id)){t.getRange(i+1,11).setValue(d.status);break}
    return out({ok:true});
  }
  if(d.action==='clear'){
    if(d.key!==KEY)return out({ok:false});
    if(t.getLastRow()>1)t.deleteRows(2,t.getLastRow()-1);
    return out({ok:true});
  }
  if(d.action==='delivered'||d.action==='delete'){
    if(d.key!==KEY)return out({ok:false});
    const v=t.getDataRange().getValues();
    for(let i=1;i<v.length;i++)if(String(v[i][0])===String(d.id)){
      if(d.action==='delete')t.deleteRow(i+1);else t.getRange(i+1,11).setValue('تم التسليم');
      break}
    return out({ok:true});
  }
  const c=s=>String(s||'').slice(0,500);
  if(!c(d.name)||!c(d.phone))return out({ok:false});
  t.appendRow([Date.now(),new Date(),c(d.name),c(d.phone),c(d.location),c(d.product),c(d.size),c(d.color),Number(d.qty)||1,Number(d.total)||0,'جديد']);
  return out({ok:true});
}
function doGet(e){
  if(!e||!e.parameter||e.parameter.key!==KEY)return out({ok:false,error:'key'});
  const v=sh().getDataRange().getValues(),h=v[0];
  return out({ok:true,orders:v.slice(1).map(r=>{const o={};h.forEach((k,i)=>o[k]=r[i]);return o}).reverse()});
}
