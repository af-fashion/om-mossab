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
const KEY='غيّر-هذه-الكلمة';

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
