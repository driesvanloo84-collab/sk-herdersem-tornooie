
import {getStore} from '@netlify/blobs';
import ExcelJS from 'exceljs';
import {createHmac,timingSafeEqual,randomUUID} from 'node:crypto';
const groups=Array.from({length:14},(_,i)=>'U'+(i+6));
const ts=()=>getStore({name:'skh-tournaments',consistency:'strong'});
const answers=()=>getStore({name:'skh-answers',consistency:'strong'});
const json=(obj,status=200,headers={})=>({statusCode:status,headers:{'Content-Type':'application/json; charset=utf-8','Cache-Control':'no-store',...headers},body:JSON.stringify(obj)});
const error=(msg,status=400)=>json({error:msg},status);
const hmac=(s)=>createHmac('sha256',process.env.SESSION_SECRET||'').update(s).digest('hex');
const eq=(a,b)=>{const x=Buffer.from(String(a||'')),y=Buffer.from(String(b||''));return x.length===y.length&&timingSafeEqual(x,y)};
function admin(event){
 const raw=String(event.headers.cookie||'').split(';').map(x=>x.trim()).find(x=>x.startsWith('skh_session='))?.slice(12);
 if(!raw||!process.env.SESSION_SECRET)return false;
 const [stamp,sig]=raw.split('.'); if(!/^\d+$/.test(stamp||'')||!/^[a-f0-9]{64}$/.test(sig||''))return false;
 if(Date.now()-Number(stamp)>43200000||Number(stamp)>Date.now()+60000)return false;
 return eq(sig,hmac(stamp));
}
function parse(event){if((event.body||'').length>25000)throw Error('Invoer te lang');return JSON.parse(event.body||'{}')}
const period={morning:'Voormiddag',afternoon:'Namiddag',all_day:'Hele dag'};
const statuses={accepted:'Aanvaard',declined:'Geweigerd',pending:'Onbeantwoord'};
function validate(b){
 const title=String(b.title||'').trim().slice(0,120),location=String(b.location||'').trim().slice(0,150);
 const date=String(b.date||'');
 const startTime=String(b.startTime||''),endTime=String(b.endTime||'');
 const groupIds=[...new Set((Array.isArray(b.groupIds)?b.groupIds:[]).map(String))].filter(x=>groups.includes(x));
 if(!title||!location||!/^\d{4}-\d{2}-\d{2}$/.test(date)||Number.isNaN(Date.parse(date))||!period[b.period]||!groupIds.length)throw Error('Vul naam, datum, locatie, dagdeel en leeftijdsgroepen correct in.');
 if([startTime,endTime].some(t=>t&&!/^([01]\d|2[0-3]):[0-5]\d$/.test(t)))throw Error('Ongeldig uur');
 if(startTime&&endTime&&endTime<startTime)throw Error('Einduur moet na beginuur liggen');
 return {title,location,date,startTime,endTime,period:b.period,groupIds,info:String(b.info||'').trim().slice(0,1500)};
}
async function list(isAdmin=false){
 const s=ts(),d=answers(),keys=(await s.list()).blobs;
 const items=await Promise.all(keys.map(async x=>s.get(x.key,{type:'json'})));
 return Promise.all(items.filter(Boolean).map(async t=>{
  const gs=await Promise.all(t.groupIds.map(async g=>{
   const a=await d.get(t.id+'_'+g,{type:'json'});
   return {name:g,status:a?.status||'pending',...(isAdmin?{trainerName:a?.trainerName||'',answeredAt:a?.answeredAt||''}:{})};
  }));
  return {...t,groups:gs};
 })).then(x=>x.sort((a,b)=>a.date.localeCompare(b.date)));
}
async function xlsx(){
 const all=await list(true),w=new ExcelJS.Workbook();w.creator='SK Herdersem';
 const summary=w.addWorksheet('Samenvatting'),detail=w.addWorksheet('Per leeftijdsgroep');
 summary.columns=[['Tornooi','title',32],['Datum','date',16],['Dagdeel','period',17],['Beginuur','startTime',12],['Einduur','endTime',12],['Locatie','location',30],['Aanvaard','accepted',12],['Geweigerd','declined',12],['Onbeantwoord','pending',16]].map(([header,key,width])=>({header,key,width}));
 detail.columns=[['Tornooi','title',32],['Datum','date',16],['Dagdeel','period',17],['Beginuur','startTime',12],['Einduur','endTime',12],['Locatie','location',30],['Leeftijdsgroep','group',18],['Antwoord','status',18],['Trainer','trainer',26],['Antwoorddatum','answeredAt',26],['Info','info',44]].map(([header,key,width])=>({header,key,width}));
 for(const t of all){
  const c={title:t.title,date:t.date,period:period[t.period],startTime:t.startTime||'',endTime:t.endTime||'',location:t.location};
  summary.addRow({...c,accepted:t.groups.filter(x=>x.status==='accepted').length,declined:t.groups.filter(x=>x.status==='declined').length,pending:t.groups.filter(x=>x.status==='pending').length});
  t.groups.forEach(g=>detail.addRow({...c,group:g.name,status:statuses[g.status],trainer:g.trainerName,answeredAt:g.answeredAt,info:t.info||''}));
 }
 for(const s of [summary,detail]){s.views=[{state:'frozen',ySplit:1}];s.getRow(1).font={bold:true,color:{argb:'FFFFFFFF'}};s.getRow(1).fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF0961AA'}};s.autoFilter={from:'A1',to:s.getRow(1).getCell(s.columnCount).address}}
 const content=Buffer.from(await w.xlsx.writeBuffer()).toString('base64');
 return {statusCode:200,isBase64Encoded:true,headers:{'Content-Type':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet','Content-Disposition':'attachment; filename="SK-Herdersem-tornooien.xlsx"','Cache-Control':'no-store'},body:content};
}
const legacyHandler=async(event)=>{
 try{
  const path=(event.path||'').replace(/^\/\.netlify\/functions\/api/,'').replace(/^\/api/,'')||'/';
  const method=event.httpMethod;const isAdmin=admin(event);
  if(!['GET','POST','PUT','DELETE'].includes(method))return error('Ongeldige methode',405);
  if(method!=='GET'){
   const origin=event.headers.origin,host=event.headers.host;
   if(origin&&host&&new URL(origin).host!==host)return error('Ongeldige herkomst',403);
  }
  if(path==='/groups'&&method==='GET')return json(groups);
  if(path==='/me'&&method==='GET')return json({admin:isAdmin});
  if(path==='/tournaments'&&method==='GET')return json(await list(isAdmin));
  if(path==='/login'&&method==='POST'){
   if(!process.env.ADMIN_EMAIL||!process.env.ADMIN_PASSWORD||!process.env.SESSION_SECRET||process.env.SESSION_SECRET.length<32)return error('Beheerder nog niet ingesteld in Netlify',503);
   const b=parse(event);
   if(!eq(b.email,process.env.ADMIN_EMAIL)||!eq(b.password,process.env.ADMIN_PASSWORD))return error('Ongeldige inloggegevens',401);
   const stamp=String(Date.now()),cookie='skh_session='+stamp+'.'+hmac(stamp)+'; Path=/; Max-Age=43200; Secure; HttpOnly; SameSite=Strict';
   return json({ok:true},200,{'Set-Cookie':cookie});
  }
  if(path==='/logout'&&method==='POST')return json({ok:true},200,{'Set-Cookie':'skh_session=; Path=/; Max-Age=0; Secure; HttpOnly; SameSite=Strict'});
  if(path==='/export'&&method==='GET'){if(!isAdmin)return error('Niet aangemeld',401);return xlsx()}
  if(path==='/tournaments'&&method==='POST'){
   if(!isAdmin)return error('Niet aangemeld',401);
   const t={id:randomUUID(),...validate(parse(event)),createdAt:new Date().toISOString()};
   await ts().setJSON('t_'+t.id,t);return json(t,201);
  }
  const m=path.match(/^\/tournaments\/([a-f0-9-]{36})(\/decision)?$/);
  if(m){
   const key='t_'+m[1],t=await ts().get(key,{type:'json'});if(!t)return error('Tornooi niet gevonden',404);
   if(m[2]&&method==='PUT'){
    const b=parse(event),g=String(b.groupId||'');
    const trainerName=String(b.trainerName||'').trim().replace(/\s+/g,' ');
    if(!t.groupIds.includes(g)||!['accepted','declined'].includes(b.status))return error('Ongeldige keuze');
    if(trainerName.length<2||trainerName.length>100||/[<>\x00-\x1f]/.test(trainerName))return error('Vul een geldige trainernaam in.');
    await answers().setJSON(t.id+'_'+g,{status:b.status,trainerName,answeredAt:new Date().toISOString()});
    return json({ok:true});
   }
   if(!isAdmin)return error('Niet aangemeld',401);
   if(!m[2]&&method==='PUT'){
    const next={...t,...validate(parse(event))};await ts().setJSON(key,next);return json(next);
   }
   if(!m[2]&&method==='DELETE'){
    await ts().delete(key);
    await Promise.all(groups.map(g=>answers().delete(t.id+'_'+g)));
    return json({ok:true});
   }
  }
  return error('Onbekende route',404);
 }catch(e){return error(e?.message||'Serverfout',400)}
};


/**
 * Netlify Functions v2 entrypoint.
 * Uses the Request/Response API so Netlify Blobs receives its site-scoped
 * credentials automatically, rather than relying on legacy Lambda compatibility.
 */
export default async function handler(request, context) {
  const url = new URL(request.url);
  const bytes = ['GET', 'HEAD'].includes(request.method) ? '' : await request.text();
  const event = {
    httpMethod: request.method,
    path: url.pathname,
    body: bytes,
    headers: Object.fromEntries([...request.headers].map(([key, value]) => [key.toLowerCase(), value])),
  };
  const result = await legacyHandler(event);
  const headers = new Headers(result.headers || {});
  const body = result.isBase64Encoded
    ? Uint8Array.from(Buffer.from(result.body, 'base64'))
    : result.body ?? '';
  return new Response(body, { status: result.statusCode ?? 200, headers });
}
