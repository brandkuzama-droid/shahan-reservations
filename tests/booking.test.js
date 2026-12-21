// Runs the real Code.gs against an in-memory sheet that, like Google's, rejects a size mismatch.
const fs=require('fs');const g=fs.readFileSync(process.argv[2],'utf8');
const mk=()=>{const d=[];const sh={getLastRow:()=>d.length,getLastColumn:()=>d[0]?d[0].length:0,setFrozenRows(){},hideColumns(){},getDataRange:()=>({getDisplayValues:()=>d.map(r=>r.map(String))}),
 getRange:(r,c,n=1,m=1)=>{const o={setNumberFormat:()=>o,setFontWeight:()=>o,setValue:v=>{d[r-1][c-1]=v;return o},setValues:v=>{if(v.length!==n||v[0].length!==m)throw new Error('columns: data '+v[0].length+', range '+m);v.forEach((x,i)=>d[r-1+i]=x.slice());return o},getDisplayValues:()=>d.slice(r-1,r-1+n)};return o},d};return sh};
const sheets={};const ss={getSheetByName:n=>sheets[n]||null,insertSheet:n=>sheets[n]=mk()};
const props={PIN:'1'};const fmt=(d,tz,f)=>{const x=new Date(d.getTime()+3*36e5).toISOString();return f==='yyyy-MM-dd'?x.slice(0,10):f==='HH:mm'?x.slice(11,16):x.slice(0,16).replace('T',' ')};
const env={SpreadsheetApp:{openById:()=>ss,getActive:()=>ss},PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]??null,setProperty:(k,v)=>props[k]=v})},ContentService:{createTextOutput:s=>({setMimeType:()=>JSON.parse(s)}),MimeType:{}},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},Utilities:{getUuid:()=>crypto.randomUUID(),formatDate:fmt},Logger:{log(){}}};
const f=new Function(...Object.keys(env),g+';return{setup,doGet,doPost}')(...Object.values(env));f.setup();
const post=b=>f.doPost({postData:{contents:JSON.stringify(b)}});const day=fmt(new Date(Date.now()+864e5),'','yyyy-MM-dd');
const r=post({a:'book',branch:'b1',date:day,time:'20:00',seat:'outdoor',guests:3,name:'Test',phone:'0500000000',notes:'n',lang:'ar'});
console.log('book',r.ok,r.err||'');if(!r.ok)process.exit(1);
console.log('ready',post({a:'status',pin:'1',code:r.booking.code,status:'ready'}));
const a=f.doGet({parameter:{a:'admin',pin:'1',date:day}}).rows[0];console.log(a.status,!!a.ready_at,a.guests,a.seat,a.notes);
console.log('cancel',post({a:'cancel',code:r.booking.code,token:r.booking.token}));
