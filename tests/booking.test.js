// Runs the real Code.gs against an in-memory sheet that, like Google's, rejects a size mismatch.
const fs=require('fs');const g=fs.readFileSync(process.argv[2],'utf8');
const mk=()=>{const d=[];const sh={clearContents(){d.length=0},appendRow:r=>{d.push(r.slice())},getLastRow:()=>d.length,getLastColumn:()=>d[0]?d[0].length:0,setFrozenRows(){},hideColumns(){},getDataRange:()=>({getDisplayValues:()=>d.map(r=>r.map(String))}),
 getRange:(r,c,n=1,m=1)=>{if(r==='H:H')return{createTextFinder:id=>({matchEntireCell:()=>({findNext:()=>{const i=d.findIndex(x=>x[7]===id);return i<0?null:{getRow:()=>i+1}}})})};const o={getValue:()=>d[r-1][c-1],setNumberFormat:()=>o,setFontWeight:()=>o,setValue:v=>{d[r-1][c-1]=v;return o},setValues:v=>{if(v.length!==n||v[0].length!==m)throw new Error('columns: data '+v[0].length+', range '+m);v.forEach((x,i)=>d[r-1+i]=x.slice());return o},getDisplayValues:()=>d.slice(r-1,r-1+n)};return o},d};return sh};
const sheets={};const ss={getSheetByName:n=>sheets[n]||null,insertSheet:n=>sheets[n]=mk()};
const props={PIN:'1'};const fmt=(d,tz,f)=>{const x=new Date(d.getTime()+3*36e5).toISOString();return f==='yyyy-MM-dd'?x.slice(0,10):f==='HH:mm'?x.slice(11,16):x.slice(0,16).replace('T',' ')};
const cache={};let propReads=0;
const env={CacheService:{getScriptCache:()=>({get:k=>cache[k]??null,put:(k,v)=>{if(cache.DOWN)throw new Error('cache down');cache[k]=v}})},SpreadsheetApp:{flush(){},openById:()=>ss,getActive:()=>ss},PropertiesService:{getScriptProperties:()=>({getProperty:k=>{propReads++;return props[k]??null},setProperty:(k,v)=>props[k]=v})},ContentService:{createTextOutput:s=>({setMimeType:()=>JSON.parse(s)}),MimeType:{}},LockService:{getScriptLock:()=>({tryLock:()=>true,waitLock(){if(props.BUSY)throw new Error('lock busy')},releaseLock(){}})},Utilities:{parseDate:s=>new Date(s.replace(' ','T')+':00+03:00'),getUuid:()=>crypto.randomUUID(),formatDate:fmt},Logger:{log(){}}};
const f=new Function(...Object.keys(env),g+';return{setup,doGet,doPost,logMsg,sendReminders,sheet,HEAD,notifyStaff,notify,useMapTemplates,sendOffers}')(...Object.values(env));f.setup();
const post=b=>f.doPost({postData:{contents:JSON.stringify(b)}});const day=fmt(new Date(Date.now()+864e5),'','yyyy-MM-dd');
const r=post({a:'book',branch:'b1',date:day,time:'20:00',seat:'outdoor',guests:3,name:'Test',phone:'0500000000',notes:'n',lang:'ar'});
console.log('book',r.ok,r.err||'');if(!r.ok)process.exit(1);
console.log('ready',post({a:'status',pin:'1',code:r.booking.code,status:'ready'}));
const a=f.doGet({parameter:{a:'admin',pin:'1',date:day}}).rows[0];console.log(a.status,!!a.ready_at,a.guests,a.seat,a.notes);
// Nothing is cancelled by itself, however late the guest is; a no-show marked by staff frees the table.
const st=()=>f.doGet({parameter:{a:'admin',pin:'1',date:day}}).rows[0];
const log=s=>f.logMsg({code:r.booking.code,phone:'966500000000',dir:'out',kind:'shahan_table_ready_5min',status:s,text:'x'});
f.sheet().getRange(2,f.HEAD.indexOf('ready_at')+1).setValue(new Date(Date.now()-6*6e4).toISOString());
f.sheet().getRange(2,f.HEAD.indexOf('ready_at')+1).setValue(new Date(Date.now()-50*6e4).toISOString());
log('sent');f.sendReminders();const s1=st();log('delivered');const s2=st();f.sendReminders();const s3=st();
const tb=()=>f.doGet({parameter:{a:'avail',branch:'b1',date:day}}).tb['outdoor@20:00']||0,t1=tb();post({a:'status',pin:'1',code:r.booking.code,status:'noshow'});const t2=tb();post({a:'status',pin:'1',code:r.booking.code,status:'ready'});
console.log('accepted only:',s1.status,s1.ready_sent,'| delivered:',s2.ready_sent,s3.status);
if(s1.status!=='ready'||s1.ready_sent||!s2.ready_sent||s3.status!=='ready'||t1!==1||t2!==0||!s1.created){console.log('FAIL no auto-cancel',t1,t2);process.exit(1)}
// A busy booking lock must not stop webhooks, and webhooks must not need it.
props.WH_KEY='k';props.WA_PHONE_ID='9';props.BUSY=1;
const wb=id=>post({a:'wa_in',key:'k',body:{entry:[{changes:[{value:{metadata:{phone_number_id:id},messages:[{from:'966511111111',id:'w1',type:'text',timestamp:'1790000000',text:{body:'hi'}}]}}]}]}});
const own=wb('9'),other=wb('8');delete props.BUSY;console.log('webhook while busy:',own.n,'other number:',other.n);
if(own.n!==1||other.n!==0){console.log('FAIL webhook');process.exit(1)}
// Staff alerts: up to 5 numbers, one request each, sent together.
const ph=n=>Array.from({length:n},(_,i)=>'055000000'+i).join('، ');let batch=[];props.WA_TOKEN='t';
globalThis.UrlFetchApp={fetchAll:a=>{batch=a;return a.map((_,i)=>({getResponseCode:()=>200,getContentText:()=>JSON.stringify({messages:[{id:'st'+i}]})}))}};
const six=post({a:'staff',pin:'1',phones:ph(6)}),five=post({a:'staff',pin:'1',phones:ph(5)});
f.notifyStaff({code:'S1',date:day,time:'20:00',seat:'indoor',guests:2,name:'A',phone:'0500000000'});
console.log('staff 6:',six.ok,'5:',five.ok,'sent:',batch.length);
if(six.ok||!five.ok||batch.length!==5||JSON.parse(batch[4].payload).to!=='966550000004'){console.log('FAIL staff');process.exit(1)}
const ch=f.doGet({parameter:{a:'chats',pin:'1'}}).chats.map(c=>c.phone);
if(ch.some(p=>p.startsWith('96655000000'))){console.log('FAIL staff in chat',ch);process.exit(1)}
console.log('staff kept out of chat');delete props.STAFF_PHONES;
// Map button: old reminder until switched on, then the new one, and back to the old one if Meta refuses it.
let used=[],bad=false;globalThis.UrlFetchApp.fetch=(u,o)=>{const n=JSON.parse(o.payload).template.name;used.push(n);const no=bad&&/_map$/.test(n);return{getResponseCode:()=>no?400:200,getContentText:()=>JSON.stringify(no?{error:{code:132001,message:'x'}}:{messages:[{id:'m'}]})}};
const nb={code:'S2',branch:'b1',date:day,time:'20:00',guests:2,name:'A',phone:'0500000000',lang:'ar'};
f.notify(nb,'reminder');props.WA_MAP='1';f.notify(nb,'reminder');bad=true;const last=f.notify(nb,'reminder');
console.log('map button:',used.join(' '),last);
if(used.join()!=='shahan_reminder_15min,shahan_reminder_map,shahan_reminder_map,shahan_reminder_15min'||last!=='sent'){console.log('FAIL map');process.exit(1)}
if(!JSON.stringify(f.doGet({parameter:{a:'chats',pin:'1'}})).includes('التوجه للموقع')){console.log('FAIL map text in chat');process.exit(1)}
// The switch turns on only when both are approved.
const meta=(a,b)=>{globalThis.UrlFetchApp.fetch=()=>({getResponseCode:()=>200,getContentText:()=>JSON.stringify({data:[{name:'shahan_ticket_map',status:a,category:'UTILITY'},{name:'shahan_reminder_map',status:b,category:'UTILITY'}]})});delete props.WA_MAP;f.useMapTemplates();return props.WA_MAP==='1'};
const half=meta('PENDING','APPROVED'),both=meta('APPROVED','APPROVED');console.log('switch: one approved',half,'both',both);
if(half||!both){console.log('FAIL switch');process.exit(1)}
// The every-minute job checks by itself, only on the tenth minutes.
delete props.WA_MAP;const gm=Date.prototype.getMinutes;Date.prototype.getMinutes=()=>7;f.sendReminders();const at7=props.WA_MAP;Date.prototype.getMinutes=()=>10;f.sendReminders();const at10=props.WA_MAP;Date.prototype.getMinutes=gm;
console.log('auto check: minute 7',at7==='1','minute 10',at10==='1');if(at7==='1'||at10!=='1'){console.log('FAIL auto check');process.exit(1)}
delete props.WA_MAP;delete props.WA_TOKEN;
// Promo banner: PIN needed, dates respected, picture survives the split over cells, bad input refused, bookings untouched.
const bg=(p={})=>f.doGet({parameter:{a:'banner',...p}}),cg=()=>f.doGet({parameter:{a:'config'}}).banner,bp=(b,pin='1')=>post({a:'banner',pin,banner:b});
const pic='data:image/jpeg;base64,'+'+/9A'.repeat(30000),D=n=>fmt(new Date(Date.now()+n*864e5),'','yyyy-MM-dd');
const chk=(n,ok)=>{if(!ok){console.log('FAIL banner: '+n);process.exit(1)}};
chk('none yet',cg()===null&&bg().img==='');
chk('needs pin',bp({on:true,title:{ar:'x'}},'9').err==='pin'&&bg({pin:'9'}).err==='pin'&&cg()===null);
chk('empty',bp({on:true}).err==='empty');chk('script link',bp({on:true,title:{ar:'x'},link:'javascript:alert(1)'}).err==='link');
chk('dates',bp({on:true,title:{ar:'x'},from:D(2),until:D(1)}).err==='dates');
chk('bad picture',bp({on:true,img:'data:image/svg+xml;base64,AAAA',w:1,h:1}).err==='img'&&bp({on:true,img:pic.padEnd(400001,'A'),w:1,h:1}).err==='img');
const b1=bp({on:true,title:{ar:'عرض'},link:'https://bookshahan.com',img:pic,w:1200,h:500});
chk('saved and shown',b1.ok&&cg().v===b1.banner.v&&cg().w===1200&&bg().img===pic);
chk('text edit keeps picture',bp({on:true,title:{ar:'جديد'}}).banner.v===b1.banner.v&&bg().img===pic);
bp({on:true,title:{ar:'x'},from:D(1)});chk('scheduled hidden from guests',cg()===null&&bg().img===''&&bg({pin:'1'}).img===pic);
bp({on:true,title:{ar:'x'},until:D(-1)});chk('ended',cg()===null);bp({on:true,title:{ar:'x'},from:D(0),until:D(0)});chk('one day',!!cg());
bp({on:false,title:{ar:'x'}});chk('off',cg()===null);bp({on:true,title:{ar:'x'},img:''});chk('picture removed',cg().v===''&&bg().img==='');
post({a:'config',pin:'1',cfg:f.doGet({parameter:{a:'config'}}).cfg});chk('settings save keeps banner',!!cg());console.log('banner ok');
// Offers: with every booking, once per booking, never after opting out, never for old bookings, never before approval.
const ob=(b,pin='1')=>post({a:'offer',pin,banner:b}),iO=f.HEAD.indexOf('offer_sent'),iC=f.HEAD.indexOf('created'),dd=()=>f.sheet();
const bad2=(n,ok)=>{if(!ok){console.log('FAIL offer: '+n);process.exit(1)}};
let offers=[],replies=[],ups=0;env.Utilities.base64Decode=s=>s;env.Utilities.newBlob=(b,t)=>({b,t});
globalThis.UrlFetchApp.fetch=(u,o)=>{let d={messages:[{id:'x'}]};if(/\/media$/.test(u)){ups++;d={id:'media1'}}else if(/\/messages$/.test(u)){const j=JSON.parse(o.payload);if(j.type==='text')replies.push(j.to);else if(j.template.name==='shahan_offer')offers.push(j)}return{getResponseCode:()=>200,getContentText:()=>JSON.stringify(d)}};
bad2('pin',ob({on:true},'9').err==='pin'&&f.doGet({parameter:{a:'offer',pin:'9'}}).err==='pin');
bad2('needs everything',ob({on:true,title:{ar:'أ'},text:{ar:'ب'}}).err==='need');
const O1={on:true,title:{ar:'أمسية'},text:{ar:'سطر\nثاني'},img:'data:image/jpeg;base64,AAAA',w:3,h:1};bad2('saved',ob(O1).ok);
const bk=(phone,mins=5)=>{const x=post({a:'book',branch:'b1',date:day,time:'15:00',seat:'indoor',guests:1,name:'Z',phone,lang:'ar'});const n=dd().getLastRow();dd().getRange(n,iC+1).setValue(fmt(new Date(Date.now()-mins*6e4),'','yyyy-MM-dd HH:mm').slice(0,16));return{...x.booking,n}};
const mark=b=>dd().getRange(b.n,1,1,1).getDisplayValues()[0][iO];
delete props.WA_TOKEN;const y=bk('0511111111'),old=bk('0533333333',90),fresh=bk('0544444444',0);props.WA_TOKEN='t';
f.sendOffers();bad2('waits for approval',offers.length===0);props.WA_OFFER='1';f.sendOffers();
bad2('new bookings only',offers.length===1&&offers[0].to==='966511111111'&&mark(old)===''&&mark(fresh)==='');
bad2('one line values',offers[0].template.components[1].parameters[2].text==='سطر ثاني'&&offers[0].template.components[0].parameters[0].image.id==='media1');
f.sendOffers();bad2('once per booking',offers.length===1);delete props.WA_TOKEN;bk('+966 51 111 1111');props.WA_TOKEN='t';f.sendOffers();bad2('every booking',offers.length===2);
bad2('count',f.doGet({parameter:{a:'offer',pin:'1'}}).sent===2);
delete props.WA_TOKEN;const s1b=bk('0566666666');props.WA_TOKEN='t';
const say=t=>post({a:'wa_in',key:'k',body:{entry:[{changes:[{value:{metadata:{phone_number_id:'9'},messages:[{from:'966566666666',id:'q',type:'button',button:{text:t}}]}}]}]}});
say('وين الموقع إيقاف السيارات؟');bad2('normal message is not opt-out',replies.length===0);say('إيقاف العروض');f.sendOffers();bad2('opt-out',replies.length===1&&offers.length===2&&mark(s1b)==='skip');delete props.WA_TOKEN;const s2b=bk('0566666666');props.WA_TOKEN='t';f.sendOffers();bad2('stays opted out',offers.length===2&&mark(s2b)==='skip');
delete props.WA_TOKEN;const cx=bk('0577777777');post({a:'cancel',code:cx.code,token:cx.token});const g1=bk('0588888888');props.WA_TOKEN='t';f.sendOffers();
bad2('cancelled skipped, picture uploaded once',offers.length===3&&offers[2].to==='966588888888'&&ups===1);
ob({...O1,on:false,img:undefined});delete props.WA_TOKEN;bk('0599999999');props.WA_TOKEN='t';f.sendOffers();bad2('off',offers.length===3);
bad2('banner untouched',cg()!==undefined&&f.doGet({parameter:{a:'offer',pin:'1'}}).banner.title.ar==='أمسية');delete props.WA_TOKEN;delete props.WA_OFFER;console.log('offers ok');
// Hours and the 15 minute lead. A last-minute booking gets no separate reminder.
{const hm=m=>String(Math.floor(m/60)).padStart(2,'0')+':'+String(m%60).padStart(2,'0'),bad3=(n,ok)=>{if(!ok){console.log('FAIL hours: '+n);process.exit(1)}};
const at=(date,time,phone='0512121212')=>post({a:'book',branch:'b1',date,time,seat:'indoor',guests:1,name:'H',phone,lang:'ar'});
const next=w=>{for(let i=1;i<9;i++){const x=D(i);if(new Date(x+'T12:00Z').getUTCDay()===w)return x}},sun=next(0),thu=next(4);
bad3('opens at 12',at(sun,'12:00').ok&&at(sun,'11:45').err==='time');bad3('quarter hours',at(sun,'12:15').ok);
bad3('last slots',at(sun,'23:30').ok&&at(sun,'23:45').err==='time'&&at(thu,'00:00').ok&&at(thu,'00:15').err==='time');
const keepC=props.CFG,c=JSON.parse(keepC);c.branches[0].hours=c.branches[0].hours.map(()=>({open:'00:00',close:'00:00'}));props.CFG=JSON.stringify(c);
const now=(()=>{const x=fmt(new Date(),'','HH:mm').split(':');return x[0]*60+ +x[1]})(),soonest=Math.ceil((now+15)/15)*15;
if(soonest<=1380&&soonest>=30){const r1=at(D(0),hm(soonest));bad3('15 minutes ahead',r1.ok);bad3('sooner refused',at(D(0),hm(soonest-15)).err==='past');
 const n=dd().getLastRow(),iR=f.HEAD.indexOf('reminded'),iT=f.HEAD.indexOf('time');const near=Math.min(now+10,1430);dd().getRange(n,iT+1).setValue(hm(near));f.sendReminders();
 bad3('no reminder when booked late',dd().getRange(n,1,1,1).getDisplayValues()[0][iR]==='skip');
 dd().getRange(n,iR+1).setValue('');dd().getRange(n,iC+1).setValue(D(-1)+' 10:00');f.sendReminders();bad3('normal reminder',dd().getRange(n,1,1,1).getDisplayValues()[0][iR]==='yes')}else console.log('(lead time not tested at this hour)');
props.CFG=keepC;console.log('hours ok')}
// Busy switch: staff only, stops new bookings, keeps old ones, and guests can still cancel.
{const cl=(on,pin='1')=>post({a:'closed',pin,on}),shut=()=>f.doGet({parameter:{a:'config'}}).closed,bad4=(n,ok)=>{if(!ok){console.log('FAIL busy: '+n);process.exit(1)}};
const b=()=>post({a:'book',branch:'b1',date:day,time:'16:00',seat:'outdoor',guests:1,name:'B',phone:'0513131313',lang:'ar'});
const k=b();bad4('open by default',k.ok&&shut()===false);bad4('needs pin',cl(true,'9').err==='pin'&&shut()===false);
bad4('stops',cl(true).closed===true&&b().err==='closed'&&shut()===true&&f.doGet({parameter:{a:'avail',branch:'b1',date:day}}).closed===true&&f.doGet({parameter:{a:'admin',pin:'1',date:day}}).closed===true);
bad4('old booking kept',f.doGet({parameter:{a:'mine',codes:k.booking.code+':'+k.booking.token}}).items[0].status==='confirmed');bad4('can cancel',post({a:'cancel',code:k.booking.code,token:k.booking.token}).ok);
bad4('opens again',cl(false).closed===false&&b().ok);console.log('busy ok')}
// The "table ready" message must not promise a cancellation.
{let used=[];props.WA_TOKEN='t';globalThis.UrlFetchApp.fetch=(u,o)=>{used.push(JSON.parse(o.payload).template);return{getResponseCode:()=>200,getContentText:()=>JSON.stringify({messages:[{id:'z'}]})}};
f.notify({code:'S3',branch:'b1',date:day,time:'20:00',guests:2,name:'A',phone:'0500000000',lang:'ar'},'ready');delete props.WA_TOKEN;
if(used.length!==1||used[0].name!=='shahan_table_ready'||used[0].components[0].parameters.length!==2){console.log('FAIL ready message',JSON.stringify(used));process.exit(1)}console.log('ready message ok')}
// Change marker: moves on every change the list shows, stays put otherwise, and costs no property reads.
{const v=()=>f.doGet({parameter:{a:'rev'}}).rev,bad5=(n,ok)=>{if(!ok){console.log('FAIL rev: '+n);process.exit(1)}};let v0=v();
const moved=()=>{const n=v(),m=n!==v0;v0=n;return m};const n0=propReads;bad5('stays',!!v0&&!moved()&&!moved());bad5('no property reads',propReads===n0);
const k=post({a:'book',branch:'b1',date:day,time:'17:00',seat:'outdoor',guests:1,name:'R',phone:'0514141414',lang:'ar'});bad5('book',k.ok&&moved());
post({a:'status',pin:'1',code:k.booking.code,status:'seated'});bad5('status',moved());post({a:'closed',pin:'1',on:true});bad5('closed',moved());post({a:'closed',pin:'1',on:false});moved();
f.doGet({parameter:{a:'admin',pin:'1',date:day}});bad5('reading does not move it',!moved());
props.WH_KEY='k';props.WA_PHONE_ID='9';const dl=id=>post({a:'wa_in',key:'k',body:{entry:[{changes:[{value:{metadata:{phone_number_id:'9'},statuses:[{id,status:'delivered'}]}}]}]}});
f.logMsg({code:k.booking.code,phone:'966514141414',dir:'out',kind:'shahan_table_ready',status:'sent',text:'x',wamid:'rd1'});f.logMsg({code:k.booking.code,phone:'966514141414',dir:'out',kind:'shahan_ticket_map',status:'sent',text:'x',wamid:'tk1'});moved();
bad5('ticket delivery ignored',dl('tk1').ok&&!moved());bad5('ready delivery',dl('rd1').ok&&moved());
cache.DOWN=1;bad5('cache trouble never blocks a change',post({a:'cancel',code:k.booking.code,token:k.booking.token}).ok);delete cache.DOWN;console.log('rev ok')}
console.log('cancel',post({a:'cancel',code:r.booking.code,token:r.booking.token}));
