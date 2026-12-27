const vm=require('vm'),fs=require('fs'),crypto=require('crypto'),assert=require('assert');
let NOW=new Date('2026-12-28T04:00:00Z'), locked=false, readsUnlocked=0, files=[];
function sheet(rows){return {rows,
 getDataRange(){return{getValues:()=>{if(rows.name==='Attendance'&&!locked)readsUnlocked++;return rows.map(r=>r.slice())}}},
 appendRow(r){rows.push(r.slice())},getLastRow:()=>rows.length,
 getRange(a,b,c,d){return{setNumberFormat(){},setValue(v){rows[a-1][b-1]=v},setValues(v){v[0].forEach((x,i)=>rows[a-1][b-1+i]=x)}}}}}
let tabs;
function reset(){const t=(n,...r)=>{r.name=n;return sheet(r)};files=[];readsUnlocked=0;
 tabs={Roster:t('Roster',['Code','Name','Device','Active','Times','Weekend'],['ABCD2345','Test One','','Yes','09:30,12:00,15:00,18:30',''],['WXYZ6789','Test Two','','Yes','','']),
 Sites:t('Sites',['Site','Lat','Lng','Metres'],['Kharadi',18.55,73.95,150]),
 Codes:t('Codes',['Date','Site','DayCode'],['2026-12-28','Kharadi','4321']),
 Attendance:t('Attendance',['Date','Code','Name','Site','Kind','Time','Lat','Lng','Accuracy','Metres','Flags','Selfie'])}}
const ctx={console,JSON,Math,Date:class extends Date{constructor(...a){a.length?super(...a):super(NOW.getTime())}},
 SpreadsheetApp:{getActive:()=>({getSheetByName:n=>tabs[n]||null,insertSheet:n=>{const r=[];r.name=n;return tabs[n]=sheet(r)}}),flush(){}},
 ContentService:{MimeType:{JSON:1},createTextOutput:s=>({setMimeType:()=>JSON.parse(s)})},
 Utilities:{formatDate:(d,tz,f)=>{const s=new Date(d.getTime()+19800000).toISOString();return f==='yyyy-MM-dd'?s.slice(0,10):s.slice(11,19).slice(0,f.length)},
  base64Decode:s=>[...Buffer.from(s,'base64')],newBlob:(b,t,n)=>({b,getName:()=>n}),DigestAlgorithm:{SHA_256:1},computeDigest:(a,s)=>[...crypto.createHash('sha256').update(s).digest()]},
 LockService:{getScriptLock:()=>({waitLock(){locked=true},releaseLock(){locked=false}})},
 PropertiesService:{getScriptProperties:()=>({getProperty:()=>'FOLDER',setProperty(){}})},
 Drive:{Files:{create:(m,b)=>{files.push(m.name);return{id:'f'+files.length}}}},
 DriveApp:{getFolderById:()=>({createFile:()=>({getUrl:()=>'u'})})}};
vm.createContext(ctx);vm.runInContext(fs.readFileSync('Code.gs','utf8'),ctx);
const jpg=Buffer.from([0xff,0xd8,0xff,0xe0,1,2,3]).toString('base64');
const T='t'.repeat(32);
const punch=o=>ctx.doPost({postData:{contents:JSON.stringify(Object.assign({code:'ABCD2345',device:T,day:'4321',lat:18.55,lng:73.95,acc:10,selfie:jpg},o))}});
const att=()=>tabs.Attendance.rows.slice(1);
const tests={
 'a punch near a time takes that slot':()=>{const r=punch();assert.equal(r.ok,true,r.err);assert.equal(r.type,'09:30 slot');assert.equal(att()[0][4],'09:30 slot');assert.equal(att()[0][5],'09:30');assert.equal(att()[0][10],'')},
 'same slot twice writes one row':()=>{punch();NOW=new Date('2026-12-28T04:20:00Z');const r=punch();assert.equal(r.time,'09:30');assert.equal(att().length,1)},
 'four slots, four rows':()=>{for(const h of ['04:00','06:30','09:30','13:00']){NOW=new Date('2026-12-28T'+h+':00Z');assert.equal(punch().ok,true)}assert.deepEqual(att().map(r=>r[4]),['09:30 slot','12:00 slot','15:00 slot','18:30 slot'])},
 'outside every window is Extra and OFFTIME':()=>{NOW=new Date('2026-12-28T05:15:00Z');assert.equal(punch().type,'Extra');assert.match(att()[0][10],/OFFTIME/)},
 'no times set: Extra, not OFFTIME':()=>{punch({code:'WXYZ6789'});assert.equal(att()[0][4],'Extra');assert.equal(att()[0][10],'')},
 'weekend times are used on Saturday':()=>{tabs.Roster.rows[1][5]='14:00';NOW=new Date('2027-01-02T08:30:00Z');assert.equal(punch().type,'14:00 slot')},
 'extras are capped per day':()=>{for(let i=0;i<14;i++){NOW=new Date(Date.parse('2026-12-28T00:00:00Z')+i*11*60000);punch({code:'WXYZ6789'})}assert.ok(att().length<=8,att().length)},
 'unknown code refused':()=>{assert.ok(punch({code:'NOPE0000'}).err);assert.equal(att().length,0);assert.equal(files.length,0)},
 'inactive refused':()=>{tabs.Roster.rows[1][3]='No';assert.ok(punch().err)},
 'first phone is bound, another phone refused':()=>{punch();assert.ok(tabs.Roster.rows[1][2]);assert.notEqual(tabs.Roster.rows[1][2],T);assert.ok(punch({device:'z'.repeat(32)}).err);assert.equal(att().length,1)},
 'one phone cannot serve two people':()=>{punch();assert.ok(punch({code:'WXYZ6789'}).err)},
 'far from every site is recorded and flagged':()=>{assert.equal(punch({lat:18.60}).ok,true);assert.match(att()[0][10],/FAR/);assert.ok(att()[0][9]>5000)},
 'wrong day code is recorded and flagged':()=>{assert.equal(punch({day:'0000'}).ok,true);assert.match(att()[0][10],/DAYCODE/)},
 'no site coordinates is flagged, not guessed':()=>{tabs.Sites.rows[1][1]='';punch();assert.match(att()[0][10],/NO_SITE/);assert.equal(att()[0][9],'')},
 'bad input refused':()=>{for(const o of [{lat:'=1+1'},{lat:null},{lng:999},{selfie:''},{selfie:Buffer.from('hello').toString('base64')},{selfie:'A'.repeat(3e6)},{device:'short'}]){assert.ok(punch(o).err,JSON.stringify(o).slice(0,40))}assert.equal(att().length,0)},
 'attendance is read only inside the lock':()=>{punch();assert.equal(readsUnlocked,0)},
 'no public roster':()=>{const r=ctx.doGet();assert.ok(!JSON.stringify(r).includes('Test One'))},
};
tests['a second Extra within 10 minutes writes one row']=()=>{punch({code:'WXYZ6789'});NOW=new Date('2026-12-28T04:09:00Z');punch({code:'WXYZ6789'});assert.equal(att().length,1)};
tests['unreadable site coordinates are flagged NO_SITE']=()=>{tabs.Sites.rows[1][1]='18.55, 73.95';punch();assert.match(att()[0][10],/NO_SITE/)};
tests['code column is made text']=()=>{const f=[];tabs={};ctx.SpreadsheetApp.getActive=(g=>()=>Object.assign(g(),{insertSheet:n=>{const r=[];r.name=n;const sh=sheet(r);sh.getRange=a=>({setNumberFormat:()=>f.push(n+'!'+a)});return tabs[n]=sh}}))(ctx.SpreadsheetApp.getActive);ctx.setup();assert.ok(f.includes('Attendance!B:B'),f.join());assert.ok(f.includes('Roster!A:A'))};
tests['a Date value in a times cell still works']=()=>{tabs.Roster.rows[1][4]=new ctx.Date('2026-12-28T04:00:00Z');assert.equal(punch().type,'09:30 slot')};
tests['semicolons split, rubbish is ignored']=()=>{tabs.Roster.rows[1][4]='9.45; 09:30 ;x';assert.equal(punch().type,'09:30 slot')};
tests['a FAR punch can be redone in the same slot']=()=>{punch({lat:18.6});NOW=new Date('2026-12-28T04:05:00Z');const r=punch();assert.equal(att().length,2);assert.equal(r.flags.length,0)};
tests['rows per person per day are capped']=()=>{for(let i=0;i<20;i++){NOW=new Date(Date.parse('2026-12-28T03:45:00Z')+i*3*60000);punch({lat:18.6})}assert.ok(att().length<=12,att().length)};
tests['setup adds missing columns and makes times text']=()=>{const f=[];tabs.Roster.rows[0].length=4;tabs.Roster.getRange=(a,b)=>({setNumberFormat:()=>f.push(a),setValue:v=>{tabs.Roster.rows[a-1][b-1]=v}});ctx.setup();assert.deepEqual(tabs.Roster.rows[0].slice(4),['Times','Weekend']);assert.ok(f.includes('E:F'),f.join())};
let bad=0;for(const[n,f]of Object.entries(tests)){NOW=new Date('2026-12-28T04:00:00Z');reset();try{f();console.log('ok  ',n)}catch(e){bad++;console.log('FAIL',n,'-',String(e.message).split('\n')[0].slice(0,100))}}
console.log(bad+' failed of '+Object.keys(tests).length);process.exit(bad?1:0);
