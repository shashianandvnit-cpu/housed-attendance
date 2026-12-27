const vm=require('vm'),fs=require('fs'),crypto=require('crypto'),assert=require('assert');
let NOW=new Date('2026-12-28T04:00:00Z'), locked=false, readsUnlocked=0, files=[];
function sheet(rows){return {rows,
 getDataRange(){return{getValues:()=>{if(rows.name==='Attendance'&&!locked)readsUnlocked++;return rows.map(r=>r.slice())}}},
 appendRow(r){rows.push(r.slice())},getLastRow:()=>rows.length,
 getRange(a,b,c,d){return{setNumberFormat(){},setValue(v){rows[a-1][b-1]=v},setValues(v){v[0].forEach((x,i)=>rows[a-1][b-1+i]=x)}}}}}
let tabs;
function reset(){const t=(n,...r)=>{r.name=n;return sheet(r)};files=[];readsUnlocked=0;
 tabs={Roster:t('Roster',['Code','Name','Device','Active'],['ABCD2345','Test One','','Yes'],['WXYZ6789','Test Two','','Yes']),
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
 'in then out, server time, no flags':()=>{let r=punch();assert.equal(r.ok,true,r.err);assert.equal(r.type,'In');assert.equal(att()[0][5],'09:30');assert.equal(att()[0][10],'');NOW=new Date('2026-12-28T13:00:00Z');assert.equal(punch().type,'Out');assert.ok(punch().err);assert.equal(att().length,2)},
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
tests['retry within 10 minutes of In is not an Out']=()=>{punch();NOW=new Date('2026-12-28T04:09:00Z');const r=punch();assert.equal(r.type,'In');assert.equal(r.time,'09:30');assert.equal(att().length,1)};
tests['unreadable site coordinates are flagged NO_SITE']=()=>{tabs.Sites.rows[1][1]='18.55, 73.95';punch();assert.match(att()[0][10],/NO_SITE/)};
tests['code column is made text']=()=>{const f=[];tabs={};ctx.SpreadsheetApp.getActive=(g=>()=>Object.assign(g(),{insertSheet:n=>{const r=[];r.name=n;const sh=sheet(r);sh.getRange=a=>({setNumberFormat:()=>f.push(n+'!'+a)});return tabs[n]=sh}}))(ctx.SpreadsheetApp.getActive);ctx.setup();assert.ok(f.includes('Attendance!B:B'),f.join());assert.ok(f.includes('Roster!A:A'))};
let bad=0;for(const[n,f]of Object.entries(tests)){NOW=new Date('2026-12-28T04:00:00Z');reset();try{f();console.log('ok  ',n)}catch(e){bad++;console.log('FAIL',n,'-',String(e.message).split('\n')[0].slice(0,100))}}
console.log(bad+' failed of '+Object.keys(tests).length);process.exit(bad?1:0);
