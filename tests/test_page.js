// Clicks through the page in jsdom (npm i jsdom), then hands the entries to the Python merge.
// usage: node tests/test_page.js   (set JSDOM to the folder that holds node_modules if it is elsewhere)
const path=require('path'),fs=require('fs'),os=require('os'),{execFileSync}=require('child_process'),assert=require('assert');
const {JSDOM,VirtualConsole}=require(require.resolve('jsdom',{paths:[process.env.JSDOM||__dirname]}));
const root=path.join(__dirname,'..'),tmp=fs.mkdtempSync(path.join(os.tmpdir(),'tt-')),py=(...a)=>execFileSync('python3',[path.join(root,'scripts/tag_trail.py'),...a],{encoding:'utf8'});
const board=path.join(root,'examples/sample_board.xlsx'),page=path.join(tmp,'p.html');py('build',board,'-o',page);
const html=fs.readFileSync(page,'utf8'),wait=ms=>new Promise(r=>setTimeout(r,ms));
const errors=[];
function makeDb(){ // the documented behaviour of the claude.ai page database, kept small
  const docs=new Map(),subs=new Set();const o={fail:null,writes:0};
  const snap=()=>({docs:[...docs].map(([id,d])=>({id,exists:true,data:()=>d})),metadata:{fromCache:false,hasPendingWrites:false}});
  o.db={collection:()=>({onSnapshot(f){subs.add(f);setTimeout(()=>f(snap()),5);return()=>subs.delete(f)}}),
    doc:p=>({async set(d){if(o.fail)throw{code:o.fail,message:'x'};assert(p.split('/').length===2);const s=JSON.stringify(d);assert(s.length<256*1024,'document too large');o.writes++;docs.set(p.split('/')[1],JSON.parse(s));for(const f of subs)setTimeout(()=>f(snap()),2)}})};
  o.docs=docs;return o;
}
async function open(hash,opt={}){
  const vc=new VirtualConsole();vc.on('jsdomError',e=>errors.push(e.message+(e.detail?.stack||'')));
  const d=new JSDOM(html,{runScripts:'dangerously',url:'https://example.test/board'+hash,virtualConsole:vc,pretendToBeVisual:true,beforeParse(w){
    w.scrollTo=()=>{};w.HTMLDialogElement.prototype.showModal=function(){this.open=true};w.HTMLDialogElement.prototype.close=function(){this.open=false};
    w.URL.createObjectURL=b=>{w.saved=b;return'blob:x'};w.URL.revokeObjectURL=()=>{};w.HTMLAnchorElement.prototype.click=function(){w.savedName=this.download};
    for(const k in opt.ls||{})w.localStorage.setItem(k,opt.ls[k]);
    if(opt.db!==undefined)w.claude={use:async n=>n==='db'?opt.db:n==='user'?{can:async()=>opt.can??true}:n==='downloads'?opt.dl||null:null};
  }});
  await wait(40);const w=d.window,q=s=>w.document.querySelector(s);
  const app=()=>q('#app').textContent;
  return{w,q,app,ls:()=>Object.fromEntries(Object.entries(w.localStorage)),
    click(s){const e=typeof s==='string'?q(s):s;assert(e,'no element '+s);assert(!e.disabled,'disabled '+s);e.dispatchEvent(new w.MouseEvent('click',{bubbles:true}))},
    type(s,v){const e=q(s);assert(e,'no field '+s);e.value=v;e.dispatchEvent(new w.Event('input',{bubbles:true}))},
    pick(s,v){const e=q(s);e.value=v;e.dispatchEvent(new w.Event('change',{bubbles:true}))},
    submit(s){q(s).dispatchEvent(new w.Event('submit',{bubbles:true,cancelable:true}))},
    async go(h){w.location.hash=h;await wait(20)},
    async name(n){assert(q('#ask').open,'name not asked');q('#askName').value=n;q('#askForm').onsubmit({preventDefault(){}});await wait(10)}};
}
const blob=b=>new Promise(r=>{const f=new (require(require.resolve('jsdom',{paths:[process.env.JSDOM||__dirname]})).JSDOM)('').window.FileReader;b.arrayBuffer?b.arrayBuffer().then(x=>r(Buffer.from(x).toString())):r('')});
const T=[];const test=(n,f)=>T.push([n,f]);

test('board shows progress and what needs attention',async()=>{const p=await open('');assert.match(p.app(),/Day 8 of 17/);assert.match(p.app(),/points behind plan/);assert.match(p.app(),/Needs attention/);assert.match(p.app(),/Invented plant/)});
test('a scanned address opens that tag',async()=>{const p=await open('#t-h-7201');assert.equal(p.q('.plate h1').textContent,'H-7201');assert.match(p.app(),/Wall thickness/);assert(p.q('.spark svg polyline'))});
test('an unknown address falls back to the board',async()=>{const p=await open('#t-nope');assert.match(p.app(),/Needs attention/)});
test('every view works in every language',async()=>{for(const l of['en','az','tr','ru'])for(const h of['','#list','#issues','#handover','#t-e-7212']){const p=await open(h,{ls:{'tagtrail-saltmarsh-en-lang':JSON.stringify(l)}});assert(p.app().length>200);assert(!/undefined|NaN|\{[ab]\}|Invalid/.test(p.app()),l+h+' '+(p.app().match(/.{20}(undefined|NaN|\{[ab]\}).{20}/)||''))}});
let mine;
test('name is asked once, progress saved, undo works',async()=>{
  const p=await open('#t-h-7201');p.click('[data-a=pct][data-s="H-7201-50"][data-v="25"]');await p.name('Ada <b>Test</b>');
  assert.equal(p.q('[data-s="H-7201-50"][aria-pressed=true]').dataset.v,'25');
  p.click('[data-a=pct][data-s="H-7201-50"][data-v="50"]');await wait(10);assert(!p.q('#ask').open);
  p.click('#sayUndo');await wait(10);assert.equal(p.q('[data-s="H-7201-50"][aria-pressed=true]').dataset.v,'25');
  assert(!p.q('.hist b b'),'a typed name became markup');mine=p.ls();
  const again=await open('#t-h-7201',{ls:mine});assert.equal(again.q('[data-s="H-7201-50"][aria-pressed=true]').dataset.v,'25','lost after reload')});
test('a hold point locks the steps after it until released',async()=>{
  const p=await open('#t-e-7212',{ls:mine});assert(!p.q('[data-a=release]'));assert(p.q('[data-s="E-7212-60"]').disabled);
  p.click('[data-s="E-7212-40"][data-v="100"]');await wait(10);
  p.click('[data-a=reject]');p.click('[data-a=reject]');assert.match(p.q('#sayText').textContent,/Fill in/);
  p.type('#why','Tube 14 leaks');p.click('[data-a=reject]');await wait(10);assert.equal(p.q('[data-s="E-7212-40"][aria-pressed=true]').dataset.v,'75');
  p.click('[data-s="E-7212-40"][data-v="100"]');await wait(10);p.click('[data-a=release]');await wait(10);
  assert(!p.q('[data-s="E-7212-50"]').disabled);p.click('[data-a=arrived]');await wait(10);assert(!p.q('[data-a=arrived]'));mine=p.ls()});
test('note, reading, defect and extra work',async()=>{
  const p=await open('#t-p-7102b',{ls:mine});p.submit('#addForm');assert.match(p.q('#sayText').textContent,/Fill in/);
  p.type('#aText','=HYPERLINK("http://x","y")');p.submit('#addForm');await wait(10);
  p.click('[data-a=seg][data-v=e_reading]');p.type('#aM','Vibration');p.type('#aV','7,4');p.type('#aU','mm/s');p.submit('#addForm');await wait(10);assert.match(p.app(),/7,4 mm\/s/);
  p.click('[data-a=seg][data-v=e_defect]');p.type('#aText','Oil leak at bearing <img src=x onerror=1>');p.submit('#addForm');await wait(10);assert(!p.q('#app img'));
  p.click('[data-a=seg][data-v=e_extra]');p.type('#aText','Replace coupling');p.submit('#addForm');assert.match(p.q('#sayText').textContent,/Man-hours/);p.type('#aH','1 200,5');p.submit('#addForm');await wait(10);
  await p.go('#issues');assert.match(p.app(),/Oil leak/);const b=[...p.w.document.querySelectorAll('li')].find(x=>/Replace coupling/.test(x.textContent)).querySelector('[data-v=approved]');p.click(b);await wait(10);mine=p.ls()});
test('typing is not lost when the view is drawn again',async()=>{const p=await open('#t-p-7102b',{ls:mine});p.type('#aText','half a sentence');p.click('[data-a=histAll]');assert.equal(p.q('#aText').value,'half a sentence')});
test('handover: drafted, signed, and not accepted by the same person',async()=>{
  const p=await open('#handover',{ls:mine});p.click('[data-n=hoShift][data-v="0"]');assert.match(p.q('.panel:last-of-type')?p.app():'',/Oil leak at bearing/);
  p.submit('#hoForm');assert.match(p.q('#sayText').textContent,/Fill in/);p.type('#hNext','Check P-7102B');p.type('#hSafe','No open permits');p.type('#hPeople','55');p.submit('#hoForm');await wait(10);
  const b=[...p.w.document.querySelectorAll('[data-a=accept]')].find(x=>!x.dataset.i.startsWith('sample'));p.click(b);assert.match(p.q('#sayText').textContent,/can't accept/);
  const ls=p.ls();ls['tagtrail-saltmarsh-en-me']='"Boris"';const r=await open('#handover',{ls});const c=[...r.w.document.querySelectorAll('[data-a=accept]')].find(x=>!x.dataset.i.startsWith('sample'));r.type('#rm-'+c.dataset.i,'ok, seen');r.click(c);await wait(10);assert.match(r.app(),/Accepted by Boris/);mine=r.ls()});
test('search ignores dashes and finds contractors',async()=>{const p=await open('#list');p.type('#q','e7104');assert.match(p.q('#rows').textContent,/2 of 20/);p.type('#q','orbis');assert.match(p.q('#rows').textContent,/E-7|P-7/);p.type('#q','zzz');assert.match(p.q('#rows').textContent,/No equipment/)});
test('a recorded check moves the next due date',async()=>{const p=await open('#t-v-7304',{ls:mine});assert.match(p.app(),/Overdue/);p.click('[data-a=seg][data-v=e_check]');p.type('#aText','Clean, no corrosion');p.submit('#addForm');await wait(10);assert(!/Overdue/.test(p.app()));assert.match(p.app(),/Next check due11 May 2030/);mine=p.ls()});
test('the board says who holds the shift',async()=>{const p=await open('',{ls:mine});assert.match(p.app(),/Boris has held the shift since 11 May/)});
let entries=path.join(tmp,'entries.json');
test('entries leave the page and come back into Excel, once',async()=>{
  const p=await open('',{ls:mine});p.click('[data-a=export]');await wait(30);const fr=new p.w.FileReader();const text=await new Promise(r=>{fr.onload=()=>r(fr.result);fr.readAsText(p.w.saved)});
  fs.writeFileSync(entries,text);const n=JSON.parse(text).events.length;assert(n>=13);
  const out=path.join(tmp,'m.xlsx'),log=py('merge',board,entries,'-o',out);assert(!/CHECK/.test(log),log);assert.match(log,new RegExp(n+' new'));
  assert.match(py('merge',out,entries,'-o',path.join(tmp,'m2.xlsx')),/ 0 new/);
  const v=JSON.parse(execFileSync('python3',['-c',`
import sys,json;sys.path.insert(0,${JSON.stringify(path.join(root,'scripts'))});import tag_trail as t
from openpyxl import load_workbook
m=t.model(*t.read_board(${JSON.stringify(out)}));s={x['id']:x for x in m['steps']}
wb=load_workbook(${JSON.stringify(out)});f=[c.data_type for r in wb['History'].iter_rows() for c in r if str(c.value).startswith('=HYP')]
print(json.dumps({'p':s['H-7201-50']['p'],'i':s['E-7212-40'],'mat':s['E-7212-50']['mat'],'x':[i for i in m['issues'] if 'coupling' in i['title']],'h':m['handovers'][-1],'due':[e['due'] for e in m['equipment'] if e['tag']=='V-7304'][0],'f':f,'n':len(m['equipment'])}))`],{encoding:'utf8'}));
  assert.equal(v.p,25);assert.equal(v.i.p,100);assert.equal(v.i.hold,'ok');assert.equal(v.mat,'ready');assert.equal(v.x[0].h,1200.5);assert.equal(v.x[0].state,'approved');assert.equal(v.h.to,'Boris');assert.equal(v.h.remark,'ok, seen');assert.deepEqual(v.f,['s']);assert.equal(v.n,20);assert.equal(v.due,'2030-05-11');
  // the rebuilt page shows the same state and does not count merged entries twice
  const p2=path.join(tmp,'p2.html');py('build',out,'-o',p2);assert(fs.readFileSync(p2,'utf8').includes('Boris'))});
test('shared mode: two phones see each other and nothing is overwritten',async()=>{
  const s=makeDb(),a=await open('#t-h-7201',{db:s.db,ls:{'tagtrail-saltmarsh-en-me':'"A"'}}),b=await open('#t-h-7201',{db:s.db,ls:{'tagtrail-saltmarsh-en-me':'"B"'}});
  a.click('[data-s="H-7201-50"][data-v="25"]');b.click('[data-s="H-7201-60"][data-v="25"]');await wait(80);
  for(const x of[a,b]){assert.equal(x.q('[data-s="H-7201-50"][aria-pressed=true]').dataset.v,'25');assert.equal(x.q('[data-s="H-7201-60"][aria-pressed=true]').dataset.v,'25')}
  assert.equal(s.docs.size,2);assert.equal(JSON.parse(a.ls()['tagtrail-saltmarsh-en-box']).length,0,'sent entries stay queued')});
test('shared mode: offline entries wait on the phone, then go out',async()=>{
  const s=makeDb();s.fail='unavailable';const a=await open('#t-h-7201',{db:s.db,ls:{'tagtrail-saltmarsh-en-me':'"A"'}});a.click('[data-s="H-7201-50"][data-v="25"]');await wait(40);assert.match(a.app(),/Not sent yet: 1/);
  const later=await open('#t-h-7201',{db:(s.fail=null,s.db),ls:a.ls()});await wait(60);assert.equal(s.docs.size,1);assert(!/Not sent/.test(later.app()))});
test('shared mode: a reader is told that entries are not shared',async()=>{
  const s=makeDb();const a=await open('#t-h-7201',{db:s.db,can:false,ls:{'tagtrail-saltmarsh-en-me':'"A"'}});await wait(20);assert.match(a.app(),/not write in it/);
  s.fail='invalid_argument';const b=await open('#t-h-7201',{db:s.db,ls:{'tagtrail-saltmarsh-en-me':'"A"'}});b.click('[data-s="H-7201-50"][data-v="25"]');await wait(40);assert.match(b.app(),/not write in it/);assert.equal(JSON.parse(b.ls()['tagtrail-saltmarsh-en-box']).length,1)});
test('300 entries in one visit are split over documents',async()=>{
  const s=makeDb(),a=await open('#t-h-7201',{db:s.db,ls:{'tagtrail-saltmarsh-en-me':'"A"'}});for(let i=0;i<300;i++)a.click(`[data-s="H-7201-50"][data-v="${i%2?25:50}"]`);await wait(400);
  let n=0;for(const d of s.docs.values()){n+=d.events.length;assert(d.events.length<=200)}assert.equal(n,300);assert(s.docs.size>=2)});
test('damaged shared rows do not break the page',async()=>{const s=makeDb();s.docs.set('x',{board:'saltmarsh-en',events:[null,{k:'progress'},{id:'1',t:'2026-05-11T15:00',k:'progress',step:'nope',pct:1},{id:'2',t:'2026-05-11T15:00',k:'issue',tag:'nope',title:'x'},{id:'3',t:'2026-05-11T15:00',k:'note',tag:'nope',text:'x'},{id:'4',t:'2026-05-11T15:00',k:'progress',step:'H-7201-50',pct:'abc'}]});s.docs.set('y',{board:'other',events:[{id:'9',t:'2026-05-11T15:00',k:'progress',step:'H-7201-50',pct:75}]});const a=await open('#t-h-7201',{db:s.db});await wait(30);assert.equal(a.q('[data-s="H-7201-50"][aria-pressed=true]').dataset.v,'0')});
test('daily report text',async()=>{const p=await open('',{ls:mine});let t='';Object.defineProperty(p.w.navigator,'clipboard',{value:{writeText:async x=>{t=x}}});p.click('[data-a=copyDay]');await wait(10);assert.match(t,/Daily report/);assert.match(t,/U-72: \d+% \(Planned/);assert.match(t,/Blocked or late/);fs.writeFileSync(path.join(tmp,'report.txt'),t)});
(async()=>{let bad=0;for(const[n,f]of T){try{await f();if(errors.length)throw new Error('page error: '+errors.splice(0).join('\n'));console.log('ok   '+n)}catch(e){bad++;console.log('FAIL '+n+'\n     '+(e.stack||JSON.stringify(e)))}}console.log(bad?bad+' failed':'all '+T.length+' passed',tmp);process.exit(bad?1:0)})();
