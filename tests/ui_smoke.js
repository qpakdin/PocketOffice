// Renders every tab of web/index.html against the REAL server with a stub DOM; fails on any exception.
const fs=require('fs'),vm=require('vm');
const [,, port, token, root]=process.argv;
const html=fs.readFileSync(__dirname+'/../web/index.html','utf8').replace('__TOKEN__',token);
const js=html.match(/<script>([\s\S]*)<\/script>/)[1];
const els={};const mk=id=>els[id]||(els[id]=new Proxy({id,innerHTML:'',value:'',style:{},children:[],dataset:{},classList:{toggle(){},add(){},remove(){}},querySelector(){return mk('q'+Math.random())},querySelectorAll(){return[]},addEventListener(){},checked:false,
 showModal(){},close(){},appendChild(){},focus(){},closest(){return null}},{get:(t,k)=>k in t?t[k]:(()=>{}),set:(t,k,v)=>(t[k]=v,true)}));
const store={};const ctx={window:{},localStorage:{getItem:k=>store[k]||null,setItem:(k,v)=>store[k]=v},document:{getElementById:mk,addEventListener(){},querySelectorAll(){return[]},querySelector(){return null},createElement(){return mk('ce'+Math.random())},body:mk('body')},console,alert:m=>{console.log('ALERT',m)},confirm:()=>true,prompt:()=>'',setTimeout,Date,JSON,Promise,Set,Math,setTimeout:()=>1,clearTimeout:()=>{},
 fetch:async(url,o)=>{const r=await fetch2(url,o);return r}};
const http=require('http');
function fetch2(url,o){return new Promise((res,rej)=>{const r=http.request({host:'127.0.0.1',port:+port,path:url,method:o.method||'GET',headers:{...(o.headers||{}),Host:'127.0.0.1:'+port}},x=>{let b='';x.on('data',d=>b+=d);x.on('end',()=>res({json:async()=>JSON.parse(b)}))});r.on('error',rej);r.end(o.body)})}
vm.createContext(ctx);
(async()=>{
  vm.runInContext(js,ctx);
  await new Promise(r=>setTimeout(r,300));
  const call=(code)=>vm.runInContext(code,ctx);
  await call(`api('open',{root:${JSON.stringify(root)}})`); await call('refresh()');
  await call('replaceDlg()'); await new Promise(r=>setTimeout(r,80)); if(!String(els.dlg.innerHTML).includes('جایگزینی گروهی')||!String(els.dlg.innerHTML).includes('rf')){console.log('FAIL bulk replace dialog');process.exitCode=1}else console.log('ok   bulk replace dialog'); await call(`$('dlg').close()`); await call(`api('adopt_all')`); await call('refresh()');
  const must=(id,txt,label)=>{if(!String(els[id].innerHTML).includes(txt)){console.log('FAIL',label,'missing',txt,String(els[id].innerHTML).slice(0,200));process.exitCode=1}else console.log('ok  ',label)};
  must('view','<table','grid'); if(!String(els.tabs.innerHTML).includes('جدول')){console.log('FAIL vertical navigation');process.exitCode=1}else console.log('ok   vertical navigation'); if(!String(els.st.innerHTML).includes('پروژه')){console.log('FAIL bottom status');process.exitCode=1}else console.log('ok   bottom status');
  await call(`SEL=R.find(r=>r.kind=='file').id`); await call('side()');
  // --- explorer-style grid
  await call(`go('grid')`); await new Promise(r=>setTimeout(r,200));
  const gh=String(els.view.innerHTML); await call(`SELS=new Set([R.find(r=>r.kind=='file').id]);ctx({clientX:5,clientY:5,preventDefault(){}},'row')`); if(!String(els.cm.innerHTML).includes('کپی مسیر کامل')){console.log('FAIL right-click path action');process.exitCode=1}else console.log('ok   right-click path action');
  for(const [t,l] of [['├─','tree connector'],['└─','last-child connector'],['<svg class="ic"','icons'],['data-tg=','collapse toggle'],['#F6C343','yellow folder icon']]) {if(!gh.includes(t)){console.log('FAIL missing',l);process.exitCode=1}else console.log('ok  ',l)}
  if(gh.includes('class="nm" dir="auto">x.pdf<')){console.log('FAIL title still shows extension');process.exitCode=1}else console.log('ok   title without extension');
  if(!/<td[^>]*>pdf<\/td>/.test(gh)){console.log('FAIL type column not showing format');process.exitCode=1}else console.log('ok   type column = format');
  if(!(gh.indexOf('data-f="title"')<gh.indexOf('>pdf</td>')&&gh.indexOf('data-f="code"')>gh.indexOf('data-f="title"'))){console.log('FAIL disk fields must precede DB fields');process.exitCode=1}else console.log('ok   disk fields then DB fields');
  if(gh.includes('مسیر روی هارد')||gh.includes('class="lp"')){console.log('FAIL redundant path/left tree panel still present');process.exitCode=1}else console.log('ok   no duplicate path column or side tree');
  await call(`setSort('title')`); must('view','▲','sort header');
  await call(`COLL=new Set(R.filter(r=>r.kind=='dir').map(r=>r.id));vGrid()`); const gc=String(els.view.innerHTML); if(gc.includes('x.pdf')){console.log('FAIL collapse did not hide children');process.exitCode=1}else console.log('ok   collapse hides children');
  await call(`COLL=new Set();setVM('folder');navTo(R.find(r=>r.title=='drawer').id)`); const gf=String(els.view.innerHTML); if(!(gf.includes('>x<')&&gf.includes('>pdf</td>')&&!gf.includes('├─'))){console.log('FAIL folder mode');process.exitCode=1}else console.log('ok   folder (Explorer) mode');
  await call(`SELS=new Set([R.find(r=>r.title=='x').id]);ctx({clientX:5,clientY:5,preventDefault(){}},'row')`); must('cm','تغییر نام','context menu');
  await call(`setVM('tree')`);
  console.log('jalali ->',await call(`jIso('۱۴۰۵/۰۹/۱۶ 08:30')`));
  for(const [t,txt] of [['dos','پرونده'],['rem','سررسید'],['chg','Scan'],['board','card'],['rep','گزارش'],['mac','ماکروها'],['set','پشتیبان']]){
    await call(`go('${t}')`); await new Promise(r=>setTimeout(r,200)); must('view',txt,t); if(t==='chg'){must('view','ثبت همه (کد از نام فایل خوانده شود)','bulk register button');must('view','عملیات اخیر — ۱۲ رویداد آخر','vertical recent operations dock');if(String(els.view.innerHTML).includes('operation-log.jsonl')){console.log('FAIL operation log panel still embedded in changes tab');process.exitCode=1}else console.log('ok   recent log detached from changes tab')} if(t==='set')must('view','جایگزینی دفتر با این نسخه','backup restore UI')} 
  await call(`api('dossier_add',{title:'جلسه آزمون'})`);
  await call(`go('grid')`);await new Promise(r=>setTimeout(r,150));const grid2=String(els.view.innerHTML);if(!grid2.includes('data-f="registered"')||!grid2.includes('data-f="document_n"')){console.log('FAIL registration/attachment columns');process.exitCode=1}else console.log('ok   registration and dossier columns');
  if(!String(els.opRecent.innerHTML).length){console.log('FAIL recent operations dock');process.exitCode=1}else console.log('ok   fixed recent operations dock');
  await call(`searchHelp()`);await new Promise(r=>setTimeout(r,100));must('dlg','ثبت','search field help');
  await call(`SEL=R.find(r=>r.kind=='file').id;documentsDlg(SEL)`);await new Promise(r=>setTimeout(r,150));must('dlg','زنجیره','document relationships dialog');must('dlg','ارجاع','document references dialog');
  await call(`SEL=R.find(r=>r.kind=='file').id;noteDlg(SEL)`);await new Promise(r=>setTimeout(r,150));must('dlg','محرمانه','confidential note priority');must('dlg','noteBody','note editor');
  await call(`SEL=R.find(r=>r.kind=='file').id;reminderQuickDlg(SEL)`);await new Promise(r=>setTimeout(r,150));must('dlg','datetime-local','reminder date-time picker');must('dlg','هر هفته','reminder recurrence picker'); await call(`go('dos')`); await new Promise(r=>setTimeout(r,200)); must('view','جلسه آزمون','dossier card');
  await call(`RP.kind='document_links';vRep()`);await new Promise(r=>setTimeout(r,100));must('view','ارتباطات اسناد','document relationship report option');
  await call(`runM(0,true)`); await new Promise(r=>setTimeout(r,200)); must('dlg','مورد','macro preview');
  await call(`api('export_index')`); await call(`doImport(false)`); await new Promise(r=>setTimeout(r,300)); must('dlg','پیش‌نمایش ورود','import preview');
  await call(`showPlan()`); await new Promise(r=>setTimeout(r,200)); must('dlg','طرح','plan dialog');
})().catch(e=>{console.log('EXC',e);process.exit(1)});
