const {JSDOM}=require('jsdom');const fs=require('fs'),path=require('path');
module.exports=async function harness(root,{N=6,E=4,actor='Ravi',confirmResult=false}={}){
  const mock=require(require('path').join(__dirname,'..','excel-mock.js'));
  delete require.cache[require.resolve(root+'/office-backend.js')];
  const S=require(root+'/office-backend.js');
  const today=(()=>{const d=new Date();return [d.getFullYear(),String(d.getMonth()+1).padStart(2,'0'),String(d.getDate()).padStart(2,'0')].join('-')})();
  const yday=(()=>{const d=new Date(Date.now()-86400000);return [d.getFullYear(),String(d.getMonth()+1).padStart(2,'0'),String(d.getDate()).padStart(2,'0')].join('-')})();
  const book=mock.makeBook();const t=book.add('Tracker');t.cells.push(S.HEADERS.slice());
  for(let i=1;i<=N;i++){const r=S.HEADERS.map(()=>'');const set=(k,v)=>r[S.HEADERS.indexOf(k)]=v;set('Entry ID','TRK-'+String(i).padStart(4,'0'));set('Created Date',Date.parse(today)/86400000+25569);set('Type','Incident');set('Module','MM');set('Ticket Number','INC'+i);set('Ticket Description','Desc '+i);set('Requested by','U');set('Project','P');set('Assigned To',i===1?'Anu / Ravi':'Anu');set('Status','Open');set('Pending With','Consultant');t.cells.push(r)}
  book.add('Dropdown Values').cells.push(S.DH.slice(),['Incident','MM','U','Anu','Open','Consultant','P'],['Request','SD','','Ravi','Closed','Client','']);
  const h=book.add('Activity History');h.cells.push(S.HH.slice());for(let i=0;i<E;i++)h.cells.push(['LOG-'+i,'TRK-0001',i%2?yday:today,'2026-12-01T10:00:00Z',i%2?'Ravi':'Anu','edit','note '+i,2,'','Open','Consultant','{}']);
  book.add('Ticket Assignments').cells.push(S.AH.slice());
  let html=fs.readFileSync(root+'/index.html','utf8');
  const srcs=[...html.matchAll(/<script src="([^"?]+)[^"]*"><\/script>/g)].map(m=>m[1]).filter(s=>!s.startsWith('http'));
  html=html.replace(/<script src="[^"]*"><\/script>/g,'');
  const inline=html.match(/<script>([\s\S]*)<\/script>/)[1];html=html.replace(/<script>[\s\S]*<\/script>/,'');
  const dom=new JSDOM(html,{runScripts:'outside-only',url:'https://x.github.io/a/index.html',pretendToBeVisual:true});const w=dom.window;
  w.confirm=()=>confirmResult;w.alert=()=>{};
  w.crypto.randomUUID||(w.crypto.randomUUID=()=>require('crypto').randomUUID());
  mock.install(book);w.Excel=global.Excel;
  w.Office={onReady:cb=>{setTimeout(()=>cb({host:'Excel'}));},HostType:{Excel:'Excel'},context:{},EventType:{}};
  const all=srcs.map(s=>fs.readFileSync(path.join(root,s),'utf8')).join('\n;\n')+'\n;\n'+inline.replace('boot();\n','')+';globalThis.__boot=boot;globalThis.__x=s=>eval(s);';
  w.eval(all);
  const $=id=>w.document.getElementById(id);const sleep=ms=>new Promise(r=>setTimeout(r,ms));
  $('actor').value=actor;try{w.localStorage.setItem('trackerActor',actor)}catch{}
  $('entryActor').value=actor;
  await w.__boot();
  const fire=(el,type)=>el.dispatchEvent(new w.Event(type,{bubbles:true}));
  const until=async(fn,ms=3000)=>{const end=Date.now()+ms;while(Date.now()<end){if(fn())return true;await sleep(15)}return false};
  return {w,$,S,book,t,h,today,yday,sleep,fire,until,x:s=>w.__x(s)};
};
