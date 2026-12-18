// Real Chrome harness: serves the add-in folder, replaces office.js with Office + Excel mock.
const {chromium}=require('playwright');const fs=require('fs'),path=require('path'),http=require('http');
module.exports=async function real(root,{N=6,E=4,actor='Ravi',extra=''}={}){
  const mockSrc=fs.readFileSync(path.join(__dirname,'..','excel-mock.js'),'utf8');
  const S=require(path.join(root,'office-backend.js'));
  const stub=`(function(){var module={exports:{}};${mockSrc};var M=module.exports;
    var H=${JSON.stringify(S.HEADERS)},DH=${JSON.stringify(S.DH)},HH=${JSON.stringify(S.HH)},AH=${JSON.stringify(S.AH)};
    var d=new Date(),iso=x=>x.getFullYear()+'-'+String(x.getMonth()+1).padStart(2,'0')+'-'+String(x.getDate()).padStart(2,'0');var today=iso(d),yday=iso(new Date(Date.now()-86400000));
    var book=M.makeBook();var t=book.add('Tracker');t.cells.push(H.slice());
    for(var i=1;i<=${N};i++){var r=H.map(()=>'');var set=(k,v)=>r[H.indexOf(k)]=v;set('Entry ID','TRK-'+String(i).padStart(4,'0'));set('Created Date',Date.parse(today)/86400000+25569);set('Type','Incident');set('Module','MM');set('Ticket Number','INC'+i);set('Ticket Description','Desc '+i);set('Requested by','U');set('Project','P');set('Assigned To',i===1?'Anu / Ravi':'Anu');set('Status','Open');set('Pending With','Consultant');t.cells.push(r)}
    book.add('Dropdown Values').cells.push(DH.slice(),['Incident','MM','U','Anu','Open','Consultant','P'],['Request','SD','','Ravi','Closed','Client','']);
    var h=book.add('Activity History');h.cells.push(HH.slice());for(var i=0;i<${E};i++)h.cells.push(['LOG-'+i,'TRK-0001',i%2?yday:today,'2026-12-01T10:00:00Z',i%2?'Ravi':'Anu','edit','note '+i,2,'','Open','Consultant','{}']);
    book.add('Ticket Assignments').cells.push(AH.slice());
    window.__book=book;window.__created=[];window.Excel={run:fn=>{var c=M.__ctx(book);return fn(c)},createWorkbook:b=>{window.__created.push(b);return Promise.resolve()}};
    window.Office={onReady:cb=>{setTimeout(()=>cb({host:'Excel'}))},HostType:{Excel:'Excel'},context:{},EventType:{}};
    try{localStorage.setItem('trackerActor',${JSON.stringify(actor)})}catch(e){}
    ${extra}
  })();`;
  const server=http.createServer((req,res)=>{const p=path.join(root,decodeURIComponent(req.url.split('?')[0]));fs.readFile(p,(e,b)=>{if(e){res.writeHead(404);res.end();return}res.writeHead(200,{'content-type':p.endsWith('.html')?'text/html':p.endsWith('.js')?'text/javascript':'image/png'});res.end(b)})}).listen(0);
  const port=server.address().port;
  const browser=await chromium.launch({executablePath:process.env.CHROME_PATH||(process.platform==='win32'?'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe':'/usr/bin/google-chrome'),args:['--no-sandbox']});
  const page=await browser.newPage({viewport:{width:1300,height:900},acceptDownloads:true});
  const errors=[];page.on('pageerror',e=>errors.push(String(e)));page.on('dialog',d=>{errors.push('DIALOG '+d.message());d.dismiss()});
  await page.route(/officeapis|office\.js/,r=>r.fulfill({contentType:'text/javascript',body:stub}));
  await page.goto(`http://127.0.0.1:${port}/index.html`);
  await page.waitForFunction(()=>document.getElementById('startupPanel').classList.contains('hidden'),null,{timeout:20000});
  return {page,browser,server,errors,close:async()=>{await browser.close();server.close()}};
};
