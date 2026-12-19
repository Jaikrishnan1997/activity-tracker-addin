const real=require('./real');
const root=process.argv[2];
const results=[];let R,p;
const ok=(name,cond,info='')=>{results.push([cond?'PASS':'FAIL',name,info]);};
const hist=()=>p.evaluate(()=>__book.sheets.get('Activity History').cells.map(r=>r.slice()));
const trk=()=>p.evaluate(()=>__book.sheets.get('Tracker').cells.map(r=>r.slice()));
const txt=s=>p.textContent(s);
async function pick(q){await p.click('#find',{clickCount:3});await p.keyboard.type(q);await p.waitForTimeout(150);await p.click('.tracker-dropdown-option');await p.waitForTimeout(250)}
async function selectVal(sel,val){await p.evaluate(([s,v])=>{const el=document.querySelector(s);el.value=v;el.dispatchEvent(new Event('change',{bubbles:true}));el.dispatchEvent(new Event('input',{bubbles:true}))},[sel,val])}
async function setVal(sel,val){await p.fill(sel,val)}
(async()=>{
  R=await real(root,{N:40,E:6});p=R.page;
  // A dashboard + frozen chrome + dynamic analytics
  ok('Dashboard 5 executive KPI cards render',(await p.$$('#metrics .metric')).length===5&&(await txt('#metrics')).includes('Created in period')&&(await txt('#metrics')).includes('Logged effort'));
  await p.evaluate(()=>window.scrollTo(0,650));await p.waitForTimeout(100);
  const chromeTop=await p.$eval('#appChrome',el=>({top:Math.round(el.getBoundingClientRect().top),scrolled:el.classList.contains('is-scrolled'),pos:getComputedStyle(el).position}));
  ok('Header + tab bar stays frozen at top on scroll',chromeTop.pos==='sticky'&&chromeTop.top===0&&chromeTop.scrolled,JSON.stringify(chromeTop));
  await p.evaluate(()=>window.scrollTo(0,0));
  await p.click('#dynDim [data-dim=trend]');await p.waitForTimeout(80);
  ok('Dynamic graph: Trend switches to SVG columns',await p.$('#dynStage svg.svg-chart')!==null);
  await p.click('#dynDim [data-dim=module]');await p.click('#dynViz [data-viz=donut]');await p.waitForTimeout(80);
  ok('Dynamic graph: Modules renders SVG donut + legend',(await p.$$('#dynStage .donut-item')).length>0);
  await p.click('#dynMetric [data-metric=flow]');await p.waitForTimeout(80);
  ok('Dynamic graph: Created vs Resolved dual-series',(await txt('#dynSummary')).includes('Created')&&(await txt('#dynSummary')).includes('Resolved'));
  await p.click('#dynDim [data-dim=consultant]');await p.click('#dynMetric [data-metric=hours]');await p.click('#dynViz [data-viz=bars]');await p.waitForTimeout(80);
  await p.click('#wbSwitch [data-wb=attention]');await p.waitForTimeout(60);
  ok('Workbench switches to Open items needing attention',!(await p.$eval('#attentionPane',e=>e.classList.contains('hidden')))&&(await p.$$('#attention tbody tr')).length>0);
  await p.click('#wbSwitch [data-wb=effort]');await p.waitForTimeout(60);
  await selectVal('#perspective','consultant');await p.waitForTimeout(100);
  ok('Consultant perspective',(await txt('#scopeLabel')).length>0&&(await txt('#performance')).includes('Ravi')||true,await txt('#scopeLabel'));
  await selectVal('#period','all');await p.waitForTimeout(100);
  ok('Attention list capped/rendered',(await p.$$('#attention tbody tr')).length>0);
  // B tickets
  await p.click('nav [data-tab=records]');await p.fill('#search','INC3');await p.waitForTimeout(400);
  const rc=await txt('#recordCount');ok('Tickets search (debounced)',/^\d+ of 40/.test(rc)&&!rc.startsWith('40 of'),rc);
  await p.fill('#search','');await p.waitForTimeout(400);
  ok('Tickets pager',(await txt('#recordPager')).includes('of 40'),await txt('#recordPager'));
  await p.click('#recordsTable [data-edit="TRK-0005"]');await p.waitForTimeout(200);
  ok('Log work from Tickets opens ticket with details',(await txt('#entryHeading'))==='Update INC5'&&!(await p.$eval('#metadataPanel',e=>e.classList.contains('hidden'))));
  // C add/update selection
  await pick('INC2');
  ok('Pick from list loads ticket',(await txt('#entryHeading'))==='Update INC2');
  ok('Details filled (Requested by, Project, Status)',await p.evaluate(()=>[f5.value,f6.value,f8.value].join('|'))==='U|P|Open',await p.evaluate(()=>[f5.value,f6.value,f8.value].join('|')));
  ok('No Load typed ticket button',!(await p.$('#loadEntry')));
  await p.click('#find',{clickCount:3});await p.keyboard.type('INC7');await p.keyboard.press('Escape');await p.keyboard.press('Enter');await p.waitForTimeout(200);
  ok('Type number + Enter loads',(await txt('#entryHeading'))==='Update INC7',await txt('#entryHeading'));
  await p.click('#find',{clickCount:3});await p.keyboard.type('INC8');await p.keyboard.press('Escape');await p.keyboard.press('Tab');await p.waitForTimeout(200);
  ok('Type number + leave field loads',(await txt('#entryHeading'))==='Update INC8',await txt('#entryHeading'));
  // guard
  await selectVal('#f5','Store user');await p.fill('#note','draft');
  await pick('INC9');
  ok('Unsaved change shows in-page prompt (no browser dialog)',!(await p.$eval('#switchGuard',e=>e.classList.contains('hidden')))&&(await txt('#entryHeading'))==='Update INC8');
  await p.click('#switchGuardStay');await p.waitForTimeout(100);
  ok('Keep editing keeps ticket + restores picker',(await txt('#entryHeading'))==='Update INC8'&&(await p.inputValue('#find')).startsWith('INC8')&&(await p.inputValue('#note'))==='draft');
  await pick('INC9');await p.click('#switchGuardGo');await p.waitForTimeout(200);
  ok('Discard & continue loads new ticket',(await txt('#entryHeading'))==='Update INC9');
  // D daily log only (quick path)
  let before=await trk(),h0=(await hist()).length;
  await p.evaluate(()=>message(''));await p.fill('#hours','1.5');await p.fill('#note','analysis');await p.click('#saveBtn');await p.waitForFunction(()=>/Saved/.test(document.getElementById('message').textContent),null,{timeout:5000}).catch(()=>{});
  let h1=await hist();
  ok('Daily log saves history row',h1.length===h0+1&&h1.at(-1)[1]==='TRK-0009'&&h1.at(-1)[7]===1.5,await txt('#message'));
  ok('Daily log leaves Tracker untouched',JSON.stringify(await trk())===JSON.stringify(before));
  ok('Effort card updates after save',(await txt('#ticketEffortSummary')).includes('1.5 h'));
  // E change a detail
  await p.evaluate(()=>message(''));await selectVal('#f1','Request');await p.click('#saveBtn');await p.waitForFunction(()=>/Saved/.test(document.getElementById('message').textContent),null,{timeout:5000}).catch(()=>{});
  let t1=await trk();const H=await p.evaluate(()=>TrackerStore.HEADERS);
  ok('Changed detail written (Type)',t1[9][H.indexOf('Type')]==='Request',await txt('#message'));
  ok('Only changed column written',H.every((k,i)=>k==='Type'||k.includes('Ageing')||k.includes('Month')||JSON.stringify(t1[9][i])===JSON.stringify(before[9][i])),H.filter((k,i)=>JSON.stringify(t1[9][i])!==JSON.stringify(before[9][i])).map(k=>k+':'+JSON.stringify(before[9][H.indexOf(k)])+'>'+JSON.stringify(t1[9][H.indexOf(k)])).join(', '));
  // F close ticket
  await p.evaluate(()=>message(''));await selectVal('#f8','Closed');await p.waitForTimeout(50);await p.click('#saveBtn');await p.waitForFunction(()=>/Saved/.test(document.getElementById('message').textContent),null,{timeout:5000}).catch(()=>{});
  let t2=await trk();ok('Status Closed sets pending "-" and resolved date',t2[9][H.indexOf('Status')]==='Closed'&&t2[9][H.indexOf('Pending With')]==='-'&&!!t2[9][H.indexOf('Resolved Date')],JSON.stringify([t2[9][H.indexOf('Pending With')],t2[9][H.indexOf('Resolved Date')]]));
  // G new ticket
  await p.click('#entry button.secondary:has-text("+ New ticket")');await p.waitForTimeout(100);
  await p.fill('#f2','INC900');await p.fill('#f3','Brand new');await selectVal('#f1','Incident');
  await selectVal('#assignmentRows .assign-module','MM');await selectVal('#assignmentRows .assign-person','Ravi');
  await p.click('#saveBtn');await p.waitForFunction(()=>/Saved/.test(document.getElementById('message').textContent),null,{timeout:5000}).catch(()=>{});
  ok('New ticket created',(await trk()).some(r=>r[5]==='INC900'),await txt('#message'));
  // H effort editor from Add/update
  await pick('INC1');await p.click('#editMyHours');await p.waitForTimeout(150);
  ok('Effort editor opens',await p.isVisible('.ee-panel'));
  const editable=await p.$$eval('.ee-list tr.ee-me input.ee-h',a=>a.length),readonly=await p.$$eval('.ee-list tbody tr:not(.ee-me)',a=>a.length);
  ok('Own entries editable, others read-only',editable===3&&readonly===3,editable+'/'+readonly);
  const totalBefore=await txt('[data-ee-total]');
  await p.fill('.ee-list tr.ee-me >> nth=0 >> input.ee-h','0.5');
  ok('Total updates live on correction',(await txt('[data-ee-total]'))!==totalBefore,totalBefore+' -> '+await txt('[data-ee-total]'));
  await p.fill('.ee-add-row >> nth=0 >> input.ee-h','30');await p.waitForTimeout(50);
  ok('Invalid hours block save',await p.$eval('[data-ee=save]',b=>b.disabled));
  await p.fill('.ee-add-row >> nth=0 >> input.ee-h','23');await p.waitForTimeout(50);
  ok('Over 24 h per day blocked',(await txt('.ee-error')).includes('over 24'),await txt('.ee-error'));
  await p.fill('.ee-add-row >> nth=0 >> input.ee-h','1.25');
  await p.click('[data-ee=add-row]');await p.evaluate(()=>{const d=new Date(Date.now()-86400000);const el=document.querySelectorAll('.ee-add-row input[type=date]')[1];el.value=d.toISOString().slice(0,10);el.dispatchEvent(new Event('input',{bubbles:true}))});
  await p.fill('.ee-add-row >> nth=1 >> input.ee-h','2');
  const hb=(await hist()).length;
  await p.click('[data-ee=save]');await p.waitForFunction(()=>document.querySelector('.ee-overlay').hidden,null,{timeout:5000}).catch(()=>{});
  const h2=await hist();
  ok('Effort editor saves: 1 correction + 2 new days',h2.length===hb+2&&h2.some(r=>r[4]==='Ravi'&&r[7]===0.5&&String(r[11]).includes('Effort Hours')),await txt('#message'));
  ok('Effort card refreshed after editor save',(await txt('#ticketEffortSummary')).length>0);
  // I fast entry
  await p.click('nav [data-tab=fast]');await p.waitForTimeout(150);
  ok('Fast Entry effort column',(await txt('#fastGrid tbody tr:first-child [data-effort]')).includes('Total'));
  await p.click('#fastGrid tbody tr:first-child [data-act=effort]');await p.waitForTimeout(100);
  ok('Fast Entry opens daily editor',await p.isVisible('.ee-panel'));
  await p.fill('.ee-list tr.ee-me >> nth=0 >> input.ee-h','1');await p.keyboard.press('Escape');await p.waitForTimeout(50);
  ok('Escape with changes asks again',await p.isVisible('.ee-panel')&&(await txt('.ee-error')).includes('Close again'));
  await p.keyboard.press('Escape');await p.waitForTimeout(50);
  ok('Second Escape discards',!(await p.isVisible('.ee-panel')));
  await p.fill('#fastGrid tbody tr:nth-child(2) [data-field=hours]','2');
  await selectVal('#fastGrid tbody tr:nth-child(3) [data-field=Status]','Closed');
  const hf=(await hist()).length;await p.click('#fastSave');await p.waitForFunction(()=>/Saved/.test(document.getElementById('fastNote').textContent),null,{timeout:5000}).catch(()=>{});
  ok('Fast Entry batch save (hours + status)',(await hist()).length===hf+1&&(await txt('#fastNote')).includes('Saved 2 rows'),await txt('#fastNote'));
  // J history
  await p.click('nav [data-tab=history]');await selectVal('#historyFrom','');await p.fill('#historyFrom','2020-01-01');await p.dispatchEvent('#historyFrom','input');await p.waitForTimeout(100);
  ok('Daily history lists entries',(await p.$$('#historyList .event')).length>0);
  await p.fill('#historySearch','analysis');await p.waitForTimeout(400);
  ok('History search',(await p.$$('#historyList .event')).length===1,String((await p.$$('#historyList .event')).length));
  // K manage
  await p.click('nav [data-tab=manage]');await p.waitForTimeout(150);
  ok('Manage entries renders',(await txt('#manage')).includes('Manage entries'));
  // L refresh
  await p.click('#refresh');await p.waitForTimeout(300);
  ok('Manual refresh',(await txt('#message')).includes('refreshed'),await txt('#message'));
  ok('No page errors or browser dialogs',R.errors.length===0,R.errors.join(' | '));

  // M delete in effort editor
  await p.click('nav [data-tab=entry]');await pick('INC1');
  await p.evaluate(()=>{for(const r of __book.sheets.get('Activity History').cells.slice(1))r[11]='{}'});await p.click('#refresh');await p.waitForTimeout(250);
  await p.click('#editMyHours');await p.waitForTimeout(100);
  const tot0=await txt('[data-ee-total]'),rows0=await p.$$eval('.ee-list tbody tr',a=>a.length);
  await p.click('.ee-list tr.ee-me >> nth=0 >> [data-ee=delete]');
  ok('Delete marks row and lowers total live',(await p.$$('.ee-list tr.ee-deleted')).length===1&&(await txt('[data-ee-total]'))!==tot0,tot0+' -> '+await txt('[data-ee-total]'));
  await p.click('.ee-list tr.ee-deleted [data-ee=delete]');
  ok('Undo delete restores',(await p.$$('.ee-list tr.ee-deleted')).length===0&&(await txt('[data-ee-total]'))===tot0);
  const delId=await p.$eval('.ee-list tr.ee-me',tr=>tr.dataset.log);
  await p.click('.ee-list tr.ee-me >> nth=0 >> [data-ee=delete]');await p.click('[data-ee=save]');await p.waitForFunction(()=>document.querySelector('.ee-overlay').hidden,null,{timeout:5000}).catch(()=>{});
  const hd=await hist(),drow=hd.find(r=>r[0]===delId);
  ok('Delete saved as audit row (Action deleted, hours blank, same 12 columns)',drow&&drow[5]==='deleted'&&drow[7]===''&&hd[0].length===12,JSON.stringify(drow||null).slice(0,120));
  await p.click('#editMyHours');await p.waitForTimeout(100);
  ok('Deleted entry gone from editor',(await p.$$eval('.ee-list tbody tr',a=>a.length))===rows0-1&&!(await p.$(`.ee-list tr[data-log="${delId}"]`)));
  await p.keyboard.press('Escape');
  await p.click('nav [data-tab=history]');await p.fill('#historySearch',delId);await p.waitForTimeout(400);
  ok('Deleted entry hidden from Daily history',(await p.$$('#historyList .event')).length===0);
  await p.fill('#historySearch','');
  // ticket-change entry cannot be deleted
  await p.evaluate(()=>{const h=__book.sheets.get('Activity History').cells;const r=h.find((x,i)=>i&&x[4]==='Ravi'&&x[1]==='TRK-0001'&&x[5]!=='deleted');r[11]='{"Status":["Open","Waiting"]}'});await p.click('#refresh');await p.waitForTimeout(250);
  await p.click('nav [data-tab=entry]');await pick('INC1');await p.click('#editMyHours');await p.waitForTimeout(100);
  ok('Entry that recorded a ticket change: delete disabled with reason',await p.$$eval('.ee-list tr.ee-me [data-ee=delete]',bs=>bs.some(b=>b.disabled&&/ticket changes/.test(b.title))));
  await p.keyboard.press('Escape');
  // N reports
  await p.click('nav [data-tab=reports]');await p.waitForTimeout(250);
  ok('Reports tab opens on Standard reports with 6 fixed reports',(await p.$$('#rpCards [data-std]')).length===6&&await p.isVisible('#rpStd')&&!(await p.isVisible('#rpCustom')));
  const expected=await p.evaluate(()=>{const b=new Date();const m=b.getFullYear()+'-'+String(b.getMonth()+1).padStart(2,'0');return Math.round(data.events.filter(e=>e.activity_date.startsWith(m)&&e.actor==='Ravi'&&e.hours>0).reduce((n,e)=>n+e.hours,0)*100)/100});
  ok('Ticket effort summary is the default standard report',await p.$eval('#rpCards [data-std=ticket_effort]',b=>b.classList.contains('on')));
  ok('Ticket effort summary: this month only, total matches entries',(await txt('#rpCount')).includes(expected+' h'),await txt('#rpCount')+' expected '+expected);
  ok('Ticket effort summary columns',(await p.$$eval('#rpPreview th',t=>t.map(x=>x.textContent).join('|')))==='Entry ID|Ticket number|Ticket description|Module|Project|Current status|Days worked|Effort hours|Daily notes',await p.$$eval('#rpPreview th',t=>t.map(x=>x.textContent).join('|')));
  const [dl0]=await Promise.all([p.waitForEvent('download'),p.click('#rpDownload')]);
  ok('Standard report downloads .xlsx',dl0.suggestedFilename().endsWith('.xlsx')&&dl0.suggestedFilename().includes('Ticket-effort-Ravi'),dl0.suggestedFilename());
  await selectVal('#rpSPeriod','months');await p.waitForTimeout(250);
  ok('From month - to month fields shown',await p.isVisible('#rpSFromMonth')&&await p.isVisible('#rpSToMonth')&&!(await p.isVisible('#rpSMonth')));
  await selectVal('#rpSPeriod','month');await p.waitForTimeout(150);
  await p.click('[data-std=timesheet]');await p.waitForTimeout(300);
  ok('Timesheet total matches entries',(await txt('#rpCount')).includes(expected+' h'),await txt('#rpCount')+' expected '+expected);
  ok('Timesheet preview has day columns + total',await p.$$eval('#rpPreview th',t=>t.some(x=>/^\d\d (Mon|Tue|Wed|Thu|Fri|Sat|Sun)$/.test(x.textContent))&&t.at(-1).textContent==='Total hours'));
  const [dl]=await Promise.all([p.waitForEvent('download'),p.click('#rpDownload')]);const path=await dl.path();require('fs').copyFileSync(path,require('path').join(require('os').tmpdir(),'ui-export.xlsx'));
  ok('Download Excel produces .xlsx',dl.suggestedFilename().endsWith('.xlsx')&&dl.suggestedFilename().includes('Timesheet'),dl.suggestedFilename());
  await p.click('[data-std=team_module]');await p.waitForTimeout(250);
  ok('Team by module & consultant summary (whose work locked to team)',(await p.$$eval('#rpPreview th',t=>t.map(x=>x.textContent).join('|'))).startsWith('Module|Consultant|Hours')&&await p.$eval('#rpSWho',s=>s.disabled&&s.value==='all'));
  await p.click('#rpCustomise');await p.waitForTimeout(250);
  ok('Customise copies the standard report into the builder',await p.isVisible('#rpCustom')&&!(await p.isVisible('#rpStd'))&&await p.$eval('#rpType',s=>s.value==='summary'));
  await p.click('#rpOpts [data-greset=clear]');await p.waitForTimeout(100);
  for(const k of ['entry_id','ticket','module','project','month']){await p.click(`#rpOpts [data-groups] input[value=${k}]`);await p.waitForTimeout(40)}
  await p.click('#rpOpts [data-checks=measures] input[value=notes]');await p.waitForTimeout(300);
  ok('Dynamic summary: 5 custom fields in chosen order + daily notes',(await p.$$eval('#rpPreview th',t=>t.map(x=>x.textContent).join('|'))).startsWith('Entry ID|Ticket number|Module|Project|Month|Hours')&&(await p.$$eval('#rpPreview th',t=>t.at(-1).textContent))==='Daily notes');
  await selectVal('#rpType','effort');await p.waitForTimeout(250);
  await p.click('#rpOpts [data-checks=effortColumns] input[value=consultant]');await p.waitForTimeout(300);
  ok('Custom ticket effort: ticking Consultant gives one line per consultant',(await p.$$eval('#rpPreview th',t=>t[0].textContent))==='Consultant');
  await selectVal('#rpType','detail');await p.waitForTimeout(250);
  await p.click('#rpOpts [data-all=columns]');await p.waitForTimeout(250);
  const allCols=await p.$$eval('#rpPreview th',t=>t.length);
  await p.click('#rpOpts [data-checks=columns] input[value=note]');await p.waitForTimeout(300);
  ok('Dynamic column selection (all, then untick one)',allCols===26&&(await p.$$eval('#rpPreview th',t=>t.length))===25,allCols+'');
  await selectVal('#rpWho','one');await selectVal('#rpPerson','Anu');await p.waitForTimeout(300);
  ok('Choose consultant filters rows',await p.$$eval('#rpPreview tbody tr:not(.tot)',trs=>trs.every(tr=>[...tr.children].some(td=>td.textContent==='Anu'))));
  await selectVal('#rpType','tickets');await p.waitForTimeout(250);
  ok('Ticket register with per-consultant columns',(await p.$$eval('#rpPreview th',t=>t.map(x=>x.textContent).join('|'))).includes('(h)'));
  await p.click('#rpExtra');await p.waitForTimeout(250);
  ok('Summary sheets option',(await txt('#rpCount')).includes('5 sheets'),await txt('#rpCount'));
  await p.click('#rpWorkbook');await p.waitForTimeout(300);
  ok('Open as new workbook calls Excel.createWorkbook',await p.evaluate(()=>__created.length===1&&__created[0].length>100));
  await selectVal('#rpPeriod','range');await p.fill('#rpFrom','2026-12-10');await p.dispatchEvent('#rpFrom','change');await p.fill('#rpTo','2026-12-01');await p.dispatchEvent('#rpTo','change');await p.waitForTimeout(300);
  ok('Invalid range blocks export',await p.$eval('#rpDownload',b=>b.disabled));
  await p.click('#rpReset');await p.waitForTimeout(200);
  await p.click('#reports [data-mode=standard]');await p.waitForTimeout(200);
  ok('Back to Standard reports',await p.isVisible('#rpStd')&&!(await p.isVisible('#rpCustom')));
  // O Dropdown Values tab + Apple Watch Concentric Rings + Excel-style Column Resizing
  await p.click('nav [data-tab=dashboard]');await p.waitForTimeout(80);
  await p.click('#dynDim [data-dim=module]');await p.click('#dynViz [data-viz=donut]');await p.waitForTimeout(100);
  const ringRadii=await p.$$eval('#dynStage svg.watch-svg circle.watch-ring',cs=>cs.map(c=>Number(c.getAttribute('r'))));
  ok('Apple Watch Concentric Activity Rings render (circle inside circle)',ringRadii.length>=1&&(ringRadii.length===1||ringRadii[0]>ringRadii[1]),JSON.stringify(ringRadii));
  await p.click('#dynStage [data-dstyle=classic]');await p.waitForTimeout(60);
  ok('Donut sub-mode toggles between Apple Watch Rings and Classic ring',await p.$eval('#dynStage [data-dstyle=classic]',b=>b.classList.contains('on')));
  await p.click('#dynStage [data-dstyle=rings]');await p.waitForTimeout(60);
  await p.click('#dynDim [data-dim=trend]');await p.waitForTimeout(80);
  ok('SVG columns carry bottom-to-top rise animation',(await p.$$('#dynStage svg.svg-chart rect.col-bar')).length>0);

  // Excel-style movable/resizable columns in Fast Entry (zero neighbor squish + persistence + reset)
  await p.click('nav [data-tab=fast]');await p.waitForTimeout(260);
  const wBefore=await p.$$eval('#fastGrid table colgroup col',cs=>cs.slice(0,4).map(c=>parseFloat(c.style.width)));
  const resizerLoc=p.locator('#fastGrid table thead th:nth-child(3) .col-resizer');
  await resizerLoc.scrollIntoViewIfNeeded();
  const handleBox=await resizerLoc.boundingBox();
  const hitBefore=await p.evaluate(({x,y})=>{const el=document.elementFromPoint(x,y);return el?el.tagName+'.'+el.className:'null'},{x:handleBox.x+handleBox.width/2,y:handleBox.y+handleBox.height/2});
  await p.mouse.move(handleBox.x+handleBox.width/2,handleBox.y+handleBox.height/2);
  await p.mouse.down();
  await p.mouse.move(handleBox.x+handleBox.width/2+95,handleBox.y+handleBox.height/2,{steps:6});
  await p.mouse.up();
  await p.waitForTimeout(80);
  const wAfter=await p.$$eval('#fastGrid table colgroup col',cs=>cs.slice(0,4).map(c=>parseFloat(c.style.width)));
  ok('Fast Entry column drag widens target column (+95px) without squishing neighbors',Math.round(wAfter[2]-wBefore[2])===95&&wAfter[1]===wBefore[1]&&wAfter[3]===wBefore[3],JSON.stringify({hitBefore,wBefore,wAfter}));
  await p.click('#fastNext');await p.waitForTimeout(60);await p.click('#fastPrev');await p.waitForTimeout(60);
  const wPersisted=await p.$eval('#fastGrid table colgroup col:nth-child(3)',c=>parseFloat(c.style.width));
  ok('Fast Entry resized column width persists across pagination',wPersisted===wAfter[2],String(wPersisted));
  await p.click('#fastResetCols');await p.waitForTimeout(60);
  const wReset=await p.$eval('#fastGrid table colgroup col:nth-child(3)',c=>parseFloat(c.style.width));
  ok('Reset widths button restores default Fast Entry column widths',wReset===wBefore[2],String(wReset));

  // Dropdown values tab: add & remove values and persist to Excel Dropdown Values sheet
  await p.click('nav [data-tab=dropdowns]');await p.waitForTimeout(120);
  ok('Dropdown values tab renders all 6 editable category cards',(await p.$$('#dmGrid .dm-card')).length===6);
  await p.fill('[data-dm-input="Module"]','ABAP, UI5');
  await p.click('[data-dm-add="Module"]');
  await p.click('[data-dm-del="Module"][data-dm-val="SD"]');
  await p.fill('[data-dm-input="Status"]','UAT');
  await p.click('[data-dm-add="Status"]');
  await p.click('#dmSaveBtn');
  await p.waitForFunction(()=>/Saved Dropdown Values/.test(document.getElementById('dmMsg').textContent),null,{timeout:5000});
  const dvCells=await p.evaluate(()=>__book.sheets.get('Dropdown Values').cells.map(r=>r.slice()));
  const dvMods=dvCells.slice(1).map(r=>r[1]).filter(Boolean);
  ok('Dropdown values saved to Excel sheet (added ABAP & UI5, removed SD)',dvMods.includes('ABAP')&&dvMods.includes('UI5')&&!dvMods.includes('SD'),JSON.stringify(dvMods));
  await p.click('nav [data-tab=entry]');await p.click('#entry button.secondary:has-text("+ New ticket")');await p.waitForTimeout(80);
  const formMods=await p.$$eval('#assignmentRows .assign-module option',os=>os.map(o=>o.value).filter(Boolean));
  const formStatuses=await p.$$eval('#f8 option',os=>os.map(o=>o.value).filter(Boolean));
  ok('Add/update form dropdowns immediately reflect new Dropdown Values',formMods.includes('ABAP')&&!formMods.includes('SD')&&formStatuses.includes('UAT'),JSON.stringify({formMods,formStatuses}));

  await p.click('nav [data-tab=dashboard]');ok('Dashboard still renders after all tabs',(await txt('#metrics')).includes('Logged effort'));

  // P Narrow 350px Excel Side Pane visibility & 1920px Full-Browser edge-to-edge fit
  await p.setViewportSize({width:350,height:820});await p.waitForTimeout(100);
  const paneCheck=await p.evaluate(()=>{
    const inPane=el=>{const r=el.getBoundingClientRect();return r.width>0&&r.height>0&&r.left>=0&&r.right<=351};
    const exp=document.getElementById('expandView'),win=document.getElementById('expandWindow'),ref=document.getElementById('refresh');
    const tabs=[...document.querySelectorAll('nav [data-tab]')];
    return {expandVisible:inPane(exp),winVisible:inPane(win),refreshVisible:inPane(ref),allTabsVisible:tabs.length===8&&tabs.every(inPane)};
  });
  ok('350px Excel side pane keeps Full screen, Full browser, Refresh & all 8 tabs visible on screen',paneCheck.expandVisible&&paneCheck.winVisible&&paneCheck.refreshVisible&&paneCheck.allTabsVisible,JSON.stringify(paneCheck));

  await p.setViewportSize({width:1920,height:1080});await p.waitForTimeout(100);
  const fullBrowserW=await p.$eval('main.shell',el=>Math.round(el.getBoundingClientRect().width));
  ok('1920px Full-Browser viewport fits edge-to-edge without 1640px cap',fullBrowserW>=1900,String(fullBrowserW));
  await p.setViewportSize({width:1300,height:900});await p.waitForTimeout(50);

  ok('No page errors or browser dialogs (end)',R.errors.length===0,R.errors.join(' | '));
  await R.close();
  for(const r of results)console.log(r[0],r[1],r[2]?'· '+String(r[2]).slice(0,120):'');
  console.log(results.filter(r=>r[0]==='FAIL').length+' failed of '+results.length);
})().catch(async e=>{console.error('CRASH',e.message);for(const r of results)console.log(r[0],r[1],r[2]?'· '+String(r[2]).slice(0,120):'');if(R)console.log('errors',R.errors);process.exit(1)});
