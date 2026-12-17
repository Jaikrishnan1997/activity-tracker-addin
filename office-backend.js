'use strict';
/* Excel add-in store. The opened workbook is the only data source. */
const TrackerStore = (() => {
  const HEADERS=['Entry ID','Created Date','Created Month','Type','Module','Ticket - Description','Brief Description','Requested by','Assigned To','Comments / Progress','Pending With','Status','Pending With Business Date','Pending With Business Ageing','Defferred Justification','Defferred Date','Defferred Ageing (Days)','Resolved Date','Resolved Month'];
  const DATES=new Set(['Created Date','Pending With Business Date','Defferred Date','Resolved Date']);
  const MONTHS=new Set(['Created Month','Resolved Month']);
  const EDIT=HEADERS.filter(k=>!['Entry ID','Created Month','Resolved Month','Pending With Business Ageing','Defferred Ageing (Days)'].includes(k));
  const HIST='Activity History', HH=['Log ID','Entry ID','Activity Date','Saved At','Updated By','Action','Daily Note','Effort Hours','Assigned To','Status','Pending With','Changed Fields'];
  const ASSIGN='Ticket Assignments', AH=['Entry ID','Module / Consultant Assignments','Assignments JSON','Updated At'];
  const str=x=>x==null?'':String(x), norm=x=>str(x).trim().toLowerCase(), iso=x=>/^\d{4}-\d{2}-\d{2}$/.test(x)&&!isNaN(Date.parse(x))&&new Date(x+'T00:00:00Z').toISOString().slice(0,10)===x;
  function today(){let d=new Date();return [d.getFullYear(),String(d.getMonth()+1).padStart(2,'0'),String(d.getDate()).padStart(2,'0')].join('-')}
  function dateText(x){if(typeof x==='number'&&x>0&&x<2958466)return new Date(Math.round((x-25569)*86400000)).toISOString().slice(0,10);let s=str(x).trim();if(iso(s))return s;let t=s.match(/^(\d{2})[\/-](\d{2})[\/-](\d{4})$/);return t&&iso(`${t[3]}-${t[2]}-${t[1]}`)?`${t[3]}-${t[2]}-${t[1]}`:s}
  function mon(x){return iso(x)?new Date(x+'T12:00:00Z').toLocaleDateString('en-GB',{month:'short',year:'2-digit',timeZone:'UTC'}).replace(/\s+/g,'-'):''}
  function age(x){return iso(x)?Math.max(0,Math.floor((Date.parse(today())-Date.parse(x))/86400000)):''}
  function textFor(k,v){if(DATES.has(k))return dateText(v);if(MONTHS.has(k)&&typeof v==='number')return mon(dateText(v));return str(v)}
  const classify=x=>['completed','closed','resolved'].includes(norm(x))?'Done':!norm(x)||['-','unknown','not specified'].includes(norm(x))?'Unknown':'Open';
  function clientAliases(){try{return (localStorage.getItem('trackerClientAliases')||'').split(/[,;]+/).map(norm).filter(Boolean)}catch{return []}}
  function pending(x,status){if(classify(status)==='Done')return 'Not applicable';let p=norm(x);if(['','-','unknown','not specified'].includes(p))return 'Not specified';if(([...['client','client side','business','customer'],...clientAliases()].includes(p))||p.startsWith('client:'))return 'Client';if(['consultant','consultant side','internal','support team','my side','our side'].includes(p)||p.startsWith('consultant:'))return 'Consultant';return 'Other / review'}
  const safe=x=>typeof x==='string'&&/^[=+@-]/.test(x)&&x!=='-'?"'"+x:x;
  const ident=prefix=>prefix+'-'+crypto.randomUUID().toUpperCase();
  // Assignment details are separate from the original Tracker columns.
  const splitList=x=>[...new Map(str(x).split(/[/,;\n]+/).map(x=>x.trim()).filter(x=>x&&x!=='-').map(x=>[norm(x),x])).values()];
  function cleanPairs(value,{strict=false}={}){
    if(!Array.isArray(value)||value.length>200)throw Error('Use at most 200 module / consultant assignments per ticket.');
    const pairs=[],seen=new Set();
    for(const p of value){
      if(!p||typeof p!=='object')throw Error('Invalid assignment.');
      const module=str(p.module).trim(),person=str(p.person).trim();
      if(!module&&!person)continue;
      if(strict&&(!module||!person))throw Error('Select both a module and a consultant for each assignment, or remove the incomplete row.');
      if(module.length>150||person.length>150)throw Error('Module and consultant names must be 150 characters or fewer.');
      if(strict&&/[/,;\r\n]/.test(module+person))throw Error('Enter one module and one consultant per row (no slash, comma or semicolon).');
      let k=JSON.stringify([norm(module),norm(person)]);
      if(!seen.has(k)){seen.add(k);pairs.push({module,person})}
    }
    return pairs;
  }
  const uniqueNames=x=>[...new Map(x.filter(Boolean).map(x=>[norm(x),x])).values()];
  function summaries(pairs){return {Module:uniqueNames(pairs.map(p=>p.module)).join(' / '),'Assigned To':uniqueNames(pairs.map(p=>p.person)).join(' / ')}}
  const pairText=pairs=>pairs.map(p=>[p.module||'Module not specified',p.person||'Consultant not specified'].join(' — ')).join('\n');
  const signature=x=>splitList(x).map(norm).sort().join('\u0000');
  function legacyPairs(r){
    const ms=splitList(r.Module),ps=splitList(r['Assigned To']);
    if(ms.length===1&&ps.length)return ps.map(person=>({module:ms[0],person}));
    if(ps.length===1&&ms.length)return ms.map(module=>({module,person:ps[0]}));
    // Multiple modules and consultants in imported rows do not tell us the pairings.
    return [...ms.map(module=>({module,person:''})),...ps.map(person=>({module:'',person}))];
  }
  function withAssignments(r,record){
    let pairs=null;
    if(record){try{pairs=cleanPairs(JSON.parse(record[2]))}catch{}}
    const matching=pairs!==null&&['Module','Assigned To'].every(k=>signature(summaries(pairs)[k])===signature(r[k]));
    r.assignments=matching?pairs:legacyPairs(r);
    r.assignment_revision=record?JSON.stringify(record):'';
    r.assignment_review=record&&!matching?'Assignments changed in Excel or could not be read. Review the module / consultant pairs before changing them.':!matching&&r.assignments.some(p=>!p.module||!p.person)?'Imported assignment details are incomplete or ambiguous. Review the pairs; original Excel values are retained until you change them.':'';
    return r;
  }
  const assigned=(r,n)=>!n||(r.assignments||legacyPairs(r)).some(p=>norm(p.person)===norm(n));
  const modulesFor=(r,n)=>uniqueNames((r.assignments||legacyPairs(r)).filter(p=>!n||norm(p.person)===norm(n)).map(p=>p.module));
  function nextEntryId(items){
    let max=0;
    for(const item of items){const id=str(item.row?.['Entry ID']??item['Entry ID']??item),m=id.match(/^TRK-(\d+)$/i);if(m){const n=Number(m[1]);if(!Number.isSafeInteger(n))throw Error('Numeric Entry ID is outside supported limits.');max=Math.max(max,n)}}
    if(max>=Number.MAX_SAFE_INTEGER)throw Error('Entry ID limit reached.');
    return 'TRK-'+String(max+1).padStart(4,'0');
  }
  const validHours=e=>typeof e.hours==='number'&&Number.isFinite(e.hours)&&e.hours>=0&&e.hours<=24;
  // Each history row contributes once, to its actor and Entry ID, not to every assignee.
  function effortReport(events){
    const tickets=new Map(),people=new Map();
    for(const e of events){
      const id=str(e.entry_id),actor=str(e.actor).trim()||'Unknown logger',key=norm(actor);
      if(!tickets.has(id))tickets.set(id,{id,updates:0,hours:0,logged:0,people:new Map()});
      if(!people.has(key))people.set(key,{name:actor,updates:0,hours:0,logged:0,tickets:new Set()});
      const t=tickets.get(id),p=people.get(key);
      if(!t.people.has(key))t.people.set(key,{name:actor,updates:0,hours:0,logged:0});
      const tp=t.people.get(key);p.tickets.add(id);
      for(const a of [t,p,tp]){a.updates++;if(validHours(e)){a.logged++;a.hours+=e.hours}}
    }
    return {tickets,people,hours:[...tickets.values()].reduce((n,t)=>n+t.hours,0),logged:[...tickets.values()].reduce((n,t)=>n+t.logged,0)};
  }
  function mapRow(v){let r={};HEADERS.forEach((k,i)=>r[k]=textFor(k,v[i]));r.revision=JSON.stringify(v);r.state=classify(r.Status);r.pending_side=pending(r['Pending With'],r.Status);r.client_age_days=r.pending_side==='Client'?age(r['Pending With Business Date']):'';return r}
  function mapEvent(v){let changes={};try{changes=JSON.parse(v[11]||'{}')}catch{}return {id:str(v[0]),entry_id:str(v[1]),activity_date:dateText(v[2]),saved_at:str(v[3]),actor:str(v[4]),action:str(v[5]),note:str(v[6]),hours:v[7]===''||v[7]==null||!Number.isFinite(Number(v[7]))||Number(v[7])<0||Number(v[7])>24?null:Number(v[7]),assigned_to:str(v[8]),status:str(v[9]),pending:str(v[10]),changes}}
  function validateHeader(values,expected,name){if(!values.length||!expected.every((h,i)=>str(values[0][i]).trim()===h))throw Error(`Unexpected ${name} headers. Open the correct Activity Tracker workbook. Restore Entry ID in A1 if changed by the Hello World test.`)}
  function entriesFrom(v){validateHeader(v,HEADERS,'Tracker');let seen=new Set();return v.slice(1).map((r,i)=>({raw:r,idx:i+1,row:mapRow(r)})).filter(x=>x.raw.some(c=>c!==''&&c!==null)).map(x=>{if(!x.row['Entry ID'])throw Error(`Row ${x.idx+1} has no Entry ID. Assign a unique ID before using the add-in.`);if(seen.has(x.row['Entry ID']))throw Error(`Duplicate Entry ID ${x.row['Entry ID']}; correct it in Excel.`);seen.add(x.row['Entry ID']);return x})}
  function updated(obj,previous){let d=previous?Object.fromEntries(HEADERS.map(k=>[k,previous[k]])):Object.fromEntries(HEADERS.map(k=>[k,'']));if(!['add','edit'].includes(obj.mode))throw Error('Invalid save mode.');if(!str(obj.actor).trim())throw Error('Enter your name.');if(str(obj.note).length>32000)throw Error('Daily note must be shorter than 32,000 characters.');if(str(obj.actor).length>100)throw Error('Enter a shorter name.');if(!iso(obj.activity_date)||obj.activity_date>today())throw Error('Select a valid activity date, not in the future.');if(obj.hours!==''&&obj.hours!=null&&(!Number.isFinite(Number(obj.hours))||Number(obj.hours)<0||Number(obj.hours)>24))throw Error('Hours must be between 0 and 24.');
    for(let k of EDIT){if(!(k in obj))continue;if(previous&&str(obj[k])===previous[k])continue;let v=str(obj[k]).trim();if(previous&&DATES.has(k)&&!v&&previous[k]&&!iso(previous[k]))continue;if(DATES.has(k)&&v&&v!==previous?.[k]&&!iso(v))throw Error('Invalid date: '+k);if(v.length>32767)throw Error('Value exceeds Excel cell limit: '+k);d[k]=v}
    if('assignments' in obj){let pairs=cleanPairs(obj.assignments,{strict:true});Object.assign(d,summaries(pairs));}
    if(!d['Ticket - Description']&&!d['Brief Description'])throw Error('Enter a ticket reference or brief description.');if(!previous&&!d['Created Date'])throw Error('Created date is required.');
    if(!previous||d['Created Date']!==previous['Created Date'])d['Created Month']=mon(d['Created Date']);if(!previous||d['Resolved Date']!==previous['Resolved Date'])d['Resolved Month']=mon(d['Resolved Date']);
    if(classify(d.Status)==='Done'&&(!previous||classify(previous.Status)!=='Done')&&!d['Resolved Date']){d['Resolved Date']=obj.activity_date;d['Resolved Month']=mon(obj.activity_date)}if(previous&&classify(previous.Status)==='Done'&&classify(d.Status)!=='Done'){d['Resolved Date']='';d['Resolved Month']=''}
    if(d['Created Date']&&d['Resolved Date']&&iso(d['Created Date'])&&d['Resolved Date']<d['Created Date'])throw Error('Resolved date cannot precede created date.');
    if(pending(d['Pending With'],d.Status)==='Client'&&(!previous||pending(previous['Pending With'],previous.Status)!=='Client')&&!d['Pending With Business Date'])d['Pending With Business Date']=obj.activity_date;
    if(pending(d['Pending With'],d.Status)!=='Client'&&(!previous||pending(previous['Pending With'],previous.Status)==='Client'))d['Pending With Business Date']='';
    d['Pending With Business Ageing']=pending(d['Pending With'],d.Status)==='Client'?age(d['Pending With Business Date']):'';d['Defferred Ageing (Days)']=classify(d.Status)==='Done'?'':age(d['Defferred Date']);return d}
  function choices(rows,events){
    const people=new Map();for(const r of rows)for(const p of r.assignments||legacyPairs(r))if(p.person&&!people.has(norm(p.person)))people.set(norm(p.person),p.person);
    for(const e of events)if(e.actor&&!people.has(norm(e.actor)))people.set(norm(e.actor),e.actor);
    const options={};for(const key of ['Type','Requested by','Status','Pending With'])options[key]=uniqueNames(rows.map(r=>str(r[key]).trim())).sort();
    options.Module=uniqueNames([...['ABAP','MM','FI','CO','SD','PS','PM','PP','QM','HCM','Fiori','Basis','Security','MDG','BW','Integration'],...rows.flatMap(r=>splitList(r.Module))]).sort((a,b)=>a.localeCompare(b));
    return {rows,events:[...events].reverse(),people:[...people.values()].sort((a,b)=>a.localeCompare(b)),options,today:today()};
  }
  // Batch independent requests into the same Office.js sync. For ordinary saves
  // history only needs its header, append position and empty destination cell.
  async function openSheets(ctx,{write=false,assign=false}={}){
    const ws=ctx.workbook.worksheets;
    let s=ws.getItemOrNullObject('Tracker'),h=ws.getItemOrNullObject(HIST),a=ws.getItemOrNullObject(ASSIGN);
    for(const x of [s,h,a])x.load('isNullObject');
    await ctx.sync();
    if(s.isNullObject)throw Error('No Tracker worksheet found. Open Activity_Tracker.xlsx.');
    function create(name,headers){let x=ws.add(name),r=x.getRangeByIndexes(0,0,1,headers.length);r.values=[headers];r.format.font.bold=true;r.format.fill.color='#17365D';r.format.font.color='#FFFFFF';return x}
    h=h.isNullObject?(write?create(HIST,HH):null):h;
    a=a.isNullObject?(write&&assign?create(ASSIGN,AH):null):a;
    return {s,h,a};
  }
  function usedInfo(s){if(!s)return null;let u=s.getUsedRangeOrNullObject(true);u.load('isNullObject,rowIndex,rowCount');return u}
  function lengthOf(u){if(!u)return 0;let n=u.isNullObject?1:Math.max(1,u.rowIndex+u.rowCount);if(n>25000)throw Error('Workbook exceeds the 25,000-row safety limit for this add-in.');return n}
  function loadRange(s,row,col,n,m,props='values'){let r=s.getRangeByIndexes(row,col,n,m);r.load(props);return r}
  async function snapshots(ctx,{write=false,assign=false,fullHistory=false}={}){
    let {s,h,a}=await openSheets(ctx,{write,assign});
    const su=usedInfo(s),hu=usedInfo(h),au=usedInfo(a);
    await ctx.sync();
    const sl=lengthOf(su),hl=lengthOf(hu),al=lengthOf(au),
      sr=loadRange(s,0,0,sl,HEADERS.length),
      hr=h?loadRange(h,0,0,fullHistory?hl:1,HH.length):null,
      ar=a?loadRange(a,0,0,al,AH.length):null;
    await ctx.sync();
    if(hr)validateHeader(hr.values,HH,HIST);
    return {s,h,a,sl,hl,al,v:sr.values,hv:hr?.values||null,av:ar?.values||null};
  }
  function assignmentRecords(values){
    if(!values)return new Map();
    validateHeader(values,AH,ASSIGN);let map=new Map();
    values.slice(1).forEach((raw,i)=>{let id=str(raw[0]);if(!id)return;if(map.has(id))throw Error('Duplicate Entry ID in Ticket Assignments: '+id+'. Correct the duplicate before using the add-in.');map.set(id,{raw,idx:i+1})});return map;
  }
  async function read(){return Excel.run(async ctx=>{
    const {v,av,hv}=await snapshots(ctx,{fullHistory:true}),am=assignmentRecords(av);
    const rows=entriesFrom(v).map(x=>withAssignments(x.row,am.get(x.row['Entry ID'])?.raw)),events=hv?hv.slice(1).filter(x=>x[0]).map(mapEvent):[];
    return choices(rows,events);
  })}
  let busy=false;
  const emptyRow=r=>r.every(x=>x===''||x===null);
  async function save(obj){
    if(busy)throw Error('Wait for the current save to finish.');
    busy=true;let savedId='',warnings=[];
    try{return await Excel.run(async ctx=>{
      const hasPairs=Object.prototype.hasOwnProperty.call(obj,'assignments'),pairs=hasPairs?cleanPairs(obj.assignments,{strict:true}):null;
      if(hasPairs&&JSON.stringify(pairs).length>32000)throw Error('Assignment details exceed the Excel cell limit.');
      const {s,h,a,sl,hl,al,v,av}=await snapshots(ctx,{write:true,assign:hasPairs});
      const items=entriesFrom(v),am=assignmentRecords(av),found=obj.mode==='edit'?items.find(x=>x.row['Entry ID']===obj['Entry ID']):null;
      if(obj.mode==='edit'&&!found)throw Error('Entry not found. Reload the tracker.');
      if(found&&found.row.revision!==obj.revision)throw Error('This entry changed in Excel. Refresh and reload before saving.');
      const id=found?found.row['Entry ID']:nextEntryId(items),record=am.get(id),previous=found?withAssignments(found.row,record?.raw):null;
      if(previous&&previous.assignment_revision!==(obj.assignment_revision||''))throw Error('Assignments changed in Excel. Refresh and reload before saving.');
      if(!found&&record)throw Error('A conflicting Ticket Assignments entry already exists. Refresh and review Entry IDs.');
      const d=updated(obj,previous);d['Entry ID']=id;
      const changes={};for(const k of HEADERS)if(str(d[k])!==str(previous?.[k]))changes[k]=[previous?.[k]??'',d[k]];
      if(hasPairs&&pairText(previous?.assignments||[])!==pairText(pairs))changes['Module / Consultant Assignments']=[pairText(previous?.assignments||[]),pairText(pairs)];
      const idx=found?found.idx:sl,cell=loadRange(s,idx,0,1,HEADERS.length,found?'values,formulas':'values'),
        next=loadRange(h,hl,0,1,HH.length),
        assignmentCell=(hasPairs||record)?loadRange(a,record?record.idx:al,0,1,AH.length):null;
      // Check target cells together immediately before writing.
      await ctx.sync();
      if(found?JSON.stringify(cell.values[0])!==obj.revision:!emptyRow(cell.values[0]))throw Error(found?'The row changed during editing. Reload it.':'Another user added a row. Refresh and retry.');
      if(assignmentCell&&(record?JSON.stringify(assignmentCell.values[0])!==JSON.stringify(record.raw):!emptyRow(assignmentCell.values[0])))throw Error('Assignment details changed. Refresh and reload before saving.');
      if(!emptyRow(next.values[0]))throw Error('Another user added an activity log. Refresh and retry.');
      if(found){
        for(const k of HEADERS){if(!(k in changes))continue;let i=HEADERS.indexOf(k);if(!EDIT.includes(k)&&typeof cell.formulas[0][i]==='string'&&cell.formulas[0][i].startsWith('='))continue;s.getCell(idx,i).values=[[safe(d[k])]]}
      }else{
        if(sl>1)cell.copyFrom(s.getRangeByIndexes(sl-1,0,1,HEADERS.length),'Formats');
        cell.values=[HEADERS.map(k=>safe(d[k]))];
      }
      await ctx.sync();savedId=id;
      // Verify the written row and recheck both side destinations in parallel.
      const post=loadRange(s,idx,0,1,HEADERS.length),postHistory=loadRange(h,hl,0,1,HH.length),
        postAssignment=assignmentCell?loadRange(a,record?record.idx:al,0,1,AH.length):null,
        trackerUsed=found?null:usedInfo(s);
      await ctx.sync();
      if(str(post.values[0][0])!==id)return {ok:true,id,warning:'Tracker saved, but its row could not be verified. Check the workbook before retrying.'};
      // For newly allocated numeric IDs ensure uniqueness before linking history.
      if(!found){
        const ids=loadRange(s,0,0,lengthOf(trackerUsed),1);await ctx.sync();
        if(ids.values.filter(r=>str(r[0])===id).length!==1||str(post.values[0][5])!==str(d['Ticket - Description'])||str(post.values[0][6])!==str(d['Brief Description']))
          return {ok:true,id,warning:'New entry could not be verified. Check for a conflicting ID before logging effort or retrying.'};
      }
      let savedAssignment=record?.raw,assignmentWrite=false,historyWrite=false,event=null;
      if(hasPairs){
        if(record?JSON.stringify(postAssignment.values[0])!==JSON.stringify(record.raw):!emptyRow(postAssignment.values[0])){
          warnings.push('Tracker saved, but assignment details changed concurrently. Reload and review the assignments.');
        }else{
          postAssignment.values=[[id,safe(pairText(pairs)),JSON.stringify(pairs),new Date().toISOString()]];
          postAssignment.load('values');assignmentWrite=true;
        }
      }else if(postAssignment){
        savedAssignment=postAssignment.values[0];
      }
      if(!emptyRow(postHistory.values[0]))warnings.push('Tracker saved, but another user occupied the activity history row. Verify the history before retrying or manually recording effort.');
      else{
        let changeJson=JSON.stringify(changes);
        if(changeJson.length>32000)changeJson=JSON.stringify({Notice:['','Change detail too long to store in one Excel cell. Current values preserved.']});
        postHistory.values=[[ident('LOG'),id,obj.activity_date,new Date().toISOString(),safe(str(obj.actor).trim()),obj.mode,safe(str(obj.note).trim()),obj.hours===''||obj.hours==null?'':Number(obj.hours),safe(d['Assigned To']),safe(d.Status),safe(d['Pending With']),changeJson]];
        postHistory.load('values');historyWrite=true;
      }
      if(assignmentWrite||historyWrite){
        try{
          // Separate from the Tracker commit: the workbook may have partial writes
          // if Excel fails this batch, so never automatically retry a write.
          await ctx.sync();
          if(assignmentWrite)savedAssignment=postAssignment.values[0];
          if(historyWrite)event=mapEvent(postHistory.values[0]);
        }catch(e){return {ok:true,id,warning:'Tracker saved, but assignment or history save could not be confirmed. Refresh and inspect both worksheets before retrying.'}}
      }
      // Return confirmed values (including Excel's coercion/formulas) so the UI can
      // update instantly after the write without a second full workbook read.
      return {ok:true,id,warning:warnings.join(' '),row:withAssignments(mapRow(post.values[0]),savedAssignment),event};
    })}catch(e){if(savedId)return {ok:true,id:savedId,warning:'Tracker update saved; a subsequent operation failed. Refresh and verify assignments and history.'};throw e}finally{busy=false}
  }
  return {read,save,HEADERS,HH,updated,mapRow,entriesFrom,choices,mon,dateText,classify,pending,AH,assignmentRecords,cleanPairs,summaries,legacyPairs,withAssignments,assigned,modulesFor,pairText,nextEntryId,effortReport,validHours,mapEvent};
})();
if(typeof module!=='undefined')module.exports=TrackerStore;
