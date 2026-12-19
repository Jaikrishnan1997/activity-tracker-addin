'use strict';
/* Excel add-in store. The opened workbook is the only data source. */
const TrackerStore = (() => {
  const HEADERS=['Entry ID','Created Date','Created Month','Type','Module','Ticket Number','Ticket Description','Brief Description','Requested by','Assigned To','Pending With','Status','Pending With Business Date','Pending With Business Ageing','Deferred Date','Deferred Ageing (Days)','Resolved Date','Resolved Month','Project','Ageing (Days)'];
  const DH=['Type','Module','Requested by','Assigned To','Status','Pending With','Project'];
  const TYPES=['Request','Incident','Change Request'];
  const NOTICE='Legacy tracker opened read-only. Open the migrated V7 workbook to save tickets and activity.';
  function ticketKey(value){
    const key=str(value).trim().toUpperCase();
    return key.replace(/^([A-Z]+)[ #-]+([0-9]+)$/,'$1$2');
  }
  const LEGACY=['Entry ID','Created Date','Created Month','Type','Module','Ticket - Description','Brief Description','Requested by','Assigned To','Comments / Progress','Pending With','Status','Pending With Business Date','Pending With Business Ageing','Defferred Justification','Defferred Date','Defferred Ageing (Days)','Resolved Date','Resolved Month'];
  const DATES=new Set(['Created Date','Pending With Business Date','Deferred Date','Resolved Date']);
  const MONTHS=new Set(['Created Month','Resolved Month']);
  const EDIT=HEADERS.filter(k=>!['Entry ID','Created Month','Resolved Month','Pending With Business Ageing','Deferred Ageing (Days)','Ageing (Days)'].includes(k));
  const HIST='Activity History', HH=['Log ID','Entry ID','Activity Date','Saved At','Updated By','Action','Daily Note','Effort Hours','Assigned To','Status','Pending With','Changed Fields'];
  const LIFE='Ticket Lifecycle', LH=['Source Entry ID','Action','Keep Entry ID','Recorded At','Recorded By','Reason','Source assignments JSON','History rows at removal',...HEADERS.map(k=>'Original '+k)];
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
  function entriesFrom(v){
    validateHeader(v,HEADERS,'Tracker');
    const seen=new Set(),out=[];
    for(let i=1;i<v.length;i++){
      const r=v[i];let has=false;
      for(let c=0;c<r.length;c++)if(r[c]!==''&&r[c]!==null){has=true;break}
      if(!has)continue;
      const row=mapRow(r),id=row['Entry ID'];
      if(!id)throw Error(`Row ${i+1} has no Entry ID. Assign a unique ID before using the add-in.`);
      if(seen.has(id))throw Error(`Duplicate Entry ID ${id}; correct it in Excel.`);
      seen.add(id);out.push({raw:r,idx:i,row});
    }
    return out;
  }
  function updated(obj,previous,correction=false){let d=previous?Object.fromEntries(HEADERS.map(k=>[k,previous[k]])):Object.fromEntries(HEADERS.map(k=>[k,'']));if(!['add','edit'].includes(obj.mode))throw Error('Invalid save mode.');if(!str(obj.actor).trim())throw Error('Enter your name.');if(str(obj.note).length>32000)throw Error('Daily note must be shorter than 32,000 characters.');if(str(obj.actor).length>100)throw Error('Enter a shorter name.');if(!iso(obj.activity_date)||obj.activity_date>today())throw Error('Select a valid activity date, not in the future.');if(obj.hours!==''&&obj.hours!=null&&(!Number.isFinite(Number(obj.hours))||Number(obj.hours)<0||Number(obj.hours)>24))throw Error('Hours must be between 0 and 24.');
    if(obj.log_only===true){
      if(!previous||obj.mode!=='edit')throw Error('Select an existing ticket to log work.');
      return d;
    }
    for(let k of EDIT){if(!(k in obj))continue;if(previous&&str(obj[k])===previous[k])continue;let v=str(obj[k]).trim();if(!correction&&previous&&DATES.has(k)&&!v&&previous[k]&&!iso(previous[k]))continue;if(DATES.has(k)&&v&&v!==previous?.[k]&&!iso(v))throw Error('Invalid date: '+k);if(v.length>32767)throw Error('Value exceeds Excel cell limit: '+k);d[k]=v}
    if('assignments' in obj){let pairs=cleanPairs(obj.assignments,{strict:true});Object.assign(d,summaries(pairs));}
    const workflowOnly=previous&&obj.mode==='edit'&&!('assignments' in obj)&&
      !EDIT.some(k=>k!=='Status'&&k!=='Pending With'&&k in obj);
    // Corrections can repair one imported field without requiring all other legacy fields.
    const validate=k=>!workflowOnly&&(!correction||!previous||d[k]!==previous[k]);
    if(validate('Ticket Number')&&!ticketKey(d['Ticket Number']))throw Error('Enter a ticket number.');
    if(validate('Ticket Description')&&!str(d['Ticket Description']).trim())throw Error('Enter a ticket description.');
    if(validate('Type')&&(d.Type||correction)&&!TYPES.includes(d.Type))throw Error('Select Request, Incident or Change Request.');
    if((!previous||correction&&validate('Created Date'))&&!d['Created Date'])throw Error('Created date is required.');
    if(!previous||d['Created Date']!==previous['Created Date'])d['Created Month']=mon(d['Created Date']);if(!previous||d['Resolved Date']!==previous['Resolved Date'])d['Resolved Month']=mon(d['Resolved Date']);
    if(classify(d.Status)==='Done'&&(!previous||classify(previous.Status)!=='Done')&&!d['Resolved Date']){d['Resolved Date']=obj.activity_date;d['Resolved Month']=mon(obj.activity_date)}if(previous&&classify(previous.Status)==='Done'&&classify(d.Status)!=='Done'){d['Resolved Date']='';d['Resolved Month']=''}
    if((!correction||!previous||d['Created Date']!==previous['Created Date']||d['Resolved Date']!==previous['Resolved Date'])&&d['Created Date']&&d['Resolved Date']&&iso(d['Created Date'])&&d['Resolved Date']<d['Created Date'])throw Error('Resolved date cannot precede created date.');
    // Only active tickets may have a pending owner. Terminal statuses normalize
    // both owner and date; an unrelated daily effort-only save never changes metadata.
    if(classify(d.Status)==='Done'){d['Pending With']='-';d['Pending With Business Date']=''}
    else if(classify(d.Status)==='Unknown'&&(!previous||('Pending With' in obj&&d['Pending With']!==previous['Pending With'])||('Status' in obj&&d.Status!==previous.Status))){
      if('Pending With' in obj&&norm(d['Pending With'])&&!['-','not specified','unknown'].includes(norm(d['Pending With'])))throw Error('Select an open status before assigning a pending owner.');
      d['Pending With']='';d['Pending With Business Date']='';
    }
    if(pending(d['Pending With'],d.Status)==='Client'&&(!previous||pending(previous['Pending With'],previous.Status)!=='Client')&&!d['Pending With Business Date'])d['Pending With Business Date']=obj.activity_date;
    if(pending(d['Pending With'],d.Status)!=='Client'&&(!previous||pending(previous['Pending With'],previous.Status)==='Client'))d['Pending With Business Date']='';
    d['Pending With Business Ageing']=pending(d['Pending With'],d.Status)==='Client'?age(d['Pending With Business Date']):'';d['Deferred Ageing (Days)']=classify(d.Status)==='Done'?'':age(d['Deferred Date']);
    d['Ageing (Days)']=iso(d['Created Date'])?Math.max(0,(Date.parse(iso(d['Resolved Date'])?d['Resolved Date']:today())-Date.parse(d['Created Date']))/86400000):'';
    return d}
  function dropdowns(values){
    validateHeader(values,DH,'Dropdown Values');
    return Object.fromEntries(DH.map((k,i)=>[k,uniqueNames(values.slice(1).map(r=>str(r[i]).trim()).filter(Boolean))]));
  }
  function choices(rows,events,lists){
    const people=new Map();
    for(const r of rows)for(const p of r.assignments||legacyPairs(r))if(p.person&&!people.has(norm(p.person)))people.set(norm(p.person),p.person);
    for(const e of events)if(e.actor&&!people.has(norm(e.actor)))people.set(norm(e.actor),e.actor);
    const options={};
    for(const k of DH){
      if(lists?.[k]){options[k]=lists[k].slice();continue}
      const seen=new Map();
      if(k==='Module'||k==='Assigned To'){
        for(const r of rows)for(const part of splitList(r[k]))if(!seen.has(norm(part)))seen.set(norm(part),part);
      }else{
        for(const r of rows){const t=str(r[k]).trim();if(t&&!seen.has(norm(t)))seen.set(norm(t),t)}
      }
      options[k]=[...seen.values()].sort();
    }
    options.Type=TYPES.slice();
    for(const name of options['Assigned To'])if(!people.has(norm(name)))people.set(norm(name),name);
    return {rows,events:[...events].reverse(),people:[...people.values()].sort((a,b)=>a.localeCompare(b)),options,today:today()};
  }
  // Batch independent requests into the same Office.js sync. For ordinary saves
  // history only needs its header, append position and empty destination cell.
  async function openSheets(ctx,{write=false,allocate=false}={}){
    const ws=ctx.workbook.worksheets;
    let s=ws.getItemOrNullObject('Tracker'),h=ws.getItemOrNullObject(HIST),a=ws.getItemOrNullObject(ASSIGN);
    const migration=allocate?ws.getItemOrNullObject('Migration Map'):null,life=ws.getItemOrNullObject(LIFE);
    const lists=write?null:ws.getItemOrNullObject('Dropdown Values');

    for(const x of [s,h,a,lists,migration,life].filter(Boolean))x.load('isNullObject');
    await ctx.sync();
    if(s.isNullObject)throw Error('No Tracker worksheet found. Open Activity_Tracker.xlsx.');

    return {s,life:life.isNullObject?null:life,migration:migration&&!migration.isNullObject?migration:null,h:h.isNullObject?null:h,a:a.isNullObject?null:a,lists:lists&&!lists.isNullObject?lists:null};
  }
  function createSheet(ctx,name,headers){
    const sheet=ctx.workbook.worksheets.add(name),range=sheet.getRangeByIndexes(0,0,1,headers.length);
    range.values=[headers];range.format.font.bold=true;range.format.fill.color='#17365D';range.format.font.color='#FFFFFF';
    return sheet;
  }
  function usedInfo(s){if(!s)return null;let u=s.getUsedRangeOrNullObject(true);u.load('isNullObject,rowIndex,rowCount');return u}
  // Excel's own sheet limit is 1,048,576 rows. Above ~2 lakh rows a browser pane becomes the bottleneck.
  const ROW_LIMIT=300000;
  function lengthOf(u){if(!u)return 0;let n=u.isNullObject?1:Math.max(1,u.rowIndex+u.rowCount);if(n>ROW_LIMIT)throw Error('A worksheet exceeds '+ROW_LIMIT.toLocaleString('en-IN')+' rows. Archive closed tickets or old history to another workbook.');return n}
  function loadRange(s,row,col,n,m,props='values'){let r=s.getRangeByIndexes(row,col,n,m);r.load(props);return r}
  // Excel on the web limits each request/response to 5 MB. Large reads are split into
  // separate syncs of at most CELL_BUDGET cells; small reads share one sync. A payload
  // error halves the chunk and retries (reads only, never writes).
  const CELL_BUDGET=120000;
  const payloadError=e=>/payload|size.*limit|limit.*size/i.test(String(e?.code||'')+' '+String(e?.message||''));
  async function readMany(ctx,requests){
    const out={},small=[],large=[];
    for(const q of requests)if(q.sheet&&q.rows>0)(q.rows*q.cols<=CELL_BUDGET?small:large).push(q);
    let batch=[],cells=0;
    const flush=async()=>{
      if(!batch.length)return;
      const loads=batch.map(q=>[q,loadRange(q.sheet,q.row||0,q.col||0,q.rows,q.cols)]);batch=[];cells=0;
      try{await ctx.sync()}catch(e){if(!payloadError(e))throw e;for(const [q] of loads)large.push(q);return}
      for(const [q,r] of loads){if(Array.isArray(r.values))out[q.key]=r.values;else large.push(q)}
    };
    for(const q of small){if(cells+q.rows*q.cols>CELL_BUDGET)await flush();batch.push(q);cells+=q.rows*q.cols}
    await flush();
    for(const q of large){
      const values=[];let chunk=Math.max(1,Math.floor(CELL_BUDGET/q.cols)),done=0;
      while(done<q.rows){
        const n=Math.min(chunk,q.rows-done),r=loadRange(q.sheet,(q.row||0)+done,q.col||0,n,q.cols);
        try{await ctx.sync()}catch(e){if(chunk>1&&payloadError(e)){chunk=Math.ceil(chunk/2);continue}throw e}
        if(!Array.isArray(r.values)){if(chunk>1){chunk=Math.ceil(chunk/2);continue}throw Error('Excel returned no values for '+q.key+'.')}
        for(const row of r.values)values.push(row);
        done+=n;
      }
      out[q.key]=values;
    }
    return out;
  }
  // trackerKeys: saves need only Entry ID + Ticket Number for all rows (plus full
  // rows of the tickets being changed, see patchRows). 10x less data than a full read.
  async function snapshots(ctx,{write=false,allocate=false,fullHistory=false,trackerKeys=false,assignKeys=false}={}){
    let {s,h,a,lists,migration,life}=await openSheets(ctx,{write,allocate});
    const xu=usedInfo(life),mu=usedInfo(migration),lu=usedInfo(lists),su=usedInfo(s),hu=usedInfo(h),au=usedInfo(a);
    await ctx.sync();
    const sl=lengthOf(su),hl=lengthOf(hu),al=lengthOf(au),xl=lengthOf(xu),req=[];
    const add=(key,sheet,rows,cols,col=0)=>{if(sheet)req.push({key,sheet,rows,cols,col})};
    add('retired',migration,lengthOf(mu),1,1);
    if(allocate)add('historical',h,hl,1,1);
    add('lists',lists,lengthOf(lu),DH.length);
    if(trackerKeys){add('head',s,1,HEADERS.length);add('ids',s,sl,1,0);add('refs',s,sl,1,5)}
    else add('tracker',s,sl,HEADERS.length);
    add('history',h,fullHistory?hl:1,HH.length);
    if(assignKeys){add('ahead',a,1,AH.length);add('aids',a,al,1,0)}else add('assign',a,al,AH.length);
    add('life',life,xl,LH.length);
    const got=await readMany(ctx,req);
    if(got.history)validateHeader(got.history,HH,HIST);
    let v=got.tracker;
    if(trackerKeys){
      v=new Array(sl);v[0]=got.head[0];
      for(let i=1;i<sl;i++){const row=new Array(HEADERS.length).fill('');row[0]=got.ids[i][0];row[5]=got.refs[i][0];v[i]=row}
    }
    let av=got.assign||null;
    if(assignKeys&&got.ahead){av=new Array(al);av[0]=got.ahead[0];for(let i=1;i<al;i++)av[i]=[got.aids[i][0],'','',''];av.sparse=true}
    const reserved=[got.retired,got.historical].flatMap(values=>values?values.map(r=>str(r[0]).trim()):[]);
    return {s,h,a,life,sl,hl,al,xl,lv:got.life||null,reserved,dv:got.lists,v,hv:got.history||null,av};
  }
  // Replace key-only rows with the full Excel rows for the tickets being changed.
  async function patchRows(ctx,s,v,ids){
    const want=[];
    for(let i=1;i<v.length;i++)if(ids.has(str(v[i][0])))want.push(i);
    if(!want.length)return;
    const ranges=want.map(i=>loadRange(s,i,0,1,HEADERS.length));
    await ctx.sync();
    want.forEach((i,j)=>{v[i]=ranges[j].values[0]});
  }
  // Same for Ticket Assignments rows read with assignKeys.
  async function patchAssignments(ctx,a,av,ids){
    if(!a||!av?.sparse)return;
    const want=[];
    for(let i=1;i<av.length;i++)if(ids.has(str(av[i][0])))want.push(i);
    if(!want.length)return;
    const ranges=want.map(i=>loadRange(a,i,0,1,AH.length));
    await ctx.sync();
    want.forEach((i,j)=>{av[i]=ranges[j].values[0]});
  }
  async function readColumns(ctx,s,size,cols){
    const got=await readMany(ctx,cols.map(c=>({key:'c'+c,sheet:s,rows:size,cols:1,col:c})));
    return cols.map(c=>got['c'+c]);
  }
  // Cheap content fingerprint so periodic refreshes can skip re-rendering unchanged data.
  function fingerprint(parts){
    let h=2166136261>>>0,n=0;
    for(const part of parts){if(!part)continue;for(const row of part){for(const c of row){const t=typeof c==='string'?c:String(c);n+=t.length;for(let i=0;i<t.length;i+=7)h=Math.imul(h^t.charCodeAt(i),16777619)>>>0;h=Math.imul(h^t.length,16777619)>>>0}h=Math.imul(h^10,16777619)>>>0}}
    return h.toString(36)+':'+n.toString(36);
  }
  function assignmentRecords(values){
    if(!values)return new Map();
    validateHeader(values,AH,ASSIGN);let map=new Map();
    values.slice(1).forEach((raw,i)=>{let id=str(raw[0]);if(!id)return;if(map.has(id))throw Error('Duplicate Entry ID in Ticket Assignments: '+id+'. Correct the duplicate before using the add-in.');map.set(id,{raw,idx:i+1})});return map;
  }
  const isLegacy=v=>LEGACY.every((k,i)=>str(v[0]?.[i]).trim()===k);
  function legacyView(v){
    return [HEADERS,...v.slice(1).map(row=>HEADERS.map(k=>{
      const old=k==='Ticket Description'?'Ticket - Description':k.replace('Deferred','Defferred');
      return row[LEGACY.indexOf(old)]??'';
    }))];
  }
  function lifecycleRecords(values){
    const map=new Map();
    if(!values)return map;
    validateHeader(values,LH,LIFE);
    for(const raw of values.slice(1)){
      const id=str(raw[0]).trim();if(!id)continue;
      const action=str(raw[1]),target=str(raw[2]).trim();
      if(map.has(id)||!['Archive','Merge'].includes(action)||(action==='Merge')!==Boolean(target)||id===target)
        throw Error('Invalid or duplicate Ticket Lifecycle record for '+id+'. Review the lifecycle sheet before using the add-in.');
      map.set(id,{id,action,target,raw});
    }
    for(const id of map.keys())resolveLifecycle(id,map);
    return map;
  }
  function resolveLifecycle(id,map){
    const visited=new Set();
    while(map.has(id)){
      if(visited.has(id))throw Error('Circular ticket merge. Review Ticket Lifecycle.');
      visited.add(id);const entry=map.get(id);if(!entry.target)return id;id=entry.target;
    }
    return id;
  }
  const activeItems=(items,life)=>items.filter(x=>!life.has(x.row['Entry ID']));
  function duplicateTickets(rows){
    const first=new Map(),aliases=new Map(),refs=new Set(),conflicts=new Set();
    for(const row of rows){
      const key=ticketKey(row['Ticket Number']);
      if(!key)continue;
      if(first.has(key)){
        const primary=first.get(key);
        aliases.set(row['Entry ID'],primary['Entry ID']);refs.add(key);
        if(norm(primary.Status)!==norm(row.Status))conflicts.add(key);
        if(primary.assignments){
          const pairs=[...primary.assignments,...row.assignments];
          primary.assignments=[...new Map(pairs.map(p=>[JSON.stringify([norm(p.module),norm(p.person)]),p])).values()];
          Object.assign(primary,summaries(primary.assignments));
        }
      }else first.set(key,row);
    }
    const notice=refs.size?'Read-only. Duplicate ticket numbers in Tracker: '+[...refs].slice(0,10).join(', ')+'. '+(conflicts.size?'Conflicting statuses for '+[...conflicts].slice(0,10).join(', ')+'. ':'')+'Showing the first row with combined assignments and history. Use Manage entries to merge or archive the duplicate and refresh.':'';
    return {aliases,notice};
  }
  async function read(){return Excel.run(async ctx=>{
    const {v,av,hv,dv,lv}=await snapshots(ctx,{fullHistory:true}),stamp=fingerprint([v,av,hv,dv,lv,[[clientAliases().join(','),today()]]]),am=assignmentRecords(av),lifeMap=lifecycleRecords(lv);
    const readOnly=isLegacy(v);
    const rows=activeItems(entriesFrom(readOnly?legacyView(v):v),lifeMap).map(x=>{const rec=am.get(x.row['Entry ID']),r=withAssignments(x.row,rec?.raw);r.sheet_row=x.idx;r.assignment_row=rec?rec.idx:null;return r}),events=[];
    // sheet_row lets later saves read only the rows they change (verified before writing).
    if(hv)for(let i=1;i<hv.length;i++)if(hv[i][0]&&!isDeleted(hv[i])){const e=mapEvent(hv[i]);e.sheet_row=i;events.push(e)}
    // Preserve each physical record and its own revision for the maintenance panel.
    // duplicateTickets() only mutates rows when a ticket number repeats, so the
    // memory-heavy copy is made only in that (read-only) case.
    const keys=new Set();let repeats=false;
    for(const r of rows){const k=ticketKey(r['Ticket Number']);if(!k)continue;if(keys.has(k)){repeats=true;break}keys.add(k)}
    const maintenanceRows=repeats?rows.map(r=>({...r,assignments:r.assignments.map(p=>({...p}))})):rows;
    for(const event of events){
      const old=event.entry_id,next=resolveLifecycle(old,lifeMap);
      if(next!==old){event.original_entry_id=old;event.entry_id=next}
    }
    const counts=new Map();for(const e of events)counts.set(e.entry_id,(counts.get(e.entry_id)||0)+1);
    for(const r of maintenanceRows)r.history_count=counts.get(r['Entry ID'])||0;
    const {aliases,notice}=duplicateTickets(rows);
    const visible=rows.filter(row=>!aliases.has(row['Entry ID']));
    for(const event of events)if(aliases.has(event.entry_id)){
      event.original_entry_id=event.original_entry_id||event.entry_id;
      event.entry_id=aliases.get(event.entry_id);
    }
    const parsedLists=!readOnly&&dv?dropdowns(dv):null;
    const dropdownRevision=dv?fingerprint([dv]):'missing';
    return {...choices(visible,events,parsedLists),dropdownLists:parsedLists,dropdownRevision,dropdownMissing:!dv,fingerprint:stamp,readOnly:readOnly||!!notice,maintenanceRows,maintenanceAllowed:!readOnly,archiveCount:lifeMap.size,
      notice:notice||(readOnly?NOTICE:!dv?'Dropdown Values sheet missing. Showing existing tracker values.':'')};
  })}
  let busy=false;
  const emptyRow=r=>r.every(x=>x===''||x===null);
  function excelValue(k,v){
    return DATES.has(k)&&iso(v)?Date.parse(v)/86400000+25569:safe(v);
  }
  function newRowFormulas(n){
    const done=`L${n}="Completed",L${n}="Closed",L${n}="Resolved"`;
    const month=c=>`=IF(${c}${n}="","",TEXT(${c}${n},"mmm-yy"))`;
    const ageing=c=>`=IF(OR(${c}${n}="",${done}),"",MAX(0,TODAY()-${c}${n}))`;
    return {2:month('B'),13:ageing('M'),15:ageing('O'),17:month('Q'),
      19:`=IF(OR(B${n}="",L${n}="",L${n}="Unknown",L${n}="-",L${n}="Not specified"),"",IF(OR(${done}),IF(Q${n}="","",MAX(0,Q${n}-B${n})),MAX(0,TODAY()-B${n})))`};
  }
  async function save(obj){
    if(busy)throw Error('Wait for the current save to finish.');
    busy=true;let savedId='',warnings=[];
    try{return await Excel.run(async ctx=>{
      const hasPairs=obj.log_only!==true&&Object.prototype.hasOwnProperty.call(obj,'assignments'),pairs=hasPairs?cleanPairs(obj.assignments,{strict:true}):null;
      if(hasPairs&&JSON.stringify(pairs).length>32000)throw Error('Assignment details exceed the Excel cell limit.');
      if(obj.mode==='edit'&&obj.log_only===true&&Number.isInteger(obj.sheet_row)){const quick=await quickLog(ctx,obj);if(quick)return quick}
      let {s,h,a,sl,hl,al,v,av,reserved,life,lv,xl}=await snapshots(ctx,{write:true,allocate:obj.mode==='add',trackerKeys:true,assignKeys:true});
      if(isLegacy(v))throw Error(NOTICE);
      if(obj.mode==='edit'){const ids=new Set([str(obj['Entry ID'])]);await patchRows(ctx,s,v,ids);await patchAssignments(ctx,a,av,ids)}
      const allItems=entriesFrom(v),lifeMap=lifecycleRecords(lv),items=activeItems(allItems,lifeMap),am=assignmentRecords(av),found=obj.mode==='edit'?items.find(x=>x.row['Entry ID']===obj['Entry ID']):null;
      const duplicate=duplicateTickets(items.map(x=>x.row));
      if(duplicate.notice)throw Error(duplicate.notice);
      if(obj.mode==='edit'&&!found)throw Error('Entry not found. Reload the tracker.');
      if(found&&obj.log_only!==true&&found.row.revision!==obj.revision)throw Error('This entry changed in Excel. Refresh and reload before saving.');
      const id=found?found.row['Entry ID']:nextEntryId([...allItems,...reserved,...am.keys(),...lifeMap.keys()]),record=am.get(id),previous=found?withAssignments(found.row,record?.raw):null;
      if(previous&&obj.log_only!==true&&previous.assignment_revision!==(obj.assignment_revision||''))throw Error('Assignments changed in Excel. Refresh and reload before saving.');
      if(!found&&record)throw Error('A conflicting Ticket Assignments entry already exists. Refresh and review Entry IDs.');
      const d=updated(obj,previous);d['Entry ID']=id;
      const key=ticketKey(d['Ticket Number']);
      if(key&&key!==ticketKey(previous?.['Ticket Number'])){const existing=items.find(x=>ticketKey(x.row['Ticket Number'])===key);if(existing)throw Error('Ticket '+d['Ticket Number']+' already exists on '+existing.row['Entry ID']+'. Open that ticket and log your own effort. To consolidate an existing row, use Manage entries.');}
      const changes={};for(const k of HEADERS)if(str(d[k])!==str(previous?.[k]))changes[k]=[previous?.[k]??'',d[k]];
      if(hasPairs&&pairText(previous?.assignments||[])!==pairText(pairs))changes['Module / Consultant Assignments']=[pairText(previous?.assignments||[]),pairText(pairs)];
      if(!h){h=createSheet(ctx,HIST,HH);hl=1}
      if(hasPairs&&!a){a=createSheet(ctx,ASSIGN,AH);al=1}
      const idx=found?found.idx:sl,cell=loadRange(s,idx,0,1,HEADERS.length,found?'values,formulas':'values'),
        next=loadRange(h,hl,0,1,HH.length),
        assignmentCell=(hasPairs||record)?loadRange(a,record?record.idx:al,0,1,AH.length):null,
        lifeCheck=life?usedInfo(life):null;
      // Check target cells together immediately before writing.
      await ctx.sync();
      if(lifeCheck&&lengthOf(lifeCheck)!==xl)throw Error('Ticket lifecycle changed. Refresh before saving.');
      if(found?JSON.stringify(cell.values[0])!==(obj.log_only===true?found.row.revision:obj.revision):!emptyRow(cell.values[0]))throw Error(found?'The row changed during editing. Reload it.':'Another user added a row. Refresh and retry.');
      if(assignmentCell&&(record?JSON.stringify(assignmentCell.values[0])!==JSON.stringify(record.raw):!emptyRow(assignmentCell.values[0])))throw Error('Assignment details changed. Refresh and reload before saving.');
      if(!emptyRow(next.values[0]))throw Error('Another user added an activity log. Refresh and retry.');
      // A daily-work-only update never writes the Tracker or assignment sheets.
      // The current row and destination have already been verified in this sync.
      if(obj.log_only===true){
        const logId=ident('LOG');
        next.values=[[logId,id,obj.activity_date,new Date().toISOString(),safe(str(obj.actor).trim()),'edit',safe(str(obj.note).trim()),obj.hours===''||obj.hours==null?'':Number(obj.hours),safe(d['Assigned To']),safe(d.Status),safe(d['Pending With']),'{}']];
        next.load('values');
        try{
          await ctx.sync();
          if(str(next.values[0][0])!==logId)return {ok:true,id,warning:'Daily log could not be confirmed. Check Activity History before retrying.'};
          return {ok:true,id,warning:'',row:placed(withAssignments(mapRow(cell.values[0]),assignmentCell?.values[0]),idx,record?record.idx:null),event:placed(mapEvent(next.values[0]),hl)};
        }catch(e){return {ok:true,id,warning:'Daily log save could not be confirmed. Check Activity History before retrying.'}}
      }
      if(found){
        for(const k of HEADERS){if(!(k in changes))continue;let i=HEADERS.indexOf(k);if(!EDIT.includes(k)&&typeof cell.formulas[0][i]==='string'&&cell.formulas[0][i].startsWith('='))continue;const target=s.getCell(idx,i);if(k==='Ticket Number')target.numberFormat=[['@']];target.values=[[excelValue(k,d[k])]]}
      }else{
        if(sl>1)cell.copyFrom(s.getRangeByIndexes(sl-1,0,1,HEADERS.length),'Formats');
        s.getCell(idx,5).numberFormat=[['@']];
        cell.values=[HEADERS.map(k=>excelValue(k,d[k]))];
        for(const k of DATES)s.getCell(idx,HEADERS.indexOf(k)).numberFormat=[['dd-mmm-yyyy']];
        for(const [col,formula] of Object.entries(newRowFormulas(idx+1)))s.getCell(idx,Number(col)).formulas=[[formula]];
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
        const [idv,refv]=await readColumns(ctx,s,lengthOf(trackerUsed),[0,5]),ids={values:idv},refs={values:refv};
        if(refs.values.slice(1).filter((r,i)=>!lifeMap.has(str(ids.values[i+1][0]))&&ticketKey(r[0])===key).length!==1)
          return {ok:true,id,warning:'Ticket number changed or duplicated during save. Check Tracker before retrying. No assignments or history were written.'};
        if(ids.values.filter(r=>str(r[0])===id).length!==1||str(post.values[0][5])!==str(d['Ticket Number'])||str(post.values[0][6])!==str(d['Ticket Description']))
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
      return {ok:true,id,warning:warnings.join(' '),row:placed(withAssignments(mapRow(post.values[0]),savedAssignment),idx,savedAssignment&&str(savedAssignment[0])===id?(record?record.idx:al):null),event:event&&placed(event,hl)};
    })}catch(e){if(savedId)return {ok:true,id:savedId,warning:'Tracker update saved; a subsequent operation failed. Refresh and verify assignments and history.'};throw e}finally{busy=false}
  }
  // Fast Entry edits ticket master data and may log effort hours per ticket for the
  // person saving. Hours become Activity History rows (same 12 columns as daily logs);
  // the Tracker and Ticket Assignments layouts are unchanged.
  const BATCH_LIMIT=200;
  const META=new Set(['mode','entry_id','revision','assignment_revision','hours']);
  function batchHours(value){
    const t=str(value).trim();if(t==='')return null;
    const n=Number(t);
    if(!/^\d+(\.\d{1,2})?$/.test(t)||!Number.isFinite(n)||n<=0||n>24)throw Error('Effort hours must be a number above 0 and up to 24 (max 2 decimals).');
    return n;
  }
  const placed=(o,row,assignmentRow)=>{if(o){o.sheet_row=row;if(assignmentRow!==undefined)o.assignment_row=assignmentRow}return o};
  // Daily log for a ticket whose sheet row the pane already knows: verify that row and
  // append one history row. 4 small syncs, no column scans, whatever the workbook size.
  async function quickLog(ctx,obj){
    const ws=ctx.workbook.worksheets,s=ws.getItemOrNullObject('Tracker'),h=ws.getItemOrNullObject(HIST),a=ws.getItemOrNullObject(ASSIGN),life=ws.getItemOrNullObject(LIFE);
    for(const x of [s,h,a,life])x.load('isNullObject');
    await ctx.sync();
    if(s.isNullObject||h.isNullObject)return null;
    const id=str(obj['Entry ID']),cell=loadRange(s,obj.sheet_row,0,1,HEADERS.length),head=loadRange(s,0,0,1,HEADERS.length),hu=usedInfo(h),hh=loadRange(h,0,0,1,HH.length);
    const side=!a.isNullObject&&Number.isInteger(obj.assignment_row)?loadRange(a,obj.assignment_row,0,1,AH.length):null;
    const lu=life.isNullObject?null:life.getUsedRangeOrNullObject(true);if(lu)lu.load('isNullObject,values');
    await ctx.sync();
    if(isLegacy(head.values)||str(cell.values[0][0])!==id||JSON.stringify(cell.values[0])!==obj.revision)return null;
    if(lu&&!lu.isNullObject&&lu.values.some(r=>str(r[0]).trim()===id))return null;
    validateHeader(hh.values,HH,HIST);
    const record=side&&str(side.values[0][0])===id?side.values[0]:null;
    if(!record&&obj.assignment_revision)return null;
    const previous=withAssignments(mapRow(cell.values[0]),record);
    const d=updated(obj,previous),hl=lengthOf(hu),next=loadRange(h,hl,0,1,HH.length);
    await ctx.sync();
    if(!emptyRow(next.values[0]))throw Error('Another user added an activity log. Refresh and retry.');
    const logId=ident('LOG');
    next.values=[[logId,id,obj.activity_date,new Date().toISOString(),safe(str(obj.actor).trim()),'edit',safe(str(obj.note).trim()),obj.hours===''||obj.hours==null?'':Number(obj.hours),safe(d['Assigned To']),safe(d.Status),safe(d['Pending With']),'{}']];
    next.load('values');
    try{await ctx.sync()}catch(e){return {ok:true,id,warning:'Daily log save could not be confirmed. Check Activity History before retrying.'}}
    if(str(next.values[0][0])!==logId)return {ok:true,id,warning:'Daily log could not be confirmed. Check Activity History before retrying.'};
    return {ok:true,id,warning:'',row:placed(previous,obj.sheet_row,record?obj.assignment_row:null),event:placed(mapEvent(next.values[0]),hl)};
  }
  // Correct or add a person's own effort entries for one ticket (Fast Entry / Add-update
  // "Daily hours" editor). Existing Activity History rows keep their columns; the hours
  // (and note) cells change and the row's Changed Fields JSON records the old value.
  const EFFORT_LIMIT=100;
  // Deleted effort entries stay in Activity History (audit) with Action "deleted" and no hours.
  const DELETED='deleted';
  const isDeleted=row=>norm(row?.[5])===DELETED;
  // An entry that recorded ticket field changes is part of the ticket's audit trail.
  function ticketChangeKeys(json){let c={};try{c=JSON.parse(json||'{}')||{}}catch{return ['?']}return Object.keys(c).filter(k=>!['Effort Hours','Deleted','Notice'].includes(k))}
  function effortValue(v,{allowZero=true}={}){
    const t=str(v).trim();if(t==='')return '';
    const n=Number(t);
    if(!/^\d+(\.\d{1,2})?$/.test(t)||!Number.isFinite(n)||n<0||n>24||(!allowZero&&n===0))throw Error('Hours must be between 0 and 24 (max 2 decimals).');
    return n;
  }
  async function saveEffort({actor,entry_id,sheet_row,updates=[],adds=[],deletes=[]}={}){
    if(busy)throw Error('Wait for the current save to finish.');
    actor=str(actor).trim();entry_id=str(entry_id).trim();
    if(!actor||actor.length>100)throw Error('Enter your name before changing effort.');
    if(!entry_id)throw Error('Select a ticket.');
    if(!Array.isArray(updates)||!Array.isArray(adds)||!Array.isArray(deletes)||updates.length+adds.length+deletes.length===0)throw Error('No effort changes to save.');
    if(updates.length+adds.length+deletes.length>EFFORT_LIMIT)throw Error('Save up to '+EFFORT_LIMIT+' effort changes at a time.');
    const t=today();
    const dels=deletes.map(u=>{
      if(!u||!str(u.log_id))throw Error('Invalid effort entry.');
      return {log_id:str(u.log_id),source:str(u.original_entry_id||''),row:Number.isInteger(u.sheet_row)?u.sheet_row:null,old_hours:u.old_hours===''||u.old_hours==null?'':Number(u.old_hours),old_note:u.old_note==null?null:str(u.old_note),remove:true};
    });
    const ups=updates.map((u,i)=>{
      if(!u||!str(u.log_id))throw Error('Invalid effort entry.');
      const hours=effortValue(u.hours);
      if(str(u.note).length>32000)throw Error('Note is too long.');
      return {log_id:str(u.log_id),source:str(u.original_entry_id||''),row:Number.isInteger(u.sheet_row)?u.sheet_row:null,hours,note:u.note==null?null:str(u.note).trim(),old_hours:u.old_hours===''||u.old_hours==null?'':Number(u.old_hours),old_note:u.old_note==null?null:str(u.old_note)};
    });
    if(new Set([...ups,...dels].map(u=>u.log_id)).size!==ups.length+dels.length)throw Error('An effort entry appears more than once.');
    ups.push(...dels);
    const news=adds.map(x=>{
      const hours=effortValue(x?.hours,{allowZero:false});
      if(hours==='')throw Error('Enter hours for each new entry.');
      const date=str(x.activity_date);
      if(!iso(date)||date>t)throw Error('Select a valid date for each new entry, not in the future.');
      if(str(x.note).length>32000)throw Error('Note is too long.');
      return {hours,date,note:str(x.note).trim()};
    });
    busy=true;let writing=false;
    try{return await Excel.run(async ctx=>{
      const ws=ctx.workbook.worksheets,s=ws.getItemOrNullObject('Tracker'),h=ws.getItemOrNullObject(HIST);
      s.load('isNullObject');h.load('isNullObject');
      await ctx.sync();
      if(s.isNullObject)throw Error('No Tracker worksheet found.');
      if(h.isNullObject&&ups.length)throw Error('Activity History sheet not found. Refresh.');
      const hu=h.isNullObject?null:usedInfo(h),hh=h.isNullObject?null:loadRange(h,0,0,1,HH.length);
      let ticket=Number.isInteger(sheet_row)?loadRange(s,sheet_row,0,1,HEADERS.length):null;
      for(const u of ups)u.range=u.row?loadRange(h,u.row,0,1,HH.length):null;
      await ctx.sync();
      if(hh)validateHeader(hh.values,HH,HIST);
      const hl=hu?lengthOf(hu):1;
      // Fall back to a key scan when a row hint is missing or stale (rows sorted / inserted).
      if(!ticket||str(ticket.values[0][0])!==entry_id){
        const su=usedInfo(s);await ctx.sync();
        const [ids]=await readColumns(ctx,s,lengthOf(su),[0]);
        const at=ids.findIndex((r,i)=>i>0&&str(r[0])===entry_id);
        if(at<1)throw Error('Ticket '+entry_id+' not found. Refresh.');
        ticket=loadRange(s,at,0,1,HEADERS.length);await ctx.sync();
      }
      const stale=ups.filter(u=>!u.range||str(u.range.values[0][0])!==u.log_id);
      if(stale.length){
        const [ids]=await readColumns(ctx,h,hl,[0]);
        const where=new Map();ids.forEach((r,i)=>{if(i>0)where.set(str(r[0]),i)});
        for(const u of stale){const i=where.get(u.log_id);if(!i)throw Error('Effort entry '+u.log_id+' no longer exists. Refresh.');u.row=i;u.range=loadRange(h,i,0,1,HH.length)}
        await ctx.sync();
      }
      for(const u of ups){
        const raw=u.range.values[0];
        if(norm(raw[4])!==norm(actor))throw Error('You can change only your own effort entries.');
        if(str(raw[1])!==entry_id&&str(raw[1])!==u.source)throw Error('Effort entry '+u.log_id+' belongs to another ticket. Refresh.');
        const cur=raw[7]===''||raw[7]==null?'':Number(raw[7]);
        if(isDeleted(raw))throw Error('An effort entry was already deleted. Refresh.');
        if(cur!==u.old_hours||(u.old_note!=null&&str(raw[6])!==u.old_note))throw Error('An effort entry was changed by someone else. Refresh and try again.');
        if(u.remove&&ticketChangeKeys(raw[11]).length)throw Error('The entry on '+dateText(raw[2])+' also records ticket changes ('+ticketChangeKeys(raw[11]).join(', ')+'), so it cannot be deleted. Set its hours to 0 instead.');
        u.raw=raw;
      }
      const row=mapRow(ticket.values[0]);
      let sheet=h,slot=null;
      if(news.length){
        if(sheet.isNullObject){sheet=createSheet(ctx,HIST,HH);slot=sheet.getRangeByIndexes(1,0,news.length,HH.length)}
        else{slot=loadRange(sheet,hl,0,news.length,HH.length);await ctx.sync();if(slot.values.some(r=>!emptyRow(r)))throw Error('Another user is saving activity history. Try again in a moment.')}
      }
      writing=true;
      const now=new Date().toISOString(),stamp=now.slice(0,16).replace('T',' ');
      for(const u of ups){
        let changes={};try{changes=JSON.parse(u.raw[11]||'{}')||{}}catch{}
        if(typeof changes!=='object'||Array.isArray(changes))changes={};
        if(u.remove){
          changes.Deleted=[str(u.old_hours)===''?'no hours':str(u.old_hours)+' h','deleted by '+actor+' '+stamp];
          let json=JSON.stringify(changes);if(json.length>32000)json=JSON.stringify({Deleted:changes.Deleted});
          u.range.values=[[u.raw[0],u.raw[1],u.raw[2],u.raw[3],u.raw[4],DELETED,u.raw[6],'',u.raw[8],u.raw[9],u.raw[10],json]];
          u.range.load('values');continue;
        }
        const prior=changes['Effort Hours'];
        if(u.hours!==u.old_hours)changes['Effort Hours']=[Array.isArray(prior)?prior[0]:str(u.old_hours),str(u.hours)+' (corrected '+stamp+')'];
        const note=u.note!==null&&u.note!==str(u.raw[6])?safe(u.note):null;
        let json=JSON.stringify(changes);if(json.length>32000)json=u.raw[11];
        u.range.values=[[u.raw[0],u.raw[1],u.raw[2],u.raw[3],u.raw[4],u.raw[5],note??u.raw[6],u.hours,u.raw[8],u.raw[9],u.raw[10],json]];
        u.range.load('values');
      }
      let values=null;
      if(slot){
        values=news.map(n=>[ident('LOG'),entry_id,n.date,now,safe(actor),'edit',safe(n.note||'Effort logged'),n.hours,safe(row['Assigned To']),safe(row.Status),safe(row['Pending With']),'{}']);
        slot.values=values;slot.load('values');
      }
      await ctx.sync();
      const events=[];
      const deleted=[];
      for(const u of ups){if(str(u.range.values[0][0])!==u.log_id)throw Error('Could not verify '+u.log_id+'.');if(u.remove){if(!isDeleted(u.range.values[0]))throw Error('Could not verify deletion of '+u.log_id+'.');deleted.push(u.log_id)}else events.push(placed(mapEvent(u.range.values[0]),u.row))}
      if(slot){slot.values.forEach((v,i)=>{if(str(v[0])!==values[i][0])throw Error('Could not verify new effort entries.');events.push(placed(mapEvent(v),hl+i))})}
      return {ok:true,entry_id,events,deleted,warning:''};
    })}catch(e){
      if(!writing)throw e;
      return {ok:false,events:[],warning:'Effort changes may be partly saved. Refresh and check Activity History before retrying. '+e.message};
    }finally{busy=false}
  }
  function planBatch({actor,edits,activity_date},{v,av,reserved,sl,al,lv}){
    if(isLegacy(v))throw Error(NOTICE);
    if(!str(actor).trim()||str(actor).length>100)throw Error('Enter your name before saving.');
    const allItems=entriesFrom(v),lifeMap=lifecycleRecords(lv),items=activeItems(allItems,lifeMap),records=assignmentRecords(av);
    const duplicate=duplicateTickets(items.map(x=>x.row));
    if(duplicate.notice)throw Error(duplicate.notice);
    const byId=new Map(items.map(x=>[x.row['Entry ID'],x]));
    const touched=new Set(), refs=new Map(), date=activity_date||today();
    if(!iso(date)||date>today())throw Error('Select a valid work date, not in the future.');
    let lastId=null, trackerIndex=sl, assignmentIndex=al||1;
    const plans=edits.map((edit,i)=>{
      try{
        if(!edit||!['edit','add'].includes(edit.mode))throw Error('Invalid save mode.');
        if(edit.log_only||str(edit.note).trim())throw Error('Use the daily work log for notes.');
        const hours=batchHours(edit.hours);
        const hoursOnly=edit.mode==='edit'&&Object.keys(edit).every(k=>META.has(k));
        if(hoursOnly&&hours===null)throw Error('No changes to save.');
        const found=edit.mode==='edit'?byId.get(edit.entry_id):null;
        if(edit.mode==='edit'&&!found)throw Error('Entry not found. Refresh and reload.');
        if(!found)lastId=nextEntryId(lastId?[lastId]:[...allItems,...reserved,...records.keys(),...lifeMap.keys()]);
        const id=found?edit.entry_id:lastId;
        if(touched.has(id))throw Error('Entry appears more than once.');
        touched.add(id);
        const record=records.get(id), previous=found?withAssignments(found.row,record?.raw):null;
        // Logging hours alone never overwrites ticket fields, so it needs no stale-edit check.
        if(!hoursOnly&&previous&&previous.revision!==edit.revision)throw Error('Entry changed in Excel. Refresh and reload.');
        if(!hoursOnly&&previous&&previous.assignment_revision!==(edit.assignment_revision||''))throw Error('Assignments changed in Excel. Refresh and reload.');
        const pairs='assignments' in edit?cleanPairs(edit.assignments,{strict:true}):null;
        if(pairs&&JSON.stringify(pairs).length>32000)throw Error('Assignment details exceed the Excel cell limit.');
        if(!pairs&&['Assigned To','Module'].some(k=>k in edit&&str(edit[k])!==str(previous?.[k])))
          throw Error('Use module / consultant pairs to change assignments.');
        const fields=Object.fromEntries(Object.entries(edit).filter(([k])=>k!=='hours'));
        const d=hoursOnly?{...Object.fromEntries(HEADERS.map(k=>[k,previous[k]]))}:updated({...fields,actor,activity_date:date},previous,true);
        d['Entry ID']=id;
        const assignment=pairs&&(pairs.length||record)?[id,safe(pairText(pairs)),JSON.stringify(pairs),new Date().toISOString()]:null;
        const ai=record?.idx??(assignment?assignmentIndex++:null);
        return {id,d,previous,record,assignment,ai,hours,hoursOnly,idx:found?found.idx:trackerIndex++};
      }catch(e){throw Error('Fast Entry row '+(i+1)+(edit?.entry_id?' ('+edit.entry_id+')':'')+': '+e.message)}
    });
    if(Math.max(trackerIndex,assignmentIndex)>ROW_LIMIT)throw Error('Batch exceeds the '+ROW_LIMIT.toLocaleString('en-IN')+'-row limit.');
    // Check the proposed final set, so two existing references may be swapped.
    for(const [id,item] of byId)if(!touched.has(id))refs.set(ticketKey(item.row['Ticket Number']),id);
    for(const {id,d} of plans){
      const key=ticketKey(d['Ticket Number']);
      if(!key)continue;
      if(refs.has(key))throw Error(id+': Ticket number already exists on '+refs.get(key)+'. Open the existing ticket and log your own effort, or merge the duplicate using Manage entries.');
      refs.set(key,id);
    }
    return {plans,date};
  }

  function checkAssignments(plans){
    for(const p of plans)if(p.side){
      const raw=p.side.values[0];
      if(p.record?JSON.stringify(raw)!==JSON.stringify(p.record.raw):!emptyRow(raw))
        throw Error(p.id+': Assignment details changed. Refresh and reload.');
    }
  }
  function queueTrackerChanges(s,plans,sl){
    // Write existing rows sparsely, leaving unrelated cells and formulas untouched.
    for(const {previous,idx,d,cell,hoursOnly} of plans){
      if(!previous||hoursOnly)continue;
      const workflowChanged=['Status','Created Date','Resolved Date','Pending With Business Date','Deferred Date'].some(k=>previous[k]!==d[k]);
      HEADERS.forEach((k,i)=>{
        if(str(d[k])===previous[k])return;
        if(!EDIT.includes(k)&&(!workflowChanged||str(cell.formulas[0][i]).startsWith('=')))return;
        const target=s.getCell(idx,i);
        if(k==='Ticket Number')target.numberFormat=[['@']];
        target.values=[[excelValue(k,d[k])]];
      });
    }
    const added=plans.filter(p=>!p.previous);
    if(!added.length)return;
    const block=s.getRangeByIndexes(sl,0,added.length,HEADERS.length);
    if(sl>1)block.copyFrom(s.getRangeByIndexes(sl-1,0,1,HEADERS.length),'Formats');
    const column=i=>s.getRangeByIndexes(sl,i,added.length,1);
    column(5).numberFormat=added.map(()=>['@']);
    block.values=added.map(({d})=>HEADERS.map(k=>excelValue(k,d[k])));
    for(const k of DATES)column(HEADERS.indexOf(k)).numberFormat=added.map(()=>['dd-mmm-yyyy']);
    const formulas=added.map(p=>newRowFormulas(p.idx+1));
    for(const i of Object.keys(formulas[0]))column(Number(i)).formulas=formulas.map(f=>[f[i]]);
  }
  async function saveBatch({actor,edits,activity_date}={}){
    if(busy)throw Error('Wait for the current save to finish.');
    if(!Array.isArray(edits)||!edits.length||edits.length>BATCH_LIMIT)throw Error('Save 1 to '+BATCH_LIMIT+' Fast Entry rows at a time.');
    if(JSON.stringify(edits).length>1000000)throw Error('Batch is too large. Save fewer rows at a time.');
    actor=str(actor).trim();
    busy=true;
    let writing=false,trackerDone=false;
    try{return await Excel.run(async ctx=>{
      const snapshot=await snapshots(ctx,{write:true,allocate:edits.some(e=>e?.mode==='add'),trackerKeys:true,assignKeys:true});
      if(isLegacy(snapshot.v))throw Error(NOTICE);
      const editIds=new Set(edits.filter(e=>e?.mode==='edit').map(e=>str(e.entry_id)));
      await patchRows(ctx,snapshot.s,snapshot.v,editIds);await patchAssignments(ctx,snapshot.a,snapshot.av,editIds);
      const {plans,date}=planBatch({actor,edits,activity_date},snapshot);
      let {s,a,h,sl,al,hl,life,xl,lv}=snapshot;const lifeMap=lifecycleRecords(lv),lifeCheck=usedInfo(life);
      const trackerUsed=usedInfo(s),sideUsed=usedInfo(a),historyUsed=usedInfo(h);
      const logs=plans.filter(p=>p.hours!==null);
      const checkRefs=plans.some(p=>!p.previous||p.previous['Ticket Number']!==p.d['Ticket Number']);
      for(const p of plans){
        p.cell=loadRange(s,p.idx,0,1,HEADERS.length,'values,formulas');
        if(a&&p.ai!==null)p.side=loadRange(a,p.ai,0,1,AH.length,'values,formulas');
      }
      const logSlot=h&&logs.length?loadRange(h,hl,0,logs.length,HH.length):null;
      await ctx.sync();
      if(lengthOf(trackerUsed)!==sl||lengthOf(sideUsed)!==al||lengthOf(lifeCheck)!==xl)throw Error('Workbook rows changed. Refresh and reload.');
      if(logSlot&&(lengthOf(historyUsed)!==hl||logSlot.values.some(r=>!emptyRow(r))))throw Error('Another user is saving activity history. Retry in a moment.');
      if(checkRefs){
        const [current]=await readColumns(ctx,s,sl,[5]);
        if(current.some((r,i)=>r[0]!==snapshot.v[i][5]))throw Error('Ticket numbers changed. Refresh and reload.');
      }
      for(const {cell,id,previous,side,record} of plans){
        if(previous?JSON.stringify(cell.values[0])!==previous.revision:!emptyRow(cell.values[0])||!emptyRow(cell.formulas[0]))
          throw Error(id+': Tracker row changed or occupied. Refresh and reload.');
        if(side&&!record&&!emptyRow(side.formulas[0]))throw Error(id+': Assignment row occupied. Refresh and reload.');
      }
      checkAssignments(plans);
      const ticketPlans=plans.filter(p=>!p.hoursOnly);
      if(ticketPlans.length){
        writing=true;
        queueTrackerChanges(s,plans,sl);
        const used=usedInfo(s);
        await ctx.sync();
        for(const p of plans){
          p.cell.load('values');
          if(p.side)p.side.load('values');
        }
        await ctx.sync();
        checkAssignments(plans);
        // A full scan for duplicate IDs / numbers is only needed when rows were added
        // or a ticket number changed; other edits are verified row by row below.
        let ids=null,numbers=null;
        if(checkRefs){
          const size=lengthOf(used);
          [ids,numbers]=await readColumns(ctx,s,size,[0,5]);
          const seenIds=new Set(),seenRefs=new Set();
          for(let i=1;i<size;i++){
            const id=str(ids[i][0]),key=ticketKey(numbers[i][0]);
            if((id&&seenIds.has(id))||(!lifeMap.has(id)&&key&&seenRefs.has(key)))throw Error('Duplicate ID or ticket number detected during save.');
            seenIds.add(id);if(!lifeMap.has(id))seenRefs.add(key);
          }
        }
        for(const p of ticketPlans){
          p.row=mapRow(p.cell.values[0]);
          if(str(p.cell.values[0][0])!==p.id||str(p.cell.values[0][5])!==p.d['Ticket Number']||(ids&&str(ids[p.idx]?.[0])!==p.id)||
             ['Entry ID',...EDIT].some(k=>p.row[k]!==p.d[k]))throw Error('Could not verify '+p.id+'.');
        }
        const assignments=plans.filter(p=>p.assignment);
        if(assignments.length){
          if(!a)a=createSheet(ctx,ASSIGN,AH);
          for(const p of assignments){
            p.side=p.side||a.getRangeByIndexes(p.ai,0,1,AH.length);
            p.side.values=[p.assignment];
            p.side.load('values');
          }
          await ctx.sync();
          for(const p of assignments)if(str(p.side.values[0][0])!==p.id||p.side.values[0][2]!==p.assignment[2])
            throw Error('Could not verify assignments for '+p.id+'.');
        }
      }
      trackerDone=true;
      for(const p of plans)if(p.hoursOnly)p.row=mapRow(p.cell.values[0]);
      const rows=plans.map(p=>{const raw=p.side?.values[0]??p.record?.raw;return placed(withAssignments(p.row,raw),p.idx,raw&&str(raw[0])===p.id?p.ai:null)});
      let events=[],warning='';
      if(logs.length){
        writing=true;
        let slot=logSlot;
        if(!h){h=createSheet(ctx,HIST,HH);slot=h.getRangeByIndexes(1,0,logs.length,HH.length)}
        else{slot=loadRange(h,hl,0,logs.length,HH.length);await ctx.sync();if(slot.values.some(r=>!emptyRow(r))){
          return {ok:true,rows,events:[],warnings:['Ticket changes saved, but another user was writing Activity History, so effort hours were not logged. Re-enter the hours and save again.'],warning:'Ticket changes saved, but another user was writing Activity History, so effort hours were not logged. Re-enter the hours and save again.',hoursPending:true};
        }}
        const now=new Date().toISOString();
        const values=logs.map(p=>[ident('LOG'),p.id,date,now,safe(actor),p.previous?'edit':'add',safe('Effort logged in Fast Entry'),p.hours,safe(p.d['Assigned To']),safe(p.d.Status),safe(p.d['Pending With']),'{}']);
        slot.values=values;slot.load('values');
        await ctx.sync();
        if(slot.values.some((r,i)=>str(r[0])!==values[i][0]||str(r[1])!==values[i][1]))warning='Effort hours were written but could not be verified. Check Activity History before re-entering them.';
        else events=slot.values.map((v,i)=>placed(mapEvent(v),hl+i));
      }
      return {ok:true,rows,events,warnings:warning?[warning]:[],warning};
    })}catch(e){
      if(!writing)throw e;
      // Office.js batches aren't transactions. Never retry an uncertain commit.
      const warning=(trackerDone?'Ticket changes were saved, but effort hours may not have been logged. Check Activity History before re-entering hours. ':'Fast Entry may have saved some changes. Refresh and check Tracker, Ticket Assignments and Activity History before retrying. ')+e.message;
      return {ok:false,rows:[],events:[],warnings:[warning],warning};
    }finally{busy=false}
  }
  async function retire({actor,source_id,target_id='',source_revision,source_assignment_revision='',target_revision,target_assignment_revision='',reason}={}){
    if(busy)throw Error('Wait for the current save to finish.');
    actor=str(actor).trim();reason=str(reason).trim();source_id=str(source_id);target_id=str(target_id);
    if(!actor||actor.length>100)throw Error('Enter your name before managing tickets.');
    if(!reason||reason.length>1000)throw Error('Enter a reason (up to 1,000 characters).');
    if(!source_id||source_id===target_id)throw Error('Select different source and retained tickets.');
    busy=true;let phase='';
    try{return await Excel.run(async ctx=>{
      let {s,h,a,life,v,av,hv,lv,sl,al,hl,xl}=await snapshots(ctx,{write:true,fullHistory:true});
      if(isLegacy(v))throw Error(NOTICE);
      const all=entriesFrom(v),lifeMap=lifecycleRecords(lv),am=assignmentRecords(av);
      const active=activeItems(all,lifeMap);
      const source=active.find(x=>x.row['Entry ID']===source_id),target=target_id?active.find(x=>x.row['Entry ID']===target_id):null;
      if(!source||target_id&&!target)throw Error('Ticket is no longer active. Refresh and choose again.');
      const sr=withAssignments(source.row,am.get(source_id)?.raw),tr=target?withAssignments(target.row,am.get(target_id)?.raw):null;
      if(sr.revision!==source_revision||sr.assignment_revision!==source_assignment_revision||tr&&(tr.revision!==target_revision||tr.assignment_revision!==target_assignment_revision))throw Error('Ticket or assignments changed. Refresh and review again.');
      if(tr&&!ticketKey(tr['Ticket Number']))throw Error('Keep a ticket with a valid client ticket number.');
      // A different populated client number may be a different ticket, not a duplicate.
      if(tr&&ticketKey(sr['Ticket Number'])&&ticketKey(sr['Ticket Number'])!==ticketKey(tr['Ticket Number']))throw Error('Different client ticket numbers cannot be merged. Correct the mistaken number first or archive an unused row.');
      const sourceHistory=(hv||[]).slice(1).filter(row=>row[0]&&!isDeleted(row)&&resolveLifecycle(str(row[1]),lifeMap)===source_id);
      if(!target&&sourceHistory.length)throw Error('This ticket has activity history. Merge it into the correct ticket to preserve all consultant effort.');
      if(!target&&[...lifeMap.values()].some(e=>e.target&&resolveLifecycle(e.id,lifeMap)===source_id))throw Error('This entry already retains merged tickets. Merge it into another retained ticket.');
      const pairs=tr?cleanPairs([...tr.assignments,...sr.assignments]):[];
      const sourcePairs=JSON.stringify(sr.assignments),mergedPairs=JSON.stringify(pairs);
      if(sourcePairs.length>32000||mergedPairs.length>32000||pairText(pairs).length>32000)throw Error('Assignment details exceed the Excel cell limit.');
      const sourceCell=loadRange(s,source.idx,0,1,HEADERS.length),targetCell=target?loadRange(s,target.idx,0,1,HEADERS.length):null;
      const rec=target?am.get(target_id):null,sourceRec=am.get(source_id);
      const sourceSide=sourceRec?loadRange(a,sourceRec.idx,0,1,AH.length):null;
      const targetSide=target&&a?loadRange(a,rec?rec.idx:al,0,1,AH.length):null;
      const archiveUsed=usedInfo(life),historyUsed=usedInfo(h),trackerUsed=usedInfo(s),assUsed=usedInfo(a);
      const dest=life?loadRange(life,xl,0,1,LH.length):null;
      await ctx.sync();
      if(lengthOf(archiveUsed)!==xl||lengthOf(historyUsed)!==hl||lengthOf(trackerUsed)!==sl||lengthOf(assUsed)!==al||
        JSON.stringify(sourceCell.values[0])!==sr.revision||targetCell&&JSON.stringify(targetCell.values[0])!==tr.revision||
        sourceSide&&JSON.stringify(sourceSide.values[0])!==source_assignment_revision||
        targetSide&&(rec?JSON.stringify(targetSide.values[0])!==target_assignment_revision:!emptyRow(targetSide.values[0]))||
        dest&&!emptyRow(dest.values[0]))throw Error('Workbook changed during review. Refresh and try again.');
      if(h){const [refs]=await readColumns(ctx,h,hl,[1]);if(refs.some((r,i)=>r[0]!==hv[i][1]))throw Error('Workbook changed during review. Refresh and try again.')}
      if(tr&&pairs.length){
        // First preserve all module/consultant pairs on the retained ticket.
        // The source remains active until this step is confirmed.
        phase='assignments';
        const sum=summaries(pairs),sideRow=[target_id,safe(pairText(pairs)),mergedPairs,new Date().toISOString()];
        if(!a){a=createSheet(ctx,ASSIGN,AH);al=1}
        const out=targetSide||a.getRangeByIndexes(al,0,1,AH.length);
        s.getCell(target.idx,4).values=[[safe(sum.Module)]];
        s.getCell(target.idx,9).values=[[safe(sum['Assigned To'])]];
        out.values=[sideRow];out.load('values');targetCell.load('values');
        await ctx.sync();
        if(str(out.values[0][0])!==target_id||out.values[0][2]!==mergedPairs||str(targetCell.values[0][0])!==target_id||
          signature(targetCell.values[0][4])!==signature(sum.Module)||signature(targetCell.values[0][9])!==signature(sum['Assigned To']))throw Error('Could not verify the retained assignments.');
      }
      // Commit the logical removal last. Source Tracker row and raw history
      // remain untouched. The ledger is the authoritative retirement mapping.
      const check=life?usedInfo(life):null,postSource=loadRange(s,source.idx,0,1,HEADERS.length);
      const histCheck=usedInfo(h),slot=life?loadRange(life,xl,0,1,LH.length):null;
      await ctx.sync();
      if(lengthOf(check)!==xl||lengthOf(histCheck)!==hl||JSON.stringify(postSource.values[0])!==sr.revision||slot&&!emptyRow(slot.values[0]))throw Error('Workbook changed before archiving. Refresh and review.');
      phase='archive';
      if(!life){life=createSheet(ctx,LIFE,LH);xl=1}
      const out=slot||life.getRangeByIndexes(xl,0,1,LH.length);
      const row=[source_id,target?'Merge':'Archive',target_id,new Date().toISOString(),safe(actor),safe(reason),sourcePairs,sourceHistory.length,...source.raw.map(safe)];
      out.values=[row];out.load('values');
      await ctx.sync();
      if(str(out.values[0][0])!==source_id||str(out.values[0][1])!==row[1]||str(out.values[0][2])!==target_id)throw Error('Could not verify Ticket Lifecycle record.');
      return {ok:true,source_id,target_id,history_count:sourceHistory.length};
    })}catch(e){if(!phase)throw e;return {ok:false,warning:'Ticket management may have partially completed. Refresh, inspect Ticket Lifecycle and assignments, then review before retrying. '+e.message}}
    finally{busy=false}
  }
  function cleanDropdownLists(lists){
    if(!lists||typeof lists!=='object'||Array.isArray(lists))throw Error('Invalid dropdown values payload.');
    const out={Type:TYPES.slice()};
    for(const k of DH){
      if(k==='Type')continue;
      const raw=lists[k];
      if(!Array.isArray(raw))throw Error('Missing list for '+k+'.');
      if(raw.length>2000)throw Error(k+' supports at most 2,000 items.');
      const seen=new Map();
      for(const item of raw){
        const v=str(item).replace(/[\u0000-\u001F\u007F]/g,' ').trim();
        if(!v)continue;
        if(v.length>150)throw Error(k+' value "'+v.slice(0,30)+'…" exceeds 150 characters.');
        if((k==='Module'||k==='Assigned To')&&/[/,;\r\n]/.test(v))throw Error(k+' value "'+v+'" cannot contain /, comma or semicolon.');
        const nk=norm(v);
        if(!seen.has(nk))seen.set(nk,v);
      }
      out[k]=[...seen.values()];
    }
    return out;
  }
  async function saveDropdowns({actor,lists,revision=''}={}){
    if(busy)throw Error('Wait for the current save to finish.');
    actor=str(actor).trim();
    if(!actor||actor.length>100)throw Error('Enter your name at the top before updating Dropdown Values.');
    const cleaned=cleanDropdownLists(lists);
    const maxLen=Math.max(...DH.map(k=>cleaned[k].length));
    const grid=[DH.slice()];
    for(let r=0;r<maxLen;r++)grid.push(DH.map(k=>safe(cleaned[k][r]??'')));
    busy=true;
    try{return await Excel.run(async ctx=>{
      const ws=ctx.workbook.worksheets;
      const s=ws.getItemOrNullObject('Tracker');
      let dSheet=ws.getItemOrNullObject('Dropdown Values');
      s.load('isNullObject');dSheet.load('isNullObject');
      await ctx.sync();
      if(s.isNullObject)throw Error('No Tracker worksheet found. Open Activity_Tracker.xlsx.');
      const tHead=loadRange(s,0,0,1,HEADERS.length);
      const du=dSheet.isNullObject?null:usedInfo(dSheet);
      await ctx.sync();
      if(isLegacy(tHead.values))throw Error(NOTICE);
      let oldLen=0;
      if(!dSheet.isNullObject){
        oldLen=lengthOf(du);
        if(oldLen>0){
          const got=await readMany(ctx,[{key:'dv',sheet:dSheet,rows:oldLen,cols:DH.length,col:0}]);
          if(got.dv?.length){
            validateHeader(got.dv,DH,'Dropdown Values');
            const curRev=fingerprint([got.dv]);
            if(revision&&revision!==curRev)throw Error('Dropdown Values changed in Excel. Refresh before saving your changes.');
          }
        }
      }else{
        if(revision&&revision!=='missing')throw Error('Dropdown Values worksheet was removed in Excel. Refresh before saving.');
        dSheet=createSheet(ctx,'Dropdown Values',DH);
      }
      const writeRows=Math.max(grid.length,oldLen);
      const padded=grid.slice();
      while(padded.length<writeRows)padded.push(DH.map(()=>''));
      const slot=dSheet.getRangeByIndexes(0,0,writeRows,DH.length);
      slot.values=padded;
      const verifyRange=dSheet.getRangeByIndexes(0,0,grid.length,DH.length);
      verifyRange.load('values');
      await ctx.sync();
      const written=verifyRange.values;
      validateHeader(written,DH,'Dropdown Values');
      const parsed=dropdowns(written);
      return {ok:true,lists:parsed,dropdownRevision:fingerprint([written])};
    })}finally{busy=false}
  }
  return {read,save,saveBatch,saveEffort,retire,saveDropdowns,cleanDropdownLists,ticketChangeKeys,LH,lifecycleRecords,resolveLifecycle,BATCH_LIMIT,ticketKey,DH,TYPES,HEADERS,HH,updated,mapRow,entriesFrom,choices,mon,dateText,classify,pending,AH,assignmentRecords,cleanPairs,summaries,legacyPairs,withAssignments,assigned,modulesFor,pairText,nextEntryId,effortReport,validHours,mapEvent};
})();
if(typeof module!=='undefined')module.exports=TrackerStore;
