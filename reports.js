'use strict';
/* Reports & Excel export.
   TrackerXlsx: dependency-free .xlsx writer (stored ZIP + SpreadsheetML).
   TrackerReports: builds report sheets from the loaded tracker data and renders the
   "Reports & export" tab. Nothing is written to the shared workbook. */
const TrackerXlsx=(()=>{
  const enc=new TextEncoder();
  const CRC=(()=>{const t=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return t})();
  function crc32(b){let c=0xFFFFFFFF;for(let i=0;i<b.length;i++)c=CRC[(c^b[i])&255]^(c>>>8);return (c^0xFFFFFFFF)>>>0}
  // Deflate with the browser's CompressionStream when present (Edge/Chrome/Safari/Firefox
  // current versions); otherwise store uncompressed. Both are valid .xlsx files.
  async function deflate(data){
    if(typeof CompressionStream!=='function')return null;
    try{const s=new Blob([data]).stream().pipeThrough(new CompressionStream('deflate-raw'));return new Uint8Array(await new Response(s).arrayBuffer())}catch{return null}
  }
  async function zip(files){
    const parts=[],central=[];let offset=0;
    const u16=n=>[n&255,(n>>>8)&255],u32=n=>[n&255,(n>>>8)&255,(n>>>16)&255,(n>>>24)&255];
    for(const f of files){
      const name=enc.encode(f.name),data=typeof f.data==='string'?enc.encode(f.data):f.data,crc=crc32(data);
      const packed=await deflate(data),method=packed&&packed.length<data.length?8:0,body=method?packed:data;
      const head=[0x50,0x4b,3,4,...u16(20),...u16(0x0800),...u16(method),...u16(0),...u16(0x21),...u32(crc),...u32(body.length),...u32(data.length),...u16(name.length),...u16(0)];
      parts.push(new Uint8Array(head),name,body);
      central.push(new Uint8Array([0x50,0x4b,1,2,...u16(20),...u16(20),...u16(0x0800),...u16(method),...u16(0),...u16(0x21),...u32(crc),...u32(body.length),...u32(data.length),...u16(name.length),...u16(0),...u16(0),...u16(0),...u16(0),...u32(0),...u32(offset)]),name);
      offset+=head.length+name.length+body.length;
    }
    const size=central.reduce((n,p)=>n+p.length,0);
    const end=new Uint8Array([0x50,0x4b,5,6,0,0,0,0,...u16(files.length),...u16(files.length),...u32(size),...u32(offset),0,0]);
    const all=[...parts,...central,end],out=new Uint8Array(all.reduce((n,p)=>n+p.length,0));let o=0;
    for(const p of all){out.set(p,o);o+=p.length}
    return out;
  }
  const cap=v=>{const s=String(v);return s.length>32760?s.slice(0,32759)+'…':s};
  const esc=v=>cap(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g,'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
  const col=i=>{let s='';i++;while(i>0){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=Math.floor((i-1)/26)}return s};
  const serial=iso=>Date.UTC(+iso.slice(0,4),+iso.slice(5,7)-1,+iso.slice(8,10))/86400000+25569;
  const ISO=/^\d{4}-\d{2}-\d{2}$/;
  // styles: 0 normal, 1 header, 2 date, 3 hours, 4 bold text, 5 bold hours, 6 wrapped text
  const STYLES=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="dd-mmm-yyyy"/><numFmt numFmtId="165" formatCode="0.00"/></numFmts><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF17365D"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF6"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="165" fontId="2" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  function cell(ref,v,type,bold){
    if(v===''||v==null)return bold?`<c r="${ref}" s="4"/>`:'';
    if(type==='date'&&ISO.test(v))return `<c r="${ref}" s="2"><v>${serial(v)}</v></c>`;
    if((type==='number'||type==='hours')&&typeof v==='number'&&Number.isFinite(v))return `<c r="${ref}" s="${bold?5:type==='hours'?3:0}"><v>${v}</v></c>`;
    return `<c r="${ref}" t="inlineStr" s="${bold?4:type==='long'?6:0}"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
  }
  function sheetXml(sh){
    const cols=sh.columns,n=sh.rows.length;
    const out=[`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetViews><sheetView workbookViewId="0"><pane ${sh.freezeCols?`xSplit="${sh.freezeCols}" `:''}ySplit="1" topLeftCell="${col(sh.freezeCols||0)}2" activePane="${sh.freezeCols?'bottomRight':'bottomLeft'}" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>`];
    cols.forEach((c,i)=>out.push(`<col min="${i+1}" max="${i+1}" width="${Math.max(6,Math.min(80,c.width||14))}" customWidth="1"/>`));
    out.push('</cols><sheetData><row r="1">');
    cols.forEach((c,i)=>out.push(`<c r="${col(i)}1" t="inlineStr" s="1"><is><t xml:space="preserve">${esc(c.label)}</t></is></c>`));
    out.push('</row>');
    for(let r=0;r<n;r++){
      const row=sh.rows[r],bold=sh.boldRows?.has(r);let s=`<row r="${r+2}">`;
      for(let i=0;i<cols.length;i++)s+=cell(col(i)+(r+2),row[i],cols[i].type,bold);
      out.push(s+'</row>');
    }
    out.push('</sheetData>');
    if(cols.length&&n&&!sh.noFilter)out.push(`<autoFilter ref="A1:${col(cols.length-1)}${n+1}"/>`);
    out.push('<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/></worksheet>');
    return out.join('');
  }
  const safeName=(n,used)=>{let b=String(n||'Sheet').replace(/[\[\]:*?\/\\]/g,' ').trim().slice(0,31)||'Sheet',x=b,i=2;while(used.has(x.toLowerCase()))x=b.slice(0,28)+' '+i++;used.add(x.toLowerCase());return x};
  async function build(sheets){
    const used=new Set(),names=sheets.map(s=>safeName(s.name,used));
    const files=[
      {name:'[Content_Types].xml',data:`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`},
      {name:'_rels/.rels',data:`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`},
      {name:'xl/workbook.xml',data:`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>${names.map((n,i)=>`<sheet name="${esc(n)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets>${(d=>d?'<definedNames>'+d+'</definedNames>':'')(sheets.map((s,i)=>s.columns.length&&s.rows.length&&!s.noFilter?`<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${esc(names[i].replace(/'/g,"''"))}'!$A$1:$${col(s.columns.length-1)}$${s.rows.length+1}</definedName>`:'').join(''))}</workbook>`},
      {name:'xl/_rels/workbook.xml.rels',data:`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_,i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`},
      {name:'xl/styles.xml',data:STYLES},
      ...sheets.map((s,i)=>({name:`xl/worksheets/sheet${i+1}.xml`,data:sheetXml(s)}))
    ];
    return await zip(files);
  }
  function base64(bytes){let s='';for(let i=0;i<bytes.length;i+=0x8000)s+=String.fromCharCode.apply(null,bytes.subarray(i,i+0x8000));return btoa(s)}
  return {build,base64,crc32};
})();

const TrackerReports=(()=>{
  const text=v=>String(v??'').trim(),norm=v=>text(v).toLowerCase();
  const html=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const round=n=>Math.round((n||0)*100)/100;
  const MONTHS=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'],DAYS=['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
  const isoOf=d=>d.getUTCFullYear()+'-'+String(d.getUTCMonth()+1).padStart(2,'0')+'-'+String(d.getUTCDate()).padStart(2,'0');
  const utc=iso=>new Date(iso+'T00:00:00Z');
  const ISO=/^\d{4}-\d{2}-\d{2}$/;
  const weekOf=iso=>{const d=utc(iso),k=(d.getUTCDay()+6)%7;d.setUTCDate(d.getUTCDate()-k);return isoOf(d)};
  const monthOf=iso=>iso.slice(0,7);
  const monthLabel=m=>MONTHS[+m.slice(5,7)-1]+'-'+m.slice(0,4);
  const dayLabel=iso=>iso.slice(8,10)+' '+DAYS[utc(iso).getUTCDay()];

  // ---- field catalogue -------------------------------------------------------
  // Activity (one row per daily entry). ctx = {e, r, person modules}
  let modCache=new WeakMap();
  const modulesOf=(r,person)=>{if(!r)return '';let m=modCache.get(r);if(!m)modCache.set(r,m=new Map());const k=norm(person);let v=m.get(k);if(v===undefined){const own=TrackerStore.modulesFor(r,person);v=(own.length?own:TrackerStore.modulesFor(r,'')).join(' / ');m.set(k,v)}return v};
  const assignedOf=r=>r?[...new Set((r.assignments||TrackerStore.legacyPairs(r)).map(p=>text(p.person)).filter(Boolean))].join(' / '):'';
  const ACT=[
    ['date','Date','date',12,x=>x.e.activity_date],
    ['day','Day','text',6,x=>ISO.test(x.e.activity_date)?DAYS[utc(x.e.activity_date).getUTCDay()]:''],
    ['week','Week starting','date',13,x=>ISO.test(x.e.activity_date)?weekOf(x.e.activity_date):''],
    ['month','Month','text',10,x=>ISO.test(x.e.activity_date)?monthLabel(monthOf(x.e.activity_date)):''],
    ['consultant','Consultant','text',18,x=>x.e.actor],
    ['hours','Hours','hours',8,x=>x.e.hours===null?'':x.e.hours],
    ['note','Daily note','long',45,x=>x.e.note],
    ['entry_id','Entry ID','text',11,x=>x.e.entry_id],
    ['ticket','Ticket number','text',16,x=>x.r?.['Ticket Number']||''],
    ['description','Ticket description','long',40,x=>x.r?.['Ticket Description']||(x.r?'':'Ticket not in Tracker')],
    ['brief','Brief description','long',40,x=>x.r?.['Brief Description']||''],
    ['type','Type','text',12,x=>x.r?.Type||''],
    ['module','Module (consultant)','text',14,x=>modulesOf(x.r,x.e.actor)],
    ['all_modules','All modules on ticket','text',16,x=>x.r?TrackerStore.modulesFor(x.r,'').join(' / '):''],
    ['assigned','Assigned consultants','text',22,x=>assignedOf(x.r)],
    ['project','Project','text',14,x=>x.r?.Project||''],
    ['requested','Requested by','text',16,x=>x.r?.['Requested by']||''],
    ['status_then','Status at entry','text',13,x=>x.e.status],
    ['status_now','Current status','text',13,x=>x.r?.Status||''],
    ['pending_now','Pending with (now)','text',15,x=>x.r?.['Pending With']||''],
    ['pending_side','Pending side (now)','text',13,x=>x.r?.pending_side||''],
    ['created','Ticket created','date',12,x=>x.r?.['Created Date']||''],
    ['resolved','Ticket resolved','date',12,x=>x.r?.['Resolved Date']||''],
    ['action','Entry type','text',11,x=>x.e.action==='add'?'New ticket':'Update'],
    ['saved_at','Saved at (UTC)','text',20,x=>x.e.saved_at],
    ['log_id','Log ID','text',20,x=>x.e.id]
  ].map(([key,label,type,width,get])=>({key,label,type,width,get}));
  const ACT_DEFAULT=['date','consultant','ticket','description','module','project','status_then','hours','note'];
  // Ticket register (one row per ticket). ctx = {r, t (period effort)}
  const TKT=[
    ['entry_id','Entry ID','text',11,x=>x.r['Entry ID']],
    ['ticket','Ticket number','text',16,x=>x.r['Ticket Number']],
    ['description','Ticket description','long',40,x=>x.r['Ticket Description']],
    ['brief','Brief description','long',40,x=>x.r['Brief Description']],
    ['type','Type','text',12,x=>x.r.Type],
    ['modules','Modules','text',14,x=>TrackerStore.modulesFor(x.r,'').join(' / ')],
    ['assigned','Assigned consultants','text',22,x=>assignedOf(x.r)],
    ['pairs','Module & consultant pairs','long',30,x=>TrackerStore.pairText(x.r.assignments||TrackerStore.legacyPairs(x.r))],
    ['project','Project','text',14,x=>x.r.Project],
    ['requested','Requested by','text',16,x=>x.r['Requested by']],
    ['status','Status','text',13,x=>x.r.Status],
    ['pending','Pending with','text',15,x=>x.r['Pending With']],
    ['pending_side','Pending side','text',13,x=>x.r.pending_side],
    ['client_age','Client ageing (days)','number',10,x=>x.r.client_age_days===''?'':Number(x.r.client_age_days)],
    ['created','Created date','date',12,x=>x.r['Created Date']],
    ['resolved','Resolved date','date',12,x=>x.r['Resolved Date']],
    ['ageing','Ageing (days)','number',10,x=>x.r['Ageing (Days)']===''?'':Number(x.r['Ageing (Days)'])],
    ['hours','Hours in period','hours',10,x=>round(x.t.hours)],
    ['days','Days worked in period','number',10,x=>x.t.days.size],
    ['entries','Entries in period','number',9,x=>x.t.entries],
    ['people','Consultants who logged','text',22,x=>[...x.t.people.values()].map(p=>p.name).join(' / ')],
    ['first','First activity in period','date',12,x=>x.t.first],
    ['last','Last activity in period','date',12,x=>x.t.last],
    ['notes','Daily notes in period','long',55,x=>{const s=x.t.notes.join('\n');return s.length>32000?s.slice(0,32000)+'…':s}],
    ['all_hours','Hours all time','hours',10,x=>round(x.all?.hours||0)]
  ].map(([key,label,type,width,get])=>({key,label,type,width,get}));
  const TKT_DEFAULT=['ticket','description','modules','assigned','project','status','pending','created','resolved','hours','entries'];
  // Ticket effort summary (one row per ticket, or per consultant + ticket when Consultant is
  // chosen). Only entries inside the period count. ctx = {id, r, who, person, hours, entries, days, first, last, notes}
  const EFF=[
    ['consultant','Consultant','text',18,x=>x.who],
    ['entry_id','Entry ID','text',11,x=>x.r?.['Entry ID']||x.id],
    ['ticket','Ticket number','text',16,x=>x.r?.['Ticket Number']||''],
    ['description','Ticket description','long',40,x=>x.r?.['Ticket Description']||(x.r?'':'Ticket not in Tracker')],
    ['brief','Brief description','long',40,x=>x.r?.['Brief Description']||''],
    ['type','Type','text',12,x=>x.r?.Type||''],
    ['module','Module','text',14,x=>x.r?(x.person?modulesOf(x.r,x.person):TrackerStore.modulesFor(x.r,'').join(' / ')):''],
    ['project','Project','text',14,x=>x.r?.Project||''],
    ['requested','Requested by','text',16,x=>x.r?.['Requested by']||''],
    ['status','Current status','text',13,x=>x.r?.Status||''],
    ['pending','Pending with','text',15,x=>x.r?.['Pending With']||''],
    ['created','Ticket created','date',12,x=>x.r?.['Created Date']||''],
    ['resolved','Ticket resolved','date',12,x=>x.r?.['Resolved Date']||''],
    ['first','First day in period','date',12,x=>x.first],
    ['last','Last day in period','date',12,x=>x.last],
    ['days','Days worked','number',8,x=>x.days.size],
    ['entries','Entries','number',8,x=>x.entries],
    ['hours','Effort hours','hours',10,x=>round(x.hours)],
    ['notes','Daily notes','long',60,x=>{const s=x.notes.join('\n');return s.length>32000?s.slice(0,32000)+'…':s}]
  ].map(([key,label,type,width,get])=>({key,label,type,width,get}));
  const EFF_DEFAULT=['entry_id','ticket','description','module','project','status','days','hours','notes'];
  // Summary groups and measures (dynamic multi-field grouping in any user-chosen order)
  const GROUPS={
    consultant:{label:'Consultant',get:x=>x.e.actor||'Unknown'},
    month:{label:'Month',get:x=>ISO.test(x.e.activity_date)?monthOf(x.e.activity_date):'',type:'month'},
    week:{label:'Week starting',get:x=>ISO.test(x.e.activity_date)?weekOf(x.e.activity_date):'',type:'date'},
    date:{label:'Date',get:x=>x.e.activity_date,type:'date'},
    entry_id:{label:'Entry ID',get:x=>x.r?.['Entry ID']||x.e.entry_id},
    ticket:{label:'Ticket number',get:x=>x.r?(x.r['Ticket Number']||x.e.entry_id):x.e.entry_id},
    description:{label:'Ticket description',get:x=>x.r?.['Ticket Description']||(x.r?'':'Ticket not in Tracker'),type:'long',width:36},
    module:{label:'Module',get:x=>modulesOf(x.r,x.e.actor)||'Not specified'},
    project:{label:'Project',get:x=>x.r?.Project||'Not specified'},
    status:{label:'Current status',get:x=>x.r?.Status||'Not recorded'},
    pending:{label:'Pending with',get:x=>x.r?.['Pending With']||'Not specified'},
    pending_side:{label:'Pending side',get:x=>x.r?.pending_side||'Not specified'},
    type:{label:'Type',get:x=>x.r?.Type||'Not recorded'},
    requested:{label:'Requested by',get:x=>x.r?.['Requested by']||'Not recorded'}
  };
  const MEASURES={hours:'Hours',entries:'Entries',tickets:'Tickets worked',days:'Days worked',avg_day:'Avg hours per day worked',consultants:'Consultants',first:'First day in period',last:'Last day in period',notes:'Daily notes'};
  const TS_ROWS={consultant:'Consultant',consultant_ticket:'Consultant + ticket',ticket:'Ticket',module:'Module',consultant_module:'Consultant + module',project:'Project'};

  // ---- scope -----------------------------------------------------------------
  const lastDay=m=>{const [y,n]=m.split('-').map(Number);return m+'-'+String(new Date(Date.UTC(y,n,0)).getUTCDate()).padStart(2,'0')};
  function bounds(o,today){
    today=today||isoOf(new Date());
    if(o.period==='all')return ['',''];
    if(o.period==='range')return [o.from||'',o.to||''];
    if(o.period==='months'){const f=o.fromMonth||today.slice(0,7),t=o.toMonth||f;return [f+'-01',lastDay(t)]}
    const m=o.month||today.slice(0,7);
    return [m+'-01',lastDay(m)];
  }
  const inRange=(d,b)=>!!d&&(!b[0]||d>=b[0])&&(!b[1]||d<=b[1]);
  // Events sorted by date, built once per loaded history (the app replaces data.events on
  // every change), so a month report touches only that month's entries.
  let idxSrc=null,idxList=[];
  function byDate(events){
    if(idxSrc!==events){idxSrc=events;idxList=events.filter(e=>e.activity_date);idxList.sort((a,c)=>a.activity_date<c.activity_date?-1:a.activity_date>c.activity_date?1:0)}
    return idxList;
  }
  const firstAt=(list,d,after)=>{let lo=0,hi=list.length;while(lo<hi){const m=(lo+hi)>>1,v=list[m].activity_date;if(after?v<=d:v<d)lo=m+1;else hi=m}return lo};
  let searchCache=new WeakMap();
  const tktText=r=>{let t=searchCache.get(r);if(t===undefined){t=norm([r['Entry ID'],r['Ticket Number'],r['Ticket Description'],r['Brief Description']].join(' '));searchCache.set(r,t)}return t};
  function scope(data,o,rowById){
    const b=bounds(o,data.today),person=norm(o.consultant),q=norm(o.search);
    const ticketOk=r=>(!o.module||(r&&TrackerStore.modulesFor(r,'').some(m=>norm(m)===norm(o.module))))&&
      (!o.project||norm(r?.Project)===norm(o.project))&&(!o.status||norm(r?.Status)===norm(o.status))&&
      (!q||(r&&tktText(r).includes(q)));
    const acts=[],list=byDate(data.events),end=b[1]?firstAt(list,b[1],true):list.length;
    for(let i=b[0]?firstAt(list,b[0],false):0;i<end;i++){
      const e=list[i];
      if(person&&norm(e.actor)!==person)continue;
      const r=rowById(e.entry_id)||null;
      if(!ticketOk(r))continue;
      if(o.onlyHours&&!(e.hours>0))continue;
      acts.push({e,r});
    }
    for(const a of acts){a.n=norm(a.e.actor);a.d=a.n+'|'+a.e.activity_date;a.k=String(a.e.activity_date)+'\u0001'+a.n+'\u0001'+String(a.e.saved_at)}
    acts.sort((a,c)=>a.k<c.k?-1:a.k>c.k?1:0);
    return {b,acts,ticketOk,person};
  }
  const hoursOf=a=>a.e.hours>0?a.e.hours:0;
  function periodText(o,b){
    if(o.period==='all')return 'All time';
    const m=o.period==='month'?monthLabel(b[0].slice(0,7)):o.period==='months'?monthLabel(b[0].slice(0,7))+' to '+monthLabel(b[1].slice(0,7)):'';
    return (m?m+' (':'')+(b[0]||'start')+' to '+(b[1]||'today')+(m?')':'');
  }

  // ---- builders ----------------------------------------------------------------
  function detail(o,sc){
    const cols=ACT.filter(c=>(o.columns?.length?o.columns:ACT_DEFAULT).includes(c.key));
    const order=(o.columns?.length?o.columns:ACT_DEFAULT);cols.sort((a,c)=>order.indexOf(a.key)-order.indexOf(c.key));
    const rows=sc.acts.map(x=>cols.map(c=>c.get(x)));
    const hi=cols.findIndex(c=>c.key==='hours'),bold=new Set();
    if(hi>=0&&rows.length){const t=cols.map(()=> '');if(hi>0)t[0]='Total';t[hi]=round(sc.acts.reduce((n,a)=>n+hoursOf(a),0));rows.push(t);bold.add(rows.length-1)}
    return {name:'Daily activity',columns:cols.map(({label,type,width})=>({label,type,width})),rows,boldRows:bold};
  }
  function buckets(o,b,acts){
    let mode=o.columnsBy||'day';
    let start=b[0]||acts[0]?.e.activity_date,end=b[1]||acts.at(-1)?.e.activity_date;
    if(!start||!end)return {mode,keys:[],note:''};
    if(end>isoOf(new Date())&&o.period!=='month')end=isoOf(new Date());
    let note='';
    const days=Math.round((utc(end)-utc(start))/86400000)+1;
    if(mode==='day'&&days>93){mode='week';note='More than 93 days selected, so columns are weeks.'}
    const keys=[];
    if(mode==='day'){for(let d=utc(start);isoOf(d)<=end;d.setUTCDate(d.getUTCDate()+1))keys.push(isoOf(d))}
    else if(mode==='week'){for(let d=utc(weekOf(start));isoOf(d)<=end;d.setUTCDate(d.getUTCDate()+7))keys.push(isoOf(d))}
    else{for(let d=new Date(Date.UTC(+start.slice(0,4),+start.slice(5,7)-1,1));isoOf(d)<=end;d.setUTCMonth(d.getUTCMonth()+1))keys.push(isoOf(d).slice(0,7))}
    return {mode,keys,note};
  }
  function timesheet(o,sc){
    const by=o.rowsBy||'consultant_ticket',{mode,keys,note}=buckets(o,sc.b,sc.acts),pos=new Map(keys.map((k,i)=>[k,i]));
    const keyOf=d=>mode==='day'?d:mode==='week'?weekOf(d):d.slice(0,7);
    const lead=[];
    if(by.startsWith('consultant'))lead.push({label:'Consultant',type:'text',width:18});
    if(by==='consultant_ticket'||by==='ticket')lead.push({label:'Ticket number',type:'text',width:16},{label:'Ticket description',type:'text',width:36},{label:'Module',type:'text',width:12});
    if(by==='module'||by==='consultant_module')lead.push({label:'Module',type:'text',width:14});
    if(by==='project')lead.push({label:'Project',type:'text',width:16});
    const groups=new Map();
    for(const a of sc.acts){
      const h=hoursOf(a);if(!h)continue;
      const k=keyOf(a.e.activity_date);if(!pos.has(k))continue;
      const tn=a.r?.['Ticket Number']||a.e.entry_id,mod=modulesOf(a.r,a.e.actor)||'Not specified';
      const label=by==='consultant'?[a.e.actor]:by==='consultant_ticket'?[a.e.actor,tn,a.r?.['Ticket Description']||'',mod]:by==='ticket'?[tn,a.r?.['Ticket Description']||'',a.r?TrackerStore.modulesFor(a.r,'').join(' / '):'']:by==='module'?[mod]:by==='consultant_module'?[a.e.actor,mod]:[a.r?.Project||'Not specified'];
      const id=JSON.stringify(by==='ticket'?[a.e.entry_id]:by==='consultant_ticket'?[norm(a.e.actor),a.e.entry_id]:label.map(norm));
      if(!groups.has(id))groups.set(id,{label,cells:new Array(keys.length).fill(0)});
      groups.get(id).cells[pos.get(k)]+=h;
    }
    const list=[...groups.values()].sort((a,c)=>a.label.map(norm).join('\u0000').localeCompare(c.label.map(norm).join('\u0000')));
    const head=keys.map(k=>({label:mode==='day'?dayLabel(k):mode==='week'?'Wk '+k.slice(8,10)+' '+MONTHS[+k.slice(5,7)-1]:monthLabel(k),type:'hours',width:mode==='day'?7.5:10}));
    const rows=list.map(g=>[...g.label,...g.cells.map(v=>v?round(v):''),round(g.cells.reduce((n,v)=>n+v,0))]);
    const bold=new Set();
    if(rows.length){const tot=keys.map((_,i)=>round(list.reduce((n,g)=>n+g.cells[i],0)));rows.push(['Total',...lead.slice(1).map(()=>''),...tot.map(v=>v||''),round(tot.reduce((n,v)=>n+v,0))]);bold.add(rows.length-1)}
    return {name:'Timesheet',columns:[...lead,...head,{label:'Total hours',type:'hours',width:10}],rows,boldRows:bold,freezeCols:lead.length,note};
  }
  const dm=iso=>ISO.test(iso)?iso.slice(8,10)+'-'+MONTHS[+iso.slice(5,7)-1]:iso;
  function aggregate(acts,keyFns,withNotes=false,named=false){
    const map=new Map();
    for(const a of acts){
      const parts=keyFns.map(g=>g.get(a));let id='';for(const v of parts)id+=(typeof v==='string'?v.toLowerCase():String(v))+'\u0001';
      let m=map.get(id);
      if(!m)map.set(id,m={parts,hours:0,entries:0,tickets:new Set(),days:new Set(),people:new Set(),first:'',last:'',notes:withNotes?[]:null});
      const h=hoursOf(a),d=a.e.activity_date;
      m.hours+=h;m.entries++;m.tickets.add(a.e.entry_id);if(h)m.days.add(a.d);m.people.add(a.n);
      if(d&&(!m.first||d<m.first))m.first=d;if(d&&d>m.last)m.last=d;
      if(withNotes){const n=text(a.e.note);if(n)m.notes.push(dm(d)+(named?'':' · '+a.e.actor)+(h?' ('+round(h)+' h)':'')+': '+n)}
    }
    return [...map.values()];
  }
  function summary(o,sc){
    const keys=(o.groups||['consultant']).filter((g,i,a)=>GROUPS[g]&&a.indexOf(g)===i);
    const fns=keys.map(k=>GROUPS[k]);if(!fns.length)fns.push(GROUPS.consultant),keys.push('consultant');
    const ms=(o.measures?.length?o.measures:['hours','entries','tickets']).filter(m=>MEASURES[m]);
    const cols=keys.map(k=>({label:GROUPS[k].label,type:GROUPS[k].type==='date'?'date':GROUPS[k].type==='long'?'long':'text',width:GROUPS[k].width||16}));
    ms.forEach(m=>cols.push({label:MEASURES[m],type:m==='hours'||m==='avg_day'?'hours':m==='first'||m==='last'?'date':m==='notes'?'long':'number',width:m==='notes'?55:12}));
    const val=(g,m,tot=false)=>m==='hours'?round(g.hours):m==='entries'?g.entries:m==='tickets'?g.tickets.size:m==='days'?g.days.size:m==='consultants'?g.people.size:m==='avg_day'?(g.days.size?round(g.hours/g.days.size):''):tot?'':m==='first'?g.first:m==='last'?g.last:(()=>{const s=(g.notes||[]).join('\n');return s.length>32000?s.slice(0,32000)+'…':s})();
    const groups=aggregate(sc.acts,fns,ms.includes('notes'),keys.includes('consultant')||!!sc.person).sort((a,c)=>{for(let i=0;i<keys.length;i++){const x=norm(a.parts[i]),y=norm(c.parts[i]);if(x!==y)return x.localeCompare(y,undefined,{numeric:true})}return 0});
    const fmtPart=(k,v)=>GROUPS[k].type==='month'&&/^\d{4}-\d{2}$/.test(v)?monthLabel(v):v;
    const rows=groups.map(g=>[...keys.map((k,i)=>fmtPart(k,g.parts[i])),...ms.map(m=>val(g,m,false))]);
    const bold=new Set();
    if(rows.length){const all=aggregate(sc.acts,[{get:()=>'all'}])[0],r=cols.map(()=>'');r[0]='Total';ms.forEach((m,i)=>r[cols.length-ms.length+i]=val(all,m,true));rows.push(r);bold.add(rows.length-1)}
    return {name:'Summary',columns:cols,rows,boldRows:bold};
  }
  function effort(o,sc){
    const order=o.effortColumns?.length?o.effortColumns:EFF_DEFAULT,split=order.includes('consultant'),named=split||!!sc.person;
    const cols=EFF.filter(c=>order.includes(c.key)).sort((a,c)=>order.indexOf(a.key)-order.indexOf(c.key));
    const map=new Map();
    for(const a of sc.acts){
      const id=split?a.n+'\u0001'+a.e.entry_id:a.e.entry_id;
      let g=map.get(id);
      if(!g)map.set(id,g={id:a.e.entry_id,r:a.r,who:a.e.actor,person:named?a.e.actor:'',hours:0,entries:0,days:new Set(),first:'',last:'',notes:[]});
      const h=hoursOf(a),d=a.e.activity_date;g.hours+=h;g.entries++;if(h)g.days.add(d);
      if(!g.first||d<g.first)g.first=d;if(d>g.last)g.last=d;
      const n=text(a.e.note);if(n)g.notes.push(dm(d)+(named?'':' · '+a.e.actor)+(h?' ('+round(h)+' h)':'')+': '+n);
    }
    const list=[...map.values()].filter(g=>g.hours>0||g.notes.length);
    const tn=g=>String(g.r?.['Ticket Number']||g.id);
    list.sort((a,c)=>(split?norm(a.who).localeCompare(norm(c.who)):0)||tn(a).localeCompare(tn(c),undefined,{numeric:true}));
    const rows=list.map(g=>cols.map(c=>c.get(g)??''));
    const bold=new Set();
    if(rows.length){const r=cols.map(()=>'');if(!['hours','entries'].includes(cols[0]?.key))r[0]='Total ('+list.length+(split?' lines':' tickets')+')';cols.forEach((c,i)=>{if(c.key==='hours')r[i]=round(list.reduce((n,g)=>n+g.hours,0));if(c.key==='entries')r[i]=list.reduce((n,g)=>n+g.entries,0)});rows.push(r);bold.add(rows.length-1)}
    return {name:'Ticket effort',columns:cols.map(({label,type,width})=>({label,type,width})),rows,boldRows:bold};
  }
  let allSrc=null,allTickets=null;
  const allTime=events=>{if(allSrc!==events){allSrc=events;allTickets=TrackerStore.effortReport(events).tickets}return allTickets};
  function tickets(o,sc,data){
    const b=sc.b,person=sc.person,per=new Map(),order=o.ticketColumns?.length?o.ticketColumns:TKT_DEFAULT,wantNotes=order.includes('notes');
    for(const a of sc.acts){
      const id=a.e.entry_id;if(!per.has(id))per.set(id,{r:a.r,hours:0,entries:0,days:new Set(),notes:[],people:new Map(),first:'',last:''});
      const t=per.get(id),h=hoursOf(a),d=a.e.activity_date;t.hours+=h;t.entries++;if(h)t.days.add(d);
      const k=norm(a.e.actor),p=t.people.get(k)||{name:a.e.actor,hours:0};p.hours+=h;t.people.set(k,p);
      if(!t.first||d<t.first)t.first=d;if(d>t.last)t.last=d;
      if(wantNotes){const n=text(a.e.note);if(n)t.notes.push(dm(d)+(person?'':' · '+a.e.actor)+(h?' ('+round(h)+' h)':'')+': '+n)}
    }
    const scopeMode=o.ticketScope||'worked',all=order.includes('all_hours')?allTime(data.events):null;
    // "Worked" needs only the tickets found in the period, not a pass over every Tracker row.
    const list=scopeMode==='worked'?[...per.values()].map(t=>t.r).filter(Boolean).sort((a,c)=>(a.sheet_row??1e9)-(c.sheet_row??1e9)||String(a['Entry ID']).localeCompare(String(c['Entry ID']))):data.rows.filter(r=>{
      if(!sc.ticketOk(r))return false;
      if(person&&!per.has(r['Entry ID'])&&!TrackerStore.assigned(r,o.consultant))return false;
      if(scopeMode==='worked')return per.has(r['Entry ID']);
      if(scopeMode==='created')return inRange(r['Created Date'],b);
      if(scopeMode==='resolved')return inRange(r['Resolved Date'],b);
      if(scopeMode==='open')return r.state==='Open';
      return true;
    });
    const cols=TKT.filter(c=>order.includes(c.key)).sort((a,c)=>order.indexOf(a.key)-order.indexOf(c.key));
    const empty={hours:0,entries:0,days:new Set(),notes:[],people:new Map(),first:'',last:''};
    let people=[];
    if(o.byConsultant){const s=new Map();for(const t of per.values())for(const [k,p] of t.people)if(p.hours&&!s.has(k))s.set(k,p.name);people=[...s].sort((a,c)=>a[1].localeCompare(c[1]))}
    const rows=list.map(r=>{const t=per.get(r['Entry ID'])||empty,x={r,t,all:all?.get(r['Entry ID'])};return [...cols.map(c=>c.get(x)??''),...people.map(([k])=>t.people.get(k)?.hours?round(t.people.get(k).hours):'')]});
    const columns=[...cols.map(({label,type,width})=>({label,type,width})),...people.map(([,n])=>({label:n+' (h)',type:'hours',width:12}))];
    const bold=new Set();
    if(rows.length){const r=columns.map(()=>'');r[0]='Total ('+list.length+' tickets)';columns.forEach((c,i)=>{if(i&&c.type==='hours')r[i]=round(rows.reduce((n,x)=>n+(Number(x[i])||0),0));if(i&&cols[i]?.key==='entries')r[i]=rows.reduce((n,x)=>n+(Number(x[i])||0),0)});rows.push(r);bold.add(rows.length-1)}
    return {name:'Tickets',columns,rows,boldRows:bold};
  }
  function extraSheets(sc){
    const out=[];
    const s1=summary({groups:['consultant'],measures:['hours','entries','tickets','days','avg_day']},sc);s1.name='By consultant';out.push(s1);
    const s2=summary({groups:['module'],measures:['hours','entries','tickets','consultants']},sc);s2.name='By module';out.push(s2);
    const s3=summary({groups:['date','consultant'],measures:['hours','entries','tickets']},sc);s3.name='By day';out.push(s3);
    return out;
  }
  function build(data,o,rowById,{actor='',preview=false}={}){
    const sc=scope(data,o,rowById);
    const main=o.type==='effort'?effort(o,sc):o.type==='timesheet'?timesheet(o,sc):o.type==='summary'?summary(o,sc):o.type==='tickets'?tickets(o,sc,data):detail(o,sc);
    const sheets=[main];
    if(o.includeSummary&&!preview)sheets.push(...extraSheets(sc));
    const hours=round(sc.acts.reduce((n,a)=>n+hoursOf(a),0));
    const info={name:'Report info',columns:[{label:'Item',type:'text',width:24},{label:'Value',type:'text',width:60}],noFilter:true,rows:[
      ['Report',o.label||REPORTS[o.type]?.label||'Daily activity detail'],['Period',periodText(o,sc.b)],['Consultant',o.consultant||'All consultants'],
      ['Module',o.module||'All'],['Project',o.project||'All'],['Status (current)',o.status||'All'],['Ticket search',o.search||'—'],
      ['Activity entries in scope',String(sc.acts.length)],['Hours in scope',String(hours)],
      ['Generated',new Date().toLocaleString()],['Generated by',actor||'—'],
      ['Notes','Hours come from Activity History. Each entry counts once, for the person who logged it. Module = the logger’s module(s) on the ticket, else all ticket modules. Deleted entries are excluded.']]};
    sheets.push(info);
    return {sheets,main,acts:sc.acts.length,hours,note:main.note||'',sheetCount:2+(o.includeSummary?3:0)};
  }
  const REPORTS={
    effort:{label:'Ticket effort summary – one line per ticket, hours in period'},
    summary:{label:'Dynamic summary – choose any group fields & totals'},
    timesheet:{label:'Timesheet – hours by day / week / month'},
    detail:{label:'Daily activity detail (one row per entry)'},
    tickets:{label:'Ticket register with effort'}
  };
  // Standard (fixed) reports: pick one, choose whose work and the period, download.
  // Column layout is fixed so everyone submits the same format.
  const STANDARD=[
    {key:'ticket_effort',label:'Ticket effort summary',short:'One line per ticket \u00b7 hours in the period \u00b7 daily notes',
      desc:'One line per ticket worked in the period: Entry ID, Ticket number, Ticket description, Module, Project, Current status, Days worked, Effort hours and the Daily notes (date, hours, note). Only hours logged inside the selected period count, so a ticket created or worked last month shows only this month\u2019s hours when you pick this month. With \u201cAll consultants\u201d there is one line per consultant and ticket. Use this to submit your monthly effort to the reporting manager.',
      o:who=>({type:'effort',effortColumns:who==='all'?['consultant',...EFF_DEFAULT]:EFF_DEFAULT})},
    {key:'timesheet',label:'Timesheet \u00b7 ticket by day',short:'Tickets as rows \u00b7 one column per day \u00b7 totals',
      desc:'One line per ticket (and consultant) with a column for each day of the period and a total column and row. Periods longer than 93 days switch to week columns.',
      o:()=>({type:'timesheet',rowsBy:'consultant_ticket',columnsBy:'day'})},
    {key:'daily',label:'Daily entries',short:'Every entry \u00b7 date, ticket, hours, note',
      desc:'Every daily entry in the period, in date order: Date, Ticket number, Ticket description, Module, Project, Status at entry, Hours and Daily note, with a total.',
      o:who=>({type:'detail',columns:who==='all'?ACT_DEFAULT:ACT_DEFAULT.filter(k=>k!=='consultant')})},
    {key:'team_people',label:'Team \u00b7 hours by consultant',short:'Consultants as rows \u00b7 one column per day',team:true,
      desc:'One line per consultant with a column for each day and a total, plus extra sheets: totals by consultant (hours, entries, tickets, days, average per day), by module and by day.',
      o:()=>({type:'timesheet',rowsBy:'consultant',columnsBy:'day',includeSummary:true})},
    {key:'team_module',label:'Team \u00b7 effort by module',short:'Module and consultant totals',team:true,
      desc:'Hours, entries, tickets worked and days worked for each module and consultant in the period.',
      o:()=>({type:'summary',groups:['module','consultant'],measures:['hours','entries','tickets','days']})},
    {key:'team_tickets',label:'Team \u00b7 tickets with hours per consultant',short:'Ticket register \u00b7 one hours column per consultant',team:true,
      desc:'Every ticket worked in the period with its modules, assigned consultants, project, status, pending with, created and resolved dates, hours and entries in the period, and one hours column per consultant.',
      o:()=>({type:'tickets',ticketScope:'worked',byConsultant:true})}
  ];

  // ---- UI ----------------------------------------------------------------------
  let api=null,mounted=false,timer=null;
  const $=id=>document.getElementById(id);
  const STORE='trackerReportPrefs',STD_STORE='trackerReportStandard',MODE_STORE='trackerReportMode';
  const NEUTRAL={module:'',project:'',status:'',search:'',columns:ACT_DEFAULT,ticketColumns:TKT_DEFAULT,effortColumns:EFF_DEFAULT,groups:['consultant'],measures:['hours','entries','tickets'],rowsBy:'consultant_ticket',columnsBy:'day',ticketScope:'worked',byConsultant:false,includeSummary:false,onlyHours:false};
  const DEFAULTS={...NEUTRAL,type:'effort',who:'me',consultant:'',period:'month',month:'',fromMonth:'',toMonth:'',from:'',to:'',groups:['consultant','month'],measures:['hours','entries','tickets','days'],byConsultant:true};
  const STD_DEFAULTS={report:'ticket_effort',who:'me',consultant:'',period:'month',month:'',fromMonth:'',toMonth:'',from:'',to:''};
  const CATALOG={columns:[ACT,ACT_DEFAULT],ticketColumns:[TKT,TKT_DEFAULT],effortColumns:[EFF,EFF_DEFAULT]};
  let o=null,s=null,mode='standard';
  const loadJson=(k,def)=>{try{return {...def,...JSON.parse(localStorage.getItem(k)||'{}')}}catch{return {...def}}};
  const saveStd=()=>{try{localStorage.setItem(STD_STORE,JSON.stringify(s))}catch{}};
  const prevMonth=m=>{let [y,n]=m.split('-').map(Number);if(!--n){n=12;y--}return y+'-'+String(n).padStart(2,'0')};
  // Blank period fields mean \u201cthis month\u201d etc., resolved the same way for display and for the report.
  function periodOf(st,today){const m=today.slice(0,7);return {period:st.period||'month',month:st.month||m,fromMonth:st.fromMonth||prevMonth(m),toMonth:st.toMonth||m,from:st.from||m+'-01',to:st.to||today}}
  const stdDef=()=>STANDARD.find(r=>r.key===s.report)||STANDARD[0];
  const whoFields=p=>`<div class="field" id="${p}WhoField"><label for="${p}Who">Whose work</label><select id="${p}Who"><option value="me">Only me</option><option value="all">All consultants (team)</option><option value="one">Choose consultant\u2026</option></select></div><div class="field" id="${p}PersonField"><label for="${p}Person">Consultant</label><select id="${p}Person"></select></div>`;
  const periodFields=p=>`<div class="field"><label for="${p}Period">Period</label><select id="${p}Period"><option value="month">One month</option><option value="months">From month \u2013 to month</option><option value="range">Date range</option><option value="all">All time</option></select></div>
      <div class="field" id="${p}MonthField"><label for="${p}Month">Month</label><input type="month" id="${p}Month"></div>
      <div class="field" id="${p}FromMonthField"><label for="${p}FromMonth">From month</label><input type="month" id="${p}FromMonth"></div>
      <div class="field" id="${p}ToMonthField"><label for="${p}ToMonth">To month</label><input type="month" id="${p}ToMonth"></div>
      <div class="field" id="${p}FromField"><label for="${p}From">From</label><input type="date" id="${p}From"></div>
      <div class="field" id="${p}ToField"><label for="${p}To">To</label><input type="date" id="${p}To"></div>`;
  function mount(config){
    api=config;o=load();s=loadJson(STD_STORE,STD_DEFAULTS);
    try{mode=localStorage.getItem(MODE_STORE)==='custom'?'custom':'standard'}catch{}
    const sec=$('reports');if(!sec)return;
    sec.innerHTML=`<style>
      #reports .rp-mode{display:inline-flex;border:1px solid #c9d6e6;border-radius:10px;overflow:hidden;margin:4px 0 14px;background:#fff}
      #reports .rp-mode button{border:0;border-radius:0;background:#fff;color:#17365d;padding:8px 16px;font-weight:600;box-shadow:none}
      #reports .rp-mode button.on{background:#17365d;color:#fff}
      #reports .rp-cards{display:grid;grid-template-columns:repeat(auto-fill,minmax(min(210px,100%),1fr));gap:8px;margin-bottom:10px}
      #reports .rp-card{display:flex;flex-direction:column;align-items:flex-start;gap:3px;text-align:left;background:#fff;color:inherit;border:1px solid #d6e0ec;border-radius:10px;padding:10px 12px;font-weight:400;box-shadow:none;cursor:pointer}
      #reports .rp-card b{font-size:13px;color:#17365d}#reports .rp-card span{font-size:12px;color:#5b6b7f}
      #reports .rp-card.on{border-color:#2f6fc0;background:#eef4fd;box-shadow:inset 0 0 0 1px #2f6fc0}
      #reports .rp-desc{font-size:12.5px;line-height:1.45;margin:0 0 12px;padding:8px 10px;background:#f6f9fd;border-radius:8px;border:1px solid var(--line)}
      #reports .rp-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(170px,100%),1fr));gap:10px}
      #reports .rp-opts{margin-top:12px;border:1px solid var(--line);border-radius:10px;padding:12px;background:#fafcff}
      #reports .rp-checks{display:flex;flex-wrap:wrap;gap:6px}#reports .rp-checks label{display:inline-flex;align-items:center;gap:5px;border:1px solid #d6e0ec;border-radius:999px;padding:4px 10px;font-size:12.5px;background:#fff;cursor:pointer;font-weight:500}
      #reports .rp-checks input{margin:0}#reports .rp-checks label.on{background:#e8f0fc;border-color:#9cb9e3}
      #reports .rp-ord{display:inline-grid;place-items:center;min-width:17px;height:17px;padding:0 4px;border-radius:999px;background:#17365d;color:#fff;font-size:11px;font-weight:700}
      #reports .rp-bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin:14px 0 8px}#reports .rp-bar .muted{margin-right:auto}
      #reports .rp-preview{max-height:calc(100vh - 285px);min-height:280px;overflow:auto;border:1px solid var(--line);border-radius:8px}#reports .rp-preview table{font-size:12.5px}
      #reports .rp-preview td,#reports .rp-preview th{white-space:nowrap;padding:6px 8px}#reports .rp-preview td.long{white-space:pre-line;min-width:220px;max-width:420px}#reports .rp-preview tr.tot td{font-weight:700;background:#eef3fa}
      #reports h4{margin:0 0 8px;font-size:13px}</style>
    <div class="panel"><div class="heading"><div><h2>Reports &amp; Excel export</h2><p class="muted">Fixed reports use a ready-made layout: pick one, choose whose work and the period, and download. Dynamic report builder is a separate workspace where you pick any fields, grouping, period and filters yourself. Reads the loaded tracker; nothing is written to the shared workbook.</p></div></div>
    <div class="rp-mode" role="tablist"><button type="button" role="tab" data-mode="standard">Fixed reports</button><button type="button" role="tab" data-mode="custom">Dynamic report builder</button></div>
    <div id="rpStd">
      <div class="rp-cards" id="rpCards">${STANDARD.map(r=>`<button type="button" class="rp-card" data-std="${r.key}"><b>${html(r.label)}</b><span>${html(r.short)}</span></button>`).join('')}</div>
      <p class="rp-desc" id="rpStdDesc"></p>
      <div class="rp-grid">${whoFields('rpS')}${periodFields('rpS')}</div>
      <div class="rp-bar"><button type="button" class="secondary" id="rpCustomise" style="padding:4px 10px;font-size:12.5px">Open in Dynamic report builder \u2192</button></div>
    </div>
    <div id="rpCustom">
      <div class="rp-grid">
        <div class="field"><label for="rpType">Report</label><select id="rpType">${Object.entries(REPORTS).map(([k,v])=>`<option value="${k}">${html(v.label)}</option>`).join('')}</select></div>
        ${whoFields('rp')}${periodFields('rp')}
        <div class="field"><label for="rpModule">Module</label><select id="rpModule"></select></div>
        <div class="field"><label for="rpProject">Project</label><select id="rpProject"></select></div>
        <div class="field"><label for="rpStatus">Current status</label><select id="rpStatus"></select></div>
        <div class="field"><label for="rpSearch">Ticket search</label><input id="rpSearch" placeholder="Number or description"></div>
      </div>
      <div class="rp-opts" id="rpOpts"></div>
      <div class="rp-bar"><label style="display:inline-flex;gap:6px;align-items:center;font-size:13px"><input type="checkbox" id="rpOnlyHours"> Only entries with hours</label><label style="display:inline-flex;gap:6px;align-items:center;font-size:13px"><input type="checkbox" id="rpExtra"> Add summary sheets (by consultant, module, day)</label><button type="button" class="secondary" id="rpSave">Save as my default</button><button type="button" class="secondary" id="rpReset">Reset</button></div>
    </div>
    <div class="rp-bar"><span class="muted" id="rpCount"></span><button type="button" id="rpDownload">\u2b07 Download Excel</button><button type="button" class="secondary" id="rpWorkbook">Open as new Excel workbook</button><span id="rpMsg" class="muted" role="status" aria-live="polite"></span></div>
    <h4>Preview <span class="muted" id="rpPreviewNote" style="font-weight:400"></span></h4><div class="rp-preview" id="rpPreview"></div></div>`;
    sec.addEventListener('change',onChange);sec.addEventListener('input',e=>{if(e.target.matches('#rpSearch'))onChange(e)});
    sec.querySelector('.rp-mode').onclick=e=>{const b=e.target.closest('[data-mode]');if(!b||b.dataset.mode===mode)return;mode=b.dataset.mode;try{localStorage.setItem(MODE_STORE,mode)}catch{}msg('');apply()};
    $('rpCards').onclick=e=>{const b=e.target.closest('[data-std]');if(!b)return;s.report=b.dataset.std;saveStd();msg('');apply()};
    $('rpCustomise').onclick=()=>{const def=stdDef(),who=def.team?'all':s.who;o={...o,module:'',project:'',status:'',search:'',onlyHours:false,includeSummary:false,...def.o(who),who,consultant:who==='one'?s.consultant:'',period:s.period||'month',month:s.month,fromMonth:s.fromMonth,toMonth:s.toMonth,from:s.from,to:s.to};mode='custom';try{localStorage.setItem(MODE_STORE,mode)}catch{}apply();msg('Copied \u201c'+stdDef().label+'\u201d into the builder. Change columns or filters, then download.')};
    $('rpDownload').onclick=()=>exportNow('download');
    $('rpWorkbook').onclick=()=>exportNow('workbook');
    $('rpSave').onclick=()=>{try{localStorage.setItem(STORE,JSON.stringify(o));msg('Saved. These choices open by default next time.')}catch{msg('Could not save in this browser.')}};
    $('rpReset').onclick=()=>{o={...DEFAULTS};try{localStorage.removeItem(STORE)}catch{}apply()};
    const actorEl=$('actor');if(actorEl){const onActor=()=>{if(!sec.classList.contains('hidden'))schedule()};actorEl.addEventListener('input',onActor);actorEl.addEventListener('change',onActor);actorEl.addEventListener('tracker-choice',onActor)}
    mounted=true;
  }
  function load(){const x=loadJson(STORE,DEFAULTS);if(!REPORTS[x.type])x.type=DEFAULTS.type;return x}
  function msg(t,err=false){const el=$('rpMsg');if(el){el.textContent=t||'';el.style.color=err?'#a33b1f':''}}
  const sel=(id,values,cur,ph)=>{const el=$(id);el.innerHTML=`<option value="">${html(ph)}</option>`+values.map(v=>`<option${norm(v)===norm(cur)?' selected':''} value="${html(v)}">${html(v)}</option>`).join('')};
  function checks(name,list,chosen){return `<div class="rp-checks" data-checks="${name}">${list.map(([k,l])=>`<label class="${chosen.includes(k)?'on':''}"><input type="checkbox" value="${k}" ${chosen.includes(k)?'checked':''}>${html(l)}</label>`).join('')}</div>`}
  const allDef=k=>`<button type="button" class="secondary" data-all="${k}" style="padding:2px 8px;font-size:12px">All</button> <button type="button" class="secondary" data-def="${k}" style="padding:2px 8px;font-size:12px">Default</button>`;
  function groupChecks(chosen){return `<div class="rp-checks" data-groups="1">${Object.entries(GROUPS).map(([k,v])=>{const i=chosen.indexOf(k);return `<label class="${i>=0?'on':''}"><input type="checkbox" value="${k}" ${i>=0?'checked':''}>${i>=0?`<b class="rp-ord">${i+1}</b>`:''}${html(v.label)}</label>`}).join('')}</div>`}
  function opts(){
    if(o.type==='effort')return `<p class="muted" style="margin:0 0 8px;font-size:12.5px">One line per ticket. Hours, days and notes count only entries inside the period. Tick <b>Consultant</b> for one line per consultant and ticket.</p><h4>Columns ${allDef('effortColumns')}</h4>${checks('effortColumns',EFF.map(c=>[c.key,c.label]),o.effortColumns)}`;
    if(o.type==='timesheet')return `<div class="rp-grid"><div class="field"><label for="rpRows">Rows</label><select id="rpRows">${Object.entries(TS_ROWS).map(([k,v])=>`<option value="${k}" ${o.rowsBy===k?'selected':''}>${v}</option>`).join('')}</select></div><div class="field"><label for="rpCols">Columns</label><select id="rpCols"><option value="day" ${o.columnsBy==='day'?'selected':''}>Each day</option><option value="week" ${o.columnsBy==='week'?'selected':''}>Each week</option><option value="month" ${o.columnsBy==='month'?'selected':''}>Each month</option></select></div></div>`;
    if(o.type==='summary')return `<p class="muted" style="margin:0 0 8px;font-size:12.5px">Click any fields to group rows in the exact column order shown (1, 2, 3\u2026), then pick the totals or notes to include.</p><h4>Group rows by <button type="button" class="secondary" data-greset="def" style="padding:2px 8px;font-size:12px">Default</button> <button type="button" class="secondary" data-greset="clear" style="padding:2px 8px;font-size:12px">Clear</button></h4>${groupChecks(o.groups||[])}<h4 style="margin-top:10px">Show values</h4>${checks('measures',Object.entries(MEASURES),o.measures)}`;
    if(o.type==='tickets')return `<div class="rp-grid"><div class="field"><label for="rpScope">Which tickets</label><select id="rpScope"><option value="worked" ${o.ticketScope==='worked'?'selected':''}>Worked on in period</option><option value="created" ${o.ticketScope==='created'?'selected':''}>Created in period</option><option value="resolved" ${o.ticketScope==='resolved'?'selected':''}>Resolved in period</option><option value="open" ${o.ticketScope==='open'?'selected':''}>Currently open</option><option value="all" ${o.ticketScope==='all'?'selected':''}>All tickets</option></select></div><div class="field"><label style="display:flex;gap:6px;align-items:center;margin-top:22px"><input type="checkbox" id="rpByPerson" ${o.byConsultant?'checked':''}> One hours column per consultant</label></div></div><h4 style="margin-top:10px">Columns ${allDef('ticketColumns')}</h4>${checks('ticketColumns',TKT.map(c=>[c.key,c.label]),o.ticketColumns)}`;
    return `<h4>Columns ${allDef('columns')}</h4>${checks('columns',ACT.map(c=>[c.key,c.label]),o.columns)}`;
  }
  // Dropdown lists change only when the loaded data changes; build them once per load.
  let lc={rows:null,options:null};
  function lists(d){
    if(lc.rows!==d.rows||lc.options!==d.options){
      const modMap=new Map(),stMap=new Map();
      for(const v of d.options?.Module||[]){const t=text(v);if(t&&!modMap.has(norm(t)))modMap.set(norm(t),t)}
      for(const v of d.options?.Status||[]){const t=text(v);if(t&&!stMap.has(norm(t)))stMap.set(norm(t),t)}
      for(const r of d.rows||[]){
        for(const m of TrackerStore.modulesFor(r,'')){const t=text(m);if(t&&!modMap.has(norm(t)))modMap.set(norm(t),t)}
        const s=text(r.Status);if(s&&!stMap.has(norm(s)))stMap.set(norm(s),s);
      }
      lc={rows:d.rows,options:d.options,mods:[...modMap.values()].sort(),statuses:[...stMap.values()],projects:d.options?.Project||[]};
    }
    return lc;
  }
  function fillPeriod(p,st,today){
    const v=periodOf(st,today);
    $(p+'Period').value=v.period;$(p+'Month').value=v.month;$(p+'FromMonth').value=v.fromMonth;$(p+'ToMonth').value=v.toMonth;$(p+'From').value=v.from;$(p+'To').value=v.to;
    $(p+'MonthField').classList.toggle('hidden',v.period!=='month');
    $(p+'FromMonthField').classList.toggle('hidden',v.period!=='months');$(p+'ToMonthField').classList.toggle('hidden',v.period!=='months');
    $(p+'FromField').classList.toggle('hidden',v.period!=='range');$(p+'ToField').classList.toggle('hidden',v.period!=='range');
  }
  function apply(){
    if(!mounted)return;
    const d=api.getData(),today=d.today||api.todayLocal();
    document.querySelectorAll('#reports [data-mode]').forEach(b=>{const on=b.dataset.mode===mode;b.classList.toggle('on',on);b.setAttribute('aria-selected',String(on))});
    $('rpStd').classList.toggle('hidden',mode!=='standard');$('rpCustom').classList.toggle('hidden',mode!=='custom');
    if(mode==='standard'){
      const def=stdDef();
      document.querySelectorAll('#rpCards [data-std]').forEach(b=>b.classList.toggle('on',b.dataset.std===def.key));
      $('rpStdDesc').innerHTML='<b>Output:</b> '+html(def.desc);
      $('rpSWho').value=def.team?'all':s.who;$('rpSWho').disabled=!!def.team;
      sel('rpSPerson',d.people,s.consultant,'Select consultant');
      $('rpSPersonField').classList.toggle('hidden',!!def.team||s.who!=='one');
      fillPeriod('rpS',s,today);
    }else{
      const L=lists(d);
      $('rpType').value=o.type;$('rpWho').value=o.who;
      sel('rpPerson',d.people,o.consultant,'Select consultant');
      sel('rpModule',L.mods,o.module,'All modules');sel('rpProject',L.projects,o.project,'All projects');sel('rpStatus',L.statuses,o.status,'All statuses');
      $('rpSearch').value=o.search||'';$('rpExtra').checked=!!o.includeSummary;$('rpOnlyHours').checked=!!o.onlyHours;
      $('rpPersonField').classList.toggle('hidden',o.who!=='one');
      fillPeriod('rp',o,today);
      $('rpOpts').innerHTML=opts();
      $('rpOpts').querySelectorAll('[data-all],[data-def]').forEach(b=>b.onclick=()=>{const k=b.dataset.all||b.dataset.def,[cat,def]=CATALOG[k];o[k]=b.dataset.all?cat.map(c=>c.key):def.slice();apply()});
      $('rpOpts').querySelectorAll('[data-greset]').forEach(b=>b.onclick=()=>{o.groups=b.dataset.greset==='def'?['consultant','month']:[];apply()});
    }
    preview();
  }
  function current(){
    const d=api.getData(),today=d.today||api.todayLocal(),me=text(api.getActor());
    if(mode==='standard'){
      const def=stdDef(),who=def.team?'all':s.who;
      return {...NEUTRAL,...def.o(who),who,consultant:who==='me'?me:who==='one'?s.consultant:'',...periodOf(s,today),std:def.key,label:def.label};
    }
    return {...o,...periodOf(o,today),consultant:o.who==='me'?me:o.who==='one'?o.consultant:''};
  }
  function onChange(e){
    const t=e.target;
    if(t.closest('[data-groups]')){const cur=(o.groups||[]).filter(k=>GROUPS[k]);o.groups=t.checked?[...cur.filter(k=>k!==t.value),t.value]:cur.filter(k=>k!==t.value);const box=t.closest('[data-groups]');box.outerHTML=groupChecks(o.groups);return schedule()}
    if(t.closest('[data-checks]')){const box=t.closest('[data-checks]'),k=box.dataset.checks;const order=(CATALOG[k]?.[0]||Object.keys(MEASURES).map(key=>({key}))).map(c=>c.key);o[k]=order.filter(x=>box.querySelector(`input[value="${x}"]`)?.checked);t.closest('label').classList.toggle('on',t.checked);return schedule()}
    const smap={rpSWho:'who',rpSPerson:'consultant',rpSPeriod:'period',rpSMonth:'month',rpSFromMonth:'fromMonth',rpSToMonth:'toMonth',rpSFrom:'from',rpSTo:'to'};
    if(smap[t.id]){s[smap[t.id]]=t.value;saveStd();if(t.id==='rpSWho'||t.id==='rpSPeriod')return apply();return schedule()}
    const map={rpType:'type',rpWho:'who',rpPerson:'consultant',rpPeriod:'period',rpMonth:'month',rpFromMonth:'fromMonth',rpToMonth:'toMonth',rpFrom:'from',rpTo:'to',rpModule:'module',rpProject:'project',rpStatus:'status',rpSearch:'search',rpRows:'rowsBy',rpCols:'columnsBy',rpScope:'ticketScope'};
    if(map[t.id]){o[map[t.id]]=t.value;if(['rpType','rpWho','rpPeriod'].includes(t.id))return apply();return schedule()}
    if(t.id==='rpExtra'){o.includeSummary=t.checked;return schedule()}
    if(t.id==='rpOnlyHours'){o.onlyHours=t.checked;return schedule()}
    if(t.id==='rpByPerson'){o.byConsultant=t.checked;return schedule()}
  }
  function schedule(){clearTimeout(timer);timer=setTimeout(preview,200)}
  function problem(c){
    if(c.who==='me'&&!c.consultant)return 'Enter your name at the top of the tracker, or choose \u201cAll consultants\u201d.';
    if(c.who==='one'&&!c.consultant)return 'Select a consultant.';
    if(c.period==='range'&&c.from&&c.to&&c.from>c.to)return '\u201cFrom\u201d must be on or before \u201cTo\u201d.';
    if(c.period==='months'&&c.fromMonth>c.toMonth)return '\u201cFrom month\u201d must be on or before \u201cTo month\u201d.';
    if(c.type==='summary'&&!(c.groups&&c.groups.length))return 'Select at least one group field.';
    if(c.type==='summary'&&!(c.measures&&c.measures.length))return 'Select at least one value to show.';
    if(c.type==='detail'&&!c.columns.length||c.type==='tickets'&&!c.ticketColumns.length||c.type==='effort'&&!c.effortColumns.length)return 'Select at least one column.';
    return '';
  }
  let last=null;
  const cellText=(v,col)=>{if(col.type==='date'&&/^\d{4}-\d{2}-\d{2}$/.test(v))return v.split('-').reverse().join('-');const x=String(v??'');return col.type==='long'&&x.length>160?x.slice(0,160)+'\u2026':x};
  function preview(){
    if(!mounted||!$('rpPreview'))return;
    const c=current(),bad=problem(c);
    if(bad){$('rpPreview').innerHTML=`<p class="empty">${html(bad)}</p>`;$('rpCount').textContent='';$('rpPreviewNote').textContent='';$('rpDownload').disabled=$('rpWorkbook').disabled=true;last=null;return}
    const t=performance.now();
    last=build(api.getData(),c,api.rowById,{actor:text(api.getActor()),preview:true});
    const m=last.main,shown=m.rows.slice(0,25);
    const row=(r,cls)=>`<tr class="${cls}">${r.map((v,j)=>`<td class="${m.columns[j]?.type==='long'?'long':''}">${html(cellText(v,m.columns[j]||{}))}</td>`).join('')}</tr>`;
    $('rpCount').textContent=`${m.rows.length-(m.boldRows?.size||0)} rows \u00b7 ${last.acts} entries \u00b7 ${last.hours} h \u00b7 ${last.sheetCount} sheets`;
    $('rpPreviewNote').textContent=(m.rows.length>25?'first 25 of '+m.rows.length+' rows':'')+(last.note?' \u00b7 '+last.note:'');
    $('rpPreview').innerHTML=m.rows.length?`<table><thead><tr>${m.columns.map(x=>`<th data-col-key="${html(x.label)}">${html(x.label)}</th>`).join('')}</tr></thead><tbody>${shown.map((r,i)=>row(r,m.boldRows?.has(i)?'tot':'')).join('')}${m.rows.length>25&&m.boldRows?.has(m.rows.length-1)?row(m.rows.at(-1),'tot'):''}</tbody></table>`:'<p class="empty">No activity for this selection.</p>';
    if(m.rows.length)globalThis.TableResizer?.enhance('rpPreview','reportsPreview',{defaults:m.columns.map(c=>c.type==='long'?260:Math.max(92,Math.round((c.width||12)*9.5)))});
    $('rpDownload').disabled=$('rpWorkbook').disabled=!m.rows.length;
    $('rpWorkbook').hidden=!api.canOpenWorkbook();
    last.ms=performance.now()-t;
  }
  function fileName(c){
    const who=c.consultant?c.consultant.replace(/[^\p{L}\p{N}]+/gu,'-'):'Team';
    const when=c.period==='month'?c.month:c.period==='months'?(c.fromMonth===c.toMonth?c.fromMonth:c.fromMonth+'_to_'+c.toMonth):c.period==='range'?(c.from+'_to_'+c.to):'All-time';
    const kind={effort:'Ticket-effort',detail:'Daily-activity',timesheet:'Timesheet',summary:'Summary',tickets:'Tickets'}[c.type]||'Report';
    return `Activity-${kind}-${who}-${when}.xlsx`.replace(/-+/g,'-');
  }
  async function exportNow(how){
    preview();if(!last)return;
    const c=current();
    try{
      msg('Building Excel file\u2026');
      const full=build(api.getData(),c,api.rowById,{actor:text(api.getActor())});
      const bytes=await TrackerXlsx.build(full.sheets),name=fileName(c);
      await api.exportFile({filename:name,base64:TrackerXlsx.base64(bytes),mode:how});
      msg(how==='workbook'?'Opened in a new Excel workbook ('+name+').':'Downloaded '+name+' ('+Math.max(1,Math.round(bytes.length/1024))+' KB). If nothing appears, use \u201cOpen as new Excel workbook\u201d.');
    }catch(e){msg((e.message||String(e))+' Try \u201cOpen as new Excel workbook\u201d.',true)}
  }
  function refresh(){if(mounted&&!$('reports').classList.contains('hidden'))apply()}
  return {mount,refresh,build,REPORTS,ACT,TKT,EFF,GROUPS,MEASURES,STANDARD};
})();
globalThis.TrackerXlsx=TrackerXlsx;globalThis.TrackerReports=TrackerReports;
if(typeof module!=='undefined')module.exports={TrackerXlsx,TrackerReports};
