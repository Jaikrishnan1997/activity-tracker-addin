'use strict';
/* Daily effort editor (shared by Fast Entry and Add / update).
   Lists every Activity History entry of one ticket by date. The person named at the top
   can correct the hours / note of their own entries and add entries for other days.
   Totals update while typing. Saving writes only the changed history rows. */
const EffortEditor=(()=>{
  const text=v=>String(v??'').trim(),norm=v=>text(v).toLowerCase();
  const html=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const fmt=n=>Number((n||0).toFixed(2)).toLocaleString('en-US',{maximumFractionDigits:2})+' h';
  const HOURS=/^\d+(\.\d{1,2})?$/;
  // '' = empty, NaN = invalid, number otherwise
  const parse=(v,allowZero=true)=>{const t=text(v);if(!t)return '';const n=Number(t);return HOURS.test(t)&&n<=24&&(allowZero||n>0)?n:NaN};
  let api=null,root=null,state=null,busy=false,armedClose=false;
  function mount(config){
    api=config;
    const css=document.createElement('style');
    css.textContent=`
      .ee-overlay{position:fixed;inset:0;z-index:9000;background:#0e1d3366;display:flex;align-items:flex-start;justify-content:center;padding:18px 10px;overflow:auto}
      .ee-overlay[hidden]{display:none}
      .ee-panel{background:#fff;border-radius:12px;box-shadow:0 18px 50px #0b1f3a40;width:min(760px,100%);padding:18px;display:flex;flex-direction:column;gap:12px}
      .ee-head{display:flex;justify-content:space-between;gap:10px;align-items:flex-start}.ee-head h2{margin:0;font-size:18px}
      .ee-close{background:#eef2f7!important;color:#19283b!important;padding:6px 10px!important}
      .ee-cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px}
      .ee-cards div{background:#f5f8fc;border-radius:8px;padding:10px}.ee-cards strong{display:block;font-size:20px;color:#173c67}
      .ee-cards .ee-mine{background:#edf7f2}.ee-cards .ee-mine strong{color:#207347}
      .ee-people{display:flex;flex-wrap:wrap;gap:6px}.ee-people span{background:#eef3fa;border-radius:999px;padding:3px 10px;font-size:12px}
      .ee-list{max-height:42vh;overflow:auto;border:1px solid var(--line,#e0e6ee);border-radius:8px}
      .ee-list table{width:100%;border-collapse:collapse;font-size:13px}.ee-list th{position:sticky;top:0;background:#f4f6fa;text-align:left;padding:7px;font-size:12px}
      .ee-list td{padding:6px 7px;border-top:1px solid #edf1f6;vertical-align:top}
      .ee-list tr.ee-me td{background:#f7fcf9}.ee-list tr.ee-changed td{background:#fff8e6}
      .ee-list tr.ee-deleted td{background:#fdf0ed;color:#8c4a3c}.ee-list tr.ee-deleted td:not(:last-child){text-decoration:line-through}
      .ee-del{padding:4px 8px!important;background:#fff!important;color:#a33b1f!important;border:1px solid #e3b5aa!important;font-size:12px!important;white-space:nowrap}
      .ee-del:disabled{opacity:.45;cursor:not-allowed}.ee-list tr.ee-deleted .ee-del{color:#1f5f9f!important;border-color:#b5c9e2!important}
      .ee-list input,.ee-add input{border:1px solid #d7dfe9;border-radius:5px;padding:5px 6px;font:inherit;font-size:13px;width:100%;box-sizing:border-box}
      .ee-list input.ee-h,.ee-add input.ee-h{width:78px}.ee-was{color:#8a6414;font-size:11.5px;display:block}
      .ee-add{border:1px dashed #b9cbe2;border-radius:8px;padding:10px;display:flex;flex-direction:column;gap:6px}
      .ee-add-row{display:grid;grid-template-columns:150px 90px 1fr auto;gap:6px;align-items:center}
      .ee-add-row button{padding:5px 9px!important}
      .ee-error{color:#a33b1f;font-size:13px;min-height:18px}
      .ee-foot{display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap;align-items:center}
      .ee-bad{border-color:#d0573b!important;background:#fff4f1!important}
      @media(max-width:560px){.ee-add-row{grid-template-columns:1fr 80px auto}.ee-add-row .ee-n{grid-column:1/-1;order:5}.ee-panel{padding:12px}}`;
    document.head.append(css);
    root=document.createElement('div');root.className='ee-overlay';root.hidden=true;root.setAttribute('role','dialog');root.setAttribute('aria-modal','true');root.setAttribute('aria-labelledby','eeTitle');
    document.body.append(root);
    root.addEventListener('input',onInput);
    root.addEventListener('click',onClick);
    root.addEventListener('keydown',e=>{if(e.key==='Escape'){e.preventDefault();close()}});
  }
  const data=()=>api.getData();
  function entriesFor(id){return api.eventsForEntry?api.eventsForEntry(id):data().events.filter(e=>e.entry_id===id)}
  function findLog(logId){return api.eventById?api.eventById(logId):data().events.find(x=>x.id===logId)}
  function open(entryId){
    if(!api||busy)return;
    const row=api.rowById(entryId);
    if(!row){api.message('Ticket not found. Refresh.',true);return}
    const actor=text(api.getActor());
    state={id:entryId,row,actor,me:norm(actor),edits:new Map(),deletes:new Set(),adds:[{key:1,date:data().today||api.todayLocal(),hours:'',note:''}],serial:1};
    armedClose=false;render();root.hidden=false;
    (root.querySelector('.ee-add input.ee-h')||root.querySelector('.ee-close')).focus();
  }
  function isOpen(){return !!state&&!root.hidden}
  function dirty(){return !!state&&(state.edits.size>0||state.deletes.size>0||state.adds.some(a=>text(a.hours)||text(a.note)))}
  function close(force=false){
    if(!state||busy)return;
    if(!force&&dirty()&&!armedClose){armedClose=true;error('You have unsaved changes. Press Close again to discard them.');return}
    state=null;root.hidden=true;root.innerHTML='';api.onClose?.();
  }
  function error(msg){const el=root.querySelector('.ee-error');if(el)el.textContent=msg||''}
  function render(){
    const {row,me,actor}=state,list=entriesFor(state.id).slice().sort((a,b)=>String(b.activity_date).localeCompare(String(a.activity_date))||String(b.saved_at).localeCompare(String(a.saved_at)));
    const people=new Map();
    for(const p of row.assignments||[])if(text(p.person))people.set(norm(p.person),text(p.person));
    for(const e of list)if(text(e.actor))people.set(norm(e.actor),text(e.actor));
    const can=!!me&&!data().readOnly;
    root.innerHTML=`<div class="ee-panel">
      <div class="ee-head"><div><h2 id="eeTitle">Daily effort · ${html(row['Ticket Number']||row['Entry ID'])}</h2><p class="muted" style="margin:4px 0 0">${html(row['Entry ID'])} · ${html(String(row['Ticket Description']||'').slice(0,120))}</p></div><button type="button" class="ee-close" data-ee="close" aria-label="Close daily effort">Close ✕</button></div>
      <div class="ee-cards"><div><span class="muted">Ticket total</span><strong data-ee-total></strong></div><div class="ee-mine"><span class="muted">${html(actor||'Your')} total on this ticket</span><strong data-ee-mine></strong></div><div><span class="muted">Entries</span><strong>${list.length}</strong></div></div>
      <div class="ee-people" data-ee-people></div>
      ${can?'':`<div class="data-notice">${me?'This workbook is read-only.':'Enter your name at the top of the tracker to change your hours.'}</div>`}
      <div class="ee-list">${list.length?`<table><thead><tr><th>Date</th><th>Consultant</th><th>Hours</th><th>Note</th><th></th></tr></thead><tbody>${list.map(e=>{
        const mine=can&&norm(e.actor)===me,ed=state.edits.get(e.id),gone=state.deletes.has(e.id),locked=ticketChanges(e);
        const hours=ed?ed.hours:(e.hours===null?'':String(e.hours)),note=ed?ed.note:e.note;
        return `<tr data-log="${html(e.id)}" class="${mine?'ee-me':''} ${ed?'ee-changed':''} ${gone?'ee-deleted':''}"><td>${html(e.activity_date)}</td><td>${html(e.actor)}${mine?' <span class="pill">You</span>':''}</td>
          <td>${mine?`<input class="ee-h" type="number" min="0" max="24" step="0.25" inputmode="decimal" data-ee="hours" value="${html(hours)}" aria-label="Hours on ${html(e.activity_date)}" ${gone?'disabled':''}><span class="ee-was" ${ed&&String(ed.hours)!==String(e.hours??'')?'':'hidden'}>was ${html(e.hours===null?'—':fmt(e.hours))}</span>`:html(e.hours===null?'—':fmt(e.hours))}</td>
          <td>${mine?`<input data-ee="note" value="${html(note)}" aria-label="Note on ${html(e.activity_date)}" ${gone?'disabled':''}>`:html(e.note||'—')}</td>
          <td>${mine?(gone?`<button type="button" class="ee-del" data-ee="delete" aria-label="Undo delete of ${html(e.activity_date)} entry">↶ Undo</button>`:`<button type="button" class="ee-del" data-ee="delete" aria-label="Delete ${html(e.activity_date)} entry" ${locked.length?`disabled title="This entry also records ticket changes (${html(locked.join(', '))}). Set its hours to 0 instead."`:'title="Delete this entry"'}>🗑 Delete</button>`):''}</td></tr>`}).join('')}</tbody></table>`:'<p class="empty" style="padding:10px">No daily entries yet for this ticket.</p>'}</div>
      ${can?`<div class="ee-add"><strong>Add effort for a day</strong>${state.adds.map(a=>`<div class="ee-add-row" data-add="${a.key}"><input type="date" data-ee="date" value="${html(a.date)}" max="${html(data().today||api.todayLocal())}" aria-label="Work date"><input class="ee-h" type="number" min="0.25" max="24" step="0.25" inputmode="decimal" data-ee="hours" placeholder="Hours" value="${html(a.hours)}" aria-label="Hours"><input class="ee-n" data-ee="note" placeholder="What did you work on? (optional)" value="${html(a.note)}" aria-label="Note"><button type="button" class="secondary" data-ee="remove-add" aria-label="Remove this day">✕</button></div>`).join('')}<div><button type="button" class="secondary" data-ee="add-row">+ Another day</button></div></div>`:''}
      <div class="ee-error" role="status" aria-live="polite"></div>
      <div class="ee-foot"><span class="muted" data-ee-summary style="margin-right:auto"></span><button type="button" class="secondary" data-ee="close">Cancel</button>${can?'<button type="button" data-ee="save">Save effort</button>':''}</div>
    </div>`;
    totals();
  }
  const ticketChanges=e=>Object.keys(e.changes||{}).filter(k=>!['Effort Hours','Deleted','Notice'].includes(k));
  // Recompute totals and validation from the base entries plus pending edits / adds.
  function compute(){
    const {me,id}=state,base=entriesFor(id);let total=0,mine=0,bad=false,changes=0;
    const per=new Map();
    for(const e of base){
      const ed=state.edits.get(e.id);let h=e.hours??0;
      if(state.deletes.has(e.id)){changes++;continue}
      if(ed){const v=parse(ed.hours);if(Number.isNaN(v))bad=true;else h=v===''?0:v;changes++}
      total+=h;if(norm(e.actor)===me)mine+=h;
      const k=norm(e.actor);per.set(k,(per.get(k)||0)+h);
    }
    for(const a of state.adds){
      if(!text(a.hours)&&!text(a.note))continue;
      const v=parse(a.hours,false);if(Number.isNaN(v)||v===''){bad=true;continue}
      if(!a.date||a.date>(data().today||api.todayLocal()))bad=true;
      total+=v;mine+=v;per.set(me,(per.get(me)||0)+v);changes++;
    }
    return {total,mine,bad,changes,per};
  }
  // Your hours per day across all tickets, after these changes, must not exceed 24.
  // Only days touched by this change are checked, and only an increase is blocked, so
  // older data that is already over 24 h can still be corrected downwards.
  function dayCheck(){
    const {me}=state,touched=new Set(),before=new Map(),after=new Map();
    const byId=new Map(entriesFor(state.id).map(e=>[e.id,e]));
    for(const id of state.edits.keys()){const e=byId.get(id);if(e)touched.add(e.activity_date)}
    for(const a of state.adds)if(Number.isFinite(parse(a.hours,false)))touched.add(a.date);
    if(!touched.size)return '';
    let minD='',maxD='';
    for(const d of touched){if(!minD||d<minD)minD=d;if(!maxD||d>maxD)maxD=d}
    const candidateEvents=api.eventsInRange?api.eventsInRange([minD,maxD],state.actor,false):data().events;
    for(const e of candidateEvents){
      if(norm(e.actor)!==me||!touched.has(e.activity_date))continue;
      let h=e.hours??0;before.set(e.activity_date,(before.get(e.activity_date)||0)+h);
      const ed=e.entry_id===state.id?state.edits.get(e.id):null;
      if(ed){const v=parse(ed.hours);h=Number.isFinite(v)?v:0}
      if(e.entry_id===state.id&&state.deletes.has(e.id))h=0;
      after.set(e.activity_date,(after.get(e.activity_date)||0)+h);
    }
    for(const a of state.adds){const v=parse(a.hours,false);if(Number.isFinite(v))after.set(a.date,(after.get(a.date)||0)+v)}
    for(const [d,h] of after)if(h>24&&h>(before.get(d)||0))return 'Your hours on '+d+' would total '+fmt(h)+' across all tickets (over 24 h). Adjust before saving.';
    return '';
  }
  function totals(){
    if(!state||!root.querySelector('[data-ee-total]'))return;
    const c=compute();
    root.querySelector('[data-ee-total]').textContent=fmt(c.total);
    root.querySelector('[data-ee-mine]').textContent=fmt(c.mine);
    const names=new Map();for(const p of state.row.assignments||[])if(text(p.person))names.set(norm(p.person),text(p.person));for(const e of entriesFor(state.id))if(text(e.actor))names.set(norm(e.actor),text(e.actor));
    root.querySelector('[data-ee-people]').innerHTML=[...names].map(([k,n])=>`<span>${html(n)} · ${fmt(c.per.get(k)||0)}</span>`).join('');
    const sum=root.querySelector('[data-ee-summary]');if(sum)sum.textContent=c.changes?c.changes+' change'+(c.changes===1?'':'s')+' not saved':'';
    const day=c.bad?'':dayCheck();
    const save=root.querySelector('[data-ee=save]');if(save)save.disabled=busy||!c.changes||c.bad||!!day||!api.isAvailable();
    if(!busy)error(c.bad?'Hours must be a number from 0 to 24 (max 2 decimals); new days need hours above 0 and a date not in the future.':day);
    root.querySelectorAll('[data-ee=hours]').forEach(el=>{const tr=el.closest('[data-add]');el.classList.toggle('ee-bad',Number.isNaN(parse(el.value,!tr))||(tr&&!!text(tr.querySelector('[data-ee=note]').value)&&!text(el.value)))});
  }
  function onInput(e){
    if(!state||busy)return;armedClose=false;
    const t=e.target,kind=t.dataset.ee;if(!kind)return;
    const add=t.closest('[data-add]');
    if(add){const a=state.adds.find(x=>String(x.key)===add.dataset.add);if(a)a[kind]=t.value;totals();return}
    const tr=t.closest('[data-log]');if(!tr)return;
    const e0=findLog(tr.dataset.log);if(!e0)return;
    const cur=state.edits.get(e0.id)||{hours:e0.hours===null?'':String(e0.hours),note:e0.note};
    cur[kind]=t.value;
    const same=(text(cur.hours)===''?'':Number(cur.hours))===(e0.hours===null?'':e0.hours)&&text(cur.note)===text(e0.note);
    if(same)state.edits.delete(e0.id);else state.edits.set(e0.id,cur);
    tr.classList.toggle('ee-changed',!same);
    const was=tr.querySelector('.ee-was');if(was)was.hidden=same||String(text(cur.hours)===''?'':Number(cur.hours))===String(e0.hours??'');
    totals();
  }
  function onClick(e){
    if(e.target===root){close();return}
    const b=e.target.closest('[data-ee]');if(!b||b.tagName!=='BUTTON'||busy)return;
    const k=b.dataset.ee;
    if(k==='close')close();
    else if(k==='add-row'){state.adds.push({key:++state.serial,date:data().today||api.todayLocal(),hours:'',note:''});render();root.querySelector(`[data-add="${state.serial}"] .ee-h`)?.focus()}
    else if(k==='remove-add'){const key=b.closest('[data-add]').dataset.add;state.adds=state.adds.filter(a=>String(a.key)!==key);if(!state.adds.length)state.adds.push({key:++state.serial,date:data().today||api.todayLocal(),hours:'',note:''});render()}
    else if(k==='save')save();
    else if(k==='delete'){
      const id=b.closest('[data-log]').dataset.log;
      if(state.deletes.has(id))state.deletes.delete(id);else{state.deletes.add(id);state.edits.delete(id)}
      armedClose=false;render();root.querySelector(`[data-log="${CSS.escape(id)}"] [data-ee=delete]`)?.focus();
    }
  }
  async function save(){
    const c=compute();if(c.bad||!c.changes||dayCheck())return totals();
    if(!api.isAvailable())return error('Wait until Excel finishes refreshing or saving, then retry.');
    const deletes=[...state.deletes].map(id=>{const e=findLog(id);return {log_id:id,sheet_row:e.sheet_row,original_entry_id:e.original_entry_id||'',old_hours:e.hours===null?'':e.hours,old_note:e.note}});
    const updates=[...state.edits].filter(([id])=>!state.deletes.has(id)).map(([id,ed])=>{const e=findLog(id);return {log_id:id,sheet_row:e.sheet_row,original_entry_id:e.original_entry_id||'',hours:ed.hours,old_hours:e.hours===null?'':e.hours,note:ed.note,old_note:e.note}});
    const adds=state.adds.filter(a=>text(a.hours)).map(a=>({activity_date:a.date,hours:a.hours,note:a.note}));
    busy=true;api.setSaving(true);root.querySelectorAll('input,button').forEach(el=>el.disabled=true);error('Saving effort to Excel…');
    let done=false;
    try{
      const result=await api.getStore().saveEffort({actor:state.actor,entry_id:state.id,sheet_row:state.row.sheet_row,updates,adds,deletes});
      if(!result?.ok){error(result?.warning||'Refresh and check Activity History before retrying.');return}
      api.applyEffortResult(result);
      done=true;
      const added=adds.reduce((n,a)=>n+Number(a.hours),0);
      const parts=[];if(updates.length)parts.push(updates.length+' entr'+(updates.length===1?'y':'ies')+' corrected');if(deletes.length)parts.push(deletes.length+' deleted');if(adds.length)parts.push(fmt(added)+' added');
      api.message('Effort saved for '+(state.row['Ticket Number']||state.id)+': '+parts.join(', ')+'.');
    }catch(e){error(e.message||String(e))}
    finally{
      busy=false;api.setSaving(false);
      if(done){state=null;root.hidden=true;root.innerHTML='';api.onClose?.()}
      else if(state){root.querySelectorAll('input,button').forEach(el=>el.disabled=false);totals()}
    }
  }
  return {mount,open,close:()=>close(true),isOpen,dirty,busy:()=>busy};
})();
globalThis.EffortEditor=EffortEditor;
