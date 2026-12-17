'use strict';
const FastEntry=(()=>{
  const id=k=>document.getElementById(k), text=v=>String(v??'').trim(), norm=v=>text(v).toLowerCase();
  const html=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const fields=['Ticket Number','Ticket Description','Created Date','Type','assignments','Status','Pending With','Requested by','Project','Brief Description','Pending With Business Date','Resolved Date'];
  const lists=['Type','Status','Pending With','Requested by','Project'];
  const required=['Ticket Number','Ticket Description','Created Date','Type'];
  const pairs=r=>r.assignments||TrackerStore.legacyPairs(r);
  const blank=v=>['','-','unknown','not specified'].includes(norm(v));
  const missing=(r,k)=>k==='Pending With'&&TrackerStore.classify(r.Status)!=='Open'?false:k==='assignments'?!!r.assignment_review||!pairs(r).length||pairs(r).some(p=>blank(p.module)||blank(p.person)):blank(r[k]);
  const core=[...required,'assignments','Status','Pending With','Requested by','Project'];
  const drafts=new Map(),limit=200,pageSize=25;
  let api,busy=false,page=0,serial=0,visible=[],stamp='',uncertain=null;
  const data=()=>api.getData();
  function options(list,current='',placeholder='Select'){
    const choices=new Map();
    for(const v of [...list,current])if(text(v))choices.set(norm(v),v);
    return '<option value="">'+html(placeholder)+'</option>'+[...choices.values()].map(v=>'<option'+(v===current?' selected':'')+' value="'+html(v)+'">'+html(v)+'</option>').join('');
  }
  function mount(config){
    api=config;
    id('fast').innerHTML=`
    <style>
      #fast fieldset{min-width:0;padding:0;margin:0;border:0}
      #fast .filters{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(145px,100%),1fr));gap:8px}
      #fast .field{min-width:0}#fast .field>*{max-width:100%;width:100%}
      #fast button{padding:7px 10px;font-size:13px}
      #fast .fe-bar{display:flex;align-items:center;flex-wrap:wrap;gap:6px;margin:12px 0}
      #fastCount{font-size:13px;font-weight:650;margin-right:auto}
      #fastGrid{overflow:auto;max-height:57vh;border:1px solid var(--line);border-radius:8px}
      #fast table{border-collapse:separate;border-spacing:0;width:max-content;min-width:100%}
      #fast td{padding:5px;white-space:normal;background:#fff;border-right:1px solid var(--line)}
      #fast th{padding:10px;z-index:2}#fast td:first-child{min-width:95px;max-width:110px;padding:8px;font-weight:650}
      #fast tr.fe-changed td{background:#fff8e6}#fast tr.fe-changed td:first-child{box-shadow:inset 3px 0 #ce8618}
      #fast td :is(select,input,textarea){border:1px solid #d7dfe9;border-radius:5px;padding:6px;font-size:13px;width:150px;min-height:34px;background:white;color:inherit}
      #fast td textarea{width:255px;resize:vertical;display:block;font:inherit;font-size:13px}
      #fast td :focus-visible{outline:2px solid var(--blue);outline-offset:-1px}
      #fast .fe-pair{display:flex;gap:4px;margin-bottom:3px}
      #fast td button{padding:4px 7px;font-size:12px}
      #fast td button:is([data-act=undo],[data-act=manage],[data-act=existing]){margin-top:5px;display:block}
      #fast td button[hidden],#fast [hidden]{display:none}
      #fastNote{font-size:13px;line-height:1.5;margin-bottom:8px;overflow-wrap:anywhere}
      #fastNote.error,#fast .fe-alert{color:#a33b1f}
      @media(min-width:620px){#fast tr>:first-child{position:sticky;left:0;z-index:1;border-right:1px solid #cdd8e5}#fast th:first-child{z-index:3}}
    </style>
    <div class="panel"><fieldset id="fastControls">
    <div class="heading"><div><h2>Fast Entry</h2><p class="muted">Edit ticket details without logging work. New rows need a number, description, created date and type.</p></div></div>
    <div class="filters" id="fastFilters">
    <div class="field"><label for="fastPerson">Consultant</label><select id="fastPerson"></select></div>
    <div class="field"><label for="fastFrom">Created from</label><input type="date" id="fastFrom"></div>
    <div class="field"><label for="fastTo">Created to</label><input type="date" id="fastTo"></div>
    <div class="field"><label for="fastStatus">Status</label><select id="fastStatus"></select></div>
    <div class="field"><label for="fastMissing">Missing details</label><select id="fastMissing"><option value="">All tickets</option><option value="any">Any core detail</option><option value="either">Number or description</option>${core.map(k=>`<option value="${k}">${k==='assignments'?'Module / consultant':k}</option>`).join('')}</select></div>
    <button type="button" class="secondary" id="fastClear">Clear filters</button></div>
    <div class="fe-bar"><span id="fastCount" aria-live="polite"></span><button id="fastAdd" class="secondary">+ New row</button><button id="fastReview" class="secondary">Review changes</button><button id="fastReset" class="secondary">Discard all</button><button id="fastSave">Save changed rows</button></div>
    <div id="fastConfirm" hidden>Discard all unsaved rows across all pages? <button id="fastDiscard">Discard changes</button> <button class="secondary" id="fastCancel">Keep editing</button></div>
    <p id="fastNote" role="status"></p>
    <div id="fastGrid" tabindex="0" role="region" aria-label="Editable tickets"></div>
    <div class="fe-bar"><span class="muted" id="fastRange" style="margin-right:auto"></span><button class="secondary" id="fastPrev">Previous</button><button class="secondary" id="fastNext">Next</button></div>
    <p class="muted">Filters use saved values. New rows stay visible. Saving includes changes on all pages and under other filters. Scroll across for more fields.</p>
    </fieldset></div>`;
    id('fastFilters').onchange=()=>draw(0);
    id('fastClear').onclick=()=>{id('fastFilters').querySelectorAll('input,select').forEach(el=>el.value='');draw(0)};
    id('fastNext').onclick=()=>draw(page+1);
    id('fastPrev').onclick=()=>draw(page-1);
    id('fastReset').onclick=()=>id('fastConfirm').hidden=false;
    id('fastCancel').onclick=()=>id('fastConfirm').hidden=true;
    id('fastDiscard').onclick=()=>{drafts.clear();note('');draw(0)};
    id('fastSave').onclick=save;
    id('fastReview').onclick=()=>{review=!review;draw(0)};
    id('fastAdd').onclick=()=>{
      drafts.set('new:'+ ++serial,{base:null,label:'New '+serial,changes:{'Created Date':data().today||api.todayLocal()}});
      draw(0);id('fastGrid').querySelector('input').focus();
    };
    const grid=id('fastGrid');
    grid.oninput=e=>{if(e.target.tagName!=='SELECT')change(e.target)};
    grid.onchange=e=>change(e.target);
    grid.onclick=click;
    window.addEventListener('beforeunload',e=>{if(drafts.size||busy){e.preventDefault();e.returnValue=''}});
    refresh();
  }
  let review=false;
  function note(msg,error=false){id('fastNote').textContent=msg;id('fastNote').classList.toggle('error',error)}
  function refresh(){
    if(!api||busy||id('fast').classList.contains('hidden'))return;
    if(uncertain&&uncertain!==data()){uncertain=null;note('Check the refreshed tickets against your drafts before retrying. Discard any already saved rows.',true)}
    const {rows,options:lists,people,readOnly}=data();
    // A periodic read of the same workbook must leave focus, selection and scrolling intact.
    const next=JSON.stringify([lists,people,readOnly,rows.map(r=>[r['Entry ID'],r.revision,r.assignment_revision])]);
    if(next===stamp){update();return;}
    stamp=next;
    id('fastPerson').innerHTML=options(['(Unassigned)',...people],id('fastPerson').value,'All consultants');
    id('fastStatus').innerHTML=options(['(Not recorded)',...(lists.Status||[]),...rows.map(r=>r.Status)],id('fastStatus').value,'All statuses');
    draw(page);
  }
  function filterRows(){
    const person=id('fastPerson').value,status=id('fastStatus').value,k=id('fastMissing').value;
    const bounds=[id('fastFrom').value,id('fastTo').value];
    const invalid=bounds[0]&&bounds[1]&&bounds[0]>bounds[1];
    const rows=invalid?[]:data().rows.filter(r=>
      (person==='(Unassigned)'?!pairs(r).some(p=>!blank(p.person)):TrackerStore.assigned(r,person))&&
      (!status||(status==='(Not recorded)'?!text(r.Status):norm(status)===norm(r.Status)))&&
      api.dateMatch(r,'Created',bounds)&&
      (!k||(k==='any'?core.some(f=>missing(r,f)):k==='either'?required.slice(0,2).some(f=>missing(r,f)):missing(r,k))));
    return {rows,invalid};
  }
  function select(k,v,label,placeholder='Select',disabled=false){
    return `<select data-field="${k}" aria-label="${html(label)}" ${disabled?'disabled':''}>${options(data().options[k]||[],v,placeholder)}</select>`;
  }
  function pairRow(p,label){
    return `<div class="fe-pair">${select('Module',p.module,label+' Module','Module')}${select('Assigned To',p.person,label+' Consultant','Consultant')}<button class="secondary" data-act="remove" aria-label="Remove assignment">×</button></div>`;
  }
  function cell(k,r,label){
    const v=r[k]??'',name=label+' '+k;
    if(k==='assignments'){
      const list=pairs(r);
      return (r.assignment_review?`<div class="fe-alert">${html(r.assignment_review)}</div>`:'')+
        (list.length?list:[{}]).map(p=>pairRow(p,label)).join('')+'<button class="secondary" data-act="pair">+ Assignment</button>';
    }
    const state=TrackerStore.classify(r.Status);
    if(k==='Pending With')return select(k,state==='Done'?'-':v,name,state==='Open'?'Select':'Not applicable',state!=='Open');
    if(lists.includes(k))return select(k,v,name);
    const attrs=`data-field="${k}" aria-label="${html(name)}"`;
    if(k.endsWith('Description'))return `<textarea ${attrs} rows="2">${html(v)}</textarea>`;
    const date=k.endsWith(' Date');
    const valid=!date||!v||(/^\d{4}-\d{2}-\d{2}$/.test(v)&&!isNaN(Date.parse(v))&&new Date(v).toISOString().slice(0,10)===v);
    return `<input type="${date&&valid?'date':'text'}" ${attrs} value="${html(k==='Pending With Business Date'&&state==='Done'?'':v)}" ${k==='Pending With Business Date'&&state!=='Open'?'disabled':''}>${valid?'':'<div class="fe-alert">Use YYYY-MM-DD</div>'}`;
  }
  function duplicate(row,ref){
    const key=TrackerStore.ticketKey(ref);
    if(!key)return null;
    return (data().maintenanceRows||data().rows).find(r=>r['Entry ID']!==row.base?.['Entry ID']&&TrackerStore.ticketKey(r['Ticket Number'])===key);
  }
  function draw(target){
    if(!drafts.size)review=false;
    const {rows,invalid}=filterRows();
    const added=[...drafts.keys()].filter(k=>!drafts.get(k).base).reverse();
    const entries=review?[...drafts.keys()].reverse():[...added,...rows.map(r=>'id:'+r['Entry ID'])];
    const byId=new Map(rows.map(r=>['id:'+r['Entry ID'],r]));
    page=Math.max(0,Math.min(target,Math.ceil(entries.length/pageSize)-1));
    const first=page*pageSize;
    visible=entries.slice(first,first+pageSize).map(key=>drafts.has(key)?{key,...drafts.get(key)}:{key,base:byId.get(key),label:byId.get(key)['Entry ID'],changes:{}});
    const grid=id('fastGrid');
    grid.innerHTML=visible.length?`<table><thead><tr><th>Entry ID</th>${fields.map(k=>'<th>'+(k==='assignments'?'Module &amp; consultant':k)+'</th>').join('')}</tr></thead><tbody>${visible.map(({key,base,label,changes},i)=>{
      const r={...base,...changes};
      return `<tr data-index="${i}" class="${drafts.has(key)?'fe-changed':''}"><td>${html(label)}<br><button data-act="undo" class="secondary" ${drafts.has(key)?'':'hidden'}>${base?'Undo row':'Remove'}</button>${base?'<button class="secondary" data-act="manage">Remove / merge</button>':'<button class="secondary" data-act="existing" '+(duplicate({base},r['Ticket Number'])?'':'hidden')+'>Open existing</button>'}</td>${fields.map(k=>'<td>'+cell(k,r,label)+'</td>').join('')}</tr>`;
    }).join('')}</tbody></table>`:'<p class="empty">No matching tickets.</p>';
    grid.scrollTop=0;
    if(data().readOnly)grid.querySelectorAll('input,textarea,select,button').forEach(el=>el.disabled=!(el.dataset.act==='manage'&&data().maintenanceAllowed));
    id('fastRange').textContent=invalid&&!review?'Created from must be on or before Created to.':(entries.length?`${first+1}–${first+visible.length} of `:'')+entries.length+(review?' changed rows':' rows');
    id('fastPrev').disabled=!first;id('fastNext').disabled=first+pageSize>=entries.length;
    update();
  }
  function update(){
    const count=drafts.size,hidden=count-visible.filter(r=>drafts.has(r.key)).length;
    id('fastCount').textContent=count+' unsaved'+(hidden?' · '+hidden+' outside this page':'');
    id('fastSave').disabled=!count||!!data().readOnly||count>limit||!!uncertain||busy||!api.isAvailable();
    id('fastAdd').disabled=!!data().readOnly||count>=limit;
    id('fastReset').disabled=!count;
    id('fastConfirm').hidden=true;
    id('fastReview').disabled=!count&&!review;
    id('fastReview').textContent=review?'Back to tickets':'Review changes';
    if(count>limit)note('Save up to 200 rows at once. Undo excess rows first.',true);
  }
  function click(e){
    const btn=e.target.closest('button[data-act]');if(!btn||busy)return;
    const row=visible[btn.closest('tr').dataset.index];
    if(btn.dataset.act==='manage'){api.openManage?.(row.label,row.changes['Ticket Number']||row.base?.['Ticket Number']||'',drafts.has(row.key));return}
    if(btn.dataset.act==='existing'){const match=duplicate(row,row.changes['Ticket Number']);if(match)api.openExisting?.(match['Entry ID']);return}
    if(btn.dataset.act==='undo'){drafts.delete(row.key);draw(page);return}
    if(btn.dataset.act==='pair'){
      btn.insertAdjacentHTML('beforebegin',pairRow({},row.label));
      btn.previousElementSibling.querySelector('select').focus();return;
    }
    const td=btn.closest('td');
    btn.closest('.fe-pair').remove();
    if(!td.querySelector('select'))td.querySelector('button').insertAdjacentHTML('beforebegin',pairRow({},row.label));
    change(td.querySelector('select'));
  }
  function change(el){
    const tr=el.closest('tr');if(!tr||busy)return;
    const row=visible[tr.dataset.index],{key,base,label,changes}=row;
    if(el.closest('.fe-pair')){
      const next=[...tr.querySelectorAll('.fe-pair')].map(p=>({module:p.firstElementChild.value,person:p.children[1].value})).filter(p=>p.module||p.person);
      if(JSON.stringify(next)===JSON.stringify(pairs(base||{})))delete changes.assignments;
      else changes.assignments=next;
    }else{
      const k=el.dataset.field;
      if(el.value===(base?.[k]??''))delete changes[k];else changes[k]=el.value;
      if(k==='Status'){
        const state=TrackerStore.classify(el.value);
        const owner=tr.querySelector('[data-field="Pending With"]'),date=tr.querySelector('[data-field="Pending With Business Date"]');
        if(state!=='Open'){
          const value=state==='Done'?'-':'';
          if(value===(base?.['Pending With']??''))delete changes['Pending With'];else changes['Pending With']=value;
          if(base?.['Pending With Business Date'])changes['Pending With Business Date']='';else delete changes['Pending With Business Date'];
          if(owner){owner.innerHTML=options(data().options['Pending With']||[],value,'Not applicable');owner.value=value;}
          if(date)date.value='';
        }
        if(owner)owner.disabled=state!=='Open';if(date)date.disabled=state!=='Open';
      }
    }
    const dirty=!base||!!Object.keys(changes).length;
    if(dirty)drafts.set(key,{base,label,changes});else drafts.delete(key);
    tr.classList.toggle('fe-changed',dirty);tr.querySelector('[data-act=undo]').hidden=!dirty;
    if(!uncertain){
      const match=duplicate(row,changes['Ticket Number']??base?.['Ticket Number']);
      const open=tr.querySelector('[data-act=existing]');if(open)open.hidden=!match;
      note(match?'Ticket number already exists on '+match['Entry ID']+'. '+(base?'Use Remove / merge to combine the duplicate safely, or undo this change.':'Open the existing ticket and log your own effort instead.'): '',!!match);
    }
    update();
  }
  function buildEdits(){
    const latest=new Map(data().rows.map(r=>[r['Entry ID'],r]));
    return [...drafts.values()].map(({base,label,changes})=>{
      const current=latest.get(label);
      if(base&&(!current||current.revision!==base.revision||current.assignment_revision!==base.assignment_revision))
        throw Error(label+' changed in Excel. Copy your edits, undo that row and reapply them to the refreshed ticket.');
      for(const k of required)if((!base||k in changes)&&!text(changes[k]))throw Error(label+' needs a value for '+k+'.');
      const edit=base?{mode:'edit',entry_id:label,revision:base.revision,assignment_revision:base.assignment_revision||''}:{mode:'add'};
      if('assignments' in changes){
        try{TrackerStore.cleanPairs(changes.assignments,{strict:true})}catch(e){throw Error(label+' · '+e.message)}
      }
      return {...edit,...changes};
    });
  }
  async function save(){
    if(busy||uncertain||!drafts.size||drafts.size>limit||data().readOnly)return;
    if(!api.isAvailable())return note('Wait until Excel finishes refreshing or saving, then retry.',true);
    const actor=text(api.getActor());
    if(!actor)return note('Enter your name in Updated by before saving.',true);
    let edits;
    try{edits=buildEdits()}catch(e){return note(e.message,true)}
    busy=true;api.setSaving(true);id('fastControls').disabled=true;
    note('Saving changes to Excel…');
    try{
      const result=await api.getStore().saveBatch({actor,edits});
      if(!result?.ok){
        uncertain=data();
        return note(result?.warning||'Refresh and check Excel for partial changes before retrying.',true);
      }
      drafts.clear();review=false;stamp='';
      await api.applyBatchResult(result);
      const msg='Saved '+edits.length+(edits.length===1?' row.':' rows.')+(result.warning?' '+result.warning:'');
      note(msg);api.message(msg);
    }catch(e){
      if(drafts.size&&/save result was not received|verify the ticket|refresh.*before.*retry/i.test(e.message||''))uncertain=data();
      note(drafts.size?(e.message||String(e)):'Rows saved. Refresh to see the changes. '+e.message,true);
    }finally{
      busy=false;api.setSaving(false);id('fastControls').disabled=false;
      refresh();update();
    }
  }
  return {mount,refresh,discardRow(id){drafts.delete('id:'+id);stamp='';refresh()},dirty:()=>drafts.size>0,saving:()=>busy};
})();

globalThis.FastEntry=FastEntry;
