'use strict';
/* Archive/merge UI; the lifecycle ledger keeps original records and raw work logs. */
const TicketMaintenance=(()=>{
  const $=id=>document.getElementById(id),esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  let api,busy=false,sourceId='',targetHint='',confirmedRevision='',draftWarning=false,lastKept='',srcCacheRef=null,srcCacheOpts=null;
  const rows=()=>api.getData().maintenanceRows||api.getData().rows||[];
  const title=r=>[r['Entry ID'],r['Ticket Number']||'No client number',r['Ticket Description']||'No description'].join(' · ');
  function opts(r,selected,empty){return '<option value="">'+esc(empty)+'</option>'+r.map(x=>'<option value="'+esc(x['Entry ID'])+'" '+(x['Entry ID']===selected?'selected':'')+'>'+esc(title(x))+'</option>').join('')}
  function bindSourceSelect(el,allRows,selectedObj){
    if(allRows.length<=400){el.trackerSource=null;el.innerHTML=opts(allRows,selectedObj?.['Entry ID']||'','Select an entry');return}
    if(srcCacheRef!==allRows){srcCacheRef=allRows;srcCacheOpts=null}
    el.trackerSource=()=>srcCacheOpts||(srcCacheOpts=[{value:'',label:'Select an entry',disabled:false},...allRows.map(x=>({value:x['Entry ID'],label:title(x),disabled:false}))]);
    el.innerHTML='<option value="">Select an entry</option>'+(selectedObj?'<option value="'+esc(selectedObj['Entry ID'])+'" selected>'+esc(title(selectedObj))+'</option>':'');
  }
  const find=id=>rows().find(r=>r['Entry ID']===id);
  function candidates(source){const key=TrackerStore.ticketKey(source?.['Ticket Number']);return rows().filter(r=>r['Entry ID']!==source?.['Entry ID']&&TrackerStore.ticketKey(r['Ticket Number'])&&(!key||TrackerStore.ticketKey(r['Ticket Number'])===key))}
  function summary(r){
    if(!r)return '<p class="muted">Select a ticket to review its details.</p>';
    const people=r.assignments?.map(p=>[p.module,p.person].filter(Boolean).join(' · ')).join(', ')||r['Assigned To']||'Unassigned';
    const logs=r.history_count??api.getData().events.filter(e=>e.entry_id===r['Entry ID']).length;
    
    return '<strong>'+esc(r['Ticket Number']||'Number not recorded')+' · '+esc(r['Entry ID'])+'</strong><p>'+esc(r['Ticket Description']||'No description')+'</p><p class="muted">Status: '+esc(r.Status||'Not recorded')+' · '+esc(people)+' · '+logs+' history rows'+(logs?' (effort preserved on merge)':'')+'</p>';
  }
  function mount(config){
    api=config;
    $('manage').innerHTML=`<div class="panel"><div class="heading"><div><h2>Manage entries</h2><p class="muted">Remove unused entries or merge duplicate records into one client ticket.</p></div><button type="button" class="secondary" id="manageBack">Back to tickets</button></div>
    <div id="manageUnavailable" class="data-notice hidden"></div><div class="grid">
      <div class="field wide"><label for="manageSource">Entry to remove *</label><select id="manageSource"></select></div>
      <div class="field wide"><div id="manageSourceSummary" class="manage-preview"></div></div>
      <div class="field"><label for="manageMode">Action</label><select id="manageMode"><option value="merge">Merge into existing ticket</option><option value="archive">Archive unused entry</option></select></div>
      <div class="field" style="grid-column:span 2" id="manageTargetField"><label for="manageTarget">Ticket to keep *</label><select id="manageTarget"></select></div>
      <div class="field wide" id="manageTargetPreview"><div id="manageTargetSummary" class="manage-preview"></div></div>
      <div class="field wide"><label for="manageReason">Reason *</label><textarea id="manageReason" maxlength="1000" placeholder="e.g. Duplicate import; keep the original client ticket"></textarea></div>
    </div><p id="manageRule" class="muted" style="margin:12px 0"></p><div id="manageDraft" class="data-notice hidden">Unsaved Fast Entry changes for this removed row will be discarded. Its saved details will be preserved. Other drafts are retained.</div>
    <label class="inline" style="margin:14px 0;align-items:flex-start"><input type="checkbox" id="manageConfirm" style="width:auto;margin-top:2px"> I confirm the selected entry and the ticket to retain (if merging). This removes the source from active application records.</label>
    <div class="toolbar"><button type="button" id="manageSave">Merge &amp; archive</button><button type="button" class="secondary" id="manageOpen" disabled>Open retained ticket</button></div><p id="manageMessage" role="status" class="muted" style="margin-top:12px"></p>
    <p class="muted" style="margin-top:12px">Original Tracker rows and Activity History remain in Excel. The Ticket Lifecycle worksheet records who removed each entry, when, why and which ticket retains the history.</p></div>`;
    $('manageBack').onclick=()=>api.show('records');
    $('manageSource').onchange=()=>{sourceId=$('manageSource').value;targetHint='';draftWarning=false;$('manageConfirm').checked=false;render(true)};
    $('manageMode').onchange=()=>{$('manageConfirm').checked=false;render(false)};
    $('manageTarget').onchange=()=>{$('manageConfirm').checked=false;render(false)};
    $('manageConfirm').onchange=update;$('manageReason').oninput=update;
    $('manageSave').onclick=save;
    $('manageOpen').onclick=()=>{const id=$('manageTarget').value||lastKept;if(id)api.openTicket(id)};
  }
  function open(id='',hint='',hasDraft=false){
    sourceId=id;targetHint=hint;lastKept='';draftWarning=hasDraft;$('manageConfirm').checked=false;$('manageReason').value='';$('manageMessage').textContent='';
    api.show('manage');render(true);
  }
  function render(reset=false){
    if(!api||busy||$('manage').classList.contains('hidden'))return;
    const d=api.getData(),allRows=rows(),source=find(sourceId);
    bindSourceSelect($('manageSource'),allRows,source);
    $('manageSource').value=source?sourceId:'';
    $('manageSourceSummary').innerHTML=summary(source);
    let candidatesList=source?candidates(source):[];
    let chosen=$('manageTarget').value;
    if(reset){const match=candidatesList.find(r=>TrackerStore.ticketKey(r['Ticket Number'])===TrackerStore.ticketKey(targetHint));chosen=match?.['Entry ID']||(!targetHint&&candidatesList.length===1?candidatesList[0]['Entry ID']:'');$('manageMode').value=chosen||source?.history_count?'merge':'archive'}
    const merge=$('manageMode').value==='merge';
    $('manageTarget').innerHTML=opts(candidatesList,chosen,'Select the ticket to keep');$('manageTarget').value=candidatesList.some(r=>r['Entry ID']===chosen)?chosen:'';
    const target=find($('manageTarget').value);
    $('manageTargetField').classList.toggle('hidden',!merge);$('manageTargetPreview').classList.toggle('hidden',!merge);
    $('manageTargetSummary').innerHTML=summary(target);
    $('manageRule').textContent=merge?'The retained ticket keeps its number, description and status. Module/consultant assignments are combined; previous effort is attributed to the original consultant under the retained ticket. The source is archived.':'Only an entry without recorded activity history can be archived alone. If work was logged, merge into the correct ticket.';
    $('manageDraft').classList.toggle('hidden',!draftWarning);
    $('manageUnavailable').classList.toggle('hidden',d.maintenanceAllowed!==false);
    $('manageUnavailable').textContent='Open a V7 workbook to manage entries.';
    const rev=JSON.stringify([source?.revision,source?.assignment_revision,target?.revision,target?.assignment_revision]);
    if(confirmedRevision!==rev){$('manageConfirm').checked=false;confirmedRevision=rev}
    update();
  }
  function update(){
    if(!api)return;
    const source=find(sourceId),target=find($('manageTarget').value),merge=$('manageMode').value==='merge';
    $('manageSave').textContent=merge?'Merge & archive':'Archive entry';
    $('manageSave').disabled=busy||!api.isAvailable()||!source||!$('manageReason').value.trim()||!$('manageConfirm').checked||(merge?!target:!!source?.history_count);
    $('manageOpen').disabled=!(target||lastKept)||busy||api.getData().readOnly;
  }
  async function save(){
    if($('manageSave').disabled)return;
    const source=find(sourceId),target=$('manageMode').value==='merge'?find($('manageTarget').value):null;
    let actor=api.getActor().trim();if(!actor){$('manageMessage').textContent='Enter your name at the top before confirming.';return}
    const payload={actor,source_id:source['Entry ID'],source_revision:source.revision,source_assignment_revision:source.assignment_revision||'',target_id:target?.['Entry ID']||'',target_revision:target?.revision,target_assignment_revision:target?.assignment_revision||'',reason:$('manageReason').value.trim()};
    busy=true;api.setSaving(true);$('manageSave').disabled=true;$('manageMessage').textContent='Saving ticket lifecycle record…';
    try{
      const r=await api.getStore().retire(payload);
      if(!r.ok){$('manageMessage').textContent=r.warning||'Result uncertain. Refresh and review before retrying.';await api.refresh();return}
      api.discardDraft?.(sourceId);lastKept=r.target_id||'';sourceId='';targetHint='';draftWarning=false;$('manageConfirm').checked=false;
      const refreshed=await api.refresh();
      api.message(r.target_id?'Merged into '+r.target_id+'; original records and consultant effort retained.':'Entry archived; original data retained.');
      $('manageReason').value='';$('manageMessage').textContent=refreshed?'Completed. The source is no longer in the active application records.':'Completed in Excel. Select Refresh before viewing the updated entries.';
    }catch(e){$('manageMessage').textContent=e.message||String(e)}
    finally{busy=false;api.setSaving(false);$('manageConfirm').checked=false;render(true)}
  }
  return {mount,open,refresh:()=>render(false)};
})();
globalThis.TicketMaintenance=TicketMaintenance;
