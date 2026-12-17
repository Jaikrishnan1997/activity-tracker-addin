const real=require('./real');
(async()=>{
  const t0=Date.now();const R=await real(process.argv[2],{N:100000,E:250000});const p=R.page;console.log('open + first load (Chrome):',Date.now()-t0,'ms');
  const sync=()=>p.evaluate(()=>{const n=__book.syncs;__book.syncs=0;const m=__book.maxBytes;__book.maxBytes=0;return n+' Excel round trips, largest '+(m/1e6).toFixed(2)+' MB'});
  await sync();
  await p.click('nav [data-tab=entry]');await p.click('#find');await p.keyboard.type('INC99999');await p.waitForTimeout(300);await p.click('.tracker-dropdown-option');await p.waitForTimeout(200);
  await p.evaluate(()=>message(''));await p.fill('#hours','1');let t=Date.now();await p.click('#saveBtn');await p.waitForFunction(()=>/Saved|Wait|changed/.test(document.getElementById('message').textContent),null,{timeout:60000});
  console.log('daily log save:',Date.now()-t,'ms ·',await sync(),'·',await p.textContent('#message'));
  await p.evaluate(()=>message(''));await p.evaluate(()=>{const el=f1;el.value='Request';el.dispatchEvent(new Event('change',{bubbles:true}))});t=Date.now();await p.click('#saveBtn');await p.waitForFunction(()=>/Saved|Wait|changed/.test(document.getElementById('message').textContent),null,{timeout:60000});
  console.log('ticket detail save:',Date.now()-t,'ms ·',await sync());
  await p.click('#editMyHours');await p.evaluate(()=>{const el=document.querySelector('.ee-add-row input[type=date]');el.value='2026-11-02';el.dispatchEvent(new Event('input',{bubbles:true}))});await p.fill('.ee-add-row >> nth=0 >> input.ee-h','2');t=Date.now();await p.click('[data-ee=save]');await p.waitForFunction(()=>document.querySelector('.ee-overlay').hidden,null,{timeout:60000});
  console.log('effort editor save:',Date.now()-t,'ms ·',await sync());
  await p.click('nav [data-tab=fast]');await p.fill('#fastGrid tbody tr:nth-child(1) [data-field=hours]','1');await p.fill('#fastGrid tbody tr:nth-child(2) [data-field=hours]','1');
  t=Date.now();await p.click('#fastSave');await p.waitForFunction(()=>/Saved|changed|Retry/.test(document.getElementById('fastNote').textContent),null,{timeout:60000});
  console.log('Fast Entry 2-row hours save:',Date.now()-t,'ms ·',await sync());
  t=Date.now();await p.click('nav [data-tab=reports]');await p.click('[data-preset=team_people]');await p.waitForFunction(()=>/sheets/.test(document.getElementById('rpCount').textContent),null,{timeout:60000});console.log('Reports team month preview:',Date.now()-t,'ms ·',await p.textContent('#rpCount'));
  t=Date.now();const [dl]=await Promise.all([p.waitForEvent('download',{timeout:60000}),p.click('#rpDownload')]);console.log('Team month export download:',Date.now()-t,'ms ·',dl.suggestedFilename());
  console.log('errors',R.errors);await R.close();
})().catch(e=>{console.error(e.message);process.exit(1)});
