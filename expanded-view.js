'use strict';
/* Workbook data stays inside the Excel-hosted parent / Office dialog channel.
   The standalone hosted page never connects to a workbook or receives a token. */
const ExpandedTracker = (() => {
  const CHANNEL='activity-tracker-expanded-v1';
  const HASH='#activity-tracker-expanded=';
  const TOKEN=/^[a-f0-9-]{36}$/i;
  const parse=value=>{try{return JSON.parse(value)}catch{return null}};
  function expandedToken(hash){const value=String(hash||'');if(!value.startsWith(HASH))return null;const token=value.slice(HASH.length);return TOKEN.test(token)?token:null}
  function isExpected(msg, token, kind, receivedOrigin, origin){
    return !!msg&&msg.channel===CHANNEL&&msg.token===token&&msg.kind===kind&&(!receivedOrigin||receivedOrigin===origin);
  }
  function errorMessage(err){return String(err?.message||err||'Operation failed').slice(0,1000)}
  function succeeded(office,result){return result.status===office.AsyncResultStatus.Succeeded}
  const bounded=(s,max)=>typeof s==='string'?s.slice(0,max):'';
  const prefs=p=>({actor:bounded(p?.actor,100),aliases:bounded(p?.aliases,2000)});
  function createHost({office,location,backend,getPreferences,applyPreferences,getCachedData,onSyncedData,onClose,onError,onOpen,exporter,uuid=()=>crypto.randomUUID()}){
    let session=null,opening=false,writeInFlight=false,openingAttempt=0,openingTimer=null;
    function active(){return !!session||opening||writeInFlight}
    function report(error){onError?.(errorMessage(error))}
    function close(s,fromButton=false){
      if(session!==s)return;
      session=null;
      const info={mutated:Boolean(s?.mutated)};
      if(fromButton)try{s.dialog.close()}catch{}
      if(!writeInFlight)onClose?.(info);
    }
    function open({inWindow=false}={}){
      if(active())return;
      const ui=office.context?.ui;
      if(!ui?.displayDialogAsync || !office.context.requirements?.isSetSupported('DialogApi','1.2')){
        report('Full-screen dialog is not supported in this Excel client. Continue using the side pane.');return;
      }
      const token=uuid();
      if(!TOKEN.test(token)){report('Could not create a full-screen session.');return}
      const url=new URL(location.href);url.search='';url.hash=HASH+token;
      opening=true;const attempt=++openingAttempt;
      openingTimer=setTimeout(()=>{if(opening&&attempt===openingAttempt){opening=false;report('Excel did not open the full-screen window. Allow pop-ups if opening in a new browser window, or click Full screen.')}},15000);
      const dialogOpts=inWindow?{height:100,width:100,displayInIframe:false}:{height:98,width:98,displayInIframe:true};
      try{
        ui.displayDialogAsync(url.href,dialogOpts,result=>{
          if(!opening||attempt!==openingAttempt){if(succeeded(office,result))try{result.value.close()}catch{}return}
          clearTimeout(openingTimer);openingTimer=null;opening=false;
          if(!succeeded(office,result)){report(result.error||'Excel could not open full-screen mode.');return}
          const s={dialog:result.value,token,queue:Promise.resolve(),handled:new Set(),mutated:false};
          session=s;
          if(typeof s.dialog.messageChild!=='function'){close(s,true);report('This version of Excel cannot communicate with an expanded view.');return}
          const send=(id,ok,data,error)=>{
            if(session!==s)return;
            try{s.dialog.messageChild(JSON.stringify({channel:CHANNEL,token,kind:'response',id,ok,data,error}))}
            catch(e){report('Expanded window connection failed. If a save was attempted, verify the workbook before retrying.')}
          };
          s.dialog.addEventHandler(office.EventType.DialogMessageReceived,arg=>{
            if(session!==s)return;
            const req=parse(arg.message);
            if(!isExpected(req,token,'request',arg.origin,location.origin)||typeof req.id!=='string'||req.id.length>80)return;
            if(!['connect','read','save','saveBatch','saveEffort','retire','saveDropdowns','export','close'].includes(req.op))return;
            if(s.handled.has(req.id))return; // Never replay a save.
            s.handled.add(req.id);if(s.handled.size>10000){report('Expanded session limit reached. Close and reopen.');close(s,true);return}
            s.queue=s.queue.then(async()=>{
              if(session!==s)return;
              try{
                if(req.op==='connect'){
                  const p=getPreferences(); send(req.id,true,p);return;
                }
                if(req.op==='close'){
                  applyPreferences(prefs(req.preferences));
                  close(s,true);return;
                }
                applyPreferences(prefs(req.preferences));
                let output;
                if(req.op==='read'){
                  const cached=req.payload?.initial&&!s.mutated&&typeof getCachedData==='function'?getCachedData():null;
                  if(cached&&Array.isArray(cached.rows)&&cached.today){output=cached}
                  else{output=await backend.read();s.mutated=false;onSyncedData?.(output)}
                }
                else if(req.op==='export'){
                  // The expanded window is a dialog; the side pane downloads / opens the file.
                  if(!exporter||!req.payload||typeof req.payload.base64!=='string'||req.payload.base64.length>200000000)throw Error('Export is not available.');
                  output=await exporter({filename:String(req.payload.filename||'Activity-report.xlsx').slice(0,150),base64:req.payload.base64,mode:req.payload.mode==='workbook'?'workbook':'download'});
                }
                else {
                  if(!req.payload||typeof req.payload!=='object'||Array.isArray(req.payload))throw Error('Invalid activity update.');
                  writeInFlight=true;s.mutated=true;
                  try{output=await (req.op==='saveBatch'?backend.saveBatch(req.payload):req.op==='saveEffort'?backend.saveEffort(req.payload):req.op==='retire'?backend.retire(req.payload):req.op==='saveDropdowns'?backend.saveDropdowns(req.payload):backend.save(req.payload))}finally{writeInFlight=false;if(session!==s)onClose?.({mutated:true})}
                }
                send(req.id,true,output);
              }catch(e){send(req.id,false,null,errorMessage(e))}
            });
          });
          s.dialog.addEventHandler(office.EventType.DialogEventReceived,arg=>{
            close(s,false);
            if(arg.error&&arg.error!==12006)report('Expanded view closed with Excel dialog error '+arg.error+'.');
          });
          onOpen?.();
        });
      }catch(e){clearTimeout(openingTimer);openingTimer=null;opening=false;report(e)}
    }
    return {open,active};
  }
  function createClient({office,location,token,getPreferences,uuid=()=>crypto.randomUUID(),timeout=45000}){
    const pending=new Map();
    const ui=office.context?.ui;
    let registered=false,registration=null;
    function register(){
      if(registered)return Promise.resolve();
      if(registration)return registration;
      if(!ui?.addHandlerAsync||!ui?.messageParent)return Promise.reject(Error('Open Expanded view from inside the Activity Tracker Excel add-in.'));
      registration=new Promise((resolve,reject)=>{
        ui.addHandlerAsync(office.EventType.DialogParentMessageReceived,arg=>{
          const msg=parse(arg.message);
          if(!isExpected(msg,token,'response',arg.origin,location.origin))return;
          const p=pending.get(msg.id);if(!p)return;
          pending.delete(msg.id);clearTimeout(p.timer);
          if(msg.ok===true)p.resolve(msg.data);else p.reject(Error(msg.error||'Workbook operation failed.'));
        },result=>{if(succeeded(office,result)){registered=true;resolve()}else reject(Error(errorMessage(result.error||'Connection could not be initialized.')))}); 
      });
      registration.catch(()=>{registration=null});return registration;
    }
    function call(op,payload){
      if(!registered)return Promise.reject(Error('Connect to the open Excel workbook first.'));
      const id=uuid();
      return new Promise((resolve,reject)=>{
        const timer=setTimeout(()=>{pending.delete(id);reject(Error((op==='save'||op==='saveBatch'||op==='saveEffort'||op==='retire'||op==='saveDropdowns')?'Save result was not received. Refresh Excel and verify the ticket / history before attempting another save.':'Workbook connection timed out. Reopen the expanded view from Excel.'))},(op==='saveBatch'||op==='retire')?Math.max(timeout,90000):timeout);
        pending.set(id,{resolve,reject,timer});
        try{ui.messageParent(JSON.stringify({channel:CHANNEL,token,kind:'request',id,op,payload,preferences:prefs(getPreferences())}))}
        catch(e){clearTimeout(timer);pending.delete(id);reject(Error(errorMessage(e)))}
      })
    }
    async function connect(){await register();return call('connect')}
    function close(){
      if(!registered)throw Error('Close the expanded window using Excel’s close button.');
      ui.messageParent(JSON.stringify({channel:CHANNEL,token,kind:'request',id:uuid(),op:'close',preferences:prefs(getPreferences())}));
    }
    return {connect,close,read:opts=>call('read',opts),save:data=>call('save',data),saveBatch:data=>call('saveBatch',data),saveEffort:data=>call('saveEffort',data),saveDropdowns:data=>call('saveDropdowns',data),exportFile:data=>call('export',data),retire:data=>call('retire',data)};
  }
  return {expandedToken,createHost,createClient};
})();
if(typeof module!=='undefined')module.exports=ExpandedTracker;
