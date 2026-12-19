'use strict';
// Compact, scrollable popup for native selects and datalist-backed input fields.
// The native select remains the source of truth for all existing UI logic.
const TrackerDropdowns=(()=>{
  let active=null,popup=null,current=[],cursor=-1,installed=false,spacer=null;
  const norm=v=>String(v??'').trim().toLocaleLowerCase();
  const MAX_VISIBLE=6;
  function install(){
    if(installed)return;installed=true;
    const css=document.createElement('style');
    css.textContent=`
    .tracker-dropdown{position:fixed;z-index:10000;box-sizing:border-box;background:#fff;border:1px solid #b5c5da;border-radius:9px;padding:6px;box-shadow:0 8px 26px #122a4b29;color:#19283b;min-width:0}
    .tracker-dropdown[hidden]{display:none!important}.tracker-dropdown input{width:100%;box-sizing:border-box;padding:7px 9px;border:1px solid #cbd5e2;border-radius:5px;margin-bottom:5px;font-size:13px}
    .tracker-dropdown-list{max-height:198px;overflow-y:auto;position:relative;overscroll-behavior:contain;scrollbar-width:auto;touch-action:pan-y}
    .tracker-dropdown-option{display:block;width:100%;height:32px;padding:6px 9px;border:0;border-radius:4px;text-align:left;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;background:#fff;color:#243b55;font-size:12.5px;font-weight:500;cursor:pointer}
    .tracker-dropdown-option[aria-selected=true]{font-weight:700;background:#eaf2fe;color:#205ba5}
    .tracker-dropdown-option.is-current,.tracker-dropdown-option:hover{background:#dce9ff;color:#154e93;filter:none}
    .tracker-dropdown-option:disabled{opacity:.45;cursor:default}
    .tracker-dropdown-empty{padding:9px;color:#64758c;font-size:12px}
    .tracker-dropdown-note{padding:4px 8px;font-size:11px;color:#64758c;border-top:1px solid #edf1f6}
    input[data-tracker-list]{background-image:linear-gradient(45deg,transparent 50%,#64758c 50%),linear-gradient(135deg,#64758c 50%,transparent 50%);background-position:calc(100% - 15px) 50%,calc(100% - 10px) 50%;background-size:5px 5px;background-repeat:no-repeat;padding-right:25px}
    `;
    document.head.append(css);
    popup=document.createElement('div');popup.className='tracker-dropdown';popup.hidden=true;
    popup.innerHTML='<input type="search" class="tracker-dropdown-search" placeholder="Search options…" aria-label="Search dropdown options" role="combobox" aria-controls="tracker-dropdown-list" aria-autocomplete="list" aria-expanded="true"><div id="tracker-dropdown-list" class="tracker-dropdown-list" role="listbox"></div><div class="tracker-dropdown-note" aria-live="polite"></div>';
    document.body.append(popup);popup.querySelector('input').addEventListener('input',render);
    popup.querySelector('.tracker-dropdown-list').addEventListener('scroll',()=>{if(active&&current.length>100)paint()});
    popup.addEventListener('pointerdown',e=>{if(e.target.closest('.tracker-dropdown-option'))e.preventDefault()});
    popup.addEventListener('click',e=>{let o=e.target.closest('[data-option-index]');if(o)choose(Number(o.dataset.optionIndex))});
    popup.addEventListener('keydown',e=>keys(e,true));
    function upgradeLists(root=document){
      for(const input of root.querySelectorAll('input[list]')){
        input.dataset.trackerList=input.getAttribute('list');input.removeAttribute('list');
        input.setAttribute('role','combobox');input.setAttribute('aria-autocomplete','list');
      }
    }
    upgradeLists();
    // Newly generated assignment rows / fast-entry cells are handled by delegation.
    document.addEventListener('pointerdown',e=>{
      const el=e.target.closest('select,input[data-tracker-list]');
      if(!el||el.matches(':disabled')||el.matches('select[multiple],select[size]:not([size="1"])')){if(!popup.contains(e.target))close();return}
      if(el.tagName==='SELECT'){e.preventDefault();el.focus();if(active?.el===el)close();else open(el);}
      else if(active?.el!==el){open(el);}
    },true);
    document.addEventListener('mousedown',e=>{if(e.target.closest('select')&&!e.target.closest('select').multiple)e.preventDefault()},true);
    document.addEventListener('click',e=>{if(e.target.closest('select')&&!e.target.closest('select').multiple)e.preventDefault()},true);
    document.addEventListener('keydown',e=>{
      let el=e.target.closest('select,input[data-tracker-list]');
      if(!el||el.matches(':disabled'))return;
      if(active?.el===el){keys(e,false);return}
      if(el.tagName==='SELECT'&&([' ','Enter','ArrowDown','ArrowUp','Home','End','F4'].includes(e.key)||(e.key.length===1&&!e.ctrlKey&&!e.metaKey&&!e.altKey))){
        e.preventDefault();open(el);if(e.key.length===1&&e.key!==' '){popup.querySelector('input').value=e.key;render()}if(e.key==='ArrowDown'||e.key==='ArrowUp')move(e.key==='ArrowDown'?1:-1);
      }else if(el.dataset.trackerList&&e.key==='ArrowDown'){e.preventDefault();open(el,true)}
    },true);
    document.addEventListener('input',e=>{
      const el=e.target;if(!el.dataset?.trackerList||el.matches(':disabled'))return;
      if(active?.el!==el)open(el,true);else {active.query=el.value;render();}
    },true);
    document.addEventListener('focusin',e=>{
      if(active&&!popup.contains(e.target)&&active.el!==e.target)close();
    });
    document.addEventListener('scroll',e=>{if(active&&!popup.contains(e.target))position()},true);
    window.addEventListener('resize',position);
    const mo=new MutationObserver(records=>{
      for(const r of records)for(const n of r.addedNodes)if(n.nodeType===1){if(n.matches('input[list]')){n.dataset.trackerList=n.getAttribute('list');n.removeAttribute('list');n.setAttribute('role','combobox');n.setAttribute('aria-autocomplete','list')}upgradeLists(n)}
      if(active&&(!active.el.isConnected||active.el.matches(':disabled')||records.some(r=>r.target===active.el||r.target.id===active.el.dataset.trackerList)))close();
    });mo.observe(document.body,{childList:true,subtree:true});
  }
  function source(){
    if(!active)return [];
    const el=active.el;
    // A select or list may supply its options from memory (trackerSource) instead of thousands of DOM nodes.
    if(typeof el.trackerSource==='function')return el.trackerSource();
    const list=el.tagName==='SELECT'?null:document.getElementById(el.dataset.trackerList);
    if(typeof list?.trackerSource==='function')return list.trackerSource();
    const opts=el.tagName==='SELECT'?[...el.options]:[...(list?.options||[])];
    return opts.map(o=>({value:o.value,label:o.label||o.textContent||o.value||'Not specified',disabled:o.disabled}));
  }
  function open(el,typed=false){
    close();const select=el.tagName==='SELECT';active={el,select,query:typed?el.value:''};active.options=source();cursor=-1;
    el.setAttribute('aria-expanded','true');el.setAttribute('aria-controls','tracker-dropdown-list');
    const search=popup.querySelector('input');search.hidden=!select;search.value='';
    popup.hidden=false;render();position();
    if(select)search.focus({preventScroll:true});
  }
  function close(refocus=false){
    if(!active)return;
    const el=active.el;active=null;popup.hidden=true;el.setAttribute('aria-expanded','false');el.removeAttribute('aria-activedescendant');
    if(refocus&&el.isConnected)el.focus({preventScroll:true});
  }
  function render(){
    if(!active)return;
    const search=popup.querySelector('input'),query=norm(active.select?search.value:active.query);
    current=active.options.filter(o=>!query||norm(o.label+' '+o.value).includes(query));
    const list=popup.querySelector('.tracker-dropdown-list');list.replaceChildren();spacer=null;
    if(current.length>100){spacer=document.createElement('div');spacer.style.position='relative';spacer.style.height=current.length*32+'px';list.append(spacer)}
    const idx=current.findIndex(o=>o.value===active.el.value&&!o.disabled);cursor=idx>=0?idx:current.findIndex(o=>!o.disabled);
    list.scrollTop=0;paint();
    popup.querySelector('.tracker-dropdown-note').textContent=current.length>MAX_VISIBLE?current.length+' options · scroll for more':current.length+' option'+(current.length===1?'':'s');
    position();mark(true);
  }
  function paint(){
    if(!active)return;
    const list=popup.querySelector('.tracker-dropdown-list'),target=spacer||list;
    target.replaceChildren();
    let start=spacer?Math.max(0,Math.floor(list.scrollTop/32)-3):0,end=spacer?Math.min(current.length,start+MAX_VISIBLE+12):current.length;
    for(let i=start;i<end;i++){
      const o=current[i],b=document.createElement('button');b.type='button';b.className='tracker-dropdown-option';b.id='tracker-option-'+i;
      b.dataset.optionIndex=i;b.textContent=o.label;b.title=o.label;b.disabled=o.disabled;
      b.setAttribute('role','option');b.setAttribute('aria-selected',String(o.value===active.el.value));b.tabIndex=-1;
      if(spacer){b.style.position='absolute';b.style.top=i*32+'px';b.style.left='0'}
      b.classList.toggle('is-current',i===cursor);target.append(b);
    }
    if(!current.length){let empty=document.createElement('div');empty.className='tracker-dropdown-empty';empty.textContent='No matching options';list.append(empty)}
  }
  function position(){
    if(!active)return;if(!active.el.isConnected||!active.el.getClientRects().length){close();return}
    const r=active.el.getBoundingClientRect(),vw=window.innerWidth,vh=window.innerHeight;
    if(r.bottom<0||r.top>vh||r.right<0||r.left>vw){close();return}
    popup.style.width=Math.min(Math.max(r.width,225),vw-16,560)+'px';
    const list=popup.querySelector('.tracker-dropdown-list');list.style.maxHeight=(MAX_VISIBLE*32+6)+'px';
    const below=vh-r.bottom-8,above=r.top-8;let useAbove=below<popup.offsetHeight&&above>below;
    const overhead=popup.offsetHeight-list.offsetHeight;list.style.maxHeight=Math.max(50,Math.min(MAX_VISIBLE*32+6,(useAbove?above:below)-overhead-6))+'px';
    popup.style.left=Math.max(8,Math.min(r.left,vw-popup.offsetWidth-8))+'px';
    popup.style.top=Math.max(8,useAbove?r.top-popup.offsetHeight-4:r.bottom+4)+'px';
  }
  function mark(scroll){
    if(!active)return;
    const list=popup.querySelector('.tracker-dropdown-list');
    if(cursor>=0){
      active.el.setAttribute('aria-activedescendant','tracker-option-'+cursor);if(active.select)popup.querySelector('input').setAttribute('aria-activedescendant','tracker-option-'+cursor);
      if(scroll){if(cursor*32<list.scrollTop)list.scrollTop=cursor*32;else if((cursor+1)*32>list.scrollTop+list.clientHeight)list.scrollTop=Math.max(0,(cursor+1)*32-list.clientHeight);if(spacer)paint()}
    }else {active.el.removeAttribute('aria-activedescendant');popup.querySelector('input').removeAttribute('aria-activedescendant')}
    for(const el of popup.querySelectorAll('[data-option-index]'))el.classList.toggle('is-current',Number(el.dataset.optionIndex)===cursor);
  }
  function move(dir){
    if(!current.length)return;let i=cursor;
    for(let tries=0;tries<current.length;tries++){i=(i+dir+current.length)%current.length;if(!current[i].disabled){cursor=i;break}}
    mark(true);
  }
  function keys(e,inside){
    if(!active)return;
    if(e.key==='Escape'){e.preventDefault();e.stopPropagation();close(true);return}
    if(e.key==='Tab'){close(active.select);return}
    if(e.key==='ArrowDown'||e.key==='ArrowUp'){e.preventDefault();e.stopPropagation();move(e.key==='ArrowDown'?1:-1);return}
    if(e.key==='Enter'&&cursor>=0){e.preventDefault();e.stopImmediatePropagation();choose(cursor);return}
    if(!inside&&active.select&&e.key===' '){e.preventDefault();choose(cursor)}
  }
  function choose(i){
    if(!active||!current[i]||current[i].disabled)return;
    const el=active.el,opt=current[i],value=opt.value;close(true);
    if(el.tagName==='SELECT'&&typeof el.trackerSource==='function'&&![...el.options].some(o=>o.value===value)){
      const node=new Option(opt.label||value,value,true,true);el.append(node);
    }
    el.value=value;
    // Mark selection so the ticket picker can distinguish chosen option from typed search.
    el.dispatchEvent(new CustomEvent('tracker-choice',{bubbles:true,detail:{value}}));
    // Avoid reopening the popup on synthetic text input after selection.
    if(el.dataset.trackerList){el.dispatchEvent(new Event('change',{bubbles:true}));return}
    el.dispatchEvent(new Event('input',{bubbles:true}));el.dispatchEvent(new Event('change',{bubbles:true}));
  }
  return {install,close};
})();

globalThis.TrackerDropdowns=TrackerDropdowns;
