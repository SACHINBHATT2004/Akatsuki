// Sheet Splitter: split one Excel workbook into module workbooks, in the browser.
{
const $=s=>document.querySelector(s),$$=s=>[...document.querySelectorAll(s)];
const esc=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const CFG=window.SS_CONFIG||{},TKEY=CFG.themeKey||'ss-theme';
const PAL=CFG.palette||['#4f8cff','#22c3a6','#ff7a59','#f2b632','#b07cff','#ff5c8a','#39c0ed','#8fcf3c','#ff9f43','#7d8bff','#e36ae6','#4dd4a0'];
const LET=n=>{let s='';n++;while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s};
const fmtB=b=>b<1024?b+' B':b<1048576?(b/1024).toFixed(0)+' KB':(b/1048576).toFixed(1)+' MB';
const dec=new TextDecoder(),enc=new TextEncoder();
const XMLD='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const S={src:null,file:'',sheets:[],mods:[],asg:[],sel:new Set(),q:'',qd:false,f:'all',undo:[],redo:[],last:-1,fresh:new Set(),out:[],zip:null,busy:false,nc:false};
const MOD=new Map();let R=[];

/* ---------- XML / package helpers ---------- */
const NR='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const px=s=>new DOMParser().parseFromString(s,'application/xml');
const bad=d=>d.getElementsByTagName('parsererror').length>0;
const ser=d=>XMLD+new XMLSerializer().serializeToString(d.documentElement);
const tags=(r,n)=>[...r.getElementsByTagNameNS('*',n)];
const dU=s=>{try{return decodeURIComponent(s)}catch(e){return s}};
const dirOf=p=>p.slice(0,p.lastIndexOf('/')+1);
const relsOf=p=>dirOf(p)+'_rels/'+p.slice(p.lastIndexOf('/')+1)+'.rels';
const norm=p=>{const o=[];for(const s of p.split('/')){if(s==='..')o.pop();else if(s&&s!=='.')o.push(s)}return o.join('/')};
const resolve=(base,t)=>t.startsWith('/')?norm(t.slice(1)):norm(dirOf(base)+t);
const lmap=m=>new Map([...m.keys()].map(k=>[k.toLowerCase(),k]));
const rels=xml=>{const d=px(xml);return bad(d)?[]:tags(d,'Relationship').map(r=>({id:r.getAttribute('Id'),type:r.getAttribute('Type')||'',target:dU(r.getAttribute('Target')||''),ext:r.getAttribute('TargetMode')==='External'}))};
const xmlEsc=s=>s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const rxq=s=>s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');

/* references to removed sheets: R.t tests parsed text, R.r is a loose test on raw XML */
function refRx(names){
  if(!names.length)return null;
  const t=names.map(n=>`'${rxq(n.replace(/'/g,"''"))}'!|(?<![\\w.'\\u00C0-\\uFFFF])${rxq(n)}!`).join('|');
  const r=names.map(n=>rxq(xmlEsc(n.replace(/'/g,"''"))).replace(/''/g,"(?:''|&apos;&apos;)")+"(?:'|&apos;)?!").join('|');
  return {t:new RegExp(t,'i'),r:new RegExp(r,'i')};
}

async function readOoxml(zip){
  const ent=new Map();
  await Promise.all(Object.values(zip.files).filter(f=>!f.dir).map(async f=>ent.set(f.name,await f.async('uint8array'))));
  const L=lmap(ent),txt=p=>{const a=L.get(p.toLowerCase());return a?dec.decode(ent.get(a)):null};
  const root=txt('_rels/.rels');if(!root)return null;
  const off=rels(root).find(r=>/\/officeDocument$/.test(r.type));if(!off)return null;
  const wbPath=L.get(resolve('',off.target).toLowerCase());if(!wbPath)return null;
  const wbXml=dec.decode(ent.get(wbPath)),doc=px(wbXml);
  if(bad(doc)||!tags(doc,'sheets').length)return null;
  const wbRelsPath=L.get(relsOf(wbPath).toLowerCase())||null;
  const rm=new Map(rels(wbRelsPath?dec.decode(ent.get(wbRelsPath)):'<r/>').map(r=>[r.id,r]));
  const sheets=tags(doc,'sheet').map((el,i)=>{const rid=el.getAttributeNS(NR,'id')||el.getAttribute('r:id');const r=rm.get(rid);return{i,name:el.getAttribute('name')||('Sheet'+(i+1)),state:el.getAttribute('state')||'visible',rid,path:r?L.get(resolve(wbPath,r.target).toLowerCase())||null:null}});
  const ct=txt('[Content_Types].xml')||'';
  return{kind:'ooxml',ent,wbPath,wbRelsPath,wbXml,sheets,ext:/macroEnabled/i.test(ct)?'xlsm':'xlsx'};
}

/* drop every part no longer reachable through relationships */
function gc(out){
  const L=lmap(out),keep=new Set();
  const walk=part=>{const rp=L.get(relsOf(part).toLowerCase());if(!rp)return;keep.add(rp);
    for(const r of rels(dec.decode(out.get(rp)))){if(r.ext)continue;const a=L.get(resolve(part,r.target).toLowerCase());if(a&&!keep.has(a)){keep.add(a);walk(a)}}};
  walk('');
  for(const k of [...out.keys()])if(!keep.has(k)&&k.toLowerCase()!=='[content_types].xml')out.delete(k);
}

function tidy(d){
  for(const c of tags(d,'dataValidations')){const n=[...c.children].filter(k=>k.localName==='dataValidation').length;if(!n)c.remove();else if(c.hasAttribute('count'))c.setAttribute('count',n)}
  for(const c of tags(d,'conditionalFormatting'))if(![...c.children].some(k=>k.localName==='cfRule'))c.remove();
  for(const c of tags(d,'sparklineGroup'))if(!tags(c,'sparkline').length)c.remove();
  for(const n of ['sparklineGroups','conditionalFormattings','hyperlinks','ext','extLst'])for(const c of tags(d,n))if(!c.children.length)c.remove();
}

/* strip formulas, validations, rules and links in a kept sheet that point at removed sheets */
function fixSheet(xml,Rx){
  const d=px(xml);if(bad(d))return xml;
  const kill=new Set(),si=new Set(),fs=[];
  for(const el of d.getElementsByTagName('*')){const n=el.localName;if(n==='f'||n==='formula'||n==='formula1'||n==='formula2')fs.push(el)}
  const cellF=f=>f.localName==='f'&&f.parentNode&&f.parentNode.localName==='c';
  for(const f of fs){
    if(!Rx.t.test(f.textContent))continue;
    if(cellF(f)){kill.add(f);if(f.getAttribute('t')==='shared'&&f.hasAttribute('si'))si.add(f.getAttribute('si'))}
    else{let a=f.parentNode;while(a&&a.nodeType===1&&!['dataValidation','cfRule','sparkline'].includes(a.localName))a=a.parentNode;if(a&&a.nodeType===1)kill.add(a)}
  }
  if(si.size)for(const f of fs)if(cellF(f)&&f.getAttribute('t')==='shared'&&si.has(f.getAttribute('si')))kill.add(f);
  for(const h of tags(d,'hyperlink')){const l=h.getAttribute('location');if(l&&Rx.t.test(l))kill.add(h)}
  kill.forEach(k=>k.remove());tidy(d);
  return ser(d);
}

/* charts that read removed sheets keep their cached values as literals */
function fixChart(xml,Rx){
  const d=px(xml);if(bad(d))return xml;
  for(const f of tags(d,'f')){
    if(!Rx.t.test(f.textContent))continue;
    const ref=f.parentNode,k=ref.localName,ns=ref.namespaceURI,p=ref.prefix?ref.prefix+':':'';
    const cache=[...ref.children].find(c=>/Cache$/.test(c.localName));
    if(k==='strRef'&&ref.parentNode.localName==='tx'){const v=d.createElementNS(ns,p+'v');v.textContent=cache?(tags(cache,'v')[0]?.textContent||''):'';ref.replaceWith(v)}
    else if(k==='numRef'||k==='strRef'){const lit=d.createElementNS(ns,p+(k==='numRef'?'numLit':'strLit'));if(cache)for(const c of [...cache.children])if(c.localName!=='extLst')lit.appendChild(c);ref.replaceWith(lit)}
  }
  return ser(d);
}

async function buildOoxml(src,keepIdx,onp){
  const keep=new Set(keepIdx),kept=src.sheets.filter(s=>keep.has(s.i)),gone=src.sheets.filter(s=>!keep.has(s.i));
  const out=new Map(src.ent),get=p=>dec.decode(out.get(p)),put=(p,s)=>out.set(p,enc.encode(s));
  const Rx=refRx(gone.map(s=>s.name));
  const wb=px(src.wbXml),els=tags(wb,'sheet');
  let act=kept.findIndex(s=>s.state==='visible');
  if(act<0){act=0;els[kept[0].i].setAttribute('state','visible')}
  els.forEach((el,i)=>{if(!keep.has(i))el.remove()});
  tags(wb,'workbookView').forEach(v=>{v.setAttribute('activeTab',act);v.setAttribute('firstSheet',0)});
  const map=new Map(kept.map((s,j)=>[s.i,j]));
  tags(wb,'definedName').forEach(d=>{const ls=d.getAttribute('localSheetId');if(ls!==null){if(!map.has(+ls)){d.remove();return}d.setAttribute('localSheetId',map.get(+ls))}if(Rx&&Rx.t.test(d.textContent))d.remove()});
  tags(wb,'definedNames').forEach(d=>{if(!tags(d,'definedName').length)d.remove()});
  put(src.wbPath,ser(wb));
  if(src.wbRelsPath){const rd=px(get(src.wbRelsPath)),ids=new Set(gone.map(s=>s.rid));tags(rd,'Relationship').forEach(r=>{if(ids.has(r.getAttribute('Id'))||/\/calcChain$/.test(r.getAttribute('Type')||''))r.remove()});put(src.wbRelsPath,ser(rd))}
  kept.forEach((s,j)=>{
    if(!s.path||!out.has(s.path))return;
    const x=get(s.path);let y=x.replace(/(<(?:\w+:)?sheetView\b[^>]*?)\s+tabSelected="(?:1|true)"/g,'$1');
    if(j===act)y=y.replace(/<((?:\w+:)?sheetView)\b/,'<$1 tabSelected="1"');
    if(Rx&&Rx.r.test(y))y=fixSheet(y,Rx);
    if(y!==x)put(s.path,y);
  });
  gc(out);
  const ctp=[...out.keys()].find(k=>k.toLowerCase()==='[content_types].xml');
  if(ctp){const ct=px(get(ctp)),have=new Set([...out.keys()].map(k=>k.toLowerCase()));tags(ct,'Override').forEach(o=>{if(!have.has(dU(o.getAttribute('PartName')||'').replace(/^\//,'').toLowerCase()))o.remove()});put(ctp,ser(ct))}
  const app=[...out.keys()].find(k=>/^docprops\/app\.xml$/i.test(k));
  if(app){const a=px(get(app));if(!bad(a)){[...tags(a,'HeadingPairs'),...tags(a,'TitlesOfParts')].forEach(e=>e.remove());put(app,ser(a))}}
  if(Rx)for(const k of [...out.keys()])if(/charts\/chart[^/]*\.xml$/i.test(k)){const x=get(k);if(Rx.r.test(x))put(k,fixChart(x,Rx))}
  const z=new JSZip();
  const o={createFolders:false};if(ctp)z.file(ctp,out.get(ctp),o);
  for(const [k,v] of out)if(k!==ctp)z.file(k,v,o);
  return z.generateAsync({type:'uint8array',compression:'DEFLATE',compressionOptions:{level:6}},m=>onp&&onp(m.percent/100));
}

/* other formats (.xls, .ods, .csv) go through SheetJS: values, formulas and number formats */
let XP=null;
const needX=()=>XP||(XP=new Promise((ok,no)=>{const s=document.createElement('script');s.src='lib/xlsx.full.min.js';s.onload=ok;s.onerror=()=>{XP=null;no(new Error('Could not load the reader for this file type. Check your connection.'))};document.head.appendChild(s)}));
function buildSheetjs(src,keepIdx){
  const X=window.XLSX,nb=X.utils.book_new(),keep=new Set(keepIdx);
  const Rx=refRx(src.sheets.filter(s=>!keep.has(s.i)).map(s=>s.name));
  for(const i of keepIdx){const n=src.wb.SheetNames[i],ws={...src.wb.Sheets[n]};
    if(Rx)for(const k in ws)if(k[0]!=='!'&&ws[k]&&ws[k].f&&Rx.t.test(ws[k].f)){ws[k]={...ws[k]};delete ws[k].f}
    X.utils.book_append_sheet(nb,ws,n)}
  return new Uint8Array(X.write(nb,{type:'array',bookType:'xlsx',compression:true}));
}

async function readBook(buf){
  const u=new Uint8Array(buf);
  if(u[0]===0x50&&u[1]===0x4b&&window.JSZip){let z=null;try{z=await JSZip.loadAsync(buf)}catch(e){}if(z){const r=await readOoxml(z);if(r)return r}}
  await needX();
  let wb;try{wb=XLSX.read(u,{type:'array',cellFormula:true,cellNF:true,cellStyles:true})}catch(e){throw new Error(/password|encrypt/i.test(e.message)?'This file is password-protected. Remove the password and try again.':'This file could not be read as a spreadsheet.')}
  return{kind:'sheetjs',wb,ext:'xlsx',sheets:wb.SheetNames.map((n,i)=>({i,name:n,state:wb.Workbook&&wb.Workbook.Sheets&&wb.Workbook.Sheets[i]&&wb.Workbook.Sheets[i].Hidden?'hidden':'visible'}))};
}

/* ---------- downloads ---------- */
const DLP=(window.claude&&typeof window.claude.use==='function')?window.claude.use('downloads').catch(()=>null):null;
async function save(name,data){
  const blob=data instanceof Blob?data:new Blob([data],{type:/\.zip$/i.test(name)?'application/zip':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  if(DLP){
    const dl=await Promise.race([DLP,new Promise(r=>setTimeout(()=>r(null),6000))]);
    if(dl&&!/\.(xlsx|zip|csv)$/i.test(name)){const z=new JSZip();z.file(name,blob);return save(name.replace(/\.[^.]+$/,'')+'.zip',await z.generateAsync({type:'blob'}))}
    if(dl){try{const r=await dl.save({filename:name,data:blob});if(!r||r.status!=='delivered')toast('Saved '+name);return true}
      catch(e){const c=e&&e.code;toast(c==='declined'?'Download cancelled':c==='rate_limited'?'Another download is waiting. Try again in a moment.':c==='host_unavailable'?'This app can’t save files. Open the page in a browser to download.':'Downloads aren’t available in this view.',c==='declined'?0:'err');return c==='declined'?false:null}}
  }
  const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),10000);
  return true;
}

/* ---------- toast ---------- */
let tT=0;
function toast(msg,kind){const t=$('#toast');$('#tmsg').textContent=msg;t.classList.toggle('err',kind==='err');$('#tundo').hidden=kind!=='undo';t.classList.add('on');clearTimeout(tT);tT=setTimeout(()=>t.classList.remove('on'),kind==='undo'?5000:3000)}
$('#tundo').onclick=()=>{undo();$('#toast').classList.remove('on')};

/* ---------- theme ---------- */
const root=document.documentElement,mq=matchMedia('(prefers-color-scheme: dark)');
/* our own data-mode attribute: the page's host may rewrite data-theme, so the toggle never fights it */
let choice=null;try{choice=localStorage.getItem(TKEY)}catch(e){}
const mode=()=>{const m=choice||CFG.defaultTheme||root.dataset.theme||(mq.matches?'dark':'light');if(root.dataset.mode!==m)root.dataset.mode=m;$('#theme').dataset.t=m};
$('#theme').onclick=()=>{choice=root.dataset.mode==='dark'?'light':'dark';try{localStorage.setItem(TKEY,choice)}catch(e){}root.classList.add('tt');mode();setTimeout(()=>root.classList.remove('tt'),600)};
mq.addEventListener('change',mode);addEventListener('storage',e=>{if(e.key===TKEY&&(e.newValue==='dark'||e.newValue==='light')){choice=e.newValue;mode()}});new MutationObserver(mode).observe(root,{attributes:true,attributeFilter:['data-theme']});mode();

/* ---------- state ---------- */
const list=$('#list'),grid=$('#grid');
const syncMods=()=>{MOD.clear();S.mods.forEach(m=>MOD.set(m.id,m))};
let NID=1;const newMod=k=>({id:NID++,name:'Module '+LET(k),color:PAL[k%PAL.length]});
function state(){return{asg:S.asg.slice(),mods:S.mods.map(m=>({...m}))}}
function snap(){S.undo.push(state());if(S.undo.length>120)S.undo.shift();S.redo=[];syncUndo()}
function apply(s){S.asg=s.asg;S.mods=s.mods;syncMods();$('#mc').value=S.mods.length;renderMods(true);opts();paint(true);syncUndo()}
function undo(){const s=S.undo.pop();if(!s)return;S.redo.push(state());apply(s)}
function redo(){const s=S.redo.pop();if(!s)return;S.undo.push(state());apply(s)}
function syncUndo(){$('#undo').disabled=!S.undo.length;$('#redo').disabled=!S.redo.length}
$('#undo').onclick=undo;$('#redo').onclick=redo;

function setBook(src,name,size,sample){
  S.src=src;S.file=name;S.sheets=src.sheets;S.asg=src.sheets.map(()=>null);S.sel.clear();S.undo=[];S.redo=[];S.last=-1;S.q='';$('#q').value='';setF('all');
  if(!S.mods.length){S.mods=[0,1,2,3].map(newMod);$('#mc').value=4}
  syncMods();renderMods(true);buildList();
  if(pend&&pend.file===name){restore(pend);pend=null}
  $('#fname').textContent=name;
  const n=src.sheets.length;
  $('#finfo').textContent=`${n} sheet${n===1?'':'s'} · ${fmtB(size)}`+(sample?' · sample data':'')+(src.kind==='sheetjs'?' · cell styles can’t be kept for this file type':'');
  $('#up').hidden=true;$('#work').hidden=false;$('#undo').hidden=$('#redo').hidden=false;syncUndo();
  scrollTo({top:0});
}
function restore(d){
  const n=Math.max(1,Math.min(26,d.mods.length||4));S.mods=d.mods.slice(0,n).map((nm,k)=>({...newMod(k),name:nm}));syncMods();$('#mc').value=n;
  const by=new Map(S.sheets.map(s=>[s.name,s.i]));(d.asg||[]).forEach(([nm,k])=>{const i=by.get(nm);if(i!=null&&S.mods[k])S.asg[i]=S.mods[k].id});
  renderMods(true);opts();paint(true);toast('Restored your previous grouping');
}

const GRIP='<svg width="10" height="16" viewBox="0 0 10 16" fill="currentColor"><circle cx="2.5" cy="3" r="1.4"/><circle cx="7.5" cy="3" r="1.4"/><circle cx="2.5" cy="8" r="1.4"/><circle cx="7.5" cy="8" r="1.4"/><circle cx="2.5" cy="13" r="1.4"/><circle cx="7.5" cy="13" r="1.4"/></svg>';
const DLI='<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 4v11"/><path d="m7 10.5 5 5 5-5"/><path d="M5 20h14"/></svg>';
const XI='<svg width="12" height="12" viewBox="0 0 12 12" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><path d="M3 3l6 6M9 3 3 9"/></svg>';
function buildList(){
  list.innerHTML=S.sheets.map(s=>`<div class="row" role="listitem" data-i="${s.i}" style="--d:${Math.min(s.i,24)*18}ms"><span class="grip" aria-hidden="true">${GRIP}</span><input type="checkbox" class="ck" id="ck-${s.i}" aria-label="Select ${esc(s.name)}"><span class="nm" title="${esc(s.name)}"><i class="dot"></i><span class="tx">${esc(s.name)}</span>${s.state!=='visible'?'<em>hidden</em>':''}</span><select class="pick" id="as-${s.i}" aria-label="Module for ${esc(s.name)}"></select></div>`).join('');
  R=[...list.children].map(el=>({el,ck:el.querySelector('.ck'),sel:el.querySelector('select'),tx:el.querySelector('.tx')}));
  setTimeout(()=>R.forEach(r=>r.el.style.removeProperty('--d')),1200);
  opts();paint(true);
}
function opts(){const h='<option value="">No module</option>'+S.mods.map(m=>`<option value="${m.id}">${esc(m.name)}</option>`).join('');R.forEach(r=>{r.sel.innerHTML=h})}

function renderMods(full){
  const card=m=>`<section class="mod g" data-m="${m.id}" style="--c:${m.color}"><header><i class="dot"></i><input class="mn" id="mn-${m.id}" value="${esc(m.name)}" maxlength="60" spellcheck="false" aria-label="Module name"><b class="cnt" id="cn-${m.id}">0</b><button class="dl" id="dl-${m.id}" style="--c:${m.color}" title="Download this module as Excel" aria-label="Download ${esc(m.name)} as Excel" disabled>${DLI}</button></header><div class="chips" id="ch-${m.id}"></div></section>`;
  if(full){grid.innerHTML=S.mods.map(card).join('');return}
  const ids=new Set(S.mods.map(m=>String(m.id)));
  [...grid.children].forEach(c=>{if(!ids.has(c.dataset.m))c.remove()});
  const have=new Set([...grid.children].map(c=>c.dataset.m));
  S.mods.forEach(m=>{if(!have.has(String(m.id)))grid.insertAdjacentHTML('beforeend',card(m))});
}

function hl(name,q){if(!q)return esc(name);const k=name.toLowerCase().indexOf(q);if(k<0)return esc(name);return esc(name.slice(0,k))+'<mark>'+esc(name.slice(k,k+q.length))+'</mark>'+esc(name.slice(k+q.length))}

function paint(full){
  const q=S.q.trim().toLowerCase(),N=S.sheets.length;let vis=0,nA=0,vsel=0;
  const cnt=new Map(S.mods.map(m=>[m.id,[]]));
  for(const s of S.sheets){
    const r=R[s.i],mid=S.asg[s.i],m=mid!=null?MOD.get(mid):null;
    if(m){nA++;cnt.get(mid).push(s.i)}
    const show=(!q||s.name.toLowerCase().includes(q))&&(S.f==='all'||(S.f==='un'?!m:!!m));
    r.el.hidden=!show;
    const sl=S.sel.has(s.i);if(show){vis++;if(sl)vsel++}
    r.el.classList.toggle('on',!!m);if(m)r.el.style.setProperty('--c',m.color);
    r.el.classList.toggle('sel',sl);r.ck.checked=sl;
    const v=m?String(mid):'';if(r.sel.value!==v)r.sel.value=v;
    if(S.qd)r.tx.innerHTML=hl(s.name,q);
  }
  S.qd=false;
  $('#pc').textContent=N;$('#pa').textContent=`${nA} assigned`;
  $('#nAll').textContent=N;$('#nUn').textContent=N-nA;$('#nAs').textContent=nA;
  $('#lempty').hidden=vis>0;
  const all=$('#all');all.checked=vis>0&&vsel===vis;all.indeterminate=vsel>0&&vsel<vis;
  const b=$('#bulk');
  if(S.sel.size){b.hidden=false;$('#bn').textContent=`${S.sel.size} selected`;$('#bm').innerHTML=S.mods.map(m=>`<button data-m="${m.id}" style="--c:${m.color}"><i class="dot"></i><span>${esc(m.name)}</span></button>`).join('')+`<button data-m="" style="--c:#888"><span>No module</span></button>`}else b.hidden=true;
  if(full)for(const m of S.mods){
    const ch=$('#ch-'+m.id);if(!ch)continue;const ix=cnt.get(m.id);
    ch.innerHTML=ix.map(i=>`<span class="chip${S.fresh.has(i)?' pop':''}" data-i="${i}" title="${esc(S.sheets[i].name)}"><span class="tx">${esc(S.sheets[i].name)}</span><button class="x" data-i="${i}" aria-label="Remove ${esc(S.sheets[i].name)}">${XI}</button></span>`).join('');
    $('#cn-'+m.id).textContent=ix.length;$('#dl-'+m.id).disabled=!ix.length;
  }
  S.fresh.clear();
  const un=N-nA,rest=$('#rest').checked;
  const files=S.mods.filter(m=>cnt.get(m.id).length).length+(rest&&un?1:0);
  $('#ptxt').innerHTML=`<b>${nA}</b> of ${N} sheets assigned`+(un&&!rest?` · ${un} will be left out`:'');
  $('#pbar').style.width=(N?nA/N*100:0)+'%';
  const go=$('#go');go.disabled=!files;go.textContent=files?`Finish · ${files} file${files>1?'s':''}`:'Finish';
}

function assign(idx,mid,silent){
  mid=mid==null||mid===''?null:+mid;
  const ch=idx.filter(i=>S.asg[i]!==mid);if(!ch.length)return;
  snap();ch.forEach(i=>{S.asg[i]=mid;if(mid!=null)S.fresh.add(i)});
  paint(true);
  if(mid!=null){const c=grid.querySelector(`[data-m="${mid}"]`);if(c){c.classList.remove('hit');void c.offsetWidth;c.classList.add('hit')}}
  if(!silent&&ch.length>1)toast(`${ch.length} sheets → ${mid!=null?MOD.get(mid).name:'no module'}`,'undo');
}

function setCount(n){
  n=Math.max(1,Math.min(26,parseInt(n,10)||1));$('#mc').value=n;if(n===S.mods.length)return;
  snap();let back=0;
  while(S.mods.length<n)S.mods.push(newMod(S.mods.length));
  while(S.mods.length>n){const m=S.mods.pop();S.asg.forEach((a,i)=>{if(a===m.id){S.asg[i]=null;back++}})}
  syncMods();renderMods(false);opts();paint(true);
  if(back)toast(`${back} sheet${back>1?'s':''} went back to unassigned`,'undo');
}
$('#mminus').onclick=()=>setCount(S.mods.length-1);
$('#mplus').onclick=()=>setCount(S.mods.length+1);
$('#mc').addEventListener('change',e=>setCount(e.target.value));

/* names */
grid.addEventListener('input',e=>{const t=e.target;if(!t.classList.contains('mn'))return;const id=+t.closest('.mod').dataset.m,m=MOD.get(id);m.name=t.value;const lab=t.value.trim()||'Untitled';$$(`option[value="${id}"]`).forEach(o=>o.textContent=lab);const bb=$(`#bm [data-m="${id}"] span`);if(bb)bb.textContent=lab});
grid.addEventListener('change',e=>{const t=e.target;if(!t.classList.contains('mn'))return;if(!t.value.trim()){const id=+t.closest('.mod').dataset.m,k=S.mods.findIndex(m=>m.id===id);t.value='Module '+LET(k);t.dispatchEvent(new Event('input',{bubbles:true}))}});
grid.addEventListener('keydown',e=>{if(e.key==='Enter'&&e.target.classList.contains('mn'))e.target.blur()});
grid.addEventListener('click',e=>{const x=e.target.closest('.x');if(x)return assign([+x.dataset.i],null);const d=e.target.closest('.dl');if(d)dlModule(+d.closest('.mod').dataset.m,d)});
grid.addEventListener('pointermove',e=>{const c=e.target.closest('.mod');if(!c||e.pointerType!=='mouse')return;const b=c.getBoundingClientRect();c.style.setProperty('--mx',(e.clientX-b.left)+'px');c.style.setProperty('--my',(e.clientY-b.top)+'px')});

/* list interactions */
list.addEventListener('change',e=>{if(e.target.classList.contains('pick')){const i=+e.target.closest('.row').dataset.i;assign([i],e.target.value)}});
list.addEventListener('click',e=>{
  if(S.nc)return;const r=e.target.closest('.row');if(!r||e.target.closest('select'))return;
  const i=+r.dataset.i;
  if(e.shiftKey&&S.last>=0){const vis=R.filter(x=>!x.el.hidden).map(x=>+x.el.dataset.i),a=vis.indexOf(S.last),b=vis.indexOf(i);if(a>=0&&b>=0){const lo=Math.min(a,b),hi=Math.max(a,b);for(let k=lo;k<=hi;k++)S.sel.add(vis[k])}}
  else S.sel.has(i)?S.sel.delete(i):S.sel.add(i);
  S.last=i;paint(false);
});
$('#all').addEventListener('change',e=>{R.forEach(r=>{if(!r.el.hidden){const i=+r.el.dataset.i;e.target.checked?S.sel.add(i):S.sel.delete(i)}});paint(false)});
$('#q').addEventListener('input',e=>{S.q=e.target.value;S.qd=true;paint(false)});
function setF(f){S.f=f;$$('#seg button').forEach(b=>b.classList.toggle('on',b.dataset.f===f))}
$('#seg').addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;setF(b.dataset.f);paint(false)});
$('#bm').addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;const ix=[...S.sel].sort((a,c)=>a-c);S.sel.clear();assign(ix,b.dataset.m);paint(false)});
$('#bclr').onclick=()=>{S.sel.clear();paint(false)};
$('#pt').onclick=()=>{const o=$('#pt').getAttribute('aria-expanded')==='true';$('#pt').setAttribute('aria-expanded',!o);$('#pb').classList.toggle('shut',o)};
$('#rest').addEventListener('change',()=>paint(false));

/* ---------- drag (mouse, pen, touch) ---------- */
let D=null;const ghost=$('#ghost');
function down(e,from,i){
  if(e.button>0||S.busy)return;
  D={from,i,x:e.clientX,y:e.clientY,on:false,t:0,touch:e.pointerType==='touch'};
  if(D.touch&&!e.target.closest('.grip'))D.t=setTimeout(()=>{if(D&&!D.on){begin(D.x,D.y);navigator.vibrate&&navigator.vibrate(8)}},320);
  addEventListener('pointermove',move,{passive:false});addEventListener('pointerup',up);addEventListener('pointercancel',end);
}
function move(e){
  if(!D)return;
  if(!D.on){const d=Math.hypot(e.clientX-D.x,e.clientY-D.y);if(D.t){if(d>8)end();return}if(d<6)return;begin(e.clientX,e.clientY)}
  e.preventDefault();pos(e.clientX,e.clientY);
}
function begin(x,y){
  D.on=true;D.items=D.from==='row'&&S.sel.has(D.i)?[...S.sel].sort((a,b)=>a-b):[D.i];
  ghost.querySelector('.tx').textContent=S.sheets[D.i].name;
  const b=ghost.querySelector('b');b.textContent='+'+(D.items.length-1);b.hidden=D.items.length<2;
  ghost.classList.toggle('multi',D.items.length>1);ghost.classList.add('on');document.body.classList.add('drag');
  pos(x,y);D.raf=requestAnimationFrame(loop);
}
function pos(x,y){
  D.cx=x;D.cy=y;ghost.style.transform=`translate3d(${x+14}px,${y+10}px,0) rotate(-2deg)`;
  const el=document.elementFromPoint(x,y);
  const t=(el&&el.closest('.mod'))||(D.from==='chip'&&el&&el.closest('#panel'))||null;
  if(t!==D.tgt){D.tgt&&D.tgt.classList.remove('over');t&&t.classList.add('over');D.tgt=t}
}
function loop(){if(!D||!D.on)return;const h=innerHeight,y=D.cy;const v=y<90?-(90-y)/4:y>h-90?(y-h+90)/4:0;if(v){scrollBy(0,v);pos(D.cx,D.cy)}D.raf=requestAnimationFrame(loop)}
function up(){
  if(D&&D.on){const t=D.tgt,items=D.items;S.nc=true;setTimeout(()=>{S.nc=false},0);
    if(t&&t.classList.contains('mod')){if(D.from==='row')items.forEach(i=>S.sel.delete(i));assign(items,t.dataset.m,true)}
    else if(t&&t.id==='panel')assign(items,null,true)}
  end();
}
function end(){if(!D)return;clearTimeout(D.t);cancelAnimationFrame(D.raf);D.tgt&&D.tgt.classList.remove('over');ghost.classList.remove('on');document.body.classList.remove('drag');removeEventListener('pointermove',move);removeEventListener('pointerup',up);removeEventListener('pointercancel',end);D=null}
list.addEventListener('pointerdown',e=>{const r=e.target.closest('.row');if(!r||e.target.closest('select,.ck'))return;down(e,'row',+r.dataset.i)});
grid.addEventListener('pointerdown',e=>{const c=e.target.closest('.chip');if(!c||e.target.closest('.x'))return;down(e,'chip',+c.dataset.i)});
document.addEventListener('touchmove',e=>{if(D&&D.on)e.preventDefault()},{passive:false});
addEventListener('contextmenu',e=>{if(D)e.preventDefault()});

/* ---------- file input ---------- */
const fileIn=$('#file'),drop=$('#drop');
drop.onclick=()=>fileIn.click();
drop.onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();fileIn.click()}};
fileIn.onchange=()=>{if(fileIn.files[0])openFile(fileIn.files[0]);fileIn.value=''};
$('#change').onclick=()=>fileIn.click();
addEventListener('dragover',e=>{if(e.dataTransfer&&[...e.dataTransfer.types].includes('Files')){e.preventDefault();drop.classList.add('over')}});
addEventListener('dragleave',e=>{if(!e.relatedTarget)drop.classList.remove('over')});
addEventListener('drop',e=>{drop.classList.remove('over');const f=e.dataTransfer&&e.dataTransfer.files[0];if(f){e.preventDefault();openFile(f)}});
async function openFile(f){
  if(!window.JSZip)return toast('The zip library didn’t load. Check your connection and reload.','err');
  toast('Reading '+f.name+'…');
  try{const src=await readBook(await f.arrayBuffer());if(!src.sheets.length)throw new Error('No sheets found in this file.');setBook(src,f.name,f.size,false);$('#toast').classList.remove('on')}
  catch(err){toast(err.message||'This file could not be read.','err')}
}

/* sample workbook, built here so the tool can be tried without a file */
$('#demo').onclick=async()=>{
  if(!window.JSZip)return toast('The zip library didn’t load. Check your connection and reload.','err');
  const P=[['btech-cse','B.Tech Computer Science'],['btech-ece','B.Tech Electronics'],['btech-me','B.Tech Mechanical'],['mba','MBA'],['mba-finance','MBA Finance'],['bba','BBA'],['bca','BCA'],['mca','MCA'],['bsc-nursing','B.Sc Nursing'],['ba-llb','BA LLB'],['bcom','B.Com'],['bdes-ux','B.Des UX Design']];
  const H=['Tuition fee','Development fee','Examination fee','Library and labs'];
  const is=s=>`t="inlineStr"><is><t>${esc(s)}</t></is>`;
  const totals=[];
  const sh=P.map(([,full],k)=>{const base=60000+(k*7919%70000);let rows=`<row r="1"><c r="A1" s="1" ${is(full+' fee structure')}</c></row><row r="3"><c r="A3" s="2" ${is('Fee head')}</c><c r="B3" s="2" ${is('Year 1')}</c><c r="C3" s="2" ${is('Year 2')}</c><c r="D3" s="2" ${is('Year 3')}</c></row>`;const tot=[0,0,0];
    H.forEach((h,j)=>{const v=[0,1,2].map(y=>Math.round((j?base*[.08,.03,.05][j-1]:base)*(1+y*.05)/50)*50);v.forEach((x,y)=>tot[y]+=x);rows+=`<row r="${j+4}"><c r="A${j+4}" ${is(h)}</c>${v.map((x,y)=>`<c r="${'BCD'[y]}${j+4}" s="3"><v>${x}</v></c>`).join('')}</row>`});
    rows+=`<row r="8"><c r="A8" s="4" ${is('Total')}</c>${tot.map((x,y)=>`<c r="${'BCD'[y]}8" s="5"><f>SUM(${'BCD'[y]}4:${'BCD'[y]}7)</f><v>${x}</v></c>`).join('')}</row>`;totals.push(tot[0]);
    return `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="24" customWidth="1"/><col min="2" max="4" width="13" customWidth="1"/></cols><sheetData>${rows}</sheetData><mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells></worksheet>`});
  sh.push(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="30" customWidth="1"/><col min="2" max="2" width="14" customWidth="1"/></cols><sheetData><row r="1"><c r="A1" s="1" ${is('Year 1 total by programme')}</c></row>${P.map(([n,full],k)=>`<row r="${k+3}"><c r="A${k+3}" ${is(full)}</c><c r="B${k+3}" s="3"><f>'${n}'!B8</f><v>${totals[k]}</v></c></row>`).join('')}</sheetData></worksheet>`);
  const names=[...P.map(p=>p[0]),'summary'],z=new JSZip();
  z.file('[Content_Types].xml',XMLD+`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${names.map((n,k)=>`<Override PartName="/xl/worksheets/sheet${k+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`);
  z.file('_rels/.rels',XMLD+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  z.file('xl/workbook.xml',XMLD+`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${NR}"><bookViews><workbookView activeTab="0"/></bookViews><sheets>${names.map((n,k)=>`<sheet name="${n}" sheetId="${k+1}" r:id="rId${k+1}"/>`).join('')}</sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="3">'mba'!$A$1:$D$8</definedName></definedNames><calcPr calcId="191029"/></workbook>`);
  z.file('xl/_rels/workbook.xml.rels',XMLD+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${names.map((n,k)=>`<Relationship Id="rId${k+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${k+1}.xml"/>`).join('')}<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
  z.file('xl/styles.xml',XMLD+'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="14"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDCE6FF"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="3" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
  sh.forEach((x,k)=>z.file(`xl/worksheets/sheet${k+1}.xml`,XMLD+x));
  const u=await z.generateAsync({type:'uint8array'});
  setBook(await readBook(u.buffer),'Sample fees.xlsx',u.length,true);
};

/* ---------- finish ---------- */
const clean=s=>(s.replace(/[\\/:*?"<>|\u0000-\u001f]+/g,'-').replace(/\s+/g,' ').trim()||'Module').slice(0,120);
async function finish(){
  const groups=S.mods.map(m=>({name:m.name.trim()||'Untitled',color:m.color,idx:S.sheets.filter(s=>S.asg[s.i]===m.id).map(s=>s.i)})).filter(g=>g.idx.length);
  if($('#rest').checked){const r=S.sheets.filter(s=>S.asg[s.i]==null).map(s=>s.i);if(r.length)groups.push({name:'Unassigned',color:'#8a8b93',idx:r})}
  if(!groups.length)return toast('Assign at least one sheet to a module first');
  const src=S.src;S.busy=true;
  $('#dlg').hidden=false;$('#busy').hidden=false;$('#done').hidden=true;
  try{
    if(src.kind==='sheetjs')await needX();
    S.out=[];const used=new Set();
    for(let k=0;k<groups.length;k++){
      const g=groups[k];$('#bstep').textContent=`${g.name} · ${k+1} of ${groups.length}`;
      const tick=p=>{$('#bbar').style.width=((k+p)/groups.length*100)+'%'};tick(0);
      await new Promise(r=>requestAnimationFrame(()=>setTimeout(r,30)));
      const data=src.kind==='ooxml'?await buildOoxml(src,g.idx,tick):buildSheetjs(src,g.idx);
      let base=clean(g.name),f=`${base}.${src.ext}`,n=2;while(used.has(f.toLowerCase()))f=`${base} (${n++}).${src.ext}`;used.add(f.toLowerCase());
      S.out.push({file:f,data,n:g.idx.length,color:g.color});tick(1);
    }
    S.zip=null;S.zipName=clean(S.file.replace(/\.[^.]+$/,''))+' modules.zip';
    $('#dt2').textContent=`${S.out.length} workbook${S.out.length>1?'s':''} ready`;
    const left=S.sheets.length-groups.reduce((a,g)=>a+g.idx.length,0);
    $('#dsub').textContent=`Downloading each module as its own Excel file`+(left?` · ${left} unassigned sheet${left>1?'s were':' was'} left out`:'');
    $('#dlist').innerHTML=S.out.map((o,k)=>`<div class="di" style="--c:${o.color};--d:${k*60}ms"><i class="dot"></i><div><b>${esc(o.file)}</b><span>${o.n} sheet${o.n>1?'s':''} · ${fmtB(o.data.length)}</span></div><button class="dl" data-k="${k}" style="--c:${o.color}" title="Download ${esc(o.file)}" aria-label="Download ${esc(o.file)}">${DLI}</button></div>`).join('');
    $('#busy').hidden=true;$('#done').hidden=false;S.busy=false;$('#deach').focus();
    saveEach();
  }catch(err){S.busy=false;$('#dlg').hidden=true;console.error(err);toast('Something went wrong while building: '+(err.message||err),'err')}
}
$('#go').onclick=finish;
const wait=ms=>new Promise(r=>setTimeout(r,ms));
async function saveOne(k){const b=$(`#dlist [data-k="${k}"]`),o=S.out[k];b&&b.classList.add('ld');const r=await save(o.file,o.data);if(b){b.classList.remove('ld');b.classList.toggle('ok',!!r)}return r}
async function saveEach(){if(S.saving)return;S.saving=true;$('#deach').disabled=true;
  for(let k=0;k<S.out.length;k++){const r=await saveOne(k);if(!r)break;if(!DLP&&k<S.out.length-1)await wait(600)}
  S.saving=false;$('#deach').disabled=false}
async function dlModule(id,btn){
  const m=MOD.get(id),idx=S.sheets.filter(s=>S.asg[s.i]===id).map(s=>s.i);if(!m||!idx.length)return;
  btn.classList.add('ld');btn.disabled=true;
  try{if(S.src.kind==='sheetjs')await needX();const data=S.src.kind==='ooxml'?await buildOoxml(S.src,idx):buildSheetjs(S.src,idx);await save(`${clean(m.name.trim()||'Untitled')}.${S.src.ext}`,data)}
  catch(err){console.error(err);toast('Could not build '+m.name+': '+(err.message||err),'err')}
  btn.classList.remove('ld');btn.disabled=false;
}
$('#dzip').onclick=async()=>{const b=$('#dzip');b.disabled=true;try{if(!S.zip){const z=new JSZip();S.out.forEach(o=>z.file(o.file,o.data));S.zip=await z.generateAsync({type:'blob',compression:'STORE'})}await save(S.zipName,S.zip)}finally{b.disabled=false}};
$('#deach').onclick=saveEach;
$('#dlist').addEventListener('click',e=>{const b=e.target.closest('[data-k]');if(b)saveOne(+b.dataset.k)});
$('#dback').onclick=()=>{$('#dlg').hidden=true};
$('#dlg').addEventListener('click',e=>{if(e.target.id==='dlg'&&!S.busy)$('#dlg').hidden=true});

/* keyboard */
addEventListener('keydown',e=>{
  const typing=e.target.matches&&e.target.matches('input:not([type=checkbox]),textarea,select');
  const k=e.key.toLowerCase(),mod=e.ctrlKey||e.metaKey;
  if(mod&&k==='z'&&!typing&&S.src){e.preventDefault();e.shiftKey?redo():undo()}
  else if(mod&&k==='y'&&!typing&&S.src){e.preventDefault();redo()}
  else if(e.key==='Escape'){if(!$('#dlg').hidden&&!S.busy)$('#dlg').hidden=true;else if(S.sel.size){S.sel.clear();paint(false)}}
  else if(e.key==='/'&&!typing&&S.src&&$('#dlg').hidden){e.preventDefault();$('#q').focus()}
});

/* reload keeps the grouping: re-open the same file to get it back */
let pend=null;const hot=window.claude&&window.claude.hot;
if(hot){hot.snapshot&&hot.snapshot(()=>S.src?{file:S.file,mods:S.mods.map(m=>m.name),asg:S.sheets.filter(s=>S.asg[s.i]!=null).map(s=>[s.name,S.mods.findIndex(m=>m.id===S.asg[s.i])])}:{});
  hot.ready&&hot.ready(d=>{if(d&&d.file&&!S.src){pend=d;toast('Open '+d.file+' again to restore your grouping')}})}
addEventListener('claude:export',e=>e.detail&&e.detail.setRows&&e.detail.setRows('#list',S.sheets.map(s=>({Sheet:s.name,Module:S.asg[s.i]!=null?MOD.get(S.asg[s.i]).name:''}))));
}
