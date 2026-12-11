(function(){
'use strict';
const $=(s,el=document)=>el.querySelector(s), $$=(s,el=document)=>[...el.querySelectorAll(s)];
if(!window.FRDI||!window.ExcelJS){ document.querySelector('main').innerHTML='<div class="panel"><h2>Fichier non construit</h2><p class="lead">Vous avez ouvert <code>src/ui.html</code> : le moteur et les bibliothèques n\'y sont pas encore. Dans le terminal, lancez <code>npm install</code> puis <code>node build.js</code>, et ouvrez <b>dist/Preparation_FR_DI.html</b> dans Edge ou Chrome (pas dans l\'aperçu de VS Code).</p></div>'; return; }
const F=window.FRDI, fmt=F.fmt;
const esc=(s)=>String(s==null?'':s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const store={get(k){try{return localStorage.getItem(k)}catch(e){return null}},set(k,v){try{localStorage.setItem(k,v)}catch(e){}}};
const inputs={gls:[]};
let S=null, exported=false;

$('#who').value=store.get('frdi.who')||''; $('#who').oninput=e=>store.set('frdi.who',e.target.value.trim());

const loadCodes=()=>{const s=store.get('frdi.codes'); return s?s.split('\n'):F.DEFAULT_CODES.slice();};
$('#codes').value=loadCodes().join('\n');
const loadRules=()=>{const t=store.get('frdi.glRules'); const r=Object.assign({},F.DEFAULT_GL_RULES); if(t) t.split('\n').forEach(l=>{const m=l.match(/^\s*(28\d{3})\s*[=:]\s*(.+?)\s*$/); if(m) r[m[1]]=m[2];}); return r;};
$('#glRules').value=Object.entries(loadRules()).map(([a,c])=>a+' = '+c).join('\n');
$('#saveRules').onclick=()=>{store.set('frdi.glRules',$('#glRules').value); $('#rulesMsg').textContent='Règles enregistrées. Relancez la préparation pour les appliquer.';};
const loadFam=()=>{const t=store.get('frdi.famMap')||''; return t.split('\n').map(l=>l.match(/^\s*([^=]+?)\s*=\s*(\S+)\s*$/)).filter(Boolean).map(m=>[m[1],m[2]]);};
$('#famMap').value=store.get('frdi.famMap')||'';
$('#saveFam').onclick=()=>{store.set('frdi.famMap',$('#famMap').value); $('#famMsg').textContent='Table enregistrée. Relancez la préparation pour l\'appliquer.';};
$('#saveCodes').onclick=()=>{store.set('frdi.codes',$('#codes').value.trim()); $('#codesMsg').textContent='Liste enregistrée. Relancez la préparation pour l\'appliquer.';};
$('#resetCodes').onclick=()=>{$('#codes').value=F.DEFAULT_CODES.join('\n'); store.set('frdi.codes',$('#codes').value);};

$$('#nav button').forEach(b=>b.onclick=()=>{ if(b.disabled)return; $$('#nav button').forEach(x=>x.classList.toggle('on',x===b)); $$('main>section').forEach(s=>s.classList.add('hidden')); $('#t-'+b.dataset.t).classList.remove('hidden'); $('main').scrollTo(0,0);});
const goTab=t=>$(`#nav button[data-t="${t}"]`).click();

const read=f=>new Promise((res,rej)=>{const r=new FileReader(); r.onload=()=>res(r.result); r.onerror=()=>rej(r.error); r.readAsArrayBuffer(f);});
async function setFile(k,files){
  const zone=$(`.slot[data-k="${k}"]`);
  if(k==='gls'){
    const out=[];
    for(const f of files){
      const name=f.webkitRelativePath||f.name;
      if(/\.zip$/i.test(f.name)){ const z=await JSZip.loadAsync(await read(f)); for(const e of Object.values(z.files)) if(!e.dir && /\.(xlsx|xlsm|xls|xlsb)$/i.test(e.name) && !/(^|\/)(~\$|\._)/.test(e.name)) out.push({name:e.name.split('/').pop(),data:await e.async('arraybuffer')}); }
      else if(/\.(xlsx|xlsm|xls|xlsb)$/i.test(f.name) && !/^~\$/.test(f.name)) out.push({name:f.name,data:await read(f)});
    }
    inputs.gls=out;
    zone.querySelector('.got').innerHTML=out.length?`✓ ${out.length} fichiers GL : `+out.map(g=>esc((g.name.match(/GL[\s_-]*(\d{5})/i)||[,g.name])[1])).sort().join(', '):'<span class="redt">Aucun fichier .xlsx trouvé dans le dossier</span>';
    zone.classList.toggle('ok',out.length>0); zone.querySelector('.tag').textContent=out.length?'chargé':'obligatoire';
  } else {
    const f=files[0]; if(!f)return;
    inputs[k]={name:f.name,data:await read(f)};
    zone.querySelector('.got').textContent='✓ '+f.name; zone.classList.add('ok'); zone.querySelector('.tag').textContent='chargé';
  }
}
$$('.slot').forEach(z=>{
  const k=z.dataset.k;
  z.onclick=e=>{ if(e.target.tagName!=='INPUT') z.querySelector('input').click(); };
  $$('input[type=file]',z).forEach(i=>i.onchange=e=>setFile(k,[...e.target.files]));
  z.ondragover=e=>{e.preventDefault(); z.classList.add('over');};
  z.ondragleave=()=>z.classList.remove('over');
  z.ondrop=async e=>{e.preventDefault(); z.classList.remove('over');
    const items=[...(e.dataTransfer.items||[])].map(i=>i.webkitGetAsEntry&&i.webkitGetAsEntry()).filter(Boolean);
    if(k==='gls' && items.some(i=>i.isDirectory)){ const files=[]; const walk=ent=>new Promise(res=>{ if(ent.isFile) ent.file(f=>{files.push(f);res();}); else { const rd=ent.createReader(); const all=[]; const next=()=>rd.readEntries(async es=>{ if(!es.length){ for(const x of all) await walk(x); res(); } else { all.push(...es); next(); } }); next(); } }); for(const it of items) await walk(it); setFile(k,files); }
    else setFile(k,[...e.dataTransfer.files]);
  };
});

$('#go').onclick=async()=>{
  $('#runMsg').innerHTML=''; $('#summary').innerHTML=''; $('#busy').innerHTML='<span class="spinner"></span> Lecture des fichiers et calculs…';
  $('#go').disabled=true;
  await new Promise(r=>setTimeout(r,30));
  try{
    const prev=S&&S.validation&&S.period?{period:S.period,v:S.validation}:null;
    S=await F.run(inputs,{codes:loadCodes(),glRules:loadRules(),famMap:loadFam()});
    if(prev && prev.period===S.period) for(const a of Object.keys(S.validation)) if(prev.v[a] && prev.v[a].status!=='todo') S.validation[a]=prev.v[a];
    exported=false;
    if(S.blocking.length){ $('#runMsg').innerHTML=S.blocking.map(m=>`<div class="msg ko"><b>Préparation impossible.</b> ${esc(m)}</div>`).join(''); return; }
    F.refreshControl18(S);
    renderAll();
    $$('#nav button').forEach(b=>b.disabled=false);
  }catch(e){ console.error(e); $('#runMsg').innerHTML=`<div class="msg ko"><b>Erreur pendant la lecture :</b> ${esc(e.message)}</div>`; }
  finally{ $('#busy').innerHTML=''; $('#go').disabled=false; }
};

function renderAll(){ renderPayPart1(); renderSummary(); renderPivots(); renderControls(); renderStats(); renderAR(); renderImports(); renderDetected(); }

function counts(){ const c={KO:0,WARNING:0,INFO:0,OK:0}; S.controls.forEach(x=>c[x.res]++); return c; }
function renderSummary(){
  const c=counts(); const lines=F.summary(S);
  const nv=Object.values(S.validation).filter(v=>v.status==='ok').length, np=Object.keys(S.pivots).length;
  let h=`<div class="panel"><div class="top" style="display:flex;gap:10px;align-items:center;flex-wrap:wrap"><h2 style="margin:0">${esc(F.periodLabel(S.period))}</h2>
    <span class="pill p-KO">${c.KO} KO</span><span class="pill p-WARNING">${c.WARNING} WARNING</span><span class="pill p-INFO">${c.INFO} INFO</span><span class="pill p-OK">${c.OK} OK</span></div>
    <ul>${lines.map(l=>'<li>'+esc(l)+'</li>').join('')}</ul>`;
  if(S.warnings.length) h+=S.warnings.map(w=>`<div class="msg warn">${esc(w)}</div>`).join('');
  const ko=S.controls.filter(x=>x.res==='KO');
  if(ko.length) h+=`<div class="msg ko"><b>Alertes bloquantes :</b><ul style="margin:6px 0 0">${ko.slice(0,8).map(x=>`<li>${x.account?esc(x.account)+' – ':''}${esc(x.name)} : ${esc(x.expl)}</li>`).join('')}</ul>${ko.length>8?`… et ${ko.length-8} autres (onglet 3).`:''}</div>`;
  const glRows=S.gls.slice().sort((a,b)=>String(a.accFromName).localeCompare(String(b.accFromName))).map(g=>`<tr><td>${esc(g.accFromName||'?')}</td><td>${esc(g.file)}</td><td>${g.ignored?'<span class="pill st-todo">ignoré</span>':!S.accounts.includes(g.accFromName)?'<span class="pill p-WARNING">sans tableau</span>':S.vierge.blocks.some(b=>b.acc===g.accFromName&&b.synthetic)&&!g.errors.length?'<span class="pill p-WARNING">OK, sans bloc</span>':g.errors.length?'<span class="pill p-KO">KO</span>':'<span class="pill p-OK">OK</span>'}</td><td class="expl">${S.vierge.blocks.some(b=>b.acc===g.accFromName&&b.synthetic)&&!g.errors.length?'Pas de bloc dans le fichier vierge : pivot et tableau faits avec les totaux du Master. ':''}${g.ignored?`Ignoré par la règle « ${esc(g.accFromName)} = - » (Paramètres).`:!S.accounts.includes(g.accFromName)?`Pas de bloc ${esc(g.accFromName)} dans l'onglet Account Reconciliation du fichier vierge.`:g.errors.length?esc(g.errors.join(' ')):`onglet « ${esc(g.tab)} »${g.headerRow?', en-têtes ligne '+g.headerRow:''}, colonne « ${esc(g.groupColName)} », ${g.single?'tous les châssis du Master sur une ligne':g.map.size+' châssis'}${g.readNote?' ('+g.readNote+')':''}`}</td></tr>`).join('');
  const missingGL=S.accounts.filter(a=>!S.glByAcc[a]);
  h+=`<h3>Lecture des GL</h3>${missingGL.length?`<div class="msg ko">Aucun fichier GL pour : ${missingGL.join(', ')}. Le compte doit figurer dans le nom du fichier (ex. « GL 28305 BS Chassis… »).</div>`:''}<table><tr><th>Compte</th><th>Fichier</th><th>Lecture</th><th>Détail</th></tr>${glRows}</table>`;
  const ups=S.glUpdates?Object.values(S.glUpdates):[];
  const updAccs=Object.keys(S.glByAcc||{}).filter(a=>S.glByAcc[a]&&!S.glByAcc[a].errors.length&&!S.glByAcc[a].ignored).sort();
  const pend=a=>{ const pv=S.pivots&&S.pivots[a]; if(!pv||!pv.notFound) return 0; return pv.notFound.filter(m=>{ const s=pv.sugg&&pv.sugg.get(m.chassis); return !s||s.weak; }).length; };
  const pendAll=updAccs.filter(a=>pend(a)>0);
  const pvState=a=>S.vierge&&S.vierge.provisional?'<span class="muted">Master provisoire (GL + VD5A)</span>':!S.pivots[a]?'<span class="muted">pas de pivot</span>':(S.validation[a]||{}).status==='ok'?'<span class="pill st-ok">pivot validé</span>':'<span class="pill st-todo">pivot non validé</span>';
  h+=`<h3>Mise à jour des GL pour le mois suivant</h3><p class="muted" style="margin-top:-4px">Disponible pour chaque compte dès le lancement, sans attendre les pivots : colonne ${'20'+S.period} (mouvements du mois), nouveaux châssis rangés sur leur ligne${S.glByAcc&&S.glByAcc['28306']&&S.glByAcc['28306'].bns?' (28306 : concession du suivi BNS OTHER)':''}, châssis soldés. Si le pivot est validé, ses choix de ligne sont repris.</p>
  ${S.vierge&&!S.vierge.provisional?`<div class="msg ${pendAll.length?'warn':'okm'}" style="margin:6px 0"><b>Ordre conseillé :</b> 1. dans chaque pivot, acceptez les propositions sûres et choisissez les châssis incertains, puis « Appliquer » ; 2. ensuite seulement, « Mettre à jour » le GL du compte (pas besoin d'avoir validé le pivot) ; 3. « Valider ce pivot » : c'est à ce moment que le tableau Account Reconciliation du compte est calculé, à partir du pivot final. Un châssis encore incertain est écrit « To be checked ». Après un changement dans le pivot, la mise à jour du compte est effacée : cliquez à nouveau.${pendAll.length?`<br>Encore à choisir : ${pendAll.map(a=>`<a href="#pv-${a}" data-gopv="${a}">${a}</a> (${pend(a)})`).join(', ')}.`:' Tous les châssis sont rangés : vous pouvez mettre à jour les GL.'}</div>`:''}
  <div class="bar" style="margin-top:6px"><button class="btn small" id="updAll" ${updAccs.length?'':'disabled'}>Mettre à jour les ${updAccs.length} GL</button>${ups.some(u=>u.buf)?'<button class="btn small" id="recapGL">Télécharger le récapitulatif à recopier (Excel)</button><button class="btn small ghost" id="zipAll">Télécharger les copies des GL (zip)</button>':''}</div>
  <table><tr><th>Compte</th><th>Pivot</th><th></th><th>Résultat</th></tr>${updAccs.map(a=>{ const u=S.glUpdates&&S.glUpdates[a]; return `<tr><td><b>${esc(a)}</b></td><td>${pvState(a)}</td><td><button class="btn small ghost" data-upds="${esc(a)}">${u?'Refaire':'Mettre à jour'}</button>${pend(a)?`<br><a href="#pv-${esc(a)}" data-gopv="${esc(a)}" class="redt" style="font-size:12px">${pend(a)} châssis à choisir d'abord dans le pivot</a>`:''}</td><td>${!u?'':u.errors&&u.errors.length?'<span class="redt">'+esc(u.errors.join(' '))+'</span>':esc(u.sentence||'')+` <a href="#" data-dl="${esc(a)}">télécharger le GL</a> <details style="margin-top:4px"><summary style="cursor:pointer">détail</summary>${updHtml(u)}</details>`}</td></tr>`; }).join('')}</table>`;
  h+=`<div class="bar">${S.vierge&&S.vierge.provisional?'<span class="counter">Pivots et tableau AR : avec le fichier vierge</span>':`<span class="counter">${nv} / ${np} pivots validés</span><button class="btn" onclick="document.querySelector('[data-t=pivots]').click()">Valider les pivots →</button>`}<button class="btn red" id="exp1">Exporter le classeur Excel</button></div></div>`;
  $('#summary').innerHTML=h; $('#exp1').onclick=doExport;
  $$('[data-gopv]').forEach(x=>x.onclick=(e)=>{ e.preventDefault(); const nb=document.querySelector('[data-t=pivots]'); if(nb) nb.click(); setTimeout(()=>{ const c=$('#pv-'+x.dataset.gopv); if(c) c.scrollIntoView({block:'start'}); },60); });
  bindDl();
  $$('[data-upds]').forEach(b=>b.onclick=async()=>{ const a=b.dataset.upds; b.disabled=true; b.innerHTML='<span class="spinner"></span> GL '+esc(a)+'…'; await new Promise(r=>setTimeout(r,20)); await doUpdate(a); renderSummary(); if(S.pivots[a]) renderPivots(); });
  if($('#updAll')) $('#updAll').onclick=async()=>{ const b=$('#updAll'); b.disabled=true; for(const a of updAccs){ b.innerHTML=`<span class="spinner"></span> GL ${a}…`; await new Promise(r=>setTimeout(r,20)); await doUpdate(a); } renderSummary(); renderPivots(); };
  if($('#recapGL')) $('#recapGL').onclick=async()=>{ const {buf,fname}=await F.exportGLChanges(S); saveBlob(buf,fname); };
  if($('#zipAll')) $('#zipAll').onclick=async()=>{ const z=new JSZip(); for(const u of Object.values(S.glUpdates)) if(u.buf) z.file(u.fname,u.buf); const buf=await z.generateAsync({type:'arraybuffer'}); const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob([buf],{type:'application/zip'})); a.download=`GL mis à jour ${'20'+S.period}.zip`; document.body.appendChild(a); a.click(); setTimeout(()=>a.remove(),1500); };
  $('#pvBadge').innerHTML=`<span class="badge" style="background:${nv===np?'var(--ok)':'#9ca3af'}">${nv}/${np}</span>`;
  $('#ctBadge').innerHTML=c.KO?`<span class="badge" style="background:var(--ko)">${c.KO}</span>`:(c.WARNING?`<span class="badge" style="background:var(--warn)">${c.WARNING}</span>`:'');
}

function statusPill(v){ const t={todo:'À valider',ok:'Validé',review:'À revoir'}[v.status]; return `<span class="pill st-${v.status}">${t}</span>`+(v.status!=='todo'?` <span class="muted" style="font-size:12px">${esc(v.by)} – ${esc(v.at)}</span>`:''); }

function ovInput(a,ch,val,lock){ return `<input list="dlo-${a}" data-ov="${a}" data-ch="${esc(ch)}" value="${esc(val||'')}" placeholder="choisir la ligne" ${lock?'disabled':''} style="width:150px;font-size:12px">`; }
function renderPivots(){
  if(S.vierge&&S.vierge.provisional){ $('#t-pivots').innerHTML=`<div class="panel"><h2>Pivots par compte</h2><div class="msg info">Le pivot croise le <b>Master du fichier vierge</b> avec chaque GL : il sera disponible quand le fichier vierge sera chargé (relancez la préparation). En attendant, la mise à jour des GL se fait depuis l'onglet 1 (« Mise à jour des GL pour le mois suivant »).</div></div>`; return; }
  const np=Object.keys(S.pivots).length, nv=Object.values(S.validation).filter(v=>v.status==='ok').length;
  let h=`<h2>Pivots par compte (Master × GL, onglet ${S.N})</h2><div class="bar"><span class="counter">${nv} / ${np} pivots validés</span><button class="btn red" id="exp2">Exporter le classeur Excel</button>${exported?'<span class="muted">Classeur exporté : l\'annulation des validations n\'est plus possible.</span>':''}</div>`;
  for(const a of S.accounts){
    const blk=S.vierge.blocks.find(b=>b.acc===a), pv=S.pivots[a], gl=S.glByAcc[a];
    h+=`<div class="card" id="pv-${a}"><div class="top"><h3>${a} – ${esc(F.periodFile(S.period))}${blk.label?' – '+esc(blk.label):''}</h3>`;
    if(!pv){ h+=`<span class="pill p-KO">KO</span></div><div class="msg ko">${gl?esc(gl.errors.join(' ')):'Aucun GL '+a+' dans le dossier'} : pas de pivot, le tableau de ce compte n'est pas rempli.</div></div>`; continue; }
    const v=S.validation[a]||{status:'todo'};
    h+=statusPill(v)+(v.reset?`<span class="pill p-WARNING">pivot modifié après validation : à valider de nouveau</span>`:'')+`<span class="muted" style="font-size:12px">GL : ${esc(gl.file)} · colonne « ${esc(gl.groupColName)} »</span></div><div class="pivwrap"><div><table><tr><th>Étiquettes de lignes</th><th class="n">Somme de Amount</th><th class="n">Somme de CountryCode</th></tr>`;
    const npg={}, nmg={}; for(const p of pv.proposed) npg[p.group]=(npg[p.group]||0)+1; for(const p of pv.manual||[]) nmg[p.group]=(nmg[p.group]||0)+1;
    for(const G of F.pivotGroupsSorted(pv)){
      h+=`<tr class="grp"><td>${esc(G.name)}${npg[G.name]?` <span class="pill p-WARNING" title="nouveaux châssis rangés d'après le client final / la concession du Master">+${npg[G.name]} nouveau${npg[G.name]>1?'x':''}</span>`:''}${nmg[G.name]?` <span class="pill" style="background:#e0e7ff;color:#1e3a8a" title="groupe saisi dans l'outil">+${nmg[G.name]} saisi${nmg[G.name]>1?'s':''}</span>`:''}</td><td class="n">${fmt(G.amt)}</td><td class="n">${G.cnt}</td></tr>`;
      for(const [y,yv] of [...G.years.entries()].sort((x,z)=>String(x[0]).localeCompare(String(z[0])))) h+=`<tr class="yr"><td>${esc(y)}</td><td class="n">${fmt(yv.amt)}</td><td class="n">${yv.cnt}</td></tr>`;
    }
    h+=`<tr class="tot"><td>Total général</td><td class="n">${fmt(pv.total)}</td><td class="n">${pv.count}</td></tr></table></div><div>`;
    const lockOv=v.status!=='todo';
    h+=`<table class="kv"><tr><td>Contrôle 7 – total pivot = Master = H</td><td>${pv.c7?'<span class="pill p-OK">OK</span>':'<span class="pill p-KO">KO</span>'} pivot ${fmt(pv.total)} · Master ${fmt(pv.masterTotal)} · H ${fmt(blk.H)}</td></tr>
      ${pv.proposed.length?`<tr><td>Nouveaux châssis – groupe trouvé</td><td><span class="pill p-OK">${pv.proposed.length}</span> rangés d'après le Master (client final / concession) : <details style="display:inline"><summary style="cursor:pointer;display:inline">voir</summary><div style="max-height:220px;overflow:auto;font-size:12px">${pv.proposed.map(p=>esc(p.chassis)+' ('+fmt(p.amt)+') → <b>'+esc(p.group)+'</b> <span class="muted">'+esc(p.from)+'</span>').join('<br>')}</div></details></td></tr>`:''}
      ${pv.famWarn&&pv.famWarn.length?`<tr><td>ALPHA / GAMMA : concession ≠ ligne du GL</td><td><span class="pill p-WARNING">${pv.famWarn.length}</span> « ALPHA » = ALPHA Group, « GAMMA » = BETA Group. Le GL est gardé tel quel ; à vérifier :<br>${pv.famWarn.map(w=>esc(w.chassis)+' ('+fmt(w.amt)+', '+esc(w.year==null?'':w.year)+', '+esc(w.dealer||'')+') rangé <b>'+esc(w.group)+'</b> → '+`<button class="btn small ghost" data-ovq="${a}" data-ch="${esc(w.chassis)}" data-g="${esc(w.to)}" ${lockOv?'disabled':''}>${esc(w.to)}</button> <button class="btn small ghost" data-ovq="${a}" data-ch="${esc(w.chassis)}" data-g="${esc(w.group)}" ${lockOv?'disabled':''}>garder ${esc(w.group)}</button>`).join('<br>')}</td></tr>`:''}
      ${pv.debtorFix&&pv.debtorFix.length?`<tr><td>Ligne corrigée d'après le débiteur</td><td><span class="pill p-WARNING">${pv.debtorFix.length}</span> rangés autrement dans le GL ; mis sur la ligne de leur débiteur (table Dealer → AR v4) :<br>${pv.debtorFix.map(w=>esc(w.chassis)+' ('+fmt(w.amt)+', '+esc(w.year==null?'':w.year)+', '+esc(w.debtor)+') GL <b>'+esc(w.from)+'</b> → <b>'+esc(w.to)+'</b> '+`<button class="btn small ghost" data-ovq="${a}" data-ch="${esc(w.chassis)}" data-g="${esc(w.from)}" ${lockOv?'disabled':''} title="garder la ligne écrite dans le GL">garder ${esc(w.from)}</button>`).join('<br>')}</td></tr>`:''}
      ${pv.dealerWarn&&pv.dealerWarn.length?`<tr><td>Ligne du GL ≠ ligne du dealer</td><td><span class="pill p-WARNING">${pv.dealerWarn.length}</span> à vérifier dans le GL :<br>${pv.dealerWarn.map(w=>esc(w.chassis)+' ('+fmt(w.amt)+', '+esc(w.year==null?'':w.year)+', '+esc(w.dealer)+') rangé <b>'+esc(w.group)+'</b>, table Dealer → AR : <b>'+esc(w.ar)+'</b> → '+ovInput(a,w.chassis,'',lockOv)+` <button class="btn small ghost" data-ovq="${a}" data-ch="${esc(w.chassis)}" data-g="${esc(w.ar)}" ${lockOv?'disabled':''}>${esc(w.ar)}</button> <button class="btn small ghost" data-ovq="${a}" data-ch="${esc(w.chassis)}" data-g="${esc(w.group)}" ${lockOv?'disabled':''}>garder ${esc(w.group)}</button>`).join('<br>')}</td></tr>`:''}
      ${pv.tariffWarn&&pv.tariffWarn.length?`<tr><td>Montant ≠ tarif du groupement</td><td><span class="pill p-WARNING">${pv.tariffWarn.length}</span> à vérifier dans le GL :<br>${pv.tariffWarn.map(w=>esc(w.chassis)+' ('+fmt(w.amt)+', '+esc(w.endc||w.debtor||'')+') rangé <b>'+esc(w.group)+'</b>, montant = tarif <b>'+esc(w.tg)+'</b> ('+w.n+' châssis) → '+ovInput(a,w.chassis,'',lockOv)+` <button class="btn small ghost" data-ovq="${a}" data-ch="${esc(w.chassis)}" data-g="${esc(w.tg)}" ${lockOv?'disabled':''}>${esc(w.tg)}</button> <button class="btn small ghost" data-ovq="${a}" data-ch="${esc(w.chassis)}" data-g="${esc(w.group)}" ${lockOv?'disabled':''}>garder ${esc(w.group)}</button>`).join('<br>')}</td></tr>`:''}
      <tr><td>Changer la ligne d'un châssis</td><td><datalist id="dlo-${a}">${[...new Set([...(gl.usedG||[]),...[...pv.groups.keys()].filter(g=>g!==F.NOT_FOUND&&!/^DUMMY/.test(g))])].sort((x,z)=>x.localeCompare(z,'fr')).map(g=>`<option value="${esc(g)}">`).join('')}</datalist>
        ${(pv.overrides||[]).length?`<div style="margin-bottom:6px"><b>${pv.overrides.length} châssis changés de ligne</b> (le GL du mois suivant sera mis à jour) :<br>${pv.overrides.map(o=>esc(o.chassis)+' ('+fmt(o.amt)+', '+esc(o.endc||o.debtor||'')+') : '+(o.from===o.to?'<span class="green">confirmé dans</span> ':esc(o.from)+' → ')+ovInput(a,o.chassis,o.to,lockOv)+` <button class="btn small ghost" data-ovq="${a}" data-ch="${esc(o.chassis)}" data-g="" ${lockOv?'disabled':''} title="revenir à la ligne du GL">annuler</button>`).join('<br>')}</div>`:''}
        <input data-ovch="${a}" placeholder="n° de châssis (ex. 0X000000)" ${lockOv?'disabled':''} style="width:180px;font-size:12px"> → <input list="dlo-${a}" data-ovg="${a}" placeholder="ligne (ex. GROUPEMENT A)" ${lockOv?'disabled':''} style="width:150px;font-size:12px">
        <button class="btn small" data-ovok="${a}" ${lockOv?'disabled':''}>Appliquer et recalculer</button> <span class="muted" id="ovm-${a}" style="font-size:12px">${lockOv?'Annulez la validation du pivot pour changer une ligne.':''}</span></td></tr>
      <tr><td>Contrôle 8 – châssis à choisir</td><td>${pv.notFound.length?`<span class="pill p-WARNING">${pv.notFound.length}</span> `+pv.notFound.slice(0,12).map(m=>esc(m.chassis)+' ('+fmt(m.amt)+')').join(', '):'<span class="pill p-OK">0</span>'}</td></tr>
      <tr><td>Contrôle 9 – doublons dans le GL</td><td>${pv.dups.length?`<span class="pill p-WARNING">${pv.dups.length}</span> `+pv.dups.slice(0,12).map(d=>esc(d.chassis)+' ×'+d.n).join(', '):'<span class="pill p-OK">0</span>'}</td></tr>
      <tr><td>Totaux par année (E, F, G)</td><td>${S.ar[a]&&S.ar[a].ok?'<span class="green">retombent sur les totaux donnés</span>':'<span class="redt">'+esc(S.ar[a]?S.ar[a].gapExpl:'')+'</span>'}</td></tr></table>`;
    const toSet=[...pv.notFound,...(pv.manual||[])];
    if(toSet.length||pv.proposed.length){
      const grps=[...new Set([...(gl.usedG||[]),...[...pv.groups.keys()].filter(g=>g!==F.NOT_FOUND&&!/^DUMMY/.test(g))])].sort((x,z)=>x.localeCompare(z,'fr'));
      const cur=(gl.manual)||{}, lock=v.status!=='todo';
      h+=`<div class="msg ${pv.notFound.length?'warn':'okm'}" style="margin-top:8px"><b>${pv.notFound.length?pv.notFound.length+' châssis à choisir':'Tous les nouveaux châssis sont rangés'}</b> – ${pv.notFound.length?'client final et concession inconnus du GL, ou rangés dans des groupes différents.':'groupes saisis ci-dessous, modifiables.'} Choisissez la ligne Account Reconciliation (liste des groupes du GL, ou tapez un nouveau nom), puis « Appliquer ». ${lock?'<br><i>Annulez la validation du pivot pour modifier.</i>':''}
      <datalist id="dl-${a}">${grps.map(g=>`<option value="${esc(g)}">`).join('')}</datalist>
      <div style="max-height:300px;overflow:auto;margin-top:6px"><table style="font-size:12px"><tr><th>Châssis</th><th class="n">Montant</th><th>Année</th><th>Concession</th><th>Client final</th><th>Proposition de l'outil</th><th>Ligne Account Reconciliation</th></tr>
      ${toSet.map(m=>{ const sg=pv.sugg&&pv.sugg.get(m.chassis); return `<tr${sg&&sg.weak?' style="background:#fff4e5"':''}><td>${esc(m.chassis)}</td><td class="n">${fmt(m.amt)}</td><td>${esc(m.year==null?'':m.year)}</td><td>${esc(m.debtor||'')}</td><td>${esc(m.endc||'')}</td><td>${sg&&!cur[m.chassis]?`<button class="btn small ghost" data-sg="${a}" data-ch="${esc(m.chassis)}" data-g="${esc(sg.group)}" data-endc="${esc(m.endc||'')}" ${lock?'disabled':''} title="${esc(sg.from)}">✓ ${esc(sg.group)}</button>${sg.weak?' <span class="redt" style="font-size:11px">incertain</span>':''}<div class="muted" style="font-size:11px;max-width:260px">${esc(sg.from)}</div>`:sg?'<span class="muted">—</span>':'<span class="muted">aucune</span>'}</td><td><input list="dl-${a}" data-man="${a}" data-ch="${esc(m.chassis)}" data-endc="${esc(m.endc||'')}" value="${esc(cur[m.chassis]||'')}" placeholder="à choisir" ${lock?'disabled':''} style="width:190px"></td></tr>`; }).join('')}</table></div>
      ${pv.sugg&&[...pv.notFound].some(m=>{const sg=pv.sugg.get(m.chassis); return sg&&!sg.weak;})?`<div class="bar" style="margin-top:6px"><button class="btn small" data-sgall="${a}" ${lock?'disabled':''}>Accepter les ${pv.notFound.filter(m=>{const sg=pv.sugg.get(m.chassis); return sg&&!sg.weak;}).length} propositions sûres</button><span class="muted" style="font-size:12px">Les propositions « incertaines » (en orange) sont à choisir une par une.</span></div>`:''}
      ${pv.proposed.length?`<details style="margin-top:8px"${pv.proposed.some(x=>x.weak)?' open':''}><summary style="cursor:pointer"><b>${pv.proposed.length} nouveaux châssis rangés automatiquement</b>${pv.proposed.some(x=>x.weak)?` dont <span class="redt"><b>${pv.proposed.filter(x=>x.weak).length} à confirmer</b></span> (en orange : groupe trouvé par la table de référence, un nom approchant ou la concession seule)`:''} – cliquez pour vérifier ou corriger un groupe</summary><div style="max-height:300px;overflow:auto;margin-top:6px"><table style="font-size:12px"><tr><th>Châssis</th><th class="n">Montant</th><th>Concession</th><th>Client final</th><th>Trouvé par</th><th>Ligne Account Reconciliation</th></tr>
      ${[...pv.proposed].sort((x,y)=>(y.weak?1:0)-(x.weak?1:0)).map(m=>`<tr${m.weak?' style="background:#fff4e5"':''}><td>${esc(m.chassis)}${m.weak?' <b class="redt">à confirmer</b>':''}</td><td class="n">${fmt(m.amt)}</td><td>${esc(m.debtor||'')}</td><td>${esc(m.endc||'')}</td><td class="muted">${esc(m.from)}</td><td><input list="dl-${a}" data-man="${a}" data-ch="${esc(m.chassis)}" data-endc="${esc(m.endc||'')}" ${m.weak?'data-weak="1"':''} data-auto="${esc(m.group)}" value="${esc(m.group)}" ${lock?'disabled':''} style="width:190px"></td></tr>`).join('')}</table></div></details>`:''}
      <div class="bar"><button class="btn small" data-manok="${a}" ${lock?'disabled':''}>Appliquer</button></div></div>`;
    }
    if(v.status==='review') h+=`<div class="msg ko"><b>À revoir :</b> ${esc(v.comment)}</div>`;
    h+=`<div class="bar">`;
    if(v.status==='todo'){
      h+=`<button class="btn" data-val="${a}" ${pv.c7?'':'disabled'}>Valider ce pivot</button><button class="btn red" data-rev="${a}">À revoir</button>`;
      if(!pv.c7) h+=`<span class="redt" style="font-size:12px">Validation impossible : le contrôle 7 est KO (le pivot ne retombe pas sur H).</span>`;
    } else { h+=`<button class="btn ghost small" data-undo="${a}" ${exported?'disabled':''}>Annuler la validation</button>`; if(v.status==='ok') h+=`<button class="btn small" data-upd="${a}">Préparer le GL du mois suivant</button>`; }

    h+=`</div><div class="hidden" id="rev-${a}"><textarea rows="2" placeholder="Commentaire obligatoire : ce qui est à revoir"></textarea><div class="bar"><button class="btn red small" data-revok="${a}">Enregistrer « À revoir »</button></div></div></div></div><div id="upd-${a}">${S.glUpdates&&S.glUpdates[a]?updHtml(S.glUpdates[a]):''}</div></div>`;
  }
  const el=$('#t-pivots'); el.innerHTML=h;
  $('#exp2').onclick=doExport;
  const who=()=>{const w=$('#who').value.trim(); if(!w){ alert('Indiquez votre nom en haut à droite avant de valider.'); $('#who').focus(); } return w;};
  const now=()=>new Date().toLocaleString('fr-FR',{dateStyle:'short',timeStyle:'short'});
  $$('[data-val]',el).forEach(b=>b.onclick=()=>{const w=who(); if(!w)return; validateAndCompute(b.dataset.val,w,now());});
  $$('[data-rev]',el).forEach(b=>b.onclick=()=>$('#rev-'+b.dataset.rev).classList.toggle('hidden'));
  $$('[data-revok]',el).forEach(b=>b.onclick=()=>{const a=b.dataset.revok; const t=$('#rev-'+a+' textarea').value.trim(); if(!t){alert('Le commentaire est obligatoire.');return;} const w=who(); if(!w)return; S.validation[a]={status:'review',by:w,at:now(),comment:t}; after(a);});
  $$('[data-undo]',el).forEach(b=>b.onclick=()=>{S.validation[b.dataset.undo]={status:'todo'}; after(b.dataset.undo);});

  const applyOv=(a,ov)=>{ const gl=S.glByAcc[a]; F.regroup(S,a,(gl&&gl.manual)||{},[],ov); if(S.glUpdates) delete S.glUpdates[a]; renderPayPart1(); renderSummary(); renderPivots(); renderControls(); renderStats(); renderAR(); const c=$('#pv-'+a); if(c) c.scrollIntoView({block:'start'}); const m=$('#ovm-'+a); if(m) m.textContent=`Recalculé : ${Object.keys(ov).length} châssis traité(s).`; };
  $$('[data-ovq]',el).forEach(b=>b.onclick=()=>{ const a=b.dataset.ovq; applyOv(a,{[b.dataset.ch]:b.dataset.g}); });
  $$('[data-ovok]',el).forEach(b=>b.onclick=()=>{
    const a=b.dataset.ovok, ov={}, pv=S.pivots[a];
    $$(`[data-ov="${a}"]`,el).forEach(i=>{ const g=i.value.trim(), ch=i.dataset.ch; const cur=(pv.overrides||[]).find(o=>o.chassis===ch); if(g&&(!cur||cur.to!==g)) ov[ch]=g; });
    const chI=$(`[data-ovch="${a}"]`,el), gI=$(`[data-ovg="${a}"]`,el), ch=(chI.value||'').trim().toUpperCase().replace(/\s+/g,''), g=(gI.value||'').trim();
    if(ch||g){ if(!ch||!g){ $('#ovm-'+a).textContent='Indiquez le châssis ET la ligne.'; return; } const known=[...pv.groups.values()].some(G=>G.chassis.has(ch)); if(!known){ $('#ovm-'+a).textContent=`Châssis ${ch} absent du Master de ce compte.`; return; } ov[ch]=g; }
    if(!Object.keys(ov).length){ $('#ovm-'+a).textContent='Aucun changement.'; return; }
    applyOv(a,ov);
  });

  const acceptSg=(a,list)=>{ const gl=S.glByAcc[a]; const mp=Object.assign({},(gl&&gl.manual)||{}), lp=[]; for(const [ch,g,endc] of list){ mp[ch]=g; if(endc) lp.push([endc,g]); } F.regroup(S,a,mp,lp); if(S.glUpdates) delete S.glUpdates[a]; renderPayPart1(); renderSummary(); renderPivots(); renderControls(); renderStats(); renderAR(); const c=$('#pv-'+a); if(c) c.scrollIntoView({block:'start'}); };
  $$('[data-sg]',el).forEach(b=>b.onclick=()=>acceptSg(b.dataset.sg,[[b.dataset.ch,b.dataset.g,b.dataset.endc]]));
  $$('[data-sgall]',el).forEach(b=>b.onclick=()=>{ const a=b.dataset.sgall, pv=S.pivots[a]; acceptSg(a,pv.notFound.map(m=>[m.chassis,pv.sugg.get(m.chassis),m.endc]).filter(x=>x[1]&&!x[1].weak).map(x=>[x[0],x[1].group,x[2]])); });
  $$('[data-manok]',el).forEach(b=>b.onclick=()=>{ const a=b.dataset.manok, mp={}, lp=[]; $$(`[data-man="${a}"]`,el).forEach(i=>{ const g=i.value.trim(); if(g&&g!==(i.dataset.auto||'')) mp[i.dataset.ch]=g; if(g&&i.dataset.endc&&(g!==(i.dataset.auto||'')||i.dataset.weak)) lp.push([i.dataset.endc,g]); }); F.regroup(S,a,mp,lp); if(S.glUpdates) delete S.glUpdates[a]; renderPayPart1(); renderSummary(); renderPivots(); renderControls(); renderStats(); renderAR(); const c=$('#pv-'+a); if(c) c.scrollIntoView({block:'start'}); });
  $$('[data-upd]',el).forEach(b=>b.onclick=async()=>{ const a=b.dataset.upd; b.disabled=true; b.innerHTML='<span class="spinner"></span> Préparation…'; await doUpdate(a); b.disabled=false; b.textContent='Préparer à nouveau'; $('#upd-'+a).innerHTML=updHtml(S.glUpdates[a]); bindDl(); renderSummary(); });
  bindDl();
}

const ok=(b)=>b?'<span class="pill p-OK">OK</span>':'<span class="pill p-KO">KO</span>';
async function doUpdate(a){ S.glUpdates=S.glUpdates||{}; try{ S.glUpdates[a]=await F.updateGL(S,a); }catch(e){ console.error(e); S.glUpdates[a]={acc:a,errors:['Erreur pendant la mise à jour : '+e.message],flagged:[],newRows:[]}; } }
function updHtml(r){
  if(r.errors&&r.errors.length) return `<div class="msg ko"><b>Mise à jour du GL ${esc(r.acc)} impossible :</b> ${esc(r.errors.join(' '))}</div>`;
  const ex=r.testMode;
  const gap=F.r2(r.monthTotal-r.rvxMove);
  let h=`<div class="msg ${r.okBalance&&r.okMove?'okm':'warn'}"><b>${esc(r.sentence)}</b>
  <div style="margin:6px 0 0;font-size:13px;line-height:1.9">
   ${r.okPrev==null?'':ok(r.okPrev)} solde du GL à fin ${r.prevLabel} (cumul des mois déjà saisis) ${fmt(r.prevTotal)} €${r.aoPrev!=null?` — solde ${r.prevLabel} du compte (Account Overview) ${fmt(r.aoPrev)} €${r.okPrev?'':` <b class="redt">(écart ${fmt(F.r2(r.prevTotal-r.aoPrev))} € : le GL était déjà décalé à fin ${r.prevLabel})</b>`}`:''}<br>
   ${ok(r.okMove)} total de la colonne ${fmt(r.monthTotal)} € = RVX5A ${esc(r.acc)} ${fmt(r.rvxMain)} + ${esc(r.linked||'compte lié')} ${fmt(r.rvxLinked)} = ${fmt(r.rvxMove)} €${r.okMove?'':` <b class="redt">(écart ${fmt(gap)} €)</b>`}<br>
   ${r.mode==='vd5a'?`${r.gapIsOld?'<span class="pill p-WARNING">écart ancien</span>':ok(false)} solde du GL après saisie ${fmt(r.glTotal)} € ≠ Master ${fmt(r.masterTotal)} € : écart ${fmt(r.balanceGap)} €${r.gapIsOld?' = écart qui existait déjà à fin '+r.prevLabel+', pas créé ce mois':''}</div>
   <div class="msg info" style="font-size:13px;margin-top:8px">Le GL était déjà décalé de <b>${fmt(r.prevGap)} €</b> à fin ${r.prevLabel}. Pour ne pas cacher cet écart dans le mois, la colonne ${r.month} est remplie avec les <b>mouvements réels du mois</b> (VD5A ${esc(r.acc)} + ${esc(r.linked||'compte lié')}), comme le fait la contrôleuse, et non avec « Master − cumul ».${(r.missingPrev||[]).length?` ${r.missingPrev.length} châssis provisionnés dans le Master sont absents du GL sans mouvement ce mois (${fmt(r.missingPrevTotal)} €) : ce sont des provisions anciennes jamais saisies dans le GL, à vérifier avec la contrôleuse (${esc(r.missingPrev.slice(0,8).map(x=>x.chassis).join(', '))}${r.missingPrev.length>8?'…':''}).`:''} L'écart ancien reste à expliquer à part.</div>`:`${ok(r.okBalance)} solde du GL après saisie = Master${r.H!=null?' = H':''} ${fmt(r.masterTotal)} €</div>`}
  ${r.uncalc&&r.uncalc.length?`<div class="msg warn" style="font-size:13px;margin-top:8px"><b>${r.uncalc.length} cellule(s) du GL avec une formule sans valeur</b> (comptée(s) 0 dans le solde) : ${r.uncalc.map(u=>`<b>${esc(u.cell)}</b> (${u.month}, ${esc(u.line)}) <code>${esc(u.f)}</code>`).join(' ; ')}. Vérifiez la cellule source (ex. onglet de calcul non rempli pour ce mois).</div>`:''}
  ${r.regrouped&&r.regrouped.length?`<div class="msg info" style="font-size:13px;margin-top:8px"><b>${r.regrouped.length} châssis changés de ligne dans l'outil</b> – à reporter dans la colonne de groupe du GL (déjà fait dans le GL téléchargé) :<br>${r.regrouped.map(x=>`<b>${esc(x.cell)}</b> ${esc(x.chassis)} : ${esc(x.from)} → <b>${esc(x.to)}</b>`).join('<br>')}</div>`:''}
  <h4 style="margin:14px 0 6px;color:var(--navy)">1. Mouvements du mois à saisir – colonne ${r.month} (${r.monthLetter}) : ${r.toEnter.filter(e=>!F.eq(e.mv,0)).length} cellule(s)</h4>`;
  if(!r.toEnter.length) h+=`<p class="muted" style="margin:0">Aucun mouvement ce mois sur ce GL.</p>`;
  else h+=`<div style="max-height:320px;overflow:auto;border:1px solid var(--line);border-radius:8px"><table><tr><th>Cellule</th><th>${r.aggregate?'Ligne du GL':'Châssis'}</th><th class="n">Valeur à saisir</th><th>Remarque</th>${ex?'<th class="n">Déjà dans le GL</th>':''}</tr>${r.toEnter.map(e=>`<tr><td><b>${e.cell}</b></td><td>${esc(e.chassis)}</td><td class="n">${fmt(e.mv)}</td><td class="muted" style="font-size:12px">${esc(e.note||'')}</td>${ex?`<td class="n ${e.existing==null?'':(F.eq(e.existing,e.mv)?'green':'redt')}">${e.existing==null?'vide':fmt(e.existing)}</td>`:''}</tr>`).join('')}</table></div>
  ${ex?`<p style="font-size:12px;margin:6px 0 0" class="${r.alreadyDiff?'redt':'green'}">Test sur un mois déjà saisi : ${r.alreadySame} / ${r.alreadySame+r.alreadyDiff} cellules identiques à ce que la contrôleuse a saisi${r.alreadyDiff?`, ${r.alreadyDiff} différente(s)`:''} · total saisi par la contrôleuse ${fmt(r.existingTotal)} € / total calculé ${fmt(r.monthTotal)} €.</p>`:''}
  ${r.aggregate?'':`<div class="copy" style="margin-top:8px"><button class="btn small ghost" data-cpm="${esc(r.acc)}">Ou copier toute la colonne → coller en ${r.monthLetter}${r.firstRow}</button></div>`}`;
  if(!r.aggregate) h+=`<h4 style="margin:14px 0 6px;color:var(--navy)">2. Nouveaux châssis à ajouter en bas du bloc : ${r.newRows.length}</h4>`;
  if(!r.aggregate&&r.newRows.length) h+=`<p class="muted" style="font-size:12px;margin:0 0 6px">Colonne de groupe : ${(r.guessed||[]).length} rangé(s) (vos choix du pivot, sinon propositions sûres de l'outil) ; ${r.tbc||0} « To be checked » : proposition incertaine ou aucune proposition – à choisir dans le pivot puis « Refaire », ou à compléter dans le GL.</p>`;
  if(r.aggregate) h+=`<p class="muted" style="font-size:12px;margin:8px 0 0">GL sans détail par châssis : les lignes du mois viennent du RVX5A (${esc(r.acc)} → provisions générées, ${esc(r.linked||'compte lié')} → factures payées) ; un écart avec le Master est proposé sur la ligne W/UP, à confirmer.</p>`;
  else if(!r.newRows.length) h+=`<p class="muted" style="margin:0">Aucun nouveau châssis ce mois.</p>`;
  else { const cols=r.layout.map((t,i)=>i+1).filter(c=>r.newRows.some(n=>n.cells[c-1]!=null&&n.cells[c-1]!==''));
    h+=`<div style="max-height:320px;overflow:auto;border:1px solid var(--line);border-radius:8px"><table><tr>${cols.map(c=>`<th>${r.colLetter(c)} ${esc(r.layout[c-1])}</th>`).join('')}<th>Remarque</th></tr>${r.newRows.map(n=>`<tr>${cols.map(c=>{const v=n.cells[c-1];return `<td class="${typeof v==='number'?'n':''} ${v==='To be checked'?'redt':''}">${typeof v==='number'?(Number.isInteger(v)?String(v):fmt(v)):esc(v==null?'':v)}</td>`;}).join('')}<td class="muted">${n.amt<0?'nouvelle provision':n.amt>0?'payé ce mois':''}${n.hint?' · '+esc(n.hint):''}</td></tr>`).join('')}</table></div>
    <div class="copy" style="margin-top:8px">${r.segments.map(([a,b])=>`<button class="btn small" data-cpn="${esc(r.acc)}" data-seg="${a}-${b}">Copier ${r.colLetter(a)}${a!==b?':'+r.colLetter(b):''}</button>`).join('')}<span class="muted" style="font-size:12px">à coller dans la première ligne libre du bloc ; les colonnes à formule (${[...r.tplFormulaCols].filter(c=>c<=r.layout.length).map(r.colLetter).join(', ')}) ne sont pas copiées</span></div>`; }
  h+=`<span class="muted" id="cpmsg-${esc(r.acc)}" style="font-size:12px"></span>`;
  const cl=r.cleared||[], du=r.flagged.filter(f=>f.dup);
  if(cl.length||du.length||(r.formulaSkipped||[]).length) h+=`<details style="margin-top:10px"><summary class="muted" style="cursor:pointer;font-size:13px">Détails (${cl.length} châssis payés ce mois${du.length?', '+du.length+' doublon(s)':''})</summary><p style="font-size:12px">${cl.length?'Payés ce mois (absents du Master, déjà compris dans le point 1) : '+cl.map(f=>`${esc(f.chassis)} (${fmt(-f.solde)} €)`).join(', ')+'.':''}${du.length?'<br>Doublons : mouvement porté par la 1re ligne du châssis.':''}${(r.formulaSkipped||[]).length?`<br>Cellules du mois avec une formule, non modifiées : lignes ${r.formulaSkipped.join(', ')}.`:''}</p></details>`;
  h+=`<div class="bar" style="margin-top:10px"><button class="btn small ghost" data-dl="${esc(r.acc)}">Télécharger la copie du GL mise à jour</button></div></div>`;
  return h;
}
function saveBlob(buf,name){ const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})); a.download=name; document.body.appendChild(a); a.click(); setTimeout(()=>{a.remove(); URL.revokeObjectURL(a.href);},1500); }
async function copyText(t){ try{ await navigator.clipboard.writeText(t); }catch(e){ const ta=document.createElement('textarea'); ta.value=t; document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove(); } }
const tsv=v=>v==null?'':(typeof v==='number'?String(F.r2(v)).replace('.',','):String(v).replace(/[\t\r\n]+/g,' '));
function bindDl(){
  $$('[data-dl]').forEach(b=>b.onclick=(e)=>{ e.preventDefault(); const r=S.glUpdates[b.dataset.dl]; if(r&&r.buf) saveBlob(r.buf,r.fname); });
  $$('[data-cpm]').forEach(b=>b.onclick=async()=>{ const r=S.glUpdates[b.dataset.cpm]; await copyText(r.monthList.map(e=>e.mv==null||F.eq(e.mv,0)?'':tsv(e.mv)).join('\r\n')); $('#cpmsg-'+r.acc).textContent=`Colonne ${r.month} copiée : collez-la en ${r.monthLetter}${r.firstRow} du GL.`; });
  $$('[data-cpn]').forEach(b=>b.onclick=async()=>{ const r=S.glUpdates[b.dataset.cpn]; const [a,z]=b.dataset.seg.split('-').map(Number); await copyText(r.newRows.map(n=>n.cells.slice(a-1,z).map(tsv).join('\t')).join('\r\n')); $('#cpmsg-'+r.acc).textContent=`Nouveaux châssis, colonnes ${r.colLetter(a)}${a!==z?' à '+r.colLetter(z):''} copiées : collez en ${r.colLetter(a)} de la première ligne libre du bloc.`; });
}

function busy(on,txt){ const o=$('#arBusy'); if(!o) return; o.classList.toggle('on',!!on); if(txt!=null) $('#arBusyTxt').textContent=txt; }
function validateAndCompute(a,w,at){
  busy(true,`Compte ${a} : pivot validé. Reconstruction du pivot avec vos choix, puis calcul du tableau (nombre de châssis, par châssis, montants, écarts) et contrôle pivot ↔ tableau.`);
  const t0=Date.now();
  setTimeout(()=>{
    let err=null;
    try{ F.computeAR(S,a); }catch(e){ err=e; console.error(e); }
    setTimeout(()=>{
      busy(false);
      if(err){ alert(`Le calcul du tableau AR du compte ${a} a échoué : ${err.message}. Le pivot n'est pas validé.`); after(a); return; }
      S.validation[a]={status:'ok',by:w,at};
      after(a);
    }, Math.max(0,700-(Date.now()-t0)));
  },60);
}

function ensureFinalAR(){ for(const [a,v] of Object.entries(S.validation||{})) if(v.status==='ok'&&S.ar[a]&&S.ar[a].draft){ try{ F.computeAR(S,a); }catch(e){ console.error(e); } } }
function after(a){ F.refreshControl18(S); renderPivots(); renderSummary(); renderControls(); renderAR(); const el=$('#pv-'+a); if(el) el.scrollIntoView({block:'center'}); }

function renderControls(){
  const c=counts(); const accs=[...new Set(S.controls.map(x=>x.account).filter(Boolean))].sort();
  let h=`<h2>Contrôles et alertes</h2><div class="bar"><span class="pill p-KO">${c.KO} KO</span><span class="pill p-WARNING">${c.WARNING} WARNING</span><span class="pill p-INFO">${c.INFO} INFO</span><span class="pill p-OK">${c.OK} OK</span></div>
  <div class="filters">Résultat <select id="fRes"><option value="">tous</option><option>KO</option><option>WARNING</option><option>INFO</option><option>OK</option></select>
  Compte <select id="fAcc"><option value="">tous</option>${accs.map(a=>`<option>${esc(a)}</option>`).join('')}</select></div>
  <table id="ctab"><tr><th>#</th><th>Gravité si échec</th><th>Compte</th><th>Contrôle</th><th>Résultat</th><th class="n">Écart (€)</th><th>Explication</th><th>Où regarder</th></tr>`;
  for(const x of S.controls) h+=`<tr data-r="${x.res}" data-a="${esc(x.account)}"><td>${x.num}</td><td>${x.sev}</td><td>${esc(x.account)}</td><td>${esc(x.name)}</td><td><span class="pill p-${x.res}">${x.res}</span></td><td class="n">${x.res==='OK'?'0,00':fmt(x.gap||0)}</td><td class="expl">${esc(x.expl)}</td><td class="expl muted">${esc(x.where)}</td></tr>`;
  h+='</table>';
  $('#t-controls').innerHTML=h;
  const f=()=>{const r=$('#fRes').value,a=$('#fAcc').value; $$('#ctab tr[data-r]').forEach(tr=>tr.style.display=(!r||tr.dataset.r===r)&&(!a||tr.dataset.a.split(', ').includes(a))?'':'none');};
  $('#fRes').onchange=f; $('#fAcc').onchange=f;
}

function renderStats(){
  const st=S.stats; const n=v=>v==null?'n.d.':fmt(v);
  let h=`<h2>Statistiques fichiers</h2><h3>Tableau A – Volumes par fichier</h3><table><tr><th>Fichier</th><th>Période lue</th><th class="n">Lignes</th><th class="n">Châssis uniques</th><th class="n">Total débit</th><th class="n">Total crédit</th><th class="n">Total net</th></tr>`;
  for(const x of st.A) h+=`<tr><td>${esc(x.file)}</td><td>${esc(x.period||'non lue')}</td><td class="n">${x.lines}</td><td class="n">${x.uniq}${x.uniqLabel?' <span class="muted">('+x.uniqLabel+')</span>':''}</td><td class="n">${n(x.debit)}</td><td class="n">${n(x.credit)}</td><td class="n">${n(x.net)}</td></tr>`;
  h+=`</table><h3>GL du dossier</h3><table><tr><th>Fichier</th><th>Compte</th><th>Onglet ${S.N}</th><th class="n">Lignes</th><th class="n">Châssis uniques</th><th>Colonne de groupe</th><th>Problème</th></tr>`;
  for(const g of st.GL) h+=`<tr><td>${esc(g.file)}</td><td>${esc(g.acc)}</td><td>${esc(g.tab||'—')}</td><td class="n">${g.count}</td><td class="n">${g.uniq}</td><td>${esc(g.groupCol)}</td><td class="redt">${esc(g.errors)}</td></tr>`;
  h+=`</table><h3>Tableau B – Comptes liés</h3><table><tr><th>Compte principal</th><th>Compte lié</th><th>Libellé</th><th class="n">Mouv. 283xx</th><th class="n">Mouv. compte lié</th><th class="n">Mouv. total</th><th class="n">Solde M-1 (${S.prev})</th><th class="n">Solde M (${S.period})</th></tr>`;
  for(const x of st.B) h+=`<tr><td>${x.acc}</td><td>${esc(x.linked)}</td><td>${esc(x.label)}</td><td class="n">${n(x.mv)}</td><td class="n">${n(x.mvl)}</td><td class="n">${n(x.mv+x.mvl)}</td><td class="n">${n(x.m1)}</td><td class="n">${n(x.m)}</td></tr>`;
  h+=`</table><h3>Tableau C – Châssis par compte</h3><table><tr><th>Compte</th><th class="n">Châssis avec mouvement</th><th class="n">dont nouveaux (FRIN)</th><th class="n">dont paiement / reprise</th><th class="n">En position débitrice</th><th class="n">Lignes DUMMY</th></tr>`;
  for(const x of st.C) h+=`<tr><td>${x.acc}</td><td class="n">${x.uniq}</td><td class="n">${x.newCh}</td><td class="n">${x.pay}</td><td class="n">${x.deb}</td><td class="n">${x.dummy}</td></tr>`;
  h+=`</table><h3>Tableau D – Mouvements par code</h3><table><tr><th>Compte</th><th>Code</th><th class="n">Lignes</th><th class="n">Débit</th><th class="n">Crédit</th><th class="n">Net</th></tr>`;
  for(const x of st.D) h+=`<tr><td>${x.acc}</td><td>${esc(x.code||'(vide)')}</td><td class="n">${x.n}</td><td class="n">${n(x.debit)}</td><td class="n">${n(x.credit)}</td><td class="n">${n(x.net)}</td></tr>`;
  $('#t-stats').innerHTML=h+'</table>';
}

const K=v=>{ if(v==null||v==='')return ''; const k=Math.sign(v)*Math.round(Math.abs(v)/1000); const s=Math.abs(k).toLocaleString('fr-FR').replace(/[  ]/g,' '); return k<0?`(€ ${s})`:`€ ${s}`; };
const KL=v=>{ if(v==null)return ''; const s=Math.abs(Math.round(v)).toLocaleString('fr-FR').replace(/[  ]/g,' '); return v<0?`(€ ${s})`:`€ ${s}`; };
const tsvNum=v=>v==null?'':String(F.r2(v)).replace('.',',');

function chkCh(L){
  const G=L&&L.group; if(!G||!G.chassis||L.isDummy) return null;
  const vals=[...G.chassis.values()];
  return { lines:(G.rows||[]).length, distinct:vals.length, nz:vals.filter(v=>Math.abs(v)>=0.5).length, zero:vals.filter(v=>Math.abs(v)<0.5).length };
}

function kTotal(lines,i){ let t=lines[i].rule==='fixe'?(+lines[i].Kchassis||0):(+lines[i].K||0); for(let j=i+1;j<lines.length&&lines[j].sub;j++) t+=+lines[j].K||0; return t; }
function kCell(lines,i){
  const L=lines[i]; if(L.sub) return `${L.K??''}`;
  const c=chkCh(L); if(!c) return `${L.K??''}`;
  const kt=+L.K||0, ok=kt===c.nz;
  const det=`${c.lines} ligne${c.lines>1?'s':''} dans le Master, ${c.distinct} châssis distincts${c.zero?`, dont ${c.zero} à solde nul (contre-passés)`:''}`;
  return `${L.K}<br><span class="${ok?'green':'redt'}" style="font-size:11px" title="${esc(det)}">${ok?'✓ '+c.nz+' châssis':'≠ '+c.nz+' châssis comptés'}</span>`;
}
function renderAR(){
  if(S.vierge&&!S.vierge.provisional) ensureFinalAR();
  if(S.vierge&&S.vierge.provisional){ $('#t-ar').innerHTML=`<div class="panel"><h2>Account Reconciliation</h2><div class="msg info">Le tableau AR a besoin du fichier vierge (totaux du mois, Master) : il sera rempli à la relance avec ce fichier.</div></div>`; return; }
  let h=`<h2>Account Reconciliation – tableaux à recopier</h2><div class="msg info">Montants affichés en K€ comme dans le fichier vierge, mais copiés en <b>euros exacts</b>. Collez C, puis E:G, puis J:L — jamais H, M, O (formules de votre fichier). L'explication ne se colle pas.</div>`;
  for(const b of S.vierge.blocks){
    if(!b.treat) continue;
    const ar=S.ar[b.acc], v=S.validation[b.acc]||{status:'todo'};
    h+=`<div class="card"><div class="top"><h3>${b.acc} – ${esc(b.label)}</h3>${S.pivots[b.acc]?statusPill(v):`<span class="pill p-KO">${S.glByAcc[b.acc]?'GL illisible':'pas de GL'}</span>`}<span class="muted" style="font-size:12px">${b.synthetic?'<span class="pill p-WARNING">pas de bloc dans le fichier vierge</span> totaux calculés depuis le Master':'totaux donnés'} : E ${K(b.E)} · F ${K(b.F)} · G ${K(b.G)} · H ${K(b.H)}${b.tbsRow?` · lignes ${b.firstLine}-${b.lastLine} du fichier vierge`:''}</span></div>`;
    if(!ar){ const gl=S.glByAcc[b.acc]; h+=`<div class="msg ko"><b>${gl?'GL illisible':'Aucun GL '+b.acc+' dans le dossier'}</b> : tableau non rempli.${gl?'<br>Fichier : '+esc(gl.file)+'<br>Raison : '+esc(gl.errors.join(' ')):'<br>Aucun fichier dont le nom contient '+b.acc+'.'}</div></div>`; continue; }
    if(v.status!=='ok'){ h+=`<div class="msg warn"><b>Pivot non validé${v.reset?' (modifié après validation)':''}.</b> Le tableau est calculé seulement quand le pivot est validé (étape 2), à partir du pivot final avec toutes vos modifications.${v.reset?' Validez à nouveau le pivot pour recalculer le tableau.':''}</div></div>`; continue; }
    if(ar.check){ const c=ar.check, okc=c.okCnt&&c.okAmt; h+=`<div class="msg ${okc?'okm':'ko'}" style="font-size:13px">Tableau calculé le ${esc(ar.computedAt||'')} à partir du pivot validé. ${okc?`Contrôle pivot ↔ tableau : ${c.pvCnt} châssis et ${fmt(c.pvAmt)} € dans les deux.`:`<b>Écart pivot ↔ tableau :</b> pivot ${c.pvCnt} châssis / ${fmt(c.pvAmt)} €, tableau ${c.arCnt} châssis / ${fmt(c.arAmt)} €. Vérifiez avant de recopier.`}</div>`; }
    h+=`<div class="copy"><button class="btn small" data-cp="${b.acc}" data-c="C">Copier C</button><button class="btn small" data-cp="${b.acc}" data-c="EFG">Copier E:G</button><button class="btn small" data-cp="${b.acc}" data-c="JKL">Copier J:L</button><button class="btn small" data-cp="${b.acc}" data-c="COM">Copier commentaires</button><button class="btn small ghost" data-cp="${b.acc}" data-c="CH">Copier la liste des châssis</button><span class="muted" id="cpm-${b.acc}" style="font-size:12px"></span></div>`;
    h+=`<table><tr><th>C – Client / groupement</th><th class="n">E – &lt;${S.N-1}</th><th class="n">F – ${S.N-1}</th><th class="n">G – ${S.N}</th><th class="n">H – Total</th><th>J – Engagement</th><th class="n">K – # châssis</th><th class="n">L – Par châssis</th><th class="n">M – Montant</th><th class="n">O – Delta</th><th>Commentaire</th><th>Détail</th></tr>`;
    { const Mt=ar.lines.reduce((t,l)=>t+(l.M||0),0); h+=`<tr style="background:#eef2f7;font-weight:700"><td>${esc(b.acc)} ${esc(b.label)}</td><td class="n">${K(b.E)}</td><td class="n">${K(b.F)}</td><td class="n">${K(b.G)}</td><td class="n">${K(b.H)}</td><td class="muted" style="font-weight:400">totaux du compte</td><td></td><td></td><td class="n">${K(Mt)}</td><td class="n">${K(ar.gap.O||0)}</td><td></td><td></td></tr>`; }
    for(const L of ar.lines) h+=`<tr><td${L.sub?' style="padding-left:28px;color:#6b7280"':''}>${L.sub?'↳':esc(L.C)}</td><td class="n">${K(L.E)}</td><td class="n">${K(L.F)}</td><td class="n">${K(L.G)}</td><td class="n">${K(L.H)}</td><td class="expl" style="max-width:220px">${esc(L.J)}</td><td class="n">${kCell(ar.lines,ar.lines.indexOf(L))}</td><td class="n">${KL(L.L)}${L.avgL?'<br><span class="muted" style="font-size:11px">moyenne</span>':''}</td><td class="n">${L.M==null?'':K(L.M)}</td><td class="n ${L.suspect||L.O==null?(L.suspect?'redt':''):(L.toComment?'redt':'green')}">${L.sub?(L.O==null?'':K(L.O)):L.suspect?'<b>calcul suspect</b><br><span class="muted">vérifier J</span>':L.O==null?(L.group&&!L.isDummy&&L.C!==F.NOT_FOUND?'<span class="muted">à compléter</span>':''):K(L.O)}${L.toComment?'<br><span class="pill p-WARNING">À commenter</span>':''}</td><td class="expl" style="max-width:260px">${L.sub?'':esc(L.comment||'')}</td><td class="expl muted" style="font-size:12px">${L.sub?'':esc((L.expl||'').replace(L.comment||'@@','').trim())}</td></tr>`;
    const g=ar.gap, cl=k=>F.eq(g[k],0)?'green':'redt';
    h+=`<tr class="ecart"><td>Écart</td><td class="n ${cl('E')}">${K(g.E)}</td><td class="n ${cl('F')}">${K(g.F)}</td><td class="n ${cl('G')}">${K(g.G)}</td><td class="n ${cl('H')}">${K(g.H)}</td><td></td><td class="n">${(()=>{ let kt=0,nz=0; ar.lines.forEach((L,i)=>{ if(L.sub) return; const c=chkCh(L); if(!c) return; kt+=kTotal(ar.lines,i); nz+=c.nz; }); return `${kt}<br><span class="${kt===nz?'green':'redt'}" style="font-size:11px">${kt===nz?'✓':'≠'} ${nz} châssis comptés</span>`; })()}</td><td></td><td class="n"><b>${K(ar.lines.reduce((t,l)=>t+(l.M||0),0))}</b></td><td class="n ${F.eq(g.O||0,0)?'green':'redt'}" title="somme des deltas du bloc (H − M), comme la ligne « To be specified »">${K(g.O||0)}</td><td></td><td class="expl ${ar.ok?'green':'redt'}">${esc(ar.gapExpl)}${ar.ok?'':' (exact : '+['E','F','G','H'].filter(k=>!F.eq(g[k],0)).map(k=>k+' '+fmt(g[k])+' €').join(', ')+')'}</td></tr></table></div>`;
  }
  const el=$('#t-ar'); el.innerHTML=h;
  $$('[data-cp]',el).forEach(b=>b.onclick=async()=>{
    const ar=S.ar[b.dataset.cp], c=b.dataset.c;
    const q=v=>/[\t\r\n"]/.test(v||'')?'"'+String(v).replace(/"/g,'""')+'"':(v||'');
    if(c==='CH'){
      const out=['Ligne\tChâssis\tAnnée\tSolde (€)\tDébiteur'];
      for(const L of ar.lines){ if(L.sub||!L.group||L.isDummy) continue; for(const [ch,a] of [...L.group.chassis.entries()].sort((x,y)=>String(x[0]).localeCompare(String(y[0])))){ if(Math.abs(a)<0.5) continue; const m=(L.group.rows||[]).find(r=>r.chassis===ch)||{}; out.push([L.C,ch,m.year??'',tsvNum(a),m.debtor||''].map(q).join('\t')); } }
      const t=out.join('\r\n');
      try{ await navigator.clipboard.writeText(t); }catch(e){ const ta=document.createElement('textarea'); ta.value=t; document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove(); }
      $('#cpm-'+b.dataset.cp).textContent=`Liste des châssis copiée (${out.length-1} châssis) : à coller dans Excel pour comparer avec la contrôleuse.`; return;
    }
    const rows=ar.lines.map(L=>c==='COM'?q(L.sub?'':L.comment):c==='C'?L.C:c==='EFG'?[tsvNum(L.E),tsvNum(L.F),tsvNum(L.G)].join('\t'):[/[\t\r\n"]/.test(L.J||'')?'"'+String(L.J).replace(/"/g,'""')+'"':(L.J||''),L.K,tsvNum(L.L)].join('\t'));
    const t=rows.join('\r\n');
    try{ await navigator.clipboard.writeText(t); }catch(e){ const ta=document.createElement('textarea'); ta.value=t; document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove(); }
    $('#cpm-'+b.dataset.cp).textContent=`${c==='COM'?'Commentaires':c==='C'?'Colonne C':c==='EFG'?'Colonnes E:G':'Colonnes J:L'} copiée(s) (${rows.length} lignes).`;
  });
}

const P=window.FRDI_PAY;
window.GLH={};
function renderPayPart1(){
  const el=$('#payPart1'); if(!el) return;
  el.innerHTML=S&&S.vierge?`<div class="msg okm" style="font-size:13px">Partie 1 chargée (période ${S.period}) : provisions par châssis (Master), capacité du compte (Account Overview), historique des paiements (GL du compte) et camions facturés du mois (EXP100) sont utilisés pour le contrôle.</div>`:`<div class="msg warn" style="font-size:13px">Partie 1 non lancée : sans elle, l'outil ne connaît ni les provisions du mois, ni ce qui a déjà été payé en comptabilité. Lancez d'abord la préparation (étape 1) pour un contrôle complet.</div>`;
  if(S&&S.accounts){ const sel=$('#payAcc'); const cur=sel.value; const known=[...sel.options].map(o=>o.value); S.accounts.filter(a=>!known.includes(a)).forEach(a=>{ const o=document.createElement('option'); o.value=a; o.textContent=a; sel.appendChild(o); }); sel.value=cur; }
}
renderPayPart1();
$('#payGo').onclick=async()=>{
  $('#payMsg').innerHTML=''; $('#payRes').innerHTML='';
  if(!inputs.pay_cn){ $('#payMsg').innerHTML='<div class="msg ko">Déposez la credit note.</div>'; return; }
  $('#payBusy').innerHTML='<span class="spinner"></span> Contrôle en cours…'; $('#payGo').disabled=true; await new Promise(r=>setTimeout(r,30));
  try{
    const cn=await P.readCreditNote(inputs.pay_cn);
    const bemod=inputs.pay_bemod?await P.readBEMoD(inputs.pay_bemod):null;
    const other=inputs.pay_other?await P.readBnsOther(inputs.pay_other):(cn.bdWb?P.readBnsOtherWb(cn.bdWb,inputs.pay_cn.name):null);
    if(cn.bdWb) delete cn.bdWb;
    const push=cn.pushWb?P.readPushWb(cn.pushWb,inputs.pay_cn.name):null; if(cn.pushWb) delete cn.pushWb;
    if(push&&$('#payAcc').value!=='28303'){ $('#payAcc').value='28303'; $('#payMsg').innerHTML+=`<div class="msg info">Fichier PUSH : demande STA contrôlée sur le <b>28303</b>${cn.budget?` (budget ${esc(cn.budget)})`:''}, avec BASE PUSH, FOLLOW UP STA et EN COURS DE PAIEMENT.</div>`; }
    const cust=inputs.pay_cust?await P.readBnsCust(inputs.pay_cust):null;
    const errs=[...cn.errors,...(bemod?bemod.errors:[]),...(other?other.errors:[]),...(cust?cust.errors:[])];
    if(errs.length) $('#payMsg').innerHTML+=errs.map(e=>`<div class="msg warn">${esc(e)}</div>`).join('');
    if(!cn.lines.length) return;
    if(cn.demande&&/^O[BDSTU]/.test(cn.demande)&&$('#payAcc').value!=='28306'){ $('#payAcc').value='28306'; $('#payMsg').innerHTML+=`<div class="msg info">La demande ${esc(cn.demande)} est un BNS OTHER (payé via le 28506) : contrôle fait sur le <b>28306</b>.</div>`; }
    const acc=$('#payAcc').value;

    let glh=null;
    if(S&&S.glByAcc&&S.glByAcc[acc]){ $('#payBusy').innerHTML='<span class="spinner"></span> Lecture de l\'historique du GL '+acc+'…'; await new Promise(r=>setTimeout(r,20)); glh=window.GLH[acc]||(window.GLH[acc]=await P.readGLHistory(S.glByAcc[acc],S.N)); (glh.errors||[]).forEach(e=>$('#payMsg').innerHTML+=`<div class="msg warn">${esc(e)}</div>`); }
    else if(S&&S.vierge) $('#payMsg').innerHTML+=`<div class="msg warn">Pas de GL ${esc(acc)} dans le dossier GL de la partie 1 : les paiements déjà passés en comptabilité ne peuvent pas être contrôlés.</div>`;
    cn.replay=$('#payReplay').checked;
    window.PAYRES=P.checkCreditNote(cn,{S,acc,bemod,other,cust,push,glh});
    window.PAYRES.read={cn,bemod,other,cust,push,glh};
    renderPay();
  }catch(e){ console.error(e); $('#payMsg').innerHTML=`<div class="msg ko">Erreur : ${esc(e.message)}</div>`; }
  finally{ $('#payBusy').innerHTML=''; $('#payGo').disabled=false; }
};
function renderPay(){
  const r=window.PAYRES; if(!r) return;
  const pill=st=>`<span class="pill ${st==='OK'?'p-OK':st==='BLOQUÉ'?'p-KO':'p-WARNING'}">${st}</span>`;
  const rd=r.read; const eur=v=>v==null?'':fmt(v)+' €';
  const card=(t,v,sub,c)=>`<div style="border:1px solid var(--line);border-left:5px solid ${c};border-radius:10px;padding:12px 14px"><div class="muted" style="font-size:13px">${t}</div><div style="font-size:21px;font-weight:700;color:${c};font-family:Bahnschrift,'Segoe UI'">${v}</div><div class="muted" style="font-size:12px">${sub}</div></div>`;
  let h=`<div class="panel"><div class="msg ${r.verdictLevel==='ok'?'okm':r.verdictLevel==='warn'?'warn':'ko'}" style="font-size:17px"><b>${esc(r.verdict)}</b></div>
  <p class="muted" style="font-size:13px;margin:4px 0 14px">Credit note ${esc(r.demande||'')} · ${esc(r.file)} · ${rd.cn.lines.length} lignes lues (${esc(rd.cn.layout||'')}${rd.cn.headerRow?', en-têtes ligne '+rd.cn.headerRow:''}) · compte ${esc(r.acc)}${rd.other&&!rd.push?' · historique BNS OTHER : '+rd.other.rows+' lignes':''}${rd.push?' · BASE PUSH : '+rd.push.rows+' lignes'+(rd.cn.budget?' · budget '+esc(rd.cn.budget):''):''}${rd.cust?' · BNS CUST : '+rd.cust.byChassis.size+' châssis'+(rd.cust.adhList?', '+rd.cust.adhList.length+' adhérents':''):''}${rd.glh?' · GL : '+rd.glh.byChassis.size+' châssis ('+esc(rd.glh.sheets.join(' + '))+')':''}</p>
  <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:12px">
   ${card('Total demandé',eur(r.total),r.lines.length+' ligne(s)','var(--navy)')}${card('Payable',eur(r.payable),r.count.OK+' ligne(s)','var(--ok)')}${card('À vérifier',eur(r.toCheck),r.count['À VÉRIFIER']+' ligne(s)','var(--warn)')}${card('Bloqué',eur(r.blocked),r.count['BLOQUÉ']+' ligne(s)','var(--ko)')}
  </div>`;
  if(r.capacity){ const c=r.capacity; h+=`<h3>Capacité à payer – provisions fin ${esc(c.period)}</h3><p class="muted" style="font-size:13px">Les camions sont facturés à la livraison : on ne peut payer que ce qui est provisionné. Provisions du compte − paiements déjà en cours − demandé.</p>
    <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:12px">${card('Provisions du compte '+esc(c.acc),eur(Math.abs(c.provAcc)),c.aoBal!=null?'solde Account Overview':'total du Master','var(--navy)')}${card('Déjà en cours de paiement',eur(c.enCours),c.enCoursN+' ligne(s) d\'autres demandes'+(c.enCoursD.length?' : '+esc(c.enCoursD.slice(0,4).join(', ')):''),'var(--warn)')}${card('Demandé',eur(c.demande),'dont payable '+eur(c.payable),'var(--navy)')}${card('Reste après paiement',eur(c.reste),c.reste< -0.01?'provisions insuffisantes':'provisions suffisantes'+(c.paidThisMonth?' · déjà payé ce mois sur le '+esc(c.linked)+' : '+eur(c.paidThisMonth):''),c.reste< -0.01?'var(--ko)':'var(--ok)')}</div>`; }
  h+=`<h3>Contrôles globaux</h3><table class="kv">${r.checks.map(c=>`<tr><td>${esc(c.name)}</td><td>${c.ok==null?'<span class="pill st-todo">info</span>':c.ok?'<span class="pill p-OK">OK</span>':'<span class="pill '+(c.info?'p-WARNING':'p-KO')+'">'+(c.info?'à voir':'KO')+'</span>'} ${esc(c.expl)}</td></tr>`).join('')}</table>
  <h3>Détail par châssis</h3>
  <div class="filters">Statut <select id="payF"><option value="">tous</option><option>BLOQUÉ</option><option>À VÉRIFIER</option><option>OK</option></select></div>
  <div style="overflow-x:auto"><table id="payTab"><tr><th>Ligne</th><th>Châssis</th><th>Client / adhérent</th><th>Dealer</th><th class="n">Demandé</th><th class="n">Provision<br>Master</th><th class="n">Base</th><th class="n">Solde GL</th><th class="n">Déjà payé</th><th>Statut</th><th>Raison</th><th>FRM</th><th>Justificatif</th></tr>
  ${r.lines.map(l=>{ const adh=l.adh&&l.adh.found?`<br><span class="${l.adh.active?'muted':'redt'}" style="font-size:11px">adhérent : ${esc(l.adh.adh.name)}${l.adh.adh.group?' / '+esc(l.adh.adh.group):''}${l.adh.active?'':' (inactif)'}</span>`:l.cust&&l.cust.groupement?`<br><span class="muted" style="font-size:11px">${esc(l.cust.groupement)}</span>`:'';
    const already=(l.glPaid||0)+(l.alreadyBase||0);
    return `<tr data-st="${l.status}"><td>${l.row}</td><td>${esc(l.chassis||'(vide)')}${l.matched?`<br><span class="muted" style="font-size:11px">→ ${esc(l.matched)}</span>`:''}</td><td>${esc(l.client||'')}${adh}</td><td>${esc(l.dealer)}</td><td class="n">${fmt(l.amount)}</td><td class="n">${l.provision==null?'':fmt(l.provision)}</td><td class="n">${l.baseAmt==null?'':fmt(l.baseAmt)}</td><td class="n">${l.glBalance==null?'':fmt(l.glBalance)}</td><td class="n ${already?'redt':''}">${already?fmt(already):''}</td><td>${pill(l.status)}${l.concordant===true?'<br><span class="muted" style="font-size:11px">montants =</span>':l.concordant===false?'<br><span class="redt" style="font-size:11px">montants ≠</span>':''}</td><td class="expl">${esc(l.reasons.join(' ; '))}</td><td>${esc(l.frm||'')}</td><td class="expl" style="font-size:12px">${esc(l.comment||'')}</td></tr>`; }).join('')}
  </table></div>`;
  if(r.history&&r.history.length){ h+=`<h3>Rapprochement des demandes de paiement</h3><p class="muted" style="font-size:13px">Pour chaque demande : montant et statut dans la base (${rd.push?'BASE PUSH':'BNS OTHER'}), montant réellement passé en comptabilité (GL ${esc(r.acc)}, référence de la demande en commentaire) et mouvement du mois (VD5A). Sert à savoir combien a déjà été payé et à éviter un double paiement.</p>
    <div class="filters">Afficher <select id="payHF"><option value="24">les 24 dernières demandes</option><option value="bad">les écarts seulement</option><option value="all">tout</option></select></div>
    <table id="payHist"><tr><th>Demande</th><th class="n">Lignes</th><th class="n">Montant base</th><th>Statuts (base)</th><th class="n">Comptabilisé (GL)</th><th class="n">VD5A du mois</th><th>Rapprochement</th></tr>
    ${r.history.map((x,k)=>`<tr data-k="${k}" data-bad="${x.ok?0:1}" style="${x.current?'font-weight:700;background:#eef3fb':''}"><td>${esc(x.demande)}${x.current?' ← cette demande':''}</td><td class="n">${x.n||''}</td><td class="n">${x.n?fmt(x.amt):''}</td><td style="font-size:12px">${esc(Object.entries(x.st).map(([a,b])=>a+' '+b).join(', '))}</td><td class="n">${x.gl?fmt(x.gl):''}</td><td class="n">${x.vd?fmt(x.vd):''}</td><td class="${x.ok?'':'redt'}">${esc(x.rappro)}</td></tr>`).join('')}</table>`; }
  h+=`<div class="bar"><button class="btn red" id="payExp">Exporter le contrôle (Excel)</button><span class="muted" style="font-size:12px">Trace de chaque contrôle, à garder avec la credit note. La décision reste à la contrôleuse.</span></div></div>`;
  $('#payRes').innerHTML=h;
  $('#payF').onchange=()=>{ const v=$('#payF').value; $$('#payTab tr[data-st]').forEach(tr=>tr.style.display=!v||tr.dataset.st===v?'':'none'); };
  const hf=()=>{ const v=$('#payHF')?$('#payHF').value:'all'; $$('#payHist tr[data-k]').forEach(tr=>tr.style.display=v==='all'||(v==='bad'?tr.dataset.bad==='1':+tr.dataset.k<24)?'':'none'); };
  if($('#payHF')){ $('#payHF').onchange=hf; hf(); }
  $('#payExp').onclick=async()=>{ const {buf,fname}=await P.exportPayments(r,$('#who').value.trim()); saveBlob(buf,fname); };
}
function renderImports(){
  const L=S.rvx.lines;
  let h=`<h2>IMPORTS ${esc(F.periodFile(S.period))}</h2><p class="muted">${L.length} lignes lues dans ${esc(S.rvx.entry)} ; GRAND TOTAL ${fmt(S.rvx.grandTotal)} €.</p><table><tr><th>CNT_COD</th><th>MRT_COD</th><th>INV_TYP</th><th>ACC_NUM</th><th>CER_NUM</th><th>DESCRIPTION</th><th class="n">DEBET</th><th class="n">CREDIT</th><th class="n">VARIANCE</th><th>Type de ligne</th></tr>`;
  for(const x of L.slice(0,500)) h+=`<tr ${x.kind!=='DETAIL'?'style="font-weight:700"':''}><td>${esc(x.cnt)}</td><td>${esc(x.mrt)}</td><td>${esc(x.typ)}</td><td>${esc(x.acc)}</td><td>${esc(x.cer)}</td><td>${esc(x.desc)}</td><td class="n">${fmt(x.debet)}</td><td class="n">${fmt(x.credit)}</td><td class="n">${fmt(x.variance)}</td><td>${x.kind}</td></tr>`;
  h+=`</table><h3>Rapport brut</h3><pre>${esc(S.rvx.raw.join('\n'))}</pre>`;
  $('#t-imports').innerHTML=h;
}

function renderDetected(){
  const v=S.vd5a.cols||{}, names=['chassis','account','code','debit','credit','amount','date','debtor','endc','period'];
  let h=`<table class="kv"><tr><td>Période</td><td>${S.period} (N = ${S.N}, M-1 = ${S.prev})</td></tr>
  <tr><td>RVX5A</td><td>${esc(S.rvx.entry)} – ${S.rvx.lines.length} lignes, pays : ${S.rvx.countries.join(', ')}</td></tr>
  <tr><td>VD5A – en-têtes ligne ${S.vd5a.headerRow||'?'}</td><td>${names.filter(k=>v[k]!=null).map(k=>k+' → colonne '+(v[k]+1)).join(' · ')||'non reconnues'}</td></tr>
  <tr><td>EXP100</td><td>${S.exp.cols?`châssis col. ${S.exp.cols.chassis+1}, Sub Elem col. ${S.exp.cols.subElem+1||'—'}, montant col. ${S.exp.cols.amount+1||'—'}`:'—'} ; période ${esc(S.exp.period||'non lue')}</td></tr>
  <tr><td>Master</td><td>${S.vierge.master.length} lignes</td></tr>
  <tr><td>Account Overview</td><td>${S.vierge.ao&&S.vierge.ao.headerRow?`mois en ligne ${S.vierge.ao.headerRow} : ${Object.keys(S.vierge.ao.periodCols).join(', ')}`:esc(S.vierge.ao&&S.vierge.ao.error||'—')}</td></tr>
  <tr><td>Onglet VD5A du fichier vierge</td><td>${S.vierge.vd5aTabRows||0} lignes lues (AK car. 21-25, AA)</td></tr>
  <tr><td>Account Reconciliation</td><td>${S.vierge.blocks.map(b=>`${b.acc} (ligne ${b.headerRow}${b.tbsRow?', To be specified '+b.tbsRow:''})`).join(' · ')}</td></tr></table>`;
  $('#detected').innerHTML=h;
}

async function doExport(){
  const np=Object.keys(S.pivots).length, nv=Object.values(S.validation).filter(v=>v.status==='ok').length;
  if(nv<np && !confirm(`${np-nv} pivot(s) ne sont pas validés : leurs tableaux seront remplacés par « Pivot non validé » et signalés (contrôle 18). Exporter quand même ?`)) return;
  ensureFinalAR();
  const {buf,fname}=await F.exportWorkbook(S,$('#who').value.trim());
  const blob=new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download=fname; document.body.appendChild(a); a.click(); setTimeout(()=>{a.remove(); URL.revokeObjectURL(a.href);},1500);
  exported=true; renderAll();
}
})();
