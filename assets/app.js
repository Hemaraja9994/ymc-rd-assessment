/* =========================================================================
   R&D Department Assessment — v2 (schema-driven)
   Plain-language map:
   1. BOOT      – loads config/schema.json (fields, metrics, domains) and
                  config/institution.json (name, departments, baseline).
   2. DATA      – Google Apps Script (shared Google Sheet + Drive) or local mode.
   3. SCORING   – metric values → metric scores → domain scores → R&D Index → band.
   4. VIEWS     – dashboard, profile, entry form, upload, visits, compare, reports,
                  forms, settings.
   5. UPLOAD    – reads Word (.docx), fillable PDF, scanned PDF and photos (OCR)
                  and maps values by their field codes (A01, D01_2025 …).
   6. EXPORT    – Excel workbook of everything.
   ========================================================================= */
'use strict';
const BACKEND_URL_DEFAULT = '';   // ← paste the Apps Script /exec URL here so every visitor connects automatically
let SCH, INST, YEARS, FIELDS, FBY, DEPTS, DOMS, METS;
const HEADER_CODES = [['X01','Form ID'],['X02','Completed by (name)'],['X03','Designation / role'],['X04','Date'],['X05','Team no.']];
const STATUS = ['Not scheduled','Scheduled','Visited','Report submitted'];
const BANDVAR = {'A+':'--b5','A':'--b4','B':'--b3','C':'--b2','D':'--b1'};
const DOMAIN_ACTION = {
  pub:'Publication clinics, writing retreats and journal-selection guidance (Q1/Q2, avoiding predatory journals); enforce the Yenepoya affiliation format.',
  impact:'Bibliometric training (Scopus, SciVal); target higher-impact journals; open-access support through the APC scheme.',
  fund:'Grant-writing workshops (ICMR, DST, DBT, ANRF), mentored proposals, a pre-submission review panel, and seed grants as a stepping stone.',
  proj:'A master project register; convert dissertations into funded projects; Clinical Trial Forum support for CTRI studies.',
  ipr:'IPR awareness sessions; Technology Incubator screening of innovations; copyright for tools and software.',
  collab:'Interdisciplinary clusters (stroke, cancer, geriatrics, maternal–child health, NCDs) and match-making through the Interdisciplinary Faculty Research Forum.',
  phd:'Guide recognition drive, scholar intake targets, and PhD-centre orientation.',
  diss:'Plan conference participation; host CMEs and workshops; nominate faculty for awards and fellowships.',
  soc:'Map projects to SDGs; take research into community outreach; build registries and datasets.',
  eng:'Ask every faculty member to state priority areas and update ORCID/Scopus/IRINS; mentor early-career faculty.',
  gov:'Departmental research coordinator, registers for projects, publications and presentations, a data-management plan and plagiarism checks.',
  rate:'Act on the panel\'s qualitative observations.'
};

/* ------------------------------ helpers ------------------------------ */
const $ = s=>document.querySelector(s), $$ = s=>[...document.querySelectorAll(s)];
const clone = o=>JSON.parse(JSON.stringify(o));
const esc = s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const num = v=>{if(v===''||v===null||v===undefined)return null;const n=Number(String(v).replace(/,/g,''));return isFinite(n)?n:null};
const fmt = (n,d=0)=>n===null||n===undefined||isNaN(n)?'—':Number(n).toLocaleString('en-IN',{maximumFractionDigits:d});
const css = v=>getComputedStyle(document.documentElement).getPropertyValue(v).trim();
function ls(k,v){try{if(v===undefined)return localStorage.getItem(k);if(v===null)localStorage.removeItem(k);else localStorage.setItem(k,v)}catch(e){return null}}
function toast(m,ms=2800){const t=$('#toast');t.textContent=m;t.style.display='block';clearTimeout(t._h);t._h=setTimeout(()=>t.style.display='none',ms)}
const median = a=>{const s=a.filter(x=>x!==null&&!isNaN(x)).sort((x,y)=>x-y);if(!s.length)return null;const m=Math.floor(s.length/2);return s.length%2?s[m]:(s[m-1]+s[m])/2};
const mean = a=>{const s=a.filter(x=>x!==null&&!isNaN(x));return s.length?s.reduce((p,q)=>p+q,0)/s.length:null};
const lines = t=>String(t||'').split(/\n+/).map(s=>s.replace(/^[-•*\d.)\s]+/,'').trim()).filter(Boolean);
function loadScript(src){return new Promise((res,rej)=>{if(document.querySelector(`script[src="${src}"]`))return res();const s=document.createElement('script');s.src=src;s.onload=res;s.onerror=()=>rej(new Error('Could not load '+src));document.head.appendChild(s)})}

/* ------------------------------ state ------------------------------ */
let S = {entries:[],visits:[],cfg:null,mode:'local',role:'entry'};
const charts = {};
const deptById = id=>DEPTS.find(d=>d.id===id);
const deptByCode = c=>DEPTS.find(d=>d.code===String(c||'').toUpperCase());
const entryId = (deptId,src)=>deptId+'__'+src;
const getEntry = (deptId,src)=>S.entries.find(e=>e.id===entryId(deptId,src));
const getVisit = deptId=>S.visits.find(v=>v.id===deptId);
function defaultCfg(){
  const c={version:2,weights:{},targets:{},groupFactor:{},teams:[],provisions:{},brand:{name:'',logo:''}};
  DOMS.forEach(d=>c.weights[d.k]=d.w);METS.forEach(m=>c.targets[m.id]=m.target);
  INST.groups.forEach(g=>c.groupFactor[g]=1);
  for(let i=1;i<=(INST.teams||6);i++)c.teams.push({no:i,chair:'',convenor:'',members:''});
  return c;
}
function mergeCfg(c){const m=defaultCfg();if(!c)return m;
  if(Array.isArray(c.teams)&&c.teams.length)m.teams=c.teams;   // teams survive from v1
  if(c.version!==2)return m;                                   // v1 weights/targets do not apply to v2 metrics
  ['weights','targets','groupFactor','provisions','brand'].forEach(k=>Object.assign(m[k],c[k]||{}));return m}

/* ------------------------------ data layer ------------------------------ */
const backendUrl = ()=>ls('ymcrd_url')||BACKEND_URL_DEFAULT;
const accessCode = ()=>ls('ymcrd_code')||'';
async function api(method,payload){
  if(method==='GET'){const r=await fetch(backendUrl()+'?action=all&code='+encodeURIComponent(accessCode()));return r.json()}
  const r=await fetch(backendUrl(),{method:'POST',body:JSON.stringify(Object.assign({code:accessCode()},payload))});return r.json();
}
function validEntry(e){return e&&e.v&&e.deptId}
function loadLocal(){
  try{const d=JSON.parse(ls('ymcrd_local_v2')||'{}');S.entries=(d.entries||[]).filter(validEntry);S.visits=d.visits||[];S.cfg=mergeCfg(d.cfg)}catch(e){S.entries=[];S.visits=[];S.cfg=mergeCfg(null)}
  S.mode='local';S.role='admin';
}
const saveLocal = ()=>ls('ymcrd_local_v2',JSON.stringify({entries:S.entries,visits:S.visits,cfg:S.cfg}));
async function loadAll(){
  const url=backendUrl();
  if(!url||ls('ymcrd_forceLocal')==='1'){loadLocal();updateMode();return}
  if(!accessCode()){loadLocal();updateMode('Enter the access code under Method & settings to connect to the shared Google Sheet.');return}
  try{const d=await api('GET');if(!d.ok)throw new Error(d.error||'Load failed');
    S.entries=(d.entries||[]).filter(validEntry);S.visits=d.visits||[];S.cfg=mergeCfg(d.config);S.mode='live';S.role=d.role||'entry';updateMode();
  }catch(e){loadLocal();updateMode('Could not reach the Google Sheet ('+e.message+'), so the site is in local mode. Entries made now stay in this browser.')}
}
function updateMode(msg){
  const b=$('#modeBadge');
  if(S.mode==='live'){b.textContent='● Connected'+(S.role==='admin'?' · admin':'');b.className='mode live'}else{b.textContent='● Local mode';b.className='mode local'}
  const m=msg||(S.mode==='local'?'Local mode: entries are saved only in this browser. Connect the Google Sheet under Method & settings to share data across teams.':'');
  $('#banner').textContent=m;$('#banner').classList.toggle('show',!!m);
  $('#adminPill').textContent=S.role==='admin'?'admin — can edit':'view only';
}
async function persist(kind,obj,flat){
  const list=kind==='entry'?S.entries:kind==='visit'?S.visits:null;
  if(list){const i=list.findIndex(e=>e.id===obj.id);if(i>=0)list[i]=obj;else list.push(obj)}
  if(kind==='cfg')S.cfg=obj;
  if(S.mode!=='live'){saveLocal();return {ok:true,local:true}}
  const r=await api('POST',{action:{entry:'saveEntry',visit:'saveVisit',cfg:'saveConfig'}[kind],data:obj,flat});
  if(!r.ok)throw new Error(r.error||'Save failed');return r;
}
async function uploadEvidence(file,deptId,source){
  if(S.mode!=='live')return null;
  if(file.size>20*1024*1024){toast('File larger than 20 MB, so it was not stored as evidence.');return null}
  const b64=await new Promise((res,rej)=>{const fr=new FileReader();fr.onload=()=>res(String(fr.result).split(',')[1]);fr.onerror=rej;fr.readAsDataURL(file)});
  const d=deptById(deptId);
  const r=await api('POST',{action:'uploadFile',data:{deptId,dept:d.name,source,name:file.name,mime:file.type||'application/octet-stream',b64}});
  if(!r.ok)throw new Error(r.error||'Upload failed');return {name:file.name,url:r.url,at:new Date().toISOString()};
}

/* ------------------------------ scoring ------------------------------ */
function fval(e,code){ // yearly fields are summed; null when nothing entered
  if(!e||!e.v)return null;const f=FBY[code];
  if(f&&f.kind==='year'){let s=0,any=false;YEARS.forEach(y=>{const n=num(e.v[code+'_'+y]);if(n!==null){s+=n;any=true}});return any?s:null}
  return num(e.v[code]);
}
const yv = (e,code,y)=>e&&e.v?num(e.v[code+'_'+y]):null;
const sumTerms = (e,terms)=>terms.reduce((s,[c,w])=>s+(fval(e,c)||0)*w,0);
function facOf(e,d){const n=num(e?.v?.A01);if(n)return n;return d&&d.faculty?d.faculty:null}
function metricValue(e,d,m){
  if(!e)return null;
  if(m.type==='perFac'){const f=facOf(e,d);return f?sumTerms(e,m.num)/f:null}
  if(m.type==='ratio'){const den=sumTerms(e,m.den);return den>0?sumTerms(e,m.num)/den*100:null}
  if(m.type==='direct')return fval(e,m.code);
  if(m.type==='chk'){const v=FIELDS.filter(f=>f.sec==='J').map(f=>e.v[f.code]).filter(x=>x==='Y'||x==='P'||x==='N');return v.length?v.reduce((s,x)=>s+(x==='Y'?1:x==='P'?.5:0),0)/v.length*100:null}
  if(m.type==='rate'){const v=FIELDS.filter(f=>f.sec==='K').map(f=>num(e.v[f.code])).filter(x=>x!==null);return v.length?mean(v)/5*100:null}
  return null;
}
function metricTarget(m,d){const t=num(S.cfg.targets[m.id])??m.target;return m.type==='perFac'?t*(num(S.cfg.groupFactor[d?.group])||1):t}
function metricScore(val,m,d){if(val===null)return null;const t=metricTarget(m,d);return t>0?Math.min(100,val/t*100):null}
function score(e,d){
  if(!e)return null;
  const mv={},ms={},dom={};
  METS.forEach(m=>{mv[m.id]=metricValue(e,d,m);ms[m.id]=metricScore(mv[m.id],m,d)});
  let sw=0,ss=0;
  DOMS.forEach(D=>{const sc=METS.filter(m=>m.domain===D.k).map(m=>ms[m.id]).filter(x=>x!==null);
    dom[D.k]=sc.length?mean(sc):(D.k==='rate'?null:0);
    const w=num(S.cfg.weights[D.k])||0;if(w>0&&dom[D.k]!==null){sw+=w;ss+=w*dom[D.k]}});
  const index=sw?Math.round(ss/sw*10)/10:0;
  return {mv,ms,dom,index,band:band(index),complete:completeness(e)};
}
function band(x){for(const b of SCH.bands)if(x>=b[0])return {code:b[1],label:b[2],color:css(BANDVAR[b[1]]),min:b[0]}}
function completeness(e){
  let f=0,n=0;
  FIELDS.filter(x=>'ABCDFGHIJL'.includes(x.sec)).forEach(x=>{if(x.kind==='year')YEARS.forEach(y=>{n++;if(num(e.v[x.code+'_'+y])!==null)f++});else{n++;const v=e.v[x.code];if(v!==undefined&&v!==null&&String(v).trim()!=='')f++}});
  return Math.round(f/n*100);
}
function basisEntry(deptId,basis){const t=getEntry(deptId,'TEAM'),h=getEntry(deptId,'HOD');
  if(basis==='hod')return h?{e:h,src:'HOD'}:null;if(basis==='teamOnly')return t?{e:t,src:'TEAM'}:null;return t?{e:t,src:'TEAM'}:h?{e:h,src:'HOD'}:null}
const bandHtml = b=>b?`<span class="band" style="background:${b.color};color:${['C','D'].includes(b.code)?'#1B2A4A':'#fff'}" title="${esc(b.label)}">${b.code}</span>`:'—';
const srcLabel = s=>s==='TEAM'?'Team':'HOD';
function heatStyle(v){if(v===null||v===undefined)return '';const i=v>=85?5:v>=65?4:v>=45?3:v>=25?2:v>0?1:0;return `background:${css('--b'+i)};color:${i>=3?'#fff':'inherit'}`}
function deptRows(basis,filter){return DEPTS.filter(filter||(()=>true)).map(d=>{const b=basisEntry(d.id,basis);return {d,b,s:b?score(b.e,d):null}})}

/* ------------------------------ selects & branding ------------------------------ */
function instName(){return S.cfg?.brand?.name||INST.name}
function applyBrand(){
  $('#brandTitle').textContent=`${instName()} — ${INST.committee}`;
  $('#brandSub').textContent=`${INST.exercise} · visits ${fmtDate(INST.visitWindow[0])}–${fmtDate(INST.visitWindow[1])} · reports due ${fmtDate(INST.reportDue)}`;
  const lg=S.cfg?.brand?.logo;if(lg){$('#logo').src=lg;$('#logo').style.display=''}
  document.title=`${INST.shortName} R&D Assessment`;
}
const fmtDate = s=>s?new Date(s+'T00:00:00').toLocaleDateString('en-IN',{day:'numeric',month:'short',year:'numeric'}):'';
const logoSrc = ()=>S.cfg?.brand?.logo||INST.logo;
function fillSelects(){
  const byGroup=INST.groups.map(g=>`<optgroup label="${esc(g)}">${DEPTS.filter(d=>d.group===g).map(d=>`<option value="${d.id}">${esc(d.name)}</option>`).join('')}</optgroup>`).join('');
  ['#fDept','#dvDept','#vDept','#cmpDept','#rDept'].forEach(s=>{const el=$(s);const v=el.value;el.innerHTML=byGroup;if(v)el.value=v});
  const tOpts='<option value="">—</option>'+S.cfg.teams.map(t=>`<option value="${t.no}">Team ${t.no}${t.chair?' — '+esc(t.chair):''}</option>`).join('');
  ['#fTeam','#vTeam'].forEach(s=>{const el=$(s);const v=el.value;el.innerHTML=tOpts;el.value=v});
  const rt=$('#rTeam');const rv=rt.value;rt.innerHTML=S.cfg.teams.map(t=>`<option value="${t.no}">Team ${t.no}</option>`).join('');if(rv)rt.value=rv;
  const dt=$('#dashTeam');const dv=dt.value;dt.innerHTML='<option value="">All departments (institute)</option>'+S.cfg.teams.map(t=>`<option value="${t.no}">Team ${t.no} departments</option>`).join('');dt.value=dv;
  const dg=$('#dashGroup');const gv=dg.value;dg.innerHTML='<option value="">All groups</option>'+INST.groups.map(g=>`<option>${esc(g)}</option>`).join('');dg.value=gv;
}

/* ------------------------------ charts ------------------------------ */
function chart(id,cfg){if(charts[id])charts[id].destroy();const c=document.getElementById(id);if(!c)return;cfg.options=cfg.options||{};cfg.options.animation=false;charts[id]=new Chart(c,cfg)}
function baseOpts(extra,print){
  const ink=print?'#1B2A4A':css('--ink'),muted=print?'#5B6578':css('--muted'),line=print?'#DCE0E7':css('--line');
  Chart.defaults.font.family='"Source Sans 3",system-ui,sans-serif';
  const o={responsive:true,maintainAspectRatio:false,plugins:{legend:{labels:{color:ink,boxWidth:12}}},scales:{x:{grid:{color:line},ticks:{color:muted}},y:{grid:{color:line},ticks:{color:muted}}}};
  return deepMerge(o,extra||{});
}
function deepMerge(a,b){for(const k in b){if(b[k]&&typeof b[k]==='object'&&!Array.isArray(b[k])&&a[k]&&typeof a[k]==='object')deepMerge(a[k],b[k]);else a[k]=b[k]}return a}

/* ------------------------------ dashboard ------------------------------ */
function dashFilter(){const t=$('#dashTeam').value,g=$('#dashGroup').value;
  return d=>(!g||d.group===g)&&(!t||String(getVisit(d.id)?.teamNo||'')===t)}
function renderDash(){
  const basis=$('#dashBasis').value;const rows=deptRows(basis,dashFilter());const sc=rows.filter(r=>r.s);
  const fac=rows.reduce((s,r)=>s+(facOf(r.b?.e,r.d)||0),0);
  const sumK=c=>sc.reduce((s,r)=>s+(fval(r.b.e,c)||0),0);
  const nH=rows.filter(r=>getEntry(r.d.id,'HOD')).length,nT=rows.filter(r=>getEntry(r.d.id,'TEAM')).length;
  const mIdx=mean(sc.map(r=>r.s.index));
  const kp=[[rows.length,'Departments in view'],[fmt(fac),'Faculty'],[`${nH} / ${nT}`,'HOD / team entries'],[fmt(sumK('D01')),'Indexed papers 2024–26'],
    [fmt(sumK('D02')),'Q1 papers'],['₹'+fmt(sumK('C02')+sumK('C03')+sumK('C04'),1)+' L','External funding'],[fmt(sumK('G01')+sumK('G02')+sumK('G04')),'Patents + copyrights'],[mIdx===null?'—':fmt(mIdx,1),'Mean R&D Index']];
  $('#kpis').innerHTML=kp.map(k=>`<div class="kpi"><b>${k[0]}</b><span>${k[1]}</span></div>`).join('');
  $('#idxNote').textContent=sc.length?`${sc.length} of ${rows.length} departments have an entry. (HOD) means the team entry is not yet saved.`:'No entries yet. Bars appear as HODs and teams save assessments or upload forms.';
  const srt=sc.slice().sort((a,b)=>b.s.index-a.s.index);
  $('#cIndexBox').style.height=Math.max(260,srt.length*26+60)+'px';
  chart('cIndex',{type:'bar',data:{labels:srt.map(r=>r.d.name+(r.b.src==='HOD'?' (HOD)':'')),datasets:[{data:srt.map(r=>r.s.index),backgroundColor:srt.map(r=>r.s.band.color),borderRadius:4,maxBarThickness:20}]},
    options:baseOpts({indexAxis:'y',plugins:{legend:{display:false},tooltip:{callbacks:{label:c=>`Index ${c.raw} · ${srt[c.dataIndex].s.band.code} ${srt[c.dataIndex].s.band.label}`}}},scales:{x:{min:0,max:100},y:{ticks:{autoSkip:false,font:{size:11}}}}})});
  $('#bandLegend').innerHTML=SCH.bands.map(b=>`<span><i style="background:${css(BANDVAR[b[1]])}"></i>${b[1]} ${b[2]} (≥${b[0]})</span>`).join('');
  const domAvg=DOMS.filter(D=>D.k!=='rate'||sc.some(r=>r.s.dom.rate!==null)).map(D=>({D,v:mean(sc.map(r=>r.s.dom[D.k]))}));
  chart('cDomain',{type:'bar',data:{labels:domAvg.map(x=>x.D.l),datasets:[{data:domAvg.map(x=>x.v===null?0:Math.round(x.v)),backgroundColor:domAvg.map(x=>heatColor(x.v)),borderRadius:4,maxBarThickness:18}]},options:baseOpts({indexAxis:'y',plugins:{legend:{display:false}},scales:{x:{min:0,max:100},y:{ticks:{autoSkip:false,font:{size:11}}}}})});
  const grp=INST.groups.map(g=>({g,v:mean(sc.filter(r=>r.d.group===g).map(r=>r.s.index)),n:sc.filter(r=>r.d.group===g).length}));
  chart('cGroup',{type:'bar',data:{labels:grp.map(x=>x.g+` (${x.n})`),datasets:[{data:grp.map(x=>x.v===null?0:Math.round(x.v*10)/10),backgroundColor:css('--b3'),borderRadius:4,maxBarThickness:22}]},options:baseOpts({indexAxis:'y',plugins:{legend:{display:false}},scales:{x:{min:0,max:100},y:{ticks:{font:{size:11}}}}})});
  const pts=sc.map(r=>({x:r.s.mv.M01,y:r.s.mv.M05,r:Math.max(4,Math.sqrt(facOf(r.b.e,r.d)||1)*2.4),d:r.d.name})).filter(p=>p.x!==null&&p.y!==null);
  chart('cScatter',{type:'bubble',data:{datasets:[{data:pts,backgroundColor:css('--team')+'88',borderColor:css('--team')}]},options:baseOpts({plugins:{legend:{display:false},tooltip:{callbacks:{label:c=>`${c.raw.d}: ${fmt(c.raw.x,2)} papers/faculty · Q1 ${fmt(c.raw.y,1)}%`}}},scales:{x:{beginAtZero:true,title:{display:true,text:'Indexed papers per faculty (3 yrs)'}},y:{beginAtZero:true,title:{display:true,text:'Q1 share %'}}}})});
  const ks=[['D01','Indexed papers'],['D02','Q1 papers'],['F01','International co-authored'],['H03','Faculty presentations']];const pal=[css('--team'),css('--hod'),css('--green'),css('--b2')];
  chart('cYear',{type:'bar',data:{labels:YEARS.map(String),datasets:ks.map((k,i)=>({label:k[1],data:YEARS.map(y=>sc.reduce((s,r)=>s+(yv(r.b.e,k[0],y)||0),0)),backgroundColor:pal[i],borderRadius:3}))},options:baseOpts({scales:{y:{beginAtZero:true,ticks:{precision:0}},x:{grid:{display:false}}}})});
  $('#advInst').innerHTML=advTable(sc,null);
  const act=DOMS.filter(D=>(num(S.cfg.weights[D.k])||0)>0||D.k==='rate');
  let h=`<table class="heat"><thead><tr><th>Department</th><th>Src</th>${act.map(D=>`<th class="n" title="${esc(D.l)}">${esc(shortDom(D))}</th>`).join('')}<th class="n">Index</th><th>Band</th><th class="n">Data</th></tr></thead><tbody>`;
  for(const r of rows.slice().sort((a,b)=>(b.s?.index??-1)-(a.s?.index??-1))){
    h+=`<tr><td><a href="#" data-open="${r.d.id}">${esc(r.d.name)}</a></td><td>${r.b?srcLabel(r.b.src):'<span class="muted">—</span>'}</td>`;
    for(const D of act){const v=r.s?r.s.dom[D.k]:null;h+=v===null||v===undefined?'<td class="c muted">—</td>':`<td class="c" style="${heatStyle(v)}">${fmt(v)}</td>`}
    h+=`<td class="n"><b>${r.s?fmt(r.s.index,1):'—'}</b></td><td>${r.s?bandHtml(r.s.band):''}</td><td class="n">${r.s?r.s.complete+'%':''}</td></tr>`;
  }
  $('#heat').innerHTML=h+'</tbody></table>';
  const sup=supportCounts(rows.map(r=>r.d.id));
  chart('cSupport',{type:'bar',data:{labels:sup.length?sup.map(s=>s.l):['No requests recorded yet'],datasets:[{data:sup.length?sup.map(s=>s.n):[0],backgroundColor:css('--orange'),borderRadius:4,maxBarThickness:20}]},options:baseOpts({indexAxis:'y',plugins:{legend:{display:false}},scales:{x:{beginAtZero:true,ticks:{precision:0}},y:{ticks:{autoSkip:false,font:{size:11}}}}})});
  const st=[0,0,0,0];rows.forEach(r=>{st[Number(getVisit(r.d.id)?.status)||0]++});
  chart('cProgress',{type:'bar',data:{labels:['HOD entry','Team entry',...STATUS],datasets:[{data:[nH,nT,...st],backgroundColor:[css('--hod'),css('--team'),css('--b1'),css('--b2'),css('--b3'),css('--b5')],borderRadius:4}]},options:baseOpts({plugins:{legend:{display:false}},scales:{y:{beginAtZero:true,ticks:{precision:0}},x:{grid:{display:false}}}})});
  const bl=rows.map(r=>r.d).filter(d=>d.faculty>0).sort((a,b)=>b.priorityStated/b.faculty-a.priorityStated/a.faculty);
  chart('cBaseline',{type:'bar',data:{labels:bl.map(d=>d.name),datasets:[{label:'% with ≥1 priority area',data:bl.map(d=>Math.round(d.priorityStated/d.faculty*100)),backgroundColor:css('--b3'),borderRadius:3},{label:'% with ID area',data:bl.map(d=>Math.round(d.idStated/d.faculty*100)),backgroundColor:css('--orange'),borderRadius:3}]},options:baseOpts({indexAxis:'y',scales:{x:{min:0,max:100},y:{ticks:{autoSkip:false,font:{size:10}}}}})});
}
const shortDom = D=>({pub:'Pubs',impact:'Impact',fund:'Funding',proj:'Projects',ipr:'IPR',collab:'Collab.',phd:'PhD',diss:'Dissem.',soc:'Society',eng:'Engage.',gov:'Gov.',rate:'Rating'}[D.k]||D.k);
function heatColor(v){if(v===null)return css('--b0');const i=v>=85?5:v>=65?4:v>=45?3:v>=25?2:1;return css('--b'+i)}
function supportCounts(ids){const c={};SCH.support.forEach(s=>c[s.code]=new Set());S.entries.forEach(e=>{if(!ids.includes(e.deptId))return;SCH.support.forEach(s=>{if(e.v[s.code])c[s.code].add(e.deptId)})});
  return SCH.support.map(s=>({code:s.code,l:s.l,n:c[s.code].size,channel:S.cfg.provisions[s.code]?.channel||s.channel})).filter(x=>x.n>0).sort((a,b)=>b.n-a.n)}
function advTable(sc,focus){ // focus = {s,d} for a department; else institute medians
  let h=`<table><thead><tr><th>Domain</th><th>Metric</th>${focus?'<th class="n">Value</th><th class="n">Score</th>':''}<th class="n">${focus?'Institute median':'Median'}</th>${focus?'<th class="n">Percentile</th>':'<th class="n">Reporting</th>'}<th class="n">Target</th><th>Unit</th></tr></thead><tbody>`;
  let last='';
  for(const m of METS){
    const vals=sc.map(r=>r.s.mv[m.id]).filter(x=>x!==null);const md=median(vals);const D=DOMS.find(x=>x.k===m.domain);
    const fmtv=v=>fmt(v,m.fmt==='0.0'?1:2);
    h+=`<tr><td class="small">${D.l!==last?esc(D.l):''}</td><td>${esc(m.l)}</td>`;last=D.l;
    if(focus){const v=focus.s.mv[m.id];const s=focus.s.ms[m.id];const pct=v===null||!vals.length?null:Math.round(vals.filter(x=>x<=v).length/vals.length*100);
      h+=`<td class="n"><b>${fmtv(v)}</b></td><td class="n" style="${heatStyle(s)}">${s===null?'—':fmt(s)}</td><td class="n">${fmtv(md)}</td><td class="n">${pct===null?'—':pct}</td>`}
    else h+=`<td class="n"><b>${fmtv(md)}</b></td><td class="n">${vals.length}</td>`;
    h+=`<td class="n">${fmt(metricTarget(m,focus?.d),2)}</td><td class="small muted">${esc(m.unit)}</td></tr>`;
  }
  return h+'</tbody></table>';
}

/* ------------------------------ department profile ------------------------------ */
function renderDept(){
  const d=deptById($('#dvDept').value);if(!d)return;
  const h=getEntry(d.id,'HOD'),t=getEntry(d.id,'TEAM'),v=getVisit(d.id);const sh=score(h,d),st=score(t,d);
  const main=t||h,ms=st||sh;const team=v&&S.cfg.teams.find(x=>String(x.no)===String(v.teamNo));
  const all=deptRows('team').filter(r=>r.s);
  let x='';
  if(!h&&!t)x+='<div class="note">No HOD or team entry has been saved yet. Use <b>Enter / edit</b> or <b>Upload forms</b>. The baseline from the mapping sheet is shown below.</div>';
  x+=`<div class="kpis">
    <div class="kpi"><b>${st?fmt(st.index,1)+' '+bandHtml(st.band):'—'}</b><span>R&amp;D Index · team</span></div>
    <div class="kpi"><b>${sh?fmt(sh.index,1)+' '+bandHtml(sh.band):'—'}</b><span>R&amp;D Index · HOD</span></div>
    <div class="kpi"><b>${fmt(facOf(main,d))}</b><span>Faculty · ${esc(d.group)}</span></div>
    <div class="kpi"><b>${d.faculty?Math.round(d.priorityStated/d.faculty*100)+'%':'—'}</b><span>Priority areas stated (mapping sheet)</span></div>
    <div class="kpi"><b>${v?STATUS[Number(v.status)||0]:'Not scheduled'}</b><span>${v?.visitDate?'Visit '+fmtDate(v.visitDate):'Visit'}${team?' · Team '+team.no:''}</span></div></div>`;
  x+=`<div class="grid g2"><div class="card"><h2>Domain profile</h2><div class="chartbox"><canvas id="cRadar"></canvas></div></div>
   <div class="card"><h2>Baseline (priority-mapping sheet)</h2>${d.inMappingSheet?`<p class="small">Cadre: ${Object.entries(d.cadre).map(([k,n])=>`${esc(k)} ${n}`).join(' · ')||'—'}</p><p class="small">ID area stated: <b>${d.idStated}</b> · collaborators named: <b>${d.collabStated}</b></p>
   <label>Stated priority areas</label><div class="chips">${d.areas.length?d.areas.map(a=>`<span class="chip">${esc(a)}</span>`).join(''):'<span class="muted small">None stated</span>'}</div>${d.idAreas.length?`<label>Interdisciplinary areas</label><ul class="small">${d.idAreas.map(a=>`<li>${esc(a)}</li>`).join('')}</ul>`:''}`:'<p class="small muted">This department is not a separate tab in the mapping sheet. Its faculty count comes from the entry (A01).</p>'}</div></div>`;
  if(ms)x+=`<div class="card"><h2>Advanced metrics (${t?'team':'HOD'} entry)</h2><p class="small muted">Score = value ÷ target, capped at 100. Percentile = share of assessed departments at or below this value.</p><div class="tw">${advTable(all,{s:ms,d})}</div></div>`;
  if(main)x+=yearTable(main,t,h)+snapChk(t,h)+swotBlocks(t,h)+supportBlock(t,h)+filesBlock(t,h);
  $('#dvBody').innerHTML=x;
  radar('cRadar',sh,st,false);
}
function radar(id,sh,st,print){
  const keys=DOMS.filter(D=>D.k!=='rate'||(st&&st.dom.rate!==null)||(sh&&sh.dom.rate!==null));const ds=[];
  const tc=print?'#0E5F73':css('--team'),hc=print?'#D9890A':css('--hod');
  if(st)ds.push({label:'Team',data:keys.map(D=>st.dom[D.k]??0),borderColor:tc,backgroundColor:tc+'33',pointRadius:2});
  if(sh)ds.push({label:'HOD',data:keys.map(D=>sh.dom[D.k]??0),borderColor:hc,backgroundColor:hc+'22',pointRadius:2,borderDash:[5,4]});
  const ink=print?'#1B2A4A':css('--ink'),line=print?'#DCE0E7':css('--line');
  chart(id,{type:'radar',data:{labels:keys.map(D=>shortDom(D)),datasets:ds},options:{responsive:true,maintainAspectRatio:false,scales:{r:{min:0,max:100,ticks:{stepSize:25,backdropColor:'transparent',color:ink},grid:{color:line},angleLines:{color:line},pointLabels:{color:ink,font:{size:11}}}},plugins:{legend:{labels:{color:ink}}}}});
}
function yearTable(main,t,h,compact){
  let x=`<div class="card"><h2>Year-wise indicators</h2><div class="tw"><table><thead><tr><th>Code</th><th>Indicator</th>${YEARS.map(y=>`<th class="n">${y}</th>`).join('')}<th class="n">Team total</th><th class="n">HOD total</th></tr></thead><tbody>`;
  for(const s of SCH.sections.filter(s=>s.kind==='year')){
    const fs=FIELDS.filter(f=>f.sec===s.id&&(!compact||[t,h].some(e=>fval(e,f.code)!==null)));if(!fs.length)continue;
    x+=`<tr class="grp"><td colspan="${YEARS.length+4}">${s.id}. ${esc(s.title)}</td></tr>`;
    fs.forEach(f=>x+=`<tr><td class="code">${f.code}</td><td>${esc(f.label)}${f.unit&&f.unit!=='number'?` <span class="muted small">(${esc(f.unit)})</span>`:''}</td>${YEARS.map(y=>`<td class="n">${fmt(yv(main,f.code,y),1)}</td>`).join('')}<td class="n">${fmt(fval(t,f.code),1)}</td><td class="n">${fmt(fval(h,f.code),1)}</td></tr>`);
  }
  return x+`</tbody></table></div><p class="small muted">Year columns show the ${main===t?'team':'HOD'} entry.</p></div>`;
}
function snapChk(t,h){
  const sf=FIELDS.filter(f=>f.sec==='A'||f.sec==='E');
  const cf=FIELDS.filter(f=>f.sec==='J'||f.sec==='K');
  return `<div class="grid g2"><div class="card"><h2>Capacity &amp; bibliometrics</h2><div class="tw"><table><thead><tr><th>Code</th><th>Item</th><th class="n">Team</th><th class="n">HOD</th></tr></thead><tbody>${sf.map(f=>`<tr><td class="code">${f.code}</td><td>${esc(f.label)}</td><td class="n">${fmt(fval(t,f.code),2)}</td><td class="n">${fmt(fval(h,f.code),2)}</td></tr>`).join('')}</tbody></table></div></div>
  <div class="card"><h2>Governance checklist &amp; rating</h2><div class="tw"><table><thead><tr><th>Code</th><th>Item</th><th>Team</th><th>HOD</th></tr></thead><tbody>${cf.map(f=>`<tr><td class="code">${f.code}</td><td>${esc(f.label)}</td><td>${esc(t?.v?.[f.code]??'—')}</td><td>${esc(h?.v?.[f.code]??'—')}</td></tr>`).join('')}</tbody></table></div></div></div>`;
}
function swotBlocks(t,h){
  let x='';
  for(const [src,e] of [['Visiting team',t],['HOD',h]]){if(!e)continue;const v=e.v;
    x+=`<div class="card"><h2>SWOT · ${src}</h2><div class="swot">${[['L01','S','Strengths'],['L02','W','Weaknesses'],['L03','O','Opportunities'],['L04','T','Threats']].map(([c,k,l])=>`<div class="s${k}"><h4>${l}</h4>${lines(v[c]).length?`<ul>${lines(v[c]).map(z=>`<li>${esc(z)}</li>`).join('')}</ul>`:'<span class="muted small">—</span>'}</div>`).join('')}</div>
    ${v.L05?`<label>Proposed thrust areas</label><div>${esc(v.L05).replace(/\n/g,'<br>')}</div>`:''}${v.L06?`<label>SDGs addressed</label><div>${esc(v.L06)}</div>`:''}
    ${v.L07?`<label>Recommendations &amp; action points</label><div>${esc(v.L07).replace(/\n/g,'<br>')}</div>`:''}
    ${src==='Visiting team'?verBlock(e):''}</div>`}
  return x;
}
function verBlock(e){const vf=FIELDS.filter(f=>f.sec==='N'&&f.kind==='verify');const any=vf.some(f=>e.v[f.code]);
  return any||e.v.N10?`<label>Evidence verification</label><div class="small">${vf.map(f=>`${f.code.replace('N0','')}: ${esc(f.label.split(': ')[1].split(',')[0])} <b>${esc(e.v[f.code]||'—')}</b>`).join(' · ')}</div>${e.v.N10?`<p class="small">${esc(e.v.N10)}</p>`:''}`:''}
function supportBlock(t,h){
  const sk=SCH.support.filter(s=>t?.v?.[s.code]||h?.v?.[s.code]);
  return `<div class="card"><h2>Support needed → institutional channel</h2>${sk.length?`<div class="tw"><table><thead><tr><th>Code</th><th>Support</th><th>Asked by</th><th>Channel</th><th>Provision / how to access</th></tr></thead><tbody>${sk.map(s=>{const p=S.cfg.provisions[s.code]||{};return `<tr><td class="code">${s.code}</td><td>${esc(s.l)}</td><td>${[t?.v?.[s.code]?'Team':'',h?.v?.[s.code]?'HOD':''].filter(Boolean).join(', ')}</td><td>${esc(p.channel||s.channel)}</td><td class="small">${esc(p.text||'— to be added from the YDU / YRC circular —')}</td></tr>`}).join('')}</tbody></table></div>`:'<p class="muted small">No support requested yet.</p>'}
  ${[t?.v?.L08,h?.v?.L08].filter(Boolean).map(n=>`<p class="small">${esc(n)}</p>`).join('')}</div>`;
}
function filesBlock(t,h){const f=[...(t?.files||[]).map(x=>({...x,src:'Team'})),...(h?.files||[]).map(x=>({...x,src:'HOD'}))];
  return f.length?`<div class="card noprint"><h2>Uploaded evidence</h2><ul class="small">${f.map(x=>`<li>${x.src}: <a href="${esc(x.url)}" target="_blank" rel="noopener">${esc(x.name)}</a> · ${new Date(x.at).toLocaleDateString('en-IN')}</li>`).join('')}</ul></div>`:''}

/* ------------------------------ entry form ------------------------------ */
function buildForm(){
  let x='';
  for(const s of SCH.sections){
    const fs=FIELDS.filter(f=>f.sec===s.id);const open=['A','B','C','D','L'].includes(s.id)?' open':'';
    x+=`<details data-sec="${s.id}"${open}><summary>${s.id}. ${esc(s.title)}</summary><div class="body">${s.note?`<p class="small muted">${esc(s.note)}</p>`:''}`;
    if(s.kind==='num')x+=`<div class="grid g3">${fs.map(f=>`<div><label for="k_${f.code}"><span class="muted">${f.code}</span> ${esc(f.label)}</label><input id="k_${f.code}" data-k="${f.code}" type="number" min="0" step="any" inputmode="decimal"></div>`).join('')}</div>`;
    else if(s.kind==='year')x+=`<div class="tw"><table class="ygrid"><thead><tr><th>Code</th><th>Indicator</th>${YEARS.map(y=>`<th class="n">${y}</th>`).join('')}<th class="n">Total</th></tr></thead><tbody>${fs.map(f=>`<tr><td class="code">${f.code}</td><td>${esc(f.label)}${f.unit&&f.unit!=='number'?` <span class="muted small">(${esc(f.unit)})</span>`:''}</td>${YEARS.map(y=>`<td class="n"><input type="number" min="0" step="any" inputmode="decimal" data-k="${f.code}_${y}" aria-label="${esc(f.label)} ${y}"></td>`).join('')}<td class="n" data-tot="${f.code}">—</td></tr>`).join('')}</tbody></table></div>`;
    else if(s.kind==='chk'||s.kind==='rate'||s.kind==='verify'){
      x+=`<div class="tw"><table><tbody>${fs.map(f=>{
        if(f.kind==='text')return `<tr><td class="code">${f.code}</td><td colspan="2"><label for="k_${f.code}" style="margin-top:0">${esc(f.label)}</label><textarea id="k_${f.code}" data-k="${f.code}"></textarea></td></tr>`;
        const opts=f.kind==='rate'?['1','2','3','4','5']:f.kind==='verify'?['Y','P','N']:['Y','P','N','NA'];
        return `<tr><td class="code">${f.code}</td><td>${esc(f.label)}</td><td class="n"><span class="seg">${opts.map(o=>`<label><input type="radio" name="r_${f.code}" data-k="${f.code}" value="${o}">${o}</label>`).join('')}</span></td></tr>`}).join('')}</tbody></table></div>`;
    }
    else if(s.kind==='text')x+=`<div class="grid g2">${fs.map(f=>`<div><label for="k_${f.code}"><span class="muted">${f.code}</span> ${esc(f.label)}</label><textarea id="k_${f.code}" data-k="${f.code}"></textarea></div>`).join('')}</div>`;
    else if(s.kind==='tick')x+=`<div class="chips">${fs.map(f=>`<button type="button" class="chip" data-tick="${f.code}" title="${esc(f.help)}">${f.code} · ${esc(f.label)}</button>`).join('')}</div>`;
    x+='</div></details>';
  }
  $('#entryForm').innerHTML=x;
  $('#entryForm').addEventListener('click',e=>{const b=e.target.closest('[data-tick]');if(b){b.classList.toggle('sel');onFormChange()}});
  $('#entryForm').addEventListener('input',onFormChange);$('#entryForm').addEventListener('change',onFormChange);
}
function readForm(){
  const deptId=$('#fDept').value,src=$('#fSource').value;const old=getEntry(deptId,src);
  const e={id:entryId(deptId,src),deptId,dept:deptById(deptId)?.name,source:src,teamNo:$('#fTeam').value,by:$('#fBy').value.trim(),desig:$('#fDesig').value.trim(),date:$('#fDate').value,v:{},files:old?.files||[]};
  $$('#entryForm [data-k]').forEach(i=>{if(i.type==='radio'){if(i.checked)e.v[i.dataset.k]=i.value}else if(i.value.trim()!==''){e.v[i.dataset.k]=i.type==='number'?Number(i.value):i.value}});
  $$('#entryForm [data-tick].sel').forEach(b=>e.v[b.dataset.tick]=1);
  return e;
}
function writeForm(e){
  $$('#entryForm [data-k]').forEach(i=>{if(i.type==='radio')i.checked=false;else i.value=''});$$('#entryForm [data-tick]').forEach(b=>b.classList.remove('sel'));
  if(!e){$('#fBy').value=ls('ymcrd_by')||'';$('#fDesig').value='';$('#fDate').value='';onFormChange();return}
  $('#fTeam').value=e.teamNo||'';$('#fBy').value=e.by||'';$('#fDesig').value=e.desig||'';$('#fDate').value=e.date||'';
  Object.entries(e.v||{}).forEach(([k,v])=>{const r=document.querySelector(`#entryForm input[type=radio][data-k="${k}"][value="${v}"]`);if(r){r.checked=true;return}
    const i=document.querySelector(`#entryForm [data-k="${k}"]:not([type=radio])`);if(i){i.value=v;return}const b=document.querySelector(`[data-tick="${k}"]`);if(b&&v)b.classList.add('sel')});
  onFormChange();
}
let draftTimer;
function onFormChange(){
  const e=readForm();const d=deptById(e.deptId);
  FIELDS.filter(f=>f.kind==='year').forEach(f=>{const c=document.querySelector(`[data-tot="${f.code}"]`);if(c)c.textContent=fmt(fval(e,f.code),1)});
  const s=score(e,d);$('#liveScore').innerHTML=`Live: R&amp;D Index <b>${fmt(s.index,1)}</b> ${bandHtml(s.band)} · data ${s.complete}% complete`;
  $$('#entryForm details[data-sec="N"]').forEach(x=>x.style.display=e.source==='TEAM'?'':'none');
  clearTimeout(draftTimer);draftTimer=setTimeout(()=>ls('ymcrd_draft2_'+e.id,JSON.stringify(e)),700);
}
function loadIntoForm(){
  const deptId=$('#fDept').value,src=$('#fSource').value;const saved=getEntry(deptId,src);let draft=null;try{draft=JSON.parse(ls('ymcrd_draft2_'+entryId(deptId,src))||'null')}catch(e){}
  writeForm(saved||draft);
  if(!saved){const v=getVisit(deptId);if(v?.teamNo&&src==='TEAM')$('#fTeam').value=v.teamNo}
  $('#fStatus').innerHTML=saved?`Loaded the saved ${src==='HOD'?'HOD':'team'} entry, updated ${saved.updatedAt?new Date(saved.updatedAt).toLocaleString('en-IN'):'—'} by ${esc(saved.by||'—')}.`:(draft?'Restored an unsaved draft from this browser.':'No saved entry yet. You are starting a new one.');
  $('#fFiles').innerHTML=saved?.files?.length?'Evidence: '+saved.files.map(f=>`<a href="${esc(f.url)}" target="_blank" rel="noopener">${esc(f.name)}</a>`).join(' · '):'';
  $('#btnDelete').classList.toggle('hide',!(saved&&S.role==='admin'));
}
function flatEntry(e){
  const d=deptById(e.deptId);const s=score(e,d);
  const f={department:e.dept||d?.name,code:d?.code,deptId:e.deptId,source:e.source,teamNo:e.teamNo,completedBy:e.by,designation:e.desig,date:e.date,rdIndex:s.index,band:s.band.code,dataComplete:s.complete};
  DOMS.forEach(D=>f['dom_'+D.k]=s.dom[D.k]===null?'':Math.round(s.dom[D.k]*10)/10);
  METS.forEach(m=>f[m.id]=s.mv[m.id]===null?'':Math.round(s.mv[m.id]*100)/100);
  FIELDS.forEach(x=>{if(x.kind==='year')YEARS.forEach(y=>f[`${x.code}_${y}`]=e.v[`${x.code}_${y}`]??'');else f[x.code]=e.v[x.code]??''});
  f.evidence=(e.files||[]).map(x=>x.url).join(' ');
  return f;
}
async function saveEntryObj(e){e.updatedAt=new Date().toISOString();await persist('entry',e,flatEntry(e));ls('ymcrd_draft2_'+e.id,null)}
async function saveEntry(){
  const e=readForm();if(!e.deptId||!e.by){toast('Please choose a department and enter your name.');return}
  ls('ymcrd_by',e.by);const btn=$('#btnSave');btn.disabled=true;btn.textContent='Saving…';
  try{await saveEntryObj(e);toast(S.mode==='live'?'Saved to the Google Sheet ✓':'Saved in this browser ✓');loadIntoForm();refreshAll()}
  catch(err){toast('Save failed: '+err.message+'. Your draft is kept in this browser.',5000)}finally{btn.disabled=false;btn.textContent='💾 Save entry'}
}
async function deleteEntry(){
  const id=entryId($('#fDept').value,$('#fSource').value);if(!confirm('Delete this entry permanently?'))return;
  try{if(S.mode==='live'){const r=await api('POST',{action:'deleteEntry',id});if(!r.ok)throw new Error(r.error)}S.entries=S.entries.filter(e=>e.id!==id);if(S.mode!=='live')saveLocal();toast('Entry deleted');loadIntoForm();refreshAll()}catch(e){toast('Delete failed: '+e.message)}
}

/* ------------------------------ UPLOAD & AUTO-MAPPING ------------------------------ */
const LIB={pdf:'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',pdfw:'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js',
  tess:'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js',qr:'https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.js'};
const OCR_PATHS={workerPath:'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/worker.min.js',corePath:'https://cdn.jsdelivr.net/npm/tesseract.js-core@5.1.1',langPath:'https://tessdata.projectnaptha.com/4.0.0'};
let UP=null; // current upload session
function allKeys(){const k=[];FIELDS.forEach(f=>{if(f.kind==='year')YEARS.forEach(y=>k.push(f.code+'_'+y));else k.push(f.code)});return k}
function normVal(code,raw){
  const f=FBY[code.split('_')[0]];if(raw===null||raw===undefined)return null;let s=String(raw).trim();if(!s)return null;
  if(!f)return s;
  if(f.kind==='year'||f.kind==='num'){s=s.replace(/[Oo]/g,'0').replace(/[Il|]/g,'1').replace(/[Ss]/g,'5').replace(/,/g,'').replace(/[^0-9.]/g,'');const n=parseFloat(s);return isFinite(n)?n:null}
  if(f.kind==='chk'||f.kind==='verify'){s=s.toUpperCase().replace(/[^A-Z]/g,'');if(s.startsWith('NA')||s==='N/A')return 'NA';if(['Y','YES','V','✓'].includes(s))return 'Y';if(['P','PARTLY','PARTIAL'].includes(s))return 'P';if(['N','NO'].includes(s))return 'N';return null}
  if(f.kind==='rate'){const n=parseInt(s.replace(/[^0-9]/g,''));return n>=1&&n<=5?n:null}
  if(f.kind==='tick'){return /^(no|n|0|-)$/i.test(s)?null:1}
  return s;
}
function parseFormId(txt){const m=String(txt||'').match(/YMCRD[-|_ ]*(?:2[|_ -]*)?(HOD|TEAM)[-|_ ]*([A-Z]{2,5})/i);return m?{source:m[1].toUpperCase(),code:m[2].toUpperCase()}:null}

async function handleFiles(files){
  files=[...files];if(!files.length)return;
  UP={files,values:{},conf:{},meta:{},method:[],previews:[]};
  const prog=m=>$('#upProgress').innerHTML=m;
  try{
    for(const file of files){
      const name=file.name.toLowerCase();
      if(/\.xlsx?$/.test(name)){prog('Reading Excel '+esc(file.name)+'…');const multi=await readXlsx(file);if(multi){prog('');return}UP.method.push('Excel department sheet (exact)')}
      else if(name.endsWith('.docx')){prog('Reading Word form '+esc(file.name)+'…');await readDocx(file);UP.method.push('Word form (exact)')}
      else if(name.endsWith('.pdf')){prog('Reading PDF '+esc(file.name)+'…');await readPdf(file,prog)}
      else if(/\.(jpe?g|png|webp)$/.test(name)){const c=await fileToCanvas(file);UP.previews.push(c.toDataURL('image/jpeg',.6));await ocrCanvas(c,prog);UP.method.push('Photo (text recognition)')}
      else toast('Skipped '+file.name+' (unsupported type)');
    }
    prog('');renderReview();
  }catch(err){prog(`<span class="flag">Could not read the file: ${esc(err.message)}</span>`)}
}
function setVal(k,v,conf){if(v===null||v===undefined||v==='')return;const prev=UP.conf[k];if(prev===undefined||conf>prev){UP.values[k]=v;UP.conf[k]=conf}}
function setMeta(code,v){if(v&&!UP.meta[code])UP.meta[code]=String(v).trim()}
/* Word: every row of every table starts with a code cell */
async function readDocx(file){
  const zip=await JSZip.loadAsync(file);const xml=await zip.file('word/document.xml').async('string');
  const doc=new DOMParser().parseFromString(xml,'application/xml');const W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const walk=n=>[...n.childNodes].map(c=>c.localName==='t'?c.textContent:(c.localName==='br'||c.localName==='cr')?'\n':c.localName==='tab'?' ':c.childNodes&&c.childNodes.length?walk(c):'').join('');
  const cellText=tc=>[...tc.getElementsByTagNameNS(W,'p')].map(walk).join('\n').trim();
  for(const tr of doc.getElementsByTagNameNS(W,'tr')){
    const cells=[...tr.childNodes].filter(n=>n.localName==='tc').map(cellText);if(!cells.length)continue;
    const code=(cells[0]||'').trim().toUpperCase();
    if(/^X0\d$/.test(code)){setMeta(code,cells[cells.length-1]);continue}
    const f=FBY[code];if(!f)continue;const vals=cells.slice(2);
    if(f.kind==='year')YEARS.forEach((y,i)=>setVal(code+'_'+y,normVal(code,vals[i]),1));
    else setVal(code,normVal(code,vals[vals.length-1]),1);
  }
  const all=[...doc.getElementsByTagNameNS(W,'t')].map(t=>t.textContent).join(' ');const id=parseFormId(UP.meta.X01||all);if(id)UP.meta.id=id;
}
/* Excel: a department file (one sheet 'Form') or the Master workbook (one sheet per department).
   Column A = code; D–F = HOD (2024–26 or one value in D); G–I = visiting team.  Returns true when it handled a multi-department import. */
async function readXlsx(file){
  const wb=XLSX.read(await file.arrayBuffer(),{type:'array'});const found=[];
  for(const name of wb.SheetNames){const ws=wb.Sheets[name];const id=String(ws.B3?.v||'').match(/YMCRD-XLSX-([A-Z]{2,5})/);if(!id)continue;
    const d=deptByCode(id[1]);if(!d)continue;const rows=XLSX.utils.sheet_to_json(ws,{header:1,raw:true,defval:''});
    const out={HOD:{v:{},meta:{}},TEAM:{v:{},meta:{}}};
    rows.forEach(r=>{const code=String(r[0]||'').trim().toUpperCase();
      for(const [src,base] of [['HOD',3],['TEAM',6]]){
        if(/^X0\d$/.test(code)){const x=r[base];if(x!==''&&x!==null)out[src].meta[code]=String(x);continue}
        const f=FBY[code];if(!f)continue;
        if(f.kind==='year')YEARS.forEach((y,j)=>{const v=normVal(code,r[base+j]);if(v!==null)out[src].v[code+'_'+y]=v});
        else{const v=normVal(code,r[base]);if(v!==null)out[src].v[code]=v}
      }});
    found.push({d,out});
  }
  if(!found.length)throw new Error('No department sheet found (cell B3 should read YMCRD-XLSX-<code>).');
  if(found.length===1){const {d,out}=found[0];const src=Object.keys(out.TEAM.v).length?'TEAM':'HOD';
    UP.xlsx=out;UP.meta.id={source:src,code:d.code};UP.values=clone(out[src].v);Object.assign(UP.meta,out[src].meta);Object.keys(UP.values).forEach(k=>UP.conf[k]=1);return false}
  renderBatch(found,file);return true;
}
function renderBatch(found,file){
  const rows=found.map(x=>({...x,nH:Object.keys(x.out.HOD.v).length,nT:Object.keys(x.out.TEAM.v).length})).filter(x=>x.nH||x.nT);
  $('#upReview').innerHTML=`<div class="card"><h2>Import from the master workbook</h2><p class="small">${rows.length} of ${found.length} department sheets contain data. Each HOD and team column set becomes that department's HOD or team record.</p>
   <div class="toolbar"><div><label for="bMerge">When a department already has data</label><select id="bMerge"><option value="fill">Fill only blank fields</option><option value="over">Overwrite with workbook values</option></select></div></div>
   <div class="tw"><table><thead><tr><th>Department</th><th class="n">HOD values</th><th class="n">Team values</th><th>Already saved</th></tr></thead><tbody>${rows.map(x=>`<tr><td>${esc(x.d.name)}</td><td class="n">${x.nH}</td><td class="n">${x.nT}</td><td class="small">${[getEntry(x.d.id,'HOD')?'HOD':'',getEntry(x.d.id,'TEAM')?'Team':''].filter(Boolean).join(', ')||'—'}</td></tr>`).join('')}</tbody></table></div>
   <div class="btns" style="margin-top:12px"><button class="btn" id="btnBatch" ${rows.length?'':'disabled'}>✓ Import all</button><button class="btn alt" id="btnUpCancel">Discard</button><span class="small muted" id="upNote"></span></div></div>`;
  $('#btnUpCancel').onclick=()=>{UP=null;$('#upReview').innerHTML=''};
  $('#btnBatch').onclick=async()=>{const mode=$('#bMerge').value;let n=0;$('#btnBatch').disabled=true;
    try{for(const x of rows)for(const src of ['HOD','TEAM']){const part=x.out[src];if(!Object.keys(part.v).length)continue;
        const old=getEntry(x.d.id,src);const e=old?clone(old):{id:entryId(x.d.id,src),deptId:x.d.id,dept:x.d.name,source:src,v:{},files:[]};
        Object.entries(part.v).forEach(([k,v])=>{if(mode==='fill'&&e.v[k]!==undefined&&e.v[k]!=='')return;e.v[k]=v});
        e.by=part.meta.X02||e.by||'Excel import';e.desig=part.meta.X03||e.desig||'';e.teamNo=String(part.meta.X05||e.teamNo||'').replace(/[^0-9]/g,'');e.date=e.date||new Date().toISOString().slice(0,10);
        $('#upNote').textContent=`Saving ${x.d.name} (${srcLabel(src)})…`;await saveEntryObj(e);n++}
      toast(`${n} department records imported ✓`,4000);UP=null;$('#upReview').innerHTML='';refreshAll()}
    catch(err){toast('Import stopped: '+err.message,6000);$('#btnBatch').disabled=false}};
}
/* PDF: filled form fields are read directly; a scan is rendered and OCR'd */
async function readPdf(file,prog){
  await loadScript(LIB.pdf);pdfjsLib.GlobalWorkerOptions.workerSrc=LIB.pdfw;
  const pdf=await pdfjsLib.getDocument({data:await file.arrayBuffer()}).promise;
  let filled=0;try{const fo=await pdf.getFieldObjects();if(fo){for(const [name,arr] of Object.entries(fo)){const v=(arr||[]).map(a=>a.value).find(x=>x!==undefined&&x!==null&&x!==''&&x!=='Off');
        if(v===undefined)continue;const k=name.trim();
        if(/^X0\d$/.test(k)){setMeta(k,v);continue}
        if(FBY[k.split('_')[0]]){setVal(k,normVal(k,v),1);filled++}}}}catch(e){}
  const txt=[];for(let p=1;p<=Math.min(pdf.numPages,2);p++){const tc=await(await pdf.getPage(p)).getTextContent();txt.push(tc.items.map(i=>i.str).join(' '))}
  const id=parseFormId(UP.meta.X01||txt.join(' '));if(id)UP.meta.id=id;
  if(filled>0){UP.method.push('Fillable PDF (exact)');return}
  UP.method.push('Scanned PDF (text recognition)');
  for(let p=1;p<=pdf.numPages;p++){prog(`Rendering page ${p} of ${pdf.numPages}…`);const page=await pdf.getPage(p);const vp=page.getViewport({scale:2.2});
    const c=document.createElement('canvas');c.width=vp.width;c.height=vp.height;await page.render({canvasContext:c.getContext('2d'),viewport:vp}).promise;
    UP.previews.push(c.toDataURL('image/jpeg',.5));await ocrCanvas(c,prog,`page ${p}/${pdf.numPages}`)}
}
async function fileToCanvas(file){const url=URL.createObjectURL(file);const img=await new Promise((res,rej)=>{const i=new Image();i.onload=()=>res(i);i.onerror=rej;i.src=url});
  const max=2600,sc=Math.min(1,max/Math.max(img.width,img.height));const c=document.createElement('canvas');c.width=img.width*sc;c.height=img.height*sc;c.getContext('2d').drawImage(img,0,0,c.width,c.height);URL.revokeObjectURL(url);return c}
let tessWorker=null;
async function ocrCanvas(c,prog,label=''){
  try{await loadScript(LIB.qr);const ctx=c.getContext('2d');const id=ctx.getImageData(0,0,c.width,c.height);const q=jsQR(id.data,c.width,c.height);if(q){const p=parseFormId(q.data);if(p)UP.meta.id=p}}catch(e){}
  await loadScript(LIB.tess);
  if(!tessWorker){prog('Loading text-recognition engine (first time only, ~10 MB)…');tessWorker=await Tesseract.createWorker('eng',1,{...OCR_PATHS,...(window.OCR_PATHS||{}),logger:m=>{if(m.status==='recognizing text')prog(`Recognising text ${label} — ${Math.round(m.progress*100)}%`)}})}
  const pc=preprocess(c);
  await tessWorker.setParameters({tessedit_pageseg_mode:'11',preserve_interword_spaces:'1'});   // sparse text: finds isolated codes and digits in table cells
  const {data}=await tessWorker.recognize(pc);
  if(!UP.meta.id){const p=parseFormId(data.text);if(p)UP.meta.id=p}
  await mapOcrCells(data.words||[],pc,prog,label);
}
/* Upscale small images and binarise (light table borders vanish, codes and digits stay black) */
function preprocess(c){
  const sc=c.width<2200?2200/c.width:1;const o=document.createElement('canvas');o.width=Math.round(c.width*sc);o.height=Math.round(c.height*sc);
  const x=o.getContext('2d');x.imageSmoothingQuality='high';x.drawImage(c,0,0,o.width,o.height);
  const im=x.getImageData(0,0,o.width,o.height),d=im.data;
  for(let i=0;i<d.length;i+=4){const l=0.299*d[i]+0.587*d[i+1]+0.114*d[i+2];const v=l<145?0:255;d[i]=d[i+1]=d[i+2]=v}
  x.putImageData(im,0,0);return o;
}
/* OCR mapping, two passes:
   1) a sparse full-page pass finds the printed row codes (A01, D01 …) and the column headers (2024/2025/2026, Value, Tick);
   2) each answer cell is cropped and read on its own — digits only for numbers, Y/P/N for checklists,
      ink detection for ticks — which is far more reliable than reading a whole table at once.  */
function fixCode(t){let s=t.toUpperCase().replace(/[^A-Z0-9]/g,'');if(s.length<3||s.length>4)return null;
  const L0={'0':'O','8':'B','5':'S','1':'I','6':'G','2':'Z'}[s[0]]||s[0];
  const d=s.slice(1).replace(/[OQDU]/g,'0').replace(/[IL|]/g,'1').replace(/S/g,'5').replace(/Z/g,'2').replace(/B/g,'8').replace(/G/g,'6').replace(/[^0-9]/g,'');
  const c=L0+d.slice(-2);return /^[A-NX]\d\d$/.test(c)?c:null}
function inkRatio(ctx,x0,y0,w,h){if(w<2||h<2)return 0;const d=ctx.getImageData(x0,y0,w,h).data;let k=0;for(let i=0;i<d.length;i+=4)if(d[i]<128)k++;return k/(w*h)}
async function ocrCrop(pc,x0,y0,x1,y1,kind){
  x0=Math.max(0,Math.round(x0));y0=Math.max(0,Math.round(y0));x1=Math.min(pc.width,Math.round(x1));y1=Math.min(pc.height,Math.round(y1));
  const w=x1-x0,h=y1-y0;if(w<6||h<6)return null;
  const ink=inkRatio(pc.getContext('2d'),x0,y0,w,h);if(ink<0.004)return null;          // empty cell
  if(kind==='tick')return {text:'1',conf:Math.min(1,0.6+ink*10)};
  const pad=24,c=document.createElement('canvas');c.width=w+2*pad;c.height=h+2*pad;const x=c.getContext('2d');x.fillStyle='#fff';x.fillRect(0,0,c.width,c.height);x.drawImage(pc,x0,y0,w,h,pad,pad,w,h);
  const wl={year:'0123456789.',num:'0123456789.',chk:'YPNAypna',verify:'YPNypn',rate:'12345'}[kind]||'';
  await tessWorker.setParameters({tessedit_pageseg_mode:kind==='text'?'6':'7',tessedit_char_whitelist:wl});
  const {data}=await tessWorker.recognize(c);const t=(data.text||'').trim();return t?{text:t,conf:(data.confidence||0)/100}:null;
}
/* plausibility: flags OCR numbers that are unlikely (e.g. 1151 faculty) so they are highlighted for checking */
function plaus(code,v){if(typeof v!=='number')return true;const f=FBY[code];if(!f)return true;
  if(f.sec==='A'&&!['A11'].includes(code))return v<=400;if(code==='A11')return v<=40;if(f.sec==='E')return code==='E04'?v<=10:v<=100000;
  if(f.unit==='₹ lakh')return v<=5000;return v<=500&&!(String(v).length>=3&&/(.)\1\1/.test(String(v)))}
async function mapOcrCells(words,pc,prog,label){
  const W=pc.width;
  const ws=words.map(w=>({t:w.text.trim(),c:w.confidence,x0:w.bbox.x0,x1:w.bbox.x1,y0:w.bbox.y0,y1:w.bbox.y1,cx:(w.bbox.x0+w.bbox.x1)/2,cy:(w.bbox.y0+w.bbox.y1)/2})).filter(w=>w.t);
  let anchors=ws.map(w=>({w,code:fixCode(w.t)})).filter(a=>a.code&&(FBY[a.code]||/^X0\d$/.test(a.code))&&a.w.x0<W*0.3).sort((a,b)=>a.w.cy-b.w.cy);
  const seen=new Set();anchors=anchors.filter(a=>!seen.has(a.code)&&seen.add(a.code));
  // header rows: the three year labels on one line in the right half; single-value headers
  const yrW=ws.filter(w=>w.cx>W*0.45&&YEARS.map(String).includes(w.t.replace(/[^0-9]/g,'')));
  const yearHdrs=[];yrW.forEach(w=>{const row=yrW.filter(v=>Math.abs(v.cy-w.cy)<(w.y1-w.y0));if(row.length>=YEARS.length&&!yearHdrs.some(h=>Math.abs(h.cy-w.cy)<(w.y1-w.y0)))
    yearHdrs.push({cy:w.cy,cols:YEARS.map(y=>row.find(v=>v.t.replace(/[^0-9]/g,'')===String(y))?.cx)})});
  const valHdrs=ws.filter(w=>w.cx>W*0.6&&/^(value|answer|tick|y\/p|1)/i.test(w.t));
  const hdrAbove=(list,y)=>list.filter(h=>h.cy<y).sort((a,b)=>b.cy-a.cy)[0];
  const rowH=median(anchors.slice(1).map((a,i)=>a.w.cy-anchors[i].w.cy).filter(d=>d>0&&d<W*0.06))||(W*0.03);
  for(let i=0;i<anchors.length;i++){
    const a=anchors[i],f=FBY[a.code];const kind=f?f.kind:'meta';
    const prevCy=i?anchors[i-1].w.cy:a.w.cy-rowH,nextCy=anchors[i+1]?anchors[i+1].w.cy:a.w.cy+(kind==='text'?rowH*3.5:rowH);
    const top=kind==='text'?a.w.y0-rowH*0.25:a.w.cy-Math.min(rowH,a.w.cy-prevCy)*0.42;
    const bot=kind==='text'?Math.min(nextCy-rowH*0.45,a.w.cy+rowH*4):a.w.cy+Math.min(rowH,nextCy-a.w.cy)*0.42;
    if(i%8===0)prog(`Reading answer boxes ${label} — ${Math.round(i/anchors.length*100)}%`);
    if(kind==='meta'){const r=await ocrCrop(pc,W*0.405,top,W*0.93,bot,'text');if(r)setMeta(a.code,r.text.replace(/\s+/g,' '));continue}
    if(kind==='year'){const h=hdrAbove(yearHdrs,a.w.cy);if(!h||h.cols.some(x=>x===undefined))continue;const gap=Math.abs(h.cols[1]-h.cols[0]);
      for(let j=0;j<YEARS.length;j++){const r=await ocrCrop(pc,h.cols[j]-gap*0.44,top,h.cols[j]+gap*0.44,bot,'year');if(r){const v=normVal(a.code,r.text);setVal(a.code+'_'+YEARS[j],v,plaus(a.code,v)?r.conf:Math.min(r.conf,0.3))}}
      continue}
    if(kind==='text'){const r=await ocrCrop(pc,W*0.34,top,W*0.93,bot,'text');if(r)setVal(a.code,r.text,Math.min(0.6,r.conf));continue}
    const vh=hdrAbove(valHdrs,a.w.cy);const cx=vh?vh.cx:W*0.85;const half=kind==='tick'?W*0.035:W*0.075;
    const r=await ocrCrop(pc,cx-half,top,cx+half,bot,kind);if(r){const v=normVal(a.code,r.text);setVal(a.code,v,plaus(a.code,v)?r.conf:Math.min(r.conf,0.3))}
  }
  await tessWorker.setParameters({tessedit_char_whitelist:''});
}
function renderReview(){
  const id=UP.meta.id;const d=id?deptByCode(id.code):null;const n=Object.keys(UP.values).length;
  const opts=INST.groups.map(g=>`<optgroup label="${esc(g)}">${DEPTS.filter(x=>x.group===g).map(x=>`<option value="${x.id}" ${d&&d.id===x.id?'selected':''}>${esc(x.name)}</option>`).join('')}</optgroup>`).join('');
  let x=`<div class="card"><h2>Check the extracted values</h2>
   <p class="small">Read by: <b>${esc([...new Set(UP.method)].join(', '))}</b> · <b>${n}</b> values found · Form ID: <b>${id?esc(id.source+' / '+id.code):'not detected — choose below'}</b>. Values with low recognition confidence are highlighted.</p>
   <div class="toolbar"><div><label for="upDept">Department</label><select id="upDept">${opts}</select></div>
   <div><label for="upSrc">Form type</label><select id="upSrc"><option value="HOD" ${id?.source!=='TEAM'?'selected':''}>HOD self-assessment</option><option value="TEAM" ${id?.source==='TEAM'?'selected':''}>Visiting-team assessment</option></select></div>
   <div><label for="upMerge">When the department already has data</label><select id="upMerge"><option value="fill">Fill only blank fields</option><option value="over">Overwrite with uploaded values</option></select></div></div>
   <div class="toolbar"><div><label for="upBy">Completed by</label><input id="upBy" value="${esc(UP.meta.X02||'')}"></div><div><label for="upDesig">Designation</label><input id="upDesig" value="${esc(UP.meta.X03||'')}"></div><div><label for="upTeam">Team no.</label><input id="upTeam" value="${esc((UP.meta.X05||'').replace(/[^0-9]/g,''))}"></div></div>
   <label class="small"><input type="checkbox" id="upOnly" checked style="width:auto"> Show only fields that have a value</label></div>`;
  if(UP.previews.length)x+=`<details class="noprint"><summary>Scanned pages (${UP.previews.length})</summary><div class="body grid g2">${UP.previews.map(p=>`<img class="upimg" src="${p}" alt="Uploaded page">`).join('')}</div></details>`;
  x+='<div class="card"><div class="tw"><table id="upTable"><thead><tr><th>Code</th><th>Field</th><th>Value</th></tr></thead><tbody>';
  for(const s of SCH.sections){x+=`<tr class="grp"><td colspan="3">${s.id}. ${esc(s.title)}</td></tr>`;
    FIELDS.filter(f=>f.sec===s.id).forEach(f=>{const ks=f.kind==='year'?YEARS.map(y=>f.code+'_'+y):[f.code];
      ks.forEach(k=>{const v=UP.values[k];const c=UP.conf[k];const low=v!==undefined&&c<0.75;
        x+=`<tr data-has="${v!==undefined?1:0}"><td class="code">${k}</td><td class="small">${esc(f.label)}</td><td>${f.kind==='text'?`<textarea data-up="${k}" class="${low?'low':''}">${esc(v??'')}</textarea>`:`<input data-up="${k}" value="${esc(v??'')}" class="${low?'low':''}" style="max-width:180px">`}</td></tr>`})})}
  x+='</tbody></table></div><div class="btns" style="margin-top:12px"><button class="btn" id="btnUpSave">✓ Save to department record</button><button class="btn alt" id="btnUpCancel">Discard</button><span class="small muted" id="upNote"></span></div></div>';
  $('#upReview').innerHTML=x;
  const filt=()=>$$('#upTable tbody tr[data-has]').forEach(tr=>tr.style.display=$('#upOnly').checked&&tr.dataset.has==='0'?'none':'');
  $('#upOnly').onchange=()=>{filt();$$('#upTable tr.grp').forEach(g=>g.style.display=$('#upOnly').checked?'none':'')};filt();$$('#upTable tr.grp').forEach(g=>g.style.display='none');
  $('#btnUpCancel').onclick=()=>{UP=null;$('#upReview').innerHTML=''};
  $('#btnUpSave').onclick=saveUpload;
  if(UP.xlsx)$('#upSrc').onchange=()=>{const src=$('#upSrc').value;UP.values=clone(UP.xlsx[src].v);UP.conf={};Object.keys(UP.values).forEach(k=>UP.conf[k]=1);
    UP.meta={...UP.meta,X02:'',X03:'',X05:'',...UP.xlsx[src].meta,id:{source:src,code:UP.meta.id.code}};const dsel=$('#upDept').value;renderReview();$('#upDept').value=dsel};
  window.scrollTo(0,$('#upReview').offsetTop-10);
}
async function saveUpload(){
  const deptId=$('#upDept').value,src=$('#upSrc').value,mode=$('#upMerge').value;
  const old=getEntry(deptId,src);const e=old?clone(old):{id:entryId(deptId,src),deptId,dept:deptById(deptId).name,source:src,v:{},files:[]};
  let n=0;$$('[data-up]').forEach(i=>{const k=i.dataset.up;const v=normVal(k,i.value);if(v===null)return;if(mode==='fill'&&e.v[k]!==undefined&&e.v[k]!=='')return;e.v[k]=v;n++});
  e.by=$('#upBy').value.trim()||e.by||'Uploaded form';e.desig=$('#upDesig').value.trim()||e.desig||'';e.teamNo=$('#upTeam').value||e.teamNo||'';e.date=e.date||new Date().toISOString().slice(0,10);
  const btn=$('#btnUpSave');btn.disabled=true;btn.textContent='Saving…';
  try{
    if(S.mode==='live'){for(const f of UP.files){$('#upNote').textContent='Storing '+f.name+' in Google Drive…';const r=await uploadEvidence(f,deptId,src);if(r)e.files=[...(e.files||[]),r]}}
    await saveEntryObj(e);toast(`${n} values saved to ${deptById(deptId).name} (${srcLabel(src)}) ✓`,4000);UP=null;$('#upReview').innerHTML='';refreshAll();
  }catch(err){toast('Save failed: '+err.message,5000)}finally{btn.disabled=false;btn.textContent='✓ Save to department record'}
}

/* ------------------------------ visits ------------------------------ */
function loadVisitForm(){const v=getVisit($('#vDept').value)||{};$('#vTeam').value=v.teamNo||'';$('#vDate').value=v.visitDate||'';$('#vTime').value=v.visitTime||'';$('#vHod').value=v.hod||'';$('#vStatus').value=v.status||'0';$('#vNotes').value=v.notes||'';showTeamInfo()}
function showTeamInfo(){const t=S.cfg.teams.find(x=>String(x.no)===$('#vTeam').value);$('#vTeamInfo').textContent=t?`Team ${t.no}: Chairperson ${t.chair||'—'} · Convenor ${t.convenor||'—'} · Members ${t.members||'—'}`:''}
async function saveVisit(){
  const deptId=$('#vDept').value;const d=deptById(deptId);
  const v={id:deptId,deptId,dept:d.name,teamNo:$('#vTeam').value,visitDate:$('#vDate').value,visitTime:$('#vTime').value,hod:$('#vHod').value.trim(),status:$('#vStatus').value,notes:$('#vNotes').value.trim(),updatedAt:new Date().toISOString()};
  if(v.visitDate&&(v.visitDate<INST.visitWindow[0]||v.visitDate>INST.visitWindow[1]))toast('Note: this date is outside the visit window.',4000);
  const t=S.cfg.teams.find(x=>String(x.no)===v.teamNo);
  try{await persist('visit',v,{department:d.name,code:d.code,teamNo:v.teamNo,chairperson:t?.chair||'',convenor:t?.convenor||'',visitDate:v.visitDate,visitTime:v.visitTime,hod:v.hod,status:STATUS[Number(v.status)],notes:v.notes});toast('Visit saved ✓');refreshAll()}catch(e){toast('Save failed: '+e.message,5000)}
}
function renderVisits(){
  $('#visitIntro').textContent=`Team heads record the date agreed with each HOD and update the status. Visit window: ${fmtDate(INST.visitWindow[0])} – ${fmtDate(INST.visitWindow[1])}; reports due ${fmtDate(INST.reportDue)}.`;
  $('#vDate').min=INST.visitWindow[0];$('#vDate').max=INST.visitWindow[1];
  const rows=DEPTS.map(d=>({d,v:getVisit(d.id)})).sort((a,b)=>(a.v?.teamNo||'9').localeCompare(b.v?.teamNo||'9')||(a.v?.visitDate||'z').localeCompare(b.v?.visitDate||'z'));
  $('#visitTable').innerHTML=`<table><thead><tr><th>Department</th><th>Group</th><th>Team</th><th>Date</th><th>HOD / contact</th><th>Status</th><th>HOD</th><th>Team</th><th>Notes</th></tr></thead><tbody>${rows.map(({d,v})=>{const st=Number(v?.status)||0;return `<tr><td><a href="#" data-visit="${d.id}">${esc(d.name)}</a></td><td class="small muted">${esc(d.group)}</td><td>${v?.teamNo?'Team '+esc(v.teamNo):'—'}</td><td>${v?.visitDate?fmtDate(v.visitDate):'—'} ${esc(v?.visitTime||'')}</td><td>${esc(v?.hod||'')}</td><td class="st-${st}"><b>${STATUS[st]}</b></td><td>${getEntry(d.id,'HOD')?'✓':''}</td><td>${getEntry(d.id,'TEAM')?'✓':''}</td><td class="small">${esc(v?.notes||'')}</td></tr>`}).join('')}</tbody></table>`;
}

/* ------------------------------ compare ------------------------------ */
function renderCompare(){
  const d=deptById($('#cmpDept').value);const h=getEntry(d.id,'HOD'),t=getEntry(d.id,'TEAM');
  if(!h||!t){$('#cmpBody').innerHTML=`<div class="note">Both entries are needed. HOD: <b>${h?'saved':'not yet'}</b> · Team: <b>${t?'saved':'not yet'}</b>.</div>`;return}
  const sh=score(h,d),st=score(t,d);let flags=0;
  const flag=(a,b)=>{if(a===null||b===null)return false;const m=Math.max(Math.abs(a),Math.abs(b));return m>0&&Math.abs(a-b)>=2&&Math.abs(a-b)/m>0.2};
  const row=(c,l,a,b)=>{const f=flag(a,b);if(f)flags++;return `<tr><td class="code">${c}</td><td>${esc(l)}</td><td class="n">${fmt(a,1)}</td><td class="n">${fmt(b,1)}</td><td class="n">${a!==null&&b!==null?fmt(b-a,1):'—'}</td><td>${f?'<span class="flag">⚑</span>':''}</td></tr>`};
  const body=FIELDS.filter(f=>f.kind==='year'||f.kind==='num').map(f=>row(f.code,f.label,fval(h,f.code),fval(t,f.code))).join('');
  const dom=DOMS.map(D=>`<tr><td>${esc(D.l)}</td><td class="n">${fmt(sh.dom[D.k],1)}</td><td class="n">${fmt(st.dom[D.k],1)}</td><td class="n">${sh.dom[D.k]!==null&&st.dom[D.k]!==null?fmt(st.dom[D.k]-sh.dom[D.k],1):'—'}</td></tr>`).join('');
  $('#cmpBody').innerHTML=`<div class="kpis"><div class="kpi"><b>${fmt(sh.index,1)} ${bandHtml(sh.band)}</b><span>HOD index</span></div><div class="kpi"><b>${fmt(st.index,1)} ${bandHtml(st.band)}</b><span>Team index</span></div><div class="kpi"><b>${fmt(st.index-sh.index,1)}</b><span>Team − HOD</span></div><div class="kpi"><b class="${flags?'flag':''}">${flags}</b><span>Items flagged</span></div></div>
   <div class="grid g2"><div class="card"><h2>Indicators (3-year totals)</h2><div class="tw"><table><thead><tr><th>Code</th><th>Item</th><th class="n">HOD</th><th class="n">Team</th><th class="n">Δ</th><th></th></tr></thead><tbody>${body}</tbody></table></div></div>
   <div class="card"><h2>Domain scores</h2><table><thead><tr><th>Domain</th><th class="n">HOD</th><th class="n">Team</th><th class="n">Δ</th></tr></thead><tbody>${dom}</tbody></table></div></div>`;
}

/* ------------------------------ REPORTS ------------------------------ */
function rHead(title,sub){return `<div class="rhead"><img src="${esc(logoSrc())}" alt="" onerror="this.style.display='none'"><div><div class="t1">${esc(instName())}</div><div class="t2">${esc(INST.parent)}</div><div class="t2">${esc(INST.office)} · ${esc(INST.committee)}</div></div></div><h1 style="font-size:1.35rem">${esc(title)}</h1><p class="muted small">${esc(sub)} · Generated ${new Date().toLocaleDateString('en-IN',{day:'numeric',month:'long',year:'numeric'})}</p>`}
function topBottom(s){const ds=DOMS.filter(D=>D.k!=='rate'&&(num(S.cfg.weights[D.k])||0)>0).map(D=>({D,v:s.dom[D.k]})).sort((a,b)=>b.v-a.v);return {top:ds.slice(0,3),bot:ds.slice(-3).reverse()}}
function deptReportHtml(d,basis,withPB){
  const h=getEntry(d.id,'HOD'),t=getEntry(d.id,'TEAM'),v=getVisit(d.id);const b=basisEntry(d.id,basis==='hod'?'hod':'team');
  const s=b?score(b.e,d):null;const team=v&&S.cfg.teams.find(x=>String(x.no)===String(v.teamNo));const all=deptRows(basis==='hod'?'hod':'team').filter(r=>r.s);
  const cid='rr_'+d.id;
  let x=`<div class="rpage${withPB?' pb':''}">${rHead('Department Research Assessment Report — '+d.name,`${INST.exercise} · ${d.group}`)}`;
  x+=`<table class="small"><tbody><tr><th>Department</th><td>${esc(d.name)} (${d.code})</td><th>Visit</th><td>${v?.visitDate?fmtDate(v.visitDate):'—'} · ${v?STATUS[Number(v.status)||0]:'Not scheduled'}</td></tr>
     <tr><th>Visiting team</th><td>${team?`Team ${team.no} — Chair: ${esc(team.chair||'—')}; Convenor: ${esc(team.convenor||'—')}`:'—'}</td><th>Data basis</th><td>${b?srcLabel(b.src)+' entry':'No entry'} · data ${s?s.complete:0}% complete</td></tr></tbody></table>`;
  if(!s){x+='<div class="note">No assessment data has been recorded for this department yet.</div></div>';return {html:x,after:()=>{}}}
  const tb=topBottom(s);
  x+=`<h2>1. Summary</h2><div class="kpis"><div class="kpi"><b>${fmt(s.index,1)} ${bandHtml(s.band)}</b><span>R&amp;D Index (${srcLabel(b.src)}) · ${esc(s.band.label)}</span></div>
     <div class="kpi"><b>${h?fmt(score(h,d).index,1):'—'} / ${t?fmt(score(t,d).index,1):'—'}</b><span>HOD / Team index</span></div><div class="kpi"><b>${fmt(facOf(b.e,d))}</b><span>Faculty</span></div><div class="kpi"><b>${fmt(fval(b.e,'D01'))}</b><span>Indexed papers 2024–26</span></div></div>
     <p><b>Relative strengths:</b> ${tb.top.map(x=>`${esc(x.D.l)} (${fmt(x.v)})`).join('; ')}.<br><b>Priority areas for support:</b> ${tb.bot.map(x=>`${esc(x.D.l)} (${fmt(x.v)})`).join('; ')}.</p>
     <div class="grid g2"><div class="chartbox"><canvas id="${cid}"></canvas></div><div><table class="small"><thead><tr><th>Domain</th><th class="n">Weight</th><th class="n">Score</th></tr></thead><tbody>${DOMS.map(D=>`<tr><td>${esc(D.l)}</td><td class="n">${fmt(S.cfg.weights[D.k])}</td><td class="n" style="${heatStyle(s.dom[D.k])}">${fmt(s.dom[D.k])}</td></tr>`).join('')}</tbody></table></div></div>`;
  x+=`<h2>2. Advanced metrics</h2>${advTable(all,{s,d})}`;
  x+=`<h2>3. Research activity, 2024–2026</h2>`+yearTable(b.e,t,h,true).replace('<div class="card"><h2>Year-wise indicators</h2>','<div>');
  x+=`<h2>4. Capacity, governance and evidence</h2>`+snapChk(t,h).replace(/class="card"/g,'class=""');
  x+=`<h2>5. SWOT and plan</h2>`+swotBlocks(t,h).replace(/class="card"/g,'class=""');
  x+=`<h2>6. Support and institutional provisions</h2>`+supportBlock(t,h).replace('class="card"','class=""');
  x+=`<h2>7. Committee recommendations</h2><ol>${tb.bot.map(z=>`<li><b>${esc(z.D.l)}:</b> ${esc(DOMAIN_ACTION[z.D.k])}</li>`).join('')}${lines(t?.v?.L07).map(r=>`<li>${esc(r)}</li>`).join('')}</ol>`;
  x+=`<div class="sig"><div>Chairperson, visiting team</div><div>Convenor, visiting team</div><div>Member</div><div>Member</div><div>Head of Department (acknowledged)</div></div></div>`;
  return {html:x,after:()=>{radar(cid,h?score(h,d):null,t?score(t,d):null,true)}};
}
function teamReportHtml(no,basis){
  const team=S.cfg.teams.find(x=>String(x.no)===String(no));const ds=DEPTS.filter(d=>String(getVisit(d.id)?.teamNo||'')===String(no));
  let x=`<div class="rpage">${rHead(`Visiting Team ${no} — Consolidated Report`,INST.exercise)}<p><b>Chairperson:</b> ${esc(team?.chair||'—')} · <b>Convenor:</b> ${esc(team?.convenor||'—')} · <b>Members:</b> ${esc(team?.members||'—')}</p>`;
  if(!ds.length){x+='<div class="note">No departments are allotted to this team yet. Allot them in the Visit schedule.</div></div>';return {html:x,after:()=>{}}}
  const rows=ds.map(d=>{const b=basisEntry(d.id,basis==='hod'?'hod':'team');return {d,b,s:b?score(b.e,d):null,v:getVisit(d.id)}});
  x+=`<h2>Summary of departments visited</h2><table class="small"><thead><tr><th>Department</th><th>Visit</th><th>Status</th><th class="n">Index</th><th>Band</th><th>Strongest domain</th><th>Weakest domain</th></tr></thead><tbody>${rows.map(r=>{const tb=r.s?topBottom(r.s):null;return `<tr><td>${esc(r.d.name)}</td><td>${r.v?.visitDate?fmtDate(r.v.visitDate):'—'}</td><td>${STATUS[Number(r.v?.status)||0]}</td><td class="n">${r.s?fmt(r.s.index,1):'—'}</td><td>${r.s?bandHtml(r.s.band):''}</td><td>${tb?esc(tb.top[0].D.l):''}</td><td>${tb?esc(tb.bot[0].D.l):''}</td></tr>`}).join('')}</tbody></table>`;
  x+=`<div class="sig"><div>Chairperson</div><div>Convenor</div><div>Member</div><div>Member</div></div></div>`;
  const parts=rows.map(r=>deptReportHtml(r.d,basis,true));
  return {html:x+parts.map(p=>p.html).join(''),after:()=>parts.forEach(p=>p.after())};
}
function instReportHtml(basis){
  const rows=deptRows(basis==='hod'?'hod':'team');const sc=rows.filter(r=>r.s);const srt=sc.slice().sort((a,b)=>b.s.index-a.s.index);
  const sumK=c=>sc.reduce((s,r)=>s+(fval(r.b.e,c)||0),0);const fac=sc.reduce((s,r)=>s+(facOf(r.b.e,r.d)||0),0);
  const bandN=SCH.bands.map(b=>({b,n:sc.filter(r=>r.s.band.code===b[1]).length}));
  const domAvg=DOMS.filter(D=>D.k!=='rate'&&(num(S.cfg.weights[D.k])||0)>0).map(D=>({D,v:mean(sc.map(r=>r.s.dom[D.k]))})).sort((a,b)=>(a.v??0)-(b.v??0));
  const sup=supportCounts(rows.map(r=>r.d.id));
  const terms=thrustTerms(rows.map(r=>r.d));
  let x=`<div class="rpage">${rHead('Institutional Research & Development Assessment — Executive Report',`${INST.exercise} · ${INST.reference}`)}`;
  x+=`<h2>1. At a glance</h2><div class="kpis"><div class="kpi"><b>${sc.length} / ${DEPTS.length}</b><span>Departments assessed</span></div><div class="kpi"><b>${fmt(fac)}</b><span>Faculty in assessed departments</span></div><div class="kpi"><b>${sc.length?fmt(mean(sc.map(r=>r.s.index)),1):'—'}</b><span>Mean R&amp;D Index</span></div><div class="kpi"><b>${fmt(sumK('D01'))}</b><span>Indexed papers 2024–26</span></div><div class="kpi"><b>${fmt(sumK('D02'))}</b><span>Q1 papers</span></div><div class="kpi"><b>₹${fmt(sumK('C02')+sumK('C03')+sumK('C04'),1)} L</b><span>External funding</span></div><div class="kpi"><b>${fmt(sumK('G01')+sumK('G02'))}</b><span>Patents filed + granted</span></div><div class="kpi"><b>${fmt(sumK('G04'))}</b><span>Copyrights</span></div></div>`;
  x+=`<p><b>Distribution by band:</b> ${bandN.map(z=>`${z.b[1]} ${z.b[2]}: <b>${z.n}</b>`).join(' · ')}.</p>`;
  x+=`<h2>2. Department ranking</h2><div class="chartbox tall" style="height:${Math.max(220,srt.length*22+50)}px"><canvas id="ri_idx"></canvas></div>`;
  x+=`<table class="small"><thead><tr><th>#</th><th>Department</th><th>Group</th><th>Src</th><th class="n">Index</th><th>Band</th>${DOMS.filter(D=>D.k!=='rate').map(D=>`<th class="n">${shortDom(D)}</th>`).join('')}</tr></thead><tbody>${srt.map((r,i)=>`<tr><td>${i+1}</td><td>${esc(r.d.name)}</td><td class="small">${esc(r.d.group.split(' — ')[0])}</td><td>${srcLabel(r.b.src)}</td><td class="n"><b>${fmt(r.s.index,1)}</b></td><td>${bandHtml(r.s.band)}</td>${DOMS.filter(D=>D.k!=='rate').map(D=>`<td class="n" style="${heatStyle(r.s.dom[D.k])}">${fmt(r.s.dom[D.k])}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
  x+=`<h2 class="pb">3. Institute profile and advanced metrics</h2><div class="grid g2"><div class="chartbox"><canvas id="ri_dom"></canvas></div><div class="chartbox"><canvas id="ri_grp"></canvas></div></div>${advTable(sc,null)}`;
  x+=`<h2>4. Cross-cutting findings</h2><p><b>Weakest domains institute-wide</b>, with the action the committee proposes:</p><ol>${domAvg.slice(0,4).map(z=>`<li><b>${esc(z.D.l)}</b> (mean ${fmt(z.v)}): ${esc(DOMAIN_ACTION[z.D.k])}</li>`).join('')}</ol>
     <p><b>Strongest domains:</b> ${domAvg.slice(-3).reverse().map(z=>`${esc(z.D.l)} (${fmt(z.v)})`).join('; ')}.</p>`;
  x+=`<h2>5. Emerging thrust areas</h2><p class="small muted">The most frequent terms in the priority areas faculty stated (mapping sheet) and the thrust areas proposed in the assessments. These are candidates for institutional research clusters.</p><div class="chips">${terms.map(t=>`<span class="chip">${esc(t[0])} · ${t[1]}</span>`).join('')}</div>`;
  x+=`<h2>6. Support demand and institutional channels</h2>${sup.length?`<table class="small"><thead><tr><th>Support</th><th class="n">Departments</th><th>Channel</th><th>Provision</th></tr></thead><tbody>${sup.map(s=>`<tr><td>${esc(s.l)}</td><td class="n">${s.n}</td><td>${esc(s.channel)}</td><td>${esc(S.cfg.provisions[s.code]?.text||'—')}</td></tr>`).join('')}</tbody></table>`:'<p class="muted">No support requests recorded yet.</p>'}`;
  x+=`<h2>7. Consolidated SWOT (visiting-team entries)</h2>${swotDigest(rows)}`;
  x+=`<h2>8. Method</h2><p class="small">R&amp;D Index = weighted mean of ${DOMS.filter(D=>(num(S.cfg.weights[D.k])||0)>0).length} domain scores. Each domain score is the mean of its metric scores, where metric score = min(100, value ÷ target × 100). Per-faculty metrics use the faculty in position. Bands: ${SCH.bands.map(b=>`${b[1]} ≥ ${b[0]}`).join(', ')}. Data are self-reported by HODs and verified by visiting teams. The index is meant to direct support, not to rank departments for reward.</p>`;
  x+=`<div class="sig"><div>Convener, R&amp;D Committee</div><div>Vice-Principal</div><div>Principal &amp; Dean</div></div></div>`;
  return {html:x,after:()=>{
    chart('ri_idx',{type:'bar',data:{labels:srt.map(r=>r.d.name),datasets:[{data:srt.map(r=>r.s.index),backgroundColor:srt.map(r=>r.s.band.color),maxBarThickness:16}]},options:baseOpts({indexAxis:'y',plugins:{legend:{display:false}},scales:{x:{min:0,max:100},y:{ticks:{autoSkip:false,font:{size:10}}}}},true)});
    const dA=DOMS.filter(D=>D.k!=='rate').map(D=>({D,v:mean(sc.map(r=>r.s.dom[D.k]))}));
    chart('ri_dom',{type:'radar',data:{labels:dA.map(z=>shortDom(z.D)),datasets:[{label:'Institute mean',data:dA.map(z=>z.v??0),borderColor:'#0E5F73',backgroundColor:'#0E5F7333'}]},options:{responsive:true,maintainAspectRatio:false,scales:{r:{min:0,max:100,ticks:{backdropColor:'transparent'}}}}});
    const g=INST.groups.map(gr=>({gr,v:mean(sc.filter(r=>r.d.group===gr).map(r=>r.s.index))}));
    chart('ri_grp',{type:'bar',data:{labels:g.map(z=>z.gr.replace(' — ','\n')),datasets:[{label:'Mean index',data:g.map(z=>z.v??0),backgroundColor:'#3E8597',maxBarThickness:24}]},options:baseOpts({plugins:{legend:{display:false}},scales:{y:{min:0,max:100},x:{ticks:{font:{size:9}}}}},true)});
  }};
}
const STOP=new Set('and of the in for with to a an on at by from as or its their into using based study studies research clinical management assessment disorders disorder patients patient among role care evaluation analysis outcomes related its etc'.split(' '));
function thrustTerms(ds){const c={};const add=t=>String(t||'').toLowerCase().replace(/[^a-z\s-]/g,' ').split(/\s+/).filter(w=>w.length>3&&!STOP.has(w)).forEach(w=>c[w]=(c[w]||0)+1);
  ds.forEach(d=>{d.areas.forEach(add);d.idAreas.forEach(add);['HOD','TEAM'].forEach(s=>add(getEntry(d.id,s)?.v?.L05))});
  return Object.entries(c).sort((a,b)=>b[1]-a[1]).slice(0,30)}
function swotDigest(rows){const pick=(c)=>rows.flatMap(r=>{const e=getEntry(r.d.id,'TEAM')||getEntry(r.d.id,'HOD');return lines(e?.v?.[c]).map(l=>`${l} — <i>${esc(r.d.code)}</i>`)});
  const blk=(c,k,l)=>{const it=pick(c);return `<div class="s${k}"><h4>${l} (${it.length})</h4>${it.length?`<ul class="small">${it.slice(0,25).map(z=>`<li>${z.replace(/^(.*) — /,(m,a)=>esc(a)+' — ')}</li>`).join('')}</ul>${it.length>25?`<p class="small muted">+${it.length-25} more in the Excel export</p>`:''}`:'<span class="muted small">—</span>'}</div>`};
  return `<div class="swot">${blk('L01','S','Strengths')}${blk('L02','W','Weaknesses')}${blk('L03','O','Opportunities')}${blk('L04','T','Threats')}</div>`}
function generateReport(){
  const type=$('#rType').value,basis=$('#rBasis').value;let r;
  if(type==='dept')r=deptReportHtml(deptById($('#rDept').value),basis,false);else if(type==='team')r=teamReportHtml($('#rTeam').value,basis);else r=instReportHtml(basis);
  $('#reportView').innerHTML=r.html;setTimeout(r.after,30);
}
function syncReportUi(){const t=$('#rType').value;$('#rDeptBox').classList.toggle('hide',t!=='dept');$('#rTeamBox').classList.toggle('hide',t!=='team')}

/* ------------------------------ forms tab ------------------------------ */
function formPath(kind,src,code){return kind==='docx'?`forms/word/${src}/YMCRD_${src}_${code}.docx`:`forms/pdf/${src}/YMCRD_${src}_${code}.pdf`}
function renderForms(){
  $('#bulkLinks').innerHTML=[
    ['forms/YMCRD_Forms_Word_All.zip','All Word forms (.zip)','HOD and team forms for every department'],
    ['forms/YMCRD_Forms_PDF_All.zip','All PDF forms (.zip)','Fillable and printable versions'],
    ['excel/YMC_RD_Master_Workbook.xlsx','Master Excel workbook (common file)','One sheet per department, HOD and team columns, live metrics, index, dashboard. Can be uploaded here to import every department'],
    ['excel/YMCRD_Department_Excel_All.zip','All department Excel files (.zip)','One file per department, same layout as the master sheets'],
    [formPath('docx','HOD','BLANK'),'Blank HOD form (Word)','Department name written in by hand'],
    [formPath('pdf','TEAM','BLANK'),'Blank team form (PDF)','For any department not listed'],
    ['google-apps-script/Code.gs','Google Apps Script backend','For the IT team / admin']
  ].map(([h,t,s])=>`<a class="card" style="margin:0;text-decoration:none" href="${h}" download><b>⬇ ${esc(t)}</b><br><span class="small muted">${esc(s)}</span></a>`).join('');
  const q=($('#formFilter').value||'').toLowerCase();
  $('#formTable').innerHTML=`<table><thead><tr><th>Department</th><th>Group</th><th>HOD self-assessment</th><th>Visiting-team assessment</th><th>Excel (HOD + team)</th></tr></thead><tbody>${DEPTS.filter(d=>d.name.toLowerCase().includes(q)).map(d=>`<tr><td>${esc(d.name)} <span class="muted small">(${d.code})</span></td><td class="small muted">${esc(d.group)}</td><td><a href="${formPath('docx','HOD',d.code)}" download>Word</a> · <a href="${formPath('pdf','HOD',d.code)}" target="_blank" rel="noopener">PDF</a></td><td><a href="${formPath('docx','TEAM',d.code)}" download>Word</a> · <a href="${formPath('pdf','TEAM',d.code)}" target="_blank" rel="noopener">PDF</a></td><td><a href="excel/departments/YMCRD_${d.code}.xlsx" download>Excel</a></td></tr>`).join('')}</tbody></table>`;
}

/* ------------------------------ settings ------------------------------ */
function renderSettings(){
  $('#cfgUrl').value=backendUrl();$('#cfgCode').value=accessCode();
  const w=S.cfg.weights;const sum=DOMS.reduce((s,D)=>s+(num(w[D.k])||0),0)||1;
  $('#wTable').innerHTML=`<thead><tr><th>Domain</th><th class="n">Weight</th><th class="n">Share</th><th class="n">Metrics</th></tr></thead><tbody>${DOMS.map(D=>`<tr><td>${esc(D.l)}</td><td class="n"><input type="number" min="0" step="1" data-w="${D.k}" value="${num(w[D.k])??0}" style="width:70px"></td><td class="n" data-share="${D.k}">${Math.round((num(w[D.k])||0)/sum*100)}%</td><td class="n">${METS.filter(m=>m.domain===D.k).length}</td></tr>`).join('')}</tbody>`;
  $('#gTable').innerHTML=`<thead><tr><th>Group</th><th class="n">Factor</th></tr></thead><tbody>${INST.groups.map(g=>`<tr><td>${esc(g)}</td><td class="n"><input type="number" min="0.1" step="0.05" data-g="${esc(g)}" value="${S.cfg.groupFactor[g]??1}" style="width:80px"></td></tr>`).join('')}</tbody>`;
  $('#mTable').innerHTML=`<thead><tr><th>ID</th><th>Domain</th><th>Metric</th><th>Formula</th><th class="n">Target</th><th>Unit</th></tr></thead><tbody>${METS.map(m=>`<tr><td class="code">${m.id}</td><td class="small">${esc(DOMS.find(D=>D.k===m.domain).l)}</td><td>${esc(m.l)}</td><td class="small muted">${esc(metricFormulaText(m))}</td><td class="n"><input type="number" min="0.01" step="any" data-tg="${m.id}" value="${S.cfg.targets[m.id]??m.target}" style="width:80px"></td><td class="small">${esc(m.unit)}</td></tr>`).join('')}</tbody>`;
  $('#teamTable').innerHTML=`<thead><tr><th>Team</th><th>Chairperson</th><th>Convenor</th><th>Members</th></tr></thead><tbody>${S.cfg.teams.map((t,i)=>`<tr><td>Team ${t.no}</td><td><input data-team="${i}|chair" value="${esc(t.chair)}"></td><td><input data-team="${i}|convenor" value="${esc(t.convenor)}"></td><td><input data-team="${i}|members" value="${esc(t.members)}" placeholder="Comma-separated"></td></tr>`).join('')}</tbody>`;
  $('#supTable').innerHTML=`<thead><tr><th>Code</th><th>Support</th><th>Channel</th><th>Provision / rule / how to apply</th></tr></thead><tbody>${SCH.support.map(s=>{const p=S.cfg.provisions[s.code]||{};return `<tr><td class="code">${s.code}</td><td>${esc(s.l)}</td><td><input data-pc="${s.code}" value="${esc(p.channel||s.channel)}"></td><td><input data-pt="${s.code}" value="${esc(p.text||'')}" placeholder="e.g., YDU circular no. …, dated …"></td></tr>`}).join('')}</tbody>`;
  $('#bName').value=S.cfg.brand.name||'';$('#bLogo').value=S.cfg.brand.logo||'';
  const dis=S.role!=='admin';$$('#t-method [data-w],#t-method [data-g],#t-method [data-tg],#t-method [data-team],#t-method [data-pc],#t-method [data-pt],#bName,#bLogo').forEach(i=>i.disabled=dis);$('#btnSaveCfg').disabled=dis;$('#btnResetCfg').disabled=dis;
  $('#methodText').innerHTML=`<h2>How the scores are calculated</h2>
   <ol><li><b>Metric value.</b> ${METS.length} metrics are calculated from the coded fields. Their types are per-faculty rates, ratios such as % of indexed papers in Q1, direct bibliometric values such as h-index and FWCI, and checklist or rating percentages.</li>
   <li><b>Metric score</b> = min(100, value ÷ target × 100). For per-faculty metrics, the target is multiplied by the department group's factor.</li>
   <li><b>Domain score</b> = mean of the domain's metric scores. A ratio with no denominator (for example, no grant applications) or an unreported bibliometric value is left out of the mean. A domain with no data at all scores 0, except the panel rating, which is then left out.</li>
   <li><b>R&amp;D Index</b> = Σ(weight × domain score) ÷ Σ weights, on a 0–100 scale. <b>Bands:</b> ${SCH.bands.map(b=>`${b[1]} ≥ ${b[0]} (${b[2]})`).join(' · ')}.</li></ol>
   <div class="note small"><b>Basis.</b> These are draft weights for the RDC to ratify. The domains cover the Director R&amp;D's 18 interaction points (03.09.2026) and the information heads in the Principal's notice (19.11.2026). They are also aligned with the research parameters used by NIRF (publications, quality, IPR, projects and professional practice), NAAC Criterion III (research, innovations and extension) and international research-assessment practice. The international practice behind this design: responsible metrics in the spirit of DORA and the Leiden Manifesto, field-normalised citation impact (FWCI), and output, income and engagement normalised per faculty. The index is meant to <i>direct support</i>, not to reward or penalise, and should be read together with the qualitative SWOT.</div>
   <p class="small muted"><b>To adapt for another institution:</b> edit <code>config/institution.json</code> (name, departments, groups, dates) and, if needed, <code>tools/schema.py</code> (fields, metrics), then run the build scripts in <code>tools/</code>. These regenerate the forms and the Excel workbook so they stay consistent with the website.</p>`;
}
function metricFormulaText(m){const t=a=>a.map(([c,w])=>(w===1?'':w+'×')+c).join(' + ');
  if(m.type==='perFac')return `(${t(m.num)}) ÷ faculty (A01)`;if(m.type==='ratio')return m.id==='M06'?'E01 ÷ D01':`(${t(m.num)}) ÷ (${t(m.den)}) × 100`;if(m.type==='direct')return m.code;if(m.type==='chk')return 'J01–J16: Y=1, P=0.5, N=0 (NA excluded)';return 'mean(K01–K08) ÷ 5 × 100'}
function readCfgFromUi(){const c=clone(S.cfg);
  $$('[data-w]').forEach(i=>c.weights[i.dataset.w]=Math.max(0,num(i.value)||0));$$('[data-g]').forEach(i=>c.groupFactor[i.dataset.g]=Math.max(0.1,num(i.value)||1));
  $$('[data-tg]').forEach(i=>c.targets[i.dataset.tg]=Math.max(0.01,num(i.value)||1));$$('[data-team]').forEach(i=>{const [ix,f]=i.dataset.team.split('|');c.teams[ix][f]=i.value.trim()});
  SCH.support.forEach(s=>c.provisions[s.code]={channel:$(`[data-pc="${s.code}"]`).value.trim(),text:$(`[data-pt="${s.code}"]`).value.trim()});
  c.brand={name:$('#bName').value.trim(),logo:$('#bLogo').value.trim()};return c}

/* ------------------------------ export ------------------------------ */
function exportExcel(){
  const wb=XLSX.utils.book_new();const now=new Date();const basis=$('#dashBasis').value;
  const sum=DEPTS.map(d=>{const h=getEntry(d.id,'HOD'),t=getEntry(d.id,'TEAM'),v=getVisit(d.id);const sh=score(h,d),st=score(t,d);const b=basisEntry(d.id,basis);const sb=b?score(b.e,d):null;
    const r={Code:d.code,Department:d.name,Group:d.group,'Faculty (mapping sheet)':d.faculty,'Priority stated':d.priorityStated,'Team no.':v?.teamNo||'','Visit date':v?.visitDate||'','Visit status':STATUS[Number(v?.status)||0],
      'HOD index':sh?sh.index:'','HOD band':sh?sh.band.code:'','Team index':st?st.index:'','Team band':st?st.band.code:'','Basis':b?srcLabel(b.src):'','Index (basis)':sb?sb.index:'','Band (basis)':sb?sb.band.code:''};
    DOMS.forEach(D=>r['Domain: '+D.l]=sb&&sb.dom[D.k]!==null?Math.round(sb.dom[D.k]*10)/10:'');METS.forEach(m=>r[m.id+' '+m.l]=sb&&sb.mv[m.id]!==null?Math.round(sb.mv[m.id]*100)/100:'');r['Data complete %']=sb?sb.complete:'';return r});
  const readme=[[`${instName()} — ${INST.committee}: ${INST.exercise}`],['Generated',now.toLocaleString('en-IN')],['Source',S.mode==='live'?'Shared Google Sheet':'This browser (local mode)'],['Index basis',$('#dashBasis').selectedOptions[0].text],[],
    ['Sheets'],['Summary','One row per department: index, band, domain scores, metric values'],['Entries_HOD / Entries_TEAM','Every coded field (A01…N10, yearly fields as CODE_YEAR)'],['Field_Dictionary','Codes, labels and units'],['SWOT','SWOT, thrust areas, SDGs, recommendations'],['Visits','Schedule and status'],['Baseline_Mapping','From the YMC priority-mapping sheet (no names)'],['Weights_Targets','Settings used for this export']];
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(readme),'README');
  XLSX.utils.book_append_sheet(wb,sheetFrom(sum),'Summary');
  ['HOD','TEAM'].forEach(src=>{const rows=S.entries.filter(e=>e.source===src).map(flatEntry);XLSX.utils.book_append_sheet(wb,sheetFrom(rows.length?rows:[{note:'No '+src+' entries yet'}]),'Entries_'+src)});
  XLSX.utils.book_append_sheet(wb,sheetFrom(FIELDS.map(f=>({Code:f.code,Section:f.sec,Field:f.label,Type:f.kind,Unit:f.unit||'',Forms:f.forms.join('/')}))),'Field_Dictionary');
  XLSX.utils.book_append_sheet(wb,sheetFrom(S.entries.map(e=>({Department:e.dept,Source:srcLabel(e.source),Strengths:e.v.L01||'',Weaknesses:e.v.L02||'',Opportunities:e.v.L03||'',Threats:e.v.L04||'','Thrust areas':e.v.L05||'',SDGs:e.v.L06||'',Recommendations:e.v.L07||'','Support requested':SCH.support.filter(s=>e.v[s.code]).map(s=>s.l).join('; '),'Support notes':e.v.L08||''})).concat(S.entries.length?[]:[{note:'No entries yet'}])),'SWOT');
  XLSX.utils.book_append_sheet(wb,sheetFrom(DEPTS.map(d=>{const v=getVisit(d.id)||{};const t=S.cfg.teams.find(x=>String(x.no)===String(v.teamNo));return {Department:d.name,'Team no.':v.teamNo||'',Chairperson:t?.chair||'',Convenor:t?.convenor||'','Visit date':v.visitDate||'',Time:v.visitTime||'',HOD:v.hod||'',Status:STATUS[Number(v.status)||0],Notes:v.notes||''}})),'Visits');
  XLSX.utils.book_append_sheet(wb,sheetFrom(DEPTS.map(d=>({Code:d.code,Department:d.name,Group:d.group,'In mapping sheet':d.inMappingSheet?'Yes':'No',Faculty:d.faculty,'Priority stated':d.priorityStated,'ID area stated':d.idStated,'Stated areas (sample)':d.areas.join(' | ')}))),'Baseline_Mapping');
  XLSX.utils.book_append_sheet(wb,sheetFrom([...DOMS.map(D=>({Type:'Domain weight',Item:D.l,Value:S.cfg.weights[D.k]})),...METS.map(m=>({Type:'Metric target',Item:m.id+' '+m.l,Value:S.cfg.targets[m.id]})),...INST.groups.map(g=>({Type:'Group factor',Item:g,Value:S.cfg.groupFactor[g]}))]),'Weights_Targets');
  XLSX.writeFile(wb,`${INST.shortName}_RD_Assessment_${now.toISOString().slice(0,10)}.xlsx`);
}
function sheetFrom(rows){const ws=XLSX.utils.json_to_sheet(rows);const keys=Object.keys(rows.reduce((a,r)=>Object.assign(a,r),{}));ws['!cols']=keys.map(k=>({wch:Math.min(46,Math.max(9,k.length+2))}));return ws}

/* ------------------------------ wiring ------------------------------ */
function refreshAll(){fillSelects();const on=$('nav.tabs .on').dataset.t;
  ({dash:renderDash,dept:renderDept,visits:renderVisits,compare:renderCompare,method:renderSettings,forms:renderForms,reports:syncReportUi}[on]||(()=>{}))()}
function showTab(t){$$('nav.tabs button').forEach(b=>b.classList.toggle('on',b.dataset.t===t));$$('section.tab').forEach(s=>s.classList.toggle('on',s.id==='t-'+t));ls('ymcrd_tab',t);
  if(t==='entry')loadIntoForm();if(t==='visits')loadVisitForm();refreshAll();window.scrollTo(0,0)}
function wire(){
  document.addEventListener('click',e=>{const a=e.target.closest('[data-open]');if(a){e.preventDefault();$('#dvDept').value=a.dataset.open;showTab('dept')}
    const v=e.target.closest('[data-visit]');if(v){e.preventDefault();$('#vDept').value=v.dataset.visit;loadVisitForm();window.scrollTo(0,0)}});
  $('#tabs').addEventListener('click',e=>{const b=e.target.closest('button');if(b)showTab(b.dataset.t)});
  ['#dashTeam','#dashGroup','#dashBasis'].forEach(s=>$(s).onchange=renderDash);
  $('#btnRefresh').onclick=async()=>{await loadAll();refreshAll();toast('Data refreshed')};
  $('#dvDept').onchange=renderDept;$('#cmpDept').onchange=renderCompare;
  $('#btnEditHod').onclick=()=>{$('#fDept').value=$('#dvDept').value;$('#fSource').value='HOD';showTab('entry')};
  $('#btnEditTeam').onclick=()=>{$('#fDept').value=$('#dvDept').value;$('#fSource').value='TEAM';showTab('entry')};
  $('#btnDeptReport').onclick=()=>{$('#rType').value='dept';$('#rDept').value=$('#dvDept').value;showTab('reports');generateReport()};
  $('#fDept').onchange=loadIntoForm;$('#fSource').onchange=loadIntoForm;$('#btnSave').onclick=saveEntry;$('#btnDelete').onclick=deleteEntry;
  $('#btnClear').onclick=()=>{if(confirm('Clear all fields? Saved data is not affected.')){ls('ymcrd_draft2_'+entryId($('#fDept').value,$('#fSource').value),null);writeForm(null)}};
  $('#vDept').onchange=loadVisitForm;$('#vTeam').onchange=showTeamInfo;$('#btnVisitSave').onclick=saveVisit;
  $('#btnExport').onclick=exportExcel;
  $('#rType').onchange=syncReportUi;$('#btnGen').onclick=generateReport;
  $('#btnPrint').onclick=()=>{if(!$('#reportView').innerHTML.trim())generateReport();$('#t-reports').classList.add('printme');setTimeout(()=>{window.print();$('#t-reports').classList.remove('printme')},400)};
  $('#formFilter').oninput=renderForms;
  const drop=$('#drop'),fin=$('#fileIn');drop.onclick=()=>fin.click();drop.onkeydown=e=>{if(e.key==='Enter'||e.key===' ')fin.click()};fin.onchange=()=>{handleFiles(fin.files);fin.value=''};
  ['dragenter','dragover'].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.add('over')}));
  ['dragleave','drop'].forEach(ev=>drop.addEventListener(ev,e=>{e.preventDefault();drop.classList.remove('over')}));
  drop.addEventListener('drop',e=>handleFiles(e.dataTransfer.files));
  $('#btnConnect').onclick=async()=>{ls('ymcrd_url',$('#cfgUrl').value.trim());ls('ymcrd_code',$('#cfgCode').value.trim());ls('ymcrd_forceLocal',null);$('#connMsg').textContent='Connecting…';await loadAll();applyBrand();$('#connMsg').textContent=S.mode==='live'?`Connected ✓ (${S.entries.length} entries, ${S.visits.length} visits)`:'Could not connect. Check the URL and access code.';refreshAll()};
  $('#btnLocal').onclick=async()=>{ls('ymcrd_forceLocal','1');await loadAll();refreshAll();$('#connMsg').textContent='Using local mode.'};
  $('#btnSaveCfg').onclick=async()=>{try{await persist('cfg',readCfgFromUi());applyBrand();toast('Settings saved ✓');refreshAll()}catch(e){toast('Save failed: '+e.message,5000)}};
  $('#btnResetCfg').onclick=()=>{if(!confirm('Reset weights, targets and group factors to defaults? Click Save afterwards to keep them.'))return;const d=defaultCfg();S.cfg.weights=d.weights;S.cfg.targets=d.targets;S.cfg.groupFactor=d.groupFactor;renderSettings()};
  $('#t-method').addEventListener('input',e=>{if(e.target.dataset.w!==undefined){const c=readCfgFromUi();const s=DOMS.reduce((a,D)=>a+(c.weights[D.k]||0),0)||1;DOMS.forEach(D=>{const el=document.querySelector(`[data-share="${D.k}"]`);if(el)el.textContent=Math.round((c.weights[D.k]||0)/s*100)+'%'})}});
  $('#btnJson').onclick=()=>{const blob=new Blob([JSON.stringify({exported:new Date().toISOString(),version:2,entries:S.entries,visits:S.visits,cfg:S.cfg},null,1)],{type:'application/json'});const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=`${INST.shortName}_RD_backup_${new Date().toISOString().slice(0,10)}.json`;a.click()};
  $('#fileJson').onchange=async e=>{const f=e.target.files[0];if(!f)return;try{const d=JSON.parse(await f.text());let n=0;
    for(const [kind,arr] of [['entry',(d.entries||[]).filter(validEntry)],['visit',d.visits||[]]])for(const o of arr){const cur=(kind==='entry'?S.entries:S.visits).find(x=>x.id===o.id);if(cur&&(cur.updatedAt||'')>=(o.updatedAt||''))continue;await persist(kind,o,kind==='entry'?flatEntry(o):{department:o.dept,teamNo:o.teamNo,visitDate:o.visitDate,status:STATUS[Number(o.status)||0]});n++}
    toast(n+' records imported ✓');refreshAll()}catch(err){toast('Import failed: '+err.message,5000)}e.target.value=''};
}
(async function boot(){
  try{
    [SCH,INST]=await Promise.all([fetch('config/schema.json').then(r=>r.json()),fetch('config/institution.json').then(r=>r.json())]);
  }catch(e){document.querySelector('main').innerHTML='<div class="card"><h2>Could not load configuration</h2><p>Open this site through its web address (for example ymcrd.vercel.app) rather than as a local file.</p></div>';return}
  YEARS=SCH.years;FIELDS=SCH.fields;FBY=Object.fromEntries(FIELDS.map(f=>[f.code,f]));DOMS=SCH.domains;METS=SCH.metrics;DEPTS=INST.departments;
  S.cfg=defaultCfg();buildForm();wire();
  await loadAll();applyBrand();fillSelects();
  const t=ls('ymcrd_tab');showTab(['dash','dept','entry','upload','visits','compare','reports','forms','method'].includes(t)?t:'dash');
})();
