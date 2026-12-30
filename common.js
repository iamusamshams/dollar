// Sab pages ka mushtarka code: menu, footer, data aur Excel export
const ROLES=[['TSS 1','TSS_1_ID','TSS_1_Contact'],['TSS 2','TSS_2_ID','TSS_2_Contact'],
 ['SUPERVISOR 1','SUPERVISOR_1_ID','SUPERVISOR_1_Contact'],['SUPERVISOR 2','SUPERVISOR_2_ID','SUPERVISOR_2_Contact'],
 ['MANAGER','Manager_ID','Manager_Contact']];
const PAGES=[['index.html','Home'],['directory.html','FF Directory'],['names.html','Name List'],['organogram.html','Organogram']];
const clean=v=>{v=String(v||'').replace(/\s+/g,' ').trim();return /^-*$/.test(v)?'':v};
const esc=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const idOf=v=>clean(v).replace(/^ID:\s*/i,'');

function readCSV(file){return new Promise((ok,no)=>Papa.parse(file+'?v='+Date.now(),{download:true,header:true,skipEmptyLines:true,complete:ok,error:no}));}

async function loadData(){
  const [h,d]=await Promise.all([readCSV('hierarchy.csv'),readCSV('designation.csv')]);
  const rows=h.data.map(r=>{for(const k in r)r[k]=clean(r[k]);return r;});
  const desig={};d.data.forEach(x=>desig[clean(x.ID)]=clean(x.Designation));
  const people={};
  rows.forEach(r=>ROLES.forEach(([n,i,c])=>{
    const id=idOf(r[i]); if(!r[n]||!id)return;
    const p=people[id]=people[id]||{id,name:r[n],contact:r[c],designation:desig[id]||'',towns:new Set()};
    p.towns.add(r.Town);
  }));
  return {rows,fields:h.meta.fields,desig,people};
}

function downloadExcel(list,file){
  const ws=XLSX.utils.json_to_sheet(list);
  ws['!cols']=Object.keys(list[0]||{}).map(()=>({wch:24}));
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Data');
  XLSX.writeFile(wb,file);
}

(function(){
  const get=()=>{try{return localStorage.getItem('dark')}catch(e){return null}};
  if(get()==='1')document.documentElement.classList.add('dark');
  const here=location.pathname.split('/').pop()||'index.html';
  const nav=document.createElement('nav');nav.className='m-nav';
  const ICONS=['fa-house','fa-address-book','fa-id-card','fa-sitemap'];
  nav.innerHTML='<b><i class="fas fa-network-wired"></i> Local Sales Portal <small>by MUBS</small></b>'+PAGES.map(([u,t],i)=>`<a href="${u}" class="${u===here?'on':''}"><i class="fas ${ICONS[i]||'fa-file'}"></i> ${t}</a>`).join('')+'<button title="Light / Dark">&#9680;</button>';
  nav.querySelector('button').onclick=()=>{const on=document.documentElement.classList.toggle('dark');try{localStorage.setItem('dark',on?'1':'0')}catch(e){}};
  document.body.prepend(nav);
  const f=document.createElement('footer');f.className='m-foot';f.innerHTML='Developed by <b>MUBS</b>';document.body.appendChild(f);
})();

// Designation ke hisaab se count (filter ke mutabiq)
function showCounts(box,list){
  const c={};list.forEach(d=>{d=d||'No Designation';c[d]=(c[d]||0)+1});
  box.innerHTML=`<span class="m-chip total">Total <b>${list.length}</b></span>`+Object.entries(c).sort((a,b)=>b[1]-a[1])
    .map(([d,n])=>`<span class="m-chip">${esc(d)} <b>${n}</b></span>`).join('');
}
// Header click: pehli baar A-Z, doosri baar Z-A. Arrow sirf usi column par
function sortable(ths,state,redraw){
  ths.forEach(th=>th.onclick=()=>{
    const k=th.dataset.key;state.dir=state.key===k?-state.dir:1;state.key=k;
    ths.forEach(x=>x.querySelector('.arr')?.remove());
    th.insertAdjacentHTML('beforeend',`<span class="arr"> ${state.dir>0?'&#9650;':'&#9660;'}</span>`);
    redraw();
  });
}
function sorted(list,state){
  if(!state.key)return list;
  return [...list].sort((a,b)=>{
    const x=String(a[state.key]||''),y=String(b[state.key]||'');
    if(!x||!y)return x?-1:y?1:0; // khali hamesha aakhir mein
    return state.dir*x.localeCompare(y,undefined,{numeric:true,sensitivity:'base'});
  });
}
