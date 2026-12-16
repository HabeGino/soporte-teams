import {app,authentication} from '@microsoft/teams-js';

const $=id=>document.getElementById(id);
const STATUSES=['Pendiente','En atención','Resuelta','Cerrada'];
const STATUS_CLASS={'Pendiente':'pending','En atención':'active','Resuelta':'resolved','Cerrada':'closed'};
const dtf=new Intl.DateTimeFormat('es-CL',{dateStyle:'medium',timeStyle:'short'});
const rtf=new Intl.RelativeTimeFormat('es-CL',{numeric:'auto'});

let me=null,tickets=[],view='mine',token=0,currentId=null;

const MAX_IMAGES=2,MAX_IMAGE_BYTES=4*1024*1024;
const IMAGE_TYPES=['image/png','image/jpeg','image/webp','image/gif'];
let picked=[],pickedUrls=[];

/* ---------- Utilidades ---------- */
function el(tag,props,...kids){
  const n=document.createElement(tag);
  if(props)for(const [k,v] of Object.entries(props)){
    if(v===undefined||v===null||v===false)continue;
    if(k==='class')n.className=v;
    else if(k==='text')n.textContent=v;
    else if(k.startsWith('on')&&typeof v==='function')n[k]=v;
    else n.setAttribute(k,v===true?'':String(v));
  }
  for(const kid of kids.flat(9))if(kid!==undefined&&kid!==null&&kid!==false)
    n.append(kid.nodeType?kid:document.createTextNode(String(kid)));
  return n;
}

async function api(path,method='GET',body){
  const authToken=await authentication.getAuthToken();
  const r=await fetch(`api/${path}`,{method,headers:{Authorization:`Bearer ${authToken}`,'Content-Type':'application/json'},...(body?{body:JSON.stringify(body)}:{})});
  const data=await r.json().catch(()=>({}));
  if(!r.ok)throw Error(data.error||`Error ${r.status}`);
  return data;
}

let toastTimer;
function say(text,kind='info'){
  const t=$('toast');
  t.textContent=text;t.className='toast show '+kind;
  clearTimeout(toastTimer);
  toastTimer=setTimeout(()=>{t.className='toast';},5000);
}

const fullDate=v=>dtf.format(new Date(v));
function when(v){
  const diff=(new Date(v)-Date.now())/1000,a=Math.abs(diff);
  if(a<60)return 'ahora';
  if(a<3600)return rtf.format(Math.round(diff/60),'minute');
  if(a<86400)return rtf.format(Math.round(diff/3600),'hour');
  if(a<604800)return rtf.format(Math.round(diff/86400),'day');
  return fullDate(v);
}
const initials=n=>(n||'?').trim().split(/\s+/).slice(0,2).map(w=>w[0]).join('').toUpperCase();
const plural=(n,s,p)=>`${n} ${n===1?s:p}`;

/* ---------- Lista ---------- */
function fillFilters(){
  const apps=[...new Set(tickets.map(t=>t.application))].sort((a,b)=>a.localeCompare(b,'es'));
  const sel=$('app-filter'),cur=sel.value;
  sel.replaceChildren(el('option',{value:'',text:'Todas las aplicaciones'}),...apps.map(a=>el('option',{value:a,text:a})));
  sel.value=apps.includes(cur)?cur:'';
  sel.hidden=apps.length<2;
}

function visible(){
  const term=$('search').value.trim().toLowerCase();
  const status=$('status-filter').value;
  const application=$('app-filter').value;
  return tickets.filter(t=>
    (!status||t.status===status)&&
    (!application||t.application===application)&&
    (!term||`${t.id} ${t.title} ${t.application} ${t.assignee_name||''}`.toLowerCase().includes(term)));
}

function ticketRow(t){
  const row=el('button',{type:'button',class:'ticket','data-id':String(t.id),'aria-current':String(t.id)===currentId?'true':'false',
    onclick:()=>openTicket(t.id).catch(e=>say(e.message,'error'))},
    el('div',{class:'ticket-main'},
      el('div',{class:'ticket-row1'},
        el('span',{class:'ticket-id',text:`#${t.id}`}),
        el('span',{class:'ticket-title',text:t.title})),
      el('div',{class:'ticket-row2'},
        el('span',{text:t.application}),
        el('span',{'aria-hidden':'true',text:'·'}),
        el('span',{text:when(t.created_at),title:fullDate(t.created_at)}))),
    el('div',{class:'ticket-side'},
      el('span',{class:`badge ${STATUS_CLASS[t.status]||'closed'}`,text:t.status}),
      el('span',{class:'assignee'+(t.assignee_name?'':' none'),text:t.assignee_name||'Sin asignar'})));
  return row;
}

function renderList(){
  const rows=visible(),box=$('tickets');
  $('count').textContent=rows.length===tickets.length
    ?plural(rows.length,'solicitud','solicitudes')
    :`${rows.length} de ${tickets.length} solicitudes`;
  box.replaceChildren();
  if(!tickets.length){
    const mine=view==='mine';
    box.append(el('div',{class:'empty'},
      el('strong',{text:mine?'Aún no tienes solicitudes':'No hay solicitudes registradas'}),
      el('p',{text:mine?'Cuando algo no funcione, crea una solicitud y sigue su avance aquí.':'Las nuevas solicitudes de los usuarios aparecerán aquí.'}),
      mine?el('button',{type:'button',class:'btn primary',text:'Crear solicitud',onclick:openNew}):null));
    return;
  }
  if(!rows.length){
    box.append(el('div',{class:'empty'},
      el('strong',{text:'Sin resultados'}),
      el('p',{text:'Cambia la búsqueda o los filtros.'}),
      el('button',{type:'button',class:'btn',text:'Limpiar filtros',onclick:clearFilters})));
    return;
  }
  box.append(...rows.map(ticketRow));
}

function clearFilters(){
  $('search').value='';$('status-filter').value='';$('app-filter').value='';renderList();
}

function skeletonList(){
  const box=$('tickets');box.replaceChildren();
  const frag=document.createDocumentFragment();
  for(let i=0;i<5;i++){
    frag.append(el('div',{class:'skeleton-row'},
      el('div',{class:'grow'},
        el('div',{class:'skeleton-line'}),
        el('div',{class:'skeleton-line w35'}))));
  }
  box.append(frag);
  $('count').textContent='Cargando solicitudes…';
}

function setTabs(){
  $('tab-mine').setAttribute('aria-selected',view==='mine'?'true':'false');
  $('tab-all').setAttribute('aria-selected',view==='all'?'true':'false');
  $('tab-agents').setAttribute('aria-selected',view==='agents'?'true':'false');
  $('tab-apps').setAttribute('aria-selected',view==='apps'?'true':'false');
}

async function loadList(scope=view){
  const my=++token;
  view=scope;
  hideAdmin();
  setTabs();
  skeletonList();
  const data=await api(scope==='mine'?'tickets?scope=mine':'tickets');
  if(my!==token)return;
  tickets=data;
  fillFilters();
  renderList();
}

/* ---------- Detalle ---------- */
function releaseImages(){
  for(const url of pickedUrls)URL.revokeObjectURL(url);
  pickedUrls=[];
}

function closeDetail(){
  token++;
  currentId=null;
  releaseImages();
  document.body.classList.remove('detail-open');
  $('detail-pane').hidden=true;
  for(const b of document.querySelectorAll('.ticket[aria-current="true"]'))b.setAttribute('aria-current','false');
}

function metaItem(k,v){
  return el('span',{class:'meta-item'},
    el('span',{class:'meta-k',text:k}),
    el('span',{class:'meta-v',text:v,title:v}));
}

function agentControls(t){
  const st=el('select',{'aria-label':'Estado'},...STATUSES.map(s=>el('option',{value:s,text:s})));
  st.value=t.status;
  const as=el('select',{'aria-label':'Responsable'},
    el('option',{value:'',text:'Sin asignar'}),
    ...me.agents.map(a=>el('option',{value:a.oid,text:a.name})));
  as.value=t.assignee_oid||'';
  const save=el('button',{type:'button',class:'btn primary',text:'Guardar cambios'});
  const sync=()=>{save.disabled=st.value===t.status&&as.value===(t.assignee_oid||'');};
  st.onchange=sync;as.onchange=sync;sync();
  save.onclick=async()=>{
    save.disabled=true;
    try{
      await api(`tickets/${t.id}`,'PATCH',{status:st.value,assignee_oid:as.value||null});
      say('Solicitud actualizada.','ok');
      await reload();
    }catch(e){say(e.message,'error');sync();}
  };
  return el('div',{class:'section manage'},
    el('label',{class:'field'},el('span',{text:'Estado'}),st),
    el('label',{class:'field'},el('span',{text:'Responsable'}),as),
    save);
}

function timeline(history){
  const items=history.map(ev=>{
    const kind=['created','updated','comment'].includes(ev.kind)?ev.kind:'updated';
    return el('li',{class:`event ${kind}`},
      el('span',{class:'event-dot','aria-hidden':'true'}),
      el('div',{class:'event-body'},
        el('div',{class:'event-top'},
          el('span',{class:'event-who',text:ev.actor_name}),
          el('time',{class:'event-when',text:when(ev.created_at),title:fullDate(ev.created_at),datetime:new Date(ev.created_at).toISOString()}),
          kind==='updated'?el('span',{class:'badge closed',text:'Cambio'}):null,
          kind==='comment'?el('span',{class:'badge active',text:'Comentario'}):null),
        el('p',{class:'event-msg',text:ev.message})));
  });
  return el('ol',{class:'timeline'},...items);
}

function composer(t){
  if(t.status==='Cerrada')
    return el('div',{class:'composer closed'},el('p',{text:'Solicitud cerrada. No admite nuevos comentarios.'}));
  const ta=el('textarea',{rows:'2',maxlength:'4000',
    placeholder:me.agent?'Responde al solicitante…':'Agrega un comentario o antecedentes…',
    'aria-label':'Comentario'});
  const send=el('button',{type:'submit',class:'btn primary',text:'Enviar'});
  const form=el('form',{class:'composer',onsubmit:async e=>{
    e.preventDefault();
    const message=ta.value.trim();
    if(!message){ta.focus();return;}
    send.disabled=true;
    try{
      await api(`tickets/${t.id}/comments`,'POST',{message});
      say('Comentario registrado.','ok');
      await reload();
      const body=$('detail-body');body.scrollTop=body.scrollHeight;
    }catch(err){say(err.message,'error');send.disabled=false;}
  }},ta,send);
  return form;
}

async function ticketImages(t){
  const urls=[];
  for(const img of t.images||[]){
    const token=await authentication.getAuthToken();
    const r=await fetch(`api/tickets/${t.id}/images/${img.id}`,{headers:{Authorization:`Bearer ${token}`}});
    if(!r.ok)throw Error('No se pudo cargar una imagen adjunta.');
    urls.push({id:img.id,url:URL.createObjectURL(await r.blob())});
  }
  return urls;
}

function detailView(t,history,images=[]){
  const head=el('header',{class:'detail-head'},
    el('button',{type:'button',class:'dhead-back',text:'← Volver a la lista',onclick:closeDetail}),
    el('div',{class:'head-top'},
      el('span',{class:`badge ${STATUS_CLASS[t.status]||'closed'}`,text:t.status}),
      el('span',{class:'ticket-id',text:`#${t.id}`}),
      el('span',{class:'event-when',text:'· '+when(t.created_at),title:fullDate(t.created_at)})),
    el('h2',{text:t.title}),
    el('div',{class:'meta'},
      metaItem('Aplicación',t.application),
      metaItem('Solicitante',t.requester_name),
      metaItem('Responsable',t.assignee_name||'Sin asignar'),
      metaItem('Actualizado',fullDate(t.updated_at))));

  const desc=el('section',{class:'section'},
    el('h3',{class:'section-title',text:'Descripción'}),
    el('p',{class:'description',text:t.description}));

  const pics=images.length?el('section',{class:'section'},
    el('h3',{class:'section-title',text:`Imágenes (${images.length})`}),
    el('div',{class:'attachments'},...images.map(u=>
      el('button',{type:'button',class:'thumb',title:'Ampliar imagen',
        onclick:e=>e.currentTarget.classList.toggle('open')},
        el('img',{src:u.url,alt:'Imagen adjunta a la solicitud'}))))):null;

  const act=el('section',{class:'section'},
    el('h3',{class:'section-title',text:`Actividad (${plural(history.length,'registro','registros')})`}),
    history.length?timeline(history):el('p',{class:'event-when',text:'Sin acciones registradas.'}));

  return [head,desc,pics,me.agent?agentControls(t):null,act,composer(t)].filter(Boolean);
}

async function openTicket(id){
  const my=++token;
  releaseImages();
  currentId=String(id);
  document.body.classList.add('detail-open');
  $('detail-pane').hidden=false;
  const body=$('detail-body');
  body.replaceChildren(el('div',{class:'skeleton'},
    el('div',{class:'skeleton-row'},el('div',{class:'grow'},
      el('div',{class:'skeleton-line w60'}),el('div',{class:'skeleton-line w35'})))));
  for(const b of document.querySelectorAll('.ticket'))
    b.setAttribute('aria-current',b.dataset.id===currentId?'true':'false');
  const data=await api(`tickets/${id}`);
  if(my!==token)return;
  let images=[];
  if(data.ticket.images?.length){
    try{pickedUrls=images=await ticketImages(data.ticket);}
    catch(e){say(e.message,'error');}
  }
  if(my!==token)return;
  body.replaceChildren(...detailView(data.ticket,data.history,images));
  body.scrollTop=0;
}

async function reload(){
  await loadList(view);
  if(currentId)await openTicket(currentId);
}

/* ---------- Mantenedores ---------- */
function hideAdmin(){
  $('admin-pane').hidden=true;
  $('list-pane').hidden=false;
}

function showAdmin(){
  currentId=null;
  document.body.classList.remove('detail-open');
  $('detail-pane').hidden=true;
  $('list-pane').hidden=true;
  $('admin-pane').hidden=false;
}

function adminHeader(title,text){
  return el('div',{class:'admin-head'},el('h2',{text:title}),el('p',{class:'admin-sub',text}));
}

function adminHint(text){
  return el('p',{class:'hint admin-hint',text});
}

async function refreshMe(){
  me=await api('me');
  const who=[me.name,me.email,me.agent?'Responsable':'Solicitante'].filter(Boolean).join(' · ');
  $('identity').textContent=who;
  $('identity').title=who;
  $('avatar').textContent=initials(me.name);
}

async function loadAgentsAdmin(){
  const my=++token;
  view='agents';setTabs();showAdmin();
  const body=$('admin-body');
  body.replaceChildren(adminHeader('Responsables','Personas que reciben y resuelven las solicitudes. Solo un responsable puede editar esta lista y siempre debe quedar al menos uno habilitado.'));
  const data=await api('agents');
  if(my!==token)return;
  const enabled=data.filter(a=>a.enabled).length;
  if(!data.length){
    body.append(el('p',{class:'empty',text:'No hay responsables registrados.'}));
  }else{
    const rows=data.map(a=>{
      const name=el('input',{type:'text',class:'cell-input',value:a.name,maxlength:'100','aria-label':'Nombre del responsable'});
      const state=el('select',{class:'cell-input','aria-label':'Estado del responsable'},
        el('option',{value:'1',text:'Habilitado'}),el('option',{value:'0',text:'Deshabilitado'}));
      state.value=a.enabled?'1':'0';
      if(a.enabled&&enabled<=1){state.disabled=true;state.title='Debe quedar al menos un responsable habilitado.';}
      const save=el('button',{type:'button',class:'btn small',text:'Guardar',disabled:true});
      const dirty=()=>name.value.trim()!==a.name||(state.value==='1')!==a.enabled;
      const sync=()=>{save.disabled=!name.value.trim()||!dirty();};
      name.oninput=sync;state.onchange=sync;
      save.onclick=async()=>{
        save.disabled=true;
        try{
          await api(`agents/${a.oid}`,'PATCH',{name:name.value.trim(),enabled:state.value==='1'});
          say('Responsable actualizado.','ok');
          await refreshMe();
          await loadAgentsAdmin();
        }catch(e){say(e.message,'error');sync();}
      };
      return el('tr',{},
        el('td',{},name),
        el('td',{class:'col-oid'},el('code',{class:'mono',text:a.oid,title:a.oid})),
        el('td',{},state),
        el('td',{class:'td-actions'},save));
    });
    body.append(el('div',{class:'table-wrap'},el('table',{class:'data-table'},
      el('thead',{},el('tr',{},
        el('th',{scope:'col',text:'Responsable'}),
        el('th',{scope:'col',text:'Object ID'}),
        el('th',{scope:'col',text:'Estado'}),
        el('th',{scope:'col',text:'Acciones'}))),
      el('tbody',{},...rows))));
    body.append(adminHint(`${plural(enabled,'responsable habilitado','responsables habilitados')} de ${data.length}. Los deshabilitados no reciben asignaciones ni notificaciones.`));
  }
  const name=el('input',{type:'text',maxlength:'100',placeholder:'Nombre y apellido','aria-label':'Nombre del nuevo responsable'});
  const oid=el('input',{type:'text',placeholder:'00000000-0000-0000-0000-000000000000','aria-label':'Object ID del nuevo responsable',class:'mono'});
  const btn=el('button',{type:'submit',class:'btn primary',text:'Agregar'});
  const form=el('form',{class:'admin-form',onsubmit:async e=>{
    e.preventDefault();btn.disabled=true;
    try{
      await api('agents','POST',{oid:oid.value.trim(),name:name.value.trim()});
      say('Responsable agregado.','ok');
      await loadAgentsAdmin();
    }catch(err){say(err.message,'error');btn.disabled=false;}
  }},
    el('label',{class:'field'},el('span',{text:'Nombre'}),name),
    el('label',{class:'field grow-field'},el('span',{text:'Object ID de Entra'}),oid),
    btn);
  body.append(el('section',{class:'section admin-add'},
    el('h3',{class:'section-title',text:'Agregar responsable'}),
    form,
    el('p',{class:'hint',text:'El Object ID está en Microsoft Entra > Usuarios > cuenta > Object ID.'})));
}

async function loadAppsAdmin(){
  const my=++token;
  view='apps';setTabs();showAdmin();
  const body=$('admin-body');
  body.replaceChildren(adminHeader('Aplicaciones','Lista de sistemas que el solicitante puede seleccionar al crear una solicitud.'));
  const data=await api('applications');
  if(my!==token)return;
  const enabled=data.filter(a=>a.enabled).length;
  if(!data.length){
    body.append(el('p',{class:'empty',text:'No hay aplicaciones registradas.'}));
  }else{
    const rows=data.map(a=>{
      const name=el('input',{type:'text',class:'cell-input',value:a.name,maxlength:'100','aria-label':'Nombre de la aplicación'});
      const state=el('select',{class:'cell-input','aria-label':'Estado de la aplicación'},
        el('option',{value:'1',text:'Habilitada'}),el('option',{value:'0',text:'Deshabilitada'}));
      state.value=a.enabled?'1':'0';
      const save=el('button',{type:'button',class:'btn small',text:'Guardar',disabled:true});
      const dirty=()=>name.value.trim()!==a.name||(state.value==='1')!==a.enabled;
      const sync=()=>{save.disabled=!name.value.trim()||!dirty();};
      name.oninput=sync;state.onchange=sync;
      save.onclick=async()=>{
        save.disabled=true;
        try{
          await api(`applications/${a.id}`,'PATCH',{name:name.value.trim(),enabled:state.value==='1'});
          say('Aplicación actualizada.','ok');
          await loadAppsAdmin();
        }catch(e){say(e.message,'error');sync();}
      };
      return el('tr',{},
        el('td',{},name),
        el('td',{},state),
        el('td',{class:'td-actions'},save));
    });
    body.append(el('div',{class:'table-wrap'},el('table',{class:'data-table'},
      el('thead',{},el('tr',{},
        el('th',{scope:'col',text:'Aplicación'}),
        el('th',{scope:'col',text:'Estado'}),
        el('th',{scope:'col',text:'Acciones'}))),
      el('tbody',{},...rows))));
    body.append(adminHint(`${plural(enabled,'aplicación habilitada','aplicaciones habilitadas')} de ${data.length}.`));
  }
  const name=el('input',{type:'text',maxlength:'100',placeholder:'Ej.: Sistema de facturación','aria-label':'Nombre de la nueva aplicación'});
  const btn=el('button',{type:'submit',class:'btn primary',text:'Agregar'});
  const form=el('form',{class:'admin-form',onsubmit:async e=>{
    e.preventDefault();btn.disabled=true;
    try{
      await api('applications','POST',{name:name.value.trim()});
      say('Aplicación agregada.','ok');
      await loadAppsAdmin();
    }catch(err){say(err.message,'error');btn.disabled=false;}
  }},
    el('label',{class:'field grow-field'},el('span',{text:'Aplicación'}),name),
    btn);
  body.append(el('section',{class:'section admin-add'},
    el('h3',{class:'section-title',text:'Agregar aplicación'}),
    form));
}

/* ---------- Nueva solicitud ---------- */
function renderPicked(){
  const box=$('image-preview');
  releaseImages();
  box.replaceChildren(...picked.map((f,i)=>{
    const url=URL.createObjectURL(f);
    pickedUrls.push(url);
    return el('div',{class:'thumb-edit'},
      el('img',{src:url,alt:f.name,title:f.name}),
      el('button',{type:'button',class:'thumb-del',title:`Quitar ${f.name}`,'aria-label':`Quitar ${f.name}`,
        text:'✕',onclick:()=>{picked.splice(i,1);renderPicked();}}));
  }));
  $('image-hint').textContent=picked.length>=MAX_IMAGES
    ?'Máximo 2 imágenes. Quita una para agregar otra.'
    :`Puedes adjuntar hasta 2 imágenes de máximo 4 MB cada una (${picked.length} de 2).`;
  $('new-images').disabled=picked.length>=MAX_IMAGES;
}

function readImage(file){
  return new Promise((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=()=>resolve(reader.result);
    reader.onerror=()=>reject(Error('No se pudo leer la imagen.'));
    reader.readAsDataURL(file);
  });
}

async function openNew(){
  picked=[];
  renderPicked();
  $('new-overlay').hidden=false;
  const sel=$('new-application'),btn=$('new-ticket').querySelector('button[type=submit]');
  sel.replaceChildren(el('option',{value:'',text:'Selecciona una aplicación'}));
  btn.disabled=true;
  try{
    const apps=await api('applications');
    const enabled=apps.filter(a=>a.enabled);
    sel.append(...enabled.map(a=>el('option',{value:a.name,text:a.name})));
    $('apps-empty').hidden=enabled.length>0;
    btn.disabled=!enabled.length;
    sel.focus();
  }catch(e){say(e.message,'error');}
}
function closeNew(){
  $('new-overlay').hidden=true;
  $('new-ticket').reset();
  picked=[];
  renderPicked();
  $('new-images').disabled=false;
}

function bootError(text){
  $('boot').classList.add('error');
  $('boot-text').textContent=text;
  $('boot').hidden=false;
}

/* ---------- Eventos ---------- */
$('tab-mine').onclick=()=>loadList('mine').catch(e=>say(e.message,'error'));
$('tab-all').onclick=()=>loadList('all').catch(e=>say(e.message,'error'));
$('tab-agents').onclick=()=>loadAgentsAdmin().catch(e=>say(e.message,'error'));
$('tab-apps').onclick=()=>loadAppsAdmin().catch(e=>say(e.message,'error'));
$('new-btn').onclick=openNew;
$('close-new').onclick=closeNew;
$('cancel-new').onclick=closeNew;
$('new-overlay').onclick=e=>{if(e.target===$('new-overlay'))closeNew();};
$('refresh').onclick=()=>{
  if(view==='agents')return loadAgentsAdmin().catch(e=>say(e.message,'error'));
  if(view==='apps')return loadAppsAdmin().catch(e=>say(e.message,'error'));
  reload().catch(e=>say(e.message,'error'));
};
$('search').oninput=renderList;
$('status-filter').onchange=renderList;
$('app-filter').onchange=renderList;

$('new-images').onchange=e=>{
  const files=[...e.target.files];
  e.target.value='';
  for(const file of files){
    if(!IMAGE_TYPES.includes(file.type)){say('Formato no admitido. Usa PNG, JPG, WEBP o GIF.','error');continue;}
    if(file.size>MAX_IMAGE_BYTES){say(`${file.name} supera los 4 MB.`,'error');continue;}
    if(picked.length>=MAX_IMAGES){say('Máximo 2 imágenes por solicitud.','error');break;}
    picked.push(file);
  }
  renderPicked();
};

$('new-ticket').onsubmit=async e=>{
  e.preventDefault();
  const form=e.target,btn=form.querySelector('button[type=submit]');
  btn.disabled=true;
  try{
    const body=Object.fromEntries(new FormData(form));
    delete body.images;
    const images=[];
    for(const file of picked)images.push(await readImage(file));
    if(images.length)body.images=images;
    const created=await api('tickets','POST',body);
    closeNew();
    say(`Solicitud #${created.id} registrada.`,'ok');
    if(view!=='mine'&&!me.agent)view='mine';
    await loadList(view);
    await openTicket(created.id);
  }catch(err){say(err.message,'error');}
  finally{btn.disabled=false;}
};

document.addEventListener('keydown',e=>{
  if(e.key!=='Escape')return;
  if(!$('new-overlay').hidden)closeNew();
  else if(document.body.classList.contains('detail-open'))closeDetail();
});

/* ---------- Inicio ---------- */
async function init(){
  try{
    await app.initialize();
    await refreshMe();
    $('new-btn').hidden=false;
    $('tab-all').hidden=!me.agent;
    $('tab-agents').hidden=!me.agent;
    $('tab-apps').hidden=!me.agent;
    $('status-filter').replaceChildren(el('option',{value:'',text:'Todos los estados'}),
      ...STATUSES.map(s=>el('option',{value:s,text:s})));
    const ctx=await app.getContext();
    const sub=ctx.page?.subPageId;
    view=me.agent?'all':'mine';
    await loadList(view);
    $('boot').hidden=true;
    if(/^\d{1,18}$/.test(sub||''))await openTicket(sub).catch(()=>{});
  }catch(e){
    bootError(`${e.message} Abre la aplicación desde Microsoft Teams y revisa la configuración de Entra ID.`);
  }
}
init();
