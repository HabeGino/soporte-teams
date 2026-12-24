import {app,authentication} from '@microsoft/teams-js';

const $=id=>document.getElementById(id);
const dtf=new Intl.DateTimeFormat('es-CL',{dateStyle:'medium',timeStyle:'short'});
const dfmt=new Intl.DateTimeFormat('es-CL',{dateStyle:'short'});
const rtf=new Intl.RelativeTimeFormat('es-CL',{numeric:'auto'});

let me=null,cfg=null,tickets=[],view='',token=0,currentId=null,detailTab='management',navCounts={};
let viewAs=null;
function isAdmin(){if(!me)return false;if(viewAs===null)return !!me.admin;return viewAs==='admin';}
function isAgent(){if(!me)return false;if(viewAs===null)return !!me.agent;return viewAs==='agent'||(viewAs==='admin'&&!!me.agent);}

const STATUS_CLASS={'Recibida':'pending','Asignada':'active','En atención':'active','Esperando al solicitante':'wait','En espera externa':'wait','Programada':'scheduled','Resuelta':'resolved','Cerrada':'closed','Rechazada':'danger','Cancelada':'closed'};
const MSG_LABELS={comment:'Comentario',info_request:'Solicitud de información',test_request:'Solicitud de prueba',validation_request:'Solicitud de validación',requester_reply:'Respuesta del solicitante',internal_note:'Nota interna',resolution:'Comunicación de resolución'};
const FIELD_LABELS={kind:'Tipo de solicitud',module:'Módulo',contract:'Contrato',department:'Departamento',impact:'Impacto',urgency:'Urgencia'};
const MAX_IMAGES=2,MAX_IMAGE_BYTES=4*1024*1024;
const IMAGE_TYPES=['image/png','image/jpeg','image/webp','image/gif'];
const NAV_LABELS={mine:'Mis solicitudes',response:'Pendientes de mi respuesta',validation:'Pendientes de validación',history:'Historial',all:'Bandeja de soporte',unassigned:'Sin asignar',assigned:'Mis solicitudes',action:'Pendientes de mi acción',waiting:'Esperando a usuarios',scheduled:'Programadas',indicators:'Indicadores',users:'Usuarios',apps:'Aplicaciones',settings:'Configuración',kb:'Conocimiento'};
const isTerminal=s=>['Cerrada','Rechazada','Cancelada'].includes(s);
const staff=()=>!!(me&&(isAgent()||isAdmin()));
let picked=[],pickedUrls=[];

/* ---------- Utilidades ---------- */
function el(tag,props,...kids){
  const n=document.createElement(tag);
  if(props)for(const [k,v] of Object.entries(props)){
    if(v===undefined||v===null||v===false)continue;
    if(k==='class')n.className=v;
    else if(k==='text')n.textContent=v;
    else if(k==='value')n.value=v;
    else if(k==='checked')n.checked=!!v;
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
const fmtDay=v=>v?dfmt.format(new Date(v+'T00:00:00')):'—';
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
const hoursFmt=h=>h===null||h===undefined?'—':`${Math.round(Number(h)*10)/10} h`;
const pctFmt=v=>v===null||v===undefined?'—':`${v}%`;
function statusClass(s){return STATUS_CLASS[s]||'closed';}
function badge(s){return el('span',{class:`badge ${statusClass(s)}`,text:s});}
function field(label,control){return el('label',{class:'field'},el('span',{text:label}),control);}
function check(label,control){return el('label',{class:'check'},control,el('span',{text:label}));}
function select(options,value,attrs={}){
  const s=el('select',attrs,...options.map(([v,label])=>el('option',{value:v,text:label})));
  s.value=value??'';
  return s;
}

/* ---------- Imágenes ---------- */
function releaseImages(){
  for(const url of pickedUrls)URL.revokeObjectURL(url);
  pickedUrls=[];
}
function imageInput(label,onChange){
  let files=[];
  const hint=el('span',{class:'hint'});
  const input=el('input',{type:'file',accept:'image/png,image/jpeg,image/webp,image/gif',multiple:true,'aria-label':label});
  const refresh=()=>{hint.textContent=files.length?`${files.length} de 2 imágenes seleccionadas`:'Adjuntar imágenes (opcional, máximo 2, 4 MB cada una)';};
  input.onchange=e=>{
    for(const f of [...e.target.files]){
      if(!IMAGE_TYPES.includes(f.type)){say('Formato no admitido. Usa PNG, JPG, WEBP o GIF.','error');continue;}
      if(f.size>MAX_IMAGE_BYTES){say(`${f.name} supera los 4 MB.`,'error');continue;}
      if(files.length>=MAX_IMAGES){say('Máximo 2 imágenes.','error');break;}
      files.push(f);
    }
    e.target.value='';refresh();if(onChange)onChange();
  };
  refresh();
  return {node:el('div',{class:'img-picker'},input,hint),files:()=>files,clear:()=>{files=[];refresh();}};
}

/* ---------- Navegación ---------- */
function tabsFor(){
  const t=[];
  if(isAgent())t.push('all','unassigned','assigned','action','waiting','scheduled','indicators');
  else if(!isAdmin())t.push('mine','response','validation','history');
  if(isAdmin())t.push('users','apps','settings');
  if(!isAdmin()||isAgent())t.push('kb');
  return t;
}
function renderTabs(){
  const nav=$('nav');
  nav.replaceChildren(...tabsFor().map(k=>el('button',{type:'button',class:'tab',role:'tab','aria-selected':view===k?'true':'false',text:(navCounts[k]||['mine','response','validation'].includes(k)&&navCounts[k]===0)?`${NAV_LABELS[k]} (${navCounts[k]})`:NAV_LABELS[k],
    onclick:()=>loadView(k).catch(e=>say(e.message,'error'))})));
}
function showListPane(){
  $('admin-pane').hidden=true;$('list-pane').hidden=false;
}
function showAdminPane(){
  releaseImages();
  currentId=null;
  document.body.classList.remove('detail-open');
  $('detail-pane').hidden=true;$('list-pane').hidden=true;$('admin-pane').hidden=false;
}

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
    (!term||`${t.id} ${t.title} ${t.application} ${t.module||''} ${t.assignee_name||''} ${t.next_action_name||''}`.toLowerCase().includes(term)));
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
        el('span',{text:when(t.updated_at),title:fullDate(t.updated_at)}),
        t.kind?el('span',{'aria-hidden':'true',text:'·'}):null,
        t.kind?el('span',{text:t.kind}):null),
      t.next_action_oid?el('div',{class:'ticket-next'},
        el('span',{text:`Próxima acción: ${t.next_action_name||'—'}${t.next_action_due?` · vence ${fmtDay(t.next_action_due)}`:''}`})):null),
    el('div',{class:'ticket-side'},
      badge(t.status),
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
    const txt=emptyText();
    box.append(el('div',{class:'empty'},
      el('strong',{text:txt[0]}),el('p',{text:txt[1]}),
      view==='mine'?el('button',{type:'button',class:'btn primary',text:'Crear solicitud',onclick:openNew}):null));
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
function emptyText(){
  const map={
    mine:['No tienes solicitudes activas','Cuando algo no funcione, crea una solicitud y sigue su avance aquí.'],
    response:['Sin respuestas pendientes','Las solicitudes que esperan información o una acción tuya aparecerán aquí.'],
    validation:['Sin validaciones pendientes','Las soluciones que debes revisar y aceptar aparecerán aquí.'],
    history:['Sin historial','Las solicitudes cerradas, rechazadas o canceladas aparecerán aquí.'],
    all:['No hay solicitudes registradas','Las nuevas solicitudes de los usuarios aparecerán aquí.'],
    unassigned:['Sin solicitudes sin asignar','Todas las solicitudes recibidas tienen responsable.'],
    assigned:['No tienes solicitudes activas asignadas','Las solicitudes que tomes aparecerán aquí.'],
    action:['Sin acciones pendientes','Las solicitudes donde debes actuar aparecerán aquí.'],
    waiting:['No hay solicitudes esperando a usuarios','Las solicitudes esperando respuesta del solicitante aparecerán aquí.'],
    scheduled:['Sin solicitudes programadas','Las solicitudes con fecha planificada aparecerán aquí.']
  };
  return map[view]||['Sin solicitudes','No hay registros para mostrar.'];
}
function clearFilters(){
  $('search').value='';$('status-filter').value='';$('app-filter').value='';renderList();
}
function skeletonList(){
  const box=$('tickets');box.replaceChildren();
  const frag=document.createDocumentFragment();
  for(let i=0;i<5;i++)frag.append(el('div',{class:'skeleton-row'},el('div',{class:'grow'},el('div',{class:'skeleton-line'}),el('div',{class:'skeleton-line w35'}))));
  box.append(frag);
  $('count').textContent='Cargando solicitudes…';
}
async function loadList(v){
  const my=++token;
  view=v;
  showListPane();
  $('toolbar').hidden=false;$('count').hidden=false;
  renderTabs();
  const counts=await api('ticket-counts').catch(()=>({}))
  navCounts=counts||{};
  renderTabs();
  skeletonList();
  const data=await api(`tickets?view=${encodeURIComponent(v)}`);
  if(my!==token)return;
  tickets=data;
  fillFilters();
  renderList();
}

/* ---------- Detalle ---------- */
function closeDetail(){
  token++;
     currentId=null;detailTab='management';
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
function thumbs(images,urls){
  return el('div',{class:'attachments'},...images.filter(i=>urls[i.id]).map(i=>
    el('button',{type:'button',class:'thumb',title:'Ampliar imagen',onclick:e=>e.currentTarget.classList.toggle('open')},
      el('img',{src:urls[i.id],alt:'Imagen adjunta a la solicitud'}))));
}
function timeline(history){
  return el('ol',{class:'timeline'},...history.map(ev=>{
    const kind=['created','updated','comment'].includes(ev.kind)?ev.kind:'updated';
    return el('li',{class:`event ${kind}`},
      el('span',{class:'event-dot','aria-hidden':'true'}),
      el('div',{class:'event-body'},
        el('div',{class:'event-top'},
          el('span',{class:'event-who',text:ev.actor_name}),
          el('time',{class:'event-when',text:when(ev.created_at),title:fullDate(ev.created_at),datetime:new Date(ev.created_at).toISOString()}),
          ev.internal?el('span',{class:'badge closed',text:'Interno'}):null),
        el('p',{class:'event-msg',text:ev.message})));
  }));
}
function messageView(m,urls){
  return el('article',{class:`msg ${m.kind}`+(m.kind==='internal_note'?' internal':'')},
    el('header',{class:'msg-head'},
      el('span',{class:'msg-who',text:m.author_name}),
      el('span',{class:`badge ${m.kind==='internal_note'?'closed':m.kind==='requester_reply'?'pending':'active'}`,text:MSG_LABELS[m.kind]||m.kind}),
      el('time',{class:'event-when',text:when(m.created_at),title:fullDate(m.created_at)})),
    el('p',{class:'msg-text',text:m.message}),
    m.images?.length?thumbs(m.images,urls):null);
}
function nextActionBox(t){
  if(!t.next_action_oid)return null;
  return el('section',{class:'section'},el('div',{class:'next-action'},
    el('span',{class:'na-label',text:t.status==='Resuelta'?'Validación pendiente del solicitante':'Acción pendiente'}),
    el('strong',{class:'na-owner',text:t.next_action_name||'—'}),
    t.next_action_note?el('p',{class:'na-note',text:t.next_action_note}):null,
    t.next_action_due?el('span',{class:'na-due',text:`Fecha límite: ${fmtDay(t.next_action_due)}`}):null));
}
function classificationItems(t){
  const out=[];
  if(t.kind)out.push(metaItem('Tipo',t.kind));
  if(t.module)out.push(metaItem('Módulo',t.module));
  if(t.contract)out.push(metaItem('Contrato',t.contract));
  if(t.department)out.push(metaItem('Departamento',t.department));
  if(t.impact)out.push(metaItem('Impacto',t.impact));
  if(t.urgency)out.push(metaItem('Urgencia solicitante',t.urgency));
  if(t.priority)out.push(metaItem('Prioridad informática',t.priority));
  if(t.due_date)out.push(metaItem('Fecha comprometida',fmtDay(t.due_date)));
  if(t.root_cause)out.push(metaItem('Causa raíz',t.root_cause));
  return out;
}
async function requireImages(ticketId,ids){
  const map={};
  for(const id of ids){
    const authToken=await authentication.getAuthToken();
    const r=await fetch(`api/tickets/${ticketId}/images/${id}`,{headers:{Authorization:`Bearer ${authToken}`}});
    if(!r.ok)throw Error('No se pudo cargar una imagen adjunta.');
    map[id]=URL.createObjectURL(await r.blob());
  }
  return map;
}
async function sendMessage(t,body,btn){
  btn.disabled=true;
  try{
    await api(`tickets/${t.id}/messages`,'POST',body);
    say('Mensaje registrado.','ok');
    await reload();
    const b=$('detail-tab-body');if(b)b.scrollTop=b.scrollHeight;
  }catch(err){say(err.message,'error');btn.disabled=false;}
}
async function readImage(file){
  return new Promise((resolve,reject)=>{
    const reader=new FileReader();
    reader.onload=()=>resolve(reader.result);
    reader.onerror=()=>reject(Error('No se pudo leer la imagen.'));
    reader.readAsDataURL(file);
  });
}
async function imagesPayload(picker){
  const out=[];
  for(const f of picker.files())out.push(await readImage(f));
  return out;
}
function requesterComposer(t){
  if(isTerminal(t.status))return el('div',{class:'composer closed'},el('p',{text:'Solicitud finalizada. No admite nuevos mensajes.'}));
  const ta=el('textarea',{rows:'2',maxlength:'4000',placeholder:'Escribe un comentario o responde lo solicitado…','aria-label':'Mensaje'});
  const picker=imageInput('Imágenes del mensaje');
  const replying=t.next_action_oid===me.oid;
  const send=el('button',{type:'submit',class:'btn primary',text:replying?'Responder':'Enviar'});
  return el('form',{class:'composer',onsubmit:async e=>{
    e.preventDefault();
    const message=ta.value.trim();
    if(!message){ta.focus();return;}
    try{
      const images=await imagesPayload(picker);
      const body={message};if(images.length)body.images=images;
      await sendMessage(t,body,send);
    }catch(err){say(err.message,'error');send.disabled=false;}
  }},
    el('div',{class:'composer-row'},ta,send),
    picker.node);
}
function agentComposer(t){
  if(isTerminal(t.status))return el('div',{class:'composer closed'},el('p',{text:'Solicitud finalizada. Reábrela desde la gestión para continuar.'}));
  const kind=select([
    ['comment','Comentario informativo'],['info_request','Solicitud de información'],['test_request','Solicitud de realizar una prueba'],
    ['validation_request','Solicitud de validación de solución'],['resolution','Comunicación de resolución'],['internal_note','Nota interna (solo informática)']
  ],'comment',{'aria-label':'Tipo de interacción'});
  const due=el('input',{type:'date','aria-label':'Fecha límite de respuesta'});
  const reqVal=el('input',{type:'checkbox'});
  const reqWrap=check('La resolución requiere validación del solicitante',reqVal);
  const sync=()=>{reqWrap.hidden=kind.value!=='resolution';};
  kind.onchange=sync;sync();
  const ta=el('textarea',{rows:'2',maxlength:'4000',placeholder:'Escribe el mensaje…','aria-label':'Mensaje'});
  const picker=imageInput('Imágenes del mensaje');
  const send=el('button',{type:'submit',class:'btn primary',text:'Enviar'});
  return el('form',{class:'composer',onsubmit:async e=>{
    e.preventDefault();
    const message=ta.value.trim();
    if(!message){ta.focus();return;}
    try{
      const images=await imagesPayload(picker);
      const body={kind:kind.value,message};
      if(due.value)body.due_date=due.value;
      if(kind.value==='resolution')body.requires_validation=reqVal.checked;
      if(images.length)body.images=images;
      await sendMessage(t,body,send);
    }catch(err){say(err.message,'error');send.disabled=false;}
  }},
    el('div',{class:'composer-tools'},field('Tipo de mensaje',kind),field('Fecha límite (opcional)',due),reqWrap),
    el('div',{class:'composer-row'},ta,send),
    picker.node);
}
function requesterActions(t){
  if(isAgent())return null;
  const items=[];
  const pendingValidation=t.status==='Resuelta'&&String(t.next_action_oid)===String(me.oid);
  if(pendingValidation){
    const ok=el('button',{type:'button',class:'btn primary',text:'Aceptar Solución'});
    const reject=el('button',{type:'button',class:'btn danger',text:'Rechazar Solución'});
    const row=el('div',{class:'action-line'},ok,reject);
    const confirmAccept=el('button',{type:'button',class:'btn primary',text:'Confirmar aceptación',onclick:async()=>{
      confirmAccept.disabled=true;
      try{await api(`tickets/${t.id}/accept`,'POST',{});say('Solicitud cerrada. Gracias por tu confirmación.','ok');await reload();}
      catch(e){say(e.message,'error');confirmAccept.disabled=false;}
    }});
    const acceptBox=el('div',{hidden:true},
      el('p',{class:'hint',text:'¿Confirmas que aceptas la solución? La solicitud se cerrará.'}),
      el('div',{class:'action-line'},confirmAccept,el('button',{type:'button',class:'btn',text:'Cancelar',onclick:()=>{acceptBox.hidden=true;row.hidden=false;}})));
    const rejectReason=el('input',{type:'text',maxlength:'1000',placeholder:'Motivo del rechazo de la solución','aria-label':'Motivo del rechazo de la solución'});
    const confirmReject=el('button',{type:'button',class:'btn danger',text:'Confirmar rechazo',onclick:async()=>{
      if(!rejectReason.value.trim()){rejectReason.focus();say('Indica el motivo del rechazo.','error');return;}
      confirmReject.disabled=true;
      try{await api(`tickets/${t.id}/reopen`,'POST',{reason:rejectReason.value.trim()});say('Solución rechazada. La solicitud vuelve a atención.','ok');await reload();}
      catch(e){say(e.message,'error');confirmReject.disabled=false;}
    }});
    const rejectBox=el('div',{hidden:true},
      el('p',{class:'hint',text:'Indica el motivo del rechazo. La solicitud volverá a atención.'}),
      el('div',{class:'action-line'},rejectReason),
      el('div',{class:'action-line'},confirmReject,el('button',{type:'button',class:'btn',text:'Cancelar',onclick:()=>{rejectBox.hidden=true;row.hidden=false;rejectReason.value='';}})));
    ok.onclick=()=>{row.hidden=true;rejectBox.hidden=true;acceptBox.hidden=false;};
    reject.onclick=()=>{row.hidden=true;acceptBox.hidden=true;rejectBox.hidden=false;rejectReason.focus();};
    items.push(row,acceptBox,rejectBox);
  }
  const reason=el('input',{type:'text',maxlength:'1000',placeholder:t.status==='Resuelta'?'Motivo de la reapertura':'Motivo de la cancelación'});
  if(isTerminal(t.status)||t.status==='Resuelta'){
    if(t.status==='Resuelta'&&!pendingValidation){
      const btn=el('button',{type:'button',class:'btn',text:'Reabrir solicitud',onclick:async()=>{
        if(!reason.value.trim()){reason.focus();say('Indica el motivo de la reapertura.','error');return;}
        btn.disabled=true;
        try{await api(`tickets/${t.id}/reopen`,'POST',{reason:reason.value.trim()});say('Solicitud reabierta.','ok');await reload();}
        catch(e){say(e.message,'error');btn.disabled=false;}
      }});
      items.push(el('div',{class:'action-line'},reason,btn));
    }
    return items.length?el('section',{class:'section'},el('h3',{class:'section-title',text:'Acciones'}),...items):null;
  }
  const cancel=el('button',{type:'button',class:'btn danger',text:'Cancelar solicitud',onclick:async()=>{
    if(!reason.value.trim()){reason.focus();say('Indica el motivo de la cancelación.','error');return;}
    cancel.disabled=true;
    try{await api(`tickets/${t.id}/cancel`,'POST',{reason:reason.value.trim()});say('Solicitud cancelada.','ok');await reload();}
    catch(e){say(e.message,'error');cancel.disabled=false;}
  }});
  items.push(el('div',{class:'action-line'},reason,cancel));
  return el('section',{class:'section'},el('h3',{class:'section-title',text:'Acciones'}),...items);
}
function agentControls(t){
  const st=select(cfg.statuses.map(s=>[s,s]),t.status,{'aria-label':'Estado'});
  const as=select([['','Sin asignar'],...me.agents.map(a=>[a.oid,a.name])],t.assignee_oid||'',{'aria-label':'Responsable'});
  const pr=select([['','Sin definir'],...cfg.levels.map(l=>[l,l])],t.priority||'',{'aria-label':'Prioridad'});
  const du=el('input',{type:'date',value:t.due_date||''});
  const nao=select([['','Nadie'],['requester',`${t.requester_name} (solicitante)`],...me.agents.map(a=>[a.oid,a.name])],t.next_action_oid?(t.next_action_oid===t.requester_oid?'requester':t.next_action_oid):'',{'aria-label':'Responsable próxima acción'});
  const nan=el('input',{type:'text',maxlength:'1000',value:t.next_action_note||'',placeholder:'Actividad o información pendiente'});
  const nad=el('input',{type:'date',value:t.next_action_due||''});
  const dv=el('input',{type:'checkbox',checked:!!t.derived_dev});
  const kd=select([['','Sin definir'],...cfg.kinds.map(k=>[k,k])],t.kind||'');
  const md=el('input',{type:'text',maxlength:'100',value:t.module||''});
  const ct=el('input',{type:'text',maxlength:'100',value:t.contract||''});
  const dp=el('input',{type:'text',maxlength:'100',value:t.department||''});
  const im=select([['','Sin definir'],...cfg.impacts.map(k=>[k,k])],t.impact||'');
  const ug=select([['','Sin definir'],...cfg.levels.map(k=>[k,k])],t.urgency||'');
  const rc=el('textarea',{rows:'2',maxlength:'2000'});
  rc.value=t.root_cause||'';
  const reason=el('input',{type:'text',maxlength:'1000',placeholder:'Motivo si rechazas o cancelas'});
  const save=el('button',{type:'button',class:'btn primary',text:'Guardar cambios'});
  save.onclick=async()=>{
    save.disabled=true;
    const body={status:st.value,assignee_oid:as.value||null,priority:pr.value||null,due_date:du.value||null,
      next_action_oid:nao.value==='requester'?t.requester_oid:(nao.value||null),next_action_note:nan.value.trim()||null,next_action_due:nad.value||null,
      derived_dev:dv.checked,kind:kd.value||null,module:md.value.trim()||null,contract:ct.value.trim()||null,department:dp.value.trim()||null,
      impact:im.value||null,urgency:ug.value||null,root_cause:rc.value.trim()||null};
    if(reason.value.trim())body.reason=reason.value.trim();
    try{await api(`tickets/${t.id}`,'PATCH',body);say('Solicitud actualizada.','ok');await reload();}
    catch(e){say(e.message,'error');save.disabled=false;}
  };
  return el('section',{class:'section'},
    el('h3',{class:'section-title',text:'Gestión'}),
    el('div',{class:'manage-grid'},
      el('div',{class:'manage-col'},field('Estado',st),field('Responsable',as),check('Derivada a desarrollo',dv)),
      el('div',{class:'manage-col'},field('Prioridad definida',pr),field('Fecha comprometida',du)),
      el('div',{class:'manage-col'},field('Responsable próxima acción',nao),field('Próxima acción',nan),field('Fecha límite acción',nad))),
    el('h3',{class:'section-title spaced',text:'Clasificación'}),
    el('div',{class:'manage-grid'},
      el('div',{class:'manage-col'},field('Tipo de solicitud',kd),field('Módulo',md)),
      el('div',{class:'manage-col'},field('Contrato',ct),field('Departamento',dp)),
      el('div',{class:'manage-col'},field('Impacto',im),field('Urgencia del solicitante',ug))),
    el('div',{class:'manage full'},field('Causa raíz',rc),field('Motivo de rechazo o cancelación',reason)),
    el('div',{class:'manage-actions'},save));
}
function linksSection(t,links){
  const box=el('div',{class:'link-list'},...links.map(l=>
    el('div',{class:'link-row'},
      el('button',{type:'button',class:'link-btn',onclick:()=>openTicket(l.id).catch(e=>say(e.message,'error'))},
        el('span',{class:'ticket-id',text:`#${l.id}`}),el('span',{text:l.title}),badge(l.status)),
      isAgent()?el('button',{type:'button',class:'btn small',text:'Quitar',onclick:async()=>{
        try{await api(`tickets/${t.id}/links/${l.id}`,'DELETE');await reload();}catch(e){say(e.message,'error');}
      }}):null)));
  let add=null;
  if(isAgent()){
    const rel=el('input',{type:'text',inputmode:'numeric',placeholder:'N° de solicitud relacionada'});
    const btn=el('button',{type:'button',class:'btn small',text:'Vincular',onclick:async()=>{
      if(!/^\d{1,18}$/.test(rel.value.trim())){rel.focus();return;}
      btn.disabled=true;
      try{await api(`tickets/${t.id}/links`,'POST',{related_id:rel.value.trim()});say('Solicitudes vinculadas.','ok');await reload();}
      catch(e){say(e.message,'error');btn.disabled=false;}
    }});
    add=el('div',{class:'inline-form'},rel,btn);
  }
  return el('section',{class:'section'},el('h3',{class:'section-title',text:'Solicitudes relacionadas'}),
    links.length?box:el('p',{class:'hint',text:'Sin solicitudes relacionadas.'}),add);
}
function subtasksSection(t,subtasks){
  if(!isAgent())return null;
  const items=subtasks.map(s=>{
    const cb=el('input',{type:'checkbox',checked:s.done,onchange:async()=>{
      try{await api(`subtasks/${s.id}`,'PATCH',{done:cb.checked});await reload();}catch(e){say(e.message,'error');cb.checked=!cb.checked;}
    }});
    return el('div',{class:'subtask'+(s.done?' done':'')},cb,el('span',{class:'grow',text:s.title}),
      el('button',{type:'button',class:'btn ghost small',text:'Quitar',onclick:async()=>{
        try{await api(`subtasks/${s.id}`,'DELETE');await reload();}catch(e){say(e.message,'error');}
      }}));
  });
  const inp=el('input',{type:'text',maxlength:'200',placeholder:'Nueva subtarea'});
  const btn=el('button',{type:'button',class:'btn small',text:'Agregar',onclick:async()=>{
    if(!inp.value.trim()){inp.focus();return;}
    btn.disabled=true;
    try{await api(`tickets/${t.id}/subtasks`,'POST',{title:inp.value.trim()});await reload();}
    catch(e){say(e.message,'error');btn.disabled=false;}
  }});
  return el('section',{class:'section'},el('h3',{class:'section-title',text:`Subtareas (${subtasks.filter(s=>s.done).length}/${subtasks.length})`}),
    items.length?el('div',{class:'subtask-list'},...items):el('p',{class:'hint',text:'Sin subtareas.'}),
    el('div',{class:'inline-form'},inp,btn));
}
function timeSection(t,logs,total){
  if(!isAgent())return null;
  const items=logs.map(l=>el('div',{class:'time-row'},
    el('span',{text:fmtDay(l.work_date)}),
    el('strong',{text:`${l.minutes} min`}),
    el('span',{class:'grow',text:`${l.agent_name}${l.note?': '+l.note:''}`}),
    el('button',{type:'button',class:'btn ghost small',text:'Quitar',onclick:async()=>{
      try{await api(`time-logs/${l.id}`,'DELETE');await reload();}catch(e){say(e.message,'error');}
    }})));
  const min=el('input',{type:'number',min:'1',max:'1440',placeholder:'Minutos','aria-label':'Minutos trabajados'});
  const note=el('input',{type:'text',maxlength:'500',placeholder:'Detalle del trabajo','aria-label':'Detalle'});
  const today=new Date();
  const todayStr=`${today.getFullYear()}-${String(today.getMonth()+1).padStart(2,'0')}-${String(today.getDate()).padStart(2,'0')}`;
  const date=el('input',{type:'date','aria-label':'Fecha del trabajo',value:todayStr});
  const btn=el('button',{type:'button',class:'btn small',text:'Registrar',onclick:async()=>{
    const minutes=Number(min.value);
    if(!Number.isInteger(minutes)||minutes<1||minutes>1440){say('Indica entre 1 y 1440 minutos.','error');min.focus();return;}
    btn.disabled=true;
    try{await api(`tickets/${t.id}/time-logs`,'POST',{minutes,note:note.value.trim()||undefined,work_date:date.value||undefined});await reload();}
    catch(e){say(e.message,'error');btn.disabled=false;}
  }});
  return el('section',{class:'section'},
    el('h3',{class:'section-title',text:`Registro de horas (${Math.round(total/6)/10} h)`}),
    logs.length?el('div',{class:'time-list'},...items):el('p',{class:'hint',text:'Sin horas registradas.'}),
    el('div',{class:'inline-form'},min,note,date,btn));
}
function detailView(data,urls){
  const t=data.ticket,history=data.history||[],messages=data.messages||[];
  const head=el('header',{class:'detail-head'},
    el('button',{type:'button',class:'dhead-back',text:'← Volver a la lista',onclick:closeDetail}),
    el('div',{class:'head-top'},
      badge(t.status),el('span',{class:'ticket-id',text:`#${t.id}`}),
      el('span',{class:'event-when',text:'· '+when(t.created_at),title:fullDate(t.created_at)}),
      t.derived_dev?el('span',{class:'badge active',text:'Derivada a desarrollo'}):null),
    el('h2',{text:t.title}),
    el('div',{class:'meta'},
      metaItem('Aplicación',t.application),
      metaItem('Solicitante',t.requester_name),
      metaItem('Responsable',t.assignee_name||'Sin asignar'),
      metaItem('Actualizado',fullDate(t.updated_at)),
      ...classificationItems(t)));
  const fixed=el('div',{class:'detail-fixed'},head,nextActionBox(t));
  const desc=el('section',{class:'section'},el('h3',{class:'section-title',text:'Descripción'}),el('p',{class:'description',text:t.description}));
  const pics=t.images?.length?el('section',{class:'section'},el('h3',{class:'section-title',text:`Imágenes (${t.images.length})`}),thumbs(t.images,urls)):null;
  const convo=el('section',{class:'section'},
    el('h3',{class:'section-title',text:`Conversación (${plural(messages.length,'mensaje','mensajes')})`}),
    messages.length?el('div',{class:'messages'},...messages.map(m=>messageView(m,urls))):el('p',{class:'hint',text:'Sin mensajes todavía.'}));
  const conversationPanel=el('div',{class:'detail-panel'},desc,pics,convo,isAgent()?agentComposer(t):requesterComposer(t));
  const managementItems=[];
  if(isAgent())managementItems.push(agentControls(t));
  else{
    const cls=classificationItems(t);
    if(cls.length)managementItems.push(el('section',{class:'section'},el('h3',{class:'section-title',text:'Clasificación'}),el('div',{class:'meta'},...cls)));
    const act=requesterActions(t);
    if(act)managementItems.push(act);
  }
  if(!managementItems.length)managementItems.push(el('section',{class:'section'},el('p',{class:'hint',text:'Sin acciones disponibles.'})));
  const managementPanel=el('div',{class:'detail-panel'},...managementItems);
  const hist=el('section',{class:'section'},
    el('h3',{class:'section-title',text:`Historial (${plural(history.length,'registro','registros')})`}),
    history.length?timeline(history):el('p',{class:'event-when',text:'Sin acciones registradas.'}));
  const tabs=[
    ['management','Gestión y clasificación',managementPanel],
    ['conversation','Conversación',conversationPanel]
  ];
  if(isAgent()){
    tabs.push(['hours','Registro de horas',el('div',{class:'detail-panel'},timeSection(t,data.timeLogs||[],data.totalMinutes||0))]);
    tabs.push(['related','Solicitudes relacionadas',el('div',{class:'detail-panel'},linksSection(t,data.links||[]))]);
    tabs.push(['subtasks','Subtareas',el('div',{class:'detail-panel'},subtasksSection(t,data.subtasks||[]))]);
  }else tabs.push(['related','Solicitudes relacionadas',el('div',{class:'detail-panel'},linksSection(t,data.links||[]))]);
  tabs.push(['history','Historial',el('div',{class:'detail-panel'},hist)]);
  if(!tabs.some(([k])=>k===detailTab))detailTab='management';
  const panels={};
  for(const [key,,panel] of tabs){panel.hidden=key!==detailTab;panels[key]=panel;}
  const tabbar=el('div',{class:'detail-tabs',role:'tablist','aria-label':'Secciones de la solicitud'});
  for(const [key,label] of tabs){
    const btn=el('button',{type:'button',class:'tab detail-tab',role:'tab','aria-selected':key===detailTab?'true':'false',text:label,onclick:()=>{
      detailTab=key;
      for(const [k,p] of Object.entries(panels))p.hidden=k!==key;
      for(const b of tabbar.children)b.setAttribute('aria-selected',b.dataset.tab===key?'true':'false');
      const body=$('detail-tab-body');if(body)body.scrollTop=0;
    }});
    btn.dataset.tab=key;tabbar.append(btn);
  }
  const tabBody=el('div',{class:'detail-tab-body',id:'detail-tab-body'},...tabs.map(([,,panel])=>panel));
  return [fixed,tabbar,tabBody];
}
async function openTicket(id){
  const my=++token;
  releaseImages();
  if(currentId!==String(id))detailTab='conversation';
  currentId=String(id);
  document.body.classList.add('detail-open');
  $('detail-pane').hidden=false;
  const body=$('detail-body');
  body.replaceChildren(el('div',{class:'skeleton'},el('div',{class:'skeleton-row'},el('div',{class:'grow'},el('div',{class:'skeleton-line w60'}),el('div',{class:'skeleton-line w35'})))));
  for(const b of document.querySelectorAll('.ticket'))b.setAttribute('aria-current',b.dataset.id===currentId?'true':'false');
  const data=await api(`tickets/${id}`);
  if(my!==token)return;
  let urls={};
  const ids=[...(data.ticket.images||[]).map(i=>i.id),...(data.messages||[]).flatMap(m=>(m.images||[]).map(i=>i.id))];
  if(ids.length){
    try{
      const loaded=await requireImages(data.ticket.id,ids);
      if(my!==token){for(const u of Object.values(loaded))URL.revokeObjectURL(u);return;}
      urls=loaded;pickedUrls=Object.values(urls);
    }catch(e){say(e.message,'error');}
  }
  if(my!==token)return;
  if(!isAgent()&&data.ticket.status==='Resuelta'&&String(data.ticket.next_action_oid)===String(me.oid))detailTab='management';
  body.replaceChildren(...detailView(data,urls));
  const tabBody=$('detail-tab-body');if(tabBody)tabBody.scrollTop=0;
}
async function reload(){
  if(['all','unassigned','assigned','action','waiting','scheduled','mine','response','validation','history'].includes(view))await loadList(view);
  if(currentId)await openTicket(currentId);
}

/* ---------- Indicadores ---------- */
function stat(label,value,hint){
  return el('div',{class:'stat'},el('span',{class:'stat-k',text:label}),el('strong',{class:'stat-v',text:value}),hint?el('span',{class:'stat-h',text:hint}):null);
}
function groupHours(rows,key,empty){
  const map=new Map();
  for(const r of rows)map.set(r[key]||empty,(map.get(r[key]||empty)||0)+r.minutes);
  return [...map].sort((a,b)=>b[1]-a[1]);
}
function hoursTable(title,rows,empty){
  return el('div',{class:'stat-col'},
    el('h3',{class:'section-title',text:title}),
    rows.length?el('table',{class:'data-table'},el('thead',{},el('tr',{},el('th',{scope:'col',text:'Nombre'}),el('th',{scope:'col',text:'Horas'}))),
      el('tbody',{},...rows.map(([name,minutes])=>el('tr',{},el('td',{text:name}),el('td',{text:`${Math.round(minutes/6)/10} h`}))))):el('p',{class:'hint',text:'Sin registros de horas.'}));
}
async function loadIndicators(){
  const my=++token;
  view='indicators';
  showAdminPane();renderTabs();
  const body=$('admin-body');
  body.replaceChildren(el('p',{class:'hint',text:'Cargando indicadores…'}));
  const d=await api('indicators');
  if(my!==token)return;
  body.replaceChildren(
    el('div',{class:'admin-head'},el('h2',{text:'Indicadores de gestión'}),el('p',{class:'admin-sub',text:'Resumen operativo de solicitudes, tiempos, compromisos y esfuerzo.'})),
    el('div',{class:'stats'},
      stat('Recibidas',String(d.received)),stat('Resueltas',String(d.resolved)),stat('Pendientes',String(d.pending)),stat('Sin asignar',String(d.unassigned)),
      stat('Tiempo primera respuesta',hoursFmt(d.firstResponseHours)),stat('Resolución promedio',hoursFmt(d.resolutionHours)),
      stat('Espera del solicitante',hoursFmt(d.waitRequesterHours)),stat('Atención efectiva',hoursFmt(d.effectiveHours)),
      stat('Cumplimiento de fecha',pctFmt(d.dueCompliance),d.dueDone?`${d.dueOk} de ${d.dueDone}`:''),
      stat('Antigüedad promedio',d.agingDays===null?'—':`${Math.round(d.agingDays*10)/10} días`),
      stat('Reabiertas',pctFmt(d.reopenRate),`${d.reopened} solicitudes`),
      stat('Acciones vencidas',String(d.overdueActions)),stat('Fechas comprometidas vencidas',String(d.overdueDue))),
    el('div',{class:'stat-row'},
      hoursTable('Horas por aplicación',groupHours(d.hours,'application','Sin aplicación'),'Sin aplicación'),
      hoursTable('Horas por contrato',groupHours(d.hours,'contract','Sin contrato'),'Sin contrato'),
      hoursTable('Horas por desarrollador',groupHours(d.hours,'developer','Sin asignar'),'Sin asignar')),
    el('div',{class:'stat-col'},el('h3',{class:'section-title',text:'Incidentes recurrentes'}),
      d.recurring.length?el('table',{class:'data-table'},
        el('thead',{},el('tr',{},el('th',{scope:'col',text:'Aplicación'}),el('th',{scope:'col',text:'Módulo'}),el('th',{scope:'col',text:'Incidentes'}))),
        el('tbody',{},...d.recurring.map(r=>el('tr',{},el('td',{text:r.application}),el('td',{text:r.module}),el('td',{text:String(r.total)}))))):el('p',{class:'hint',text:'Sin incidentes recurrentes.'})),
    el('div',{class:'stat-col'},el('h3',{class:'section-title',text:'Solicitudes por estado'}),
      el('table',{class:'data-table'},el('tbody',{},...cfg.statuses.filter(s=>d.states[s]).map(s=>el('tr',{},el('td',{},badge(s)),el('td',{text:String(d.states[s])})))))));
}

/* ---------- Base de conocimiento ---------- */
async function loadKb(){
  const my=++token;
  view='kb';
  showAdminPane();renderTabs();
  const body=$('admin-body');
  body.replaceChildren(el('div',{class:'admin-head'},el('h2',{text:'Base de conocimiento'}),el('p',{class:'admin-sub',text:'Soluciones y procedimientos reutilizables para problemas recurrentes.'})));
  const list=el('div',{class:'kb-list'});
  const q=el('input',{type:'search',placeholder:'Buscar en la base de conocimiento','aria-label':'Buscar artículo'});
  q.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();fill();}};
  const search=el('div',{class:'toolbar kb-toolbar'},q,el('button',{type:'button',class:'btn',text:'Buscar',onclick:()=>fill()}));
  body.append(search,list);
  async function fill(){
    const rows=await api('kb'+((q.value.trim())?`?q=${encodeURIComponent(q.value.trim())}`:''));
    if(my!==token)return;
    list.replaceChildren();
    if(!rows.length){list.append(el('p',{class:'empty',text:'Sin artículos.'}));return;}
    for(const a of rows)list.append(kbArticle(a));
  }
  function kbArticle(a){
    const viewMode=el('article',{class:'kb-article'},
      el('h3',{text:a.title}),
      el('div',{class:'meta'},a.application?metaItem('Aplicación',a.application):null,metaItem('Autor',a.created_by_name),metaItem('Actualizado',fullDate(a.updated_at))),
      el('p',{class:'description',text:a.content}));
         if(!(isAgent()||isAdmin()))return viewMode;
    const title=el('input',{type:'text',maxlength:'160',value:a.title});
    const application=el('input',{type:'text',maxlength:'100',value:a.application||''});
    const content=el('textarea',{rows:'8',maxlength:'20000'});
    content.value=a.content;
    const save=el('button',{type:'button',class:'btn primary small',text:'Guardar',onclick:async()=>{
      save.disabled=true;
      try{await api(`kb/${a.id}`,'PATCH',{title:title.value.trim(),application:application.value.trim(),content:content.value.trim()});say('Artículo actualizado.','ok');await fill();}
      catch(e){say(e.message,'error');save.disabled=false;}
    }});
    const editForm=el('div',{class:'kb-edit',hidden:true},
      el('div',{class:'admin-form'},field('Título',title),field('Aplicación',application)),
      field('Contenido',content),
      el('div',{class:'manage-actions'},save));
    const del=el('button',{type:'button',class:'btn small danger',text:'Eliminar',onclick:async()=>{
      try{await api(`kb/${a.id}`,'DELETE');say('Artículo eliminado.','ok');await fill();}catch(e){say(e.message,'error');}
    }});
    viewMode.append(el('div',{class:'manage-actions'},
      el('button',{type:'button',class:'btn small',text:'Editar',onclick:()=>{editForm.hidden=!editForm.hidden;}}),del));
    return el('div',{},viewMode,editForm);
  }
  if(isAgent()||isAdmin()){
    const title=el('input',{type:'text',maxlength:'160',placeholder:'Título del artículo'});
    const application=el('input',{type:'text',maxlength:'100',placeholder:'Aplicación (opcional)'});
    const content=el('textarea',{rows:'4',maxlength:'20000',placeholder:'Procedimiento o solución'});
    const btn=el('button',{type:'submit',class:'btn primary',text:'Agregar artículo'});
    const form=el('form',{class:'admin-form',onsubmit:async e=>{
      e.preventDefault();btn.disabled=true;
      try{await api('kb','POST',{title:title.value.trim(),application:application.value.trim(),content:content.value.trim()});say('Artículo agregado.','ok');await fill();}
      catch(err){say(err.message,'error');btn.disabled=false;}
    }},field('Título',title),field('Aplicación',application),field('Contenido',content),btn);
    body.append(el('section',{class:'section admin-add'},el('h3',{class:'section-title',text:'Nuevo artículo'}),form));
  }
  await fill();
}

/* ---------- Administración ---------- */
function adminHeader(title,text){
  return el('div',{class:'admin-head'},el('h2',{text:title}),el('p',{class:'admin-sub',text}));
}
function adminHint(text){
  return el('p',{class:'hint admin-hint',text});
}
async function refreshMe(){
  me=await api('me');
  const who=[me.name,me.email,isAgent()?'Desarrollador':isAdmin()?'Administrador':'Solicitante'].filter(Boolean).join(' · ');
  $('identity').textContent=who;
  $('identity').title=who;
  $('avatar').textContent=initials(me.name);
}
const PROFILES=[['Solicitante',false,false],['Desarrollador',true,false],['Administrador',false,true],['Desarrollador + Administrador',true,true]];
const profileValue=(a,d)=>`${a?1:0}${d?1:0}`;
async function loadUsersAdmin(){
  const my=++token;
  view='users';
  showAdminPane();renderTabs();
  const body=$('admin-body');
  body.replaceChildren(adminHeader('Usuarios y perfiles','Solicitantes, desarrolladores y administradores. Solo un administrador puede editar esta lista y siempre debe quedar al menos un desarrollador y un administrador habilitados.'));
  const data=await api('users');
  if(my!==token)return;
  const rows=data.map(u=>{
    const name=el('input',{type:'text',class:'cell-input',value:u.name||'',maxlength:'100','aria-label':'Nombre'});
    const email=el('input',{type:'text',class:'cell-input',value:u.email||'',maxlength:'200','aria-label':'Email'});
    const prof=select(PROFILES.map(([label,a,d])=>[profileValue(a,d),label]),profileValue(u.is_agent,u.is_admin),{class:'cell-input','aria-label':'Perfil'});
    const state=select([['1','Habilitado'],['0','Deshabilitado']],u.enabled?'1':'0',{class:'cell-input','aria-label':'Estado'});
    const save=el('button',{type:'button',class:'btn small',text:'Guardar',disabled:true});
    const dirty=()=>(name.value.trim()!==(u.name||''))||((email.value.trim()||'')!==(u.email||''))||(prof.value!==profileValue(u.is_agent,u.is_admin))||((state.value==='1')!==u.enabled);
    const sync=()=>{save.disabled=!dirty();};
    name.oninput=sync;email.oninput=sync;prof.onchange=sync;state.onchange=sync;
    save.onclick=async()=>{
      save.disabled=true;
      const [a,d]=prof.value.split('').map(x=>x==='1');
      try{
        await api(`users/${u.oid}`,'PATCH',{name:name.value.trim(),email:email.value.trim(),is_agent:a,is_admin:d,enabled:state.value==='1'});
        say('Usuario actualizado.','ok');
        await refreshMe();
        await loadUsersAdmin();
      }catch(e){say(e.message,'error');sync();}
    };
    return el('tr',{},
      el('td',{},el('div',{class:'user-name'},name),el('code',{class:'mono',text:u.oid,title:u.oid})),
      el('td',{},email),
      el('td',{},prof),
      el('td',{},state),
      el('td',{class:'td-actions'},save));
  });
  body.append(el('div',{class:'table-wrap'},el('table',{class:'data-table'},
    el('thead',{},el('tr',{},el('th',{scope:'col',text:'Usuario'}),el('th',{scope:'col',text:'Email'}),el('th',{scope:'col',text:'Perfil'}),el('th',{scope:'col',text:'Estado'}),el('th',{scope:'col',text:'Acciones'}))),
    el('tbody',{},...rows))));
  body.append(adminHint(`${data.length} usuarios registrados.`));
  const oid=el('input',{type:'text',placeholder:'00000000-0000-0000-0000-000000000000','aria-label':'Object ID',class:'mono'});
  const name=el('input',{type:'text',maxlength:'100',placeholder:'Nombre y apellido','aria-label':'Nombre'});
  const email=el('input',{type:'text',maxlength:'200',placeholder:'correo@habekost.cl','aria-label':'Email'});
  const prof=select(PROFILES.map(([label,a,d])=>[profileValue(a,d),label]),'01',{'aria-label':'Perfil'});
  const btn=el('button',{type:'submit',class:'btn primary',text:'Agregar'});
  const form=el('form',{class:'admin-form',onsubmit:async e=>{
    e.preventDefault();btn.disabled=true;
    const [a,d]=prof.value.split('').map(x=>x==='1');
    try{await api('users','POST',{oid:oid.value.trim(),name:name.value.trim(),email:email.value.trim(),is_agent:a,is_admin:d});say('Usuario agregado.','ok');await loadUsersAdmin();}
    catch(err){say(err.message,'error');btn.disabled=false;}
  }},
    el('label',{class:'field'},el('span',{text:'Object ID de Entra'}),oid),
    field('Nombre',name),field('Email',email),field('Perfil',prof),btn);
  body.append(el('section',{class:'section admin-add'},el('h3',{class:'section-title',text:'Agregar usuario'}),form,
    el('p',{class:'hint',text:'El Object ID está en Microsoft Entra > Usuarios > cuenta > Object ID.'})));
}
async function loadAppsAdmin(){
  const my=++token;
  view='apps';
  showAdminPane();renderTabs();
  const body=$('admin-body');
  body.replaceChildren(adminHeader('Aplicaciones','Lista de sistemas que el solicitante puede seleccionar al crear una solicitud.'));
  const data=await api('applications');
  if(my!==token)return;
  const enabled=data.filter(a=>a.enabled).length;
  if(!data.length)body.append(el('p',{class:'empty',text:'No hay aplicaciones registradas.'}));
  else{
    const rows=data.map(a=>{
      const name=el('input',{type:'text',class:'cell-input',value:a.name,maxlength:'100','aria-label':'Nombre de la aplicación'});
      const state=select([['1','Habilitada'],['0','Deshabilitada']],a.enabled?'1':'0',{class:'cell-input','aria-label':'Estado de la aplicación'});
      const save=el('button',{type:'button',class:'btn small',text:'Guardar',disabled:true});
      const dirty=()=>name.value.trim()!==a.name||(state.value==='1')!==a.enabled;
      const sync=()=>{save.disabled=!name.value.trim()||!dirty();};
      name.oninput=sync;state.onchange=sync;
      save.onclick=async()=>{
        save.disabled=true;
        try{await api(`applications/${a.id}`,'PATCH',{name:name.value.trim(),enabled:state.value==='1'});say('Aplicación actualizada.','ok');await loadAppsAdmin();}
        catch(e){say(e.message,'error');sync();}
      };
      return el('tr',{},el('td',{},name),el('td',{},state),el('td',{class:'td-actions'},save));
    });
    body.append(el('div',{class:'table-wrap'},el('table',{class:'data-table'},
      el('thead',{},el('tr',{},el('th',{scope:'col',text:'Aplicación'}),el('th',{scope:'col',text:'Estado'}),el('th',{scope:'col',text:'Acciones'}))),
      el('tbody',{},...rows))));
    body.append(adminHint(`${plural(enabled,'aplicación habilitada','aplicaciones habilitadas')} de ${data.length}.`));
  }
  const name=el('input',{type:'text',maxlength:'100',placeholder:'Ej.: Sistema de facturación','aria-label':'Nombre de la nueva aplicación'});
  const btn=el('button',{type:'submit',class:'btn primary',text:'Agregar'});
  const form=el('form',{class:'admin-form',onsubmit:async e=>{
    e.preventDefault();btn.disabled=true;
    try{await api('applications','POST',{name:name.value.trim()});say('Aplicación agregada.','ok');await loadAppsAdmin();}
    catch(err){say(err.message,'error');btn.disabled=false;}
  }},el('label',{class:'field grow-field'},el('span',{text:'Aplicación'}),name),btn);
  body.append(el('section',{class:'section admin-add'},el('h3',{class:'section-title',text:'Agregar aplicación'}),form));
}
const RULE_LABELS={created:'Nueva solicitud',assigned:'Solicitud asignada',updated:'Solicitud actualizada',comment:'Comentario informativo',action_requested:'Solicitud de información o acción',requester_reply:'Respuesta del solicitante',reminder:'Recordatorio de acciones pendientes',due_date:'Vencimiento de fecha comprometida',validation:'Resolución pendiente de validación',reopened:'Reapertura de solicitud',critical:'Incidentes críticos'};
async function loadSettingsAdmin(){
  const my=++token;
  await api('me');
  const data=await api('settings');
  if(my!==token)return;
  view='settings';
  showAdminPane();renderTabs();
  const body=$('admin-body');
  body.replaceChildren(adminHeader('Configuración','Atributos solicitados al crear una solicitud, plazos de recordatorio y reglas de notificación.'));
  const fbox=el('div',{class:'field-toggles'});
  const fields=await api('config');
  for(const [name,label] of Object.entries(FIELD_LABELS)){
    const enabled=fields.fields.includes(name);
    const cb=el('input',{type:'checkbox',checked:enabled,onchange:async()=>{
      try{await api(`fields/${name}`,'PATCH',{enabled:cb.checked});say('Atributo actualizado.','ok');cfg=await api('config');}
      catch(e){say(e.message,'error');cb.checked=enabled;}
    }});
    fbox.append(check(label,cb));
  }
  body.append(el('section',{class:'section'},el('h3',{class:'section-title',text:'Atributos de la solicitud'}),fbox,
    el('p',{class:'hint',text:'Los atributos marcados se solicitan al crear una solicitud. Tipo, impacto y urgencia son obligatorios cuando están activos.'})));
  const s1=el('input',{type:'number',min:'1',max:'720',value:String(data.settings.reminder_hours_before)});
  const s2=el('input',{type:'number',min:'1',max:'720',value:String(data.settings.due_soon_hours)});
  const s3=el('input',{type:'number',min:'1',max:'720',value:String(data.settings.overdue_every_hours)});
  const saveSettings=el('button',{type:'button',class:'btn primary small',text:'Guardar plazos',onclick:async()=>{
    saveSettings.disabled=true;
    try{await api('settings','PATCH',{settings:{reminder_hours_before:Number(s1.value),due_soon_hours:Number(s2.value),overdue_every_hours:Number(s3.value)}});say('Plazos guardados.','ok');}
    catch(e){say(e.message,'error');}
    finally{saveSettings.disabled=false;}
  }});
  body.append(el('section',{class:'section'},el('h3',{class:'section-title',text:'Plazos y recordatorios (horas)'}),
    el('div',{class:'admin-form'},
      field('Aviso antes de acción pendiente',s1),field('Aviso antes de fecha comprometida',s2),field('Repetir aviso vencido cada',s3),saveSettings),
    el('p',{class:'hint',text:'Los recordatorios se envían por Teams a la persona responsable de la próxima acción o de la solicitud.'})));
  const rbox=el('div',{class:'field-toggles'});
  const rcb={};
  for(const k of Object.keys(RULE_LABELS)){
    const cb=el('input',{type:'checkbox',checked:data.rules[k]!==false});
    rcb[k]=cb;
    rbox.append(check(RULE_LABELS[k],cb));
  }
  const saveRules=el('button',{type:'button',class:'btn primary small',text:'Guardar reglas',onclick:async()=>{
    saveRules.disabled=true;
    const rules=Object.fromEntries(Object.entries(rcb).map(([k,cb])=>[k,cb.checked]));
    try{await api('settings','PATCH',{rules});say('Reglas guardadas.','ok');}
    catch(e){say(e.message,'error');}
    finally{saveRules.disabled=false;}
  }});
  body.append(el('section',{class:'section'},el('h3',{class:'section-title',text:'Reglas de notificación'}),rbox,el('div',{class:'manage-actions'},saveRules)));
}
async function loadView(v){
  const adminViews=['users','apps','settings'];
  if(!adminViews.includes(v)&&v!=='indicators'&&v!=='kb')closeDetail();
  if(adminViews.includes(v)){
    if(v==='users')return loadUsersAdmin();
    if(v==='apps')return loadAppsAdmin();
    return loadSettingsAdmin();
  }
  if(v==='indicators')return loadIndicators();
  if(v==='kb')return loadKb();
  return loadList(v);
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
      el('button',{type:'button',class:'thumb-del',title:`Quitar ${f.name}`,'aria-label':`Quitar ${f.name}`,text:'✕',
        onclick:()=>{picked.splice(i,1);renderPicked();}}));
  }));
  $('image-hint').textContent=picked.length>=MAX_IMAGES
    ?'Máximo 2 imágenes. Quita una para agregar otra.'
    :`Puedes adjuntar hasta 2 imágenes de máximo 4 MB cada una (${picked.length} de 2).`;
  $('new-images').disabled=picked.length>=MAX_IMAGES;
}
function fillNewFields(){
  const box=$('new-fields');
  box.replaceChildren();
  const add=(name,label,control)=>box.append(field(label,control));
  const fields=cfg.fields;
  for(const name of ['kind','impact','urgency']){
    if(!fields.includes(name))continue;
    const list=name==='kind'?cfg.kinds:name==='impact'?cfg.impacts:cfg.levels;
    add(name,FIELD_LABELS[name],select([['','Selecciona una opción'],...list.map(x=>[x,x])],'',{name,required:true}));
  }
  for(const name of ['module','contract','department']){
    if(!fields.includes(name))continue;
    add(name,FIELD_LABELS[name],el('input',{type:'text',name,maxlength:'100',placeholder:'Opcional'}));
  }
}
async function openNew(){
  picked=[];
  renderPicked();
  fillNewFields();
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
$('new-btn').onclick=openNew;
$('close-new').onclick=closeNew;
$('cancel-new').onclick=closeNew;
$('new-overlay').onclick=e=>{if(e.target===$('new-overlay'))closeNew();};
$('refresh').onclick=()=>{location.reload();};
$('search').oninput=renderList;
$('status-filter').onchange=renderList;
$('app-filter').onchange=renderList;
$('new-images').onchange=e=>{
  for(const file of [...e.target.files]){
    if(!IMAGE_TYPES.includes(file.type)){say('Formato no admitido. Usa PNG, JPG, WEBP o GIF.','error');continue;}
    if(file.size>MAX_IMAGE_BYTES){say(`${file.name} supera los 4 MB.`,'error');continue;}
    if(picked.length>=MAX_IMAGES){say('Máximo 2 imágenes por solicitud.','error');break;}
    picked.push(file);
  }
  e.target.value='';
  renderPicked();
};
$('new-ticket').onsubmit=async e=>{
  e.preventDefault();
  const form=e.target,btn=form.querySelector('button[type=submit]');
  btn.disabled=true;
  try{
    const body=Object.fromEntries(new FormData(form));
    delete body.images;
    for(const k of Object.keys(body))if(body[k]==='')delete body[k];
    const images=[];
    for(const file of picked)images.push(await readImage(file));
    if(images.length)body.images=images;
    const created=await api('tickets','POST',body);
    closeNew();
    say(`Solicitud #${created.id} registrada.`,'ok');
    if(!['mine','history','response','validation','all','unassigned','assigned','action','waiting','scheduled'].includes(view))view=isAgent()?'all':'mine';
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
    cfg=await api('config');
    $('new-btn').hidden=false;
    $('status-filter').replaceChildren(el('option',{value:'',text:'Todos los estados'}),...cfg.statuses.map(s=>el('option',{value:s,text:s})));
    if(isAdmin()){
      const va=$('view-as');
      va.hidden=false;
      va.onchange=()=>{viewAs=va.value||null;renderTabs();const first=tabsFor()[0];if(first){view=first;loadView(view).catch(e=>say(e.message,'error'));}};
    }
    view=isAgent()?'all':isAdmin()?'users':'mine';
    const ctx=await app.getContext();
    const sub=ctx.page?.subPageId;
    await loadView(view);
    $('boot').hidden=true;
    if(/^\d{1,18}$/.test(sub||''))await openTicket(sub).catch(()=>{});
  }catch(e){
    bootError(`${e.message} Abre la aplicación desde Microsoft Teams y revisa la configuración de Entra ID.`);
  }
}
init();
