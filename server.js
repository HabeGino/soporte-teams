import express from 'express';
import pg from 'pg';
import {startNotifications} from './notifications.js';
import {createRemoteJWKSet,jwtVerify} from 'jose';
const {PORT=4280,ENTRA_TENANT_ID:tenant,ENTRA_CLIENT_ID:client,DATABASE_URL}=process.env;
const guid=/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const iamBase=(process.env.IAM_BASE_URL||process.env.IAM_URL||process.env.IAM_API_BASE_URL||'').trim().replace(/\/+$/,'');
const iamCredential=(process.env.IAM_SERVICE_TOKEN||process.env.IAM_CREDENTIAL||process.env.IAM_API_KEY||process.env.IAM_TOKEN||'').trim();
const iamEnabled=Boolean(iamBase&&iamCredential);
if (![tenant,client].every(x=>guid.test(x??'') && !/^0{8}-/.test(x)) || !DATABASE_URL) throw Error('Configura .env');
const seededAgents=Object.entries(JSON.parse(process.env.AGENTS_JSON||'{}')).map(([oid,name])=>[oid.toLowerCase(),String(name)]);
const requesters=new Set((process.env.REQUESTER_OIDS||'').split(',').map(x=>x.trim().toLowerCase()).filter(Boolean));
const adminOids=new Set((process.env.ADMIN_OIDS||'').split(',').map(x=>x.trim().toLowerCase()).filter(Boolean));
if((!iamEnabled&&!requesters.size)||![...seededAgents.map(([oid])=>oid),...requesters,...adminOids].filter(Boolean).every(x=>guid.test(x)&&!/^0{8}-/.test(x))) throw Error('Configura los Object IDs de prueba');
const jwks=createRemoteJWKSet(new URL(`https://login.microsoftonline.com/${tenant}/discovery/v2.0/keys`));
const pool=new pg.Pool({connectionString:DATABASE_URL});
const statuses=['Recibida','Asignada','En atención','Esperando al solicitante','En espera externa','Programada','Resuelta','Cerrada','Rechazada','Cancelada'];
const terminal=new Set(['Cerrada','Rechazada','Cancelada']);
const activeStatuses=statuses.filter(s=>!terminal.has(s));
const requesterOpenStatuses=statuses.filter(s=>!terminal.has(s)&&s!=='Resuelta');
const kinds=['Incidente','Consulta','Acceso','Configuración','Corrección de datos','Mejora'];
const impacts=['Individual','Grupal','Departamental','General'];
const levels=['Baja','Media','Alta','Crítica'];
const FIELD_LABEL={kind:'tipo de solicitud',module:'módulo',contract:'contrato',department:'departamento',impact:'impacto',urgency:'urgencia'};
const fieldDefaults=[['kind',true],['module',false],['contract',false],['department',false],['impact',true],['urgency',true]];
const settingKeys=['reminder_hours_before','due_soon_hours','overdue_every_hours'];
const settingDefaults={reminder_hours_before:'24',due_soon_hours:'48',overdue_every_hours:'24'};
const ruleKeys=['created','assigned','updated','comment','action_requested','requester_reply','reminder','due_date','validation','reopened','critical'];

await pool.query(`CREATE TABLE IF NOT EXISTS tickets (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, requester_oid uuid NOT NULL, requester_name text NOT NULL,
 application text NOT NULL, title text NOT NULL, description text NOT NULL,
 status text NOT NULL DEFAULT 'Recibida',
 assignee_oid uuid, created_at timestamptz NOT NULL DEFAULT now(), updated_at timestamptz NOT NULL DEFAULT now()
);
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS kind text;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS module text;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS contract text;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS department text;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS impact text;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS urgency text;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS priority text;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS due_date date;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS root_cause text;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS derived_dev boolean NOT NULL DEFAULT false;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS next_action_oid uuid;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS next_action_note text;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS next_action_due date;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS first_response_at timestamptz;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS resolved_at timestamptz;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS closed_at timestamptz;
ALTER TABLE tickets ADD COLUMN IF NOT EXISTS reopened_count integer NOT NULL DEFAULT 0;
ALTER TABLE tickets DROP CONSTRAINT IF EXISTS tickets_status_check;
UPDATE tickets SET status='Recibida' WHERE status='Pendiente';
ALTER TABLE tickets ALTER COLUMN status SET DEFAULT 'Recibida';
ALTER TABLE tickets ADD CONSTRAINT tickets_status_check CHECK(status IN ('Recibida','Asignada','En atención','Esperando al solicitante','En espera externa','Programada','Resuelta','Cerrada','Rechazada','Cancelada'));
UPDATE tickets SET resolved_at=updated_at WHERE status IN ('Resuelta','Cerrada') AND resolved_at IS NULL;
UPDATE tickets SET closed_at=updated_at WHERE status='Cerrada' AND closed_at IS NULL;
CREATE TABLE IF NOT EXISTS ticket_events (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, ticket_id bigint NOT NULL REFERENCES tickets(id),
 actor_oid uuid NOT NULL, actor_name text NOT NULL, kind text NOT NULL,
 message text NOT NULL, created_at timestamptz NOT NULL DEFAULT now()
);
ALTER TABLE ticket_events DROP CONSTRAINT IF EXISTS ticket_events_kind_check;
ALTER TABLE ticket_events ADD COLUMN IF NOT EXISTS internal boolean NOT NULL DEFAULT false;
CREATE INDEX IF NOT EXISTS ticket_events_ticket_idx ON ticket_events(ticket_id,id);
CREATE TABLE IF NOT EXISTS ticket_messages (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, ticket_id bigint NOT NULL REFERENCES tickets(id),
 author_oid uuid NOT NULL, author_name text NOT NULL,
 kind text NOT NULL CHECK(kind IN ('comment','info_request','test_request','validation_request','requester_reply','internal_note','resolution')),
 message text NOT NULL, created_at timestamptz NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS ticket_messages_ticket_idx ON ticket_messages(ticket_id,id);
INSERT INTO ticket_messages(ticket_id,author_oid,author_name,kind,message,created_at)
 SELECT e.ticket_id,e.actor_oid,e.actor_name,'comment',e.message,e.created_at FROM ticket_events e
 WHERE e.kind='comment' AND NOT EXISTS (SELECT 1 FROM ticket_messages m WHERE m.ticket_id=e.ticket_id AND m.created_at=e.created_at AND m.author_oid=e.actor_oid AND m.message=e.message);
CREATE TABLE IF NOT EXISTS ticket_notifications (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, ticket_id bigint NOT NULL REFERENCES tickets(id),
 recipient_oid uuid, activity_type text NOT NULL, preview text NOT NULL,
 attempts integer NOT NULL DEFAULT 0, next_attempt_at timestamptz NOT NULL DEFAULT now(),
 sent_at timestamptz, last_error text, created_at timestamptz NOT NULL DEFAULT now(),
 dedupe_key text
);
ALTER TABLE ticket_notifications ALTER COLUMN recipient_oid DROP NOT NULL;
ALTER TABLE ticket_notifications ADD COLUMN IF NOT EXISTS dedupe_key text;
CREATE INDEX IF NOT EXISTS ticket_notifications_pending_idx ON ticket_notifications(next_attempt_at) WHERE sent_at IS NULL;
CREATE UNIQUE INDEX IF NOT EXISTS ticket_notifications_dedupe_idx ON ticket_notifications(dedupe_key) WHERE dedupe_key IS NOT NULL;
CREATE TABLE IF NOT EXISTS support_users (
 oid uuid PRIMARY KEY, name text NOT NULL DEFAULT '', email text,
 is_agent boolean NOT NULL DEFAULT false, is_admin boolean NOT NULL DEFAULT false,
 enabled boolean NOT NULL DEFAULT true,
 created_at timestamptz NOT NULL DEFAULT now(), updated_at timestamptz NOT NULL DEFAULT now()
);
CREATE TABLE IF NOT EXISTS support_agents (
 oid uuid PRIMARY KEY, name text NOT NULL, enabled boolean NOT NULL DEFAULT true,
 created_at timestamptz NOT NULL DEFAULT now(), updated_at timestamptz NOT NULL DEFAULT now()
);
CREATE TABLE IF NOT EXISTS support_applications (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, name text NOT NULL,
 enabled boolean NOT NULL DEFAULT true,
 created_at timestamptz NOT NULL DEFAULT now(), updated_at timestamptz NOT NULL DEFAULT now()
);
CREATE UNIQUE INDEX IF NOT EXISTS support_applications_name_key ON support_applications (lower(name));
CREATE TABLE IF NOT EXISTS support_fields (
 name text PRIMARY KEY, enabled boolean NOT NULL DEFAULT false
);
CREATE TABLE IF NOT EXISTS support_settings (
 key text PRIMARY KEY, value text NOT NULL
);
CREATE TABLE IF NOT EXISTS notification_rules (
 event_key text PRIMARY KEY, enabled boolean NOT NULL DEFAULT true
);
CREATE TABLE IF NOT EXISTS ticket_images (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, ticket_id bigint NOT NULL REFERENCES tickets(id),
 mime text NOT NULL, bytes bytea NOT NULL, created_at timestamptz NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS ticket_images_ticket_idx ON ticket_images(ticket_id,id);
CREATE TABLE IF NOT EXISTS ticket_links (
 ticket_id bigint NOT NULL REFERENCES tickets(id), related_id bigint NOT NULL REFERENCES tickets(id),
 created_by uuid NOT NULL, created_at timestamptz NOT NULL DEFAULT now(),
 PRIMARY KEY (ticket_id, related_id), CHECK (ticket_id <> related_id)
);
CREATE TABLE IF NOT EXISTS ticket_subtasks (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, ticket_id bigint NOT NULL REFERENCES tickets(id),
 title text NOT NULL, done boolean NOT NULL DEFAULT false, created_by uuid NOT NULL,
 created_at timestamptz NOT NULL DEFAULT now(), completed_at timestamptz
);
CREATE INDEX IF NOT EXISTS ticket_subtasks_ticket_idx ON ticket_subtasks(ticket_id,id);
CREATE TABLE IF NOT EXISTS ticket_time_logs (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, ticket_id bigint NOT NULL REFERENCES tickets(id),
 agent_oid uuid NOT NULL, minutes integer NOT NULL CHECK (minutes > 0 AND minutes <= 1440),
 note text, work_date date NOT NULL DEFAULT current_date, created_at timestamptz NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS ticket_time_logs_ticket_idx ON ticket_time_logs(ticket_id,id);
CREATE TABLE IF NOT EXISTS ticket_status_log (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, ticket_id bigint NOT NULL REFERENCES tickets(id),
 status text NOT NULL, changed_at timestamptz NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS ticket_status_log_ticket_idx ON ticket_status_log(ticket_id,id);
INSERT INTO ticket_status_log(ticket_id,status,changed_at)
 SELECT t.id,t.status,t.updated_at FROM tickets t WHERE NOT EXISTS (SELECT 1 FROM ticket_status_log s WHERE s.ticket_id=t.id);
CREATE TABLE IF NOT EXISTS kb_articles (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, title text NOT NULL, application text,
 content text NOT NULL, created_by uuid NOT NULL, created_by_name text NOT NULL,
 created_at timestamptz NOT NULL DEFAULT now(), updated_at timestamptz NOT NULL DEFAULT now()
);
`);
await pool.query(`ALTER TABLE ticket_images ADD COLUMN IF NOT EXISTS message_id bigint REFERENCES ticket_messages(id)`);
for(const [name,enabled] of fieldDefaults) await pool.query('INSERT INTO support_fields(name,enabled) VALUES($1,$2) ON CONFLICT (name) DO NOTHING',[name,enabled]);
for(const k of settingKeys) await pool.query('INSERT INTO support_settings(key,value) VALUES($1,$2) ON CONFLICT (key) DO NOTHING',[k,settingDefaults[k]]);
for(const k of ruleKeys) await pool.query('INSERT INTO notification_rules(event_key,enabled) VALUES($1,true) ON CONFLICT (event_key) DO NOTHING',[k]);
for(const [oid,name] of seededAgents) await pool.query('INSERT INTO support_agents(oid,name) VALUES($1,$2) ON CONFLICT (oid) DO NOTHING',[oid,name]);
await pool.query('INSERT INTO support_users(oid,name,is_agent,is_admin) SELECT oid,name,true,$1::boolean FROM support_agents ON CONFLICT (oid) DO NOTHING',[adminOids.size===0]);
for(const oid of requesters) await pool.query('INSERT INTO support_users(oid) VALUES($1) ON CONFLICT (oid) DO NOTHING',[oid]);
for(const oid of adminOids) await pool.query("INSERT INTO support_users(oid,is_admin) VALUES($1,true) ON CONFLICT (oid) DO UPDATE SET is_admin=true,updated_at=now()",[oid]);
await pool.query(`INSERT INTO support_applications(name) SELECT DISTINCT t.application FROM tickets t WHERE NOT EXISTS (SELECT 1 FROM support_applications a WHERE lower(a.name)=lower(t.application))`);
let users=new Map(),agents=new Map(),fieldCfg=new Map(),rules=new Map(),settings=new Map();
const loadUsers=async()=>{
 const {rows}=await pool.query('SELECT oid,name,email,is_agent,is_admin,enabled FROM support_users');
 users=new Map(rows.map(r=>[String(r.oid).toLowerCase(),r]));
 agents=new Map(rows.filter(r=>r.is_agent&&r.enabled).map(r=>[String(r.oid).toLowerCase(),{name:r.name||String(r.oid),enabled:true}]));
};
const loadFields=async()=>{const {rows}=await pool.query('SELECT name,enabled FROM support_fields');fieldCfg=new Map(rows.map(r=>[r.name,r.enabled]));};
const loadRules=async()=>{const {rows}=await pool.query('SELECT event_key,enabled FROM notification_rules');rules=new Map(rows.map(r=>[r.event_key,r.enabled]));};
const loadSettings=async()=>{const {rows}=await pool.query('SELECT key,value FROM support_settings');settings=new Map(rows.map(r=>[r.key,r.value]));};
await loadUsers();await loadFields();await loadRules();await loadSettings();
const isAgent=oid=>typeof oid==='string'&&agents.has(oid.toLowerCase());
const enabledAgents=()=>[...agents].map(([oid,a])=>({oid,name:a.name}));
const userName=oid=>{if(!oid)return null;const key=String(oid).toLowerCase();const u=users.get(key);if(u&&(u.name||u.email))return u.name||u.email;return agents.get(key)?.name||null;};
if(!agents.size) throw Error('Registra al menos un responsable habilitado');
const present=r=>({...r,assignee_name:r.assignee_oid?userName(r.assignee_oid):null,next_action_name:r.next_action_oid?(r.next_action_oid===r.requester_oid?r.requester_name:userName(r.next_action_oid)||String(r.next_action_oid)):null,due_date:ymd(r.due_date),next_action_due:ymd(r.next_action_due)});
function ymd(d){if(d===undefined||d===null)return null;if(d instanceof Date)return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;return String(d).slice(0,10);}
const validDate=v=>{if(v===undefined||v===null||v==='')return null;if(typeof v!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(v)||Number.isNaN(Date.parse(v)))return false;return v;};
const textOrNull=(v,max)=>{if(v===undefined||v===null||v==='')return null;if(typeof v!=='string'||v.trim().length>max)return false;return v.trim();};
async function tx(fn){const db=await pool.connect();try{await db.query('BEGIN');const value=await fn(db);await db.query('COMMIT');return value;}catch(e){await db.query('ROLLBACK');throw e;}finally{db.release();}}
async function event(db,t,user,kind,message,internal=false){await db.query('INSERT INTO ticket_events(ticket_id,actor_oid,actor_name,kind,message,internal) VALUES($1,$2,$3,$4,$5,$6)',[t.id,user.oid,user.name,kind,message,internal]);}
async function logStatus(db,ticketId,status){await db.query('INSERT INTO ticket_status_log(ticket_id,status) VALUES($1,$2)',[ticketId,status]);}
async function notify(db,t,recipients,type,preview,actor,rule=null){
 if(rule&&rules.get(rule)===false)return;
 for(const oid of new Set(recipients.filter(Boolean))){
  const key=String(oid).toLowerCase();
  if(key===String(actor).toLowerCase())continue;
  const u=users.get(key);if(!u||!u.enabled)continue;
  await db.query('INSERT INTO ticket_notifications(ticket_id,recipient_oid,activity_type,preview) VALUES($1,$2,$3,$4)',[t.id,key,type,preview]);
 }
}
async function owned(db,id,user,lock=false){const {rows}=await db.query('SELECT * FROM tickets WHERE id=$1 AND ($2::boolean OR requester_oid=$3)'+(lock?' FOR UPDATE':''),[id,user.agent||user.admin,user.oid]);return rows[0];}
const validId=id=>/^\d{1,18}$/.test(id);
const maxImageBytes=4*1024*1024;
const imageSignatures={
 'image/png':b=>b[0]===0x89&&b[1]===0x50&&b[2]===0x4e&&b[3]===0x47,
 'image/jpeg':b=>b[0]===0xff&&b[1]===0xd8,
 'image/webp':b=>b.toString('latin1',0,4)==='RIFF'&&b.toString('latin1',8,12)==='WEBP',
 'image/gif':b=>b.toString('latin1',0,3)==='GIF'
};
function parseImage(value){
 const m=typeof value==='string'&&/^data:(image\/(?:png|jpeg|webp|gif));base64,([A-Za-z0-9+/=]+)$/.exec(value);
 if(!m)return null;
 const bytes=Buffer.from(m[2],'base64');
 if(!bytes.length||bytes.length>maxImageBytes||!imageSignatures[m[1]](bytes))return null;
 return {mime:m[1],bytes};
}
const app=express();
app.disable('x-powered-by');
app.use((req,res,next)=>{res.setHeader('Content-Security-Policy',"default-src 'self'; script-src 'self'; style-src 'self'; img-src 'self' blob:; frame-ancestors https://teams.microsoft.com https://*.teams.microsoft.com https://*.cloud.microsoft; base-uri 'none'; object-src 'none'");res.setHeader('X-Content-Type-Options','nosniff');next();});
app.use(express.json({limit:'12mb'}));
app.get('/health',(req,res)=>res.json({ok:true}));
app.use(express.static('public'));
async function verifyIamAccess(email){
 const url=`${iamBase}/iam/api/integrations/auth/access/verify`;
 const controller=new AbortController();
 const timer=setTimeout(()=>controller.abort(),8000);
 try{
  const r=await fetch(url,{method:'POST',headers:{Authorization:`Bearer ${iamCredential}`,'Content-Type':'application/json'},body:JSON.stringify({email}),signal:controller.signal});
  if(!r.ok) return {authorized:false};
  const data=await r.json().catch(()=>null);
  if(!data||typeof data.authorized!=='boolean') return {authorized:false};
  return data;
 }catch{return {authorized:false};}
 finally{clearTimeout(timer);}
}
app.use('/api',async(req,res,next)=>{
 res.setHeader('Cache-Control','no-store');
 try{
  const token=req.headers.authorization?.match(/^Bearer (\S+)$/i)?.[1];
  if(!token) return res.status(401).json({error:'Token requerido'});
  const {payload:p}=await jwtVerify(token,jwks,{issuer:`https://login.microsoftonline.com/${tenant}/v2.0`,audience:client,algorithms:['RS256'],requiredClaims:['exp','iat','oid','tid']});
  if(p.tid!==tenant||p.ver!=='2.0'||!String(p.scp||'').split(' ').includes('access_as_user')||!guid.test(p.oid)){console.error('API auth: token sin permisos, oid=',p.oid,'tid=',p.tid,'ver=',p.ver,'scp=',p.scp);return res.status(403).json({error:'Token sin permisos'});}
  const oid=p.oid.toLowerCase();
  const tokenEmail=typeof p.preferred_username==='string'?p.preferred_username:(typeof p.email==='string'?p.email:(typeof p.upn==='string'?p.upn:null));
  let row=users.get(oid);
  const email=(tokenEmail||row?.email||'').trim().toLowerCase();
  if(!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)){console.error('API auth: email inválido para oid',oid,'email=',email);return res.status(403).json({error:'Cuenta no autorizada'});}
  let iamName=p.name||p.preferred_username||row?.name||oid;
  if(iamEnabled){
   const iam=await verifyIamAccess(email);
   if(iam?.authorized!==true){console.error('API auth: IAM no autorizó a',email,'respuesta=',JSON.stringify(iam));return res.status(403).json({error:'Cuenta no autorizada'});}
   const u=iam.user&&typeof iam.user==='object'?iam.user:{};
   const iamEmail=typeof u.email==='string'&&u.email?u.email.trim().toLowerCase():email;
   const nameFromIam=[u.firstName,u.lastName].filter(v=>typeof v==='string'&&v.trim()).join(' ').trim();
   if(nameFromIam) iamName=nameFromIam;
   else if(row?.name) iamName=row.name;
   if(row){
    // Usuario en lista interna (especial): actualizar nombre/email desde IAM, conservar roles de la lista
    await pool.query('UPDATE support_users SET name=COALESCE(NULLIF($1,\'\'),name),email=COALESCE(NULLIF($2,\'\'),email),updated_at=now() WHERE oid=$3',[iamName,iamEmail,oid]);
    await loadUsers();
    row=users.get(oid);
   }
   // Si no esta en la lista: no crear fila; el usuario sera regular (agent=false, admin=false)
  }
  if(row){
   // En lista interna (usuario especial): verificar habilitado, usar roles de la lista
   if(!row.enabled) return res.status(403).json({error:'Cuenta no autorizada'});
   req.user={oid,name:p.name||row.name||iamName||p.preferred_username||oid,email:email||row.email||null,agent:row.is_agent,admin:row.is_admin};
  }else{
   // No esta en la lista interna
   if(!iamEnabled){console.error('API auth: usuario no registrado y IAM deshabilitado, oid=',oid);return res.status(403).json({error:'Cuenta no autorizada'});}
   // Usuario regular: autorizado por IAM, sin roles especiales
   req.user={oid,name:iamName,email:email,agent:false,admin:false};
  }
  next();
 }catch{return res.status(401).json({error:'Token inválido o expirado'});}
});
app.use('/api',(req,res,next)=>{res.on('finish',()=>console.log('API',req.method,req.path,'->',res.statusCode,'user=',req.user?.oid||'-'));next();});
const requireAdmin=(req,res,next)=>req.user.admin?next():res.status(403).json({error:'Solo administradores'});
const requireAgent=(req,res,next)=>req.user.agent?next():res.status(403).json({error:'Solo desarrolladores'});
app.get('/api/me',(req,res)=>res.json({...req.user,agents:enabledAgents()}));
app.get('/api/config',(req,res)=>res.json({
 fields:[...fieldCfg].filter(([,enabled])=>enabled).map(([name])=>name),
 kinds,impacts,levels,statuses,terminal:[...terminal],
 fieldLabels:FIELD_LABEL
}));
app.get('/api/agents',(req,res)=>res.json(enabledAgents()));

/* ---------- Usuarios y perfiles ---------- */
app.get('/api/users',requireAdmin,(req,res)=>{
 res.json([...users].map(([oid,u])=>({oid,name:u.name,email:u.email,is_agent:u.is_agent,is_admin:u.is_admin,enabled:u.enabled})));
});
app.post('/api/users',requireAdmin,async(req,res)=>{
 const {oid,name,email,is_agent,is_admin}=req.body??{};
 if(typeof oid!=='string'||!guid.test(oid.toLowerCase())||/^0{8}-/.test(oid)||typeof is_agent!=='boolean'||typeof is_admin!=='boolean')return res.status(400).json({error:'Datos inválidos'});
 const n=textOrNull(name,100),e=textOrNull(email,200);
 if(n===false||e===false||(e&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e)))return res.status(400).json({error:'Datos inválidos'});
 const {rows}=await pool.query('INSERT INTO support_users(oid,name,email,is_agent,is_admin) VALUES($1,$2,$3,$4,$5) ON CONFLICT (oid) DO NOTHING RETURNING oid',[oid.toLowerCase(),n||'',e,is_agent,is_admin]);
 if(!rows.length)return res.status(409).json({error:'Ese Object ID ya está registrado'});
 await loadUsers();res.status(201).json({ok:true});
});
app.patch('/api/users/:oid',requireAdmin,async(req,res)=>{
 const oid=String(req.params.oid).toLowerCase();
 if(!guid.test(oid))return res.status(400).json({error:'Object ID inválido'});
 const cur=users.get(oid);if(!cur)return res.status(404).json({error:'Usuario no encontrado'});
 const b=req.body??{};
 const next={...cur};
 if(Object.prototype.hasOwnProperty.call(b,'name')){const v=textOrNull(b.name,100);if(v===false)return res.status(400).json({error:'Nombre inválido'});next.name=v||'';}
 if(Object.prototype.hasOwnProperty.call(b,'email')){const v=textOrNull(b.email,200);if(v===false||(v&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v)))return res.status(400).json({error:'Email inválido'});next.email=v;}
 for(const k of ['is_agent','is_admin','enabled']){if(Object.prototype.hasOwnProperty.call(b,k)){if(typeof b[k]!=='boolean')return res.status(400).json({error:'Datos inválidos'});next[k]=b[k];}}
 if(cur.enabled&&cur.is_agent&&!(next.enabled&&next.is_agent)&&![...users].some(([id,u])=>id!==oid&&u.enabled&&u.is_agent))return res.status(409).json({error:'Debe quedar al menos un responsable habilitado'});
 if(cur.enabled&&cur.is_admin&&!(next.enabled&&next.is_admin)&&![...users].some(([id,u])=>id!==oid&&u.enabled&&u.is_admin))return res.status(409).json({error:'Debe quedar al menos un administrador habilitado'});
 await pool.query('UPDATE support_users SET name=$1,email=$2,is_agent=$3,is_admin=$4,enabled=$5,updated_at=now() WHERE oid=$6',[next.name,next.email,next.is_agent,next.is_admin,next.enabled,oid]);
 await loadUsers();res.json({ok:true});
});

/* ---------- Aplicaciones ---------- */
app.get('/api/applications',async(req,res)=>{
 const {rows}=await pool.query('SELECT id,name,enabled FROM support_applications ORDER BY lower(name)');
 res.json(rows.filter(r=>req.user.agent||req.user.admin||r.enabled).map(r=>({id:String(r.id),name:r.name,enabled:r.enabled})));
});
app.post('/api/applications',requireAdmin,async(req,res)=>{
 const name=req.body?.name;
 if(typeof name!=='string'||!name.trim()||name.trim().length>100)return res.status(400).json({error:'Datos inválidos'});
 const {rows}=await pool.query('INSERT INTO support_applications(name) SELECT $1 WHERE NOT EXISTS (SELECT 1 FROM support_applications WHERE lower(name)=lower($1)) RETURNING id',[name.trim()]);
 if(!rows.length)return res.status(409).json({error:'Esa aplicación ya está en la lista'});
 res.status(201).json({ok:true});
});
app.patch('/api/applications/:id',requireAdmin,async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const {rows:[cur]}=await pool.query('SELECT id,name,enabled FROM support_applications WHERE id=$1',[req.params.id]);
 if(!cur)return res.status(404).json({error:'Aplicación no encontrada'});
 const {name,enabled}=req.body??{};
 const nextName=name===undefined?cur.name:name;
 const nextEnabled=enabled===undefined?cur.enabled:enabled;
 if(typeof nextName!=='string'||!nextName.trim()||nextName.trim().length>100||typeof nextEnabled!=='boolean')return res.status(400).json({error:'Datos inválidos'});
 const dup=await pool.query('SELECT 1 FROM support_applications WHERE lower(name)=lower($1) AND id<>$2',[nextName.trim(),cur.id]);
 if(dup.rowCount)return res.status(409).json({error:'Esa aplicación ya está en la lista'});
 await pool.query('UPDATE support_applications SET name=$1,enabled=$2,updated_at=now() WHERE id=$3',[nextName.trim(),nextEnabled,cur.id]);
 res.json({ok:true});
});

/* ---------- Configuración ---------- */
app.patch('/api/fields/:name',requireAdmin,async(req,res)=>{
 const name=String(req.params.name);
 if(!fieldCfg.has(name)||typeof req.body?.enabled!=='boolean')return res.status(400).json({error:'Datos inválidos'});
 await pool.query('UPDATE support_fields SET enabled=$1 WHERE name=$2',[req.body.enabled,name]);
 await loadFields();res.json({ok:true});
});
app.get('/api/settings',requireAdmin,(req,res)=>res.json({
 settings:Object.fromEntries(settingKeys.map(k=>[k,Number(settings.get(k)||settingDefaults[k])])),
 rules:Object.fromEntries(ruleKeys.map(k=>[k,rules.get(k)!==false]))
}));
app.patch('/api/settings',requireAdmin,async(req,res)=>{
 const b=req.body??{};
 const nextSettings={...Object.fromEntries(settingKeys.map(k=>[k,Number(settings.get(k)||settingDefaults[k])]))};
 const nextRules={...Object.fromEntries(ruleKeys.map(k=>[k,rules.get(k)!==false]))};
 if(b.settings!==undefined){
  if(typeof b.settings!=='object'||!b.settings)return res.status(400).json({error:'Datos inválidos'});
  for(const [k,v] of Object.entries(b.settings)){
   if(!settingKeys.includes(k)||typeof v!=='number'||!Number.isFinite(v)||v<1||v>720)return res.status(400).json({error:'Los plazos deben estar entre 1 y 720 horas'});
   nextSettings[k]=Math.round(v);
  }
 }
 if(b.rules!==undefined){
  if(typeof b.rules!=='object'||!b.rules)return res.status(400).json({error:'Datos inválidos'});
  for(const [k,v] of Object.entries(b.rules)){
   if(!ruleKeys.includes(k)||typeof v!=='boolean')return res.status(400).json({error:'Regla inválida'});
   nextRules[k]=v;
  }
 }
 for(const k of settingKeys)await pool.query('UPDATE support_settings SET value=$1 WHERE key=$2',[String(nextSettings[k]),k]);
 for(const k of ruleKeys)await pool.query('UPDATE notification_rules SET enabled=$1 WHERE event_key=$2',[nextRules[k],k]);
 await loadSettings();await loadRules();
 res.json({ok:true});
});

/* ---------- Solicitudes ---------- */
app.get('/api/tickets',async(req,res)=>{
 const v=String(req.query.view||req.query.scope||'');
 const me=req.user;
 let rows=[];
 if(v==='all'){if(!me.agent&&!me.admin)return res.status(403).json({error:'Solo desarrolladores'});({rows}=await pool.query('SELECT * FROM tickets WHERE status=ANY($1) ORDER BY array_position($1::text[],status), id DESC LIMIT 200',[requesterOpenStatuses]));}
 else if(v==='unassigned'){if(!me.agent)return res.status(403).json({error:'Solo desarrolladores'});({rows}=await pool.query('SELECT * FROM tickets WHERE assignee_oid IS NULL AND status=ANY($1) ORDER BY id DESC LIMIT 200',[activeStatuses]));}
 else if(v==='assigned'){if(!me.agent)return res.status(403).json({error:'Solo desarrolladores'});({rows}=await pool.query('SELECT * FROM tickets WHERE assignee_oid=$1 AND status=ANY($2) ORDER BY id DESC LIMIT 200',[me.oid,activeStatuses]));}
 else if(v==='action'){if(!me.agent)return res.status(403).json({error:'Solo desarrolladores'});({rows}=await pool.query('SELECT * FROM tickets WHERE next_action_oid=$1 AND status=ANY($2) ORDER BY next_action_due NULLS LAST, id DESC LIMIT 200',[me.oid,activeStatuses]));}
 else if(v==='waiting'){if(!me.agent)return res.status(403).json({error:'Solo desarrolladores'});({rows}=await pool.query('SELECT * FROM tickets WHERE next_action_oid=requester_oid AND status=ANY($1) ORDER BY next_action_due NULLS LAST, id DESC LIMIT 200',[activeStatuses]));}
 else if(v==='scheduled'){if(!me.agent)return res.status(403).json({error:'Solo desarrolladores'});({rows}=await pool.query("SELECT * FROM tickets WHERE status='Programada' ORDER BY due_date NULLS LAST, id DESC LIMIT 200"));}
 else if(v==='history'){({rows}=await pool.query('SELECT * FROM tickets WHERE requester_oid=$1 AND status=ANY($2) ORDER BY id DESC LIMIT 200',[me.oid,[...terminal]]));}
 else if(v==='response'){({rows}=await pool.query("SELECT * FROM tickets WHERE requester_oid=$1 AND next_action_oid=$1 AND status='Esperando al solicitante' ORDER BY next_action_due NULLS LAST, id DESC LIMIT 200",[me.oid]));}
 else if(v==='validation'){({rows}=await pool.query("SELECT * FROM tickets WHERE requester_oid=$1 AND next_action_oid=$1 AND status='Resuelta' ORDER BY next_action_due NULLS LAST, id DESC LIMIT 200",[me.oid]));}
 else{({rows}=await pool.query('SELECT * FROM tickets WHERE requester_oid=$1 AND status=ANY($2) ORDER BY id DESC LIMIT 200',[me.oid,activeStatuses]));}
 res.json(rows.map(present));
});
app.get('/api/ticket-counts',async(req,res)=>{
 const me=req.user;
 if(!me.agent){
  const [mine,response,validation]=await Promise.all([
   pool.query('SELECT count(*)::int AS n FROM tickets WHERE requester_oid=$1 AND status=ANY($2)',[me.oid,requesterOpenStatuses]),
   pool.query("SELECT count(*)::int AS n FROM tickets WHERE requester_oid=$1 AND next_action_oid=$1 AND status='Esperando al solicitante'",[me.oid]),
   pool.query("SELECT count(*)::int AS n FROM tickets WHERE requester_oid=$1 AND next_action_oid=$1 AND status='Resuelta'",[me.oid])
  ]);
  return res.json({mine:mine.rows[0].n,response:response.rows[0].n,validation:validation.rows[0].n});
 }
 const [all,unassigned,assigned,action,waiting,scheduled,mine,response,validation]=await Promise.all([
  pool.query('SELECT count(*)::int AS n FROM tickets WHERE status=ANY($1)',[requesterOpenStatuses]),
  pool.query('SELECT count(*)::int AS n FROM tickets WHERE assignee_oid IS NULL AND status=ANY($1)',[activeStatuses]),
  pool.query('SELECT count(*)::int AS n FROM tickets WHERE assignee_oid=$1 AND status=ANY($2)',[me.oid,activeStatuses]),
  pool.query('SELECT count(*)::int AS n FROM tickets WHERE next_action_oid=$1 AND status=ANY($2)',[me.oid,activeStatuses]),
  pool.query('SELECT count(*)::int AS n FROM tickets WHERE next_action_oid=requester_oid AND status=ANY($1)',[activeStatuses]),
  pool.query("SELECT count(*)::int AS n FROM tickets WHERE status='Programada'"),
  pool.query('SELECT count(*)::int AS n FROM tickets WHERE requester_oid=$1 AND status=ANY($2)',[me.oid,requesterOpenStatuses]),
  pool.query("SELECT count(*)::int AS n FROM tickets WHERE requester_oid=$1 AND next_action_oid=$1 AND status='Esperando al solicitante'",[me.oid]),
  pool.query("SELECT count(*)::int AS n FROM tickets WHERE requester_oid=$1 AND next_action_oid=$1 AND status='Resuelta'",[me.oid])
 ]);
 res.json({all:all.rows[0].n,unassigned:unassigned.rows[0].n,assigned:assigned.rows[0].n,action:action.rows[0].n,waiting:waiting.rows[0].n,scheduled:scheduled.rows[0].n,mine:mine.rows[0].n,response:response.rows[0].n,validation:validation.rows[0].n});
});
app.get('/api/tickets/:id',async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const t=await owned(pool,req.params.id,req.user);if(!t)return res.status(404).json({error:'Solicitud no encontrada'});
 const staff=req.user.agent||req.user.admin;
 const {rows:events}=await pool.query('SELECT id,actor_name,kind,message,internal,created_at FROM ticket_events WHERE ticket_id=$1'+(staff?'':' AND internal=false')+' ORDER BY id',[t.id]);
 const {rows:msgs}=await pool.query('SELECT id,author_oid,author_name,kind,message,created_at FROM ticket_messages WHERE ticket_id=$1'+(staff?'':" AND kind<>'internal_note'")+' ORDER BY id',[t.id]);
 const {rows:imgs}=await pool.query('SELECT id,message_id,mime FROM ticket_images WHERE ticket_id=$1 ORDER BY id',[t.id]);
 const images=imgs.map(i=>({id:String(i.id),mime:i.mime,message_id:i.message_id?String(i.message_id):null}));
 const messages=msgs.map(m=>({...m,id:String(m.id),images:images.filter(i=>i.message_id===String(m.id))}));
 const ticketImages=images.filter(i=>!i.message_id);
 const data={ticket:{...present(t),images:ticketImages},history:events,messages};
 if(staff){
  const {rows:subtasks}=await pool.query('SELECT id,title,done,created_at,completed_at FROM ticket_subtasks WHERE ticket_id=$1 ORDER BY id',[t.id]);
  const {rows:timeLogs}=await pool.query('SELECT l.id,l.agent_oid,COALESCE(u.name,l.agent_oid::text) AS agent_name,l.minutes,l.note,l.work_date,l.created_at FROM ticket_time_logs l LEFT JOIN support_users u ON u.oid=l.agent_oid WHERE l.ticket_id=$1 ORDER BY l.id DESC',[t.id]);
  data.subtasks=subtasks.map(s=>({...s,id:String(s.id)}));
  data.timeLogs=timeLogs.map(l=>({...l,id:String(l.id),work_date:ymd(l.work_date)}));
  data.totalMinutes=timeLogs.reduce((a,l)=>a+l.minutes,0);
 }
 const {rows:links}=await pool.query(`SELECT t.id,t.title,t.status,t.application FROM ticket_links l JOIN tickets t ON t.id=CASE WHEN l.ticket_id=$1 THEN l.related_id ELSE l.ticket_id END WHERE l.ticket_id=$1 OR l.related_id=$1 ORDER BY l.created_at`,[t.id]);
 data.links=links.map(l=>({...l,id:String(l.id)}));
 res.json(data);
});
app.get('/api/tickets/:id/images/:imageId',async(req,res)=>{
 if(!validId(req.params.id)||!validId(req.params.imageId))return res.status(400).json({error:'ID inválido'});
 const t=await owned(pool,req.params.id,req.user);if(!t)return res.status(404).json({error:'Solicitud no encontrada'});
 const {rows:[image]}=await pool.query('SELECT mime,bytes FROM ticket_images WHERE id=$1 AND ticket_id=$2',[req.params.imageId,t.id]);
 if(!image)return res.status(404).json({error:'Imagen no encontrada'});
 res.setHeader('Content-Type',image.mime);
 res.setHeader('Content-Disposition','inline');
 res.setHeader('Cache-Control','private, max-age=300');
 res.send(image.bytes);
});
app.post('/api/tickets',async(req,res)=>{
 console.log('POST /api/tickets by',req.user?.oid,req.user?.name,'agent=',req.user?.agent,'admin=',req.user?.admin);
 const b=req.body??{};
 const {application,title,description,images}=b;
 if(![application,title,description].every((v,i)=>typeof v==='string'&&v.trim()&&v.trim().length<=[100,160,4000][i])){console.error('POST /api/tickets: campos base inválidos',JSON.stringify({application,title,description}));return res.status(400).json({error:'Campos inválidos'});}
 const cls={};
 for(const [name,list] of [['kind',kinds],['impact',impacts],['urgency',levels]]){
  if(fieldCfg.get(name)){if(!list.includes(b[name])){console.error('POST /api/tickets: selección inválida',name,b[name]);return res.status(400).json({error:'Selecciona '+FIELD_LABEL[name]+' válido'});}cls[name]=b[name];}
  else cls[name]=null;
 }
 for(const name of ['module','contract','department']){
  if(fieldCfg.get(name)){const v=textOrNull(b[name],100);if(v===false){console.error('POST /api/tickets: dato inválido',name,b[name]);return res.status(400).json({error:'Dato inválido en '+FIELD_LABEL[name]});}cls[name]=v;}
  else cls[name]=null;
 }
 if(images!==undefined&&!Array.isArray(images)){console.error('POST /api/tickets: imágenes no array');return res.status(400).json({error:'Imágenes inválidas'});}
 const list=images||[];
 if(list.length>2){console.error('POST /api/tickets: demasiadas imágenes',list.length);return res.status(400).json({error:'Máximo 2 imágenes por solicitud'});}
 const pics=list.map(parseImage);
 if(pics.some(p=>!p)){console.error('POST /api/tickets: imagen inválida');return res.status(400).json({error:'Cada imagen debe ser PNG, JPG, WEBP o GIF y pesar menos de 4 MB'});}
 try{
  const t=await tx(async db=>{
   const {rows:[t]}=await db.query('INSERT INTO tickets(requester_oid,requester_name,application,title,description,kind,module,contract,department,impact,urgency) VALUES($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11) RETURNING *',[req.user.oid,req.user.name,application.trim(),title.trim(),description.trim(),cls.kind,cls.module,cls.contract,cls.department,cls.impact,cls.urgency]);
   await logStatus(db,t.id,t.status);
   for(const p of pics)await db.query('INSERT INTO ticket_images(ticket_id,mime,bytes) VALUES($1,$2,$3)',[t.id,p.mime,p.bytes]);
   await db.query('INSERT INTO support_applications(name) SELECT $1 WHERE NOT EXISTS (SELECT 1 FROM support_applications WHERE lower(name)=lower($1))',[application.trim()]);
   await event(db,t,req.user,'created',pics.length?`Solicitud registrada con ${pics.length} ${pics.length===1?'imagen':'imágenes'}.`:'Solicitud registrada.');
   const critical=t.urgency==='Crítica';
   await notify(db,t,enabledAgents().map(a=>a.oid),critical?'ticketCritical':'ticketCreated',critical?`Solicitud crítica #${t.id} requiere atención.`:'Nueva solicitud pendiente de atención.',req.user.oid,critical?'critical':'created');
   return t;
  });
  console.log('POST /api/tickets: creado id=',t.id,'por',req.user.oid);
  res.status(201).json({id:t.id});
 }catch(err){console.error('POST /api/tickets: ERROR',err.message,err.stack);res.status(500).json({error:'Error al registrar la solicitud: '+err.message});}
});
app.patch('/api/tickets/:id',requireAgent,async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const b=req.body??{};
 const result=await tx(async db=>{
  const t=await owned(db,req.params.id,req.user,true);if(!t)return {code:404,error:'Solicitud no encontrada'};
  const n={...t};
  const has=k=>Object.prototype.hasOwnProperty.call(b,k);
  if(has('status')){if(!statuses.includes(b.status))return {code:400,error:'Estado inválido'};n.status=b.status;}
  if(has('assignee_oid')){if(!(b.assignee_oid===null||isAgent(b.assignee_oid)))return {code:400,error:'Responsable inválido'};n.assignee_oid=b.assignee_oid;}
  if(has('priority')){if(!(b.priority===null||levels.includes(b.priority)))return {code:400,error:'Prioridad inválida'};n.priority=b.priority;}
  if(has('due_date')){const v=validDate(b.due_date);if(v===false)return {code:400,error:'Fecha comprometida inválida'};n.due_date=v;}
  if(has('root_cause')){const v=textOrNull(b.root_cause,2000);if(v===false)return {code:400,error:'Causa raíz inválida'};n.root_cause=v;}
  if(has('derived_dev')){if(typeof b.derived_dev!=='boolean')return {code:400,error:'Dato inválido'};n.derived_dev=b.derived_dev;}
  if(has('kind')){if(!(b.kind===null||kinds.includes(b.kind)))return {code:400,error:'Tipo inválido'};n.kind=b.kind;}
  if(has('impact')){if(!(b.impact===null||impacts.includes(b.impact)))return {code:400,error:'Impacto inválido'};n.impact=b.impact;}
  if(has('urgency')){if(!(b.urgency===null||levels.includes(b.urgency)))return {code:400,error:'Urgencia inválida'};n.urgency=b.urgency;}
  for(const k of ['module','contract','department']){if(has(k)){const v=textOrNull(b[k],100);if(v===false)return {code:400,error:'Dato inválido'};n[k]=v;}}
  if(has('next_action_oid')){const v=b.next_action_oid;if(!(v===null||isAgent(v)||v===t.requester_oid))return {code:400,error:'Responsable de próxima acción inválido'};n.next_action_oid=v;}
  if(has('next_action_note')){const v=textOrNull(b.next_action_note,1000);if(v===false)return {code:400,error:'Próxima acción inválida'};n.next_action_note=v;}
  if(has('next_action_due')){const v=validDate(b.next_action_due);if(v===false)return {code:400,error:'Fecha límite inválida'};n.next_action_due=v;}
  if(n.assignee_oid&&n.status==='Recibida'&&has('assignee_oid')&&b.assignee_oid)n.status='Asignada';
  if(!n.assignee_oid&&n.status==='Asignada')n.status='Recibida';
  const reason=typeof b.reason==='string'?b.reason.trim().slice(0,1000):'';
  if((n.status==='Rechazada'||n.status==='Cancelada')&&n.status!==t.status&&!reason)return {code:400,error:'Indica el motivo de '+(n.status==='Rechazada'?'rechazo':'cancelación')};
  if(terminal.has(n.status)){n.next_action_oid=null;n.next_action_note=null;n.next_action_due=null;}
  else if(n.status==='Esperando al solicitante'&&!has('next_action_oid')){n.next_action_oid=t.requester_oid;if(!n.next_action_note)n.next_action_note='Información solicitada al solicitante.';}
  let resolved=t.resolved_at,closed=t.closed_at;
  if(n.status==='Resuelta'&&t.status!=='Resuelta')resolved=new Date();
  if(t.status==='Resuelta'&&n.status!=='Resuelta')resolved=null;
  if(terminal.has(n.status)&&!terminal.has(t.status))closed=new Date();
  if(!terminal.has(n.status))closed=null;
  const changes=[];
  if(t.status!==n.status)changes.push(`Estado: ${t.status} → ${n.status}`);
  if(String(t.assignee_oid||'')!==String(n.assignee_oid||''))changes.push(`Responsable: ${userName(t.assignee_oid)||'Sin asignar'} → ${userName(n.assignee_oid)||'Sin asignar'}`);
  if((t.priority||'')!==(n.priority||''))changes.push(`Prioridad: ${t.priority||'Sin definir'} → ${n.priority||'Sin definir'}`);
  if(ymd(t.due_date)!==ymd(n.due_date))changes.push(`Fecha comprometida: ${ymd(t.due_date)||'Sin fecha'} → ${ymd(n.due_date)||'Sin fecha'}`);
  if((t.root_cause||'')!==(n.root_cause||''))changes.push('Causa raíz actualizada.');
  if(t.derived_dev!==n.derived_dev)changes.push(n.derived_dev?'Derivada a desarrollo.':'Derivación a desarrollo quitada.');
  for(const [k,label] of [['kind','Tipo'],['module','Módulo'],['contract','Contrato'],['department','Departamento'],['impact','Impacto'],['urgency','Urgencia']]){
   if((t[k]||'')!==(n[k]||''))changes.push(`${label}: ${t[k]||'Sin definir'} → ${n[k]||'Sin definir'}`);
  }
  const naChanged=String(t.next_action_oid||'')!==String(n.next_action_oid||'')||(t.next_action_note||'')!==(n.next_action_note||'')||ymd(t.next_action_due)!==ymd(n.next_action_due);
  if(naChanged)changes.push(n.next_action_oid?`Próxima acción: ${n.next_action_oid===t.requester_oid?t.requester_name:userName(n.next_action_oid)||'—'}${n.next_action_due?' (vence '+n.next_action_due+')':''}${n.next_action_note?': '+n.next_action_note.slice(0,200):''}`:'Próxima acción: sin definir');
  if((n.status==='Rechazada'||n.status==='Cancelada')&&n.status!==t.status&&reason)changes.push(`Motivo: ${reason}`);
  if(!changes.length)return {code:200};
  await db.query('UPDATE tickets SET status=$1,assignee_oid=$2,priority=$3,due_date=$4,root_cause=$5,derived_dev=$6,kind=$7,module=$8,contract=$9,department=$10,impact=$11,urgency=$12,next_action_oid=$13,next_action_note=$14,next_action_due=$15,resolved_at=$16,closed_at=$17,updated_at=now(),first_response_at=COALESCE(first_response_at,now()) WHERE id=$18',[n.status,n.assignee_oid,n.priority,n.due_date,n.root_cause,n.derived_dev,n.kind,n.module,n.contract,n.department,n.impact,n.urgency,n.next_action_oid,n.next_action_note,n.next_action_due,resolved,closed,t.id]);
  if(t.status!==n.status)await logStatus(db,t.id,n.status);
  await event(db,t,req.user,'updated',changes.join('\n'));
  await notify(db,t,[t.requester_oid],'ticketUpdated',`Solicitud #${t.id} actualizada.`,req.user.oid,'updated');
  if(String(t.assignee_oid||'')!==String(n.assignee_oid||''))await notify(db,t,[n.assignee_oid].filter(x=>x!==t.requester_oid),'ticketAssigned',`Se te asignó la solicitud #${t.id}.`,req.user.oid,'assigned');
  if(n.priority==='Crítica'&&t.priority!=='Crítica')await notify(db,t,enabledAgents().map(a=>a.oid).filter(x=>String(x)!==String(n.assignee_oid)),'ticketCritical',`Solicitud crítica #${t.id} requiere atención.`,req.user.oid,'critical');
  return {code:200};
 });
 if(result.code!==200)return res.status(result.code).json({error:result.error});
 res.json({ok:true});
});
app.post('/api/tickets/:id/messages',async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const b=req.body??{};
 const message=typeof b.message==='string'?b.message.trim():'';
 if(!message||message.length>4000)return res.status(400).json({error:'Mensaje inválido'});
 const due=validDate(b.due_date);if(due===false)return res.status(400).json({error:'Fecha límite inválida'});
 const list=b.images??[];
 if(!Array.isArray(list)||list.length>2)return res.status(400).json({error:'Máximo 2 imágenes por mensaje'});
 const pics=list.map(parseImage);if(pics.some(p=>!p))return res.status(400).json({error:'Cada imagen debe ser PNG, JPG, WEBP o GIF y pesar menos de 4 MB'});
 const agentKinds=['comment','info_request','test_request','validation_request','internal_note','resolution'];
 if(req.user.agent&&b.kind!==undefined&&!agentKinds.includes(b.kind))return res.status(400).json({error:'Tipo de mensaje inválido'});
 const result=await tx(async db=>{
  const t=await owned(db,req.params.id,req.user,true);
  if(!t)return {code:404,error:'Solicitud no encontrada'};
  if(terminal.has(t.status))return {code:409,error:'La solicitud está cerrada. Debe reabrirse para continuar.'};
  let kind='comment',status=t.status,resolved=t.resolved_at,next=t.next_action_oid,note=t.next_action_note,nextDue=t.next_action_due;
  const internal=req.user.agent&&b.kind==='internal_note';
  const notif=[];
  let eventMsg='Comentario agregado.';
  if(req.user.agent){
   kind=b.kind||'comment';
   if(kind==='info_request'||kind==='test_request'){
    status='Esperando al solicitante';next=t.requester_oid;note=message.slice(0,1000);nextDue=due;
    eventMsg=kind==='info_request'?'Solicitud de información enviada al solicitante.':'Solicitud de prueba enviada al solicitante.';
    notif.push([t.requester_oid,'ticketActionRequested',`Solicitud #${t.id}: se requiere tu respuesta.`,'action_requested']);
   }else if(kind==='validation_request'){
    status='Resuelta';resolved=t.resolved_at||new Date();next=t.requester_oid;note=message.slice(0,1000);nextDue=due;
    eventMsg='Solución enviada para validación del solicitante.';
    notif.push([t.requester_oid,'ticketValidation',`Solicitud #${t.id}: valida la solución entregada.`,'validation']);
   }else if(kind==='resolution'){
    status='Resuelta';resolved=t.resolved_at||new Date();
    if(b.requires_validation){next=t.requester_oid;note=message.slice(0,1000)||'Validar la solución entregada.';nextDue=due;eventMsg='Resolución comunicada; pendiente de validación.';notif.push([t.requester_oid,'ticketValidation',`Solicitud #${t.id}: valida la solución entregada.`,'validation']);}
    else{next=null;note=null;nextDue=null;eventMsg='Solicitud resuelta.';notif.push([t.requester_oid,'ticketUpdated',`Solicitud #${t.id} resuelta.`,'updated']);}
   }else if(kind==='internal_note'){eventMsg='Nota interna agregada.';}
   else{notif.push([t.requester_oid,'ticketComment',`Nuevo comentario en solicitud #${t.id}.`,'comment']);}
  }else{
   const to=t.assignee_oid?[t.assignee_oid]:enabledAgents().map(a=>a.oid);
   if(t.next_action_oid===req.user.oid){
    kind='requester_reply';eventMsg='Respuesta del solicitante.';
    if(t.status==='Esperando al solicitante'){
     status='En atención';next=null;note=null;nextDue=null;
    }else if(t.status==='Resuelta'){
     status=t.assignee_oid?'En atención':'Recibida';next=t.assignee_oid||null;note=null;nextDue=null;resolved=null;
    }else{
     next=t.assignee_oid||null;note=null;nextDue=null;
    }
    notif.push(...to.map(oid=>[oid,'ticketRequesterReply',`El solicitante respondió en la solicitud #${t.id}.`,'requester_reply']));
   }else{
    kind='comment';eventMsg='Comentario del solicitante.';
    notif.push(...to.map(oid=>[oid,'ticketComment',`Nuevo comentario en solicitud #${t.id}.`,'comment']));
   }
  }
  const {rows:[m]}=await db.query('INSERT INTO ticket_messages(ticket_id,author_oid,author_name,kind,message) VALUES($1,$2,$3,$4,$5) RETURNING id',[t.id,req.user.oid,req.user.name,kind,message]);
  for(const p of pics)await db.query('INSERT INTO ticket_images(ticket_id,message_id,mime,bytes) VALUES($1,$2,$3,$4)',[t.id,m.id,p.mime,p.bytes]);
  const statusChanged=status!==t.status;
  await db.query('UPDATE tickets SET status=$1,resolved_at=$2,next_action_oid=$3,next_action_note=$4,next_action_due=$5,updated_at=now(),first_response_at=CASE WHEN $6::boolean THEN COALESCE(first_response_at,now()) ELSE first_response_at END WHERE id=$7',[status,resolved,next,note,nextDue,req.user.agent&&!internal,t.id]);
  if(statusChanged)await logStatus(db,t.id,status);
  await event(db,t,req.user,internal?'internal_note':(kind==='comment'?'comment':'updated'),eventMsg,internal);
  for(const [oid,type,preview,rule] of notif)await notify(db,t,[oid],type,preview,req.user.oid,rule);
  return {code:201};
 });
 if(result.code!==201)return res.status(result.code).json({error:result.error});
 res.status(201).json({ok:true});
});
app.post('/api/tickets/:id/accept',async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const result=await tx(async db=>{
  const t=await owned(db,req.params.id,req.user,true);
  if(!t)return {code:404,error:'Solicitud no encontrada'};
  if(t.requester_oid!==req.user.oid)return {code:403,error:'Solo el solicitante puede validar la solución'};
  if(t.status!=='Resuelta')return {code:409,error:'La solicitud no está pendiente de validación'};
  await db.query("UPDATE tickets SET status='Cerrada',closed_at=now(),next_action_oid=NULL,next_action_note=NULL,next_action_due=NULL,updated_at=now() WHERE id=$1",[t.id]);
  await logStatus(db,t.id,'Cerrada');
  await event(db,t,req.user,'updated','Solución validada por el solicitante. La solicitud se cerró.');
  await notify(db,t,[t.assignee_oid],'ticketUpdated',`El solicitante validó la solución de la solicitud #${t.id}.`,req.user.oid,'updated');
  return {code:200};
 });
 if(result.code!==200)return res.status(result.code).json({error:result.error});
 res.json({ok:true});
});
app.post('/api/tickets/:id/cancel',async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const reason=typeof req.body?.reason==='string'?req.body.reason.trim():'';
 if(!reason||reason.length>1000)return res.status(400).json({error:'Indica el motivo de la cancelación'});
 const result=await tx(async db=>{
  const t=await owned(db,req.params.id,req.user,true);
  if(!t)return {code:404,error:'Solicitud no encontrada'};
  if(terminal.has(t.status))return {code:409,error:'La solicitud ya está cerrada'};
  await db.query("UPDATE tickets SET status='Cancelada',closed_at=now(),next_action_oid=NULL,next_action_note=NULL,next_action_due=NULL,updated_at=now() WHERE id=$1",[t.id]);
  await logStatus(db,t.id,'Cancelada');
  await event(db,t,req.user,'updated',`Solicitud cancelada.\nMotivo: ${reason}`);
  const recipients=req.user.oid===t.requester_oid?(t.assignee_oid?[t.assignee_oid]:enabledAgents().map(a=>a.oid)):[t.requester_oid];
  await notify(db,t,recipients,'ticketUpdated',`Solicitud #${t.id} cancelada.`,req.user.oid,'updated');
  return {code:200};
 });
 if(result.code!==200)return res.status(result.code).json({error:result.error});
 res.json({ok:true});
});
app.post('/api/tickets/:id/reopen',async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const reason=typeof req.body?.reason==='string'?req.body.reason.trim():'';
 if(!reason||reason.length>1000)return res.status(400).json({error:'Indica el motivo de la reapertura'});
 const result=await tx(async db=>{
  const t=await owned(db,req.params.id,req.user,true);
  if(!t)return {code:404,error:'Solicitud no encontrada'};
  if(req.user.oid===t.requester_oid&&t.status!=='Resuelta')return {code:409,error:'Solo puedes reabrir una solicitud resuelta pendiente de validación'};
  if(t.status!=='Resuelta'&&t.status!=='Cerrada'&&t.status!=='Rechazada'&&t.status!=='Cancelada')return {code:409,error:'Solo se puede reabrir una solicitud resuelta o cerrada'};
  const status=t.assignee_oid?'En atención':'Recibida';
  const next=t.assignee_oid||null;
  await db.query('UPDATE tickets SET status=$1,resolved_at=NULL,closed_at=NULL,reopened_count=reopened_count+1,next_action_oid=$2,next_action_note=$3,next_action_due=NULL,updated_at=now(),first_response_at=COALESCE(first_response_at,now()) WHERE id=$4',[status,next,'Solicitud reabierta: '+reason.slice(0,200),t.id]);
  await logStatus(db,t.id,status);
  const rejected=req.user.oid===t.requester_oid&&t.status==='Resuelta';
  await event(db,t,req.user,'updated',`${rejected?'Solución rechazada por el solicitante.':'Solicitud reabierta.'}\nMotivo: ${reason}`);
  const recipients=req.user.oid===t.requester_oid?(t.assignee_oid?[t.assignee_oid]:enabledAgents().map(a=>a.oid)):[t.requester_oid];
  await notify(db,t,recipients,'ticketReopened',`Solicitud #${t.id} reabierta.`,req.user.oid,'reopened');
  return {code:200};
 });
 if(result.code!==200)return res.status(result.code).json({error:result.error});
 res.json({ok:true});
});

/* ---------- Gestión avanzada ---------- */
app.post('/api/tickets/:id/subtasks',requireAgent,async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const title=typeof req.body?.title==='string'?req.body.title.trim():'';
 if(!title||title.length>200)return res.status(400).json({error:'Título inválido'});
 const result=await tx(async db=>{
  const t=await owned(db,req.params.id,req.user,true);if(!t)return 404;
  await db.query('INSERT INTO ticket_subtasks(ticket_id,title,created_by) VALUES($1,$2,$3)',[t.id,title,req.user.oid]);
  await event(db,t,req.user,'updated',`Subtarea agregada: ${title}`,true);
  return 200;
 });
 if(result!==200)return res.status(404).json({error:'Solicitud no encontrada'});
 res.status(201).json({ok:true});
});
app.patch('/api/subtasks/:id',requireAgent,async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const done=req.body?.done;
 if(typeof done!=='boolean')return res.status(400).json({error:'Datos inválidos'});
 const {rows:[s]}=await pool.query('SELECT s.id,s.ticket_id,s.title,t.id AS tid FROM ticket_subtasks s JOIN tickets t ON t.id=s.ticket_id WHERE s.id=$1',[req.params.id]);
 if(!s)return res.status(404).json({error:'Subtarea no encontrada'});
 const {rows:[t]}=await pool.query('SELECT * FROM tickets WHERE id=$1',[s.ticket_id]);
 await pool.query('UPDATE ticket_subtasks SET done=$1,completed_at=CASE WHEN $1 THEN now() ELSE NULL END WHERE id=$2',[done,s.id]);
 await pool.query('INSERT INTO ticket_events(ticket_id,actor_oid,actor_name,kind,message,internal) VALUES($1,$2,$3,$4,$5,true)',[t.id,req.user.oid,req.user.name,'updated',`Subtarea ${done?'completada':'reabierta'}: ${s.title}`]);
 res.json({ok:true});
});
app.delete('/api/subtasks/:id',requireAgent,async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const {rows:[s]}=await pool.query('SELECT id,ticket_id,title FROM ticket_subtasks WHERE id=$1',[req.params.id]);
 if(!s)return res.status(404).json({error:'Subtarea no encontrada'});
 const {rows:[t]}=await pool.query('SELECT * FROM tickets WHERE id=$1',[s.ticket_id]);
 await pool.query('DELETE FROM ticket_subtasks WHERE id=$1',[s.id]);
 await pool.query('INSERT INTO ticket_events(ticket_id,actor_oid,actor_name,kind,message,internal) VALUES($1,$2,$3,$4,$5,true)',[t.id,req.user.oid,req.user.name,'updated',`Subtarea eliminada: ${s.title}`]);
 res.json({ok:true});
});
app.post('/api/tickets/:id/time-logs',requireAgent,async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const minutes=req.body?.minutes;
 const note=textOrNull(req.body?.note,500);
 const work=validDate(req.body?.work_date);
 if(!Number.isInteger(minutes)||minutes<1||minutes>1440||note===false||work===false)return res.status(400).json({error:'Datos inválidos: minutos entre 1 y 1440'});
 const result=await tx(async db=>{
  const t=await owned(db,req.params.id,req.user,true);if(!t)return 404;
  await db.query('INSERT INTO ticket_time_logs(ticket_id,agent_oid,minutes,note,work_date) VALUES($1,$2,$3,$4,COALESCE($5::date,current_date))',[t.id,req.user.oid,minutes,note,work]);
  await event(db,t,req.user,'updated',`Registro de horas: ${minutes} min${note?'. '+note:''}`,true);
  return 200;
 });
 if(result!==200)return res.status(404).json({error:'Solicitud no encontrada'});
 res.status(201).json({ok:true});
});
app.delete('/api/time-logs/:id',requireAgent,async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const {rows:[l]}=await pool.query('SELECT id,ticket_id,minutes FROM ticket_time_logs WHERE id=$1',[req.params.id]);
 if(!l)return res.status(404).json({error:'Registro no encontrado'});
 await pool.query('DELETE FROM ticket_time_logs WHERE id=$1',[l.id]);
 res.json({ok:true});
});
app.post('/api/tickets/:id/links',requireAgent,async(req,res)=>{
 if(!validId(req.params.id)||!validId(String(req.body?.related_id??'')))return res.status(400).json({error:'ID inválido'});
 const related=String(req.body.related_id);
 if(related===String(req.params.id))return res.status(400).json({error:'No puedes vincular la solicitud consigo misma'});
 const result=await tx(async db=>{
  const t=await owned(db,req.params.id,req.user,true);if(!t)return {code:404,error:'Solicitud no encontrada'};
  const {rows} =await db.query('SELECT id,title FROM tickets WHERE id=$1',[related]);
  if(!rows.length)return {code:404,error:'La solicitud relacionada no existe'};
  const {rowCount}=await db.query('INSERT INTO ticket_links(ticket_id,related_id,created_by) VALUES($1,$2,$3) ON CONFLICT DO NOTHING',[t.id,related,req.user.oid]);
  if(!rowCount)return {code:409,error:'Las solicitudes ya están vinculadas'};
  await event(db,t,req.user,'updated',`Solicitud relacionada: #${related} ${rows[0].title}`);
  await event(db,{id:related},req.user,'updated',`Solicitud relacionada: #${t.id} ${t.title}`);
  return {code:201};
 });
 if(result.code!==201)return res.status(result.code).json({error:result.error});
 res.status(201).json({ok:true});
});
app.delete('/api/tickets/:id/links/:relatedId',requireAgent,async(req,res)=>{
 if(!validId(req.params.id)||!validId(req.params.relatedId))return res.status(400).json({error:'ID inválido'});
 const r=await pool.query('DELETE FROM ticket_links WHERE (ticket_id=$1 AND related_id=$2) OR (ticket_id=$2 AND related_id=$1)',[req.params.id,req.params.relatedId]);
 if(!r.rowCount)return res.status(404).json({error:'Vínculo no encontrado'});
 res.json({ok:true});
});

/* ---------- Base de conocimiento ---------- */
app.get('/api/kb',async(req,res)=>{
 const q=String(req.query.q||'').trim().slice(0,100);
 const {rows}=q
  ?await pool.query("SELECT * FROM kb_articles WHERE title ILIKE $1 OR content ILIKE $1 OR COALESCE(application,'') ILIKE $1 ORDER BY updated_at DESC LIMIT 100",['%'+q+'%'])
  :await pool.query('SELECT * FROM kb_articles ORDER BY updated_at DESC LIMIT 100');
 res.json(rows.map(r=>({id:String(r.id),title:r.title,application:r.application,content:r.content,created_by_name:r.created_by_name,created_at:r.created_at,updated_at:r.updated_at})));
});
const canEditKb=req=>req.user.agent||req.user.admin;
app.post('/api/kb',async(req,res)=>{
 if(!canEditKb(req))return res.status(403).json({error:'Solo desarrolladores o administradores'});
 const title=textOrNull(req.body?.title,160),application=textOrNull(req.body?.application,100),content=textOrNull(req.body?.content,20000);
 if(!title||!content||title===false||application===false||content===false)return res.status(400).json({error:'Título y contenido son obligatorios'});
 const {rows:[r]}=await pool.query('INSERT INTO kb_articles(title,application,content,created_by,created_by_name) VALUES($1,$2,$3,$4,$5) RETURNING id',[title,application,content,req.user.oid,req.user.name]);
 res.status(201).json({id:String(r.id)});
});
app.patch('/api/kb/:id',async(req,res)=>{
 if(!canEditKb(req))return res.status(403).json({error:'Solo desarrolladores o administradores'});
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const title=textOrNull(req.body?.title,160),application=textOrNull(req.body?.application,100),content=textOrNull(req.body?.content,20000);
 if(!title||!content||title===false||application===false||content===false)return res.status(400).json({error:'Título y contenido son obligatorios'});
 const {rowCount}=await pool.query('UPDATE kb_articles SET title=$1,application=$2,content=$3,updated_at=now() WHERE id=$4',[title,application,content,req.params.id]);
 if(!rowCount)return res.status(404).json({error:'Artículo no encontrado'});
 res.json({ok:true});
});
app.delete('/api/kb/:id',async(req,res)=>{
 if(!canEditKb(req))return res.status(403).json({error:'Solo desarrolladores o administradores'});
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const {rowCount}=await pool.query('DELETE FROM kb_articles WHERE id=$1',[req.params.id]);
 if(!rowCount)return res.status(404).json({error:'Artículo no encontrado'});
 res.json({ok:true});
});

/* ---------- Indicadores ---------- */
app.get('/api/indicators',async(req,res)=>{
 if(!req.user.agent&&!req.user.admin)return res.status(403).json({error:'Solo desarrolladores o administradores'});
 const {rows:byStatus}=await pool.query('SELECT status,count(*)::int AS total FROM tickets GROUP BY status');
 const {rows:[agg]}=await pool.query(`SELECT
  count(*)::int AS received,
  (avg(EXTRACT(EPOCH FROM (first_response_at-created_at))/3600) FILTER (WHERE first_response_at IS NOT NULL))::float AS first_response_h,
  (avg(EXTRACT(EPOCH FROM (resolved_at-created_at))/3600) FILTER (WHERE resolved_at IS NOT NULL))::float AS resolution_h,
  (count(*) FILTER (WHERE resolved_at IS NOT NULL AND due_date IS NOT NULL))::int AS due_done,
  (count(*) FILTER (WHERE resolved_at IS NOT NULL AND due_date IS NOT NULL AND resolved_at::date<=due_date))::int AS due_ok,
  (avg(EXTRACT(EPOCH FROM (now()-created_at))/86400) FILTER (WHERE status=ANY($1)))::float AS aging_days,
  (count(*) FILTER (WHERE resolved_at IS NOT NULL))::int AS resolved,
  (count(*) FILTER (WHERE resolved_at IS NOT NULL AND reopened_count>0))::int AS reopened
 FROM tickets`,[activeStatuses]);
 const {rows:[overdue]}=await pool.query('SELECT (count(*) FILTER (WHERE next_action_oid IS NOT NULL AND next_action_due < current_date))::int AS overdue_actions, (count(*) FILTER (WHERE due_date < current_date))::int AS overdue_due FROM tickets WHERE status=ANY($1)',[activeStatuses]);
 const {rows:[times]}=await pool.query(`WITH spans AS (
   SELECT ticket_id,status,changed_at,lead(changed_at) OVER (PARTITION BY ticket_id ORDER BY changed_at,id) AS next_at FROM ticket_status_log
  ),per AS (
   SELECT ticket_id,
    COALESCE(SUM(EXTRACT(EPOCH FROM (COALESCE(next_at,now())-changed_at))/3600) FILTER (WHERE status='Esperando al solicitante'),0)::float AS wait_h,
    COALESCE(SUM(EXTRACT(EPOCH FROM (COALESCE(next_at,CASE WHEN status=ANY($1) THEN changed_at ELSE now() END)-changed_at))/3600) FILTER (WHERE status IN ('Asignada','En atención','Programada')),0)::float AS work_h
   FROM spans GROUP BY ticket_id)
  SELECT COALESCE(avg(wait_h),0)::float AS wait_h,COALESCE(avg(work_h),0)::float AS work_h FROM per`,[[...terminal]]);
 const {rows:hours}=await pool.query(`SELECT t.application,COALESCE(NULLIF(t.contract,''),'Sin contrato') AS contract,COALESCE(u.name,t.assignee_oid::text,'Sin asignar') AS developer,sum(l.minutes)::int AS minutes
  FROM ticket_time_logs l JOIN tickets t ON t.id=l.ticket_id LEFT JOIN support_users u ON u.oid=l.agent_oid GROUP BY 1,2,3 ORDER BY minutes DESC`);
 const {rows:recurring}=await pool.query("SELECT application,COALESCE(NULLIF(module,''),'Sin módulo') AS module,count(*)::int AS total FROM tickets WHERE kind='Incidente' GROUP BY 1,2 HAVING count(*)>1 ORDER BY total DESC LIMIT 10");
 const {rows:[un]} =await pool.query('SELECT count(*)::int AS total FROM tickets WHERE assignee_oid IS NULL AND status=ANY($1)',[activeStatuses]);
 const counts=Object.fromEntries(byStatus.map(r=>[r.status,r.total]));
 res.json({
  states:counts,
  received:agg.received||0,
  resolved:agg.resolved||0,
  pending:activeStatuses.reduce((a,s)=>a+(counts[s]||0),0),
  unassigned:un.total,
  firstResponseHours:agg.first_response_h??null,
  resolutionHours:agg.resolution_h??null,
  waitRequesterHours:times.wait_h||0,
  effectiveHours:times.work_h||0,
  dueDone:agg.due_done||0,
  dueOk:agg.due_ok||0,
  dueCompliance:agg.due_done?Math.round(1000*agg.due_ok/agg.due_done)/10:null,
  agingDays:agg.aging_days??null,
  reopened:agg.reopened||0,
  reopenRate:agg.resolved?Math.round(10000*agg.reopened/agg.resolved)/100:null,
  overdueActions:overdue.overdue_actions,
  overdueDue:overdue.overdue_due,
  hours,recurring
 });
});
app.use((err,req,res,next)=>{console.error(err.message);if(err.type==='entity.too.large')return res.status(413).json({error:'El contenido enviado supera el tamaño permitido'});res.status(500).json({error:'Error interno'});});
app.listen(Number(PORT),process.env.HOST||'127.0.0.1',()=>{console.log(`Soporte POC: ${PORT}`);startNotifications(pool,{tenant,client,allowed:oid=>{const u=users.get(String(oid).toLowerCase());return !!u&&u.enabled;}});});
