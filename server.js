import express from 'express';
import pg from 'pg';
import {startNotifications} from './notifications.js';
import {createRemoteJWKSet,jwtVerify} from 'jose';
const {PORT=4280,ENTRA_TENANT_ID:tenant,ENTRA_CLIENT_ID:client,DATABASE_URL}=process.env;
const guid=/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
if (![tenant,client].every(x=>guid.test(x??'') && !/^0{8}-/.test(x)) || !DATABASE_URL) throw Error('Configura .env');
const seededAgents=Object.entries(JSON.parse(process.env.AGENTS_JSON||'{}')).map(([oid,name])=>[oid.toLowerCase(),String(name)]);
const requesters=new Set((process.env.REQUESTER_OIDS||'').split(',').map(x=>x.trim().toLowerCase()).filter(Boolean));
if(!requesters.size||![...seededAgents.map(([oid])=>oid),...requesters].every(x=>guid.test(x)&&!/^0{8}-/.test(x))) throw Error('Configura los Object IDs de prueba');
const jwks=createRemoteJWKSet(new URL(`https://login.microsoftonline.com/${tenant}/discovery/v2.0/keys`));
const pool=new pg.Pool({connectionString:DATABASE_URL});
await pool.query(`CREATE TABLE IF NOT EXISTS tickets (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, requester_oid uuid NOT NULL, requester_name text NOT NULL,
 application text NOT NULL, title text NOT NULL, description text NOT NULL,
 status text NOT NULL DEFAULT 'Pendiente' CHECK(status IN ('Pendiente','En atención','Resuelta','Cerrada')),
 assignee_oid uuid, created_at timestamptz NOT NULL DEFAULT now(), updated_at timestamptz NOT NULL DEFAULT now()
)`);
await pool.query(`CREATE TABLE IF NOT EXISTS ticket_events (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, ticket_id bigint NOT NULL REFERENCES tickets(id),
 actor_oid uuid NOT NULL, actor_name text NOT NULL, kind text NOT NULL CHECK(kind IN ('created','updated','comment')),
 message text NOT NULL, created_at timestamptz NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS ticket_events_ticket_idx ON ticket_events(ticket_id,id);
CREATE TABLE IF NOT EXISTS ticket_notifications (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, ticket_id bigint NOT NULL REFERENCES tickets(id),
 recipient_oid uuid NOT NULL, activity_type text NOT NULL, preview text NOT NULL,
 attempts integer NOT NULL DEFAULT 0, next_attempt_at timestamptz NOT NULL DEFAULT now(),
 sent_at timestamptz, last_error text, created_at timestamptz NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS ticket_notifications_pending_idx ON ticket_notifications(next_attempt_at) WHERE sent_at IS NULL;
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
CREATE TABLE IF NOT EXISTS ticket_images (
 id bigint GENERATED ALWAYS AS IDENTITY PRIMARY KEY, ticket_id bigint NOT NULL REFERENCES tickets(id),
 mime text NOT NULL, bytes bytea NOT NULL, created_at timestamptz NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS ticket_images_ticket_idx ON ticket_images(ticket_id,id);
`);
for(const [oid,name] of seededAgents) await pool.query('INSERT INTO support_agents(oid,name) VALUES($1,$2) ON CONFLICT (oid) DO NOTHING',[oid,name]);
await pool.query(`INSERT INTO support_applications(name) SELECT DISTINCT t.application FROM tickets t WHERE NOT EXISTS (SELECT 1 FROM support_applications a WHERE lower(a.name)=lower(t.application))`);
let agents=new Map();
const loadAgents=async()=>{const {rows}=await pool.query('SELECT oid,name,enabled FROM support_agents');agents=new Map(rows.map(r=>[String(r.oid).toLowerCase(),{name:r.name,enabled:r.enabled}]));};
await loadAgents();
const isAgent=oid=>agents.get(oid)?.enabled===true;
const agentName=oid=>agents.get(oid)?.name||null;
if(![...agents.values()].some(a=>a.enabled)) throw Error('Registra al menos un responsable habilitado');
const statuses=['Pendiente','En atención','Resuelta','Cerrada'];
const present=r=>({...r,assignee_name:agentName(r.assignee_oid)});
async function tx(fn){const db=await pool.connect();try{await db.query('BEGIN');const value=await fn(db);await db.query('COMMIT');return value;}catch(e){await db.query('ROLLBACK');throw e;}finally{db.release();}}
async function event(db,t,user,kind,message){await db.query('INSERT INTO ticket_events(ticket_id,actor_oid,actor_name,kind,message) VALUES($1,$2,$3,$4,$5)',[t.id,user.oid,user.name,kind,message]);}
async function notify(db,t,recipients,type,preview,actor){for(const oid of new Set(recipients.filter(Boolean))){if(oid===actor||(!isAgent(oid)&&!requesters.has(oid)))continue;await db.query('INSERT INTO ticket_notifications(ticket_id,recipient_oid,activity_type,preview) VALUES($1,$2,$3,$4)',[t.id,oid,type,preview]);}}
async function owned(db,id,user,lock=false){const {rows}=await db.query('SELECT * FROM tickets WHERE id=$1 AND ($2::boolean OR requester_oid=$3)'+(lock?' FOR UPDATE':''),[id,user.agent,user.oid]);return rows[0];}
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
app.use('/api',async(req,res,next)=>{
 res.setHeader('Cache-Control','no-store');
 try{
  const token=req.headers.authorization?.match(/^Bearer (\S+)$/i)?.[1];
  if(!token) return res.status(401).json({error:'Token requerido'});
  const {payload:p}=await jwtVerify(token,jwks,{issuer:`https://login.microsoftonline.com/${tenant}/v2.0`,audience:client,algorithms:['RS256'],requiredClaims:['exp','iat','oid','tid']});
  if(p.tid!==tenant||p.ver!=='2.0'||!String(p.scp||'').split(' ').includes('access_as_user')||!guid.test(p.oid)) return res.status(403).json({error:'Token sin permisos'});
  const oid=p.oid.toLowerCase();
  if(!isAgent(oid)&&!requesters.has(oid)) return res.status(403).json({error:'Cuenta no autorizada para la prueba'});
  req.user={oid,name:p.name||p.preferred_username||oid,email:p.preferred_username||p.email||null,agent:isAgent(oid)}; next();
 }catch{return res.status(401).json({error:'Token inválido o expirado'});}
});
app.get('/api/me',(req,res)=>res.json({...req.user,agents:req.user.agent?[...agents].filter(([,a])=>a.enabled).map(([oid,a])=>({oid,name:a.name})):[]}));
app.get('/api/agents',(req,res)=>{
 const all=[...agents].map(([oid,a])=>({oid,name:a.name,enabled:a.enabled}));
 res.json(req.user.agent?all:all.filter(a=>a.enabled));
});
app.post('/api/agents',async(req,res)=>{
 if(!req.user.agent)return res.status(403).json({error:'Solo responsables'});
 const {oid,name}=req.body??{};
 if(typeof oid!=='string'||!guid.test(oid.toLowerCase())||/^0{8}-/.test(oid)||typeof name!=='string'||!name.trim()||name.trim().length>100)return res.status(400).json({error:'Datos inválidos'});
 const {rows}=await pool.query('INSERT INTO support_agents(oid,name) VALUES($1,$2) ON CONFLICT (oid) DO NOTHING RETURNING oid',[oid.toLowerCase(),name.trim()]);
 if(!rows.length)return res.status(409).json({error:'Ese Object ID ya está en la lista'});
 await loadAgents();res.status(201).json({ok:true});
});
app.patch('/api/agents/:oid',async(req,res)=>{
 if(!req.user.agent)return res.status(403).json({error:'Solo responsables'});
 const oid=String(req.params.oid).toLowerCase();
 if(!guid.test(oid))return res.status(400).json({error:'Object ID inválido'});
 const cur=agents.get(oid);if(!cur)return res.status(404).json({error:'Responsable no encontrado'});
 const {name,enabled}=req.body??{};
 const nextName=name===undefined?cur.name:name;
 const nextEnabled=enabled===undefined?cur.enabled:enabled;
 if(typeof nextName!=='string'||!nextName.trim()||nextName.trim().length>100||typeof nextEnabled!=='boolean')return res.status(400).json({error:'Datos inválidos'});
 if(cur.enabled&&!nextEnabled&&![...agents].some(([id,a])=>id!==oid&&a.enabled))return res.status(409).json({error:'Debe quedar al menos un responsable habilitado'});
 await pool.query('UPDATE support_agents SET name=$1,enabled=$2,updated_at=now() WHERE oid=$3',[nextName.trim(),nextEnabled,oid]);
 await loadAgents();res.json({ok:true});
});
app.get('/api/applications',async(req,res)=>{
 const {rows}=await pool.query('SELECT id,name,enabled FROM support_applications ORDER BY lower(name)');
 res.json(rows.filter(r=>req.user.agent||r.enabled).map(r=>({id:String(r.id),name:r.name,enabled:r.enabled})));
});
app.post('/api/applications',async(req,res)=>{
 if(!req.user.agent)return res.status(403).json({error:'Solo responsables'});
 const name=req.body?.name;
 if(typeof name!=='string'||!name.trim()||name.trim().length>100)return res.status(400).json({error:'Datos inválidos'});
 const {rows}=await pool.query('INSERT INTO support_applications(name) SELECT $1 WHERE NOT EXISTS (SELECT 1 FROM support_applications WHERE lower(name)=lower($1)) RETURNING id',[name.trim()]);
 if(!rows.length)return res.status(409).json({error:'Esa aplicación ya está en la lista'});
 res.status(201).json({ok:true});
});
app.patch('/api/applications/:id',async(req,res)=>{
 if(!req.user.agent)return res.status(403).json({error:'Solo responsables'});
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
app.get('/api/tickets',async(req,res)=>{
 const all=req.user.agent&&req.query.scope!=='mine';
 const {rows}=await pool.query(all?'SELECT * FROM tickets ORDER BY id DESC LIMIT 200':'SELECT * FROM tickets WHERE requester_oid=$1 ORDER BY id DESC LIMIT 200',all?[]:[req.user.oid]);
 res.json(rows.map(present));
});
app.get('/api/tickets/:id',async(req,res)=>{
 if(!validId(req.params.id))return res.status(400).json({error:'ID inválido'});
 const t=await owned(pool,req.params.id,req.user);if(!t)return res.status(404).json({error:'Solicitud no encontrada'});
   const {rows}=await pool.query('SELECT id,actor_name,kind,message,created_at FROM ticket_events WHERE ticket_id=$1 ORDER BY id',[t.id]);
  const {rows:images}=await pool.query('SELECT id,mime FROM ticket_images WHERE ticket_id=$1 ORDER BY id',[t.id]);
  res.json({ticket:{...present(t),images:images.map(i=>({id:String(i.id),mime:i.mime}))},history:rows});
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
   const {application,title,description,images}=req.body??{};
  if(![application,title,description].every((v,i)=>typeof v==='string'&&v.trim()&&v.length<=[100,160,4000][i]))return res.status(400).json({error:'Campos inválidos'});
  if(images!==undefined&&!Array.isArray(images))return res.status(400).json({error:'Imágenes inválidas'});
  const list=images||[];
  if(list.length>2)return res.status(400).json({error:'Máximo 2 imágenes por solicitud'});
  const pics=list.map(parseImage);
  if(pics.some(p=>!p))return res.status(400).json({error:'Cada imagen debe ser PNG, JPG, WEBP o GIF y pesar menos de 4 MB'});
  const t=await tx(async db=>{
   const {rows:[t]}=await db.query('INSERT INTO tickets(requester_oid,requester_name,application,title,description) VALUES ($1,$2,$3,$4,$5) RETURNING *',[req.user.oid,req.user.name,application.trim(),title.trim(),description.trim()]);
   for(const p of pics)await db.query('INSERT INTO ticket_images(ticket_id,mime,bytes) VALUES($1,$2,$3)',[t.id,p.mime,p.bytes]);
   await db.query('INSERT INTO support_applications(name) SELECT $1 WHERE NOT EXISTS (SELECT 1 FROM support_applications WHERE lower(name)=lower($1))',[application.trim()]);
   await event(db,t,req.user,'created',pics.length?`Solicitud registrada con ${pics.length} ${pics.length===1?'imagen':'imágenes'}.`:'Solicitud registrada.');
  await notify(db,t,[...agents].filter(([,a])=>a.enabled).map(([oid])=>oid),'ticketCreated','Nueva solicitud pendiente de atención.',req.user.oid);
  return t;
 });res.status(201).json({id:t.id});
});
app.patch('/api/tickets/:id',async(req,res)=>{
 if(!req.user.agent)return res.status(403).json({error:'Solo responsables'});
 const {status,assignee_oid}=req.body??{};
 if(!validId(req.params.id)||!statuses.includes(status)||!(assignee_oid===null||isAgent(assignee_oid)))return res.status(400).json({error:'Datos inválidos'});
 const ok=await tx(async db=>{
  const t=await owned(db,req.params.id,req.user,true);if(!t)return false;
  const changes=[];
  if(t.status!==status)changes.push(`Estado: ${t.status} → ${status}`);
  if(t.assignee_oid!==assignee_oid)changes.push(`Responsable: ${agentName(t.assignee_oid)||'Sin asignar'} → ${agentName(assignee_oid)||'Sin asignar'}`);
  if(!changes.length)return true;
  await db.query('UPDATE tickets SET status=$1,assignee_oid=$2,updated_at=now() WHERE id=$3',[status,assignee_oid,t.id]);
  await event(db,t,req.user,'updated',changes.join('\n'));
  await notify(db,t,[t.requester_oid],'ticketUpdated',changes.join(' · '),req.user.oid);
  if(t.assignee_oid!==assignee_oid)await notify(db,t,[assignee_oid].filter(x=>x!==t.requester_oid),'ticketAssigned','Se te asignó una solicitud.',req.user.oid);
  return true;
 });if(!ok)return res.status(404).json({error:'Solicitud no encontrada'});res.json({ok:true});
});
app.post('/api/tickets/:id/comments',async(req,res)=>{
 const message=req.body?.message;
 if(!validId(req.params.id)||typeof message!=='string'||!message.trim()||message.length>4000)return res.status(400).json({error:'Comentario inválido'});
 const result=await tx(async db=>{
  const t=await owned(db,req.params.id,req.user,true);if(!t)return 404;if(t.status==='Cerrada')return 409;
  await event(db,t,req.user,'comment',message.trim());
  await db.query('UPDATE tickets SET updated_at=now() WHERE id=$1',[t.id]);
  const recipients=req.user.oid===t.requester_oid?(t.assignee_oid?[t.assignee_oid]:[...agents].filter(([,a])=>a.enabled).map(([oid])=>oid)):[t.requester_oid];
  await notify(db,t,recipients,'ticketComment','Nuevo comentario en la solicitud.',req.user.oid);return 201;
 });if(result!==201)return res.status(result).json({error:result===404?'Solicitud no encontrada':'Solicitud cerrada'});res.status(201).json({ok:true});
});
app.use((err,req,res,next)=>{console.error(err.message);if(err.type==='entity.too.large')return res.status(413).json({error:'El contenido enviado supera el tamaño permitido'});res.status(500).json({error:'Error interno'});});
app.listen(Number(PORT),process.env.HOST||'127.0.0.1',()=>{console.log(`Soporte POC: ${PORT}`);startNotifications(pool,{tenant,client,allowed:oid=>isAgent(oid)||requesters.has(oid)});});
