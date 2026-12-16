// Single VPS worker. Database locks prevent parallel sends across instances.
export function startNotifications(pool,{tenant,client,allowed}){
 if(process.env.TEAMS_NOTIFICATIONS_ENABLED!=='true'){console.log('Notificaciones Teams deshabilitadas');return;}
 const secret=process.env.ENTRA_CLIENT_SECRET;
 if(!secret){console.error('Notificaciones deshabilitadas: falta ENTRA_CLIENT_SECRET');return;}
 let token,expires=0,busy=false;
 async function accessToken(){
  if(token&&Date.now()<expires)return token;
  const r=await fetch(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`,{method:'POST',body:new URLSearchParams({client_id:client,client_secret:secret,scope:'https://graph.microsoft.com/.default',grant_type:'client_credentials'}),signal:AbortSignal.timeout(12000)});
  const data=await r.json();if(!r.ok||!data.access_token)throw Error(`Entra HTTP ${r.status}: ${data.error||'token error'}`);
  token=data.access_token;expires=Date.now()+Math.max(0,Number(data.expires_in||3600)-120)*1000;return token;
 }
 async function send(row){
  if(!allowed(row.recipient_oid))throw Error('Destinatario ya no autorizado');
  const link=new URL(`https://teams.microsoft.com/l/entity/${client}/soporte`);
  link.searchParams.set('tenantId',tenant);link.searchParams.set('context',JSON.stringify({subEntityId:String(row.ticket_id)}));
  const r=await fetch(`https://graph.microsoft.com/v1.0/users/${row.recipient_oid}/teamwork/sendActivityNotification`,{method:'POST',headers:{Authorization:`Bearer ${await accessToken()}`,'Content-Type':'application/json'},body:JSON.stringify({topic:{source:'text',value:`Solicitud #${row.ticket_id}`,webUrl:link.href},activityType:row.activity_type,previewText:{content:row.preview.slice(0,150)},templateParameters:[{name:'ticketId',value:String(row.ticket_id)}]}),signal:AbortSignal.timeout(12000)});
  if(!r.ok){if(r.status===401){token=null;expires=0;}const data=await r.json().catch(()=>({}));const e=Error(`Graph HTTP ${r.status}: ${data.error?.code||'error'}${data.error?.message?' - '+data.error.message:''}`);const retry=r.headers.get('retry-after');e.retryAfter=retry?(Number.isFinite(Number(retry))?Number(retry):Math.max(0,(Date.parse(retry)-Date.now())/1000)):0;throw e;}
 }
 // Records due soon/overdue actions and committed dates. Dedupe keys prevent repeats.
 async function scheduleReminders(db){
  const {rows:ruleRows}=await db.query('SELECT event_key,enabled FROM notification_rules');
  const rule=Object.fromEntries(ruleRows.map(r=>[r.event_key,r.enabled]));
  const {rows:setRows}=await db.query("SELECT key,value FROM support_settings WHERE key IN ('reminder_hours_before','due_soon_hours','overdue_every_hours')");
  const cfg=Object.fromEntries(setRows.map(r=>[r.key,Number(r.value)]));
  const before=Number.isFinite(cfg.reminder_hours_before)?cfg.reminder_hours_before:24;
  const dueSoon=Number.isFinite(cfg.due_soon_hours)?cfg.due_soon_hours:48;
  const every=Math.max(1,Number.isFinite(cfg.overdue_every_hours)?cfg.overdue_every_hours:24);
  const active="t.status NOT IN ('Cerrada','Rechazada','Cancelada')";
  const insert=`INSERT INTO ticket_notifications(ticket_id,recipient_oid,activity_type,preview,dedupe_key) `;
  const conflict=` ON CONFLICT (dedupe_key) WHERE dedupe_key IS NOT NULL DO NOTHING`;
  if(rule.reminder!==false){
   await db.query(insert+`SELECT t.id,t.next_action_oid,'ticketReminder','Recordatorio: acción pendiente en la solicitud.','action:'||t.id||':'||t.next_action_due FROM tickets t WHERE ${active} AND t.next_action_oid IS NOT NULL AND EXISTS (SELECT 1 FROM support_users u WHERE u.oid=t.next_action_oid AND u.enabled) AND t.next_action_due IS NOT NULL AND t.next_action_due <= (now() + make_interval(hours=>$1::int))::date`+conflict,[before]);
   await db.query(insert+`SELECT t.id,t.next_action_oid,'ticketReminder','Acción pendiente vencida en la solicitud.','action-overdue:'||t.id||':'||t.next_action_due||':'||floor(extract(epoch from now())/($1::numeric*3600))::bigint FROM tickets t WHERE ${active} AND t.next_action_oid IS NOT NULL AND EXISTS (SELECT 1 FROM support_users u WHERE u.oid=t.next_action_oid AND u.enabled) AND t.next_action_due IS NOT NULL AND t.next_action_due < current_date`+conflict,[every]);
  }
  if(rule.due_date!==false){
   const due=`SELECT t.id,COALESCE(t.assignee_oid,u.oid) AS recipient,'ticketDueSoon' AS activity_type,'Fecha comprometida próxima o vencida en la solicitud.' AS preview,'due:'||t.id||':'||t.due_date||':'||COALESCE(t.assignee_oid,u.oid) AS dedupe_key FROM tickets t LEFT JOIN support_users u ON t.assignee_oid IS NULL AND u.is_agent AND u.enabled WHERE ${active} AND (t.assignee_oid IS NOT NULL OR u.oid IS NOT NULL) AND t.due_date IS NOT NULL AND t.due_date <= (now() + make_interval(hours=>$1::int))::date`;
   await db.query(insert+due+conflict,[dueSoon]);
   const over=`SELECT t.id,COALESCE(t.assignee_oid,u.oid) AS recipient,'ticketDueSoon' AS activity_type,'Fecha comprometida vencida en la solicitud.' AS preview,'due-overdue:'||t.id||':'||t.due_date||':'||COALESCE(t.assignee_oid,u.oid)||':'||floor(extract(epoch from now())/($1::numeric*3600))::bigint AS dedupe_key FROM tickets t LEFT JOIN support_users u ON t.assignee_oid IS NULL AND u.is_agent AND u.enabled WHERE ${active} AND (t.assignee_oid IS NOT NULL OR u.oid IS NOT NULL) AND t.due_date IS NOT NULL AND t.due_date < current_date`;
   await db.query(insert+over+conflict,[every]);
  }
 }
 async function tick(){
  if(busy)return;busy=true;let db;
  try{db=await pool.connect();await db.query('BEGIN');
   await scheduleReminders(db);
   const {rows:[row]}=await db.query(`SELECT * FROM ticket_notifications WHERE sent_at IS NULL AND recipient_oid IS NOT NULL AND attempts<8 AND next_attempt_at<=now() ORDER BY next_attempt_at,id LIMIT 1 FOR UPDATE SKIP LOCKED`);
   if(row){try{await send(row);await db.query('UPDATE ticket_notifications SET sent_at=now(),attempts=attempts+1,last_error=NULL WHERE id=$1',[row.id]);}catch(e){const delay=Math.max(30*2**row.attempts,Number(e.retryAfter)||0);await db.query("UPDATE ticket_notifications SET attempts=attempts+1,last_error=$2,next_attempt_at=now()+$3*interval '1 second' WHERE id=$1",[row.id,String(e.message).slice(0,250),delay]);console.error(`Notificación ${row.id}: ${e.message}`);}}
   await db.query('COMMIT');
  }catch(e){if(db)await db.query('ROLLBACK').catch(()=>{});console.error('Cola de notificaciones:',e.message);}finally{if(db)db.release();busy=false;}
 }
 setInterval(tick,5000).unref();void tick();console.log('Notificaciones Teams habilitadas');
}
