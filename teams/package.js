import fs from 'node:fs';import AdmZip from 'adm-zip';
const url=new URL(process.env.PUBLIC_URL);if(url.protocol!=='https:'||!url.pathname.endsWith('/')||url.search||url.hash)throw Error('PUBLIC_URL debe ser HTTPS y terminar en /');
const id=process.env.ENTRA_CLIENT_ID;if(!/^[0-9a-f-]{36}$/i.test(id)||/^0{8}-/.test(id))throw Error('Configura ENTRA_CLIENT_ID');
const activityTypes=[
 {type:'ticketCreated',description:'Nueva solicitud',templateText:'Nueva solicitud #{ticketId}'},
 {type:'ticketAssigned',description:'Solicitud asignada',templateText:'Solicitud #{ticketId} asignada'},
 {type:'ticketUpdated',description:'Solicitud actualizada',templateText:'Solicitud #{ticketId} actualizada'},
 {type:'ticketComment',description:'Nuevo comentario',templateText:'Nuevo comentario en solicitud #{ticketId}'},
 {type:'ticketActionRequested',description:'Se requiere tu respuesta',templateText:'Solicitud #{ticketId}: se requiere tu respuesta'},
 {type:'ticketRequesterReply',description:'Respuesta del solicitante',templateText:'Respuesta en solicitud #{ticketId}'},
 {type:'ticketReminder',description:'Recordatorio de acción pendiente',templateText:'Recordatorio de solicitud #{ticketId}'},
 {type:'ticketDueSoon',description:'Fecha comprometida próxima o vencida',templateText:'Fecha comprometida de solicitud #{ticketId}'},
 {type:'ticketValidation',description:'Solución pendiente de validación',templateText:'Valida la solución de solicitud #{ticketId}'},
 {type:'ticketReopened',description:'Solicitud reabierta',templateText:'Solicitud #{ticketId} reabierta'},
 {type:'ticketCritical',description:'Incidente crítico',templateText:'Solicitud crítica #{ticketId}'}
];
const manifest={$schema:'https://developer.microsoft.com/en-us/json-schemas/teams/v1.19/MicrosoftTeams.schema.json',manifestVersion:'1.19',version:'1.3.0',id,developer:{name:'Habekost',websiteUrl:url.href,privacyUrl:new URL('privacy.html',url).href,termsOfUseUrl:new URL('terms.html',url).href},name:{short:'Soporte Habekost',full:'Soporte Habekost - gestión de solicitudes'},description:{short:'Solicitudes de soporte informático',full:'Gestión de solicitudes y acciones pendientes de soporte informático.'},icons:{color:'color.png',outline:'outline.png'},accentColor:'#DD0000',staticTabs:[{entityId:'soporte',name:'Soporte',contentUrl:url.href,websiteUrl:url.href,scopes:['personal']}],permissions:['identity'],authorization:{permissions:{resourceSpecific:[{name:'TeamsActivity.Send.User',type:'Application'}]}},activities:{activityTypes},validDomains:[url.hostname],webApplicationInfo:{id,resource:`api://${url.hostname}/${id}`}};
const zip=new AdmZip();zip.addFile('manifest.json',Buffer.from(JSON.stringify(manifest,null,2)));for(const n of ['color.png','outline.png'])zip.addLocalFile('teams/'+n);zip.writeZip('teams-app.zip');console.log('Generado teams-app.zip');
