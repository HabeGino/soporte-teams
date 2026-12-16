# Actualización 1.3.0 — Ciclo de vida, responsabilidades e indicadores

1. Copiar el código nuevo, luego `npm install` y `npm run build`.
2. Al arrancar se crean o migran tablas y columnas: estados nuevos (los `Pendiente` pasan a `Recibida`), usuarios y perfiles en `support_users` (se migran los responsables actuales), campos configurables, plazos y reglas de notificación, mensajes, vínculos, subtareas, registro de horas, historial de estados y base de conocimiento. El historial y las imágenes anteriores se conservan.
3. Opcional: agregar `ADMIN_OIDS` en `.env` con los Object IDs de administradores. Si queda vacío, los responsables de la semilla pasan a ser administradores. Los desarrolladores pueden coexistir con administradores.
4. Empaquetar y cargar la versión 1.3.0: `npm run package:teams`. El manifiesto agrega los tipos de notificación nuevos; hay que actualizar la app en Teams y volver a consentir si Teams lo pide.
5. No cambian el registro Entra ni el alcance `access_as_user`.

Resumen funcional:

- **Ciclo de vida:** estados Recibida, Asignada, En atención, Esperando al solicitante, En espera externa, Programada, Resuelta, Cerrada, Rechazada y Cancelada. Rechazo y cancelación exigen motivo; las solicitudes cerradas no admiten mensajes salvo reapertura.
- **Próxima acción:** cada solicitud guarda responsable del ticket, responsable de la próxima acción (incluido el solicitante), detalle y fecha límite. Una solicitud de información o de prueba pasa a `Esperando al solicitante` y la respuesta del solicitante devuelve la acción al desarrollador.
- **Trazabilidad:** la solicitud original no se edita ni se elimina; los mensajes no se modifican; cada cambio queda en el historial con autor y fecha; las notas internas solo las ve informática; las imágenes se pueden adjuntar al crear y durante toda la atención.
- **Comunicación:** comentario informativo, solicitud de información, solicitud de prueba, solicitud de validación, comunicación de resolución, respuesta del solicitante y nota interna. El solicitante puede aceptar la solución para cerrar la solicitud.
- **Clasificación:** tipo, aplicación, módulo, contrato, departamento, impacto, urgencia del solicitante, prioridad definida por informática, fecha comprometida y causa raíz. El administrador decide en Configuración qué atributos se solicitan al crear.
- **Vistas:** el solicitante tiene Mis solicitudes, Pendientes de mi respuesta, Pendientes de validación e Historial. El desarrollador tiene Bandeja, Sin asignar, Mis solicitudes, Pendientes de mi acción, Esperando a usuarios, Programadas e Indicadores.
- **Notificaciones:** solicitud de acción, respuesta del solicitante, recordatorios y vencimientos de acciones pendientes y fechas comprometidas, validación pendiente, reapertura e incidentes críticos. Los plazos y cada regla se configuran en Administración > Configuración.
- **Gestión avanzada:** solicitudes relacionadas, subtareas, registro de horas, reapertura, base de conocimiento y marca Derivada a desarrollo. La encuesta de satisfacción no se implementa en esta versión.
- **Indicadores:** recibidas, resueltas y pendientes; tiempo de primera respuesta y de resolución; espera del solicitante y atención efectiva; cumplimiento de fechas; antigüedad; horas por aplicación, contrato y desarrollador; incidentes recurrentes; porcentaje de reabiertas; acciones y fechas vencidas.
- **Administración:** perfil Administrador para usuarios y perfiles, aplicaciones, atributos solicitados, plazos y reglas de notificación.

Diagnóstico de recordatorios: los avisos automáticos se encolan con clave única en `ticket_notifications.dedupe_key`; revisar `last_error` si Graph rechaza el envío.

# Actualización 1.2.0 — Responsables, aplicaciones e ícono

Incluye la interfaz compacta orientada al usuario, el mantenedor de Responsables y Aplicaciones, la selección de aplicación al crear una solicitud y el ícono con los colores de la bandera alemana.

1. Copiar el código nuevo, luego `npm install` y `npm run build`.
2. Al arrancar se crean las tablas `support_agents`, `support_applications` y `ticket_images`. La nueva solicitud acepta hasta 2 imágenes (PNG, JPG, WEBP o GIF de máximo 4 MB cada una) y se ven en el detalle. Las imágenes se guardan en la base de datos, así que revisa el espacio en disco si el uso crece. `AGENTS_JSON` solo siembra la lista de responsables la primera vez; después se administra en la pestaña Responsables. Solo un responsable puede editarla y siempre debe quedar al menos uno habilitado. Las aplicaciones se siembran desde las solicitudes existentes.
3. Empaquetar y cargar la versión 1.2.0: `npm run package:teams`.
4. No requiere cambios en Entra ID ni en la base de datos existente.

El resto del documento describe la actualización 1.1.0 (notificaciones nativas de Teams) y sigue vigente.

# Actualización 1.1.0 — Soporte Habekost POC

Conservar la BD, el registro Entra, el ID de la app Teams, el proxy Traefik y el `.env` actual. No crear otra aplicación ni otra base de datos. El ZIP fuente contiene `soporte-teams-poc/`; no es el paquete que se carga en Teams.

## 1. Microsoft Entra (misma aplicación)

En https://entra.microsoft.com > Aplicaciones > Registros de aplicaciones > Soporte Habekost POC > Certificados y secretos > Secretos de cliente > Nuevo secreto de cliente. Descripción `Notificaciones Teams POC`; caducidad corta según política. Copiar el **Valor** del secreto, no su ID. No enviarlo por chat ni guardarlo en Git. Para la POC se usa secreto de cliente; para producción, evaluar certificado o identidad federada y rotación.

El permiso mínimo de aplicación `TeamsActivity.Send.User` se declara en el manifiesto Teams como consentimiento específico de recurso (RSC). No agregar el permiso global `TeamsActivity.Send` en Entra para esta prueba. La concesión RSC depende de la instalación/actualización y de la política de consentimiento de cada usuario en Teams. No se modifican `access_as_user` ni las autorizaciones SSO actuales. Si hay 403, comprobar instalación personal y consentimiento del nuevo permiso antes de ampliar privilegios.

Referencias:
- https://learn.microsoft.com/en-us/graph/teams-send-activityfeednotifications
- https://learn.microsoft.com/en-us/graph/api/userteamwork-sendactivitynotification?view=graph-rest-1.0

## 2. Copiar código

Subir `soporte-teams-poc-v1.1.zip` a `/opt/`. Antes de reemplazar, respaldar código y BD (el directorio de respaldo contiene secretos; restringir permisos):

```bash
cd /opt
umask 077
backup="/opt/soporte-poc-backup-$(date +%Y%m%d-%H%M%S)"
mkdir "$backup"
cp -a /opt/soporte-teams-poc "$backup/"
sudo -u postgres pg_dump -Fc soporte_poc > "$backup/soporte_poc.dump"
```

Detener **solo** el proceso del POC (Ctrl+C si está en foreground; si ya tiene servicio systemd, detener ese servicio). No detener Traefik, Nginx ni PostgreSQL. Descomprimir:

```bash
cd /opt
unzip -o soporte-teams-poc-v1.1.zip
cd /opt/soporte-teams-poc
chmod 600 .env
nano .env
```

Conservar las variables existentes. Agregar (o actualizar, sin duplicar claves):

```dotenv
HOST=172.18.0.1
TEAMS_NOTIFICATIONS_ENABLED=false
ENTRA_CLIENT_SECRET='VALOR_DEL_SECRETO'
```

HOST conserva el bind del gateway root_default que se configuró en el VPS. Si el gateway ha cambiado, verificar `docker network inspect root_default` antes de iniciar. La base de datos no se elimina ni modifica su tabla tickets. Se crean las tablas `ticket_events` y `ticket_notifications` al arrancar. Los tickets anteriores se conservan; no se reconstruye un historial inexistente.

```bash
npm install
npm run build
npm run package:teams
npm start
```

Si ya hay un servicio systemd, usarlo para arrancar en lugar de `npm start`. Ejecutar la aplicación con el usuario de servicio correspondiente, no como root en producción. Para esta prueba, si el proceso se inicia manualmente, no sobrevivirá al cierre de la terminal; configurar systemd antes de dejarlo funcionando. Desde otra terminal:

```bash
curl -I https://gestion.habekost.cl/soporte-poc/
curl -i https://gestion.habekost.cl/soporte-poc/api/me
```

Esperado 200 y 401 respectivamente. Validar seguimiento con notificaciones deshabilitadas.

## 3. Actualizar Teams

Descargar `/opt/soporte-teams-poc/teams-app.zip` al equipo local. En https://admin.teams.microsoft.com > Aplicaciones de Teams > Administrar aplicaciones, buscar la aplicación existente y cargar la versión nueva mediante la opción de actualización del paquete. Se conserva el ID y se incrementa la versión a 1.1.0. Si solo se instaló manualmente, actualizar o reinstalar la app personalizada para las dos cuentas de prueba. Revisar que cada destinatario tenga instalada la versión actualizada en ámbito personal y haya aceptado el nuevo permiso RSC (según las políticas del tenant). No desinstalar la app de todos los usuarios sin verificar el alcance.

## 4. Activar notificaciones

Editar `.env`, cambiar `TEAMS_NOTIFICATIONS_ENABLED=true` y reiniciar solo el backend. El secreto se usa exclusivamente en servidor para obtener un token Graph mediante client credentials. Los eventos se encolan aun con notificaciones deshabilitadas; al habilitarlas, se enviarán los pendientes generados desde esta versión. No se encolan los eventos de la versión anterior.

## 5. Pruebas

- Solicitante: crear solicitud ficticia, abrir Mis solicitudes, filtrar estado, entrar en seguimiento y agregar comentario.
- Desarrollador: verificar la actividad nativa de Teams, abrirla y comprobar que muestra el ticket correcto; asignar responsable, cambiar estado y responder.
- Solicitante: verificar notificación, estado y respuesta; intentar consultar por ID un ticket ajeno desde la API (debe devolver 404), y modificar estado por PATCH (403).
- Verificar que no se notifica al actor de la propia acción. Los comentarios son compartidos; cerrada la solicitud, no se permiten nuevos comentarios. Las notificaciones respetan preferencias de Teams y pueden no aparecer como banners.
- Las listas muestran los últimos 200 registros de su ámbito. Se puede consultar un ticket anterior mediante su vínculo directo. La cola reintenta hasta 8 veces (espera creciente y Retry-After de Graph); una falla no revierte el ticket. Una caída entre aceptación de Graph y confirmación de BD puede producir un aviso duplicado.

Diagnóstico (usuario postgres):

```bash
sudo -u postgres psql -d soporte_poc -c "SELECT id,ticket_id,activity_type,attempts,sent_at,next_attempt_at,last_error FROM ticket_notifications ORDER BY id DESC LIMIT 30;"
```

`sent_at` no nulo indica aceptación por Graph, no lectura por el usuario. Si 403, revisar RSC y la versión instalada. Si 401, revisar secreto y tenant. Después de resolver la causa, reintentar un aviso agotado indicando su ID:

```sql
UPDATE ticket_notifications SET attempts=0,next_attempt_at=now(),last_error=NULL WHERE id=123 AND sent_at IS NULL;
```

Para revertir: detener POC, restaurar archivos de respaldo (incluido `.env` si corresponde), reconstruir frontend y arrancar. La versión anterior no usa las nuevas tablas; no eliminarlas. Si se requiere restaurar el manifiesto, cargar un paquete con una versión superior y las capacidades anteriores según las políticas de Teams. No restaurar el dump sobre la BD activa sin revisar las solicitudes ingresadas después del respaldo.

Validación local: sintaxis JS; integración real pendiente en Entra, Teams y PostgreSQL del VPS. No se incorporó carga de adjuntos ni se modificó el mecanismo de autorización por Object ID.
