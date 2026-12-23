# Procedimiento de gestión — Soporte Habekost

Este documento describe cómo operar la mesa de soporte en Microsoft Teams: perfiles, acceso, estados, atención diaria, comunicación, indicadores y administración. Se basa en el comportamiento implementado en el sistema.

## 1. Alcance

- Aplicación privada en Teams para registrar y atender solicitudes de soporte de una sola empresa.
- Registro inmutable: la solicitud original y los mensajes no se editan ni se eliminan. Todo cambio queda en el historial con autor y fecha.
- La información se guarda en PostgreSQL. Las imágenes adjuntas (PNG, JPG, WEBP o GIF, hasta 2 por envío y 4 MB cada una) se guardan en la base de datos.

## 2. Perfiles y acceso

| Perfil | Quién es | Qué puede hacer |
| --- | --- | --- |
| Solicitante | Usuario autorizado por IAM | Crear solicitudes, ver las propias, responder, validar, cancelar, reabrir una solicitud resuelta y consultar la base de conocimiento. |
| Desarrollador | Responsable de soporte (`is_agent`) | Todo lo del solicitante y además gestionar cualquier solicitud, registrar horas, subtareas, vínculos, indicadores y artículos de conocimiento. |
| Administrador | Responsable de configuración (`is_admin`) | Gestionar usuarios, aplicaciones, atributos, plazos y reglas de notificación. También puede crear y editar artículos de conocimiento. |

Reglas de acceso:

- El ingreso se hace por SSO de Entra ID desde Teams. El backend obtiene el correo del token, nunca del frontend.
- Si IAM está activo (`IAM_BASE_URL` e `IAM_SERVICE_TOKEN`), el backend consulta `POST /iam/api/integrations/auth/access/verify` con `Authorization: Bearer <token de servicio>` y `{"email":"usuario@habekost.cl"}`. Solo crea la sesión si la respuesta trae `authorized: true`.
- Con IAM activo, el primer ingreso crea al usuario en `support_users`. Los roles IAM `agent`, `developer`, `support` y `staff` lo marcan como desarrollador; `admin` lo marca como administrador. Los permisos existentes no se degradan.
- Sin IAM configurado, el acceso se controla con `REQUESTER_OIDS` y la tabla `support_users`.
- Un usuario deshabilitado no puede usar la API ni recibir notificaciones.
- El solicitante solo ve sus propias solicitudes. Si intenta leer una ajena recibe 404 y si intenta gestionar recibe 403.

## 3. Estados y ciclo de vida

| Estado | Significado | Quién actúa |
| --- | --- | --- |
| Recibida | Solicitud nueva, sin responsable. | Informática (asignar). |
| Asignada | Tiene responsable, aún sin atención iniciada. | Desarrollador asignado. |
| En atención | El equipo está trabajando en ella. | Desarrollador. |
| Esperando al solicitante | Falta información, una prueba o una respuesta. | Solicitante. |
| En espera externa | Se espera a un tercero o proveedor. | Desarrollador hace seguimiento. |
| Programada | Trabajo planificado con fecha comprometida. | Desarrollador. |
| Resuelta | Solución entregada, pendiente de validación. | Solicitante (aceptar o reabrir). |
| Cerrada | Solicitante aceptó la solución o informática la cerró. | — |
| Rechazada | No corresponde atenderla. Exige motivo. | — |
| Cancelada | El solicitante o informática la anula. Exige motivo. | — |

Automatismos:

- Al asignar un responsable a una solicitud `Recibida`, el estado pasa a `Asignada`. Si se quita el responsable de una `Asignada`, vuelve a `Recibida`.
- Al enviar una solicitud de información o de prueba, el estado pasa a `Esperando al solicitante` y la próxima acción queda en el solicitante.
- Al enviar una solicitud de validación, o una comunicación de resolución marcada "requiere validación", el estado pasa a `Resuelta` y la próxima acción queda en el solicitante.
- Cuando el solicitante responde una acción pendiente en estado `Esperando al solicitante` o `Resuelta`, el estado vuelve a `En atención` (o `Recibida` si no tiene responsable) y la próxima acción pasa al desarrollador.
- `Cerrada`, `Rechazada` y `Cancelada` son estados finales: no admiten mensajes. Para continuar hay que reabrir.
- Al pasar a un estado final se limpia la próxima acción.
- Solo se puede reabrir una solicitud `Resuelta`, `Cerrada`, `Rechazada` o `Cancelada`. El solicitante solo puede reabrir una `Resuelta`. Al reabrir, queda `En atención` si tiene responsable o `Recibida` si no lo tiene.

## 4. Próxima acción

Cada solicitud activa debe tener una próxima acción clara:

- **Responsable de la próxima acción**: un desarrollador o el propio solicitante.
- **Próxima acción**: texto breve de lo que falta.
- **Fecha límite**: fecha para completarla.

El bloque de encabezado del detalle muestra siempre el estado, la próxima acción y su vencimiento. Úsalo para decidir qué hacer al abrir una solicitud. Si la acción es del solicitante, el sistema la registra automáticamente al enviar solicitudes de información, prueba o validación.

## 5. Procedimiento diario

### 5.1 Solicitante

1. Abrir la app en Teams y pulsar **Nueva solicitud**.
2. Elegir la aplicación y completar título y descripción. Adjuntar imágenes si ayudan a entender el problema.
3. Completar los atributos configurados (tipo, impacto y urgencia son obligatorios cuando están activos).
4. Enviar. La solicitud queda en `Recibida` y se avisa a los desarrolladores habilitados.
5. Revisar **Pendientes de mi respuesta** cuando informática pida información o una prueba. Responder desde la pestaña **Conversación**; la acción vuelve al desarrollador.
6. Revisar **Pendientes de validación** cuando la solicitud esté `Resuelta`. Desde **Gestión y clasificación** se puede:
   - **Aceptar solución y cerrar**: deja la solicitud en `Cerrada`.
   - **Reabrir solicitud**: exige motivo y devuelve la atención al desarrollador.
7. Para anular una solicitud activa, usar **Cancelar solicitud** con motivo.
8. Consultar **Historial** para ver solicitudes finalizadas.

### 5.2 Desarrollador

1. Abrir **Bandeja de soporte** (`all`) y revisar primero **Sin asignar** y **Pendientes de mi acción**.
2. Abrir la solicitud. El encabezado y la próxima acción quedan fijos arriba; el resto se organiza en pestañas.
3. En **Gestión y clasificación**:
   - Asignar responsable (al hacerlo pasa a `Asignada`).
   - Definir prioridad, fecha comprometida, causa raíz y clasificación.
   - Registrar la próxima acción, su responsable y su fecha límite.
   - Marcar **Derivada a desarrollo** si corresponde a un equipo de desarrollo.
   - Guardar cambios. Si se rechaza o cancela, escribir el motivo en el campo correspondiente.
4. En **Conversación**, responder con el tipo de mensaje adecuado:
   - **Comentario informativo**: avance o antecedente.
   - **Solicitud de información** o **Solicitud de realizar una prueba**: pasa a `Esperando al solicitante`; indicar fecha límite si corresponde.
   - **Solicitud de validación** o **Comunicación de resolución** con validación: pasa a `Resuelta`.
   - **Comunicación de resolución** sin validación: resuelve sin esperar confirmación.
   - **Nota interna**: solo la ve informática; no se notifica al solicitante.
5. En **Registro de horas**, anotar los minutos trabajados (1 a 1440), la fecha y un detalle breve. Es la base de las horas por aplicación, contrato y desarrollador en Indicadores.
6. En **Solicitudes relacionadas**, vincular solicitudes del mismo problema por número.
7. En **Subtareas**, dividir el trabajo y marcarlas al completarlas.
8. En **Historial**, revisar los cambios registrados.
9. Cerrar la atención cuando el solicitante acepte la solución. Si la solicitud queda `Resuelta` sin validación, informática puede cambiarla a `Cerrada` manualmente.

### 5.3 Administrador

1. **Usuarios y perfiles**: agregar o editar usuarios por Object ID de Entra, nombre, correo, perfil y estado. El sistema exige al menos un desarrollador y un administrador habilitados.
2. **Aplicaciones**: crear, renombrar o habilitar las aplicaciones que aparecen al crear una solicitud.
3. **Configuración**:
   - Activar o desactivar atributos solicitados al crear (tipo, módulo, contrato, departamento, impacto, urgencia).
   - Definir plazos de recordatorio en horas: aviso antes de la acción pendiente, aviso antes de la fecha comprometida y frecuencia de repetición cuando está vencida.
   - Activar o desactivar cada regla de notificación.
4. **Base de conocimiento**: crear y mantener artículos con soluciones o procedimientos reutilizables, opcionalmente asociados a una aplicación.

## 6. Detalle de la solicitud

El detalle tiene dos zonas:

- **Zona fija superior**: botón para volver, estado, número, título, aplicación, solicitante, responsable, fecha de actualización, clasificación y el recuadro de próxima acción con su fecha límite.
- **Pestañas**:
  - **Conversación**: descripción, imágenes de la solicitud, conversación con imágenes y el formulario para agregar un mensaje.
  - **Gestión y clasificación**: controles de gestión (solo desarrollador) o datos de clasificación y acciones del solicitante.
  - **Registro de horas**: solo desarrollador.
  - **Solicitudes relacionadas**: visible para solicitante y desarrollador; solo el desarrollador vincula o quita.
  - **Subtareas**: solo desarrollador.
  - **Historial**: línea de tiempo de cambios.

La pestaña activa se mantiene al recargar la misma solicitud y vuelve a **Conversación** al abrir otra solicitud o cerrar el detalle.

## 7. Comunicación

| Tipo de mensaje | Quién lo envía | Efecto en el estado | Aviso al solicitante |
| --- | --- | --- | --- |
| Comentario informativo | Desarrollador | Ninguno | Sí |
| Solicitud de información | Desarrollador | `Esperando al solicitante` | Sí, requiere respuesta |
| Solicitud de realizar una prueba | Desarrollador | `Esperando al solicitante` | Sí, requiere respuesta |
| Solicitud de validación | Desarrollador | `Resuelta` | Sí, requiere validación |
| Comunicación de resolución | Desarrollador | `Resuelta` | Sí; si requiere validación, pide confirmación |
| Nota interna | Desarrollador | Ninguno | No; oculta para el solicitante |
| Comentario del solicitante | Solicitante | Ninguno | — |
| Respuesta del solicitante | Solicitante, cuando tiene la próxima acción | `En atención` o `Recibida` | Avisa al responsable |

Buenas prácticas:

- No pedir información en un comentario común si se espera respuesta: usar **Solicitud de información** para que quede registrada la próxima acción y la fecha límite.
- No usar notas internas para comunicar avances al solicitante.
- Cerrar el ciclo con **Comunicación de resolución** y dejar explícito si requiere validación.

## 8. Notificaciones y recordatorios

Las notificaciones se envían por Teams a la persona responsable de la acción o de la solicitud. Nunca se avisa al actor de su propia acción.

Reglas configurables: nueva solicitud, solicitud asignada, solicitud actualizada, comentario informativo, solicitud de información o acción, respuesta del solicitante, recordatorio de acción pendiente, vencimiento de fecha comprometida, resolución pendiente de validación, reapertura e incidentes críticos.

Los recordatorios automáticos:

- Avisan antes de la fecha límite de la próxima acción.
- Repiten el aviso si la acción está vencida, según la frecuencia configurada.
- Avisan antes de la fecha comprometida y repiten si está vencida.
- Se encolan con clave única para no duplicarse.

Los avisos se envían aunque el estado del ticket no cambie. La cola reintenta hasta 8 veces. Una falla de notificación no revierte la operación de la solicitud.

## 9. Indicadores

Disponibles para desarrolladores y administradores en la pestaña **Indicadores**. Se calculan sobre todas las solicitudes:

- Recibidas, resueltas, pendientes y sin asignar.
- Tiempo promedio de primera respuesta y de resolución.
- Espera del solicitante y atención efectiva (horas en estados de trabajo).
- Cumplimiento de fecha comprometida (resueltas dentro de la fecha).
- Antigüedad promedio de solicitudes activas.
- Porcentaje de reabiertas.
- Acciones vencidas y fechas comprometidas vencidas.
- Horas por aplicación, contrato y desarrollador (según registro de horas).
- Incidentes recurrentes por aplicación y módulo (tipo Incidente, más de uno).
- Distribución por estado.

Lectura sugerida:

- Revisar cada semana las acciones y fechas vencidas para priorizar.
- Usar la antigüedad promedio y el cumplimiento de fecha para detectar atrasos.
- Usar los incidentes recurrentes y las horas por aplicación para alimentar la base de conocimiento y decidir mejoras.

## 10. Reglas de control

- Toda solicitud activa debe tener responsable y próxima acción con fecha límite.
- Todo rechazo o cancelación debe registrar un motivo.
- Las solicitudes finales no reciben mensajes; si el tema continúa, se reabre con motivo.
- Las horas se registran en la misma solicitud y el mismo día del trabajo cuando sea posible.
- Los cambios de clasificación y estado quedan en el historial; no se corrige un registro, se agrega uno nuevo.
- Los permisos se administran en **Usuarios y perfiles**; con IAM activo, el ingreso depende de la autorización de IAM y los roles IAM pueden promover permisos.

## 11. Diagnóstico rápido

- **Sin acceso**: verificar autorización en IAM (o `REQUESTER_OIDS`/usuario habilitado en `support_users`), que la app se abra desde Teams y que la configuración de Entra ID sea correcta.
- **No llegan notificaciones**: revisar `TEAMS_NOTIFICATIONS_ENABLED=true`, `ENTRA_CLIENT_SECRET` y la cola en `ticket_notifications` (columnas `sent_at` y `last_error`). Revisar también las reglas y plazos en Configuración.
- **Indicadores en cero**: confirmar que existan solicitudes con los datos correspondientes (por ejemplo, horas registradas para el resumen de horas).

## 12. Referencias

- Instalación y actualización: [README.md](README.md) y [ACTUALIZACION.md](ACTUALIZACION.md).
- Despliegue automatizado: [deploy/README.md](deploy/README.md).
