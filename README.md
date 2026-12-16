# Actualización 1.2.0

Para actualizar una instalación existente, seguir [ACTUALIZACION.md](ACTUALIZACION.md). Las instrucciones siguientes corresponden al despliegue inicial de la versión 1.0.0.

# Soporte Habekost - prueba de concepto para Microsoft Teams

Aplicacion privada, pestana personal de Teams. Node.js 22+, Express, PostgreSQL, TeamsJS y Microsoft Entra ID SSO. Sin Power Platform, bot, Graph ni secretos de Entra. Usar solo solicitudes ficticias. No es una implementacion de produccion.

## 1. Preparar Microsoft Entra

En https://entra.microsoft.com > Aplicaciones > Registros de aplicaciones > Nuevo registro:
- Nombre: Soporte Habekost POC.
- Solo cuentas de este directorio (single tenant).
- Dejar URI de redireccion vacia para esta prueba SSO.
- Copiar Application (client) ID y Directory (tenant) ID.
- Exponer una API: Application ID URI `api://DOMINIO/CLIENT_ID` (DOMINIO es el hostname HTTPS real, sin ruta ni protocolo).
- Crear ambito delegado `access_as_user`, habilitado, con consentimiento segun politica corporativa.
- En aplicaciones cliente autorizadas, agregar `1fec8e78-bce4-4aaf-ab1b-5451cc387264` (Teams escritorio/movil) y `5e3ce6c0-2b1f-4285-8d4b-75ee78787346` (Teams web), marcando `access_as_user` para ambos.
- En el manifiesto de Entra, configurar `api.requestedAccessTokenVersion` en `2` (o el campo equivalente `accessTokenAcceptedVersion` si aparece en el editor anterior). Guardar.
- Obtener los Object ID de las cuentas de prueba desde Entra > Usuarios. No confundirlos con el Application ID.
- Si la politica de consentimiento requiere aprobacion, pedirla al administrador. Si Entra rechaza el dominio del URI, usar un dominio verificado permitido por el tenant.

Referencia: https://learn.microsoft.com/en-us/microsoftteams/platform/tabs/how-to/authentication/tab-sso-register-aad

## 2. Base de datos separada

En el VPS, entrar con `sudo -u postgres psql` y ejecutar:

```sql
CREATE ROLE soporte_poc LOGIN;
\password soporte_poc
CREATE DATABASE soporte_poc OWNER soporte_poc;
\q
```

La tabla tickets se crea al iniciar. No utiliza ni modifica las bases existentes. Si el password contiene caracteres reservados de URL, codificarlos en DATABASE_URL.

## 3. Aplicacion

En la carpeta del proyecto, con Node.js 22 o superior:

```bash
cp .env.example .env
chmod 600 .env
# Editar .env con los datos reales.
npm install
npm run build
npm start
```

Configurar PUBLIC_URL, ENTRA_TENANT_ID, ENTRA_CLIENT_ID, DATABASE_URL, REQUESTER_OIDS (IDs separados por comas) y AGENTS_JSON (mapa JSON de Object ID a nombre). La URL debe terminar en `/`. Solo las cuentas listadas pueden usar la API. Para dos desarrolladores, agregar ambos al JSON. El puerto 4280 es configurable; comprobar que este libre.

## 4. HTTPS mediante Nginx

Ejemplo si se reutiliza un dominio HTTPS existente y una ruta independiente `/soporte-poc/`. Definir PUBLIC_URL con el dominio y esa ruta. Agregar dentro del bloque server HTTPS existente, no sustituir otras rutas:

```nginx
location = /soporte-poc { return 301 /soporte-poc/; }
location /soporte-poc/ {
    proxy_pass http://127.0.0.1:4280/;
    proxy_set_header Host $host;
    proxy_set_header X-Forwarded-Proto $scheme;
    proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
}
```

```bash
sudo nginx -t && sudo systemctl reload nginx
curl -I https://TU-DOMINIO/soporte-poc/
```

No debe existir un X-Frame-Options DENY/SAMEORIGIN ni un segundo CSP frame-ancestors que bloquee Teams. El backend ya establece frame-ancestors para Teams y cloud.microsoft. Si hay encabezados globales incompatibles, adaptar solo esta ruta, sin debilitar otras aplicaciones. En un navegador normal no se puede completar el SSO de esta prueba: abrir la app desde Teams.

El despliegue automatizado para `https://gestion.habekost.cl/soporte-poc/` se documenta en [deploy/README.md](deploy/README.md). Incluye el workflow de GitHub Actions, la unidad systemd y el snippet de Nginx.

## 5. Paquete Teams

```bash
npm run package:teams
```

Genera teams-app.zip (manifest.json, color.png y outline.png). No subir el ZIP de codigo fuente a Teams. En Teams escritorio o web: Aplicaciones > Administrar tus aplicaciones > Cargar una aplicacion > Cargar una aplicacion personalizada > seleccionar teams-app.zip. Cada cuenta de prueba debe instalarlo, o un administrador puede distribuirlo de manera limitada desde https://admin.teams.microsoft.com. Si no aparece la opcion, revisar la politica Upload custom apps y el acceso de las cuentas a apps personalizadas. No publicar en toda la empresa para esta prueba.

Referencia: https://learn.microsoft.com/en-us/microsoftteams/platform/concepts/deploy-and-publish/apps-upload

## 6. Prueba de aceptacion

1. Abrir Soporte Habekost desde la cuenta solicitante y enviar una solicitud ficticia.
2. Abrir la misma aplicacion desde la cuenta desarrollador; pulsar Actualizar.
3. Asignar responsable y cambiar estado a En atencion; guardar cambios.
4. Volver a la cuenta solicitante y actualizar: comprobar estado y responsable.
5. Comprobar que el solicitante no tiene controles de gestion, no puede leer solicitudes de otros usuarios y recibe 403 si intenta PATCH mediante la API. Una cuenta fuera de la lista recibe 403.
6. Consultar la BD: `SELECT * FROM tickets ORDER BY id DESC;`.

## Limites

No incluye notificaciones, adjuntos, historial de cambios, SLA, ni despliegue persistente. La API valida firma, expiracion, issuer, audiencia, tenant, scope y Object ID; las autorizaciones se aplican en el servidor. La lista esta limitada a los ultimos 200 registros. No se ha probado contra un tenant Teams real ni se han instalado dependencias en el entorno de generacion. Los archivos privacy.html y terms.html son avisos de prueba, no documentos legales definitivos. Antes de produccion: pruebas de seguridad, auditoria, retencion, control de concurrencia, backups y servicio systemd.
