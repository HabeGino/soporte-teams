# Despliegue de Soporte POC

El workflow `.github/workflows/deploy-production.yml` publica la aplicacion en:

`https://gestion.habekost.cl/soporte-poc/`

## Configuracion de GitHub

Secrets requeridos:

- `VPS_HOST`
- `VPS_USER`
- `VPS_SSH_KEY`

Variables opcionales (los valores por defecto coinciden con los archivos de infraestructura):

- `VPS_SOURCE_DIR=/opt/soporte-teams-poc`
- `VPS_SERVICE_NAME=soporte-teams-poc.service`
- `VPS_SSH_PORT=22` (cambiar si el servidor SSH utiliza otro puerto)

`VPS_HOST` debe contener solamente el hostname o la IP. No incluir `https://`, el usuario, el puerto ni una ruta.

Use el environment de GitHub `production` si desea configurar aprobaciones o restringir los secrets.

## Primera instalacion

1. Crear `/opt/soporte-teams-poc/.env` en el VPS a partir de `.env.example`, con permisos `0600` y propietario `deploy`.
2. Confirmar que `PUBLIC_URL=https://gestion.habekost.cl/soporte-poc/`, `PORT=4280` y `HOST=172.18.0.1`.
3. Ejecutar manualmente el workflow con `instalar_infraestructura=true`.
4. Si el workflow muestra la advertencia de Nginx, agregar dentro del server HTTPS de `gestion.habekost.cl`:

   ```nginx
   include /etc/nginx/snippets/soporte-poc.locations.conf;
   ```

5. Validar y recargar Nginx: `sudo nginx -t && sudo systemctl reload nginx`.

Los despliegues posteriores ocurren al hacer push a `main` o `master`. El workflow conserva el `.env`, compila el cliente, instala solo dependencias de produccion, reinicia systemd y verifica la salud local y publica.
