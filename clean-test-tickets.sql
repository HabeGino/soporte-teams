-- Limpieza de solicitudes de prueba
-- Ejecutar en PostgreSQL (psql o tu cliente). Transacción completa.
-- Si solo quieres borrar las de un usuario, descomenta el filtro por requester_oid.

BEGIN;

-- Tablas hijas (sin ON DELETE CASCADE)
DELETE FROM ticket_notifications;
DELETE FROM ticket_images;
DELETE FROM ticket_time_logs;
DELETE FROM ticket_subtasks;
DELETE FROM ticket_links;
DELETE FROM ticket_status_log;
DELETE FROM ticket_messages;
DELETE FROM ticket_events;

-- Solicitudes
DELETE FROM tickets;

-- Reiniciar secuencias de identidad
ALTER TABLE tickets ALTER COLUMN id RESTART WITH 1;
ALTER TABLE ticket_events ALTER COLUMN id RESTART WITH 1;
ALTER TABLE ticket_messages ALTER COLUMN id RESTART WITH 1;
ALTER TABLE ticket_notifications ALTER COLUMN id RESTART WITH 1;
ALTER TABLE ticket_images ALTER COLUMN id RESTART WITH 1;
ALTER TABLE ticket_subtasks ALTER COLUMN id RESTART WITH 1;
ALTER TABLE ticket_time_logs ALTER COLUMN id RESTART WITH 1;
ALTER TABLE ticket_status_log ALTER COLUMN id RESTART WITH 1;

COMMIT;

-- Para borrar solo las solicitudes de un usuario (reemplaza el OID):
-- DELETE FROM ticket_notifications WHERE ticket_id IN (SELECT id FROM tickets WHERE requester_oid='TU-OID-AQUI');
-- DELETE FROM ticket_images WHERE ticket_id IN (SELECT id FROM tickets WHERE requester_oid='TU-OID-AQUI');
-- DELETE FROM ticket_time_logs WHERE ticket_id IN (SELECT id FROM tickets WHERE requester_oid='TU-OID-AQUI');
-- DELETE FROM ticket_subtasks WHERE ticket_id IN (SELECT id FROM tickets WHERE requester_oid='TU-OID-AQUI');
-- DELETE FROM ticket_links WHERE ticket_id IN (SELECT id FROM tickets WHERE requester_oid='TU-OID-AQUI') OR related_id IN (SELECT id FROM tickets WHERE requester_oid='TU-OID-AQUI');
-- DELETE FROM ticket_status_log WHERE ticket_id IN (SELECT id FROM tickets WHERE requester_oid='TU-OID-AQUI');
-- DELETE FROM ticket_messages WHERE ticket_id IN (SELECT id FROM tickets WHERE requester_oid='TU-OID-AQUI');
-- DELETE FROM ticket_events WHERE ticket_id IN (SELECT id FROM tickets WHERE requester_oid='TU-OID-AQUI');
-- DELETE FROM tickets WHERE requester_oid='TU-OID-AQUI';