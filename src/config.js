/*
 * Configuracion del registro de aplicacion en Entra ID (Fase 2).
 *
 * clientId: "Id. de aplicacion (cliente)" del registro "Firma AIE Outlook".
 * tenantId: "Id. de directorio (inquilino)" de AIE.
 *
 * No son secretos: identifican la aplicacion, igual que en cualquier web.
 * Mientras valgan "PENDIENTE", la firma sale sin departamento ni telefono.
 */
export var AUTH = {
  clientId: "b21b8ae8-af1e-4efa-a059-011c155b91d6",
  tenantId: "b8cd95ba-58d2-4108-b409-521a2c5d1bd3"
};

// Horas que se reutilizan los datos de Graph antes de volver a pedirlos.
export var PROFILE_CACHE_HOURS = 24;
