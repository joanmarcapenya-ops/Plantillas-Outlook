/*
 * Configuración del panel de plantillas (versión 2).
 *
 * El panel lee las plantillas Word de la carpeta de SharePoint indicada aquí,
 * con la cuenta de Microsoft 365 de quien lo usa (permiso delegado, solo lectura).
 * Las subcarpetas son las categorías (Impuestos, Notificaciones AEAT, Renta…).
 * Ninguno de estos datos es secreto: sin una cuenta de Bass4 no dan acceso a nada.
 */
window.CONFIG_PLANTILLAS = {
  sharepoint: {
    activo: true,
    tenantId: "c65d0ba9-3a5b-4f52-93a4-16cf89c410fd",   // BASS4 Asesores, SLP
    clientId: "3874452d-e1fd-4924-86c7-8f0e1497d049",   // app «Plantillas de correo Bass4»
    host: "bass4asesores.sharepoint.com",
    sitio: "/sites/Bass4-Despacho",
    carpeta: "Plantillas correo"                          // dentro de la biblioteca «Documentos»
  },
  mostrarCargaLocal: true   // botones para cargar Word del ordenador (reserva)
};
