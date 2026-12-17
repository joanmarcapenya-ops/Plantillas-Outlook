/*
 * Configuración del panel de plantillas.
 *
 * Versión 1 (ahora): las plantillas se cargan desde el ordenador con los
 * botones «Cargar Word…» / «Cargar carpeta…», o desde la demo incluida.
 *
 * Versión 2 (cuando el proveedor de Microsoft 365 apruebe la aplicación):
 * el panel leerá los Word directamente de la carpeta de SharePoint indicada aquí.
 * Las subcarpetas serán las categorías (Impuestos, Notificaciones AEAT, Renta…).
 */
window.CONFIG_PLANTILLAS = {
  sharepoint: {
    activo: false,          // se activará en la versión 2
    sitio: "",              // p. ej. "bass4.sharepoint.com/sites/Despacho"
    carpeta: "",            // p. ej. "Plantillas correo"
    clientId: ""            // identificador de la aplicación registrada en Microsoft Entra
  },
  mostrarCargaLocal: true   // botones para cargar Word del ordenador
};
