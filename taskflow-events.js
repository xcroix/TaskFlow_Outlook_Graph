/* ============================================================
   TaskFlow – Event-based handler
   Archivo: taskflow-events.js
   Comentarios en castellano
   ============================================================ */

/* global Office */

Office.onReady(() => {
  console.log('[TaskFlow] Event handler ready');
});

/**
 * Se ejecuta al seleccionar un email en Outlook.
 * Guarda el itemId real para que index_v3-4x.html lo use.
 */
function onItemSelected(event) {
  try {
    const item = Office?.context?.mailbox?.item;

    if (!item || !item.itemId) {
      console.warn('[TaskFlow] itemId no disponible');
      event.completed();
      return;
    }

    // Guardamos el itemId como fuente de verdad
    sessionStorage.setItem('TASKFLOW_ITEM_ID', item.itemId);

    console.log('[TaskFlow] ItemSelected:', item.itemId);

  } catch (e) {
    console.error('[TaskFlow] onItemSelected error', e);
  } finally {
    event.completed();
  }
}

// Outlook requiere que sea global
window.onItemSelected = onItemSelected;