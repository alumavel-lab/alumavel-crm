// Script de Google para el Gmail de alumavel@gmail.com.
// Cada 5 minutos busca correos nuevos de uxcar26@gmail.com con adjuntos y los manda al CRM.
// 1) https://script.google.com → Nuevo proyecto → pegar esto.
// 2) Cambiar SECRETO por la misma clave que se ponga en Netlify (variable CORREO_UXCAR_SECRETO).
// 3) Ejecutar «importarUxcar» una vez (acepta los permisos) y luego, en Activadores (reloj), añadir uno que
//    ejecute «importarUxcar» cada 5 minutos.
const SECRETO = "PON_AQUI_LA_CLAVE";
const URL_CRM = "https://dynamic-eclair-be67a5.netlify.app/.netlify/functions/correo-uxcar";
const DESDE = "2026/11/16"; // solo correos a partir de esta fecha

function importarUxcar() {
  let etiqueta = GmailApp.getUserLabelByName("CRM-importado") || GmailApp.createLabel("CRM-importado");
  const hilos = GmailApp.search(`from:uxcar26@gmail.com has:attachment after:${DESDE} -label:CRM-importado`, 0, 10);
  for (const h of hilos) {
    let ok = true;
    for (const m of h.getMessages()) {
      const adj = m.getAttachments().filter((a) => /\.(pdf|xls|xlsx)$/i.test(a.getName()));
      if (!adj.length) continue;
      const r = UrlFetchApp.fetch(URL_CRM, {
        method: "post", contentType: "application/json", muteHttpExceptions: true,
        payload: JSON.stringify({
          secreto: SECRETO, messageId: m.getId(), asunto: m.getSubject(), remitente: m.getFrom(), fecha: m.getDate().toISOString(),
          adjuntos: adj.map((a) => ({ nombre: a.getName(), mime: a.getContentType(), base64: Utilities.base64Encode(a.getBytes()) })),
        }),
      });
      if (r.getResponseCode() !== 200) ok = false;
    }
    if (ok) h.addLabel(etiqueta);
  }
}
