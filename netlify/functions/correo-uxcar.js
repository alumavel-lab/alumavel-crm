// Recibe los correos de Uxcar (Miguel Ángel Bonache) que reenvía el script de Google instalado en el Gmail
// de Alumavel. Por cada adjunto (PDF de compactos o Excel de cristales) lee el presupuesto, sube el archivo a
// Firebase Storage y lo apunta en correoUxcar/pedidos/<presupuesto>. Así el PDF de compactos y el Excel de
// vidrios del mismo presupuesto quedan juntos. El CRM, al abrirse, crea (o rellena) el proyecto en Proyectos / Obras.
// Variable de Netlify necesaria: CORREO_UXCAR_SECRETO (la misma clave que se pone en el script de Google).
import { textoDe, claves } from "./_leer-pedido-uxcar.js";

const DB = "https://crmalumavel-default-rtdb.europe-west1.firebasedatabase.app";
const BUCKET = "crmalumavel.firebasestorage.app";
const WEB_API_KEY = "AIzaSyBf51Gy2drHdUyJ4kCstNdvvV2h3uYe4RM";
const REMITENTE_OK = "uxcar26@gmail.com";

async function auth() {
  const email = (process.env.FIREBASE_ROBOT_EMAIL || "").trim(), password = (process.env.FIREBASE_ROBOT_PASSWORD || "").trim();
  if (email && password) {
    const r = await fetch(`https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=${WEB_API_KEY}`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ email, password, returnSecureToken: true }) });
    const d = await r.json().catch(() => ({}));
    if (r.ok && d.idToken) return { q: `?auth=${encodeURIComponent(d.idToken)}`, token: d.idToken };
  }
  const s = (process.env.FIREBASE_DB_SECRET || "").trim();
  return { q: s ? `?auth=${encodeURIComponent(s)}` : "", token: "" };
}
const clave = (p) => String(p).replace(/\./g, "").replace(/-/g, "_");

export const handler = async (event) => {
  const secreto = (process.env.CORREO_UXCAR_SECRETO || "").trim();
  if (!secreto) return { statusCode: 500, body: "Falta CORREO_UXCAR_SECRETO en Netlify" };
  if (event.httpMethod !== "POST") return { statusCode: 405, body: "Solo POST" };
  let b; try { b = JSON.parse(event.body || "{}"); } catch (e) { return { statusCode: 400, body: "JSON no válido" }; }
  if (b.secreto !== secreto) return { statusCode: 401, body: "No autorizado" };
  if (!String(b.remitente || "").toLowerCase().includes(REMITENTE_OK)) return { statusCode: 200, body: "Remitente ignorado" };
  const id = String(b.messageId || "").replace(/[^\w-]/g, "");
  if (!id) return { statusCode: 400, body: "Falta messageId" };
  // el token del usuario robot sirve también para Storage (no es público: sin él la subida falla y todo queda «pendiente»)
  const { q: A, token } = await auth();
  const get = async (ruta) => (await (await fetch(`${DB}/${ruta}.json${A}`)).json());
  const put = (ruta, v) => fetch(`${DB}/${ruta}.json${A}`, { method: "PUT", body: JSON.stringify(v) });
  if (!b.reintentar && (await get(`correoUxcar/mensajes/${id}`))) return { statusCode: 200, body: "Ya importado" };

  const tipoMail = /vidrio/i.test(b.asunto || "") ? "Cristales" : /compacto/i.test(b.asunto || "") ? "Compactos" : "Pedido";
  const hecho = [], pendientes = [];
  for (const a of b.adjuntos || []) {
    try {
      const buf = Buffer.from(a.base64, "base64");
      const { presupuesto, expediente } = claves(await textoDe(a.nombre, buf), a.nombre);
      const ruta = `correoUxcar/${id}/${Date.now()}-${String(a.nombre).replace(/[^\w.\- ]/g, "_")}`;
      const up = await fetch(`https://firebasestorage.googleapis.com/v0/b/${BUCKET}/o?uploadType=media&name=${encodeURIComponent(ruta)}`, { method: "POST", headers: { "Content-Type": a.mime || "application/octet-stream", ...(token ? { Authorization: `Firebase ${token}` } : {}) }, body: buf });
      if (!up.ok) throw new Error("subida " + up.status);
      const url = `https://firebasestorage.googleapis.com/v0/b/${BUCKET}/o/${encodeURIComponent(ruta)}?alt=media`;
      const doc = { nombre: a.nombre, url, tipo: tipoMail, expediente, mensaje: id, fecha: String(b.fecha || "").slice(0, 10) };
      if (presupuesto) hecho.push({ presupuesto, doc }); else pendientes.push(doc);
    } catch (e) { pendientes.push({ nombre: a.nombre, error: String(e.message || e) }); }
  }
  // Archivos sin presupuesto (p. ej. «EXPEDIENTE 790 aclaracion.pdf»): se unen al presupuesto de los otros
  // archivos del mismo correo que tengan el mismo expediente.
  for (let i = pendientes.length - 1; i >= 0; i--) {
    const d = pendientes[i];
    const hermano = d.url && d.expediente && hecho.find((h) => h.doc.expediente === d.expediente);
    if (hermano) { hecho.push({ presupuesto: hermano.presupuesto, doc: d }); pendientes.splice(i, 1); }
  }
  const porPres = {};
  hecho.forEach((h) => { (porPres[h.presupuesto] = porPres[h.presupuesto] || []).push(h.doc); });
  for (const [pres, docs] of Object.entries(porPres)) {
    const k = clave(pres), previo = (await get(`correoUxcar/pedidos/${k}`)) || {};
    const antes = Array.isArray(previo.docs) ? previo.docs : Object.values(previo.docs || {});
    const lista = [...antes, ...docs.filter((d) => !antes.some((x) => x.mensaje === d.mensaje && x.nombre === d.nombre))]; // sin duplicar al reintentar
    const exps = [...new Set(lista.map((d) => d.expediente).filter(Boolean))];
    await put(`correoUxcar/pedidos/${k}`, { ...previo, presupuesto: pres, expedientes: exps, docs: lista, actualizado: Date.now() });
  }
  if (pendientes.length) await put(`correoUxcar/pendientes/${id}`, { asunto: b.asunto || "", fecha: b.fecha || "", adjuntos: pendientes });
  // Con archivos sin leer NO se marca el correo como hecho ni se devuelve 200: así el script lo vuelve a intentar.
  if (pendientes.length) return { statusCode: 422, body: JSON.stringify({ importados: hecho.length, pendientes: pendientes.length, error: pendientes.map((x) => x.error).filter(Boolean)[0] || "sin presupuesto legible" }) };
  await put(`correoUxcar/mensajes/${id}`, { asunto: b.asunto || "", fecha: b.fecha || "", importados: hecho.length, pendientes: 0 });
  return { statusCode: 200, body: JSON.stringify({ importados: hecho.length, pendientes: 0 }) };
};
