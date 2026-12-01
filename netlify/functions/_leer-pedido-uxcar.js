// Lee un adjunto de Uxcar (PDF de compactos o Excel de cristales) y devuelve su presupuesto-versión
// («7.303-1») y su expediente («794»). El presupuesto es la clave que une los PDF de compactos con el Excel
// de vidrios del mismo pedido.
import * as XLSX from "xlsx";

export async function textoDe(nombre, buffer) {
  const n = String(nombre || "").toLowerCase();
  if (n.endsWith(".pdf")) {
    const pdfjs = await import("pdfjs-dist/legacy/build/pdf.mjs");
    const doc = await pdfjs.getDocument({ data: new Uint8Array(buffer), useSystemFonts: true, isEvalSupported: false }).promise;
    let t = "";
    for (let i = 1; i <= Math.min(2, doc.numPages); i++) {
      const tc = await (await doc.getPage(i)).getTextContent();
      t += " " + tc.items.map((x) => x.str).join(" ");
    }
    return t.replace(/\s+/g, " ");
  }
  if (n.endsWith(".xls") || n.endsWith(".xlsx")) {
    const wb = XLSX.read(buffer, { type: "buffer" });
    let t = "";
    for (const s of wb.SheetNames.slice(0, 2)) t += " " + XLSX.utils.sheet_to_csv(wb.Sheets[s]).replace(/[,;\n\r]+/g, " ");
    return t.replace(/\s+/g, " ");
  }
  return "";
}

export function claves(texto, nombre) {
  const m = String(texto).match(/PRES(?:UPUESTO)?\s*:\s*([\d.]+?)\.?\s*-\s*(\d+)/i);
  const presupuesto = m ? `${m[1]}-${m[2]}` : "";
  const e = String(texto).match(/EXP(?:EDIENTE)?\.?\s*(\d{2,5})/i) || String(nombre || "").match(/(?:exp(?:ediente)?\.?\s*|compactos\s+|cristales\s+)(\d{2,5})/i);
  return { presupuesto, expediente: e ? e[1] : "" };
}
