#!/usr/bin/env node
/**
 * Parser del Anexo III (Categorías profesionales) a partir del export
 * XHTML con coordenadas (backups/anexo-III-bbox.xhtml).
 *
 * Genera data/anexo-III.json con el contrato:
 *   [{ id, numero, nombre, perfil, formacion, experiencia,
 *      nivel_responsabilidad, responsabilidades: [string, ...] }, ...]
 *
 * Uso:
 *   node scripts/parse-anexo-III-bbox.js [--dry-run]
 */
const fs = require("fs");
const path = require("path");
const ROOT = path.resolve(__dirname, "..");
const SRC = path.join(ROOT, "backups", "anexo-III-bbox.xhtml");
const OUT = path.join(ROOT, "data", "anexo-III.json");
const DRY = process.argv.includes("--dry-run");
// --- Utilidades ---
function leerWords(xhtml) {
  const re = /<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)"[^>]*>([^<]*)<\/word>/g;
  const out = [];
  let m;
  while ((m = re.exec(xhtml))) {
    out.push({ x0: +m[1], y0: +m[2], x1: +m[3], y1: +m[4], t: m[5] });
  }
  return out;
}
const COLS = [
  { name: "categoria",   x0: 0,   x1: 110 },
  { name: "perfil",      x0: 110, x1: 225 },
  { name: "formacion",   x0: 225, x1: 317 },
  { name: "experiencia", x0: 317, x1: 375 },
  { name: "nivel",       x0: 375, x1: 470 },
  { name: "descripcion", x0: 470, x1: 9999 },
];
const colOf = (x) => (COLS.find(c => x >= c.x0 && x < c.x1) || COLS[0]).name;
// --- Migas conocidas que NO pertenecen a la descripción ---
// Eliminamos estas subcadenas exactas de la descripción (líneas espurias
// que el export coloca en la franja vertical de la fila 05).
const MIGAS = [
  "02 Personal Especialistas",
  "Personal de alta cualificación",
  "(ej. FSS)",
];
function limpiarDescripcion(txt) {
  let t = txt;
  for (const miga of MIGAS) {
    t = t.split(miga).join(" ");
  }
  return t.replace(/\s+/g, " ").trim();
}
// Trocea una descripción en frases por ". " (respetando abreviaturas)
const ABREV = /\b(p\.\s?ej|ej|etc|aprox|vs|Sr|Sra|Dr|Dra|Ud|Uds)\.$/i;
function trocearFrases(txt) {
  if (!txt) return [];
  const trozos = [];
  let buf = "";
  for (let i = 0; i < txt.length; i++) {
    buf += txt[i];
    if (txt[i] === "." && (i + 1 === txt.length || txt[i + 1] === " ")) {
      // ¿es abreviatura? entonces no cortes
      if (ABREV.test(buf)) continue;
      // corta
      const t = buf.trim();
      if (t) trozos.push(t);
      buf = "";
      // salta espacio siguiente
      if (txt[i + 1] === " ") i++;
    }
  }
  if (buf.trim()) trozos.push(buf.trim());
  // Si quedó alguna suelta por abreviatura al final, se une a la anterior
  return trozos.filter(s => s.length > 0);
}
// --- Parseo principal ---
function parse() {
  const xhtml = fs.readFileSync(SRC, "utf8");
  const words = leerWords(xhtml);
  // 1) Anclas: tokens "NN." con y>45
  const anclas = words
    .filter(w => /^\d{2}\.$/.test(w.t) && w.y0 > 45)
    .map(w => ({ num: w.t.slice(0, 2), y: w.y0 }))
    .sort((a, b) => a.y - b.y);
  if (anclas.length === 0) throw new Error("No se encontraron anclas NN.");
  // 2) Fronteras verticales: primera = 45, luego puntos medios entre anclas
  const bounds = [45];
  for (let i = 0; i < anclas.length - 1; i++) {
    bounds.push((anclas[i].y + anclas[i + 1].y) / 2);
  }
  bounds.push(9999);
  // 3) Agrupar palabras por fila -> columna
  const filas = anclas.map(a => ({ num: a.num, cells: {} }));
  for (const w of words) {
    if (w.y0 < 45) continue;
    let idx = 0;
    while (idx < filas.length - 1 && w.y0 >= bounds[idx + 1]) idx++;
    const col = colOf(w.x0);
    (filas[idx].cells[col] ||= []).push(w);
  }
  // 4) Unir cada celda en texto ordenado por (y, x)
  const join = (ws) => {
    if (!ws) return "";
    ws.sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0);
    return ws.map(w => w.t).join(" ").replace(/\s+/g, " ").trim();
  };
  // 5) Construir objetos
  const resultado = filas.map(f => {
    const catTxt = join(f.cells["categoria"]);
    // "NN. Nombre..." -> extraer nombre tras el "NN."
    const m = catTxt.match(/^(\d{2})\.\s*(.+)$/);
    const numero = m ? m[1] : f.num;
    const nombre = m ? m[2].trim() : catTxt.trim();
    const perfil = join(f.cells["perfil"]);
    const formacion = join(f.cells["formacion"]);
    const experiencia = join(f.cells["experiencia"]);
    const nivel = join(f.cells["nivel"]);
    const desc = limpiarDescripcion(join(f.cells["descripcion"]));
    return {
      id: "nivel-" + numero,
      numero,
      nombre,
      perfil,
      formacion,
      experiencia,
      nivel_responsabilidad: nivel,
      responsabilidades: trocearFrases(desc),
    };
  });
  // --- Post-proceso: unir frases cortadas entre filas ---
  for (let i = 0; i < resultado.length - 1; i++) {
    const a = resultado[i], b = resultado[i + 1];
    if (a.responsabilidades.length === 0 || b.responsabilidades.length === 0) continue;
    const ultima = a.responsabilidades[a.responsabilidades.length - 1];
    if (!/[.;]$/.test(ultima)) {
      const primeraB = b.responsabilidades.shift();
      a.responsabilidades[a.responsabilidades.length - 1] = (ultima + " " + primeraB).replace(/\s+/g, " ").trim();
    }
  }
  // --- Correcciones tipográficas puntuales del export ---
  for (const r of resultado) {
    r.responsabilidades = r.responsabilidades.map(s => s.replace(/\bdialog\b/g, "diálogo"));
  }
  return resultado;
}
// --- Main ---
(function main() {
  const data = parse();
  console.log("Categorías parseadas:", data.length);
  data.forEach(d => {
    console.log(
      "  " + d.numero,
      d.nombre.slice(0, 40).padEnd(42),
      "frases=" + d.responsabilidades.length
    );
  });
  if (DRY) {
    console.log("\n[dry-run] No se escribe " + path.relative(ROOT, OUT));
    console.log(JSON.stringify(data[0], null, 2));
    return;
  }
  fs.writeFileSync(OUT, JSON.stringify(data, null, 2) + "\n", "utf8");
  console.log("\nEscrito: " + path.relative(ROOT, OUT));
})();
