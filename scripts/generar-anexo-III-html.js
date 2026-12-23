#!/usr/bin/env node
// Genera data/anexo-III-cuerpo.html desde data/anexo-III.json
// Uso: node scripts/generar-anexo-III-html.js
// Fuente única de verdad: data/anexo-III.json
const fs = require("fs");
const path = require("path");
const raiz = path.resolve(__dirname, "..");
const rutaJson = path.join(raiz, "data", "anexo-III.json");
const rutaHtml = path.join(raiz, "data", "anexo-III-cuerpo.html");
const datos = JSON.parse(fs.readFileSync(rutaJson, "utf8"));
if (!datos || !Array.isArray(datos.categorias) || datos.categorias.length === 0) {
  console.error("ERROR: data/anexo-III.json no tiene categorias[]");
  process.exit(1);
}
function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
// Las responsabilidades vienen como texto separado por saltos o "•".
// Partimos en frases limpias.
function trocearResponsabilidades(txt) {
  if (txt == null) return [];
  if (Array.isArray(txt)) {
    return txt.map((s) => String(s).trim()).filter((s) => s.length > 0);
  }
  return String(txt)
    .split(/\n+|•|\u2022/)
    .map((s) => s.trim())
    .filter((s) => s.length > 0);
}
let html = "";
html += '<h1>Anexo III - Clasificación profesional</h1>\n';
if (datos.fuente) {
  html += '<p class="anexo-III-fuente">Fuente: ' + esc(datos.fuente) + "</p>\n";
}
if (datos.notas) {
  html += '<p class="anexo-III-notas">' + esc(datos.notas) + "</p>\n";
}
for (const cat of datos.categorias) {
  const numero = esc(cat.numero || "");
  const nombre = esc(cat.categoria || "");
  html += '<section class="anexo-III-categoria">\n';
  html += '  <h4 class="anexo-III-cabecera"><span class="anexo-III-num">' + numero + "</span> " + nombre + "</h4>\n";
  if (cat.perfil) {
    html += '  <p class="anexo-III-perfil"><em>' + esc(cat.perfil) + "</em></p>\n";
  }
  const meta = [];
  if (cat.formacion)   meta.push("<b>Formación:</b> " + esc(cat.formacion));
  if (cat.experiencia) meta.push("<b>Experiencia:</b> " + esc(cat.experiencia));
  if (cat.nivel)       meta.push("<b>Nivel:</b> " + esc(cat.nivel));
  if (meta.length) {
    html += '  <p class="anexo-III-meta">' + meta.join(" | ") + "</p>\n";
  }
  const frases = trocearResponsabilidades(cat.responsabilidades);
  if (frases.length) {
    html += '  <ul class="anexo-III-lista">\n';
    for (const f of frases) {
      html += "    <li>" + esc(f) + "</li>\n";
    }
    html += "  </ul>\n";
  } else {
    html += '  <p class="anexo-III-vacio">(sin responsabilidades)</p>\n';
  }
  html += "</section>\n";
}
fs.writeFileSync(rutaHtml, html, "utf8");
console.log("OK: " + rutaHtml + " (" + html.length + " bytes, " + datos.categorias.length + " categorías)");
