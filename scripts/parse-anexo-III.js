#!/usr/bin/env node
/**
 * Parser del PDF "Categorías profesionales.pdf" (Anexo III).
 * Entrada: XML generado con `pdftohtml -xml`
 * Salida:  JSON con los 8 perfiles y sus responsabilidades.
 *
 * Uso:
 *   node scripts/parse-anexo-III.js /tmp/anexo-III-xml.xml data/anexo-III.json
 */
const fs = require('fs');
const path = require('path');
// ---------- Configuración: cortes de columna por coordenada X ----------
const COLS = {
  categoria:       { min: 0,   max: 187 },
  perfil:          { min: 188, max: 341 },
  formacion:       { min: 342, max: 482 },
  experiencia:     { min: 483, max: 590 },
  nivel:           { min: 590, max: 712 },
  responsabilidad: { min: 713, max: 1020 },
  // >1020  → viñetas y basura invisible: se ignora
};
function clasificarColumna(left) {
  for (const [nombre, r] of Object.entries(COLS)) {
    if (left >= r.min && left <= r.max) return nombre;
  }
  return null;
}
// ---------- Limpieza de texto ----------
function limpiarTexto(s) {
  return s
    .replace(/<[^>]+>/g, '')          // quita <b>, </b>, <i>...
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#([0-9]+);/g, (_, n) => String.fromCodePoint(parseInt(n, 10)))
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/\s+/g, ' ')
    .trim();
}
// ---------- Extracción de todos los <text> del XML ----------
function extraerTextos(xml) {
  const re = /<text\s+top="(\d+)"\s+left="(\d+)"[^>]*?font="(\d+)"[^>]*>([\s\S]*?)<\/text>/g;
  const items = [];
  let m;
  while ((m = re.exec(xml)) !== null) {
    const top = parseInt(m[1], 10);
    const left = parseInt(m[2], 10);
    const font = m[3];
    let contenido = m[4];
    // Ignorar la basura invisible (font 2) y textos vacíos
    if (font === '2') continue;
    const limpio = limpiarTexto(contenido);
    if (!limpio) continue;
    items.push({ top, left, texto: limpio });
  }
  return items;
}
// ---------- Reconstrucción de bloques por perfil ----------
function construirPerfiles(items) {
  // Ordenar por top y luego por left
  items.sort((a, b) => a.top - b.top || a.left - b.left);
  // Detectar inicios de perfil (posición del "0X." en la columna categoría)
  const inicios = [];
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    if (it.left < 100 && /^0[1-8]\.(\s|$)/.test(it.texto)) {
      inicios.push({ idx: i, top: it.top });
    }
  }
  // Descartar las cabeceras de la tabla (fila superior). Son textos exactos
  // reconocibles; filtrarlos por texto es más fiable que por coordenada, porque
  // el primer bullet del perfil 01 puede estar a la misma altura que algunas
  // cabeceras.
  const CABECERAS = new Set([
    "Categoría",
    "Perfil",
    "Formación mínima",
    "(Recomendable)",
    "Experiencia",
    "Nivel de responsabilidad",
    "Descripción de responsabilidades",
    "Descripciòn de responsabilidades",
  ]);
  for (let i = items.length - 1; i >= 0; i--) {
    if (CABECERAS.has(items[i].texto)) items.splice(i, 1);
  }
  // Recalcular índices de inicios tras el filtrado
  inicios.length = 0;
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    if (it.left < 100 && /^0[1-8]\.(\s|$)/.test(it.texto)) {
      inicios.push({ idx: i, top: it.top });
    }
  }
  // Asignar cada <text> al perfil cuyo inicio esté más cercano por encima.
  // Margen 15px para columnas "de fila" (perfil/formación/experiencia/nivel),
  // porque el PDF a veces coloca la primera línea de esas columnas ligeramente
  // por encima del número de categoría de la misma fila.
  // Margen 0 para la columna responsabilidad (los bullets están a 12px entre
  // perfiles y cualquier margen arrastraría el último bullet del perfil anterior).
  function asignarPerfil(it) {
    const margen = (it.left >= 713) ? 0 : 15;
    let mejor = 0;
    for (let k = 0; k < inicios.length; k++) {
      if (inicios[k].top <= it.top + margen) mejor = k;
      else break;
    }
    return mejor;
  }
  const bloquesPorPerfil = inicios.map(() => []);
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    // Los propios "0X." de categoría se asignan a su perfil por índice directo
    const esInicio = inicios.some(x => x.idx === i);
    if (esInicio) {
      const k = inicios.findIndex(x => x.idx === i);
      bloquesPorPerfil[k].push(it);
      continue;
    }
    bloquesPorPerfil[asignarPerfil(it)].push(it);
  }
  const perfiles = [];
  for (let k = 0; k < inicios.length; k++) {
    const bloque = bloquesPorPerfil[k];
    // Agrupar por columna
    const grupo = {
      categoria: [], perfil: [], formacion: [],
      experiencia: [], nivel: [], responsabilidad: [],
    };
    for (const it of bloque) {
      const col = clasificarColumna(it.left);
      if (!col) continue;
      grupo[col].push(it);
    }
    // Concatenar líneas de cada columna (con espacios)
    const concat = (arr) => arr.map(x => x.texto).join(' ').replace(/\s+/g, ' ').trim();
    // --- Responsabilidades: cada fila visual (top distinta) es un bullet ---
    // Los <text> de la misma línea de bullet vienen en varios trozos con el mismo top.
    // Agrupamos por top (tolerancia ±3 px) y ordenamos por left dentro del grupo.
    const respOrdenadas = grupo.responsabilidad.slice().sort((a, b) => a.top - b.top || a.left - b.left);
    const filas = [];
    for (const it of respOrdenadas) {
      if (filas.length && Math.abs(it.top - filas[filas.length - 1].top) <= 3) {
        filas[filas.length - 1].partes.push(it);
      } else {
        filas.push({ top: it.top, partes: [it] });
      }
    }
    // Cada fila visual → texto concatenado. Detectamos continuación vs bullet nuevo:
    // los bullets reales suelen empezar con mayúscula o estar separados >= 10 px del
    // anterior. Como el PDF no marca viñeta en el texto, agrupamos: si la fila
    // empieza con minúscula o sin punto y venía de arriba sin separación clara,
    // es continuación.
    const bullets = [];
    let actual = null;
    for (let f = 0; f < filas.length; f++) {
      const fila = filas[f];
      const texto = fila.partes.sort((a, b) => a.left - b.left)
                                .map(x => x.texto).join(' ')
                                .replace(/\s+/g, ' ').trim();
      if (!texto) continue;
      if (!actual) {
        actual = { top: fila.top, texto };
      } else {
        const gap = fila.top - actual.topUltimo;
        const anteriorTerminaPunto = /[.:;]$/.test(actual.texto);
        // Si la fila anterior terminó en punto o el hueco es grande (>10), es bullet nuevo.
        // Si no, es continuación.
        if (anteriorTerminaPunto || gap > 12) {
          bullets.push(actual.texto);
          actual = { top: fila.top, texto };
        } else {
          actual.texto += ' ' + texto;
        }
      }
      actual.topUltimo = fila.top;
    }
    if (actual) bullets.push(actual.texto);
    // --- Extraer número y nombre de categoría ---
    const catTexto = concat(grupo.categoria);
    const m = catTexto.match(/^(0[1-8])\.\s*(.+)$/);
    const numero = m ? m[1] : null;
    const nombre = m ? m[2].trim() : catTexto;
    perfiles.push({
      id: 'nivel-' + (numero || perfiles.length + 1),
      numero: numero,
      nombre,
      perfil: concat(grupo.perfil),
      formacion: concat(grupo.formacion),
      experiencia: concat(grupo.experiencia),
      nivel_responsabilidad: concat(grupo.nivel),
      responsabilidades: bullets,
    });
  }
  return perfiles;
}
// ---------- Main ----------
function main() {
  const [, , inPath, outPath] = process.argv;
  if (!inPath || !outPath) {
    console.error('Uso: node parse-anexo-III.js <entrada.xml> <salida.json>');
    process.exit(1);
  }
  const xml = fs.readFileSync(inPath, 'utf8');
  const items = extraerTextos(xml);
  const perfiles = construirPerfiles(items);
  fs.writeFileSync(outPath, JSON.stringify(perfiles, null, 2), 'utf8');
  console.log(`Perfiles: ${perfiles.length}`);
  for (const p of perfiles) {
    console.log(`  ${p.numero}. ${p.nombre}  (${p.responsabilidades.length} bullets)`);
  }
  console.log(`Escrito en: ${outPath}`);
}
main();
