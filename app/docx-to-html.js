/* =====================================================================
 * docx-to-html.js — Parser propio de DOCX a HTML con formato
 * =====================================================================
 * Sustituye a mammoth en la conversión de DOCX a HTML.
 * Mammoth descarta colores, resaltados, tachados, etc. Este parser
 * los preserva usando <span style="..."> / <mark> / <strong> / <em>.
 *
 * Entrada:  ArrayBuffer (contenido de un .docx)
 * Salida:   Promise<string> HTML con <p>, <table>, y formato inline.
 *
 * Estado: FASE 1 (mínimo). Solo párrafos, texto y tablas sin formato.
 * ===================================================================== */
(function () {
  "use strict";
  // ---------- utilidades XML ----------
  function elementosHijos(nodo, tag) {
    // Devuelve los hijos directos con ese tag (ignora namespace: usa localName)
    const out = [];
    if (!nodo || !nodo.childNodes) return out;
    for (let i = 0; i < nodo.childNodes.length; i++) {
      const n = nodo.childNodes[i];
      if (n.nodeType === 1 && (!tag || n.localName === tag)) out.push(n);
    }
    return out;
  }
  function primerHijo(nodo, tag) {
    if (!nodo || !nodo.childNodes) return null;
    for (let i = 0; i < nodo.childNodes.length; i++) {
      const n = nodo.childNodes[i];
      if (n.nodeType === 1 && n.localName === tag) return n;
    }
    return null;
  }
  function attr(nodo, nombre) {
    if (!nodo) return null;
    return nodo.getAttribute(nombre) || nodo.getAttribute("w:" + nombre) || null;
  }
  function escHtml(s) {
    return String(s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }
  // ---------- parser de un <w:r> (run) ----------
  // FASE 2: extrae texto + formato inline (negrita, cursiva, subrayado,
  // tachado, color de fuente, color de fondo).
  function leerFormatoRun(run) {
    const fmt = { b:false, i:false, u:false, s:false, color:null, bg:null };
    // Buscar <w:rPr> hijo del run
    const rPr = elementosHijos(run, "rPr")[0];
    if (!rPr) return fmt;
    const props = elementosHijos(rPr, null);
    for (const pr of props) {
      const val = pr.getAttribute && pr.getAttribute("w:val");
      switch (pr.localName) {
        case "b":
          if (val === null || (val !== "0" && val !== "false")) fmt.b = true;
          break;
        case "i":
          if (val === null || (val !== "0" && val !== "false")) fmt.i = true;
          break;
        case "u":
          if (val && val !== "none") fmt.u = true;
          break;
        case "strike":
          if (val === null || (val !== "0" && val !== "false")) fmt.s = true;
          break;
        case "color":
          if (val && val !== "auto") fmt.color = val;
          break;
        case "shd": {
          const fill = pr.getAttribute && pr.getAttribute("w:fill");
          if (fill && fill !== "auto") fmt.bg = fill;
          break;
        }
      }
    }
    return fmt;
  }
  function aplicarFormato(htmlTexto, fmt) {
    let out = htmlTexto;
    if (fmt.s)     out = "<s>" + out + "</s>";
    if (fmt.u)     out = "<u>" + out + "</u>";
    if (fmt.i)     out = "<em>" + out + "</em>";
    if (fmt.b)     out = "<strong>" + out + "</strong>";
    if (fmt.bg)    out = '<span style="background:#' + fmt.bg + '">' + out + "</span>";
    if (fmt.color) out = '<span style="color:#' + fmt.color + '">' + out + "</span>";
    return out;
  }
  function procesarRun(run) {
    let texto = "";
    const hijos = elementosHijos(run, null);
    for (const h of hijos) {
      switch (h.localName) {
        case "t":
          texto += h.textContent || "";
          break;
        case "tab":
          texto += "\t";
          break;
        case "br":
        case "cr":
          texto += "\n";
          break;
      }
    }
    if (!texto) return "";
    // Escapamos el texto ANTES de envolver en etiquetas de formato.
    let html = escHtml(texto).replace(/\n/g, "<br>");
    const fmt = leerFormatoRun(run);
    return aplicarFormato(html, fmt);
  }
  // ---------- parser de un <w:p> (párrafo) ----------
  // FASE 1: concatena el texto de todos los runs; devuelve <p>...</p>.
  function procesarParrafo(p) {
    let texto = "";
    const hijos = elementosHijos(p, null);
    for (const h of hijos) {
      switch (h.localName) {
        case "r":
          texto += procesarRun(h);
          break;
        case "hyperlink": {
          // Recurre: el hyperlink envuelve runs
          for (const r of elementosHijos(h, "r")) {
            texto += procesarRun(r);
          }
          break;
        }
        // pPr, bookmarkStart, bookmarkEnd, commentRangeStart... se ignoran en FASE 1
      }
    }
    // El texto de cada run YA viene escapado y con formato HTML.
    // Aquí solo lo concatenamos tal cual (no volver a escapar).
    return "<p>" + texto + "</p>";
  }
  // ---------- parser de una <w:tbl> ----------
  function procesarTabla(tbl) {
    const filas = elementosHijos(tbl, "tr");
    let html = "<table>";
    for (const tr of filas) {
      html += "<tr>";
      const celdas = elementosHijos(tr, "tc");
      for (const tc of celdas) {
        // Una celda puede contener varios <w:p> y <w:tbl> anidados;
        // de momento sumamos los párrafos hijos directos.
        const parrafos = elementosHijos(tc, "p");
        let celdaHtml = "";
        for (const p of parrafos) {
          celdaHtml += procesarParrafo(p);
        }
        html += "<td>" + celdaHtml + "</td>";
      }
      html += "</tr>";
    }
    html += "</table>";
    return html;
  }
  // ---------- parser del body ----------
  function procesarBody(body) {
    const bloques = elementosHijos(body, null);
    let html = "";
    for (const b of bloques) {
      switch (b.localName) {
        case "p":
          html += procesarParrafo(b);
          break;
        case "tbl":
          html += procesarTabla(b);
          break;
        // sectPr, sdt, etc.: se ignoran en FASE 1
      }
    }
    return html;
  }
  // ---------- API pública ----------
  // parseDocx(arrayBuffer) → Promise<string>
  async function parseDocx(arrayBuffer) {
    if (typeof JSZip === "undefined") {
      throw new Error("JSZip no está cargado. Añade <script src='./lib/jszip.min.js'></script> en index.html.");
    }
    const zip = await JSZip.loadAsync(arrayBuffer);
    const file = zip.file("word/document.xml");
    if (!file) throw new Error("word/document.xml no encontrado dentro del DOCX.");
    const xmlStr = await file.async("string");
    // Parsear XML con el parser del navegador
    const parser = new DOMParser();
    const dom = parser.parseFromString(xmlStr, "application/xml");
    // Detectar error de parseo
    const err = dom.getElementsByTagName("parsererror")[0];
    if (err) throw new Error("XML inválido: " + err.textContent.slice(0, 200));
    const doc = dom.documentElement; // <w:document>
    const body = primerHijo(doc, "body");
    if (!body) throw new Error("<w:body> no encontrado.");
    return procesarBody(body);
  }
  // Exponer global
  window.DocxToHtml = { parseDocx };
})();
