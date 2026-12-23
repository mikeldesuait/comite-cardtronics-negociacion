// Export DOCX nativo v2 — formato libro
// Requiere: docx.umd.js (window.docx)
// Expone:   window.exportarDocxNativo()
(function () {
  "use strict";
  const COLOR = {
    negro: "1A1A1A",
    gris: "6B6B6B",
    grisClaro: "9A9A9A",
    linea: "B8B8B8",
    azulOscuro: "1F3864",
    blanco: "FFFFFF",
  };
  const FUENTE = "Times New Roman";
  const TAM = { cuerpo: 22, h1: 28, h2: 24, titulo: 44, subtitulo: 26, pequeño: 18 };
  // ----------------------------- utilidades básicas -----------------------------
  function _colorDe(nombre) {
    return COLOR[nombre] || COLOR.negro;
  }
  // Normaliza un color CSS o HTML a "RRGGBB" (sin #, mayusculas).
  // Acepta: "#rgb", "#rrggbb", "rgb(r,g,b)", "rgba(r,g,b,a)".
  // Devuelve null si no es interpretable.
  function normalizarColor(v) {
    if (v == null) return null;
    let s = String(v).trim().toLowerCase();
    if (!s || s === "transparent" || s === "inherit" || s === "initial") return null;
    let m = /^#?([0-9a-f]{3})$/.exec(s);
    if (m) {
      const r = m[1][0], g = m[1][1], b = m[1][2];
      return (r + r + g + g + b + b).toUpperCase();
    }
    m = /^#?([0-9a-f]{6})$/.exec(s);
    if (m) return m[1].toUpperCase();
    m = /^rgba?\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})/.exec(s);
    if (m) {
      const toH = (n) => {
        const x = Math.max(0, Math.min(255, parseInt(n, 10)));
        return x.toString(16).padStart(2, "0").toUpperCase();
      };
      return toH(m[1]) + toH(m[2]) + toH(m[3]);
    }
    return null;
  }
  // Convierte HTML del BOE (o del editor) a TextRuns.
  // Respeta: <b>/<strong> (negrita), <i>/<em> (cursiva), <u> (subrayado),
  // <s>/<strike>/<del> (tachado), <font color="...">, <span style="color:...">,
  // <span style="background-color:...">.
  function htmlATextRuns(html, opts) {
    opts = opts || {};
    const parrafoStyle = {
      font: FUENTE,
      size: opts.size || TAM.cuerpo,
      color: opts.color || COLOR.negro,
      bold: !!opts.bold,
      italics: !!opts.italics,
    };
    if (html == null) return [];
    const txt = String(html);
    if (!/[<>&]/.test(txt)) {
      return [new docx.TextRun({ ...parrafoStyle, text: txt })];
    }
    const cont = document.createElement("div");
    cont.innerHTML = txt;
    const runs = [];
    (function recorrer(nodo, estilo) {
      for (const hijo of Array.from(nodo.childNodes)) {
        if (hijo.nodeType === Node.TEXT_NODE) {
          let t = hijo.nodeValue;
          if (!t) continue;
          t = t.replace(/\s+/g, " ");
          if (!t.trim() && runs.length === 0) continue;
          runs.push(new docx.TextRun({ ...parrafoStyle, ...estilo, text: t }));
        } else if (hijo.nodeType === Node.ELEMENT_NODE) {
          const tag = hijo.tagName.toLowerCase();
          const nuevo = { ...estilo };
          if (tag === "strong" || tag === "b") nuevo.bold = true;
          if (tag === "em" || tag === "i") nuevo.italics = true;
          if (tag === "u") nuevo.underline = {};
          if (tag === "s" || tag === "strike" || tag === "del") nuevo.strike = true;
          if (tag === "br") {
            runs.push(new docx.TextRun({ ...parrafoStyle, ...estilo, text: "", break: 1 }));
            continue;
          }
          if (tag === "font") {
            const c = normalizarColor(hijo.getAttribute("color"));
            if (c) nuevo.color = c;
          }
          const styleAttr = hijo.getAttribute && hijo.getAttribute("style");
          if (styleAttr) {
            const mColor = /(?:^|;)\s*color\s*:\s*([^;]+)/i.exec(styleAttr);
            if (mColor) {
              const c = normalizarColor(mColor[1]);
              if (c) nuevo.color = c;
            }
            const mBg = /(?:^|;)\s*background(?:-color)?\s*:\s*([^;]+)/i.exec(styleAttr);
            if (mBg) {
              const c = normalizarColor(mBg[1]);
              if (c) nuevo.shading = { fill: c };
            }
          }
          recorrer(hijo, nuevo);
        }
      }
    })(cont, {});
    return runs.length ? runs : [new docx.TextRun({ ...parrafoStyle, text: "" })];
  }

  // Si el HTML contiene <table>, devuelve una docx.Table (contenido real del BOE).
  // Si no, null. Se conserva del export anterior — hay artículos con tablas
  // (jornadas, vacaciones...) que son contenido, no maquetación.
  function htmlATablaSiHay(html) {
    if (!html || !/<table[\s>]/i.test(String(html))) return null;
    const cont = document.createElement("div");
    cont.innerHTML = String(html);
    const tables = cont.querySelectorAll("table");
    if (!tables.length) return null;
    const filas = [];
    let maxCols = 1;
    const tableEl = tables[0];
    for (const tr of Array.from(tableEl.querySelectorAll("tr"))) {
      const celdas = [];
      for (const td of Array.from(tr.querySelectorAll("td,th"))) {
        const colspan = parseInt(td.getAttribute("colspan") || "1", 10) || 1;
        if (colspan > 1 && celdas.length + colspan - 1 < 1) {
          maxCols = Math.max(maxCols, colspan);
        }
        const runs = htmlATextRuns(td.innerHTML || "", { size: TAM.cuerpo });
        celdas.push({
          colspan,
          es_th: td.tagName.toLowerCase() === "th",
          contenido: runs,
        });
      }
      if (celdas.length) filas.push(celdas);
      maxCols = Math.max(maxCols, celdas.reduce((a, c) => a + c.colspan, 0));
    }
    if (!filas.length) return null;
    const rowsDocx = filas.map((celdas) => {
      const celdasDocx = celdas.map((c) => {
        return new docx.TableCell({
          columnSpan: c.colspan > 1 ? c.colspan : undefined,
          shading: c.es_th ? { fill: "EFEFEF" } : undefined,
          margins: { top: 80, bottom: 80, left: 100, right: 100 },
          children: [new docx.Paragraph({
            alignment: docx.AlignmentType.LEFT,
            spacing: { before: 0, after: 0, line: 276 },
            children: c.contenido,
          })],
        });
      });
      return new docx.TableRow({ children: celdasDocx });
    });
    return new docx.Table({
      width: { size: 100, type: "pct" },
      rows: rowsDocx,
    });
  }
  // Convierte el HTML de un artículo (texto_boe, texto_acordado...) en una LISTA
  // de Paragraph de docx: un <p> del HTML = un párrafo Word (con su justificado
  // y su espaciado). Respeta negritas/cursivas dentro de cada párrafo.
  // Los bloques sueltos (texto fuera de etiquetas, <ul>, <ol>, <blockquote>,
  // <h1>..<h6>) también generan su propio párrafo para no perder nada.
  function htmlAParrafos(html, opts) {
    opts = opts || {};
    if (html == null || String(html).trim() === "") return [];
    const txt = String(html);
    // Si no hay etiquetas de bloque, devolvemos un solo párrafo (comportamiento antiguo)
    if (!/<\s*(p|ul|ol|blockquote|h[1-6]|div|table)\b/i.test(txt)) {
      return [pCuerpo(htmlATextRuns(txt, opts))];
    }
    const cont = document.createElement("div");
    cont.innerHTML = txt;
    const out = [];
    // Recorre un contenedor emitiendo Paragraph/Table en el MISMO orden que el HTML.
    // Asi una <table> dentro de un <div> o suelta se pinta como tabla Word,
    // respetando lo que venga antes y despues.
    function recorrer(cont) {
      const hijos = Array.from(cont.childNodes);
      for (const nodo of hijos) {
        if (nodo.nodeType === Node.TEXT_NODE) {
          const t = (nodo.nodeValue || "").replace(/\s+/g, " ").trim();
          if (!t) continue;
          out.push(pCuerpo(htmlATextRuns(t, opts)));
          continue;
        }
        if (nodo.nodeType !== Node.ELEMENT_NODE) continue;
        const tag = nodo.tagName.toLowerCase();
        if (tag === "table") {
          const tabla = htmlATablaSiHay(nodo.outerHTML);
          if (tabla) { out.push(tabla); continue; }
          // si no se pudo construir, cae al tratamiento generico de abajo
        }
        if (tag === "p") {
        const inner = nodo.innerHTML || "";
        if (!inner.replace(/<[^>]+>/g, "").trim() && !/<br\b/i.test(inner)) continue;
        out.push(pCuerpo(htmlATextRuns(inner, opts)));
      } else if (tag === "ul" || tag === "ol") {
        // Una lista: cada <li> es un párrafo con sangría y viñeta/número
        const items = Array.from(nodo.querySelectorAll(":scope > li"));
        items.forEach((li, i) => {
          const marca = tag === "ol" ? (i + 1) + ". " : "– ";
          const runsLi = htmlATextRuns(li.innerHTML || "", opts);
          const runs = [new docx.TextRun({ text: marca, font: FUENTE, size: (opts.size || TAM.cuerpo) })].concat(runsLi);
          out.push(pCuerpo(runs, { indent: { left: 360 }, alignment: docx.AlignmentType.LEFT }));
        });
      } else if (tag === "blockquote") {
        // Cita: un párrafo por cada <p> interior, en cursiva, con sangría
        const ps = Array.from(nodo.querySelectorAll("p"));
        if (ps.length) {
          ps.forEach(pEl => {
            const inner = pEl.innerHTML || "";
            if (!inner.replace(/<[^>]+>/g, "").trim()) return;
            out.push(pCuerpo(htmlATextRuns(inner, Object.assign({}, opts, { italics: true })), { indent: { left: 720 } }));
          });
        } else {
          const inner = nodo.innerHTML || "";
          if (inner.replace(/<[^>]+>/g, "").trim()) {
            out.push(pCuerpo(htmlATextRuns(inner, Object.assign({}, opts, { italics: true })), { indent: { left: 720 } }));
          }
        }
      } else if (/^h[1-6]$/.test(tag)) {
        const inner = nodo.innerHTML || "";
        if (!inner.replace(/<[^>]+>/g, "").trim()) continue;
        out.push(pCuerpo(htmlATextRuns(inner, Object.assign({}, opts, { bold: true })), { after: 160 }));
      } else if (tag === "div" || tag === "section") {
        // div/section: si contiene bloques (p, ul, h1-6, table, blockquote...) RECURSAMOS
        // para respetar la estructura. Si solo tiene texto/inline, lo tratamos como un párrafo.
        const innerHtml = nodo.innerHTML || "";
        if (!innerHtml.replace(/<[^>]+>/g, "").trim()) continue;
        if (
          /<\s*(p|ul|ol|blockquote|h[1-6]|table|div|section)\b/i.test(innerHtml)
        ) {
          recorrer(nodo);
        } else {
          out.push(pCuerpo(htmlATextRuns(innerHtml, opts)));
        }
      } else {
        // span, em, strong, otros: tratamos su contenido como párrafo suelto
        const inner = nodo.innerHTML || "";
        if (!inner.replace(/<[^>]+>/g, "").trim()) continue;
        out.push(pCuerpo(htmlATextRuns(inner, opts)));
      }
      }
    }
    recorrer(cont);
    return out.length ? out : [pCuerpo(htmlATextRuns(txt, opts))];
  }

  // ----------------------------- utilidades de formato -----------------------------
  // Párrafo de cuerpo justificado (Times 11, 1.15)
  function pCuerpo(textoORuns, opts) {
    opts = opts || {};
    const runs = Array.isArray(textoORuns)
      ? textoORuns
      : htmlATextRuns(textoORuns, { size: opts.size || TAM.cuerpo, color: opts.color });
    return new docx.Paragraph({
      alignment: opts.alignment || docx.AlignmentType.JUSTIFIED,
      spacing: {
        before: opts.before != null ? opts.before : 0,
        after: opts.after != null ? opts.after : 120,
        line: 276, // 1.15
      },
      indent: opts.indent || undefined,
      children: runs.length ? runs : [new docx.TextRun({ text: "", font: FUENTE, size: TAM.cuerpo })],
    });
  }
  // Párrafo vacío de altura controlada (para hueco de respuesta)
  function pVacio(alto) {
    return new docx.Paragraph({
      alignment: docx.AlignmentType.LEFT,
      spacing: { before: 0, after: 0, line: 276 },
      children: [new docx.TextRun({ text: "", font: FUENTE, size: alto || TAM.cuerpo })],
    });
  }
  // Línea horizontal (borde inferior de un párrafo vacío)
  function pLinea(color, grosor) {
    return new docx.Paragraph({
      spacing: { before: 60, after: 60, line: 276 },
      border: {
        bottom: { style: "single", size: grosor || 6, color: color || COLOR.linea, space: 1 },
      },
      children: [new docx.TextRun({ text: "", font: FUENTE, size: 2 })],
    });
  }
  // Etiqueta pequeña en mayúsculas espaciadas, gris
  function pEtiqueta(texto) {
    return new docx.Paragraph({
      alignment: docx.AlignmentType.CENTER,
      spacing: { before: 100, after: 60, line: 276 },
      children: [new docx.TextRun({
        text: texto,
        font: FUENTE,
        size: TAM.pequeño,
        color: COLOR.gris,
        allCaps: true,
        characterSpacing: 30,
      })],
    });
  }
  // Saltos y portada / índice vacíos si no hay contenido
  function pSaltoPagina() {
    return new docx.Paragraph({
      pageBreakBefore: true,
      spacing: { before: 0, after: 0 },
      children: [new docx.TextRun({ text: "", font: FUENTE, size: 2 })],
    });
  }
  // ----------------------------- título de artículo -----------------------------
  function tituloDe(art) {
    const n = art.numero != null ? art.numero : (art.numero_original || "");
    const t = (typeof tituloVisible === "function" ? tituloVisible(art) : (art.titulo || ""));
    if (/^ANEXO\s+/i.test(n)) return ("Artículo " + n + (t ? " — " + t : "")).trim();
    return ("Artículo " + n + (t ? " — " + t : "")).trim();
  }
  // ----------------------------- PORTADA -----------------------------
  function portada(fechaLarga) {
    const hijos = [];
    // Textos de portada configurables (localStorage). Si no hay nada, se usan los valores por defecto.
    let _pTitulo = "II CONVENIO COLECTIVO";
    let _pEmpresa = "CARDTRONICS";
    let _pSubtitulo = "DOCUMENTO DE NEGOCIACIÓN";
    try {
      const _t = localStorage.getItem("cardtronics_portada_titulo");
      if (_t !== null && _t.trim() !== "") _pTitulo = _t;
      const _e = localStorage.getItem("cardtronics_portada_empresa");
      if (_e !== null && _e.trim() !== "") _pEmpresa = _e;
      const _s = localStorage.getItem("cardtronics_portada_subtitulo");
      if (_s !== null && _s.trim() !== "") _pSubtitulo = _s;
    } catch (_) {}
    // Espacio superior
    for (let i = 0; i < 8; i++) hijos.push(pVacio(TAM.cuerpo));
    hijos.push(new docx.Paragraph({
      alignment: docx.AlignmentType.CENTER,
      spacing: { before: 0, after: 200, line: 276 },
      children: [new docx.TextRun({
        text: _pTitulo,
        font: FUENTE,
        size: TAM.subtitulo,
        bold: true,
        color: COLOR.azulOscuro,
        characterSpacing: 60,
      })],
    }));
    hijos.push(new docx.Paragraph({
      alignment: docx.AlignmentType.CENTER,
      spacing: { before: 0, after: 400, line: 276 },
      children: [new docx.TextRun({
        text: _pEmpresa,
        font: FUENTE,
        size: TAM.titulo,
        bold: true,
        color: COLOR.negro,
        characterSpacing: 80,
      })],
    }));
    hijos.push(pLinea(COLOR.linea, 8));
    hijos.push(new docx.Paragraph({
      alignment: docx.AlignmentType.CENTER,
      spacing: { before: 400, after: 200, line: 276 },
      children: [new docx.TextRun({
        text: _pSubtitulo,
        font: FUENTE,
        size: TAM.subtitulo,
        bold: true,
        color: COLOR.negro,
        characterSpacing: 40,
      })],
    }));
    hijos.push(new docx.Paragraph({
      alignment: docx.AlignmentType.CENTER,
      spacing: { before: 0, after: 800, line: 276 },
      children: [new docx.TextRun({
        text: "Representación de las personas trabajadoras (RLPT)",
        font: FUENTE,
        size: TAM.cuerpo,
        italics: true,
        color: COLOR.gris,
      })],
    }));
    // espacio
    for (let i = 0; i < 6; i++) hijos.push(pVacio(TAM.cuerpo));
    hijos.push(new docx.Paragraph({
      alignment: docx.AlignmentType.CENTER,
      spacing: { before: 0, after: 0, line: 276 },
      children: [new docx.TextRun({
        text: fechaLarga,
        font: FUENTE,
        size: TAM.cuerpo,
        color: COLOR.gris,
      })],
    }));
    return hijos;
  }
  // Nombre de bookmark válido para Word: solo letras/números/_ (máx 40),
  // empieza por letra o _ para no chocar con marcadores de Word.
  function idMarcador(art) {
    const raw = String((art && art.id) || "art").toLowerCase();
    const limpio = ("_art_" + raw).replace(/[^a-z0-9_]/g, "_").slice(0, 40);
    return limpio.replace(/^([^a-z_])/, "_$1");
  }
  // --- Histórico de rondas (anexo al final del DOCX) ---
  // IDs de bookmark para el ancla del histórico: prefijo "hist_" + idMarcador
  // para no colisionar con el id del artículo (_art_...) ni con otros bookmarks.
  function idHist(art) {
    return "hist" + idMarcador(art);
  }
  // Devuelve true si el artículo tiene histórico que mostrar:
  // al menos 2 rondas y alguna ronda distinta de la activa con contenido
  // (propuesta o respuesta).
  function tieneHistorico(art) {
    if (!Array.isArray(art && art.rondas)) return false;
    if (art.rondas.length < 2) return false;
    for (let i = 0; i < art.rondas.length - 1; i++) {
      const r = art.rondas[i] || {};
      const p = (r.propuesta_comite || "").trim();
      const e = (r.texto_empresa || "").trim();
      if (p || e) return true;
    }
    return false;
  }
  // Bloque del histórico de UN artículo para el anexo (con bookmark para
  // que el enlace desde el cuerpo aterrice aquí, y enlace "volver" al final).
  function bloqueHistoricoArticulo(art) {
    const out = [];
    const rondas = Array.isArray(art.rondas) ? art.rondas : [];
    const nRondas = rondas.length - 1; // excluye la activa
    // Cabecera con BOOKMARK envolviendo el título del bloque.
    out.push(new docx.Paragraph({
      spacing: { before: 240, after: 120, line: 276 },
      children: [new docx.Bookmark({
        id: idHist(art),
        children: [new docx.TextRun({
          text: "Histórico — " + tituloDe(art),
          font: FUENTE, size: TAM.h2, bold: true, color: COLOR.azulOscuro,
        })],
      })],
    }));
    out.push(pLinea(COLOR.negro, 4));
    out.push(pVacio(TAM.cuerpo));
    // Texto original (BOE) como punto de partida del histórico.
    // Se muestra antes de las rondas para que el lector vea de donde se parte.
    if ((art.texto_boe || "").trim()) {
      out.push(pEtiqueta("Texto original (BOE)"));
      out.push(pVacio(TAM.cuerpo));
      out.push(...htmlAParrafos(art.texto_boe || "", {}));
      out.push(pVacio(TAM.cuerpo));
      out.push(pLinea(COLOR.linea, 6));
      out.push(pVacio(TAM.cuerpo));
    }
    // Recorremos rondas 1..N-1 (sin la activa).
    for (let i = 0; i < rondas.length - 1; i++) {
      const r = rondas[i] || {};
      const numR = r.numero || (i + 1);
      const propuesta = (r.propuesta_comite || "").trim();
      const respuesta = (r.texto_empresa || "").trim();
      if (!propuesta && !respuesta) continue;
      if (propuesta) {
        out.push(pEtiqueta("Ronda " + numR + " · Propuesta RLPT"));
        out.push(pVacio(TAM.cuerpo));
        out.push(...htmlAParrafos(propuesta, {}));
        out.push(pVacio(TAM.cuerpo));
      }
      if (respuesta) {
        out.push(pEtiqueta("Ronda " + numR + " · Respuesta empresa"));
        out.push(pVacio(TAM.cuerpo));
        out.push(...htmlAParrafos(respuesta, {}));
        out.push(pVacio(TAM.cuerpo));
      }
      out.push(pLinea(COLOR.linea, 6));
      out.push(pVacio(TAM.cuerpo));
    }
    // Enlace de vuelta al artículo en el cuerpo.
    out.push(new docx.Paragraph({
      spacing: { before: 0, after: 240, line: 276 },
      children: [new docx.InternalHyperlink({
        anchor: idMarcador(art),
        children: [new docx.TextRun({
          text: "→ Volver al artículo: " + tituloDe(art),
          font: FUENTE, size: TAM.cuerpo, color: COLOR.azulOscuro, underline: {},
        })],
      })],
    }));
    return out;
  }
  // Anexo completo al final del DOCX: solo artículos con histórico.
  function bloqueAnexoHistorico(articles) {
    const out = [];
    const conHist = (articles || []).filter(tieneHistorico);
    if (!conHist.length) return out;
    out.push(pSaltoPagina());
    out.push(new docx.Paragraph({
      spacing: { before: 0, after: 200, line: 276 },
      children: [new docx.TextRun({
        text: "Anexo — Histórico de rondas de negociación",
        font: FUENTE, size: TAM.h1, bold: true, color: COLOR.azulOscuro,
      })],
    }));
    out.push(pLinea(COLOR.negro, 4));
    out.push(pVacio(TAM.cuerpo));
    out.push(pCuerpo("Este anexo recoge las rondas anteriores de cada artículo. La ronda activa (la que requiere respuesta de la Empresa) está en el cuerpo del documento.", { italics: true, color: COLOR.gris }));
    out.push(pVacio(TAM.cuerpo));
    conHist.forEach((art) => {
      out.push(...bloqueHistoricoArticulo(art));
    });
    return out;
  }
  // ----------------------------- ÍNDICE -----------------------------
  function indice(enNegociacion, acordados, noModificados) {
    const hijos = [];
    hijos.push(new docx.Paragraph({
      alignment: docx.AlignmentType.CENTER,
      spacing: { before: 0, after: 240, line: 276 },
      children: [new docx.TextRun({
        text: "ÍNDICE",
        font: FUENTE,
        size: TAM.h1,
        bold: true,
        color: COLOR.negro,
        characterSpacing: 40,
      })],
    }));
    hijos.push(pLinea(COLOR.linea, 6));
    hijos.push(pVacio(TAM.cuerpo));
    if (enNegociacion.length) {
      hijos.push(new docx.Paragraph({
        spacing: { before: 240, after: 120 },
        children: [new docx.TextRun({
          text: "1. Artículos en negociación",
          font: FUENTE, size: TAM.h2, bold: true, color: COLOR.azulOscuro,
        })],
      }));
      enNegociacion.forEach(({ art }) => {
        hijos.push(new docx.Paragraph({
          spacing: { before: 40, after: 40, line: 276 },
          indent: { left: 360 },
          children: [new docx.InternalHyperlink({
            anchor: idMarcador(art),
            children: [new docx.TextRun({
              text: tituloDe(art),
              font: FUENTE, size: TAM.cuerpo, style: "Hyperlink",
            })],
          })],
        }));
      });
    }
    if (acordados.length) {
      hijos.push(new docx.Paragraph({
        spacing: { before: 320, after: 120 },
        children: [new docx.TextRun({
          text: "2. Artículos acordados",
          font: FUENTE, size: TAM.h2, bold: true, color: COLOR.azulOscuro,
        })],
      }));
      acordados.forEach(({ art }) => {
        hijos.push(new docx.Paragraph({
          spacing: { before: 40, after: 40, line: 276 },
          indent: { left: 360 },
          children: [new docx.InternalHyperlink({
            anchor: idMarcador(art),
            children: [new docx.TextRun({
              text: tituloDe(art),
              font: FUENTE, size: TAM.cuerpo, style: "Hyperlink",
            })],
          })],
        }));
      });
    }
    if (noModificados && noModificados.length) {
      hijos.push(new docx.Paragraph({
        spacing: { before: 320, after: 120 },
        children: [new docx.TextRun({
          text: "3. Artículos sin cambios (BOE aceptado tal cual)",
          font: FUENTE, size: TAM.h2, bold: true, color: COLOR.azulOscuro,
        })],
      }));
      noModificados.forEach(({ art }) => {
        hijos.push(new docx.Paragraph({
          spacing: { before: 40, after: 40, line: 276 },
          indent: { left: 360 },
          children: [new docx.InternalHyperlink({
            anchor: idMarcador(art),
            children: [new docx.TextRun({
              text: tituloDe(art),
              font: FUENTE, size: TAM.cuerpo, style: "Hyperlink",
            })],
          })],
        }));
      });
    }
    return hijos;
  }
  // ----------------------------- BLOQUE ARTÍCULO EN NEGOCIACIÓN -----------------------------
  function bloqueArticuloPrevio(art) {
    const out = [];
    out.push(pSaltoPagina());
    out.push(new docx.Paragraph({
      spacing: { before: 0, after: 200, line: 276 },
      children: [new docx.Bookmark({
        id: idMarcador(art),
        children: [new docx.TextRun({
          text: (typeof tituloVisible === "function" ? tituloVisible(art) : (art.titulo || "")) || "Datos previos a la negociación",
          font: FUENTE, size: TAM.h1, bold: true, color: COLOR.azulOscuro,
        })],
      })],
    }));
    out.push(pLinea(COLOR.negro, 4));
    out.push(pVacio(TAM.cuerpo));
    out.push(new docx.Paragraph({
      spacing: { before: 0, after: 200, line: 276 },
      alignment: docx.AlignmentType.JUSTIFIED,
      children: [new docx.TextRun({
        text: "Documentación que la RLPT solicita a la Empresa antes de iniciar la negociación. Envíe lo que falte en PDF al correo habitual de la RLPT, indicando en el asunto el número de la solicitud.",
        font: FUENTE, size: TAM.pequeño, italics: true, color: COLOR.gris,
      })],
    }));
    out.push(pVacio(TAM.cuerpo));
    const sols = Array.isArray(art.solicitudes) ? art.solicitudes : [];
    if (!sols.length) {
      out.push(pCuerpo("No hay solicitudes pendientes.", { italics: true, color: COLOR.gris }));
      return out;
    }
    const borde = { style: "single", size: 4, color: "BFBFBF" };
    const borders = { top: borde, bottom: borde, left: borde, right: borde, insideHorizontal: borde, insideVertical: borde };
    const W = { num: 4, tit: 86, rec: 10 }; // porcentajes
    const margenes = { top: 60, bottom: 60, left: 90, right: 90 };
    const cabecera = new docx.TableRow({
      tableHeader: true,
      children: ["#", "Documentación solicitada", "Recibido"].map((txt, i) => {
        const ancho = i === 0 ? W.num : (i === 2 ? W.rec : W.tit);
        return new docx.TableCell({
          shading: { fill: "E8EEF7" },
          margins: margenes,
          verticalAlign: docx.VerticalAlign.CENTER,
          width: { size: ancho === W.num ? 360 : (ancho === W.rec ? 900 : 7740), type: "dxa" },
          children: [new docx.Paragraph({
            alignment: i === 1 ? docx.AlignmentType.LEFT : docx.AlignmentType.CENTER,
            spacing: { before: 0, after: 0, line: 264 },
            children: [new docx.TextRun({
              text: txt, font: FUENTE, size: TAM.pequeño, bold: true, color: COLOR.negro,
            })],
          })],
        });
      }),
    });
    const filas = [cabecera];
    sols.forEach((s, idx) => {
      const titulo = (s.titulo || "").trim() || ("Solicitud " + (idx + 1));
      const nota = (s.nota || "").trim();
      const recoCeldas = [new docx.Paragraph({
        spacing: { before: 0, after: nota ? 40 : 0, line: 264 },
        alignment: docx.AlignmentType.LEFT,
        children: [new docx.TextRun({
          text: titulo, font: FUENTE, size: TAM.cuerpo, color: COLOR.negro,
        })],
      })];
      if (nota) {
        recoCeldas.push(new docx.Paragraph({
          spacing: { before: 0, after: 0, line: 264 },
          alignment: docx.AlignmentType.LEFT,
          children: [new docx.TextRun({
            text: nota, font: FUENTE, size: TAM.pequeño, italics: true, color: COLOR.gris,
          })],
        }));
      }
      // Columna "Recibido": casilla + fecha (si entregado y fecha presente)
      const recChildren = [new docx.Paragraph({
        alignment: docx.AlignmentType.CENTER,
        spacing: { before: 0, after: 0, line: 264 },
        children: [new docx.TextRun({
          text: s.entregado ? "\u2611" : "\u2610",
          font: FUENTE, size: TAM.pequeño, color: s.entregado ? "1F7A1F" : COLOR.negro,
          bold: !!s.entregado,
        })],
      })];
      if (s.entregado && s.fecha_recibido) {
        const partes = String(s.fecha_recibido).split("-");
        const fTxt = partes.length === 3 ? (partes[2] + "/" + partes[1] + "/" + partes[0]) : String(s.fecha_recibido);
        recChildren.push(new docx.Paragraph({
          alignment: docx.AlignmentType.CENTER,
          spacing: { before: 0, after: 0, line: 240 },
          children: [new docx.TextRun({
            text: fTxt, font: FUENTE, size: 14, color: COLOR.gris,
          })],
        }));
      }
      filas.push(new docx.TableRow({
        children: [
          new docx.TableCell({
            margins: margenes,
            verticalAlign: docx.VerticalAlign.CENTER,
            width: { size: 360, type: "dxa" },
            children: [new docx.Paragraph({
              alignment: docx.AlignmentType.CENTER,
              spacing: { before: 0, after: 0, line: 264 },
              children: [new docx.TextRun({
                text: String(idx + 1), font: FUENTE, size: TAM.pequeño, color: COLOR.negro,
              })],
            })],
          }),
          new docx.TableCell({
            margins: margenes,
            verticalAlign: docx.VerticalAlign.CENTER,
            width: { size: 7740, type: "dxa" },
            children: recoCeldas,
          }),
          new docx.TableCell({
            margins: margenes,
            verticalAlign: docx.VerticalAlign.CENTER,
            width: { size: 900, type: "dxa" },
            children: recChildren,
          }),
        ],
      }));
    });
    out.push(new docx.Table({
      width: { size: 9000, type: "dxa" },
      columnWidths: [360, 7740, 900],
      layout: docx.TableLayoutType.FIXED,
      borders: borders,
      rows: filas,
    }));
    return out;
  }

  function bloqueArticuloEnNegociacion(art) {
    const out = [];
    // Salto de página + título
    out.push(pSaltoPagina());
    out.push(new docx.Paragraph({
      spacing: { before: 0, after: 200, line: 276 },
      children: [new docx.Bookmark({
        id: idMarcador(art),
        children: [new docx.TextRun({
          text: tituloDe(art),
          font: FUENTE, size: TAM.h1, bold: true, color: COLOR.azulOscuro,
        })],
      })],
    }));
    out.push(pLinea(COLOR.negro, 4));
    out.push(pVacio(TAM.cuerpo));
    // --- Enlace al histórico (solo si hay rondas anteriores con contenido) ---
    if (tieneHistorico(art)) {
      const nRondasHist = (art.rondas || []).length - 1;
      out.push(new docx.Paragraph({
        spacing: { before: 0, after: 240, line: 276 },
        children: [
          new docx.InternalHyperlink({
            anchor: idHist(art),
            children: [new docx.TextRun({
              text: "→ Ver histórico (" + nRondasHist + " rondas)",
              font: FUENTE, size: TAM.cuerpo, color: COLOR.azulOscuro, underline: {},
            })],
          }),
          new docx.TextRun({
            text: "  (también al final del documento)",
            font: FUENTE, size: TAM.pequeño, italics: true, color: COLOR.gris,
          }),
        ],
      }));
    }
    // --- Posición anterior de la empresa (ronda inmediatamente anterior, si existe) ---
    // Se pinta ANTES de la propuesta de la RLPT, igual que en la UI.
    // La etiqueta es DISTINTA del literal exacto "Respuesta de la Empresa" para
    // que import-docx.js no la capture como respuesta nueva.
    if (Array.isArray(art.rondas) && art.rondas.length >= 2) {
      const anterior = art.rondas[art.rondas.length - 2];
      const textoAnt = anterior && anterior.texto_empresa
        ? String(anterior.texto_empresa).trim()
        : "";
      if (textoAnt) {
        const numRondaAnt = anterior.numero || (art.rondas.length - 1);
        out.push(pEtiqueta("Posición anterior de la empresa (ronda " + numRondaAnt + "):"));
        out.push(pVacio(TAM.cuerpo));
        out.push(...htmlAParrafos(textoAnt, {}));
        out.push(pVacio(TAM.cuerpo));
        out.push(pLinea(COLOR.linea, 6));
        out.push(pVacio(TAM.cuerpo));
      }
    }
    // Etiqueta propuesta RLPT
    out.push(pEtiqueta("Propuesta de la RLPT"));
    out.push(pVacio(TAM.cuerpo));
    // Cuerpo del artículo. htmlAParrafos ya pinta tablas (<table>) en su sitio
    // respetando el orden del HTML (antes / tabla / despues / multiples tablas).
    // La propuesta de la RLPT es la fuente de verdad bajo esta etiqueta.
    // Solo si NO hay propuesta (ronda sin texto) caemos al texto_boe como
    // referencia inicial. Antes estaba al reves: se usaba el BOE siempre
    // porque texto_boe nunca esta vacio tras la auditoria.
    const _rondas = Array.isArray(art.rondas) ? art.rondas : [];
    const _rActiva = _rondas.length ? _rondas[_rondas.length - 1] : null;
    let html = "";
    if (_rActiva && _rActiva.propuesta_comite && _rActiva.propuesta_comite.trim()) {
      html = _rActiva.propuesta_comite;
    } else {
      html = art.texto_boe || "";
    }
    out.push(...htmlAParrafos(html, {}));
    // Separador: RESPUESTA DE LA EMPRESA (hueco nuevo para esta ronda)
    out.push(pVacio(TAM.cuerpo));
    out.push(pVacio(TAM.cuerpo));
    out.push(pLinea(COLOR.linea, 6));
    out.push(pEtiqueta("Respuesta de la Empresa"));
    out.push(pLinea(COLOR.linea, 6));
    // Hueco para escribir (3 párrafos vacíos — el espacio suficiente para verlo)
    for (let i = 0; i < 3; i++) out.push(pVacio(TAM.cuerpo));
    // MARCADOR DE FIN DE RESPUESTA (lo espera import-docx.js)
    out.push(pCuerpo("[FIN-RESPUESTA-CARTRONICS]", { color: "FFFFFF" }));
    return out;
  }
  // ----------------------------- BLOQUE ARTÍCULO NO MODIFICADO -----------------------------
  function bloqueArticuloNoModificado(art) {
    const out = [];
    out.push(pSaltoPagina());
    out.push(new docx.Paragraph({
      spacing: { before: 0, after: 200, line: 276 },
      children: [new docx.Bookmark({
        id: idMarcador(art),
        children: [new docx.TextRun({
          text: tituloDe(art),
          font: FUENTE, size: TAM.h1, bold: true, color: COLOR.azulOscuro,
        })],
      })],
    }));
    out.push(pLinea(COLOR.negro, 4));
    out.push(pVacio(TAM.cuerpo));
    out.push(new docx.Paragraph({
      spacing: { before: 0, after: 200, line: 276 },
      children: [new docx.TextRun({
        text: "SIN CAMBIOS (se acepta el texto del BOE tal cual)",
        font: FUENTE, size: TAM.pequeño, bold: true, color: COLOR.gris,
        allCaps: true, characterSpacing: 40,
      })],
    }));
    const html = art.texto_no_modificado || art.texto_boe || "";
    out.push(...htmlAParrafos(html, {}));
    return out;
  }

  // ----------------------------- BLOQUE ARTÍCULO ACORDADO -----------------------------
  function bloqueArticuloAcordado(art) {
    const out = [];
    out.push(pSaltoPagina());
    out.push(new docx.Paragraph({
      spacing: { before: 0, after: 200, line: 276 },
      children: [new docx.Bookmark({
        id: idMarcador(art),
        children: [new docx.TextRun({
          text: tituloDe(art),
          font: FUENTE, size: TAM.h1, bold: true, color: COLOR.azulOscuro,
        })],
      })],
    }));
    out.push(pLinea(COLOR.negro, 4));
    out.push(pVacio(TAM.cuerpo));
    out.push(new docx.Paragraph({
      spacing: { before: 0, after: 200, line: 276 },
      children: [new docx.TextRun({
        text: "ACUERDO ALCANZADO",
        font: FUENTE, size: TAM.pequeño, bold: true, color: COLOR.gris,
        allCaps: true, characterSpacing: 40,
      })],
    }));
    const textoAcordado = art.texto_acordado || art.texto_boe || "";
    out.push(...htmlAParrafos(textoAcordado, {}));
    return out;
  }
  // ----------------------------- FUNCIÓN PÚBLICA -----------------------------
  async function exportarDocxNativo() {
    if (!window.docx || !window.docx.Packer) {
      alert("Falta cargar docx.umd.js (librería local).");
      return;
    }
    const ALL = (typeof window.ALL_ARTICLES !== "undefined")
      ? window.ALL_ARTICLES
      : (Array.isArray(window.ALL_ARTICLES) ? window.ALL_ARTICLES : []);
    if (!ALL || !ALL.length) {
      alert("No hay artículos cargados.");
      return;
    }
    const ahora = new Date();
    const fechaArchivo = ahora.toISOString().slice(0, 10);
    const meses = ["enero","febrero","marzo","abril","mayo","junio",
      "julio","agosto","septiembre","octubre","noviembre","diciembre"];
    const fechaLarga = ahora.getDate() + " de " + meses[ahora.getMonth()] + " de " + ahora.getFullYear();
    // Clasificar artículos en negociación / acordados
    const enNegociacion = [];
    const acordados = [];
    const noModificados = [];
    // Leer el storage UNA vez y usarlo como fuente de verdad del estado.
    // (en memoria ALL_ARTICLES puede estar desincronizado si algun boton
    //  modifica una copia en lugar del objeto canonico)
    let EDICIONES = {};
    try {
      const raw = localStorage.getItem("cardtronics_negociacion_v1");
      if (raw) EDICIONES = JSON.parse(raw) || {};
    } catch (_) { EDICIONES = {}; }
    ALL.forEach((art) => {
      const ed = EDICIONES[art.id] || {};
      // Hidratar el objeto en memoria con lo que hay en disco para que el
      // resto del exportador vea rondas / textos actualizados.
      if (ed.rondas) art.rondas = ed.rondas;
      if (ed.texto_acordado !== undefined) art.texto_acordado = ed.texto_acordado;
      if (Array.isArray(ed.solicitudes)) art.solicitudes = ed.solicitudes;
      if (ed.acuerdo !== undefined) art.acuerdo = !!ed.acuerdo;
      if (ed.no_modificado !== undefined) art.no_modificado = !!ed.no_modificado;
      // Prioridad: sin cambios > acuerdo > negociación.
      if (art.no_modificado) {
        noModificados.push({ art, est: "SIN_CAMBIOS" });
      } else if (ed.acuerdo || art.acuerdo) {
        acordados.push({ art, est: "ACORDADO" });
      } else {
        enNegociacion.push({ art, est: "PENDIENTE" });
      }
    });
    const hijos = [];
    hijos.push(...portada(fechaLarga));
    hijos.push(...indice(enNegociacion, acordados, noModificados));
    // Sección 1
    hijos.push(pSaltoPagina());
    hijos.push(new docx.Paragraph({
      spacing: { before: 0, after: 240, line: 276 },
      children: [new docx.TextRun({
        text: "1. Artículos en negociación",
        font: FUENTE, size: TAM.h1, bold: true, color: COLOR.azulOscuro,
      })],
    }));
    hijos.push(pLinea(COLOR.linea, 6));
    hijos.push(pVacio(TAM.cuerpo));
    hijos.push(new docx.Paragraph({
      spacing: { before: 0, after: 240, line: 276 },
      alignment: docx.AlignmentType.JUSTIFIED,
      children: [new docx.TextRun({
        text: "Cada artículo incluye la propuesta de la RLPT y, debajo, un bloque \u00abRespuesta de la Empresa\u00bb delimitado por l\u00edneas. Escriba su respuesta \u00fanicamente entre esas l\u00edneas. Si no escribe nada, se entender\u00e1 que no hay respuesta. No modifique el texto de la propuesta del comit\u00e9.",
        font: FUENTE, size: TAM.pequeño, italics: true, color: COLOR.gris,
      })],
    }));
    if (!enNegociacion.length) {
      hijos.push(pCuerpo("No hay artículos en negociación.", { italics: true, color: COLOR.gris }));
    } else {
      enNegociacion.forEach(({ art }) => {
        if (art && art.tipo === "previo") {
          hijos.push(...bloqueArticuloPrevio(art));
        } else {
          hijos.push(...bloqueArticuloEnNegociacion(art));
        }
      });
    }
    // Sección 2
    hijos.push(pSaltoPagina());
    hijos.push(new docx.Paragraph({
      spacing: { before: 0, after: 240, line: 276 },
      children: [new docx.TextRun({
        text: "2. Artículos acordados",
        font: FUENTE, size: TAM.h1, bold: true, color: COLOR.azulOscuro,
      })],
    }));
    hijos.push(pLinea(COLOR.linea, 6));
    hijos.push(pVacio(TAM.cuerpo));
    if (!acordados.length) {
      hijos.push(pCuerpo("Aún no hay artículos acordados.", { italics: true, color: COLOR.gris }));
    } else {
      acordados.forEach(({ art }) => {
        hijos.push(...bloqueArticuloAcordado(art));
      });
    }
    // Sección 3
    hijos.push(pSaltoPagina());
    hijos.push(new docx.Paragraph({
      spacing: { before: 0, after: 240, line: 276 },
      children: [new docx.TextRun({
        text: "3. Artículos sin cambios (BOE aceptado tal cual)",
        font: FUENTE, size: TAM.h1, bold: true, color: COLOR.azulOscuro,
      })],
    }));
    hijos.push(pLinea(COLOR.linea, 6));
    hijos.push(pVacio(TAM.cuerpo));
    if (!noModificados.length) {
      hijos.push(pCuerpo("No hay artículos sin cambios.", { italics: true, color: COLOR.gris }));
    } else {
      noModificados.forEach(({ art }) => {
        hijos.push(...bloqueArticuloNoModificado(art));
      });
    }
    // --- Anexo: histórico de rondas (solo si algún artículo lo tiene) ---
    hijos.push(...bloqueAnexoHistorico(ALL));
    // Construcción del documento
    const doc = new docx.Document({
      creator: "Comité Cardtronics",
      title: "II Convenio Cardtronics — Negociación",
      description: "Documento de negociación artículo por artículo",
      styles: {
        default: {
          document: {
            run: { font: FUENTE, size: TAM.cuerpo, color: COLOR.negro },
            paragraph: { spacing: { line: 276 } },
          },
        },
      },
      sections: [{
        properties: {
          page: {
            margin: { top: 1440, right: 1134, bottom: 1134, left: 1134 },
          },
        },
        children: hijos,
      }],
    });
    const blob = await docx.Packer.toBlob(doc);
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "II_Convenio_Cardtronics_" + fechaArchivo + ".docx";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }
  window.exportarDocxNativo = exportarDocxNativo;
  window.normalizarColor = normalizarColor;
})();
