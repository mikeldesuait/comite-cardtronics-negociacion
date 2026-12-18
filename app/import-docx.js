/* =====================================================================
 * import-docx.js — Importador de respuestas de empresa desde DOCX
 * =====================================================================
 * Flujo:
 *   1. Usuario elige .docx (generado por "Exportar Word" y editado por empresa).
 *   2. Se parsea con mammoth → HTML.
 *   3. Se detectan tablas con cabecera "Artículo N — Título".
 *   4. Se extrae la celda que contiene "Respuesta de la empresa".
 *   5. Se compara con la ronda activa de cada artículo en localStorage.
 *   6. Se muestra uiConfirm() con resumen.
 *   7. Se aplica y se recarga.
 * ===================================================================== */
(function () {
  "use strict";
  const STORAGE_KEY = "cardtronics_negociacion_v1";
  const PLACEHOLDER_RESP = "Escriba aquí la respuesta";
  const ETIQUETA_RESP = "Respuesta de la empresa";
  const MARCADOR_FIN_RESP = "[FIN-RESPUESTA-CARTRONICS]";
  const UMBRAL_TITULO = 0.8;
  // ---------- utilidades ----------
  function normalizarTexto(s) {
    if (!s) return "";
    return s
      .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
      .toLowerCase()
      .replace(/\s+/g, " ")
      .trim();
  }
  // Devuelve true si el texto contiene la casilla de aceptación marcada:
  //   [X] Marque con una X si está de acuerdo con la propuesta de la RLPT sin cambios
  function detectarAcepta(texto) {
    if (!texto) return false;
    return /\[\s*[xX]\s*\]\s*Marque con una X si est[aá] de acuerdo con la propuesta del com[ií]t[eé]/i.test(texto);
  }
  // Limpia los rótulos visuales del .docx exportado para quedarnos
  // solo con el texto editable (propuesta o respuesta de la empresa).
  // Estrategia: localizar el RÓTULO COMPLETO (bloque ▼ … ▼) y tomar lo que
  // venga después. Así no se arrastra texto del propio rótulo.
  function limpiarRotulosExport(s) {
    if (!s) return "";
    let t = String(s);
    const BLOQUE_EMPRESA = "▼ RESPUESTA DE LA EMPRESA — modifique DEBAJO lo que proponga ▼";
    const BLOQUE_REFERENCIA = "▼ REFERENCIA — Propuesta del comité (NO editar aquí) ▼";
    // Alias nuevo: la etiqueta del DOCX exportado pasó a "Propuesta de la RLPT".
    // Aceptamos ambos para no romper la importación de DOCX de ida y vuelta antiguos.
    const BLOQUE_REFERENCIA_RLPT = "▼ REFERENCIA — Propuesta de la RLPT (NO editar aquí) ▼";
    // 1) Si aparece el bloque EMPRESA (última ocurrencia), quedarse con lo posterior
    const idxEmp = t.lastIndexOf(BLOQUE_EMPRESA);
    if (idxEmp !== -1) {
      t = t.slice(idxEmp + BLOQUE_EMPRESA.length);
      return t.replace(/^[\s\u00a0]+/, "").trim();
    }
    // 2) Si solo aparece el bloque REFERENCIA, igual
    const idxRefOld = t.lastIndexOf(BLOQUE_REFERENCIA);
    const idxRefNew = t.lastIndexOf(BLOQUE_REFERENCIA_RLPT);
    // Elegir la ocurrencia más tardía (la que esté más al final del DOCX) y
    // cortar con la longitud del bloque correcto.
    let idxRef = -1, lenRef = 0;
    if (idxRefNew > idxRefOld) { idxRef = idxRefNew; lenRef = BLOQUE_REFERENCIA_RLPT.length; }
    else if (idxRefOld !== -1) { idxRef = idxRefOld; lenRef = BLOQUE_REFERENCIA.length; }
    if (idxRef !== -1) {
      t = t.slice(idxRef + lenRef);
      return t.replace(/^[\s\u00a0]+/, "").trim();
    }
    // 3) Sin rótulos: devolver tal cual
    return t.trim();
  }
  function similitudTitulo(a, b) {
    const A = normalizarTexto(a), B = normalizarTexto(b);
    if (!A || !B) return 0;
    if (A === B) return 1;
    // Coeficiente de coincidencia de tokens (Jaccard simple)
    const sa = new Set(A.split(" ").filter(Boolean));
    const sb = new Set(B.split(" ").filter(Boolean));
    let inter = 0;
    sa.forEach((t) => { if (sb.has(t)) inter++; });
    const uni = new Set([...sa, ...sb]).size;
    return uni === 0 ? 0 : inter / uni;
  }
  function leerStorage() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      return raw ? JSON.parse(raw) : {};
    } catch (e) {
      console.warn("[import-docx] storage corrupto, uso vacío", e);
      return {};
    }
  }
  // ---------- sanitizador de HTML mínimo ----------
  // Solo deja pasar etiquetas seguras y estilos de color de fuente/fondo.
  function sanitizarHtmlFragmento(html) {
    const doc = new DOMParser().parseFromString("<div>" + html + "</div>", 'text/html');
    const raiz = doc.body.firstChild;
    if (!raiz) return "";
    const ETIQ_OK = new Set(['P','BR','STRONG','B','EM','I','U','S','SPAN','TABLE','THEAD','TBODY','TR','TH','TD']);
    const propsStyleOK = ['color','background'];
    const limpiar = (nodo) => {
      if (nodo.nodeType === 3) return; // texto — OK
      if (nodo.nodeType !== 1) { nodo.remove(); return; }
      const tag = nodo.tagName;
      if (!ETIQ_OK.has(tag)) {
        // Reemplaza por sus hijos (unwrap): conserva el texto interno.
        const frag = doc.createDocumentFragment();
        while (nodo.firstChild) frag.appendChild(nodo.firstChild);
        nodo.replaceWith(frag);
        return;
      }
      // Limpiar atributos: solo style limitado
      Array.from(nodo.attributes).forEach((a) => {
        if (a.name !== "style") nodo.removeAttribute(a.name);
      });
      const st = nodo.getAttribute("style");
      if (st) {
        // Filtrar declaraciones CSS de color/background
        const kept = st.split(";").map(x => x.trim()).filter(Boolean).filter((decl) => {
          const k = decl.split(":")[0].trim().toLowerCase();
          return propsStyleOK.includes(k);
        });
        if (kept.length) nodo.setAttribute("style", kept.join("; "));
        else nodo.removeAttribute("style");
      }
      // Recorrer hijos
      Array.from(nodo.childNodes).forEach(limpiar);
    };
    Array.from(raiz.childNodes).forEach(limpiar);
    return raiz.innerHTML;
  }
  function htmlSanitizadoDeBloque(bloque) {
    if (bloque && bloque.tagName === 'TABLE') {
      // Preservar la <table> exterior: el innerHTML de un <table> solo
      // contiene <tr>... y sin envoltura el parser los descarta.
      return sanitizarHtmlFragmento(bloque.outerHTML || "");
    }
    const inner = bloque.innerHTML || "";
    return sanitizarHtmlFragmento(inner);
  }
  function escribirStorage(mapa) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(mapa));
  }
  // ---------- parseo DOCX → HTML ----------
  async function docxAHtml(file) {
    const arrayBuffer = await file.arrayBuffer();
    // 1) Parser propio (conserva negrita, cursiva, subrayado, tachado, color, fondo).
    //    Usa JSZip que ya está cargado en index.html.
    if (window.DocxToHtml && typeof window.DocxToHtml.parseDocx === 'function') {
      try {
        const html = await window.DocxToHtml.parseDocx(arrayBuffer.slice(0));
        if (html && html.trim()) {
          window.__ultimoHtmlImportado = html;
          window.__ultimoOrigenImportado = 'parser-propio';
          console.log('[import-docx] parser propio OK, longitud HTML:', html.length);
          return html;
        }
      } catch (e) {
        console.warn('[import-docx] parser propio falló, usando Mammoth:', e);
      }
    }
    // 2) Fallback: Mammoth (pierde formato inline más allá de estilos globales).
    const result = await window.mammoth.convertToHtml({ arrayBuffer });
    window.__ultimoHtmlImportado = result.value || "";
    window.__ultimoOrigenImportado = 'mammoth-fallback';
    console.log('[import-docx] usando Mammoth fallback, longitud HTML:', (result.value || "").length);
    return result.value || "";
  }
  // ---------- extracción de respuestas ----------
  // Devuelve [{ numero, titulo, respuesta }]
  function extraerRespuestas(html) {
    // Parser por párrafos (el export NO usa tablas):
    //   [título <strong>] -> "Propuesta de la RLPT" (o "del Comité" en DOCX antiguos) -> CUERPO ->
    //   "Respuesta de la Empresa" -> [respuesta] -> "[FIN-RESPUESTA-CARTRONICS]"
    // Los artículos acordados usan "ACUERDO ALCANZADO" y no tienen "Respuesta".
    const doc = new DOMParser().parseFromString(html, 'text/html');
    const parrafos = Array.from(doc.querySelectorAll('p'));
    const txt = (el) => (el ? (el.textContent || '').replace(/\u00a0/g, '') : '').trim();
    const parseTitulo = (s) => {
      const t = (s || "").trim();
      // "Artículo ANEXO I — …" (formato antiguo): tratar como anexo
      let m = t.match(/^Art[ií]culo\s+ANEXO\s+([IVXLCDM]+)\b\s*[—\-–:]?\s*(.*)$/i);
      if (m) return { clave: "ANX:" + m[1].toUpperCase(), titulo: (m[2] || "").trim() };
      // "Artículo N — …" o "Artículo N.a — …"
      m = t.match(/Art[ií]culo\s+(\d+(?:\.\w+)?)\s*[—\-–:]\s*(.+)$/i);
      if (m) return { clave: "ART:" + m[1], titulo: m[2].trim() };
      // "Anexo X — …"
      m = t.match(/Anexo\s+([IVXLCDM]+)\b\s*[—\-–:]?\s*(.*)$/i);
      if (m) return { clave: "ANX:" + m[1].toUpperCase(), titulo: (m[2] || "").trim() };
      return null;
    };
    const buscarTituloAntes = (idx) => {
      for (let k = idx - 1; k >= 0; k--) {
        const r = parseTitulo(txt(parrafos[k]));
        if (r) return r;
      }
      return null;
    };
    const esEtiquetaPropuesta = (s) => /^\s*Propuesta\s+(del\s+Com[ií]t[eé]|de\s+la\s+RLPT)\s*$/i.test(s);
    const esEtiquetaRespuesta = (s) => /^\s*Respuesta\s+de\s+la\s+Empresa\s*$/i.test(s);
    const esFin = (s) => s.indexOf(MARCADOR_FIN_RESP) !== -1;
    const esLineaAcepto  = (s) => /Marque\s+con\s+una\s+[xX]\s+si\s+est[aá]\s+de\s+acuerdo\s+con\s+la\s+propuesta\s+del\s+com[ií]t[eé]/i.test(s);
    const esAcuerdo = (s) => /^ACUERDO\s+ALCANZADO$/i.test(s);
    // Título de artículo o anexo: "Artículo N — …" / "Anexo X". Sirve como frontera
    // entre respuestas de artículos consecutivos cuando no hay [FIN-…].
    const esTituloArticulo = (s) => {
      const t = (s || "").trim();
      if (!t) return false;
      // "Artículo N — …", "Artículo N.a — …", "Artículo ANEXO I — …" (formato antiguo)
      if (/^Art[ií]culo\s+(?:\d+(?:\.\w+)?|ANEXO\s+[IVXLCDM]+)\s*[—\-–:]/i.test(t)) return true;
      // "Anexo I — …", "Anexo Y — …" (formato limpio nuevo)
      if (/^Anexo\s+[IVXLCDM]+\b/i.test(t)) return true;
      return false;
    };
    const salida = [];
    for (let i = 0; i < parrafos.length; i++) {
      if (!esEtiquetaPropuesta(txt(parrafos[i]))) continue;
      // Buscar la siguiente "Respuesta de la Empresa" (puede haber cuerpo entre medias).
      // Si aparece otra "Propuesta de la RLPT" (o "del Comité") o "ACUERDO ALCANZADO" antes, se aborta este bloque.
      let j = -1;
      // Necesitamos la clave del bloque ANTES de buscar la etiqueta de respuesta,
      // porque el cuerpo de algunos anexos repite su propio título ("Anexo I — ...")
      // como subtítulo interno. Ese subtítulo NO debe abortar la búsqueda.
      const _infoPre = buscarTituloAntes(i);
      for (let k = i + 1; k < parrafos.length; k++) {
        const s = txt(parrafos[k]);
        if (esEtiquetaRespuesta(s)) { j = k; break; }
        if (esEtiquetaPropuesta(s)) break;
        if (esAcuerdo(s)) break;
        if (esFin(s)) break;
        if (esTituloArticulo(s)) {
          const _it = parseTitulo(s);
          // Si es el mismo bloque (mismo ART:N o ANX:X) → subtítulo interno, seguir.
          if (_it && _infoPre && _it.clave === _infoPre.clave) continue;
          break;
        }
      }
      if (j === -1) continue;
      // Recoger respuesta desde j+1 hasta FIN / siguiente Propuesta / ACUERDO.
      // Recorremos BLOQUES de alto nivel (p, table, ...) para no perder tablas:
      // las celdas <p> dentro de <td> se procesan juntas como filas "a | b | c".
      const lineas = [];
      let acepta = false;
      let k = j + 1; // índice en parrafos del bloque donde haremos break (se recalcula)
      // Devuelve el siguiente bloque de alto nivel (hermano a nivel del body)
      // partiendo de un párrafo cualquiera (que puede estar dentro de <td>).
      const _siguienteBloque = (nodoP) => {
        let cur = nodoP;
        while (cur && cur.parentNode && cur.parentNode !== doc.body) {
          cur = cur.parentNode;
        }
        return cur ? cur.nextElementSibling : null;
      };
      // Índice en parrafos del primer <p> que aparece en un bloque (o del siguiente
      // <p> tras él si el bloque no contiene ninguno). -1 si no se encuentra.
      const _indiceParrafoDeBloque = (bloque) => {
        if (!bloque) return -1;
        const p = bloque.tagName === 'P' ? bloque : bloque.querySelector('p');
        if (p) return parrafos.indexOf(p);
        return -1;
      };
      // Bloque que contiene la etiqueta "Respuesta de la Empresa"
      let bloqueActual = parrafos[j];
      while (bloqueActual && bloqueActual.parentNode && bloqueActual.parentNode !== doc.body) {
        bloqueActual = bloqueActual.parentNode;
      }
      let bloque = bloqueActual ? bloqueActual.nextElementSibling : null;
      let bloqueFin = null; // bloque donde hemos detectado el fin (para recalcular i)
      const info = buscarTituloAntes(i);
      while (bloque) {
        // Texto del bloque (si es <p> o contiene párrafos directos)
        const s = bloque.tagName === 'TABLE'
          ? '' // las tablas no llevan etiquetas de control; solo datos
          : txt(bloque);
        if (esFin(s)) { bloqueFin = bloque; break; }
        if (esEtiquetaPropuesta(s)) { bloqueFin = bloque; break; }
        if (esAcuerdo(s)) { bloqueFin = bloque; break; }
        if (esTituloArticulo(s)) {
          const _infoTitulo = parseTitulo(s);
          if (!_infoTitulo || _infoTitulo.clave !== info.clave) { bloqueFin = bloque; break; }
          // Mismo artículo/anexo repitiendo su encabezado dentro del cuerpo: ignorar y seguir.
        }
        if (bloque.tagName === 'TABLE') {
          const htmlTabla = htmlSanitizadoDeBloque(bloque);
          if (htmlTabla) lineas.push(htmlTabla);
        } else if (esLineaAcepto(s)) {
          if (/\[\s*[xX]\s*\]|[☒☑✓]/.test(s)) acepta = true;
        } else if (s) {
          // Si el bloque es un <p>, guardar su HTML sanitizado (conserva
          // negrita, cursiva, color, subrayado, tachado).
          // Si no, guardar texto plano como antes.
          if (bloque.tagName === 'P') {
            const htmlSan = htmlSanitizadoDeBloque(bloque);
            lineas.push(htmlSan || s);
          } else {
            lineas.push(s);
          }
        }
        bloque = _siguienteBloque(bloque) || bloque.nextElementSibling;
      }
      // Recalcular k = índice en parrafos del bloque de fin (o del siguiente
      // párrafo tras el último bloque procesado si no hubo bloque de fin).
      let _kIdx = bloqueFin ? _indiceParrafoDeBloque(bloqueFin) : -1;
      if (_kIdx === -1) {
        // Buscar el primer <p> a nivel raíz que aparezca después del último bloque procesado.
        // Si no encontramos nada, dejamos k al final de parrafos (fin del documento).
        if (bloque && bloque.tagName !== 'TABLE') {
          const _p = bloque.querySelector('p');
          if (_p) _kIdx = parrafos.indexOf(_p);
        }
      }
      k = _kIdx === -1 ? parrafos.length : _kIdx;
      if (!info) { i = k - 1; continue; }
      let respuesta = lineas.join('\n').trim();
      respuesta = limpiarRotulosExport(respuesta);
      if (respuesta && respuesta.indexOf(PLACEHOLDER_RESP) !== -1) respuesta = '';
      if (respuesta === PLACEHOLDER_RESP) respuesta = '';
      if (info.clave === 'ART:23') {
        console.log('[DBG-23] respuesta HTML (primeros 800):', respuesta.slice(0, 800));
      }
      console.log('[TRACE] i=', i, 'clave=', info.clave, 'titulo=', info.titulo, 'len=', (respuesta||'').length);
      salida.push({ clave: info.clave, titulo: info.titulo, respuesta, acepta });
      i = k - 1;
    }
    return salida;
  }
  window.__extraerRespuestasDebug = extraerRespuestas;


  // Extrae el número de un artículo dado su campo "numero_original" ("Artículo 5")
  function claveDeArticulo(art) {
    if (!art || !art.numero_original) return "";
    const txt = String(art.numero_original).trim();
    // Anexos: "ANEXO I" / "Anexo II" -> "ANX:I" / "ANX:II"
    let m = txt.match(/^Anexo\s+([IVXLCDM]+)\b/i);
    if (m) return "ANX:" + m[1].toUpperCase();
    // "Artículo 18" / "Artículo 18.a" -> quitar prefijo y normalizar
    m = txt.match(/^Art[ií]culo\s+(.+)$/i);
    if (m) {
      const num = m[1].trim();
      // "18.a", "18.b"… tal cual (mismo formato que el detector del Word)
      if (/^\d+(?:\.\w+)?$/.test(num)) return "ART:" + num;
      return "ART:" + parseInt(num, 10);
    }
    // Sin prefijo: "18" o "18.a"
    if (/^\d+$/.test(txt)) return "ART:" + parseInt(txt, 10);
    if (/^\d+\.\w+$/.test(txt)) return "ART:" + txt;
    return "";
  }
  // ---------- aplicación al estado ----------
  // ediciones = { [id]: {...} }   articulos = ALL_ARTICLES (del json)
  function aplicarImportacion(detectadas, articulos) {
    const ediciones = leerStorage();
    const resumen = {
      aplicados: [],     // {numero, titulo, accion}
      sinCambios: [],    // {numero, titulo}
      sinRespuesta: [],  // {numero, titulo}
      noEncontrados: [], // {numero, titulo}
      ambiguos: [],      // {numero, titulo, motivo}
    };
    for (const det of detectadas) {
      // Buscar artículos por número
      const candidatos = articulos.filter((a) => claveDeArticulo(a) === det.clave);
      if (candidatos.length === 0) {
        resumen.noEncontrados.push({ numero: det.clave, titulo: det.titulo });
        continue;
      }
      // Desambiguar por título si hay más de uno
      let art = null;
      if (candidatos.length === 1) {
        const sim = similitudTitulo(candidatos[0].titulo || "", det.titulo);
        if (sim < UMBRAL_TITULO) {
          resumen.ambiguos.push({
            numero: det.clave, titulo: det.titulo,
            motivo: `título detectado "${det.titulo}" no coincide con "${candidatos[0].titulo}"`
          });
          continue;
        }
        art = candidatos[0];
      } else {
        // Elegir el de mayor similitud
        let mejor = null, mejorSim = 0;
        for (const c of candidatos) {
          const s = similitudTitulo(c.titulo || "", det.titulo);
          if (s > mejorSim) { mejorSim = s; mejor = c; }
        }
        if (!mejor || mejorSim < UMBRAL_TITULO) {
          resumen.ambiguos.push({
            numero: det.clave, titulo: det.titulo,
            motivo: "varios artículos con el mismo número y ninguno coincide en título"
          });
          continue;
        }
        art = mejor;
      }
      // Artículo acordado → no tocar
      const ed = ediciones[art.id] || {};
      if (ed.acuerdo) {
        resumen.sinCambios.push({ numero: det.clave, titulo: det.titulo });
        continue;
      }
      // Rondas actuales (o ninguna)
      const rondas = Array.isArray(ed.rondas) ? ed.rondas.slice() : [];
      const ultima = rondas[rondas.length - 1];
      // Casilla "Marque con una X…" con [X] → sólo marca flag en la ronda.
      // IMPORTANTE: NO cambia `acuerdo` (el estado ACORDADO lo decide el comité
      // manualmente en la app, no el importador). Ver estadoArticulo() línea ~62.
      if (det.acepta) {
        if (ultima) {
          ultima.empresa_acepta_sin_cambios = true;
        } else {
          rondas.push({
            numero: 1,
            propuesta_comite: art.texto_boe || "",
            texto_empresa: "",
            empresa_acepta_sin_cambios: true,
          });
        }
        ediciones[art.id] = {
          ...ed,
          rondas,
          acuerdo: !!ed.acuerdo,
          texto_acordado: ed.texto_acordado || "",
          prioridad: ed.prioridad || art.prioridad || "MEDIA",
          notas_internas: ed.notas_internas || art.notas_internas || "",
        };
        resumen.sinCambios.push({ numero: det.clave, titulo: det.titulo });
        continue;
      }
      // Respuesta detectada vacía/existe placeholder → no borrar
      if (!det.respuesta) {
        resumen.sinRespuesta.push({ numero: det.clave, titulo: det.titulo });
        continue;
      }
      // Comparación con la respuesta actual
      const actual = ultima ? (ultima.texto_empresa || "").trim() : "";
      const propuesta = ultima ? (ultima.propuesta_comite || "").trim() : "";
      const nueva = det.respuesta.trim();
      // Sin cambios respecto a la respuesta previa
      if (actual && normalizarTexto(actual) === normalizarTexto(nueva)) {
        resumen.sinCambios.push({ numero: det.clave, titulo: det.titulo });
        continue;
      }
      // Empresa replica la propuesta de la RLPT → acepta sin cambios
      if (ultima && propuesta && normalizarTexto(propuesta) === normalizarTexto(nueva)) {
        ultima.empresa_acepta_sin_cambios = true;
        ultima.texto_empresa = nueva;
        ediciones[art.id] = {
          ...ed,
          rondas,
          acuerdo: !!ed.acuerdo,
          texto_acordado: ed.texto_acordado || "",
          prioridad: ed.prioridad || art.prioridad || "MEDIA",
          notas_internas: ed.notas_internas || art.notas_internas || "",
        };
        resumen.sinCambios.push({ numero: det.clave, titulo: det.titulo });
        continue;
      }
      if (!ultima) {
        // No hay ronda → crear ronda 1
        rondas.push({
          numero: 1,
          propuesta_comite: art.texto_boe || "",
          texto_empresa: nueva,
          empresa_acepta_sin_cambios: false,
        });
      } else if (!actual) {
        // Ronda existe pero sin respuesta → rellenar en la activa
        ultima.texto_empresa = nueva;
      } else {
        // Existe respuesta distinta → crear nueva ronda
        rondas.push({
          numero: (ultima.numero || 1) + 1,
          propuesta_comite: art.texto_boe || "",
          texto_empresa: nueva,
          empresa_acepta_sin_cambios: false,
        });
      }
      ediciones[art.id] = {
        ...ed,
        rondas,
        acuerdo: !!ed.acuerdo,
        texto_acordado: ed.texto_acordado || "",
        prioridad: ed.prioridad || art.prioridad || "MEDIA",
        notas_internas: ed.notas_internas || art.notas_internas || "",
      };
      resumen.aplicados.push({ numero: det.clave, titulo: det.titulo });
    }
    return { ediciones, resumen };
  }
  // ---------- UI ----------
  function etiquetaClave(clave) {
    if (!clave) return "?";
    if (clave.startsWith("ART:")) return clave.slice(4);
    if (clave.startsWith("ANX:")) return "Anexo " + clave.slice(4);
    return clave;
  }
  function prefijoClave(clave) {
    if (!clave) return "Art. ";
    if (clave.startsWith("ANX:")) return "";
    return "Art. ";
  }
  function construirResumenTexto(resumen) {
    const lineas = [];
    if (resumen.aplicados.length) {
      lineas.push(`✅ ${resumen.aplicados.length} artículo(s) con respuesta nueva o actualizada:`);
      resumen.aplicados.forEach((a) => lineas.push(`   · ${prefijoClave(a.numero)}${etiquetaClave(a.numero)} — ${a.titulo}`));
    }
    if (resumen.sinCambios.length) {
      lineas.push(`ℹ️  ${resumen.sinCambios.length} sin cambios respecto a lo ya guardado:`);
      resumen.sinCambios.forEach((a) => lineas.push(`   · ${prefijoClave(a.numero)}${etiquetaClave(a.numero)}`));
    }
    if (resumen.sinRespuesta.length) {
      lineas.push(`⚠️  ${resumen.sinRespuesta.length} sin respuesta (vacío o placeholder):`);
      resumen.sinRespuesta.forEach((a) => lineas.push(`   · ${prefijoClave(a.numero)}${etiquetaClave(a.numero)}`));
    }
    if (resumen.noEncontrados.length) {
      lineas.push(`❓ ${resumen.noEncontrados.length} artículo(s) del Word que no existen en la app:`);
      resumen.noEncontrados.forEach((a) => lineas.push(`   · ${prefijoClave(a.numero)}${etiquetaClave(a.numero)} — ${a.titulo}`));
    }
    if (resumen.ambiguos.length) {
      lineas.push(`🚫 ${resumen.ambiguos.length} con emparejamiento dudoso (no se aplican):`);
      resumen.ambiguos.forEach((a) => lineas.push(`   · ${prefijoClave(a.numero)}${etiquetaClave(a.numero)}: ${a.motivo}`));
    }
    return lineas.join("\n");
  }
  async function importarDocxEmpresa(file) {
    // Necesitamos ALL_ARTICLES; lo leemos del JSON directamente porque
    // app.js no expone la variable globalmente
    let articulos = [];
    try {
      const resp = await fetch("../data/articles.json", { cache: "no-store" });
      articulos = await resp.json();
    } catch (e) {
      await uiAlert("No se pudo cargar ../data/articles.json. ¿Estás sirviendo la app con un servidor local?");
      return;
    }
    // Art00edculos nuevos (solo en localStorage)
    try {
      const rawNuevos = localStorage.getItem("cardtronics_articulos_nuevos_v1");
      if (rawNuevos) {
        const nuevos = JSON.parse(rawNuevos);
        if (Array.isArray(nuevos)) articulos = articulos.concat(nuevos);
      }
    } catch (e) {
      console.warn("[import-docx] no se pudieron cargar los art00edculos nuevos:", e.message);
    }
    let html;
    try {
      html = await docxAHtml(file);
    } catch (e) {
      console.error("[import-docx] error parseando docx:", e);
      await uiAlert("No se pudo leer el DOCX. Asegúrate de que es un .docx válido.");
      return;
    }
    const detectadas = extraerRespuestas(html);
    if (detectadas.length === 0) {
      await uiAlert("No se ha detectado ninguna respuesta en el documento.\n\n¿Es el DOCX exportado por esta app?");
      return;
    }
    const { ediciones, resumen } = aplicarImportacion(detectadas, articulos);
    const texto = construirResumenTexto(resumen);
    const aplicables = resumen.aplicados.length;
    if (aplicables === 0) {
      await uiAlert("Importación sin cambios.\n\n" + texto);
      return;
    }
    if (!(await uiConfirm(`Resumen de la importación:\n\n${texto}\n\n¿Aplicar los ${aplicables} cambio(s)?`))) {
      return;
    }
    try {
      escribirStorage(ediciones);
    } catch (e) {
      await uiAlert("Error guardando en localStorage: " + e.message);
      return;
    }
    await uiAlert(`Importación completada: ${aplicables} artículo(s) actualizados.`);
    location.reload();
  }
  // ---------- enganche al botón ----------
  function enganchar() {
    const btn = document.getElementById("btn-importar");
    if (!btn) return;
    // Reemplazamos el handler del stub por uno real
    // (clonamos el botón para eliminar listeners previos de app.js)
    const clon = btn.cloneNode(true);
    btn.parentNode.replaceChild(clon, btn);
    clon.addEventListener("click", () => {
      const input = document.createElement("input");
      input.type = "file";
      input.accept = ".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document";
      input.addEventListener("change", () => {
        const file = input.files && input.files[0];
        if (!file) return;
        importarDocxEmpresa(file);
      });
      input.click();
    });
  }
  // Nos enganchamos en `load` (llega DESPUÉS de DOMContentLoaded de app.js),
  // y clonamos el botón para eliminar el listener del stub que app.js añade.
  if (document.readyState === "complete") {
    enganchar();
  } else {
    window.addEventListener("load", enganchar);
  }
  // ---------- diagnóstico temporal ----------
  window.__debugImportRaw = async function(file) {
    const html = await docxAHtml(file);
    return extraerRespuestas(html);
  };
  window.__debugImport = async function(file) {
    try {
      const html = await docxAHtml(file);
      const detectadas = extraerRespuestas(html);
      return detectadas.map(d => ({
        id: d.id,
        respuesta_recortada: (d.respuesta || "").slice(0, 200),
        tiene_separador: (d.respuesta || "").includes(" | ")
      }));
    } catch (e) {
      return { error: e.message, stack: e.stack };
    }
  };
})();
