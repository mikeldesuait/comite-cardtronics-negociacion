// ============================================================
//  Comité Cardtronics — negociación II Convenio Colectivo
//  Modelo: rondas acumulativas. El comité propone siempre,
//  la empresa responde siempre. Acuerdo = clic manual del comité.
// ============================================================
const STORAGE_KEY = "cardtronics_negociacion_v1";
const PRIORIDADES = ["ALTA", "MEDIA", "BAJA"];
let ALL_ARTICLES = [];
let CURRENT_ID = null;
let timerIndicador = null;

// Devuelve la propuesta "efectiva" de una ronda: si tiene propuesta_comite
// con contenido, la respeta; si está vacía, cae a art.texto_boe (igual que
// hace el exportador del DOCX). NO modifica el storage.
function propuestaEfectiva(art, ronda) {
  if (ronda && ronda.propuesta_comite && ronda.propuesta_comite.trim()) {
    return ronda.propuesta_comite;
  }
  return (art && art.texto_boe) || "";
}
// ---------- Capa de persistencia ----------
function cargarDeStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    return raw ? JSON.parse(raw) : {};
  } catch (e) {
    console.warn("localStorage corrupto, se ignora:", e);
    return {};
  }
}
function guardarEnStorage(mapa) {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(mapa));
    return true;
  } catch (e) {
    console.error("No se pudo guardar en localStorage:", e);
    return false;
  }
}
function marcarGuardado() {
  const ind = document.getElementById("guardado-indicador");
  if (!ind) return;
  ind.textContent = "💾 guardado";
  ind.classList.add("visible");
  if (timerIndicador) clearTimeout(timerIndicador);
  timerIndicador = setTimeout(() => ind.classList.remove("visible"), 1200);
}
function aplicarEdicionesGuardadas() {
  const ediciones = cargarDeStorage();
  ALL_ARTICLES = ALL_ARTICLES.map((art) => {
    const ed = ediciones[art.id];
    return ed ? { ...art, ...ed } : art;
  });
  // IMPORTANTE: .map() crea un array NUEVO. Hay que re-exponerlo a window
  // o export-docx.js (que lee window.ALL_ARTICLES) seguira viendo el array
  // viejo SIN las ediciones aplicadas.
  window.ALL_ARTICLES = ALL_ARTICLES;
}
function persistirArticulo(art) {
  const ediciones = cargarDeStorage();
  const payload = {
    rondas: art.rondas || [],
    acuerdo: !!art.acuerdo,
    texto_acordado: art.texto_acordado || "",
    prioridad: art.prioridad || "MEDIA",
    notas_internas: art.notas_internas || "",
    no_modificado: !!art.no_modificado,
    texto_no_modificado: art.texto_no_modificado || "",
    titulo_editado: art.titulo_editado || ""
  };
  if (Array.isArray(art.solicitudes)) {
    payload.solicitudes = art.solicitudes;
  }
  ediciones[art.id] = payload;
  if (guardarEnStorage(ediciones)) marcarGuardado();
}

// Devuelve el titulo que debe verse en pantalla: el editado si existe
// y no esta vacio, si no el original del BOE.
function tituloVisible(art) {
  return ((art && art.titulo_editado) || "").trim() || ((art && art.titulo) || "");
}

// Devuelve true si el articulo tiene algo que revertir (rondas, acuerdo,
// notas, no_modificado, solicitudes o titulo editado).
function tieneCambiosNegociacion(art) {
  if (!art) return false;
  if (Array.isArray(art.rondas) && art.rondas.length > 0) return true;
  if (art.acuerdo) return true;
  if ((art.texto_acordado || "").trim()) return true;
  if ((art.notas_internas || "").trim()) return true;
  if (art.no_modificado) return true;
  if ((art.texto_no_modificado || "").trim()) return true;
  if ((art.titulo_editado || "").trim()) return true;
  if (Array.isArray(art.solicitudes) && art.solicitudes.length > 0) return true;
  return false;
}
// Deja el articulo como recien cargado del BOE. Conserva la prioridad
// (no es parte de la negociacion). Escribe una entrada limpia en localStorage.
function revertirArticulo(art) {
  if (!art) return false;
  const habia = tieneCambiosNegociacion(art);
  art.rondas = [];
  art.acuerdo = false;
  art.texto_acordado = "";
  art.notas_internas = "";
  art.no_modificado = false;
  art.texto_no_modificado = "";
  art.titulo_editado = "";
  art.solicitudes = [];
  persistirArticulo(art);
  return habia;
}
// ---------- Artículos nuevos (solo en localStorage) ----------
// Los artículos nuevos (no presentes en articles.json) se guardan aqui.
// Se insertan en ALL_ARTICLES al arrancar, tras el "padre" si existe.
const NUEVOS_KEY = "cardtronics_articulos_nuevos_v1";
function cargarNuevosDeStorage() {
  try {
    const raw = localStorage.getItem(NUEVOS_KEY);
    return raw ? JSON.parse(raw) : [];
  } catch (e) {
    console.warn("Nuevos art\u00edculos corruptos en localStorage, se ignora:", e);
    return [];
  }
}
function guardarNuevosEnStorage(arr) {
  try {
    localStorage.setItem(NUEVOS_KEY, JSON.stringify(arr));
    return true;
  } catch (e) {
    console.error("No se pudieron guardar los nuevos art\u00edculos:", e);
    return false;
  }
}
// "19.a" -> "art-19a" ; "52" -> "art-52" ; "18.a" -> "art-18a"
function normalizarId(numero) {
  const limpio = String(numero).trim().toLowerCase().replace(/[^a-z0-9]/g, "");
  return "art-" + limpio;
}
// "19.a" -> "19" ; "18.a" -> "18" ; "52" -> null
function _padreDe(numero) {
  const s = String(numero).trim();
  const m = s.match(/^(\d+)\./);
  return m ? m[1] : null;
}
// Inserta un articulo nuevo en ALL_ARTICLES en la posicion correcta.
// Si tiene padre (ej. 19.a -> padre 19), lo mete justo despues del ultimo
// hermano con ese prefijo. Si no hay padre, lo anade al final.
function insertarNuevoEnALL(art) {
  // Por si se llama dos veces (idempotente)
  const idxExistente = ALL_ARTICLES.findIndex((a) => a.id === art.id);
  if (idxExistente >= 0) {
    ALL_ARTICLES[idxExistente] = art;
    window.ALL_ARTICLES = ALL_ARTICLES;
    return;
  }
  const padre = _padreDe(art.numero_original || "");
  if (padre) {
    // Buscar el ultimo articulo cuyo numero_original sea "padre" o "padre.X"
    const prefijo = padre + ".";
    let ultimoIdx = -1;
    for (let i = 0; i < ALL_ARTICLES.length; i++) {
      const n = String(ALL_ARTICLES[i].numero_original || "");
      if (n === padre || n.startsWith(prefijo)) ultimoIdx = i;
    }
    if (ultimoIdx >= 0) {
      ALL_ARTICLES.splice(ultimoIdx + 1, 0, art);
    } else {
      ALL_ARTICLES.push(art);
    }
  } else {
    // Sin padre: intentar colocarlo por numero ascendente entre los "art-N" simples,
    // o al final si no es numerico.
    const numNuevo = parseInt(String(art.numero_original || ""), 10);
    if (!isNaN(numNuevo)) {
      let pos = -1;
      for (let i = 0; i < ALL_ARTICLES.length; i++) {
        const a = ALL_ARTICLES[i];
        const n = parseInt(String(a.numero_original || ""), 10);
        if (!isNaN(n) && n > numNuevo) { pos = i; break; }
      }
      if (pos >= 0) ALL_ARTICLES.splice(pos, 0, art);
      else ALL_ARTICLES.push(art);
    } else {
      ALL_ARTICLES.push(art);
    }
  }
  window.ALL_ARTICLES = ALL_ARTICLES;
}
// Al arrancar la app: lee nuevos del storage y los mete en ALL_ARTICLES.
function cargarNuevosEnALL() {
  const nuevos = cargarNuevosDeStorage();
  for (const art of nuevos) insertarNuevoEnALL(art);
}
// Reordena ALL_ARTICLES con el orden de presentacion pedido:
//   1) articulos existentes (no nuevos, tipo !== anexo)
//   2) anexos existentes (no nuevos, tipo === anexo)
//   3) articulos nuevos (localStorage, tipo !== anexo)
//   4) anexos nuevos (localStorage, tipo === anexo)
// Es O(n) y se llama tras cargar y antes de pintar; no rompe insertarNuevoEnALL.
function reordenarALL() {
  const idsNuevos = new Set(cargarNuevosDeStorage().map((n) => n.id));
  const buckets = { artEx: [], anxEx: [], artNu: [], anxNu: [] };
  for (const a of ALL_ARTICLES) {
    const esNuevo = idsNuevos.has(a.id);
    const esAnexo = a.tipo === "anexo";
    if (esAnexo) (esNuevo ? buckets.anxNu : buckets.anxEx).push(a);
    else         (esNuevo ? buckets.artNu : buckets.artEx).push(a);
  }
  const orden = [
    ...buckets.artEx,
    ...buckets.artNu,
    ...buckets.anxEx,
    ...buckets.anxNu,
  ];
  // Mutar EN SITIO (misma referencia) para que cualquier variable o window
  // que apunte a este array vea el nuevo orden, sin depender de reasignaciones.
  ALL_ARTICLES.splice(0, ALL_ARTICLES.length, ...orden);
  window.ALL_ARTICLES = ALL_ARTICLES;
}
// ---------- Modelo de estado deducido ----------
// PENDIENTE   → sin ronda o ronda activa sin propuesta_comite
// PROPUESTO   → ronda activa con propuesta_comite pero sin texto_empresa
// RESPONDIDO  → ronda activa con texto_empresa, artículo aún no acordado
// ACORDADO    → art.acuerdo === true
function estadoDe(art) {
  if (art.acuerdo) return "ACORDADO";
  const rondas = art.rondas || [];
  if (rondas.length === 0) return "PENDIENTE";
  const r = rondas[rondas.length - 1];
  if (!propuestaEfectiva(art, r).trim()) return "PENDIENTE";
  if (!r.texto_empresa || !r.texto_empresa.trim()) return "PROPUESTO";
  // empresa_acepta_sin_cambios solo cuenta si hay texto_empresa (arriba ya lo garantiza)
  return "RESPONDIDO";
}
function rondaActiva(art) {
  const rondas = art.rondas || [];
  return rondas.length ? rondas[rondas.length - 1] : null;
}
// ---------- Carga inicial ----------
async function cargarArticulos() {
  const resp = await fetch("../data/articles.json");
  if (!resp.ok) throw new Error("No se pudo cargar articles.json");
  const articulos = await resp.json();
  let anexos = [];
  try {
    const respAnexos = await fetch("../data/anexos-negociacion.json");
    if (respAnexos.ok) {
      anexos = await respAnexos.json();
    } else {
      console.warn("anexos-negociacion.json no disponible (HTTP " + respAnexos.status + ")");
    }
  } catch (e) {
    console.warn("No se pudieron cargar los anexos:", e.message);
  }
  try {
    const respAnexoI = await fetch("../data/anexo-I.json");
    if (respAnexoI.ok) {
      ANEXO_I_JSON = await respAnexoI.json();
    } else {
      console.warn("anexo-I.json no disponible (HTTP " + respAnexoI.status + ")");
    }
  } catch (e) {
    console.warn("No se pudo cargar anexo-I.json:", e.message);
  }
  ALL_ARTICLES = articulos.concat(anexos);
  // Exponer al window para que export-docx.js pueda leerlos (mismas referencias).
  window.ALL_ARTICLES = ALL_ARTICLES;
  // Normaliza HTML de fichero (con indentación y saltos) para que el editor
  // rico con white-space: pre-wrap no muestre líneas vacías entre etiquetas.
  function normalizarHtml(html) {
    if (!html) return "";
    let s = String(html);
    // Quitar comentarios HTML (por si llevan saltos)
    s = s.replace(/<!--[\s\S]*?-->/g, "");
    // Compactar saltos+espacios ENTRE etiquetas: >\n   <  ->  ><
    s = s.replace(/>\s*\n\s*</g, "><");
    // Compactar saltos simples dentro del texto a un espacio
    s = s.replace(/\s*\n\s*/g, " ");
    // Colapsar espacios múltiples a uno
    s = s.replace(/[ \t]{2,}/g, " ");
    // Quitar espacio sobrante justo antes de cierre de bloque
    s = s.replace(/\s+<\//g, "</");
    return s.trim();
  }
  // Paso A: cargar el HTML de cada anexo y meterlo en texto_boe.
  // El exportador ya sabe pintar <table> como tabla real dentro de la celda.
  for (const a of ALL_ARTICLES.filter((x) => x.tipo === "anexo")) {
    if (a.texto_boe) continue;
    if (!a.texto_boe_url) continue;
    try {
      const url = "../" + String(a.texto_boe_url).replace(/^\.\//, "");
      const r = await fetch(url);
      if (r.ok) a.texto_boe = normalizarHtml(await r.text());
      else console.warn("No se pudo cargar " + a.texto_boe_url + " (HTTP " + r.status + ")");
    } catch (e) {
      console.warn("Error cargando " + a.texto_boe_url + ": " + e.message);
    }
  }
  cargarNuevosEnALL();
  reordenarALL();
  aplicarEdicionesGuardadas();
}
// ---------- Lista lateral ----------
function renderLista() {
  reordenarALL();
  const ul = document.getElementById("article-list");
  ul.innerHTML = "";
  ALL_ARTICLES.forEach((art) => {
    const estado = estadoDe(art);
    const li = document.createElement("li");
    li.dataset.id = art.id;
    if (art.id === CURRENT_ID) li.classList.add("active");
    const dotEstado = document.createElement("span");
    dotEstado.className = "art-estado-dot";
    dotEstado.dataset.estado = estado;
    dotEstado.title = "Estado: " + estado;
    const dotPrioridad = document.createElement("span");
    dotPrioridad.className = "art-prioridad-dot";
    dotPrioridad.dataset.prioridad = art.prioridad || "MEDIA";
    dotPrioridad.title = "Prioridad: " + (art.prioridad || "—");
    const num = document.createElement("span");
    num.className = "art-num";
    if (art.tipo === "anexo") {
      li.classList.add("es-anexo");
      num.textContent = "[ANEXO] " + art.numero_original + " — " + tituloVisible(art);
    } else if (art.tipo === "previo") {
      li.classList.add("es-previo");
      num.textContent = "[PREVIO] " + tituloVisible(art);
    } else {
      num.textContent = art.numero_original + " — " + tituloVisible(art);
    }
    li.appendChild(dotEstado);
    li.appendChild(dotPrioridad);
    li.appendChild(num);
    if (art.no_modificado) {
      li.classList.add("es-no-modificado");
      const badge = document.createElement("span");
      badge.className = "art-badge-no-mod";
      badge.textContent = "Sin cambios";
      badge.title = "Aceptado el texto del BOE tal cual (sin propuesta de la RLPT)";
      li.appendChild(badge);
    }
    const esNuevo = cargarNuevosDeStorage().some((n) => n.id === art.id);
    if (esNuevo) {
      const btnDel = document.createElement("button");
      btnDel.type = "button";
      btnDel.className = "art-btn-borrar";
      btnDel.textContent = "\ud83d\uddd1";
      btnDel.title = "Eliminar este articulo nuevo";
      btnDel.addEventListener("click", async (ev) => {
        ev.stopPropagation();
        const ok = await uiConfirm(
          "\u00bfEliminar el art\u00edculo nuevo \"" +
            art.numero_original + " \u2014 " + tituloVisible(art) + "\"?\n" +
            "Esta acci\u00f3n no se puede deshacer.",
          { titulo: "Eliminar art\u00edculo", textoAceptar: "Eliminar", textoCancelar: "Cancelar", peligro: true }
        );
        if (!ok) return;
        // 1) Quitar de localStorage
        const lista = cargarNuevosDeStorage().filter((n) => n.id !== art.id);
        guardarNuevosEnStorage(lista);
        // 2) Quitar de ALL_ARTICLES
        const idx = ALL_ARTICLES.findIndex((a) => a.id === art.id);
        if (idx >= 0) ALL_ARTICLES.splice(idx, 1);
        // 3) Si era el seleccionado, limpiar detalle
        if (CURRENT_ID === art.id) {
          CURRENT_ID = null;
          const det = document.getElementById("article-detail");
          if (det) det.innerHTML = "";
        }
        renderLista();
      });
      li.appendChild(btnDel);
    }
    li.addEventListener("click", () => seleccionarArticulo(art.id));
    ul.appendChild(li);
  });
}
// ---------- Selección ----------
function seleccionarArticulo(id) {
  CURRENT_ID = id;
  document.querySelectorAll("#article-list li").forEach((li) => {
    li.classList.toggle("active", li.dataset.id === id);
  });
  const art = ALL_ARTICLES.find((a) => a.id === id);
  if (!art) return;
  renderDetalle(art);
}
// ---------- Botones de prioridad ----------
function pintarPrioridad(contenedor, art, compacto) {
  const fila = document.createElement("div");
  fila.className = compacto ? "fila-botones fila-prio-mini" : "fila-botones";
  if (!compacto) {
    const lab = document.createElement("span");
    lab.className = "fila-etiqueta";
    lab.textContent = "Prioridad:";
    fila.appendChild(lab);
  }
  PRIORIDADES.forEach((v) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "btn-valor";
    btn.textContent = v;
    if (v === art.prioridad) btn.classList.add("activo");
    btn.addEventListener("click", () => {
      art.prioridad = v;
      persistirArticulo(art);
      renderLista();
      renderDetalle(art);
    });
    fila.appendChild(btn);
  });
  contenedor.appendChild(fila);
}
// ---------- Render del panel de detalle ----------
function crearEditorRico({ placeholder, htmlInicial, onInput, historialMax }) {
  const wrap = document.createElement("div");
  wrap.className = "editor-rico";
  const toolbar = document.createElement("div");
  toolbar.className = "editor-rico-toolbar";
  const edit = document.createElement("div");
  edit.className = "editor-rico-cuerpo";
  edit.contentEditable = "true";
  edit.spellcheck = true;
  edit.lang = "es";
  edit.setAttribute("data-placeholder", placeholder || "");
  edit.innerHTML = htmlInicial || "";
  const botones = [
    { cmd: "bold",           label: "B",  titulo: "Negrita (Ctrl+B)",  estilo: "font-weight:bold" },
    { cmd: "italic",         label: "I",  titulo: "Cursiva (Ctrl+I)",  estilo: "font-style:italic" },
    { cmd: "underline",      label: "U",  titulo: "Subrayado (Ctrl+U)", estilo: "text-decoration:underline" },
    { cmd: "strikeThrough",  label: "S",  titulo: "Tachado",           estilo: "text-decoration:line-through" },
  ];
  botones.forEach(({cmd, label, titulo, estilo}) => {
    const b = document.createElement("button");
    b.type = "button";
    b.title = titulo;
    b.textContent = label;
    b.style.cssText = estilo;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", () => {
      edit.focus();
      document.execCommand(cmd, false, null);
      onInput(edit.innerHTML);
    });
    toolbar.appendChild(b);
  });
  const separador = () => {
    const sp = document.createElement("span");
    sp.className = "editor-rico-sep";
    toolbar.appendChild(sp);
  };
  separador();
  const colores = [
    { hex: "#c00000", titulo: "Texto rojo" },
    { hex: "#008000", titulo: "Texto verde" },
    { hex: "#0000c0", titulo: "Texto azul" },
  ];
  colores.forEach(({hex, titulo}) => {
    const b = document.createElement("button");
    b.type = "button";
    b.title = titulo;
    b.textContent = "A";
    b.style.cssText = "color:" + hex + ";font-weight:bold";
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", () => {
      edit.focus();
      document.execCommand("foreColor", false, hex);
      onInput(edit.innerHTML);
    });
    toolbar.appendChild(b);
  });
  const resaltados = [
    { hex: "#ffff00", titulo: "Resaltar amarillo" },
    { hex: "#00ff00", titulo: "Resaltar verde" },
    { hex: "#ff9999", titulo: "Resaltar rojo suave" },
  ];
  resaltados.forEach(({hex, titulo}) => {
    const b = document.createElement("button");
    b.type = "button";
    b.title = titulo;
    b.textContent = "\u25A0";
    b.style.cssText = "color:" + hex;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", () => {
      edit.focus();
      document.execCommand("hiliteColor", false, hex);
      onInput(edit.innerHTML);
    });
    toolbar.appendChild(b);
  });
  separador();
  const bLimpiar = document.createElement("button");
  bLimpiar.type = "button";
  bLimpiar.title = "Quitar todo el formato";
  bLimpiar.textContent = "Tx";
  bLimpiar.addEventListener("mousedown", (e) => e.preventDefault());
  bLimpiar.addEventListener("click", () => {
    edit.focus();
    document.execCommand("removeFormat", false, null);
    onInput(edit.innerHTML);
  });
  toolbar.appendChild(bLimpiar);
  // Botón manual: convertir bloques "a | b | c" en <table> HTML.
  const bTablas = document.createElement("button");
  bTablas.type = "button";
  bTablas.title = "Convertir líneas con | en tabla";
  bTablas.textContent = "Tabla";
  bTablas.addEventListener("mousedown", (e) => e.preventDefault());
  bTablas.addEventListener("click", () => {
    if (edit.querySelector("table")) {
      alert("Ya hay una tabla en el editor. No se ha tocado nada.");
      return;
    }
    const texto = edit.innerText || "";
    if (texto.indexOf(" | ") === -1) {
      alert("No se han detectado líneas con ' | ' para convertir.");
      return;
    }
    const esc = (t) => String(t).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
    const lineas = texto.split("\n");
    const out = [];
    let i = 0;
    while (i < lineas.length) {
      if (lineas[i].indexOf(" | ") !== -1 && lineas[i+1] && lineas[i+1].indexOf(" | ") !== -1) {
        let j = i;
        while (j < lineas.length && lineas[j].indexOf(" | ") !== -1) j++;
        const filas = lineas.slice(i, j).map(l => l.split(" | ").map(c => c.trim()));
        let html = "<table><thead><tr>";
        filas[0].forEach(c => { html += `<th>${esc(c)}</th>`; });
        html += "</tr></thead><tbody>";
        for (let r = 1; r < filas.length; r++) {
          html += "<tr>";
          filas[r].forEach(c => { html += `<td>${esc(c)}</td>`; });
          html += "</tr>";
        }
        html += "</tbody></table>";
        out.push(html);
        i = j;
      } else {
        out.push(esc(lineas[i]));
        i++;
      }
    }
    edit.innerHTML = out.join("<br>");
    onInput(edit.innerHTML);
  });
  toolbar.appendChild(bTablas);
  // --- Historial (deshacer) opcional: pila de HTMLs previos ---
  const undoStack = [];
  const maxHist = Number(historialMax) || 0;
  let ultimoHtml = edit.innerHTML;
  function registrarHistorial() {
    if (maxHist <= 0) return;
    if (edit.innerHTML === ultimoHtml) return;
    undoStack.push(ultimoHtml);
    while (undoStack.length > maxHist) undoStack.shift();
    ultimoHtml = edit.innerHTML;
    actualizarBtnUndo();
  }
  edit.addEventListener("input", registrarHistorial);
  edit.addEventListener("blur", registrarHistorial);
  let btnUndo = null;
  function actualizarBtnUndo() {
    if (btnUndo) btnUndo.disabled = undoStack.length === 0;
  }
  if (maxHist > 0) {
    separador();
    btnUndo = document.createElement("button");
    btnUndo.type = "button";
    btnUndo.title = "Deshacer (Ctrl+Z)";
    btnUndo.textContent = "\u21B6";
    btnUndo.style.cssText = "font-weight:bold";
    btnUndo.addEventListener("mousedown", (e) => e.preventDefault());
    btnUndo.addEventListener("click", () => {
      if (undoStack.length === 0) return;
      const prev = undoStack.pop();
      edit.focus();
      edit.innerHTML = prev;
      ultimoHtml = edit.innerHTML;
      onInput(edit.innerHTML);
      actualizarBtnUndo();
    });
    toolbar.appendChild(btnUndo);
    actualizarBtnUndo();
  }
  edit.addEventListener("input", () => onInput(edit.innerHTML));
  // (blur eliminado: input ya persiste cada cambio; blur provocaba doble aplicarCambio al hacer focus() tras restaurar)
  wrap.appendChild(toolbar);
  wrap.appendChild(edit);
  return { wrap, edit, undo: () => { if (undoStack.length) { edit.innerHTML = undoStack.pop(); ultimoHtml = edit.innerHTML; onInput(edit.innerHTML); actualizarBtnUndo(); } } };
}
// ---------- Anexo I: tabla salarial estructurada (readonly) ----------
let ANEXO_I_JSON = null;

function renderTablaAnexoI() {
  const wrap = document.createElement("div");
  wrap.className = "anexo-tabla-wrap";
  if (!ANEXO_I_JSON) {
    const msg = document.createElement("p");
    msg.className = "anexo-tabla-error";
    msg.textContent = "No se pudo cargar data/anexo-I.json";
    wrap.appendChild(msg);
    return wrap;
  }
  const tabla = document.createElement("table");
  tabla.className = "tabla-salarial";
  const thead = document.createElement("thead");
  const trh = document.createElement("tr");
  ANEXO_I_JSON.columnas.forEach((col) => {
    const th = document.createElement("th");
    th.textContent = col;
    trh.appendChild(th);
  });
  thead.appendChild(trh);
  tabla.appendChild(thead);
  const tbody = document.createElement("tbody");
  ANEXO_I_JSON.filas.forEach((fila) => {
    const tr = document.createElement("tr");
    const tdG = document.createElement("td");
    tdG.textContent = fila.grupo;
    tr.appendChild(tdG);
    fila.valores.forEach((v) => {
      const td = document.createElement("td");
      td.textContent = v;
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });
  tabla.appendChild(tbody);
  wrap.appendChild(tabla);
  return wrap;
}
/* Crea un campo de una línea con botón para agrandarlo temporalmente.
   opts: { valor, className, placeholder, onChange, filas }
   Devuelve un <span> con <input> + <button>⤢. Al pulsar el botón se
   sustituye por un <textarea> grande; al volver a pulsar o al perder
   el foco, vuelve a <input> y persiste. */
function crearCampoExpandible(opts) {
  const wrap = document.createElement("span");
  wrap.style.display = "inline-flex";
  wrap.style.alignItems = "flex-start";
  wrap.style.gap = "4px";
  wrap.style.flex = "1 1 auto";
  wrap.style.minWidth = "0";
  const input = document.createElement("input");
  input.type = "text";
  input.className = opts.className;
  input.placeholder = opts.placeholder || "";
  input.value = opts.valor || "";
  input.style.flex = "1 1 auto";
  input.style.minWidth = "0";
  const btn = document.createElement("button");
  btn.type = "button";
  btn.title = "Ampliar para escribir más cómodo";
  btn.textContent = "\u2922"; /* ⤢ */
  btn.style.flex = "0 0 auto";
  btn.style.padding = "0 6px";
  btn.style.border = "1px solid #d1d5db";
  btn.style.borderRadius = "4px";
  btn.style.background = "#f9fafb";
  btn.style.cursor = "pointer";
  btn.style.fontSize = "0.8rem";
  btn.style.lineHeight = "1";
  let ta = null;
  function expandir() {
    if (ta) return;
    ta = document.createElement("textarea");
    ta.rows = opts.filas || 6;
    ta.className = opts.className;
    ta.placeholder = opts.placeholder || "";
    ta.value = input.value;
    ta.style.flex = "1 1 auto";
    ta.style.minWidth = "0";
    ta.style.resize = "vertical";
    ta.style.fontFamily = "inherit";
    ta.style.fontSize = getComputedStyle(input).fontSize;
    ta.addEventListener("input", () => {
      if (opts.onChange) opts.onChange(ta.value);
    });
    ta.addEventListener("blur", () => setTimeout(contraer, 100));
    wrap.replaceChild(ta, input);
    btn.textContent = "\u2713"; /* ✓ */
    btn.title = "Cerrar edición ampliada";
    ta.focus();
    ta.setSelectionRange(ta.value.length, ta.value.length);
  }
  function contraer() {
    if (!ta) return;
    input.value = ta.value;
    wrap.replaceChild(input, ta);
    ta = null;
    btn.textContent = "\u2922";
    btn.title = "Ampliar para escribir más cómodo";
  }
  btn.addEventListener("click", () => {
    if (ta) contraer(); else expandir();
  });
  input.addEventListener("input", () => {
    if (opts.onChange) opts.onChange(input.value);
  });
  wrap.appendChild(input);
  wrap.appendChild(btn);
  return wrap;
}

function renderDetalle(art) {
  const cont = document.getElementById("article-detail");
  cont.innerHTML = "";
  // --- Bloque especial: solicitudes previas (solo si tipo==="previo") ---
  if (art.tipo === "previo" && Array.isArray(art.solicitudes)) {
    const wrap = document.createElement("div");
    wrap.className = "solicitudes-previas";
    const h = document.createElement("h3");
    h.textContent = "Documentación solicitada a la empresa";
    wrap.appendChild(h);
    const pInfo = document.createElement("p");
    pInfo.className = "solicitudes-info";
    pInfo.textContent = "Marca cada casilla cuando recibas el archivo correspondiente. Puedes añadir una nota con la referencia (nombre de archivo, fecha, etc.).";
    wrap.appendChild(pInfo);
    art.solicitudes.forEach((sol, idxSol) => {
      const fila = document.createElement("div");
      fila.className = "solicitud-fila";
      if (sol.entregado) fila.classList.add("entregada");
      const chk = document.createElement("input");
      chk.type = "checkbox";
      chk.checked = !!sol.entregado;
      chk.title = "Marcar como recibido de la empresa";
      // Campo de fecha de recibido (editable)
      const fechaInput = document.createElement("input");
      fechaInput.type = "date";
      fechaInput.className = "solicitud-fecha";
      fechaInput.title = "Fecha en que la empresa envió el documento";
      fechaInput.value = sol.fecha_recibido || "";
      fechaInput.addEventListener("change", () => {
        sol.fecha_recibido = fechaInput.value || "";
        persistirArticulo(art);
      });
      chk.addEventListener("change", () => {
        sol.entregado = chk.checked;
        if (chk.checked) {
          // Al marcar, si no tenía fecha, ponemos la de hoy
          if (!sol.fecha_recibido) {
            const hoy = new Date();
            const y = hoy.getFullYear();
            const m = String(hoy.getMonth() + 1).padStart(2, "0");
            const d = String(hoy.getDate()).padStart(2, "0");
            sol.fecha_recibido = y + "-" + m + "-" + d;
            fechaInput.value = sol.fecha_recibido;
          }
        } else {
          // Al desmarcar, limpiamos la fecha
          sol.fecha_recibido = "";
          fechaInput.value = "";
        }
        persistirArticulo(art);
        fila.classList.toggle("entregada", chk.checked);
        renderLista();
      });
      const titCampo = crearCampoExpandible({
        valor: sol.titulo || "",
        className: "solicitud-titulo",
        placeholder: "Título de la solicitud",
        onChange: (v) => { sol.titulo = v; persistirArticulo(art); },
      });
      const notaCampo = crearCampoExpandible({
        valor: sol.nota || "",
        className: "solicitud-nota",
        placeholder: "Nota / referencia del archivo recibido",
        onChange: (v) => { sol.nota = v; persistirArticulo(art); },
      });
      // --- Bloque de adjunto (IndexedDB) ---
      const adjWrap = document.createElement("span");
      adjWrap.className = "solicitud-adjunto";
      const inputFile = document.createElement("input");
      inputFile.type = "file";
      inputFile.style.display = "none";
      const btnAdj = document.createElement("button");
      btnAdj.type = "button";
      btnAdj.className = "solicitud-adjuntar";
      btnAdj.title = "Adjuntar archivo (máx. 5 MB)";
      const btnAbrir = document.createElement("button");
      btnAbrir.type = "button";
      btnAbrir.className = "solicitud-abrir";
      btnAbrir.title = "Abrir el archivo adjunto";
      btnAbrir.textContent = "⬇ Abrir";
      const btnQuitarAdj = document.createElement("button");
      btnQuitarAdj.type = "button";
      btnQuitarAdj.className = "solicitud-quitar-adj";
      btnQuitarAdj.title = "Quitar el adjunto";
      btnQuitarAdj.textContent = "✖";
      const lblAdj = document.createElement("span");
      lblAdj.className = "solicitud-adj-nombre";
      function refrescarAdjUI() {
        const tiene = !!sol.adjunto_id;
        lblAdj.textContent = tiene ? (sol.adjunto_nombre || "(adjunto)") : "";
        btnAdj.textContent = tiene ? "📎 Cambiar" : "📎 Adjuntar";
        btnAbrir.style.display = tiene ? "" : "none";
        btnQuitarAdj.style.display = tiene ? "" : "none";
      }
      refrescarAdjUI();
      btnAdj.addEventListener("click", () => inputFile.click());
      inputFile.addEventListener("change", async (e) => {
        const file = e.target.files && e.target.files[0];
        e.target.value = "";
        if (!file) return;
        if (!window.AdjuntosDB) { alert("Módulo de adjuntos no disponible."); return; }
        try {
          const id = await window.AdjuntosDB.guardar(sol.id, file);
          // si ya había adjunto anterior, lo borramos
          if (sol.adjunto_id) {
            try { await window.AdjuntosDB.borrar(sol.adjunto_id); } catch (_) {}
          }
          sol.adjunto_id = id;
          sol.adjunto_nombre = file.name;
          sol.adjunto_tamano = file.size;
          persistirArticulo(art);
          refrescarAdjUI();
        } catch (err) {
          alert("No se pudo adjuntar: " + (err && err.message ? err.message : err));
        }
      });
      btnAbrir.addEventListener("click", async () => {
        if (!sol.adjunto_id || !window.AdjuntosDB) return;
        try {
          const reg = await window.AdjuntosDB.obtener(sol.adjunto_id);
          if (!reg || !reg.blob) { alert("Adjunto no encontrado."); return; }
          const url = URL.createObjectURL(reg.blob);
          window.open(url, "_blank");
          setTimeout(() => URL.revokeObjectURL(url), 30000);
        } catch (err) {
          alert("No se pudo abrir: " + (err && err.message ? err.message : err));
        }
      });
      btnQuitarAdj.addEventListener("click", async () => {
        if (!sol.adjunto_id) return;
        const ok = await uiConfirm("¿Quitar el adjunto \"" + (sol.adjunto_nombre || "") + "\"?", { peligro: true });
        if (!ok) return;
        try { await window.AdjuntosDB.borrar(sol.adjunto_id); } catch (_) {}
        delete sol.adjunto_id;
        delete sol.adjunto_nombre;
        delete sol.adjunto_tamano;
        persistirArticulo(art);
        refrescarAdjUI();
      });
      adjWrap.appendChild(inputFile);
      adjWrap.appendChild(btnAdj);
      adjWrap.appendChild(lblAdj);
      adjWrap.appendChild(btnAbrir);
      adjWrap.appendChild(btnQuitarAdj);
      // --- Fin bloque adjunto ---
      const btnDel = document.createElement("button");
      btnDel.type = "button";
      btnDel.className = "solicitud-borrar";
      btnDel.title = "Eliminar esta solicitud";
      btnDel.textContent = "🗑";
      btnDel.addEventListener("click", async () => {
        const ok = await uiConfirm("¿Eliminar la solicitud \"" + (sol.titulo || "(sin título)") + "\"?", { peligro: true });
        if (!ok) return;
        // si tiene adjunto, también lo borramos
        if (sol.adjunto_id && window.AdjuntosDB) {
          try { await window.AdjuntosDB.borrar(sol.adjunto_id); } catch (_) {}
        }
        const idx = art.solicitudes.indexOf(sol);
        if (idx >= 0) art.solicitudes.splice(idx, 1);
        persistirArticulo(art);
        renderDetalle(art);
      });
      // Botones para reordenar la solicitud (subir / bajar)
      const btnUp = document.createElement("button");
      btnUp.type = "button";
      btnUp.className = "solicitud-mover solicitud-subir";
      btnUp.title = "Subir esta solicitud";
      btnUp.textContent = "\u2191";
      btnUp.disabled = idxSol === 0;
      btnUp.addEventListener("click", () => {
        if (idxSol <= 0) return;
        const arr = art.solicitudes;
        const tmp = arr[idxSol - 1];
        arr[idxSol - 1] = arr[idxSol];
        arr[idxSol] = tmp;
        persistirArticulo(art);
        renderDetalle(art);
      });
      const btnDown = document.createElement("button");
      btnDown.type = "button";
      btnDown.className = "solicitud-mover solicitud-bajar";
      btnDown.title = "Bajar esta solicitud";
      btnDown.textContent = "\u2193";
      btnDown.disabled = idxSol === art.solicitudes.length - 1;
      btnDown.addEventListener("click", () => {
        const arr = art.solicitudes;
        if (idxSol >= arr.length - 1) return;
        const tmp = arr[idxSol + 1];
        arr[idxSol + 1] = arr[idxSol];
        arr[idxSol] = tmp;
        persistirArticulo(art);
        renderDetalle(art);
      });
      fila.appendChild(btnUp);
      fila.appendChild(btnDown);
      fila.appendChild(chk);
      fila.appendChild(fechaInput);
      fila.appendChild(titCampo);
      fila.appendChild(notaCampo);
      fila.appendChild(adjWrap);
      fila.appendChild(btnDel);
      wrap.appendChild(fila);
    });
    const btnAdd = document.createElement("button");
    btnAdd.type = "button";
    btnAdd.className = "solicitud-add";
    btnAdd.textContent = "+ Añadir solicitud";
    btnAdd.addEventListener("click", () => {
      let maxN = 0;
      art.solicitudes.forEach((s) => {
        const m = /^sol-(\d+)$/.exec(s.id || "");
        if (m) maxN = Math.max(maxN, parseInt(m[1], 10));
      });
      art.solicitudes.push({
        id: "sol-" + String(maxN + 1).padStart(2, "0"),
        titulo: "",
        entregado: false,
        fecha_recibido: "",
        nota: "",
      });
      persistirArticulo(art);
      renderDetalle(art);
    });
    wrap.appendChild(btnAdd);
    cont.appendChild(wrap);
  }
  const estado = estadoDe(art);
  // --- Cabecera compacta en una sola fila ---
  const header = document.createElement("div");
  header.className = "cabecera-compacta";
  // Bloque título: "Art. 23 · Dietas"
  const titulo = document.createElement("div");
  titulo.className = "cab-titulo";
  if (art.tipo === "anexo") {
    titulo.classList.add("cab-titulo-anexo");
    titulo.textContent = `${art.numero_original} · ${tituloVisible(art)}`;
  } else {
    titulo.textContent = `Art. ${art.numero_original} · ${tituloVisible(art)}`;
  }
  header.appendChild(titulo);
  // --- Boton editar titulo (inline) ---
  const btnEditTitulo = document.createElement("button");
  btnEditTitulo.className = "cab-titulo-edit";
  btnEditTitulo.type = "button";
  btnEditTitulo.title = "Editar titulo (el original del BOE se conserva)";
  btnEditTitulo.textContent = "\u270F\uFE0F";
  btnEditTitulo.addEventListener("click", () => {
    // Reemplaza el bloque titulo por input + botones, en el mismo sitio
    const valorInicial = ((art.titulo_editado || "").trim()) || (art.titulo || "");
    titulo.textContent = "";
    titulo.classList.add("cab-titulo-editando");
    const input = document.createElement("input");
    input.type = "text";
    input.className = "cab-titulo-input";
    input.value = valorInicial;
    input.setAttribute("aria-label", "Titulo del articulo");
    titulo.appendChild(input);
    const cerrar = (guardar) => {
      if (guardar) {
        const v = input.value.trim();
        // Vacio -> vuelve al original. Con valor -> queda como editado.
        art.titulo_editado = (v && v !== (art.titulo || "")) ? v : "";
        persistirArticulo(art);
      }
      renderDetalle(art);
    };
    const btnOk = document.createElement("button");
    btnOk.type = "button";
    btnOk.className = "cab-titulo-ok";
    btnOk.title = "Guardar titulo";
    btnOk.textContent = "\u2713";
    btnOk.addEventListener("click", () => cerrar(true));
    titulo.appendChild(btnOk);
    const btnNo = document.createElement("button");
    btnNo.type = "button";
    btnNo.className = "cab-titulo-no";
    btnNo.title = "Cancelar";
    btnNo.textContent = "\u2715";
    btnNo.addEventListener("click", () => cerrar(false));
    titulo.appendChild(btnNo);
    input.addEventListener("keydown", (ev) => {
      if (ev.key === "Enter") { ev.preventDefault(); cerrar(true); }
      else if (ev.key === "Escape") { ev.preventDefault(); cerrar(false); }
    });
    input.focus();
    input.select();
  });
  header.insertBefore(btnEditTitulo, titulo.nextSibling);
  // --- Boton revertir articulo (empezar de cero) ---
  // Solo visible si hay algo que revertir.
  if (tieneCambiosNegociacion(art)) {
    const btnRevertir = document.createElement("button");
    btnRevertir.type = "button";
    btnRevertir.className = "cab-revertir";
    btnRevertir.title = "Revertir articulo (empezar de cero)";
    btnRevertir.textContent = "\u21BA";
    btnRevertir.addEventListener("click", async () => {
      const nRondas = Array.isArray(art.rondas) ? art.rondas.length : 0;
      let msg = "Se borrara TODA la negociacion de este articulo:\n";
      if (nRondas > 0) msg += "  • " + nRondas + " ronda(s)\n";
      if (art.acuerdo) msg += "  • el acuerdo\n";
      if ((art.texto_acordado || "").trim()) msg += "  • el texto acordado\n";
      if ((art.notas_internas || "").trim()) msg += "  • las notas internas\n";
      if (art.no_modificado) msg += "  • la marca de 'no modificado'\n";
      if ((art.titulo_editado || "").trim()) msg += "  • el titulo editado\n";
      if (Array.isArray(art.solicitudes) && art.solicitudes.length > 0)
        msg += "  • " + art.solicitudes.length + " solicitud(es)\n";
      msg += "La prioridad se conserva.\n\nEsta accion no se puede deshacer.\n\u00bfRevertir?";
      const ok = await uiConfirm(msg, { peligro: true });
      if (!ok) return;
      revertirArticulo(art);
      renderLista();
      renderDetalle(art);
    });
    header.insertBefore(btnRevertir, btnEditTitulo.nextSibling);
  }
  // Badge estado
  const badge = document.createElement("span");
  badge.className = "estado-badge";
  badge.dataset.estado = estado;
  badge.textContent = estado;
  header.appendChild(badge);
  // Capítulo (texto corto)
  const cap = document.createElement("span");
  cap.className = "cab-capitulo";
  cap.textContent = (art.capitulo || "").replace(/^CAPÍTULO\s+/, "Cap. ").split(" - ")[0];
  cap.title = art.capitulo || "";
  header.appendChild(cap);
  // Prioridad mini (sin etiqueta)
  pintarPrioridad(header, art, true);
  // Espaciador para empujar a la derecha
  const spacer = document.createElement("span");
  spacer.className = "cab-spacer";
  header.appendChild(spacer);
  // Indicador de guardado
  const ind = document.createElement("span");
  ind.id = "guardado-indicador";
  ind.className = "guardado-indicador";
  header.appendChild(ind);
  // Botón BOE
  const btnVerBoe = document.createElement("button");
  btnVerBoe.type = "button";
  btnVerBoe.className = "btn-ver-boe";
  if (art.tipo === "anexo") {
    btnVerBoe.textContent = "📄 Ver anexo";
    btnVerBoe.title = "Ver texto completo del anexo (BOE)";
  } else {
    btnVerBoe.textContent = "📄 BOE";
    btnVerBoe.title = "Ver texto BOE original";
  }
  btnVerBoe.addEventListener("click", () => abrirModalBoe(art));
  header.appendChild(btnVerBoe);
  const btnEditor = document.createElement("button");
  btnEditor.type = "button";
  btnEditor.className = "btn-ver-boe";
  btnEditor.textContent = "⛶ Editor";
  btnEditor.title = "Abrir el editor de dos paneles";
  btnEditor.addEventListener("click", () => abrirComparador(art, "activa-comite"));
  header.appendChild(btnEditor);
  cont.appendChild(header);
  // --- Timeline de rondas anteriores (si hay >1) ---
  const rondas = art.rondas || [];
  if (rondas.length > 1) {
    // Limpia parrafos vacios generados por contenteditable al renderizar HTML.
// Elimina <p> que solo contienen <br>, espacios o &nbsp; (uno o varios).
function limpiarParrafosVacios(html) {
  if (!html) return "";
  const cont = document.createElement("div");
  cont.innerHTML = html;
  // Elimina <p> vacíos (solo espacios, &nbsp; o <br>)
  cont.querySelectorAll("p").forEach((p) => {
    const txt = (p.textContent || "").replace(/\u00a0/g, "").trim();
    const soloBr = p.querySelectorAll("br").length === p.childNodes.length;
    if (!txt && (soloBr || p.childNodes.length === 0)) p.remove();
  });
  // Elimina <div> vacíos (sin hijos y sin texto visible)
  cont.querySelectorAll("div").forEach((d) => {
    const txt = (d.textContent || "").replace(/\u00a0/g, "").trim();
    if (d.children.length === 0 && !txt) d.remove();
  });
  // Elimina <span> vacíos
  cont.querySelectorAll("span").forEach((s) => {
    const txt = (s.textContent || "").replace(/\u00a0/g, "").trim();
    if (s.children.length === 0 && !txt) s.remove();
  });
  // Colapsa secuencias de <br> consecutivos en uno solo
  let out = cont.innerHTML;
  out = out.replace(/(<br\s*\/?>\s*){2,}/gi, "<br>");
  return out;
}
const bloqueHist = document.createElement("div");
    bloqueHist.className = "article-block bloque-historico";
    const hHist = document.createElement("h3");
    hHist.textContent = `Rondas anteriores (${rondas.length - 1})`;
    bloqueHist.appendChild(hHist);
    const details = document.createElement("details");
    const summary = document.createElement("summary");
    summary.textContent = "Mostrar / ocultar histórico";
    details.appendChild(summary);
    rondas.slice(0, -1).forEach((r) => {
      const d = document.createElement("div");
      d.className = "ronda-historica";
      const h = document.createElement("div");
      h.className = "ronda-titulo";
      h.textContent = `Ronda ${r.numero}`;
      d.appendChild(h);
      const pC = document.createElement("div");
      pC.className = "ronda-campo";
      pC.innerHTML = '<strong>Propuesta RLPT:</strong> ';
      const divC = document.createElement("div");
      divC.className = "ronda-valor ronda-valor-html";
      const propuestaHtml = (r.propuesta_comite || "").trim();
      if (propuestaHtml) {
        // propuesta_comite es HTML del editor (fuente de confianza: el comité).
        // Antes usabamos textContent y se veian las etiquetas <p> como texto.
        // Saneamos: quitamos parrafos vacios (<p><br></p>, <p>&nbsp;</p>, etc.)
        // que el contenteditable deja al pulsar Enter y generan lineas en blanco.
        divC.innerHTML = limpiarParrafosVacios(propuestaHtml);
      } else {
        divC.textContent = "(vacía)";
      }
      pC.appendChild(divC);
      d.appendChild(pC);
      const pE = document.createElement("div");
      pE.className = "ronda-campo";
      pE.innerHTML = '<strong>Texto empresa:</strong> ';
      const divE = document.createElement("div");
      divE.className = "ronda-valor ronda-valor-html";
      const txtEmp = (r.texto_empresa || "").trim();
      if (txtEmp) { divE.innerHTML = limpiarParrafosVacios(txtEmp); } else { divE.textContent = "(vacío)"; }
      pE.appendChild(divE);
      d.appendChild(pE);
      details.appendChild(d);
    });
    bloqueHist.appendChild(details);
    cont.appendChild(bloqueHist);
  }
  // --- Ronda activa ---
  const bloqueActiva = document.createElement("div");
  bloqueActiva.className = "article-block bloque-ronda-activa";
  if (art.acuerdo) {
    const hAc = document.createElement("h3");
    hAc.textContent = "✔ Artículo acordado";
    bloqueActiva.appendChild(hAc);
    const pAc = document.createElement("div");
    pAc.className = "texto texto-acordado";
    pAc.textContent = art.texto_acordado || "(sin texto)";
    bloqueActiva.appendChild(pAc);
    const btnDesac = document.createElement("button");
    btnDesac.type = "button";
    btnDesac.className = "btn-peligro";
    btnDesac.textContent = "Deshacer acuerdo";
    btnDesac.addEventListener("click", async () => {
      if (!(await uiConfirm("¿Seguro que quieres deshacer el acuerdo de este artículo?", { peligro: true }))) return;
      art.acuerdo = false;
      persistirArticulo(art);
      renderLista();
      renderDetalle(art);
    });
    bloqueActiva.appendChild(btnDesac);
    cont.appendChild(bloqueActiva);
    return;
  }
  // Ronda activa (crear si no existe)
  let r = rondaActiva(art);
  const esRondaNueva = !r;
  const numeroRonda = esRondaNueva ? 1 : r.numero;
  const hActiva = document.createElement("h3");
  hActiva.textContent = `Ronda ${numeroRonda} (activa)`;
  bloqueActiva.appendChild(hActiva);
  // -------- Bloque de referencia: posición anterior de la empresa --------
  const rondasArr = art.rondas || [];
  if (rondasArr.length > 1) {
    const rPrev = rondasArr[rondasArr.length - 2];
    if (rPrev && rPrev.texto_empresa && rPrev.texto_empresa.trim()) {
      const bloqueRef = document.createElement("div");
      bloqueRef.className = "bloque-referencia";
      const hRef = document.createElement("div");
      hRef.className = "referencia-titulo";
      hRef.textContent = `Posición anterior de la empresa (ronda ${rPrev.numero}):`;
      bloqueRef.appendChild(hRef);
      const pRef = document.createElement("div");
      pRef.className = "texto referencia-texto ronda-valor-html";
      { const t = (rPrev.texto_empresa || "").trim(); if (t) { pRef.innerHTML = limpiarParrafosVacios(t); } else { pRef.textContent = "(vacío)"; } }
      bloqueRef.appendChild(pRef);
      bloqueActiva.appendChild(bloqueRef);
    }
  }
    const labC = document.createElement("label");


    labC.className = "ronda-label";
    labC.textContent = "Propuesta de la RLPT:";
    bloqueActiva.appendChild(labC);
    // -------- Editor rico: propuesta RLPT --------
    const edC = crearEditorRico({
      placeholder: "Escribe aquí la propuesta de la RLPT para esta ronda…",
      htmlInicial: propuestaEfectiva(art, r),
      onInput: (html) => {
        if (!rondaActiva(art)) {
          art.rondas = art.rondas || [];
          const r1 = { numero: 1, propuesta_comite: "", texto_empresa: "" };
          precargarRondaComite(art, r1);
          art.rondas.push(r1);
        }
        const ra = rondaActiva(art);
        ra.propuesta_comite = html;
        persistirArticulo(art);
        renderLista();
        actualizarBotonesRonda(art);
      }
    });
    bloqueActiva.appendChild(edC.wrap);
    // -------- Editor rico: respuesta empresa --------
    const labE = document.createElement("label");
    labE.className = "ronda-label";
    labE.textContent = "Respuesta de la empresa (pegar desde el Word recibido):";
    bloqueActiva.appendChild(labE);
    const edE = crearEditorRico({
      placeholder: "Pega aquí el texto que la empresa propone como redacción final del artículo…",
      htmlInicial: r ? (r.texto_empresa || "") : "",
      onInput: (html) => {
        if (!rondaActiva(art)) return;
        const ra = rondaActiva(art);
        ra.texto_empresa = html;
        persistirArticulo(art);
        renderLista();
        actualizarBotonesRonda(art);
      }
    });
    bloqueActiva.appendChild(edE.wrap);
  // Acciones
  const acciones = document.createElement("div");
  acciones.className = "acciones-ronda";
  // ---------- Aceptación sin enmiendas (empresa) ----------
  const cajaAcepta = document.createElement("div");
  cajaAcepta.className = "acepta-sin-enmiendas";
  cajaAcepta.dataset.rol = "caja-acepta";
  acciones.appendChild(cajaAcepta);
  // ---------- Marcar acordado ----------
  const btnAcordar = document.createElement("button");
  btnAcordar.type = "button";
  btnAcordar.className = "btn-primario";
  btnAcordar.textContent = "✔ Marcar acordado";
  btnAcordar.disabled = !(r && r.texto_empresa && r.texto_empresa.trim());
  if (btnAcordar.disabled) btnAcordar.title = "La empresa aún no ha propuesto texto";
  btnAcordar.addEventListener("click", () => {
    const ra = rondaActiva(art);
    if (!ra) return;
    const propuesta = (ra.texto_empresa || "").trim();
    if (!propuesta) return;
    // Si es aceptación sin enmiendas, el texto final es la propuesta de la RLPT.
    const borrador = ra.empresa_acepta_sin_cambios
      ? (ra.propuesta_comite || "").trim()
      : propuesta;
    abrirModalAcordado(art, borrador || propuesta);
  });
  acciones.appendChild(btnAcordar);
  const btnNuevaRonda = document.createElement("button");
  btnNuevaRonda.type = "button";
  btnNuevaRonda.className = "btn-secundario";
  btnNuevaRonda.textContent = "↻ Nueva ronda";
  btnNuevaRonda.disabled = !(r && propuestaEfectiva(art, r).trim() &&
                             r.texto_empresa && r.texto_empresa.trim());
  if (btnNuevaRonda.disabled) btnNuevaRonda.title = "Necesitas propuesta RLPT y texto empresa en la ronda activa";
  btnNuevaRonda.addEventListener("click", () => {
    const rondasArr = art.rondas || [];
    const ultima = rondasArr[rondasArr.length - 1];
    if (!ultima) return;
    const nuevoNumero = (ultima.numero || 1) + 1;
    const nuevaRonda = { numero: nuevoNumero, propuesta_comite: "", texto_empresa: "" };
    rondasArr.push(nuevaRonda);
    art.rondas = rondasArr;
    precargarRondaComite(art, nuevaRonda);
    persistirArticulo(art);
    renderLista();
    renderDetalle(art);
  });
  acciones.appendChild(btnNuevaRonda);
  bloqueActiva.appendChild(acciones);
  cont.appendChild(bloqueActiva);
  actualizarBotonesRonda(art);
}
// ---------- Pintar "La empresa acepta sin cambios" ----------
// Reglas:
//   - Sin texto_empresa => no se muestra nada (no hay aceptación expresa).
//   - texto_empresa + !acepta  => botón "✔ La empresa acepta sin cambios".
//   - texto_empresa + acepta   => etiqueta "registrada" + botón "Deshacer".
function pintarAceptaSinEnmiendas(art) {
  const caja = document.querySelector('.acciones-ronda [data-rol="caja-acepta"]');
  if (!caja) return;
  const r = rondaActiva(art);
  const tieneTexto = !!(r && r.texto_empresa && r.texto_empresa.trim());
  caja.innerHTML = "";
  if (!r || !tieneTexto) {
    caja.hidden = true;
    return;
  }
  caja.hidden = false;
  if (r.empresa_acepta_sin_cambios) {
    const et = document.createElement("span");
    et.className = "acepta-etiqueta";
    et.textContent = "✔ Aceptación sin enmiendas registrada";
    caja.appendChild(et);
    const btnDes = document.createElement("button");
    btnDes.type = "button";
    btnDes.className = "btn-mini";
    btnDes.textContent = "Deshacer";
    btnDes.title = "Quitar la marca de aceptación sin enmiendas";
    btnDes.addEventListener("click", async () => {
      if (!(await uiConfirm("¿Quitar la marca de aceptación sin enmiendas?"))) return;
      const ra = rondaActiva(art);
      if (!ra) return;
      ra.empresa_acepta_sin_cambios = false;
      persistirArticulo(art);
      renderLista();
      renderDetalle(art);
    });
    caja.appendChild(btnDes);
  } else {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "btn-secundario";
    btn.textContent = "✔ La empresa acepta sin cambios";
    btn.title = "Márcalo solo si la empresa ha aceptado expresamente vuestra propuesta (su respuesta lo dice).";
    btn.addEventListener("click", async () => {
      const ra = rondaActiva(art);
      if (!ra || !(ra.texto_empresa || "").trim()) return;
      if (!(await uiConfirm("Marcar que la empresa ACEPTA vuestra propuesta SIN ENMIENDAS.\n\n¿Confirmas?"))) return;
      ra.empresa_acepta_sin_cambios = true;
      persistirArticulo(art);
      renderLista();
      renderDetalle(art);
    });
    caja.appendChild(btn);
  }
}
// ---------- Actualizar estado de botones sin re-renderizar todo ----------
function actualizarBotonesRonda(art) {
  const r = rondaActiva(art);
  const btnAcordar = document.querySelector(".acciones-ronda .btn-primario");
  const btnNueva = document.querySelector(".acciones-ronda .btn-secundario");
  const tieneEmpresa = !!(r && r.texto_empresa && r.texto_empresa.trim());
  const tienePropuesta = !!(r && propuestaEfectiva(art, r).trim());
  if (btnAcordar) {
    btnAcordar.disabled = !tieneEmpresa;
    btnAcordar.title = tieneEmpresa ? "" : "La empresa aún no ha propuesto texto";
  }
  if (btnNueva) {
    btnNueva.disabled = !(tieneEmpresa && tienePropuesta);
    btnNueva.title = (tieneEmpresa && tienePropuesta) ? "" : "Necesitas propuesta RLPT y texto empresa en la ronda activa";
  }
  // Actualizar badge de estado arriba
  const badge = document.querySelector(".estado-badge");
  if (badge) {
    const nuevoEstado = estadoDe(art);
    badge.dataset.estado = nuevoEstado;
    badge.textContent = nuevoEstado;
  }
  // Repintar la caja de "acepta sin enmiendas"
  pintarAceptaSinEnmiendas(art);
}
// ---------- Valores iniciales de la ronda (para restaurar) ----------
function valorInicialComite(art) {
  const rondas = art.rondas || [];
  if (rondas.length <= 1) return art.texto_boe || "";
  return rondas[rondas.length - 2].propuesta_comite || "";
}
function valorInicialEmpresa(art) {
  const rondas = art.rondas || [];
  if (rondas.length <= 1) return "";
  return rondas[rondas.length - 2].texto_empresa || "";
}
// ---------- Precarga al crear ronda nueva ----------
function precargarRondaComite(art, ronda) {
  const rondas = art.rondas || [];
  const idx = rondas.indexOf(ronda);
  if (idx <= 0) {
    ronda.propuesta_comite = art.texto_boe || "";
  } else {
    ronda.propuesta_comite = rondas[idx - 1].propuesta_comite || "";
  }
  ronda.texto_empresa = "";
}
// ---------- Modal para ver el texto BOE original ----------
// Resuelve rutas de recursos (data/...) declaradas en los JSON respecto a la raiz
// del proyecto. app.js se sirve desde /app/, asi que hay que subir un nivel.
function urlRecurso(ruta) {
  if (!ruta) return ruta;
  if (/^https?:\/\//i.test(ruta) || ruta.startsWith("/")) return ruta;
  return "../" + ruta.replace(/^\.\//, "");
}
function abrirModalBoe(art) {
  const existente = document.getElementById("modal-boe");
  if (existente) existente.remove();
  const overlay = document.createElement("div");
  overlay.id = "modal-boe";
  overlay.className = "modal-overlay";
  const caja = document.createElement("div");
  caja.className = "modal-caja";
  caja.setAttribute("role", "dialog");
  caja.setAttribute("aria-modal", "true");
  const cab = document.createElement("div");
  cab.className = "modal-cabecera";
  const titulo = document.createElement("h3");
  titulo.textContent = `Artículo ${art.numero_original} — ${tituloVisible(art)} (texto BOE)`;
  cab.appendChild(titulo);
  const btnCerrar = document.createElement("button");
  btnCerrar.type = "button";
  btnCerrar.className = "modal-cerrar";
  btnCerrar.setAttribute("aria-label", "Cerrar");
  btnCerrar.textContent = "✕";
  cab.appendChild(btnCerrar);
  caja.appendChild(cab);
  const cuerpo = document.createElement("div");
  cuerpo.className = "modal-cuerpo texto";
  if (art.texto_boe_url) {
    cuerpo.textContent = "Cargando…";
    fetch(urlRecurso(art.texto_boe_url))
      .then((r) => {
        if (!r.ok) throw new Error("HTTP " + r.status);
        return r.text();
      })
      .then((html) => { cuerpo.innerHTML = html; })
      .catch((e) => {
        cuerpo.textContent = "No se pudo cargar el texto BOE (" + e.message + ").";
      });
  } else {
    cuerpo.innerHTML = (art.texto_boe || "(Sin texto BOE cargado)").replace(/\n/g, "<br>");
  }
  caja.appendChild(cuerpo);
  overlay.appendChild(caja);
  document.body.appendChild(overlay);
  const cerrar = () => overlay.remove();
  btnCerrar.addEventListener("click", cerrar);
  overlay.addEventListener("click", (e) => { if (e.target === overlay) cerrar(); });
  const onEsc = (e) => {
    if (e.key === "Escape") { overlay.remove(); document.removeEventListener("keydown", onEsc); }
  };
  document.addEventListener("keydown", onEsc);
  btnCerrar.focus();
}

// ---------- Exportar a Word (.doc HTML con marcas para importar) ----------
function _escaparHtml(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}
function _estadoArticulo(art) {
  const rondas = art.rondas || [];
  const ultima = rondas[rondas.length - 1];
  const propuesta = propuestaEfectiva(art, ultima);
  const respuesta = ultima ? (ultima.texto_empresa || "") : "";
  return { propuesta, respuesta, acordado: !!art.acuerdo, textoAcordado: art.texto_acordado || "" };
}
async function exportarWord() {
  if (!ALL_ARTICLES || !ALL_ARTICLES.length) { await uiAlert("No hay artículos cargados."); return; }
  const fecha = new Date();
  const fechaLarga = fecha.toLocaleDateString("es-ES", { day: "2-digit", month: "long", year: "numeric" });
  const fechaArchivo =
    String(fecha.getFullYear()) +
    String(fecha.getMonth() + 1).padStart(2, "0") +
    String(fecha.getDate()).padStart(2, "0");
  const enNegociacion = [];
  const acordados = [];
  ALL_ARTICLES.forEach((art) => {
    const est = _estadoArticulo(art);
    if (est.acordado) acordados.push({ art, est });
    else enNegociacion.push({ art, est });
  });
  const tituloArticulo = (art) => {
    const num = art.numero_original || ("Artículo " + (art.numero || "?"));
    return `${_escaparHtml(num)} — ${_escaparHtml(tituloVisible(art))}`;
  };
  const renderizarSeccion1 = () => {
    if (!enNegociacion.length) return "<p class=\"vacio\">No hay artículos en negociación.</p>";
    return enNegociacion.map(({ art, est }) => {
      const tienePropuesta = est.propuesta && est.propuesta.trim();
      const propuestaHtml = tienePropuesta
        ? est.propuesta
        : "<span class=\"vacio\">(Sin propuesta de la RLPT todavía)</span>";
      const tieneRespuesta = est.respuesta && est.respuesta.trim();
      const respuestaHtml = tieneRespuesta
        ? est.respuesta
        : "<span class=\"placeholder\">Escriba aquí la respuesta de la empresa&hellip;</span>";
      return `
<div class="art-bloque">
  <p class="art-titulo">${tituloArticulo(art)}</p>
  <p class="etiqueta">Propuesta de la RLPT</p>
  <div class="propuesta-comite">${propuestaHtml}</div>
  <p class="etiqueta">Respuesta de la empresa</p>
  <div class="respuesta-empresa" data-art="${art.numero_original}" data-campo="respuesta">${respuestaHtml}</div>
</div>`;
    }).join("\n");
  };
  const renderizarSeccion2 = () => {
    if (!acordados.length) return "<p class=\"vacio\">Aún no hay artículos acordados.</p>";
    return acordados.map(({ art, est }) => {
      const contenido = (est.textoAcordado && est.textoAcordado.trim()) ? est.textoAcordado : est.respuesta;
      const body = (contenido && contenido.trim()) ? contenido : "<span class=\"vacio\">(Sin texto acordado)</span>";
      return `
<div class="art-bloque">
  <p class="art-titulo">${tituloArticulo(art)}</p>
  <p class="etiqueta">Texto acordado</p>
  <div class="texto-acordado" data-art="${art.numero_original}" data-campo="acordado">${body}</div>
</div>`;
    }).join("\n");
  };
  const estilos = `
    @page { size: A4; margin: 2cm 2cm; }
    body { font-family: Calibri, "Segoe UI", Arial, sans-serif; font-size: 11pt; color: #1a1a1a; line-height: 1.4; }
    h1 { font-size: 17pt; font-weight: bold; margin: 0 0 3pt 0; color: #000; }
    h2 { font-size: 13pt; font-weight: bold; margin: 16pt 0 8pt 0; color: #000;
         padding-top: 6pt; border-top: 1pt solid #000; page-break-before: auto; }
    h2.seccion2 { page-break-before: always; }
    .cab { border-bottom: 0.5pt solid #666; padding-bottom: 5pt; margin-bottom: 10pt; }
    .cab .meta { font-size: 10pt; color: #444; margin-top: 2pt; }
    .instrucciones { font-size: 10pt; color: #333; font-style: italic; margin: 6pt 0 4pt 0; }
    .instrucciones b { font-style: normal; }
    .art-bloque { margin: 8pt 0 14pt 0; }
    .art-titulo { font-weight: bold; font-size: 11.5pt; margin: 0 0 4pt 0; color: #000;
                  border-bottom: 0.5pt solid #999; padding-bottom: 2pt; }
    .etiqueta { font-size: 9pt; font-weight: bold; text-transform: uppercase; letter-spacing: 0.4pt;
                color: #555; margin: 6pt 0 2pt 0; }
    .propuesta-comite { background: #f3f3f3; padding: 6pt 9pt; }
    .respuesta-empresa { border: 1pt solid #b0b0b0; background: #fff; padding: 6pt 9pt; min-height: 46pt; }
    .texto-acordado { padding: 4pt 0; }
    .vacio { color: #888; font-style: italic; }
    .placeholder { color: #999; font-style: italic; }
  `;
  const html = `<!DOCTYPE html>
<html lang="es" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word">
<head>
<meta charset="utf-8">
<title>II Convenio Cardtronics — Estado de negociación</title>
<style>${estilos}</style>
</head>
<body>
<div class="cab">
  <h1>II Convenio Colectivo Cardtronics</h1>
  <div class="meta">Estado de negociación · ${fechaLarga}</div>
</div>
<p class="instrucciones">
  Documento de trabajo entre el comité y la empresa. Las respuestas de la empresa se escriben dentro del recuadro que sigue a &laquo;Respuesta de la empresa&raquo;.
  <b>Guarde el archivo en formato .doc, conservando el nombre, para poder registrar su respuesta.</b>
</p>
<h2>1. Artículos en negociación</h2>
${renderizarSeccion1()}
<h2 class="seccion2">2. Artículos acordados</h2>
${renderizarSeccion2()}
</body>
</html>`;
  const blob = new Blob(["\ufeff", html], { type: "application/msword;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `II_Convenio_Cardtronics_${fechaArchivo}.doc`;
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}
// ---------- Arranque ----------
document.addEventListener("DOMContentLoaded", async () => {
  const status = document.getElementById("status-info");
  try {
    await cargarArticulos();
    renderLista();
    status.textContent = `${ALL_ARTICLES.length} artículos cargados`;
  } catch (err) {
    console.error(err);
    status.textContent = "Error cargando datos (abre con servidor local, ver README)";
  }
  const btnExp = document.getElementById("btn-exportar");
  const btnImp = document.getElementById("btn-importar");
  if (btnExp) btnExp.addEventListener("click", (window.exportarDocxNativo || exportarWord));
  // --- Boton "Nuevo articulo" (modal propio, solo localStorage) ---
  const btnNuevo = document.getElementById("btn-nuevo-articulo");
  if (btnNuevo) {
    const modalNuevo = document.getElementById("modal-nuevo-articulo");
    const inpNumero  = document.getElementById("modal-nuevo-numero");
    const inpTitulo  = document.getElementById("modal-nuevo-titulo-input");
    const inpTexto   = document.getElementById("modal-nuevo-texto");
    const divError   = document.getElementById("modal-nuevo-error");
    const btnCerrar  = document.getElementById("modal-nuevo-cancelar");
    const btnAceptar = document.getElementById("modal-nuevo-aceptar");
    const cerrarModalNuevo = () => {
      if (modalNuevo) modalNuevo.hidden = true;
      if (divError) { divError.hidden = true; divError.textContent = ""; }
    };
    const mostrarErrorNuevo = (msg) => {
      if (divError) { divError.textContent = msg; divError.hidden = false; }
    };
    const abrirModalNuevo = () => {
      if (!modalNuevo) return;
      inpNumero.value = "";
      inpTitulo.value = "";
      inpTexto.value = "";
      if (divError) { divError.hidden = true; divError.textContent = ""; }
      modalNuevo.hidden = false;
      setTimeout(() => inpNumero.focus(), 50);
    };
    btnNuevo.addEventListener("click", abrirModalNuevo);
    if (btnCerrar) btnCerrar.addEventListener("click", cerrarModalNuevo);
    if (modalNuevo) {
      modalNuevo.addEventListener("click", (ev) => {
        if (ev.target && ev.target.dataset && ev.target.dataset.modalNuevoCerrar) cerrarModalNuevo();
      });
    }
    // Enter en inputs = aceptar
    const onKey = (ev) => { if (ev.key === "Enter" && !ev.shiftKey) { ev.preventDefault(); if (btnAceptar) btnAceptar.click(); } };
    if (inpNumero) inpNumero.addEventListener("keydown", onKey);
    if (inpTitulo) inpTitulo.addEventListener("keydown", onKey);
    if (btnAceptar) {
      btnAceptar.addEventListener("click", () => {
        const numero = (inpNumero.value || "").trim();
        if (!numero) { mostrarErrorNuevo("El número no puede estar vacío."); inpNumero.focus(); return; }
        const id = normalizarId(numero);
        if (ALL_ARTICLES.some((a) => a.id === id)) {
          mostrarErrorNuevo("Ya existe un artículo con id " + id + ". Elige otro número.");
          inpNumero.focus();
          return;
        }
        const tituloLimpio = (inpTitulo.value || "").trim() || ("Artículo " + numero);
        const textoLimpio  = (inpTexto.value || "").trim();
        const nuevo = {
          id: id,
          numero: numero,
          numero_original: numero,
          titulo: tituloLimpio,
          tipo: "articulo",
          capitulo: "",
          texto_boe: textoLimpio,
          rondas: [],
          acuerdo: false,
          prioridad: "MEDIA",
          notas_internas: ""
        };
        insertarNuevoEnALL(nuevo);
        const nuevos = cargarNuevosDeStorage();
        nuevos.push(nuevo);
        guardarNuevosEnStorage(nuevos);
        cerrarModalNuevo();
        renderLista();
        seleccionarArticulo(id);
        const status = document.getElementById("status-info");
        if (status) status.textContent = ALL_ARTICLES.length + " artículos cargados";
      });
    }
  }

});
// ---------- Comparador a doble panel ----------
// Abre el modal con dos selectores independientes. Opciones por panel:
//   - Texto BOE (solo lectura)
//   - Ronda activa · Comité (editable → escribe en ronda activa)
//   - Ronda activa · Empresa (editable → escribe en ronda activa)
//   - Ronda N · Comité / Empresa (histórico, solo lectura)
function opcionesComparador(art) {
  const opts = [];
  opts.push({ id: "boe", etiqueta: "Texto BOE (referencia)", editable: false });
  const rondas = art.rondas || [];
  const ultima = rondas[rondas.length - 1];
  if (ultima) {
    opts.push({
      id: "activa-comite",
      etiqueta: `Ronda ${ultima.numero} · Comité (editable)`,
      editable: true,
      campo: "propuesta_comite",
    });
    opts.push({
      id: "activa-empresa",
      etiqueta: `Ronda ${ultima.numero} · Empresa (editable)`,
      editable: true,
      campo: "texto_empresa",
    });
    // Histórico (todas las anteriores)
    for (let i = 0; i < rondas.length - 1; i++) {
      const r = rondas[i];
      opts.push({
        id: `r${r.numero}-comite`,
        etiqueta: `Ronda ${r.numero} · Comité (histórico)`,
        editable: false,
        valor: r.propuesta_comite || "",
      });
      opts.push({
        id: `r${r.numero}-empresa`,
        etiqueta: `Ronda ${r.numero} · Empresa (histórico)`,
        editable: false,
        valor: r.texto_empresa || "",
      });
    }
  }
  return opts;
}
function valorDeOpcion(art, opcionId) {
  if (opcionId === "boe") return art.texto_boe || "";
  const rondas = art.rondas || [];
  const ultima = rondas[rondas.length - 1];
  if (opcionId === "activa-comite") {
    const guardado = propuestaEfectiva(art, ultima);
    // Si está vacío, mostrar el valor inicial (BOE en ronda 1, propuesta anterior en ronda N)
    return guardado.trim() ? guardado : valorInicialComite(art);
  }
  if (opcionId === "activa-empresa") return ultima ? (ultima.texto_empresa || "") : "";
  const m = opcionId.match(/^r(\d+)-(comite|empresa)$/);
  if (m) {
    const num = parseInt(m[1], 10);
    const campo = m[2] === "comite" ? "propuesta_comite" : "texto_empresa";
    const r = rondas.find((x) => x.numero === num);
    return r ? (r[campo] || "") : "";
  }
  return "";
}
function esEditableOpcion(opcionId) {
  return opcionId === "activa-comite" || opcionId === "activa-empresa";
}
function abrirComparador(art, ladoInicial) {
  const modal = document.getElementById("comparador-modal");
  if (!modal) return;
  // Garantizar que exista la ronda activa (ronda 1 precargada con BOE)
  // para que el comparador muestre los paneles editables desde el primer "
  if (!art.rondas || !art.rondas.length) {
    art.rondas = art.rondas || [];
    const r1 = { numero: 1, propuesta_comite: "", texto_empresa: "" };
    precargarRondaComite(art, r1);
    art.rondas.push(r1);
    persistirArticulo(art);
    renderLista();
  }
  const opts = opcionesComparador(art);
  if (!opts.length) return;
  // Estado local de cada panel.
  // El panel izquierdo es el "foco": lo que estabas editando.
  // El panel derecho es la "referencia": algo útil, nunca vacío por defecto.
  const foco = ladoInicial || "boe";
  let refPorDefecto;
  if (foco === "activa-comite") {
    const rondas = art.rondas || [];
    const ultima = rondas[rondas.length - 1];
    const empresaTieneTexto = ultima && (ultima.texto_empresa || "").trim();
    refPorDefecto = empresaTieneTexto ? "activa-empresa" : "boe";
  } else if (foco === "activa-empresa") {
    const rondas = art.rondas || [];
    const ultima = rondas[rondas.length - 1];
    const comiteTieneTexto = ultima && propuestaEfectiva(art, ultima).trim();
    refPorDefecto = comiteTieneTexto ? "activa-comite" : "boe";
  } else {
    refPorDefecto = opts.find((o) => o.id !== foco)?.id || foco;
  }
  let estado = {
    izq: foco,
    der: refPorDefecto,
  };
  const paneles = {
    izq: modal.querySelector('.comparador-panel[data-lado="izq"]'),
    der: modal.querySelector('.comparador-panel[data-lado="der"]'),
  };
  const titulo = modal.querySelector("#comparador-titulo");
  if (titulo) {
    titulo.textContent = `Editor · Art. ${art.numero_original} — ${tituloVisible(art)}`;
  }
  const pintarPanel = (lado) => {
    const panel = paneles[lado];
    if (!panel) return;
    const select = panel.querySelector(".comparador-selector");
    const ta = panel.querySelector(".comparador-textarea");
    const btnRest = panel.querySelector(".comparador-restaurar");
    const meta = panel.querySelector(".comparador-meta");
    // Rellenar el selector solo la primera vez (o si dijere el número de opciones)
    const necesitaRelleno =
      select.dataset.relleno !== String(opts.length) ||
      select.options.length !== opts.length;
    if (necesitaRelleno) {
      select.innerHTML = "";
      opts.forEach((o) => {
        const opt = document.createElement("option");
        opt.value = o.id;
        opt.textContent = o.etiqueta;
        select.appendChild(opt);
      });
      select.dataset.relleno = String(opts.length);
    }
    select.value = estado[lado];
    const valor = valorDeOpcion(art, estado[lado]);
    const editable = esEditableOpcion(estado[lado]);
    // Nodos duales creados la primera vez que se pinta este panel
    if (!panel._ricoView) {
      const rv = document.createElement("div");
      rv.className = "comparador-rico-view";
      ta.parentNode.insertBefore(rv, ta.nextSibling);
      panel._ricoView = rv;
      ta.style.display = "none";
    }
    if (!panel._ricoEditor) {
      const ed = crearEditorRico({
        placeholder: "",
        htmlInicial: "",
        onInput: (html) => aplicarCambio(lado, html),
        historialMax: 20,
      });
      ed.wrap.classList.add("comparador-rico-editor");
      panel._ricoView.parentNode.insertBefore(ed.wrap, panel._ricoView);
      panel._ricoEditor = ed;
    }
    const rv = panel._ricoView;
    const ed = panel._ricoEditor;
    ta.value = ""; // el textarea queda oculto, no se usa
    if (editable) {
      rv.style.display = "none";
      ed.wrap.style.display = "";
      if (ed.edit.innerHTML !== valor) ed.edit.innerHTML = valor;
      ed.edit.contentEditable = "true";
      ed.wrap.classList.remove("solo-lectura");
    } else {
      ed.wrap.style.display = "none";
      rv.style.display = "";
      rv.innerHTML = valor || "<em>(vacío)</em>";
      // Si es BOE con URL y aún no está cargado, pedirlo ahora y cachearlo
      if (estado[lado] === "boe" && art.texto_boe_url && !art.texto_boe) {
        rv.innerHTML = "<em>Cargando…</em>";
        fetch(urlRecurso(art.texto_boe_url))
          .then((r) => { if (!r.ok) throw new Error("HTTP " + r.status); return r.text(); })
          .then((html) => {
            art.texto_boe = html;
            if (estado[lado] === "boe" && !esEditableOpcion("boe")) {
              rv.innerHTML = html;
            }
          })
          .catch((e) => {
            rv.innerHTML = "<em>No se pudo cargar el texto BOE (" + e.message + ").</em>";
          });
      }
    }
    if (editable) {
      btnRest.hidden = false;
      btnRest.onclick = async () => {
        const valorIni =
          estado[lado] === "activa-comite"
            ? valorInicialComite(art)
            : valorInicialEmpresa(art);
        if (ed.edit.innerHTML === valorIni) return;
        const texto = ed.edit.textContent || "";
        if (texto.trim() && !(await uiConfirm("Se perderán los cambios de esta ronda. ¿Restaurar el texto inicial?", { peligro: true }))) return;
        ed.edit.innerHTML = valorIni;
        ed.edit.focus();
        aplicarCambio(lado, ed.edit.innerHTML);
      };
    } else {
      btnRest.hidden = true;
      btnRest.onclick = null;
    }
    meta.textContent = editable
      ? "Editable · los cambios se guardan en la ronda activa"
      : "Solo lectura";
  };
  const aplicarCambio = (lado, valor) => {
    const op = estado[lado];
    if (!esEditableOpcion(op)) return;
    let rondas = art.rondas || [];
    if (!rondas.length) {
      art.rondas = rondas = [];
      const r1 = { numero: 1, propuesta_comite: "", texto_empresa: "" };
      precargarRondaComite(art, r1);
      rondas.push(r1);
    }
    const ultima = rondas[rondas.length - 1];
    if (op === "activa-comite") {
      ultima.propuesta_comite = valor;
    } else {
      ultima.texto_empresa = valor;
    }
    persistirArticulo(art);
    renderLista();
    actualizarBotonesRonda(art);
    // Refrescar el otro panel si apunta a la misma opción (para ver el cambio en vivo)
    const otro = lado === "izq" ? "der" : "izq";
    if (estado[otro] === op) {
      const p = paneles[otro];
      if (p && p._ricoEditor && document.activeElement !== p._ricoEditor.edit) {
        if (p._ricoEditor.edit.innerHTML !== valor) {
          p._ricoEditor.edit.innerHTML = valor;
        }
      }
      if (p && p._ricoView) {
        p._ricoView.innerHTML = valor || "<em>(vacío)</em>";
      }
    }
  };
  // Enganchar eventos (una sola vez por apertura)
  ["izq", "der"].forEach((lado) => {
    const panel = paneles[lado];
    if (!panel) return;
    const select = panel.querySelector(".comparador-selector");
    const ta = panel.querySelector(".comparador-textarea");
    select.onchange = () => {
      estado[lado] = select.value;
      pintarPanel(lado);
    };
    ta.oninput = () => aplicarCambio(lado, ta.value);
  });
  pintarPanel("izq");
  pintarPanel("der");
  // Abrir
  modal.hidden = false;
  modal.setAttribute("aria-hidden", "false");
  document.body.style.overflow = "hidden";
  // Cierre
  const cerrar = () => {
    ["izq","der"].forEach((lado) => { const p = paneles[lado]; if (!p) return; if (p._ricoEditor && p._ricoEditor.wrap && p._ricoEditor.wrap.parentNode) { p._ricoEditor.wrap.parentNode.removeChild(p._ricoEditor.wrap); } if (p._ricoEditor) { p._ricoEditor = null; } if (p._ricoView && p._ricoView.parentNode) { p._ricoView.parentNode.removeChild(p._ricoView); p._ricoView = null; } });
    // Refrescar el panel principal por si desde el modal se editó la ronda activa.
    try { renderDetalle(art); } catch (e) { console.warn("renderDetalle al cerrar modal:", e); }
    renderLista();
    actualizarBotonesRonda(art);
    modal.hidden = true;
    modal.setAttribute("aria-hidden", "true");
    document.body.style.overflow = "";
    document.removeEventListener("keydown", onEsc);
  };
  const onEsc = (e) => {
    if (e.key === "Escape") cerrar();
  };
  document.addEventListener("keydown", onEsc);
  const btnCerrar = modal.querySelector(".comparador-cerrar");
  if (btnCerrar) btnCerrar.onclick = cerrar;
  const btnGuardar = modal.querySelector(".comparador-guardar");
  if (btnGuardar) {
    btnGuardar.onclick = () => {
      try {
        persistirArticulo(art);
        renderDetalle(art);
        renderLista();
        actualizarBotonesRonda(art);
      } catch (e) {
        console.error("Error al guardar desde comparador:", e);
        alert("No se pudo guardar: " + e.message);
        return;
      }
      const txtOrig = btnGuardar.textContent;
      btnGuardar.textContent = "✓ Guardado";
      btnGuardar.disabled = true;
      setTimeout(() => {
        btnGuardar.textContent = txtOrig;
        btnGuardar.disabled = false;
      }, 1500);
    };
  }
  const chkNoMod = modal.querySelector("#comparador-no-modificado");
  if (chkNoMod) {
    chkNoMod.checked = !!art.no_modificado;
    chkNoMod.onchange = () => {
      art.no_modificado = chkNoMod.checked;
      if (chkNoMod.checked && !art.texto_no_modificado) art.texto_no_modificado = art.texto_boe || "";
      persistirArticulo(art);
      renderLista();
    };
  }
  const backdrop = modal.querySelector(".comparador-backdrop");
  if (backdrop) backdrop.onclick = cerrar;
}

// ---------- Modal "Nuevo texto acordado" ----------
function abrirModalAcordado(art, textoInicial) {
  const previo = document.getElementById("modal-acordado");
  if (previo) previo.remove();
  const overlay = document.createElement("div");
  overlay.id = "modal-acordado";
  overlay.className = "modal-overlay";
  const caja = document.createElement("div");
  caja.className = "modal-caja modal-acordado";
  caja.setAttribute("role", "dialog");
  caja.setAttribute("aria-modal", "true");
  const cab = document.createElement("div");
  cab.className = "modal-cabecera";
  const h = document.createElement("h3");
  h.textContent = `Nuevo texto acordado · Art. ${art.numero_original}`;
  cab.appendChild(h);
  const cerrar = document.createElement("button");
  cerrar.type = "button";
  cerrar.className = "modal-cerrar";
  cerrar.setAttribute("aria-label", "Cerrar");
  cerrar.textContent = "✕";
  cab.appendChild(cerrar);
  caja.appendChild(cab);
  const cuerpo = document.createElement("div");
  cuerpo.className = "modal-cuerpo";
  const ayuda = document.createElement("p");
  ayuda.className = "modal-acordado-ayuda";
  ayuda.textContent = "Revisa el texto. Puedes retocarlo antes de confirmar. Al guardar, el artículo pasa a ACORDADO.";
  cuerpo.appendChild(ayuda);
  const ta = document.createElement("textarea");
  ta.className = "modal-acordado-textarea";
  ta.value = textoInicial || "";
  ta.rows = 14;
  ta.spellcheck = true;
  ta.lang = "es";
  cuerpo.appendChild(ta);
  const pie = document.createElement("div");
  pie.className = "modal-acordado-pie";
  const btnCancelar = document.createElement("button");
  btnCancelar.type = "button";
  btnCancelar.className = "btn-secundario";
  btnCancelar.textContent = "Cancelar";
  pie.appendChild(btnCancelar);
  const btnGuardar = document.createElement("button");
  btnGuardar.type = "button";
  btnGuardar.className = "btn-primario";
  btnGuardar.textContent = "✔ Guardar acuerdo";
  btnGuardar.disabled = !ta.value.trim();
  ta.addEventListener("input", () => {
    btnGuardar.disabled = !ta.value.trim();
  });
  pie.appendChild(btnGuardar);
  cuerpo.appendChild(pie);
  caja.appendChild(cuerpo);
  overlay.appendChild(caja);
  document.body.appendChild(overlay);
  const cerrarModal = () => {
    document.removeEventListener("keydown", onKey);
    overlay.remove();
  };
  const onKey = (e) => {
    if (e.key === "Escape") cerrarModal();
  };
  document.addEventListener("keydown", onKey);
  cerrar.addEventListener("click", cerrarModal);
  btnCancelar.addEventListener("click", cerrarModal);
  overlay.addEventListener("click", (e) => {
    if (e.target === overlay) cerrarModal();
  });
  btnGuardar.addEventListener("click", () => {
    const texto = ta.value.trim();
    if (!texto) return;
    art.texto_acordado = texto;
    art.acuerdo = true;
    persistirArticulo(art);
    renderLista();
    renderDetalle(art);
    cerrarModal();
  });
  ta.focus();
  ta.setSelectionRange(ta.value.length, ta.value.length);
}
// ============================================================
//  Extras: exportar pendientes a PDF + copia portátil (backup)
// ============================================================
function _esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}
function _nl2br(s) {
  return _esc(s).replace(/\r?\n/g, "<br>");
}
function exportarPendientesPDF() {
  const pendientes = ALL_ARTICLES.filter((a) => estadoDe(a) !== "ACORDADO");
  if (pendientes.length === 0) {
    alert("No hay artículos pendientes: todo está acordado.");
    return;
  }
  const porEstado = { PENDIENTE: 0, PROPUESTO: 0, RESPONDIDO: 0 };
  pendientes.forEach((a) => { porEstado[estadoDe(a)] = (porEstado[estadoDe(a)] || 0) + 1; });
  const fecha = new Date().toLocaleString("es-ES");
  const filas = pendientes.map((art) => {
    const estado = estadoDe(art);
    const ronda = rondaActiva(art);
    const propuesta = ronda && ronda.propuesta_comite ? ronda.propuesta_comite : "";
    const respuesta = ronda && ronda.texto_empresa ? ronda.texto_empresa : "";
    const prioridad = art.prioridad || "MEDIA";
    return (
      '<section class="art">' +
        '<h2>' +
          (art.tipo === "anexo" ? "Anexo " : "Artículo ") + _esc(art.numero_original) +
          " — " + _esc(tituloVisible(art)) +
        '</h2>' +
        '<p class="meta"><strong>Estado:</strong> ' + _esc(estado) +
          ' · <strong>Prioridad:</strong> ' + _esc(prioridad) +
          ' · <strong>Rondas:</strong> ' + (art.rondas ? art.rondas.length : 0) +
        '</p>' +
        (propuesta
          ? '<p class="lbl">Propuesta de la RLPT:</p><div class="box">' + _nl2br(propuesta) + '</div>'
          : '<p class="lbl">Propuesta de la RLPT: <em>(sin propuesta todavía)</em></p>') +
        (respuesta
          ? '<p class="lbl">Respuesta de la empresa:</p><div class="box emp">' + _nl2br(respuesta) + '</div>'
          : '') +
        (art.notas_internas
          ? '<p class="lbl">Notas internas:</p><div class="box nota">' + _nl2br(art.notas_internas) + '</div>'
          : '') +
      '</section>'
    );
  }).join("");
  const html =
    '<!doctype html><html lang="es"><head><meta charset="utf-8">' +
    '<title>Pendientes — Negociación Cardtronics</title>' +
    '<style>' +
    '@page{size:A4;margin:18mm 16mm}' +
    'body{font-family:Arial,Helvetica,sans-serif;font-size:11pt;color:#111;line-height:1.35}' +
    'h1{font-size:16pt;margin:0 0 4px}' +
    '.sub{font-size:9pt;color:#555;margin:0 0 14px;border-bottom:1px solid #ccc;padding-bottom:8px}' +
    '.resumen{display:flex;gap:16px;font-size:9.5pt;margin-bottom:14px}' +
    '.resumen span{padding:2px 8px;border:1px solid #ddd;border-radius:4px}' +
    '.art{page-break-inside:avoid;margin-bottom:14px;border-bottom:1px dashed #bbb;padding-bottom:10px}' +
    '.art h2{font-size:12pt;margin:0 0 4px;color:#1a3a6c}' +
    '.meta{font-size:9pt;color:#444;margin:0 0 6px}' +
    '.lbl{font-size:9.5pt;font-weight:bold;margin:6px 0 2px}' +
    '.box{background:#f5f7fa;border-left:3px solid #888;padding:6px 8px;font-size:10pt}' +
    '.box.emp{background:#fff4e6;border-left-color:#c07000}' +
    '.box.nota{background:#f0f7f0;border-left-color:#3a7a3a;font-style:italic}' +
    '@media print{.no-print{display:none}}' +
    '</style></head><body>' +
    '<h1>Negociación II Convenio Cardtronics — Pendientes</h1>' +
    '<p class="sub">Generado: ' + _esc(fecha) + ' · Total pendientes: ' + pendientes.length + '</p>' +
    '<div class="resumen">' +
      '<span>PENDIENTE: ' + porEstado.PENDIENTE + '</span>' +
      '<span>PROPUESTO: ' + porEstado.PROPUESTO + '</span>' +
      '<span>RESPONDIDO: ' + porEstado.RESPONDIDO + '</span>' +
    '</div>' +
    '<p class="no-print" style="font-size:9pt;color:#666">Si no se abre el diálogo de impresión, pulsa Ctrl+P (o ⌘+P) y elige "Guardar como PDF".</p>' +
    filas +
    '<script>window.addEventListener("load",function(){setTimeout(function(){window.print()},300)})<\/script>' +
    '</body></html>';
  const w = window.open("", "_blank");
  if (!w) { alert("El navegador bloqueó la ventana. Permite las ventanas emergentes para esta página."); return; }
  w.document.open();
  w.document.write(html);
  w.document.close();
}
function exportarCopia() {
  const mapa = cargarDeStorage();
  const total = Object.keys(mapa).length;
  if (total === 0) {
    alert("Aún no hay datos que exportar. Trabaja un poco en la app y vuelve a intentarlo.");
    return;
  }
  const _nuevos = cargarNuevosDeStorage();
  const payload = {
    _meta: {
      app: "comite-cardtronics-negociacion",
      version: 1,
      exportado: new Date().toISOString(),
      articulos: total,
      nuevos: Array.isArray(_nuevos) ? _nuevos.length : 0
    },
    datos: mapa,
    nuevos: Array.isArray(_nuevos) ? _nuevos : []
  };
  const ahora = new Date();
  const pad = (n) => String(n).padStart(2, "0");
  const nombre = "cardtronics-copia-" +
    ahora.getFullYear() + pad(ahora.getMonth() + 1) + pad(ahora.getDate()) + "-" +
    pad(ahora.getHours()) + pad(ahora.getMinutes()) + pad(ahora.getSeconds()) + ".json";
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = nombre;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
function importarCopia(file) {
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    let obj;
    try {
      obj = JSON.parse(reader.result);
    } catch (e) {
      alert("El fichero no es un JSON válido.");
      return;
    }
    const datos = obj && obj.datos ? obj.datos : obj;
    if (!datos || typeof datos !== "object" || Array.isArray(datos)) {
      alert("El fichero no tiene el formato esperado.");
      return;
    }
    const nuevosCopia = Array.isArray(obj && obj.nuevos) ? obj.nuevos : null;
    const n = Object.keys(datos).length;
    const nNuevos = nuevosCopia ? nuevosCopia.length : 0;
    let msg = "Se van a restaurar " + n + " artículos editados";
    if (nNuevos > 0) msg += " y " + nNuevos + " artículos nuevos";
    msg += " desde el fichero.\n";
    msg += "Esto REEMPLAZA los datos actuales del navegador.\n\n¿Continuar?";
    const ok = confirm(msg);
    if (!ok) return;
    if (guardarEnStorage(datos)) {
      if (Array.isArray(nuevosCopia)) {
        guardarNuevosEnStorage(nuevosCopia);
      }
      alert("Copia restaurada. La página se recargará.");
      location.reload();
    } else {
      alert("No se pudo guardar la copia en el navegador (¿cuota llena?).");
    }
  };
  reader.readAsText(file);
}
function initModalNuevoAnexo() {
  const btn = document.getElementById("btn-nuevo-anexo");
  const modal = document.getElementById("modal-nuevo-anexo");
  if (!btn || !modal) return;
  const inpNumero = document.getElementById("modal-nuevo-anexo-numero");
  const inpTitulo = document.getElementById("modal-nuevo-anexo-titulo-input");
  const divError  = document.getElementById("modal-nuevo-anexo-error");
  const btnCerrar = document.getElementById("modal-nuevo-anexo-cancelar");
  const btnAceptar = document.getElementById("modal-nuevo-anexo-aceptar");
  const cerrar = () => {
    modal.hidden = true;
    if (divError) { divError.hidden = true; divError.textContent = ""; }
  };
  const mostrarError = (msg) => {
    if (divError) { divError.textContent = msg; divError.hidden = false; }
  };
  const abrir = () => {
    inpNumero.value = "";
    inpTitulo.value = "";
    if (divError) { divError.hidden = true; divError.textContent = ""; }
    modal.hidden = false;
    setTimeout(() => inpNumero.focus(), 50);
  };
  btn.addEventListener("click", abrir);
  if (btnCerrar) btnCerrar.addEventListener("click", cerrar);
  modal.addEventListener("click", (ev) => {
    if (ev.target && ev.target.dataset && ev.target.dataset.modalNuevoAnexoCerrar) cerrar();
  });
  const onKey = (ev) => {
    if (ev.key === "Enter" && !ev.shiftKey) {
      ev.preventDefault();
      if (btnAceptar) btnAceptar.click();
    }
  };
  inpNumero.addEventListener("keydown", onKey);
  inpTitulo.addEventListener("keydown", onKey);
  btnAceptar.addEventListener("click", () => {
    const numCrudo = (inpNumero.value || "").trim();
    if (!numCrudo) { mostrarError("El número del anexo no puede estar vacío."); inpNumero.focus(); return; }
    const numLimpio = numCrudo.toUpperCase().replace(/^ANEXO\s+/, "");
    if (!numLimpio) { mostrarError("Número inválido."); inpNumero.focus(); return; }
    const id = "anexo-" + numLimpio.toLowerCase().replace(/[^a-z0-9]/g, "");
    if (ALL_ARTICLES.some((a) => a.id === id)) {
      mostrarError("Ya existe un anexo con id " + id + ". Usa otro número.");
      inpNumero.focus();
      return;
    }
    const tituloLimpio = (inpTitulo.value || "").trim();
    if (!tituloLimpio) { mostrarError("El título no puede estar vacío."); inpTitulo.focus(); return; }
    const nuevo = {
      id: id,
      tipo: "anexo",
      numero_original: "ANEXO " + numLimpio,
      titulo: tituloLimpio,
      texto_boe: "",
      prioridad: "MEDIA",
    };
    const lista = cargarNuevosDeStorage();
    lista.push(nuevo);
    if (!guardarNuevosEnStorage(lista)) {
      mostrarError("No se pudo guardar el anexo (¿cuota de almacenamiento llena?).");
      return;
    }
    insertarNuevoEnALL(nuevo);
    cerrar();
    renderLista();
    seleccionarArticulo(id);
    const status = document.getElementById("status-info");
    if (status) status.textContent = ALL_ARTICLES.length + " artículos cargados";
  });
}
function initModalPortada() {
  const btn = document.getElementById("btn-portada");
  const modal = document.getElementById("modal-portada");
  if (!btn || !modal) return;
  const inpTitulo = document.getElementById("modal-portada-titulo-input");
  const inpEmpresa = document.getElementById("modal-portada-empresa-input");
  const inpSubtitulo = document.getElementById("modal-portada-subtitulo-input");
  const btnCerrar = document.getElementById("modal-portada-cancelar");
  const btnAceptar = document.getElementById("modal-portada-aceptar");
  const CLAVES = {
    titulo: "cardtronics_portada_titulo",
    empresa: "cardtronics_portada_empresa",
    subtitulo: "cardtronics_portada_subtitulo",
  };
  const leer = (k) => {
    try { const v = localStorage.getItem(k); return v === null ? "" : v; }
    catch (_) { return ""; }
  };
  const escribir = (k, v) => {
    try {
      if (v === null || v === undefined || String(v).trim() === "") localStorage.removeItem(k);
      else localStorage.setItem(k, String(v));
    } catch (_) {}
  };
  const cerrar = () => { modal.hidden = true; };
  const abrir = () => {
    inpTitulo.value = leer(CLAVES.titulo);
    inpEmpresa.value = leer(CLAVES.empresa);
    inpSubtitulo.value = leer(CLAVES.subtitulo);
    modal.hidden = false;
    setTimeout(() => inpTitulo.focus(), 50);
  };
  btn.addEventListener("click", abrir);
  if (btnCerrar) btnCerrar.addEventListener("click", cerrar);
  modal.addEventListener("click", (ev) => {
    if (ev.target && ev.target.dataset && ev.target.dataset.modalPortadaCerrar) cerrar();
  });
  document.addEventListener("keydown", (ev) => {
    if (ev.key === "Escape" && !modal.hidden) cerrar();
  });
  const onKey = (ev) => {
    if (ev.key === "Enter" && !ev.shiftKey) {
      ev.preventDefault();
      if (btnAceptar) btnAceptar.click();
    }
  };
  inpTitulo.addEventListener("keydown", onKey);
  inpEmpresa.addEventListener("keydown", onKey);
  inpSubtitulo.addEventListener("keydown", onKey);
  btnAceptar.addEventListener("click", () => {
    escribir(CLAVES.titulo, inpTitulo.value);
    escribir(CLAVES.empresa, inpEmpresa.value);
    escribir(CLAVES.subtitulo, inpSubtitulo.value);
    cerrar();
  });
}
(function engancharExtras() {
  function init() {
    const btnExp = document.getElementById("btn-copia-export");
    const btnImp = document.getElementById("btn-copia-import");
    const inputImp = document.getElementById("copia-file-input");
    if (btnExp) btnExp.addEventListener("click", exportarCopia);
    if (btnImp && inputImp) {
      btnImp.addEventListener("click", () => inputImp.click());
      inputImp.addEventListener("change", (e) => {
        const f = e.target.files && e.target.files[0];
        importarCopia(f);
        e.target.value = "";
      });
    }
    initModalNuevoAnexo();
    initModalPortada();
  }
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
