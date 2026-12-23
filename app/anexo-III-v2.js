// Modal del Anexo III (Categorías profesionales) — solo lectura.
// Acepta dos formatos:
//   - { fuente, notas, categorias: [ {...}, ... ] }  (propuesta 7ª RLPT)
//   - [ {...}, ... ]                                  (formato antiguo)
(function () {
  "use strict";
  let cacheDatos = null;
  let cargando = false;
  function escaparHtml(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }
  function extraerCategorias(datos) {
    if (Array.isArray(datos)) return datos;
    if (datos && Array.isArray(datos.categorias)) return datos.categorias;
    return null;
  }
  function renderizar(datos) {
    const cont = document.getElementById("anexo-III-contenido");
    if (!cont) return;
    const lista = extraerCategorias(datos);
    if (!lista || lista.length === 0) {
      cont.innerHTML = '<p class="anexo-III-error">El Anexo III está vacío o mal formado.</p>';
      return;
    }
    const partes = [];
    if (datos && typeof datos === "object" && datos.fuente) {
      partes.push('<p class="anexo-III-fuente">Fuente: ' + escaparHtml(datos.fuente) + "</p>");
    }
    for (const cat of lista) {
      const numero = escaparHtml(cat.numero != null ? String(cat.numero).padStart(2, "0") : "");
      const nombre = escaparHtml(cat.categoria || cat.nombre || "");
      const perfil = cat.perfil ? '<p class="anexo-III-perfil"><em>' + escaparHtml(cat.perfil) + "</em></p>" : "";
      const metaBits = [];
      if (cat.formacion)     metaBits.push('<span class="anexo-III-meta-item"><b>Formación:</b> ' + escaparHtml(cat.formacion) + "</span>");
      if (cat.experiencia)   metaBits.push('<span class="anexo-III-meta-item"><b>Experiencia:</b> ' + escaparHtml(cat.experiencia) + "</span>");
      if (cat.nivel)         metaBits.push('<span class="anexo-III-meta-item"><b>Nivel:</b> ' + escaparHtml(cat.nivel) + "</span>");
      const meta = metaBits.length ? '<p class="anexo-III-meta">' + metaBits.join(" | ") + "</p>" : "";
      const frases = Array.isArray(cat.responsabilidades) ? cat.responsabilidades : [];
      const respons = frases.length
        ? '<ul class="anexo-III-lista">' + frases.map(function (f) {
            return "<li>" + escaparHtml(f) + "</li>";
          }).join("") + "</ul>"
        : '<p class="anexo-III-vacio">(sin responsabilidades)</p>';
      partes.push(
        '<section class="anexo-III-categoria">' +
          '<h4 class="anexo-III-cabecera"><span class="anexo-III-num">' + numero + "</span> " + nombre + "</h4>" +
          perfil +
          meta +
          respons +
        "</section>"
      );
    }
    cont.innerHTML = partes.join("");
  }
  function cargarDatos() {
    if (cacheDatos) return Promise.resolve(cacheDatos);
    if (cargando) return Promise.reject(new Error("carga ya en curso"));
    cargando = true;
    return fetch("../data/anexo-III.json", { cache: "no-store" })
      .then(function (r) {
        if (!r.ok) throw new Error("HTTP " + r.status);
        return r.json();
      })
      .then(function (j) {
        cacheDatos = j;
        cargando = false;
        return j;
      })
      .catch(function (e) {
        cargando = false;
        throw e;
      });
  }
  function montar() {
    const btn = document.getElementById("btn-anexo-III");
    const modal = document.getElementById("modal-anexo-III");
    const cont = document.getElementById("anexo-III-contenido");
    const btnCerrar = document.getElementById("modal-anexo-III-cerrar");
    if (!btn || !modal || !cont) return;
    function cerrar() {
      modal.hidden = true;
    }
    function abrir() {
      modal.hidden = false;
      if (cacheDatos) {
        renderizar(cacheDatos);
        return;
      }
      cont.innerHTML = '<p class="anexo-III-cargando">Cargando…</p>';
      cargarDatos()
        .then(function (j) { renderizar(j); })
        .catch(function (e) {
          cont.innerHTML = '<p class="anexo-III-error">No se pudo cargar el Anexo III: ' + escaparHtml(e && e.message ? e.message : String(e)) + "</p>";
        });
    }
    btn.addEventListener("click", abrir);
    if (btnCerrar) btnCerrar.addEventListener("click", cerrar);
    modal.addEventListener("click", function (ev) {
      if (ev.target && ev.target.dataset && ev.target.dataset.modalAnexoiiicerrar) cerrar();
    });
    document.addEventListener("keydown", function (ev) {
      if (ev.key === "Escape" && !modal.hidden) cerrar();
    });
  }
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", montar);
  } else {
    montar();
  }
})();
