/* ============================================================
   ui-modal.js
   Sustituye alert() y confirm() nativos por un modal propio.
   Uso:
     await uiAlert("mensaje");
     const ok = await uiConfirm("¿Seguro?", { titulo: "Confirmar" });
   Ambas devuelven una Promesa. Sin await, el flujo NO se detiene,
   así que conviene usarlas con await (o .then()).
   ============================================================ */
(function () {
  "use strict";
  function obtenerEls() {
    return {
      root: document.getElementById("modal-app"),
      titulo: document.getElementById("modal-app-titulo"),
      mensaje: document.getElementById("modal-app-mensaje"),
      btnAceptar: document.getElementById("modal-app-aceptar"),
      btnCancelar: document.getElementById("modal-app-cancelar"),
      overlay: document.querySelector("#modal-app .modal-app__overlay"),
    };
  }
  let resolverActual = null;
  function cerrar(valor) {
    const els = obtenerEls();
    if (!els.root || els.root.hidden) return;
    els.root.hidden = true;
    document.removeEventListener("keydown", onKey);
    if (typeof resolverActual === "function") {
      const r = resolverActual;
      resolverActual = null;
      r(valor);
    }
  }
  function onKey(ev) {
    if (ev.key === "Escape") {
      ev.preventDefault();
      cerrar(false);
    } else if (ev.key === "Enter") {
      ev.preventDefault();
      cerrar(true);
    }
  }
  function mostrar(opts) {
    return new Promise((resolve) => {
      const els = obtenerEls();
      if (!els.root) {
        // Fallback: si por algún motivo no hay modal en el DOM,
        // no rompemos la app; usamos el nativo como último recurso.
        if (opts.modo === "confirm") resolve(window.confirm(opts.mensaje));
        else { window.alert(opts.mensaje); resolve(true); }
        return;
      }
      // Si ya había uno abierto, lo cerramos sin resolverlo
      if (resolverActual) {
        const r = resolverActual;
        resolverActual = null;
        r(false);
      }
      resolverActual = resolve;
      els.titulo.textContent = opts.titulo || (opts.modo === "confirm" ? "Confirmar" : "Aviso");
      els.mensaje.textContent = opts.mensaje || "";
      if (opts.modo === "confirm") {
        els.btnCancelar.hidden = false;
        els.btnCancelar.textContent = opts.textoCancelar || "Cancelar";
      } else {
        els.btnCancelar.hidden = true;
      }
      els.btnAceptar.textContent = opts.textoAceptar || "Aceptar";
      els.btnAceptar.className = opts.peligro ? "btn-peligro" : "btn-primario";
      // Reemplazamos listeners para no acumular
      const nuevoAceptar = () => cerrar(true);
      const nuevoCancelar = () => cerrar(false);
      const nuevoOverlay = () => cerrar(false);
      els.btnAceptar.onclick = nuevoAceptar;
      els.btnCancelar.onclick = nuevoCancelar;
      if (els.overlay) els.overlay.onclick = nuevoOverlay;
      els.root.hidden = false;
      document.addEventListener("keydown", onKey);
      // Foco al botón principal
      setTimeout(() => { try { els.btnAceptar.focus(); } catch (_) {} }, 0);
    });
  }
  window.uiAlert = function (mensaje, opts) {
    return mostrar(Object.assign({ modo: "alert", mensaje: mensaje }, opts || {}));
  };
  window.uiConfirm = function (mensaje, opts) {
    return mostrar(Object.assign({ modo: "confirm", mensaje: mensaje }, opts || {}));
  };
})();
