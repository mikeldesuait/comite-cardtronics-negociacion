/* adjuntos.js — Almacén de archivos adjuntos en IndexedDB.
   Independiente de localStorage (que sigue gestionando las solicitudes).
   API:
     window.AdjuntosDB.guardar(solicitudId, file) -> Promise<string id>
     window.AdjuntosDB.obtener(id) -> Promise<{id, solicitud_id, nombre, tipo, size, blob}>
     window.AdjuntosDB.borrar(id) -> Promise<void>
     window.AdjuntosDB.listarTodos() -> Promise<Array<...>>
     window.AdjuntosDB.tamanoTotal() -> Promise<number>
     window.AdjuntosDB.limites -> {maxArchivo, maxTotal}
*/
(function () {
  "use strict";
  const DB_NAME = "comite-cardtronics-adjuntos";
  const DB_VERSION = 1;
  const STORE = "adjuntos";
  const LIMITE_ARCHIVO = 5 * 1024 * 1024;    // 5 MB
  const LIMITE_TOTAL   = 50 * 1024 * 1024;   // 50 MB
  let dbPromise = null;
  function abrir() {
    if (dbPromise) return dbPromise;
    dbPromise = new Promise((resolve, reject) => {
      if (!("indexedDB" in window)) {
        reject(new Error("IndexedDB no disponible en este navegador"));
        return;
      }
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = (e) => {
        const db = e.target.result;
        if (!db.objectStoreNames.contains(STORE)) {
          const store = db.createObjectStore(STORE, { keyPath: "id" });
          store.createIndex("solicitud_id", "solicitud_id", { unique: false });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error || new Error("Error abriendo IndexedDB"));
    });
    return dbPromise;
  }
  function tx(modo, fn) {
    return abrir().then((db) => new Promise((resolve, reject) => {
      const t = db.transaction(STORE, modo);
      const store = t.objectStore(STORE);
      let resultado;
      t.oncomplete = () => resolve(resultado);
      t.onerror = () => reject(t.error || new Error("Error en transacción"));
      t.onabort = () => reject(t.error || new Error("Transacción abortada"));
      try {
        resultado = fn(store);
      } catch (e) {
        try { t.abort(); } catch (_) {}
        reject(e);
      }
    }));
  }
  function nuevoId() {
    return "adj-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 8);
  }
  async function tamanoTotal() {
    const todos = await listarTodos();
    return todos.reduce((s, a) => s + (a.size || 0), 0);
  }
  async function guardar(solicitudId, file) {
    if (!file) throw new Error("No hay archivo");
    if (file.size > LIMITE_ARCHIVO) {
      throw new Error("El archivo pesa " + (file.size / 1024 / 1024).toFixed(2) +
        " MB. Máximo permitido: " + (LIMITE_ARCHIVO / 1024 / 1024) + " MB.");
    }
    const total = await tamanoTotal();
    if (total + file.size > LIMITE_TOTAL) {
      throw new Error("Almacén lleno: se superaría el máximo total de " +
        (LIMITE_TOTAL / 1024 / 1024) + " MB. Borra algún adjunto antes.");
    }
    const id = nuevoId();
    const registro = {
      id,
      solicitud_id: solicitudId,
      nombre: file.name || "archivo",
      tipo: file.type || "application/octet-stream",
      size: file.size,
      creado: new Date().toISOString(),
      blob: file,
    };
    await tx("readwrite", (store) => store.add(registro));
    return id;
  }
  function obtener(id) {
    return tx("readonly", (store) => {
      const req = store.get(id);
      req.onsuccess = () => { /* el resultado se recoge abajo */ };
    }).then(() => new Promise((resolve, reject) => {
      abrir().then((db) => {
        const t = db.transaction(STORE, "readonly");
        const req = t.objectStore(STORE).get(id);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => reject(req.error);
      }).catch(reject);
    }));
  }
  function borrar(id) {
    return tx("readwrite", (store) => store.delete(id));
  }
  function listarTodos() {
    return abrir().then((db) => new Promise((resolve, reject) => {
      const t = db.transaction(STORE, "readonly");
      const req = t.objectStore(STORE).getAll();
      req.onsuccess = () => resolve(req.result || []);
      req.onerror = () => reject(req.error);
    }));
  }
  window.AdjuntosDB = {
    guardar,
    obtener,
    borrar,
    listarTodos,
    tamanoTotal,
    limites: { maxArchivo: LIMITE_ARCHIVO, maxTotal: LIMITE_TOTAL },
  };
})();
