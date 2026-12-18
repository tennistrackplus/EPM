/**
 * link-check.js — comprueba los modelos VINCULADOS de un informe de Draco Planning (fase 3)
 * ------------------------------------------------------------------------
 * Página oculta (link-check.html) que ejecuta DracoModelLink.refreshIfLinked del add-in, igual
 * que Excel en el primer refresco de la sesión: relee el origen (Git) de cada modelo vinculado y,
 * si cambió y sus informes tienen todos sus campos, entrega el modelo nuevo al anfitrión.
 * Si faltan campos o el origen no se puede leer, no se cambia nada (aviso en la consola, como Excel).
 *
 * Anfitrión (frameElement.__dracoHost):
 *   models:  [{ name, model, reports: [informe del add-in { name, design, ... }] }]
 *   onSave(name, model) -> Promise     guarda el modelo actualizado
 *   done({ updated: [name] })          al terminar
 * Generado por tools/sync-addin.py.
 */
(function () {
    "use strict";
    const host = window.frameElement && window.frameElement.__dracoHost;
    if (!host) { console.error("link-check: el iframe no tiene anfitrión"); return; }

    const models = {}, reports = {}, updated = [];
    (host.models || []).forEach((m, i) => {
        models[m.name] = JSON.parse(JSON.stringify(m.model));
        // informe propio del modelo (sin campos) para lanzar la comprobación aunque no tenga tablas
        reports["m" + i] = { id: "m" + i, name: m.name, semanticModelName: m.name, design: {} };
        (m.reports || []).forEach((r, j) => {
            const id = "r" + i + "_" + j;
            reports[id] = Object.assign({}, r, { id, semanticModelName: m.name });
        });
    });

    window.SemanticModelStore = {
        getModel(name) { return models[name] || null; },
        async saveModel(name, model) {
            models[name] = model;
            await host.onSave(name, model);
            updated.push(name);
        }
    };
    window.ReportStore = {
        getReport(id) { return reports[id] || null; },
        listReports() { return Object.keys(reports).map(id => ({ id, name: reports[id].name })); }
    };

    (async () => {
        const ids = Object.keys(reports).filter(id => id.charAt(0) === "m");
        for (const id of ids) {
            try { await window.DracoModelLink.refreshIfLinked(id); }
            catch (e) { console.warn("[Draco] link-check:", e); }
        }
        host.done({ updated });
    })();
})();
