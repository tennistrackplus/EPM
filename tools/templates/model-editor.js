/**
 * model-editor.js — une el editor de modelos semánticos del add-in (modelo.html, vista #view-modelo y
 * semantic_model.js SIN CAMBIOS) con el generador de informes de Planning.
 * (Generado por tools/sync-addin.py desde tools/templates/.)
 *
 * En Excel los modelos viven en el libro; aquí son los modelos del INFORME (tabla INFORMES_MODELOS).
 * El anfitrión (frameElement.__dracoHost, ver PLANNING/js/informes-modelo-editor.js) da:
 *     host.state                   -> { taskpaneSettings }  (almacén de host-bridge: el «libro» de este editor)
 *     host.models                  -> [{ name, model }]     modelos del informe al abrir
 *     host.select / host.action    -> modelo a mostrar / "new" | "open" (pulsa ese botón al arrancar)
 *     host.onSave(name, model)     -> guarda el modelo en el informe (crear o actualizar)
 *     host.onDelete(name)          -> lo quita del informe
 *
 *   1) Antes de que arranque semantic_model.js (Office.onReady espera a __wteSignalModelsReady) se cargan
 *      los modelos del informe en SemanticModelStore, como si vinieran del libro.
 *   2) Desde ese momento, cada SemanticModelStore.saveModel / deleteModel (botón Guardar, Abrir LookML, nuevo
 *      modelo, eliminar...) se guarda también en el informe. Solo si el modelo ha cambiado de verdad.
 */
(function () {
    function host() { return window.frameElement && window.frameElement.__dracoHost; }
    const persisted = {};   // nombre -> JSON guardado en el informe

    function toast(msg, kind) {
        try { if (typeof showToast === "function") return showToast(msg, kind === "error" ? "error" : "success", 6000); } catch (e) { /* sin toast */ }
        console[kind === "error" ? "error" : "log"](msg);
    }

    function wrapStore() {
        const S = window.SemanticModelStore;
        if (!S || S.__dracoWrapped) return;
        const origSave = S.saveModel.bind(S);
        const origDelete = S.deleteModel ? S.deleteModel.bind(S) : null;
        S.saveModel = async function (name, model) {
            const r = await origSave(name, model);
            const h = host(), txt = JSON.stringify(model || {});
            if (h && typeof h.onSave === "function" && persisted[name] !== txt) {
                try {
                    await h.onSave(name, model);
                    persisted[name] = txt;
                } catch (err) {
                    toast("No se pudo guardar el modelo «" + name + "» en el informe: " + ((err && err.message) || err), "error");
                }
            }
            return r;
        };
        if (origDelete) {
            S.deleteModel = async function (name) {
                const r = await origDelete(name);
                const h = host();
                if (h && typeof h.onDelete === "function" && Object.prototype.hasOwnProperty.call(persisted, name)) {
                    try {
                        await h.onDelete(name);
                        delete persisted[name];
                    } catch (err) {
                        toast("No se pudo quitar el modelo «" + name + "» del informe: " + ((err && err.message) || err), "error");
                    }
                }
                return r;
            };
        }
        S.__dracoWrapped = true;
    }

    async function bootstrap() {
        const h = host();
        try {
            const S = window.SemanticModelStore;
            if (h && S) {
                for (const m of (h.models || [])) {
                    if (!m || !m.name || !m.model) continue;
                    await S.saveModel(m.name, m.model);
                    persisted[m.name] = JSON.stringify(m.model);
                }
                if (h.select && S.setActiveModelName) await S.setActiveModelName(h.select);
            }
        } catch (err) {
            console.error("model-editor: no se pudieron cargar los modelos del informe:", err);
        } finally {
            wrapStore();
            if (window.__wteSignalModelsReady) window.__wteSignalModelsReady();
        }
        // Acción inicial (cuando semantic_model.js ya ha pintado): nuevo modelo o abrir LookML/YAML/Git
        if (h && h.action) {
            await (window.__wteModelsReadyPromise || Promise.resolve());
            setTimeout(() => {
                const id = h.action === "new" ? "btnNewModel" : h.action === "open" ? "btnOpenLkmlModel" : "";
                const b = id && document.getElementById(id);
                if (b) b.click();
            }, 400);
        }
    }

    if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", bootstrap); else bootstrap();
})();
