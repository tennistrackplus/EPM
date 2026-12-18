/**
 * modelLink.js — modelos semánticos VINCULADOS a su origen (fase 4)
 * ------------------------------------------------------------------------
 * Un modelo abierto desde un repositorio global queda vinculado:
 *   model.origin = { kind, ref, version, linked, at }
 *     kind "git"           ref { connectionId, path }        version = huella del fichero
 *     kind "dbxMetricView" ref { catalog, schema, view }     version = huella del modelo leído
 *     kind "sap"           ref { connectionId, query, description }  version = huella del modelo leído
 * Los abiertos desde un fichero local no llevan origin.
 *
 * - refreshIfLinked(reportId): en el PRIMER refresco de la sesión de un
 *   informe con modelo vinculado, se vuelve a leer el origen; si su versión
 *   cambió, se reconstruye el modelo y se sustituye en el libro (conservando
 *   su conexión) antes de consultar. Si en el origen falta algún campo que
 *   usan los informes del modelo, no se sustituye y se avisa. Si el origen no
 *   se puede leer, se sigue con el modelo guardado.
 * - Cualquier cambio a mano en el editor de modelos lo desvincula
 *   (semantic_model.js); guardarlo en el origen (Git o su Metric View) lo
 *   vuelve a vincular (lkmlSaveBridge.js / semantic_model.js).
 */
(function () {
    "use strict";

    // FNV-1a de 32 bits: huella corta y estable (no es criptográfica: solo detecta cambios)
    function hash(str) {
        let h = 0x811c9dc5;
        const s = String(str === null || str === undefined ? "" : str);
        for (let i = 0; i < s.length; i++) {
            h ^= s.charCodeAt(i);
            h = Math.imul(h, 0x01000193) >>> 0;
        }
        return ("0000000" + h.toString(16)).slice(-8);
    }

    // Huella del contenido de un modelo (sin lo que no viene del origen)
    function modelHash(model) {
        if (!model) return "";
        const m = Object.assign({}, model);
        delete m.origin; delete m.connection;
        if (m.sap) { m.sap = Object.assign({}, m.sap); delete m.sap.openedAt; }
        return hash(JSON.stringify(m));
    }

    function makeOrigin(kind, ref, version) {
        return { kind, ref, version: version || "", linked: true, at: new Date().toISOString() };
    }

    const checkedThisSession = new Set();   // modelos ya comprobados en esta sesión

    async function readOrigin(origin) {
        const ref = origin.ref || {};
        if (origin.kind === "git") {
            const conn = (typeof Connections !== "undefined") ? Connections.getById(ref.connectionId) : null;
            const repoConfig = conn && window.GitSession ? GitSession.repoConfig(conn) : null;
            if (!repoConfig || typeof GitRepo === "undefined") throw new Error("el repositorio de Git de este modelo no está disponible en este equipo");
            const content = await GitRepo.getFileContent(repoConfig, ref.path);
            const version = hash(content);
            if (version === origin.version) return { version, model: null };
            const isYaml = /\.ya?ml$/i.test(String(ref.path || ""));
            const model = isYaml ? MetricViewImport.parseContent(content) : LkmlImport.parseContent(content);
            delete model.warnings;
            return { version, model };
        }
        if (origin.kind === "dbxMetricView") {
            if (!window.DracoMetricView) throw new Error("el conector de Databricks no está disponible");
            const r = await window.DracoMetricView.readModel(ref.catalog, ref.schema, ref.view);
            return { version: modelHash(r.model), model: r.model };
        }
        if (origin.kind === "sap") {
            if (!window.S4) throw new Error("el conector de SAP no está disponible");
            const model = await window.S4.buildSemanticModel(String(ref.connectionId || ""), String(ref.query || ""), String(ref.description || ""));
            return { version: modelHash(model), model };
        }
        throw new Error("origen desconocido: " + origin.kind);
    }

    /** Antes de consultar: relee el origen del modelo del informe (una vez por sesión). */
    async function refreshIfLinked(reportId) {
        const rs = window.ReportStore, sms = window.SemanticModelStore;
        if (!rs || !sms || reportId === null || reportId === undefined) return;
        const report = rs.getReport(reportId);
        const name = report && report.semanticModelName;
        const model = name ? sms.getModel(name) : null;
        if (!model || !model.origin || !model.origin.linked || checkedThisSession.has(name)) return;
        checkedThisSession.add(name);
        try {
            const r = await readOrigin(model.origin);
            if (r.version === model.origin.version || !r.model) {
                console.log(`[Draco] Modelo vinculado «${name}»: sin cambios en su origen.`);
                return;
            }
            // Campos que usan los informes del modelo y ya no están en el origen
            const missing = [];
            if (window.DracoModelConnectionPanel && window.DracoModelConnectionPanel.missingFieldsFor) {
                rs.listReports().forEach(x => {
                    const full = rs.getReport(x.id);
                    if (!full || full.semanticModelName !== name) return;
                    const miss = window.DracoModelConnectionPanel.missingFieldsFor(full, r.model);
                    if (miss.length) missing.push(`«${full.name}»: ${miss.join(", ")}`);
                });
            }
            if (missing.length) {
                console.warn(`[Draco] El modelo vinculado «${name}» ha cambiado en su origen, pero NO se actualiza: faltan campos que usan sus informes. ${missing.join(" · ")}`);
                return;
            }
            const next = Object.assign({}, r.model, {
                connection: model.connection,
                origin: Object.assign({}, model.origin, { version: r.version, at: new Date().toISOString() })
            });
            await sms.saveModel(name, next);
            console.log(`[Draco] Modelo vinculado «${name}» actualizado desde su origen (${model.origin.kind}).`);
        } catch (e) {
            console.warn(`[Draco] No se pudo releer el origen del modelo «${name}»; se usa el guardado en el libro:`, e);
        }
    }

    /** Vuelve a vincular un modelo con su origen (al guardarlo allí). */
    async function relink(modelName, kind, ref, version) {
        const sms = window.SemanticModelStore;
        const model = sms ? sms.getModel(modelName) : null;
        if (!model) return;
        model.origin = makeOrigin(kind, ref, version);
        await sms.saveModel(modelName, model);
        checkedThisSession.add(modelName);   // recién guardado: no hace falta releerlo en esta sesión
    }

    window.DracoModelLink = { hash, modelHash, makeOrigin, refreshIfLinked, relink };
})();
