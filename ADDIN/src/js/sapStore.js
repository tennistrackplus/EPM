/**
 * ============================================================
 * EPM ADD-IN — ALMACÉN DE MODELOS E INFORMES SAP
 * ============================================================
 * Separado por completo de SemanticModelStore / ReportStore (BigQuery,
 * Databricks, Snowflake): usa SUS PROPIAS claves en
 * Office.context.document.settings, así que nada de lo que se guarde aquí
 * aparece ni se interpreta en los modelos semánticos ni en los informes
 * del resto del add-in.
 *
 *   draco_sap_models  : { [nombre]: modelo SAP (ver S4.readQueryModel) }
 *   draco_sap_reports : { [id]: informe SAP }
 *
 * Informe SAP:
 *   { id, modelName, connectionId, query, cube, layout,
 *     variables: [...]   <- COPIA CONGELADA de los valores por defecto al
 *                           crear el informe; no se editan (por ahora)
 *     mdx, sheet, createdAt, refreshedAt }
 */
(function () {

    const MODELS_KEY = "draco_sap_models";
    const REPORTS_KEY = "draco_sap_reports";

    function read(key) {
        try {
            const raw = Office.context.document.settings.get(key);
            const obj = raw ? JSON.parse(raw) : {};
            return (obj && typeof obj === "object") ? obj : {};
        } catch (e) {
            console.error("[Draco SAP] JSON de " + key + " no válido, se ignora.", e);
            return {};
        }
    }

    function save() {
        return new Promise((resolve, reject) => {
            Office.context.document.settings.saveAsync(r => {
                if (r.status === Office.AsyncResultStatus.Failed) reject(r.error); else resolve();
            });
        });
    }

    async function write(key, obj) {
        Office.context.document.settings.set(key, JSON.stringify(obj));
        await save();
    }

    function deepCopy(o) { return JSON.parse(JSON.stringify(o)); }

    const SapStore = {
        // ---------- modelos ----------
        listModelNames() { return Object.keys(read(MODELS_KEY)).sort(); },
        getModel(name) { const m = read(MODELS_KEY)[name]; return m ? deepCopy(m) : null; },
        async saveModel(name, model) {
            const all = read(MODELS_KEY);
            all[name] = model;
            await write(MODELS_KEY, all);
        },
        async deleteModel(name) {
            const all = read(MODELS_KEY);
            delete all[name];
            await write(MODELS_KEY, all);
        },

        // ---------- informes ----------
        listReports() {
            const all = read(REPORTS_KEY);
            return Object.keys(all).map(k => all[k]).sort((a, b) => String(a.createdAt).localeCompare(String(b.createdAt)));
        },
        getReport(id) { const r = read(REPORTS_KEY)[id]; return r ? deepCopy(r) : null; },
        async saveReport(report) {
            const all = read(REPORTS_KEY);
            all[report.id] = report;
            await write(REPORTS_KEY, all);
        },
        async deleteReport(id) {
            const all = read(REPORTS_KEY);
            delete all[id];
            await write(REPORTS_KEY, all);
        },
        newReportId() {
            return "sap_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 7);
        }
    };

    window.SapStore = SapStore;
})();
