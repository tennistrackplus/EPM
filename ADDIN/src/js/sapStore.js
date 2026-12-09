/**
 * ============================================================
 * EPM ADD-IN — VARIABLES SAP CONGELADAS POR INFORME
 * ============================================================
 * Un informe sobre un modelo semántico de SAP (ver js/s4.js) ejecuta su MDX
 * con los valores de las variables de la query. La primera vez que se
 * actualiza, se copian los valores por defecto del modelo y se guardan aquí,
 * CONGELADOS: los siguientes refrescos usan siempre esa copia (por ahora no
 * se pueden editar).
 *
 * Clave propia en Office.context.document.settings, aparte de ReportStore y
 * SemanticModelStore: no toca nada de BigQuery/Databricks/Snowflake.
 *   draco_sap_report_vars : { [reportId]: { modelName, variables, frozenAt } }
 */
(function () {

    const KEY = "draco_sap_report_vars";

    function read() {
        try {
            const raw = Office.context.document.settings.get(KEY);
            const obj = raw ? JSON.parse(raw) : {};
            return (obj && typeof obj === "object") ? obj : {};
        } catch (e) {
            console.error("[Draco SAP] JSON de " + KEY + " no válido, se ignora.", e);
            return {};
        }
    }

    function write(obj) {
        Office.context.document.settings.set(KEY, JSON.stringify(obj));
        return new Promise((resolve, reject) => {
            Office.context.document.settings.saveAsync(r => {
                if (r.status === Office.AsyncResultStatus.Failed) reject(r.error); else resolve();
            });
        });
    }

    window.SapStore = {
        getReportVars(reportId) {
            const e = read()[String(reportId)];
            return e ? JSON.parse(JSON.stringify(e)) : null;
        },
        async saveReportVars(reportId, entry) {
            const all = read();
            all[String(reportId)] = entry;
            await write(all);
        },
        async deleteReportVars(reportId) {
            const all = read();
            delete all[String(reportId)];
            await write(all);
        }
    };
})();
