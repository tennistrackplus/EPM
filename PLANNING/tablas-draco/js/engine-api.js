/**
 * engine-api.js — API propia de Tablas Draco sobre el motor del addin (commands.js).
 * (Generado por tools/sync-addin.py desde tools/templates/; se carga DESPUÉS de commands.js.)
 *
 *   generateSql(reportId)  -> { sql, fixed, mode } Construye el SQL del informe SIN ejecutarlo (JS puro del addin:
 *                                              buildSQL / buildSQLFixed / buildSQLHybrid según el modo).
 *   refresh(reportId, sql) -> pinta el informe en la hoja. Con `sql` NO se vuelve a construir: ejecuta ese SQL
 *                             (parches "con SQL guardado" de tools/sync-addin.py) y pinta el resultado.
 *   planAxes[reportId]     -> árbol padre-hijos de las filas y columnas pintadas de un informe de planificación.
 *   usedRange()            -> { r1,c1,r2,c2 } de lo pintado en la hoja principal (o null).
 *
 * Todas usan funciones globales de commands.js (getEditReportGrid, loadReportDefinition, buildSQL...).
 */
(function () {
    // Sin indicador flotante (usa formas de Excel): el anfitrión ya muestra su propio "Actualizando…".
    window.BusyIndicator = window.BusyIndicator || { show: async () => {}, update: async () => {}, hide: async () => {} };

    const API = window.DracoEngineApi = {
        storedSql: null,        // lo lee commands.js (parches): si hay SQL guardado no se vuelve a generar

        activeReportId() { return activeReportIdOrNull(); },

        /**
         * PLANIFICACIÓN: árbol de cada eje, para repartir un total o un nodo entre sus hijos. Lo llena el pintado
         * (parche de jsonTo3MatricesCore) en los ejes dinámicos; en estáticos e híbridos no hay árbol.
         *   planAxes[reportId] = { rows: eje, cols: eje, add: [¿la medida k se suma?] }
         *   eje = { off, key: [identidad de la línea], par: [índice del padre o -1], leaf: [1 = detalle], col: [1 = contraído], m: [medida] }
         * Padre de una línea = la más concreta de las que tienen sus mismos valores y alguno menos. Sin valor: 'TOTAL', o
         * NULL en un nivel de jerarquía (nodo). Los NULL de un campo normal son un miembro más.
         */
        planAxes: {},

        axisTree(a, reportId) {
            const n = a.count, F = a.plan.fieldsReal, FL = a.plan.flagsReal, CO = a.plan.companionReal || [];
            const up = (v) => String(v === null || v === undefined ? "" : v).trim().toUpperCase();
            const hier = [];
            for (let i = 1; i <= n; i++) {
                const same = (k) => k >= 1 && k <= n && up(F[k].dim) === up(F[i].dim);
                hier[i] = !!F[i].jerarquia || !!CO[i] || Number(FL[i]) > 1 || (same(i + 1) && Number(FL[i + 1]) === Number(FL[i]) + 1);
            }
            // posición de la clave de cada dimensión con jerarquía (si está en el eje): una línea sin ella no es detalle
            const keyPos = {};
            for (let i = 1; i <= n; i++) {
                if (!hier[i]) continue;
                const f = dracoModelDimField(reportId, F[i].dim), k = f && (f.attributes || []).find(x => x.isKey);
                if (k && up(k.name) === up(F[i].attr)) keyPos[up(F[i].dim)] = i;
            }
            const N = a.V.reduce((m, V) => Math.max(m, Number(V[0]) || 0), 0);
            const vals = new Array(N).fill(null), bad = new Array(N).fill(false);
            a.V.forEach(V => {
                const row = [], byDim = {};
                for (let i = 1; i <= n; i++) {
                    const s = String(V[i]), isNull = s.toLowerCase().indexOf("null") === 0, tot = up(s) === "TOTAL";
                    row.push(tot || (isNull && hier[i]) ? null : (isNull ? "\u0000" : s));
                    if (hier[i]) { const d = byDim[up(F[i].dim)] || (byDim[up(F[i].dim)] = { any: false }); if (!isNull && !tot) d.any = true; }
                    if (tot) bad[Number(V[0]) - 1] = true;
                }
                // jerarquía sin ningún nivel (total de la jerarquía o miembro sin asignar): no se sabe cuál, no se enlaza
                Object.keys(byDim).forEach(d => {
                    const j = Number(V[0]) - 1;
                    if (!byDim[d].any) { bad[j] = true; for (let i = 1; i <= n; i++) if (hier[i] && up(F[i].dim) === d && row[i - 1] === null) row[i - 1] = "\u0001"; }
                    else if (keyPos[d] && row[keyPos[d] - 1] === null) bad[j] = true;
                });
                vals[Number(V[0]) - 1] = row;
            });
            // qué posiciones tienen valor en cada línea: pocas combinaciones distintas, así que se busca por combinación
            const mask = vals.map(v => v ? v.map(x => x === null ? "0" : "1").join("") : "");
            const pats = Array.from(new Set(mask)).filter(Boolean).map(m => ({ m, n: (m.match(/1/g) || []).length })).sort((x, y) => y.n - x.n);
            const keyOf = (v, m) => m + "|" + v.map((x, i) => m[i] === "1" ? x : "").join("\u0002");
            const idx = new Map();
            vals.forEach((v, i) => { if (v) idx.set(keyOf(v, mask[i]), i); });
            const par = vals.map((v, i) => {
                if (!v) return -1;
                for (const p of pats) {
                    if (p.m === mask[i]) continue;
                    let sub = true;
                    for (let k = 0; k < p.m.length; k++) if (p.m[k] === "1" && mask[i][k] !== "1") { sub = false; break; }
                    if (!sub) continue;
                    const j = idx.get(keyOf(v, p.m));
                    if (j !== undefined && j !== i) return j;
                }
                return -1;
            });
            const kids = new Array(N).fill(0); par.forEach(p => { if (p >= 0) kids[p]++; });
            const coll = new Array(N).fill(0); (a.ind || []).forEach(x => { if (x.collapsed) coll[x.newId - 1] = 1; });
            // con varias medidas en el eje, cada línea se repite una vez por medida
            const out = { off: a.off, key: [], par: [], leaf: [], col: [], m: [] };
            for (let i = 0; i < N; i++) for (let k = 0; k < a.mc; k++) {
                out.key.push((vals[i] || []).map(x => x === null ? "\u0003" : x).join("\u0002") + "\u0002#" + k);
                out.par.push(par[i] < 0 ? -1 : par[i] * a.mc + k);
                out.leaf.push(vals[i] && !kids[i] && !coll[i] && !bad[i] ? 1 : 0);
                out.col.push(coll[i]); out.m.push(k);
            }
            return out;
        },

        async recordPlanAxes(reportId, a) {
            delete API.planAxes[reportId];
            try {
                const rep = window.ReportStore && window.ReportStore.getReport(reportId);
                const opt = (rep && rep.design && rep.design.fieldOptions) || {};
                const grid = await window.SemanticModelStore.getModelGrid("MODEL_MEASURES", (rep && rep.semanticModelName) || undefined);
                // solo se puede repartir lo que se suma: ni medias, ni máximos, ni medidas calculadas
                const add = (ReportState.Measures || []).map(m => {
                    const R = buscarMedida(grid, m.Name); if (!R || dracoMeasureDef(grid, R)) return 0;
                    const z = ["columns", "rows", "filters"].map(x => opt[x + "|MEASURE|" + m.Name]).find(Boolean) || {};
                    return /^\s*SUM\s*\(/i.test(dracoMeasureAggSQL(grid, m.Name, m.Aggregation || z.aggregation || "")) ? 1 : 0;
                });
                API.planAxes[reportId] = { rows: API.axisTree(a.rows, reportId), cols: API.axisTree(a.cols, reportId), add };
            } catch (e) { console.warn("[Draco] No se pudo preparar el reparto de la planificación:", e); }
        },

        /** Modo del informe (mismo criterio que actualizarUnInforme(), ver dracoReportMode en commands.js):
         *  "fixed" (los dos ejes Estáticos), "hybrid" (uno) o "dynamic" (ninguno). */
        async mode(reportId) {
            return await Excel.run(async (context) => dracoReportMode(await getEditReportGrid(context, reportId)));
        },

        async isFixed(reportId) { return (await API.mode(reportId)) === "fixed"; },

        async generateSql(reportId) {
            reportId = activeReportIdOrNull();       // ver refresh()
            const mode = await API.mode(reportId);
            let sql = null;
            await Excel.run(async (context) => {
                const editReportGrid = await getEditReportGrid(context, reportId);
                const relGrid = await window.SemanticModelStore.getModelGrid("MODEL_RELATIONSHIP");
                const measuresGrid = await window.SemanticModelStore.getModelGrid("MODEL_MEASURES");
                const atributesGrid = await window.SemanticModelStore.getModelGrid("MODEL_ATRIBUTES");
                if (mode === "fixed" || mode === "hybrid") {
                    const resultSheetName = resultSheetNameFromGrid(editReportGrid, reportId);
                    await ensureDracoResultSheetExists(context, resultSheetName);
                    const csvGrid = await getFormulaGrid(context, resultSheetName);
                    loadReportDefinition(editReportGrid, reportId);
                    if (mode === "fixed") {
                        sql = await buildSQLFixed(context, editReportGrid, relGrid, measuresGrid, atributesGrid, csvGrid);
                    } else {
                        const built = await buildSQLHybrid(context, editReportGrid, relGrid, measuresGrid, atributesGrid, csvGrid, reportId);
                        sql = built.sql;
                    }
                } else {
                    loadReportDefinition(editReportGrid, reportId);
                    applyFilterMeasuresToDynamicReport();
                    const subtotalsOnTop = String(cellValue(editReportGrid, 4, 4)).trim().toUpperCase() === "X";
                    sql = buildSQL(relGrid, measuresGrid, atributesGrid, subtotalsOnTop);
                }
            });
            return { sql: typeof sql === "string" ? sql : (sql && sql.text) || "", fixed: mode === "fixed", mode };
        },

        /** Piezas del KPI del informe activo (una medida + filtros), ver buildDracoKpiParts en commands.js. */
        async kpiParts(reportId) {
            reportId = activeReportIdOrNull();
            let parts = null;
            await Excel.run(async (context) => {
                const editReportGrid = await getEditReportGrid(context, reportId);
                const relGrid = await window.SemanticModelStore.getModelGrid("MODEL_RELATIONSHIP");
                const measuresGrid = await window.SemanticModelStore.getModelGrid("MODEL_MEASURES");
                const atributesGrid = await window.SemanticModelStore.getModelGrid("MODEL_ATRIBUTES");
                loadReportDefinition(editReportGrid, reportId);
                applyFilterMeasuresToDynamicReport();
                parts = buildDracoKpiParts(relGrid, measuresGrid, atributesGrid);
            });
            return parts;
        },

        async refresh(reportId, sql) {
            // Una tabla Draco = UN informe: siempre el activo, con el MISMO tipo de id (número) que usa el addin al
            // atender un clic en el +/-. Si aquí se pasara "1" (texto) y allí 1 (número), el estado de jerarquías
            // contraídas se guardaría con claves distintas y el +/- no encontraría sus indicadores.
            reportId = activeReportIdOrNull();
            API.storedSql = sql || null;
            API.planAxes = {};
            try { await actualizarUnInforme(reportId); }
            finally { API.storedSql = null; }
        },

        usedRange() {
            const h = window.frameElement && window.frameElement.__dracoHost;
            if (!h) return null;
            const keys = Object.keys(h.state.cells || {});
            if (!keys.length) return null;
            let r1 = Infinity, c1 = Infinity, r2 = -1, c2 = -1;
            keys.forEach((k) => {
                const o = h.state.cells[k]; if (!o || (o.v === undefined || o.v === "")) return;
                const [r, c] = k.split("_").map(Number);
                if (r < r1) r1 = r; if (c < c1) c1 = c; if (r > r2) r2 = r; if (c > c2) c2 = c;
            });
            return r2 < 0 ? null : { r1, c1, r2, c2 };
        }
    };
})();
