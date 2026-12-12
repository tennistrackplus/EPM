/**
 * modelConnectionPanel.js — «Conexión y tablas del modelo» (fase 3)
 * ------------------------------------------------------------------------
 * Ventana superpuesta en el panel (botón 🔌 de la caja «Modelo semántico»):
 *
 * 1. Reconectar: cambia la conexión del modelo. Regla: una conexión por motor
 *    y libro, así que se aplica a TODOS los modelos del libro de ese motor.
 * 2. Sustituir tablas: cambia proyecto/dataset (catálogo/esquema, base de
 *    datos/esquema) de la tabla de hechos y de las tablas de dimensión, en los
 *    mismos modelos. Los informes no cambian: usan nombres de campo.
 *    Antes de guardar se comprueba con la conexión de destino que cada tabla
 *    existe (SELECT * ... LIMIT 0); si falta alguna, no se guarda nada.
 * 3. Mover informes: pasa informes de este modelo a otro (p. ej. un modelo
 *    copia), comprobando antes que el destino tiene todos los campos que usan.
 *
 * Los modelos de SAP llevan su propia conexión y no pasan por aquí.
 */
(function () {
    "use strict";

    const U = v => String(v === null || v === undefined ? "" : v).trim().toUpperCase();
    const esc = v => String(v === null || v === undefined ? "" : v)
        .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
    const sms = () => window.SemanticModelStore;
    const RC = () => window.DracoReportConn;

    function providerOfModel(model) {
        if (model && model.connection) return model.connection.provider;
        const a = Connections.getActive && Connections.getActive();
        return a && a.provider !== "sap" ? a.provider : "";
    }

    // Modelos del libro a los que afecta: los de ese motor (o sin conexión aún)
    function scopeModels(provider, modelName) {
        return sms().listModelNames().filter(n => {
            const m = sms().getModel(n);
            if (!m || m.source === "sap") return false;
            if (n === modelName) return true;
            return m.connection ? m.connection.provider === provider : false;
        });
    }

    // Ubicaciones (proyecto.dataset) que usan las tablas de unos modelos
    function locationsOf(names) {
        const set = new Map();
        const add = (p, d) => { if (p || d) set.set(p + "\u0001" + d, { project: p || "", dataset: d || "" }); };
        names.forEach(n => {
            const m = sms().getModel(n);
            if (!m) return;
            if (m.fact) add(m.fact.project, m.fact.dataset);
            (m.fields || []).forEach(f => { if (f.type === "DIMENSION" && f.relTable) add(f.relProject, f.relDataset); });
        });
        return [...set.values()];
    }

    // Tablas distintas de unos modelos, ya con la sustitución aplicada
    function tablesOf(names, mapLoc) {
        const set = new Map();
        const add = (p, d, t) => {
            if (!t) return;
            const loc = mapLoc(p, d);
            set.set([loc.project, loc.dataset, t].join("."), { project: loc.project, dataset: loc.dataset, table: t });
        };
        names.forEach(n => {
            const m = sms().getModel(n);
            if (!m) return;
            if (m.fact) add(m.fact.project, m.fact.dataset, m.fact.table);
            (m.fields || []).forEach(f => { if (f.type === "DIMENSION" && f.relTable) add(f.relProject, f.relDataset, f.relTable); });
        });
        return [...set.values()];
    }

    // ---------------------------------------------------------------
    // Campos que usa un informe y si existen en otro modelo
    // ---------------------------------------------------------------
    function missingFieldsFor(report, model) {
        const d = report.design || {};
        const items = [...(d.rows || []), ...(d.columns || []), ...(d.filters || [])];
        const missing = [];
        items.forEach(it => {
            const dim = it.dimension || it.dim || "";
            const name = it.name || it.attribute || "";
            if (!name) return;
            if (U(dim) === "MEASURE" || U(dim) === "MEASURES") {
                const ok = (model.fields || []).some(f => f.type === "MEASURE" && U(f.name) === U(name))
                    || Object.keys(model.calcMeasures || {}).some(k => U(k) === U(name));
                if (!ok) missing.push("Medida " + name);
                return;
            }
            const f = (model.fields || []).find(x => x.type === "DIMENSION" && U(x.name) === U(dim));
            if (!f) { missing.push(dim); return; }
            if (U(name) === U(dim)) return;
            const ok = (f.attributes || []).some(a => U(a.name) === U(name))
                || (f.hierarchies || []).some(h => U(h.name) === U(name));
            if (!ok) missing.push(dim + " · " + name);
        });
        return [...new Set(missing)];
    }

    // ---------------------------------------------------------------
    // Ventana
    // ---------------------------------------------------------------
    let overlay = null;

    function close() { if (overlay) { overlay.remove(); overlay = null; } }

    function msg(text, isError) {
        const el = overlay && overlay.querySelector("#mcpMsg");
        if (!el) return;
        el.textContent = text || "";
        el.style.color = isError ? "var(--color-danger, #C50F1F)" : "var(--text-secondary, #555)";
    }

    function open(modelName) {
        close();
        const model = modelName ? sms().getModel(modelName) : null;
        if (!model) { alert("Selecciona antes un modelo semántico."); return; }
        if (model.source === "sap") { alert("Los modelos de SAP llevan su propia conexión (la de su query)."); return; }

        const provider = providerOfModel(model);
        const scope = scopeModels(provider, modelName);
        const conns = (Connections.list() || []).filter(c => c.provider !== "sap" && (!provider || c.provider === provider));
        const current = model.connection
            ? esc(model.connection.label || model.connection.provider) + (model.connection.assumed ? " <span style='color:var(--text-muted,#888)'>(supuesta)</span>" : "")
            : "<span style='color:var(--text-muted,#888)'>sin conexión guardada</span>";
        const currentLocal = model.connection && RC() ? RC().resolve(model.connection) : null;
        const locs = locationsOf(scope);
        const reports = (window.ReportStore ? window.ReportStore.listReports() : []).filter(r => {
            const full = window.ReportStore.getReport(r.id);
            return full && full.semanticModelName === modelName;
        });
        const otherModels = sms().listModelNames().filter(n => n !== modelName && (sms().getModel(n) || {}).source !== "sap");

        overlay = document.createElement("div");
        overlay.style.cssText = "position:fixed;inset:0;z-index:10000;background:rgba(0,0,0,.35);display:flex;align-items:flex-start;justify-content:center;overflow:auto;padding:16px 8px;";
        const box = document.createElement("div");
        box.style.cssText = "background:var(--surface-card,#fff);border-radius:8px;box-shadow:0 8px 28px rgba(0,0,0,.25);width:100%;max-width:420px;font-size:var(--fs-sm,12px);color:var(--text-primary,#1A2233);";
        const section = "padding:12px 14px;border-top:1px solid var(--border-subtle,#E6E6E6);";
        const h = "font-weight:700;margin:0 0 6px;font-size:var(--fs-base,12.5px);";
        const input = "width:100%;box-sizing:border-box;padding:5px 7px;border:1px solid var(--border-default,#CCC);border-radius:4px;font-size:var(--fs-sm,12px);";
        box.innerHTML = `
            <div style="display:flex;justify-content:space-between;align-items:center;padding:12px 14px;">
                <div style="font-weight:700;font-size:var(--fs-md,14px);">🔌 Conexión y tablas · ${esc(modelName)}</div>
                <button type="button" id="mcpClose" style="background:none;border:none;font-size:18px;cursor:pointer;color:var(--text-muted,#888);">&times;</button>
            </div>
            <div style="${section}">
                <div style="${h}">Conexión</div>
                <div style="margin-bottom:6px;">Actual: ${current}${currentLocal ? " · en este equipo: «" + esc(currentLocal.name) + "»" : (model.connection ? " · <b style='color:var(--color-danger,#C50F1F)'>no configurada en este equipo</b>" : "")}</div>
                <select id="mcpConn" style="${input}">
                    ${conns.map(c => `<option value="${esc(c.id)}" ${currentLocal && currentLocal.id === c.id ? "selected" : ""}>${esc(c.name)} · ${esc(RC() ? RC().describe(c) : c.provider)}</option>`).join("") || "<option value=''>No hay conexiones de este motor en este equipo</option>"}
                </select>
                <div style="margin-top:6px;color:var(--text-muted,#888);">Una conexión por motor y libro: se aplica a ${scope.length} modelo(s): ${esc(scope.join(", "))}.</div>
            </div>
            <div style="${section}">
                <div style="${h}">Sustituir tablas</div>
                <div style="margin-bottom:6px;color:var(--text-muted,#888);">Cambia dónde están las tablas (proyecto y dataset, o catálogo y esquema) en esos modelos. Los informes no cambian.</div>
                ${locs.length ? locs.map((l, i) => `
                    <div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;margin-bottom:6px;" data-loc="${i}">
                        <input style="${input}" data-k="project" value="${esc(l.project)}" title="Antes: ${esc(l.project)}">
                        <input style="${input}" data-k="dataset" value="${esc(l.dataset)}" title="Antes: ${esc(l.dataset)}">
                    </div>`).join("") : "<div style='color:var(--text-muted,#888)'>El modelo aún no tiene tablas.</div>"}
            </div>
            <div style="${section}">
                <button type="button" id="mcpApply" class="btn-generate" style="width:100%;">Comprobar tablas y guardar</button>
            </div>
            <div style="${section}">
                <div style="${h}">Mover informes a otro modelo</div>
                ${reports.length && otherModels.length ? `
                    <div id="mcpReports" style="max-height:120px;overflow:auto;margin-bottom:6px;">
                        ${reports.map(r => `<label style="display:block;"><input type="checkbox" value="${esc(r.id)}"> ${esc(r.name)}</label>`).join("")}
                    </div>
                    <select id="mcpTargetModel" style="${input}">${otherModels.map(n => `<option value="${esc(n)}">${esc(n)}</option>`).join("")}</select>
                    <button type="button" id="mcpMove" class="icon-btn" style="width:100%;margin-top:6px;">Mover informes</button>`
                : `<div style="color:var(--text-muted,#888);">${reports.length ? "No hay otro modelo al que moverlos." : "Este modelo no tiene informes."}</div>`}
            </div>
            <div id="mcpMsg" style="padding:0 14px 12px;min-height:14px;"></div>`;
        overlay.appendChild(box);
        document.body.appendChild(overlay);
        overlay.addEventListener("click", e => { if (e.target === overlay) close(); });
        box.querySelector("#mcpClose").addEventListener("click", close);
        box.querySelector("#mcpApply").addEventListener("click", () => apply(modelName, scope, locs, box));
        const mv = box.querySelector("#mcpMove");
        if (mv) mv.addEventListener("click", () => moveReports(modelName, box));
    }

    // ---------------------------------------------------------------
    // Reconectar + sustituir tablas
    // ---------------------------------------------------------------
    async function apply(modelName, scope, locs, box) {
        const btn = box.querySelector("#mcpApply");
        const connId = box.querySelector("#mcpConn").value;
        const conn = connId ? Connections.getById(connId) : null;
        if (!conn) { msg("Crea antes una conexión de este motor en la pestaña Conexión.", true); return; }

        // Sustitución de ubicaciones: antes -> después
        const map = new Map();
        box.querySelectorAll("[data-loc]").forEach(row => {
            const l = locs[Number(row.dataset.loc)];
            const p = row.querySelector("[data-k=project]").value.trim();
            const d = row.querySelector("[data-k=dataset]").value.trim();
            map.set(l.project + "\u0001" + l.dataset, { project: p, dataset: d });
        });
        const mapLoc = (p, d) => map.get((p || "") + "\u0001" + (d || "")) || { project: p || "", dataset: d || "" };

        btn.disabled = true;
        try {
            msg("Conectando con «" + conn.name + "»…");
            if (!(await RC().activate(conn))) {
                msg("La conexión «" + conn.name + "» no tiene sesión abierta: inicia sesión en la pestaña Conexión y vuelve a intentarlo.", true);
                return;
            }
            const tables = tablesOf(scope, mapLoc);
            const bad = [];
            for (let i = 0; i < tables.length; i++) {
                const t = tables[i];
                msg(`Comprobando tablas (${i + 1}/${tables.length}): ${t.table}…`);
                try {
                    await Provider.runQuery(Provider.limit("SELECT * FROM " + Provider.qualify(t.project, t.dataset, t.table), 0), undefined, undefined, "Comprobar tabla");
                } catch (e) {
                    bad.push(`${t.project}.${t.dataset}.${t.table}`);
                }
            }
            if (bad.length) {
                msg("No se ha guardado nada. Estas tablas no existen o no son accesibles con «" + conn.name + "»: " + bad.join(", "), true);
                return;
            }
            const connInfo = {
                provider: conn.provider, fingerprint: RC().fingerprint(conn), label: RC().describe(conn),
                localId: conn.id, assumed: false, setAt: new Date().toISOString()
            };
            for (const n of scope) {
                const m = JSON.parse(JSON.stringify(sms().getModel(n)));
                if (m.fact) { const l = mapLoc(m.fact.project, m.fact.dataset); m.fact.project = l.project; m.fact.dataset = l.dataset; }
                (m.fields || []).forEach(f => {
                    if (f.type === "DIMENSION" && f.relTable) { const l = mapLoc(f.relProject, f.relDataset); f.relProject = l.project; f.relDataset = l.dataset; }
                });
                m.connection = connInfo;
                await sms().saveModel(n, m);
            }
            msg(`Guardado: ${scope.length} modelo(s) con «${conn.name}» y ${tables.length} tabla(s) comprobadas.`);
            // El editor de modelos vuelve a leer el modelo que tenga abierto
            if (typeof window.loadModel === "function" && typeof currentModel !== "undefined" && scope.includes(currentModel)) {
                try { await window.loadModel(currentModel); } catch (e) { /* se verá al volver a abrirlo */ }
            }
        } catch (e) {
            msg("Error: " + (e.message || e), true);
        } finally {
            btn.disabled = false;
        }
    }

    // ---------------------------------------------------------------
    // Mover informes a otro modelo
    // ---------------------------------------------------------------
    async function moveReports(modelName, box) {
        const target = box.querySelector("#mcpTargetModel").value;
        const ids = [...box.querySelectorAll("#mcpReports input:checked")].map(i => i.value);
        if (!ids.length) { msg("Marca los informes que quieres mover.", true); return; }
        const tModel = sms().getModel(target);
        if (!tModel) { msg("El modelo destino ya no existe.", true); return; }
        const problems = [];
        ids.forEach(id => {
            const r = window.ReportStore.getReport(id);
            const miss = r ? missingFieldsFor(r, tModel) : ["(informe no encontrado)"];
            if (miss.length) problems.push(`«${(r && r.name) || id}»: ${miss.join(", ")}`);
        });
        if (problems.length) { msg("No se ha movido nada. Campos que no están en «" + target + "»: " + problems.join(" · "), true); return; }
        for (const id of ids) await window.ReportStore.setSemanticModel(id, target);
        msg(`Movidos ${ids.length} informe(s) a «${target}». Refréscalos para ver los datos del nuevo modelo.`);
        box.querySelectorAll("#mcpReports input:checked").forEach(i => { i.closest("label").remove(); });
    }

    function wire() {
        const btn = document.getElementById("btnModelConnection");
        if (!btn || btn.dataset.wired) return;
        btn.dataset.wired = "1";
        btn.addEventListener("click", () => {
            const sel = document.getElementById("semanticModelSelect");
            open(sel ? sel.value : "");
        });
    }
    if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", wire); else wire();

    window.DracoModelConnectionPanel = { open, missingFieldsFor };
})();
