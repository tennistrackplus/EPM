/**
 * ============================================================
 * EPM ADD-IN — VISTA SAP (queries de S/4HANA) + LOGIN SAP
 * ============================================================
 * Todo lo de SAP vive aquí y en s4.js / sapStore.js, sin tocar el motor de
 * informes de BigQuery/Databricks/Snowflake (commands.js, ReportStore,
 * SemanticModelStore).
 *
 *  - SapLogin.prompt(connectionId): ventana (dentro del panel) que pide
 *    usuario y contraseña de SAP y valida con /ping. No reintenta solo.
 *  - Vista "view-sap" (taskpane.html): modelo de la query abierta
 *    (ratios, dimensiones y variables con su valor por defecto en solo
 *    lectura), diseño sencillo (filas / columnas / ratios) y "Crear
 *    informe": ejecuta la MDX con los valores por defecto y la vuelca en
 *    una hoja nueva. Las variables usadas se guardan congeladas con el
 *    informe (SapStore) y "Refrescar" las reutiliza tal cual.
 *
 * Pendiente (siguiente fase): editar variables, modelo dinámico /
 * estático / híbrido como en el resto de informes.
 */
(function () {

    function esc(str) {
        return String(str == null ? "" : str)
            .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
    }

    // =================================================================
    // LOGIN SAP (ventana dentro del panel)
    // =================================================================
    const LAST_USER_KEY = "draco_sap_last_user_";   // solo el USUARIO, nunca la contraseña

    const SapLogin = {
        _open: null,

        prompt(connectionId) {
            if (this._open) return this._open;
            const conn = S4.getConnection(connectionId);
            if (!conn) return Promise.reject(new Error("La conexión SAP no existe."));
            const cfg = S4.normalizeConfig(conn.config);

            this._open = new Promise((resolve) => {
                const overlay = document.createElement("div");
                overlay.id = "sapLoginOverlay";
                overlay.setAttribute("data-no-i18n", "");
                overlay.style.cssText = "position:fixed;inset:0;background:rgba(0,0,0,.35);z-index:10000;display:flex;align-items:center;justify-content:center;padding:16px;";
                let lastUser = "";
                try { lastUser = localStorage.getItem(LAST_USER_KEY + connectionId) || ""; } catch (e) { /* sin acceso */ }
                overlay.innerHTML = `
                    <div style="background:var(--surface-card,#fff);border-radius:8px;box-shadow:0 8px 30px rgba(0,0,0,.25);width:100%;max-width:340px;padding:16px;font-family:var(--font-family,inherit);">
                        <div style="font-weight:700;font-size:15px;margin-bottom:2px;">Conectar a SAP</div>
                        <div style="font-size:12px;color:var(--text-muted,#666);margin-bottom:12px;word-break:break-all;">
                            ${esc(conn.name)}${cfg.client ? " · mandante " + esc(cfg.client) : ""}<br>${esc(cfg.serviceUrl)}
                        </div>
                        <label style="font-size:12px;font-weight:600;color:var(--text-muted,#666);">Usuario</label>
                        <input id="sapLoginUser" type="text" autocomplete="username" value="${esc(lastUser)}"
                               style="width:100%;box-sizing:border-box;padding:8px;margin:2px 0 8px;border:1px solid var(--border-subtle,#ccc);border-radius:4px;">
                        <label style="font-size:12px;font-weight:600;color:var(--text-muted,#666);">Contraseña</label>
                        <input id="sapLoginPwd" type="password" autocomplete="current-password"
                               style="width:100%;box-sizing:border-box;padding:8px;margin:2px 0 8px;border:1px solid var(--border-subtle,#ccc);border-radius:4px;">
                        <div id="sapLoginErr" style="display:none;color:#b00020;font-size:12px;margin-bottom:8px;"></div>
                        <div style="font-size:11px;color:var(--text-muted,#666);margin-bottom:12px;">
                            La contraseña solo se guarda en memoria mientras Excel esté abierto. Si es incorrecta no se reintenta (SAP bloquea el usuario tras varios fallos).
                        </div>
                        <div style="display:flex;gap:8px;justify-content:flex-end;">
                            <button type="button" id="sapLoginCancel" class="btn-action btn-secondary" style="width:auto;padding:6px 14px;">Cancelar</button>
                            <button type="button" id="sapLoginOk" class="btn-action" style="width:auto;padding:6px 14px;">Conectar</button>
                        </div>
                    </div>`;
                document.body.appendChild(overlay);

                const userEl = overlay.querySelector("#sapLoginUser");
                const pwdEl = overlay.querySelector("#sapLoginPwd");
                const errEl = overlay.querySelector("#sapLoginErr");
                const okBtn = overlay.querySelector("#sapLoginOk");
                const cancelBtn = overlay.querySelector("#sapLoginCancel");

                const close = (ok) => {
                    pwdEl.value = "";
                    overlay.remove();
                    this._open = null;
                    resolve(ok);
                };

                const submit = async () => {
                    errEl.style.display = "none";
                    okBtn.disabled = true; cancelBtn.disabled = true;
                    okBtn.textContent = "Conectando…";
                    try {
                        await S4.login(connectionId, userEl.value, pwdEl.value);
                        try { localStorage.setItem(LAST_USER_KEY + connectionId, userEl.value.trim()); } catch (e) { /* sin acceso */ }
                        close(true);
                    } catch (err) {
                        pwdEl.value = "";   // no reintentar con la misma contraseña
                        errEl.textContent = err.message || String(err);
                        errEl.style.display = "block";
                        okBtn.disabled = false; cancelBtn.disabled = false;
                        okBtn.textContent = "Conectar";
                        pwdEl.focus();
                    }
                };

                okBtn.addEventListener("click", submit);
                cancelBtn.addEventListener("click", () => close(false));
                overlay.addEventListener("keydown", (e) => {
                    if (e.key === "Enter" && !okBtn.disabled) { e.preventDefault(); submit(); }
                    if (e.key === "Escape" && !cancelBtn.disabled) close(false);
                });
                (lastUser ? pwdEl : userEl).focus();
            });
            return this._open;
        },

        /** Devuelve true si hay (o se consigue) sesión para la conexión */
        async ensure(connectionId) {
            if (S4.isConnected(connectionId)) return true;
            return await this.prompt(connectionId);
        }
    };

    // =================================================================
    // MDX
    // =================================================================
    function levelSet(dimUnam) {
        return dimUnam + ".[LEVEL01].MEMBERS";
    }

    function sapVariablesClause(vars) {
        const parts = (vars || [])
            .filter(v => v.defaultValue)
            .map(v => `  ${v.name} INCLUDING '${String(v.defaultValue).replace(/'/g, "''")}'`);
        return parts.length ? "\nSAP VARIABLES\n" + parts.join("\n") : "";
    }

    function buildMdx(cube, layout, vars) {
        const measures = "{" + layout.measures.join(", ") + "}";
        const cols = layout.colDim ? `CROSSJOIN(${levelSet(layout.colDim)}, ${measures})` : measures;
        let rows = "";
        const rd = (layout.rowDims || []).filter(Boolean);
        if (rd.length === 1) rows = levelSet(rd[0]);
        if (rd.length >= 2) rows = `CROSSJOIN(${levelSet(rd[0])}, ${levelSet(rd[1])})`;
        let mdx = "SELECT\n  NON EMPTY " + cols + "\n    DIMENSION PROPERTIES MEMBER_CAPTION ON COLUMNS";
        if (rows) mdx += ",\n  NON EMPTY " + rows + "\n    DIMENSION PROPERTIES MEMBER_CAPTION ON ROWS";
        mdx += "\nFROM [" + cube + "]" + sapVariablesClause(vars);
        return mdx;
    }

    // =================================================================
    // Volcado a Excel
    // =================================================================
    function axisTuples(result, n) {
        const ax = (result.axes || []).find(a => Number(a.axis) === n);
        return ax ? (ax.tuples || []).slice().sort((a, b) => a.ordinal - b.ordinal) : [];
    }

    function cellText(v) {
        const s = v == null ? "" : String(v);
        return /^[=+\-@]/.test(s) ? "'" + s : s;   // que Excel no lo tome por fórmula
    }

    function toNumber(c) {
        if (!c) return "";
        const raw = String(c.value == null ? "" : c.value).trim();
        if (raw !== "") {
            const n = Number(raw);
            if (isFinite(n)) return n;
        }
        return cellText(c.formatted || raw);
    }

    function buildGrid(result, model) {
        const cols = axisTuples(result, 0);
        const rows = axisTuples(result, 1);
        const hasRows = rows.length > 0;
        const nColHdr = Math.max(1, ...cols.map(t => (t.members || []).length));
        const nRowHdr = hasRows ? Math.max(1, ...rows.map(t => (t.members || []).length)) : 0;
        const nData = hasRows ? rows.length : 1;
        const nCols = cols.length;
        const grid = [];
        for (let r = 0; r < nColHdr + nData; r++) grid.push(new Array(nRowHdr + nCols).fill(""));

        cols.forEach((t, ci) => (t.members || []).forEach((m, li) => { grid[li][nRowHdr + ci] = cellText(m.caption); }));

        const dimCap = {};
        (model.dimensions || []).forEach(d => { dimCap[d.uniqueName] = d.caption; });
        if (hasRows) {
            (rows[0].members || []).forEach((m, li) => { grid[nColHdr - 1][li] = cellText(dimCap[m.dimension] || m.dimension); });
            rows.forEach((t, ri) => (t.members || []).forEach((m, li) => { grid[nColHdr + ri][li] = cellText(m.caption); }));
        }

        const cells = new Map((result.cells || []).map(c => [Number(c.ordinal), c]));
        for (let ri = 0; ri < nData; ri++) {
            for (let ci = 0; ci < nCols; ci++) {
                grid[nColHdr + ri][nRowHdr + ci] = toNumber(cells.get(ci + ri * nCols));
            }
        }
        return { grid, nColHdr, nRowHdr, nData, nCols };
    }

    function safeSheetName(name) {
        return String(name || "SAP").replace(/[\[\]:*?\/\\]/g, " ").replace(/^'+|'+$/g, "").trim().slice(0, 31) || "SAP";
    }

    async function writeSheet(report, model, result, isNew) {
        const g = buildGrid(result, model);
        let sheetName = report.sheet;
        await Excel.run(async (ctx) => {
            const sheets = ctx.workbook.worksheets;
            sheets.load("items/name");
            await ctx.sync();
            const names = sheets.items.map(s => s.name.toLowerCase());
            let ws;
            if (!isNew && names.includes(String(sheetName).toLowerCase())) {
                ws = sheets.getItem(sheetName);
                ws.getRange().clear();
            } else {
                let base = safeSheetName(sheetName), candidate = base, n = 2;
                while (names.includes(candidate.toLowerCase())) {
                    const suffix = " (" + n++ + ")";
                    candidate = base.slice(0, 31 - suffix.length) + suffix;
                }
                sheetName = candidate;
                ws = sheets.add(sheetName);
            }

            const title = ws.getRange("A1");
            title.values = [[cellText((model.description || model.query) + " · " + model.query)]];
            title.format.font.bold = true;
            title.format.font.size = 14;
            ws.getRange("A2").values = [[cellText("SAP · " + (model.connectionName || "") + " · actualizado " + new Date().toLocaleString())]];
            ws.getRange("A2").format.font.color = "#666666";

            if (g.nCols === 0) {
                ws.getRange("A4").values = [["Sin datos para los valores de las variables."]];
            } else {
                const all = ws.getRangeByIndexes(3, 0, g.grid.length, g.grid[0].length);
                all.values = g.grid;
                const hdr = ws.getRangeByIndexes(3, 0, g.nColHdr, g.grid[0].length);
                hdr.format.font.bold = true;
                hdr.format.fill.color = "#E8EEF7";
                if (g.nRowHdr > 0) {
                    const rh = ws.getRangeByIndexes(3 + g.nColHdr, 0, g.nData, g.nRowHdr);
                    rh.format.font.bold = true;
                }
                const data = ws.getRangeByIndexes(3 + g.nColHdr, g.nRowHdr, g.nData, g.nCols);
                const fmt = [];
                for (let r = 0; r < g.nData; r++) fmt.push(new Array(g.nCols).fill("#,##0.00"));
                data.numberFormat = fmt;
                all.format.autofitColumns();
            }
            ws.activate();
            await ctx.sync();
        });
        return sheetName;
    }

    // =================================================================
    // VISTA SAP
    // =================================================================
    let currentModelName = "";

    function $(id) { return document.getElementById(id); }

    function toast(msg, isError) {
        const el = $("sapToast");
        if (!el) { (isError ? console.error : console.log)("[Draco SAP]", msg); return; }
        el.textContent = msg;
        el.style.display = "block";
        el.style.background = isError ? "#fdecea" : "#e8f5e9";
        el.style.color = isError ? "#b00020" : "#1b5e20";
        clearTimeout(toast._t);
        toast._t = setTimeout(() => { el.style.display = "none"; }, isError ? 10000 : 5000);
    }

    function setBusy(on, label) {
        const btn = $("sapBtnCreateReport");
        if (btn) { btn.disabled = on; btn.textContent = on ? (label || "Ejecutando…") : "Crear informe en hoja nueva"; }
    }

    function fillDimSelect(sel, dims, emptyLabel, value) {
        sel.innerHTML = `<option value="">${esc(emptyLabel)}</option>` +
            dims.map(d => `<option value="${esc(d.uniqueName)}">${esc(d.caption)}</option>`).join("");
        sel.value = value || "";
    }

    function renderModelSelect() {
        const sel = $("sapModelSelect");
        if (!sel) return;
        const names = SapStore.listModelNames();
        sel.innerHTML = names.length
            ? names.map(n => `<option value="${esc(n)}">${esc(n)}</option>`).join("")
            : `<option value="">— Ninguna query abierta —</option>`;
        if (currentModelName && names.includes(currentModelName)) sel.value = currentModelName;
        else currentModelName = names[0] || "";
        sel.value = currentModelName;
    }

    function renderModel() {
        const box = $("sapModelBody");
        if (!box) return;
        const m = currentModelName ? SapStore.getModel(currentModelName) : null;
        if (!m) {
            box.style.display = "none";
            $("sapEmptyHint").style.display = "";
            return;
        }
        box.style.display = "";
        $("sapEmptyHint").style.display = "none";

        const conn = S4.getConnection(m.connectionId);
        $("sapModelInfo").innerHTML =
            `<b>${esc(m.query)}</b> · ${esc(m.cube)}<br>Conexión: ${esc(conn ? conn.name : (m.connectionName + " (borrada)"))}` +
            ` · ${m.measures.length} ratios · ${m.dimensions.length} dimensiones`;

        // Variables: solo lectura (valores por defecto)
        $("sapVarsTable").innerHTML =
            `<tr><th>Variable</th><th>Valor</th><th>Origen</th></tr>` +
            m.variables.map(v => {
                const val = v.defaultValue || (v.mandatory ? "⚠ sin valor" : "");
                const src = v.source === "globalParameter" ? "Parám. global" : (v.source === "variable" ? "Por defecto" : "");
                return `<tr title="${esc(v.name)} · ${esc(v.selection)}">
                    <td>${esc(v.caption)}${v.mandatory ? " *" : ""}</td>
                    <td style="font-family:monospace;${!v.defaultValue && v.mandatory ? "color:#b00020;" : ""}">${esc(val)}</td>
                    <td style="color:var(--text-muted,#666);">${esc(src)}</td></tr>`;
            }).join("");

        const dims = m.dimensions.slice().sort((a, b) => a.caption.localeCompare(b.caption));
        fillDimSelect($("sapRowDim1"), dims, "— Sin filas —", dims[0] ? dims[0].uniqueName : "");
        fillDimSelect($("sapRowDim2"), dims, "— (opcional) —", "");
        fillDimSelect($("sapColDim"), dims, "— Solo ratios —", "");

        $("sapMeasures").innerHTML = m.measures.map((me, i) =>
            `<label style="display:flex;gap:6px;align-items:center;font-weight:normal;font-size:12px;">
                <input type="checkbox" value="${esc(me.uniqueName)}" ${i === 0 ? "checked" : ""} style="width:auto;margin:0;"> ${esc(me.caption)}
             </label>`).join("");
    }

    function renderReports() {
        const list = $("sapReportsList");
        if (!list) return;
        const reps = SapStore.listReports();
        if (!reps.length) {
            list.innerHTML = `<div style="font-size:12px;color:var(--text-muted,#666);">Todavía no hay informes SAP en este libro.</div>`;
            return;
        }
        list.innerHTML = reps.map(r => `
            <div class="sap-report-row" data-id="${esc(r.id)}" style="border:1px solid var(--border-subtle,#ddd);border-radius:6px;padding:8px;margin-bottom:6px;">
                <div style="display:flex;justify-content:space-between;gap:6px;align-items:center;">
                    <div style="min-width:0;">
                        <div style="font-weight:600;font-size:13px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${esc(r.sheet)}</div>
                        <div style="font-size:11px;color:var(--text-muted,#666);">${esc(r.query)} · ${esc(r.refreshedAt ? new Date(r.refreshedAt).toLocaleString() : "")}</div>
                    </div>
                    <div style="display:flex;gap:4px;flex-shrink:0;">
                        <button type="button" class="icon-btn sap-rep-vars" title="Ver variables (solo lectura)">ⓘ</button>
                        <button type="button" class="icon-btn sap-rep-refresh" title="Refrescar con las mismas variables">⟳</button>
                        <button type="button" class="icon-btn danger sap-rep-delete" title="Quitar el informe de la lista (la hoja se queda)">🗑</button>
                    </div>
                </div>
                <div class="sap-rep-vars-box" style="display:none;margin-top:6px;font-size:11px;font-family:monospace;white-space:pre-wrap;background:var(--surface-muted,#f5f5f5);padding:6px;border-radius:4px;">${esc(
                    (r.variables || []).filter(v => v.defaultValue).map(v => v.caption + " = " + v.defaultValue).join("\n"))}</div>
            </div>`).join("");
    }

    function refresh() {
        renderModelSelect();
        renderModel();
        renderReports();
        updateEntryButton();
    }

    function readLayout() {
        const measures = Array.from(document.querySelectorAll("#sapMeasures input:checked")).map(i => i.value);
        const rowDims = [$("sapRowDim1").value, $("sapRowDim2").value].filter(Boolean);
        const colDim = $("sapColDim").value || "";
        return { rowDims: Array.from(new Set(rowDims)), colDim, measures };
    }

    async function runAndWrite(report, model, isNew) {
        if (!(await SapLogin.ensure(report.connectionId))) throw new Error("Sin sesión de SAP.");
        if (window.BusyIndicator) { try { await BusyIndicator.show("SAP"); } catch (e) { /* sin indicador */ } }
        try {
            const result = await S4.runMdx(report.connectionId, report.mdx);
            report.sheet = await writeSheet(report, model, result, isNew);
            report.refreshedAt = new Date().toISOString();
            await SapStore.saveReport(report);
        } finally {
            if (window.BusyIndicator) { try { await BusyIndicator.hide(); } catch (e) { /* sin indicador */ } }
        }
    }

    async function createReport() {
        const model = currentModelName ? SapStore.getModel(currentModelName) : null;
        if (!model) return;
        if (!S4.getConnection(model.connectionId)) { toast("La conexión SAP de esta query ya no existe.", true); return; }

        const layout = readLayout();
        if (!layout.measures.length) { toast("Marca al menos un ratio.", true); return; }
        if (layout.colDim && layout.rowDims.includes(layout.colDim)) { toast("Una dimensión no puede estar a la vez en filas y columnas.", true); return; }

        const missing = model.variables.filter(v => v.mandatory && !v.defaultValue);
        if (missing.length) {
            toast("Faltan valores por defecto para variables obligatorias: " + missing.map(v => v.caption).join(", ")
                + ". (La edición de variables llegará en la siguiente fase.)", true);
            return;
        }

        // Copia CONGELADA de las variables: el informe siempre se refresca con estas
        const variables = model.variables.map(v => Object.assign({}, v));
        const report = {
            id: SapStore.newReportId(),
            modelName: currentModelName,
            connectionId: model.connectionId,
            query: model.query,
            cube: model.cube,
            layout,
            variables,
            mdx: buildMdx(model.cube, layout, variables),
            sheet: "SAP " + model.query,
            createdAt: new Date().toISOString(),
            refreshedAt: null
        };

        setBusy(true);
        try {
            await runAndWrite(report, model, true);
            toast(`Informe creado en la hoja «${report.sheet}».`);
            renderReports();
        } catch (err) {
            console.error("[Draco SAP] Error al crear el informe:", err, "\nMDX:\n" + report.mdx);
            toast("No se ha podido crear el informe: " + err.message, true);
        } finally {
            setBusy(false);
        }
    }

    async function refreshReport(id) {
        const report = SapStore.getReport(id);
        if (!report) return;
        const model = SapStore.getModel(report.modelName) || { query: report.query, connectionName: "", dimensions: [] };
        try {
            await runAndWrite(report, model, false);
            toast(`Informe «${report.sheet}» actualizado.`);
            renderReports();
        } catch (err) {
            console.error("[Draco SAP] Error al refrescar:", err);
            toast("No se ha podido refrescar: " + err.message, true);
        }
    }

    function updateEntryButton() {
        const btn = $("btnGoSapView");
        if (btn) btn.style.display = (S4.connections().length || SapStore.listModelNames().length) ? "" : "none";
    }

    function openQueryDialog() {
        if (!S4.connections().length) {
            toast("Crea antes una conexión SAP en la pestaña Conexión.", true);
            return;
        }
        if (window.LkmlOpenBridge) window.LkmlOpenBridge.openOpenLkmlDialog();
    }

    function bind() {
        if (!$("view-sap") || bind._done) return;
        bind._done = true;

        $("sapModelSelect").addEventListener("change", (e) => { currentModelName = e.target.value; renderModel(); });
        $("sapBtnOpenQuery").addEventListener("click", openQueryDialog);
        $("sapBtnDeleteModel").addEventListener("click", async (e) => {
            if (!currentModelName) return;
            const btn = e.currentTarget;
            if (btn.dataset.confirm !== "1") {
                btn.dataset.confirm = "1"; btn.title = "Pulsa de nuevo para confirmar";
                setTimeout(() => { btn.dataset.confirm = ""; btn.title = "Quitar la query"; }, 3000);
                return;
            }
            btn.dataset.confirm = "";
            await SapStore.deleteModel(currentModelName);
            currentModelName = "";
            refresh();
        });
        $("sapBtnCreateReport").addEventListener("click", createReport);
        $("sapBtnShowMdx").addEventListener("click", () => {
            const model = currentModelName ? SapStore.getModel(currentModelName) : null;
            if (!model) return;
            const box = $("sapMdxPreview");
            const layout = readLayout();
            box.textContent = layout.measures.length ? buildMdx(model.cube, layout, model.variables) : "Marca al menos un ratio.";
            box.style.display = box.style.display === "none" ? "block" : "none";
        });
        $("sapBtnBack").addEventListener("click", () => { if (window.mostrarVistaEpm) window.mostrarVistaEpm("view-modelo"); });

        $("sapReportsList").addEventListener("click", async (e) => {
            const row = e.target.closest(".sap-report-row");
            if (!row) return;
            const id = row.getAttribute("data-id");
            if (e.target.closest(".sap-rep-refresh")) { await refreshReport(id); return; }
            if (e.target.closest(".sap-rep-vars")) {
                const b = row.querySelector(".sap-rep-vars-box");
                b.style.display = b.style.display === "none" ? "block" : "none";
                return;
            }
            const del = e.target.closest(".sap-rep-delete");
            if (del) {
                if (del.dataset.confirm !== "1") {
                    del.dataset.confirm = "1"; del.title = "Pulsa de nuevo para confirmar";
                    setTimeout(() => { del.dataset.confirm = ""; del.title = "Quitar el informe de la lista (la hoja se queda)"; }, 3000);
                    return;
                }
                await SapStore.deleteReport(id);
                renderReports();
            }
        });

        const goBtn = $("btnGoSapView");
        if (goBtn) goBtn.addEventListener("click", async () => {
            if (window.mostrarVistaEpm) await window.mostrarVistaEpm("view-sap");
            refresh();
        });

        document.addEventListener("visibilitychange", () => { if (!document.hidden) updateEntryButton(); });
    }

    /** Lo llama LkmlOpenBridge tras abrir una query SAP desde el diálogo */
    async function onSapModelOpened(name) {
        try { await Office.addin.showAsTaskpane(); } catch (e) { /* ya visible o host sin la API */ }
        if (window.mostrarVistaEpm) await window.mostrarVistaEpm("view-sap");
        currentModelName = name;
        refresh();
        toast(`Query «${name}» abierta. Revisa las variables y crea el informe.`);
    }

    window.SapLogin = SapLogin;
    window.SapPanel = { refresh, buildMdx, updateEntryButton };
    window.dracoOnSapModelOpened = onSapModelOpened;

    if (typeof Office !== "undefined" && Office.onReady) {
        Office.onReady(() => { bind(); try { refresh(); } catch (e) { console.warn("[Draco SAP]", e); } });
    }
})();
