/**
 * reportConnections.js — conexión de cada informe (fase 1)
 * ------------------------------------------------------------------------
 * La conexión se guarda en el MODELO semántico (model.connection) y el
 * informe la hereda de su modelo. Se identifica por su HUELLA (el sitio de
 * los datos), no por su id, que es local de cada equipo:
 *   BigQuery   -> proyecto de facturación
 *   Databricks -> host de la pasarela
 *   Snowflake  -> cuenta
 *   SAP        -> URL del servicio + mandante (los modelos de SAP ya llevan
 *                 su conexión en model.sap y no pasan por aquí)
 *
 * - check(reportId): antes de refrescar o editar. Si el modelo tiene
 *   conexión y en este equipo no hay ninguna con su huella, lanza un error.
 *   Si la hay pero no es la activa, CAMBIA a ella (y si no tiene sesión
 *   abierta, lanza un error pidiendo iniciar sesión en ella).
 * - planRefreshAll(reports): «Actualizar todos» por grupos, uno por motor
 *   (primero el de la conexión activa); ver commands.js > actualizarTodosCore.
 * - Regla: en un libro, UNA conexión por motor (se pueden mezclar motores).
 * - remember(reportId): tras refrescar con éxito (o al editar). Si el modelo
 *   aún no tiene conexión (libros anteriores), guarda la activa como
 *   «supuesta» (connection.assumed = true).
 *
 * Nunca se guardan credenciales en el libro: solo motor, huella y nombre.
 */
(function () {
    "use strict";

    const lower = v => String(v === null || v === undefined ? "" : v).trim().toLowerCase();
    const hostOf = u => { try { return new URL(u).host.toLowerCase(); } catch (e) { return lower(u); } };

    function fingerprint(conn) {
        if (!conn) return "";
        const c = conn.config || {};
        switch (conn.provider) {
            case "bigquery": return "bigquery|" + lower(c.billingProjectId);
            case "databricks": return "databricks|" + hostOf(c.gatewayUrl);
            case "snowflake": return "snowflake|" + lower(c.account);
            case "sharepoint": return "sharepoint|" + lower(c.tenant || "organizations");
            case "sap": return "sap|" + lower(c.serviceUrl).replace(/\/+$/, "") + "|" + lower(c.client);
            default: return lower(conn.provider) + "|" + lower(conn.id);
        }
    }

    function describe(conn) {
        const c = conn.config || {};
        const label = (typeof Connections !== "undefined" && Connections.labelFor) ? Connections.labelFor(conn.provider) : conn.provider;
        const where = conn.provider === "bigquery" ? c.billingProjectId
            : conn.provider === "databricks" ? hostOf(c.gatewayUrl)
            : conn.provider === "snowflake" ? c.account
            : conn.provider === "sharepoint" ? (c.tenant || "") : "";
        return label + (where ? " · " + where : "");
    }

    function modelOf(reportId) {
        const rs = window.ReportStore, sms = window.SemanticModelStore;
        if (!rs || !sms || reportId === null || reportId === undefined) return null;
        const report = rs.getReport(reportId);
        const name = report && report.semanticModelName;
        const model = name ? sms.getModel(name) : null;
        return model ? { name, model, reportName: (report && report.name) || String(reportId) } : null;
    }

    const isSap = m => !!(m && m.source === "sap");
    const allConnections = () => (typeof Connections !== "undefined" && Connections.list) ? Connections.list() : [];
    const activeConnection = () => (typeof Connections !== "undefined" && Connections.getActive) ? Connections.getActive() : null;

    /** Conexión de este equipo que corresponde a la del modelo (o null). */
    function resolve(modelConn) {
        if (!modelConn || !modelConn.fingerprint) return null;
        const same = allConnections().filter(c => c.provider === modelConn.provider && fingerprint(c) === modelConn.fingerprint);
        if (!same.length) return null;
        return same.find(c => c.id === modelConn.localId) || same.find(c => activeConnection() && c.id === activeConnection().id) || same[0];
    }

    /**
     * Pasa a ser la conexión activa (lo mismo que «Conectar» en la pestaña
     * Conexión, sin abrir el inicio de sesión). Devuelve true si tiene sesión.
     * La sesión de cada motor se guarda aparte, así que pasar de BigQuery a
     * Databricks y volver no cierra la de BigQuery.
     */
    async function activate(conn) {
        const active = activeConnection();
        if (!active || active.id !== conn.id) {
            Connections.setActiveId(conn.id);
            Provider.setKey(conn.provider);
            if (window.LoginApp) {
                window.LoginApp.applyConnectionConfig(conn);
                window.LoginApp.clearMemberCache();   // valores de filtros/buscador de la otra conexión
                try { window.LoginApp.renderList({ skipValidate: true }); } catch (e) { /* panel no visible */ }
            }
            console.log(`[Draco] Conexión activa: «${conn.name}» (${describe(conn)}).`);
        }
        if (!Provider.isConnected()) return false;
        const sess = Provider.session();
        try { return !(sess && sess.validateSession) || await sess.validateSession(); } catch (e) { return false; }
    }

    function noConnError(m, mc) {
        return new Error(`El informe «${m.reportName}» usa la conexión ${mc.label || mc.provider}, que no está configurada en este equipo. `
            + "Crea esa conexión en la pestaña Conexión, o reconecta el modelo con el botón 🔌 de «Modelo semántico», para poder refrescarlo o editarlo.");
    }
    function noSessionError(m, conn) {
        return new Error(`El informe «${m.reportName}» usa la conexión «${conn.name}» y no tiene sesión abierta. `
            + "Inicia sesión en ella en la pestaña Conexión y vuelve a intentarlo.");
    }

    /** Antes de refrescar o editar: deja activa la conexión del informe o lanza un error con el motivo. */
    async function check(reportId) {
        const m = modelOf(reportId);
        if (!m || isSap(m.model) || !m.model.connection) return;   // sin conexión guardada: como hasta ahora
        const mc = m.model.connection;
        const conn = resolve(mc);
        if (!conn) throw noConnError(m, mc);
        if (!(await activate(conn))) throw noSessionError(m, conn);
    }

    /**
     * «Actualizar todos»: informes agrupados por conexión, un grupo por motor,
     * primero el de la conexión activa. Los informes sin conexión guardada van
     * con la activa (como hasta ahora). Devuelve
     * { groups:[{conn|null, ids:[]}], skipped:[{id, name, reason}] }.
     */
    function planRefreshAll(reports) {
        const active = activeConnection();
        const groups = new Map();   // clave -> { conn, ids }
        const skipped = [];
        (reports || []).forEach(r => {
            const m = modelOf(r.id);
            const mc = m && !isSap(m.model) ? m.model.connection : null;
            if (!mc) {
                const key = "active";
                if (!groups.has(key)) groups.set(key, { conn: null, ids: [] });
                groups.get(key).ids.push(r.id);
                return;
            }
            const conn = resolve(mc);
            if (!conn) { skipped.push({ id: r.id, name: r.name, reason: "su conexión " + (mc.label || mc.provider) + " no está configurada en este equipo" }); return; }
            const key = conn.id;
            if (!groups.has(key)) groups.set(key, { conn, ids: [] });
            groups.get(key).ids.push(r.id);
        });
        // La conexión activa (y los informes sin conexión) primero
        const list = [...groups.entries()].sort((a, b) => {
            const wa = a[0] === "active" || (active && a[0] === active.id) ? 0 : 1;
            const wb = b[0] === "active" || (active && b[0] === active.id) ? 0 : 1;
            return wa - wb;
        }).map(e => e[1]);
        return { groups: list, skipped, activeId: active ? active.id : null };
    }

    /** Vuelve a dejar activa la conexión que había antes de «Actualizar todos». */
    async function restoreActive(activeId) {
        const conn = activeId && Connections.getById ? Connections.getById(activeId) : null;
        if (conn && activeConnection() && activeConnection().id !== conn.id) {
            try { await activate(conn); } catch (e) { /* se queda la última */ }
        }
    }

    /** Conexión que ya usa el libro para un motor (regla: una por motor y libro). */
    function workbookConnectionFor(provider, exceptModelName) {
        const sms = window.SemanticModelStore;
        if (!sms || !sms.listModelNames) return null;
        for (const name of sms.listModelNames()) {
            if (name === exceptModelName) continue;
            const mdl = sms.getModel(name);
            if (mdl && !isSap(mdl) && mdl.connection && mdl.connection.provider === provider) return mdl.connection;
        }
        return null;
    }

    /** Tras refrescar con éxito (o al editar): guarda la conexión activa en un modelo que aún no tiene. */
    async function remember(reportId) {
        try {
            const m = modelOf(reportId);
            if (!m || isSap(m.model) || m.model.connection) return;
            const active = activeConnection();
            if (!active || active.provider === "sap") return;
            // Una conexión por motor y libro: si el libro ya usa otra de este motor, no se asigna
            const other = workbookConnectionFor(active.provider, m.name);
            if (other && other.fingerprint !== fingerprint(active)) {
                console.warn(`[Draco] El modelo «${m.name}» no se asocia a ${describe(active)}: este libro ya usa ${other.label} para ese motor (una conexión por motor y libro).`);
                return;
            }
            m.model.connection = {
                provider: active.provider,
                fingerprint: fingerprint(active),
                label: describe(active),
                localId: active.id,
                assumed: true,
                setAt: new Date().toISOString()
            };
            await window.SemanticModelStore.saveModel(m.name, m.model);
            console.log(`[Draco] El modelo «${m.name}» queda asociado (supuesta) a la conexión ${m.model.connection.label}.`);
        } catch (e) {
            console.warn("[Draco] No se pudo guardar la conexión del modelo:", e);
        }
    }

    window.DracoReportConn = { fingerprint, describe, resolve, activate, check, remember, planRefreshAll, restoreActive, workbookConnectionFor };
})();
