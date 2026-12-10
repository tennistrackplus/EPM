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
 *   conexión y en este equipo no hay ninguna con su huella, o la hay pero no
 *   es la activa, lanza un error con el motivo (el informe no se refresca).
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
            case "sap": return "sap|" + lower(c.serviceUrl).replace(/\/+$/, "") + "|" + lower(c.client);
            default: return lower(conn.provider) + "|" + lower(conn.id);
        }
    }

    function describe(conn) {
        const c = conn.config || {};
        const label = (typeof Connections !== "undefined" && Connections.labelFor) ? Connections.labelFor(conn.provider) : conn.provider;
        const where = conn.provider === "bigquery" ? c.billingProjectId
            : conn.provider === "databricks" ? hostOf(c.gatewayUrl)
            : conn.provider === "snowflake" ? c.account : "";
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

    /** Antes de refrescar o editar: lanza un error si el informe no puede usar su conexión. */
    function check(reportId) {
        const m = modelOf(reportId);
        if (!m || isSap(m.model) || !m.model.connection) return;   // sin conexión guardada: como hasta ahora
        const mc = m.model.connection;
        const conn = resolve(mc);
        if (!conn) {
            throw new Error(`El informe «${m.reportName}» usa la conexión ${mc.label || mc.provider}, que no está configurada en este equipo. `
                + "Crea esa conexión en la pestaña Conexión (o reconecta el modelo) para poder refrescarlo o editarlo.");
        }
        const active = activeConnection();
        if (!active || active.id !== conn.id) {
            throw new Error(`El informe «${m.reportName}» usa la conexión «${conn.name}» (${mc.label || mc.provider}). `
                + "Actívala en la pestaña Conexión para refrescarlo o editarlo.");
        }
    }

    /** Tras refrescar con éxito (o al editar): guarda la conexión activa en un modelo que aún no tiene. */
    async function remember(reportId) {
        try {
            const m = modelOf(reportId);
            if (!m || isSap(m.model) || m.model.connection) return;
            const active = activeConnection();
            if (!active || active.provider === "sap") return;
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

    window.DracoReportConn = { fingerprint, describe, resolve, check, remember };
})();
