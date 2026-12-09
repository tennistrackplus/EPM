/**
 * ============================================================
 * EPM ADD-IN — CLIENTE SAP S/4HANA (servicio SICF ZCL_DRACO_BW_SERVICE)
 * ============================================================
 * Conector independiente: NO forma parte de Provider (BigQuery,
 * Databricks, Snowflake) ni cambia la conexión activa. Una conexión SAP
 * convive con la conexión activa del resto del add-in.
 *
 * Llamadas "simples" para CORS: POST application/x-www-form-urlencoded,
 * sin cabeceras propias y sin cookies. El login va en los campos
 * sap-user / sap-password / sap-client / sap-language del formulario y lo
 * valida el ICF de SAP antes de llegar a la clase ABAP (sy-uname = usuario
 * real, se aplican sus autorizaciones analíticas).
 *
 * Credenciales: SOLO en memoria de este runtime (panel compartido). No se
 * guardan en localStorage ni en la conexión. Se pierden al cerrar Excel.
 *
 * Rutas del servicio: /ping /queries /metadata /members /defaults /mdx
 */
(function () {

    const sessions = {};   // { [connectionId]: { user, password, info } }

    const S4 = {

        PROVIDER: "sap",

        normalizeConfig(cfg) {
            const c = cfg || {};
            return {
                serviceUrl: String(c.serviceUrl || "").trim().replace(/\/+$/, ""),
                client: String(c.client || "").trim(),
                language: String(c.language || "").trim().toUpperCase(),
                localNetwork: !!c.localNetwork
            };
        },

        validateConfig(cfg) {
            const c = this.normalizeConfig(cfg);
            if (!c.serviceUrl) return "Indica la URL del servicio SAP (p. ej. https://s4host:44300/sap/zdraco/bw).";
            if (!/^https:\/\/[^\s/?#]+(\/[^\s?#]*)?$/i.test(c.serviceUrl)
                && !/^http:\/\/localhost(:\d+)?(\/[^\s?#]*)?$/i.test(c.serviceUrl)) {
                return "La URL del servicio SAP debe empezar por https:// (el add-in va por https y el navegador bloquea llamadas http).";
            }
            if (c.client && !/^\d{3}$/.test(c.client)) return "El mandante son 3 dígitos (p. ej. 100).";
            if (c.language && !/^[A-Z]{1,2}$/.test(c.language)) return "El idioma es la clave de SAP (p. ej. ES o EN).";
            return null;
        },

        /** Conexiones SAP guardadas (Connections es global, ver connections.js) */
        connections() {
            try {
                return (typeof Connections !== "undefined" && Connections.list)
                    ? Connections.list().filter(c => c.provider === this.PROVIDER) : [];
            } catch (e) { return []; }
        },

        getConnection(connectionId) {
            try {
                const c = (typeof Connections !== "undefined" && Connections.getById) ? Connections.getById(connectionId) : null;
                return c && c.provider === this.PROVIDER ? c : null;
            } catch (e) { return null; }
        },

        isConnected(connectionId) {
            return !!sessions[connectionId];
        },

        sessionInfo(connectionId) {
            const s = sessions[connectionId];
            return s ? Object.assign({}, s.info || {}) : null;
        },

        logout(connectionId) {
            if (connectionId) delete sessions[connectionId];
            else Object.keys(sessions).forEach(k => delete sessions[k]);
        },

        /**
         * Valida usuario y contraseña con /ping. Si falla NO se guarda nada
         * (y no se reintenta: varios intentos fallidos bloquean el usuario en SAP).
         */
        async login(connectionId, user, password) {
            const conn = this.getConnection(connectionId);
            if (!conn) throw new Error("La conexión SAP no existe.");
            const cfgErr = this.validateConfig(conn.config);
            if (cfgErr) throw new Error(cfgErr);
            if (!user || !password) throw new Error("Indica usuario y contraseña de SAP.");
            const info = await this._post(conn, { user: String(user).trim(), password: String(password) }, "ping", {});
            sessions[connectionId] = { user: String(user).trim(), password: String(password), info: info || {} };
            return info;
        },

        /** Llamada autenticada a una ruta del servicio */
        async call(connectionId, path, params) {
            const conn = this.getConnection(connectionId);
            if (!conn) throw new Error("La conexión SAP no existe.");
            const s = sessions[connectionId];
            if (!s) {
                const e = new Error("No hay sesión de SAP para «" + conn.name + "». Conéctate primero.");
                e.code = "SAP_NO_SESSION";
                throw e;
            }
            try {
                return await this._post(conn, s, path, params || {});
            } catch (err) {
                // El ICF rechaza el login antes de llegar a la clase (sin CORS):
                // contraseña cambiada o usuario bloqueado -> fuera la sesión.
                if (err && err.code === "SAP_NETWORK") delete sessions[connectionId];
                throw err;
            }
        },

        async _post(conn, cred, path, params) {
            const cfg = this.normalizeConfig(conn.config);
            const body = new URLSearchParams();
            body.set("sap-user", cred.user);
            body.set("sap-password", cred.password);
            if (cfg.client) body.set("sap-client", cfg.client);
            if (cfg.language) body.set("sap-language", cfg.language);
            Object.keys(params).forEach(k => {
                if (params[k] !== undefined && params[k] !== null && params[k] !== "") body.set(k, String(params[k]));
            });
            const opts = { method: "POST", body, credentials: "omit", cache: "no-store" };
            if (cfg.localNetwork) opts.targetAddressSpace = "local";

            let res;
            try {
                res = await fetch(cfg.serviceUrl + "/" + path, opts);
            } catch (e) {
                const err = new Error("No se ha podido llamar a SAP: usuario o contraseña incorrectos, SAP no accesible desde este equipo, "
                    + "certificado HTTPS no válido o origen no permitido en el servicio.");
                err.code = "SAP_NETWORK";
                throw err;
            }
            const text = await res.text();
            let data = null;
            try { data = text ? JSON.parse(text) : null; } catch (e) { data = null; }
            if (!res.ok || (data && data.error)) {
                const err = new Error((data && data.error) || ("SAP respondió HTTP " + res.status));
                err.code = "SAP_HTTP_" + res.status;
                throw err;
            }
            return data;
        },

        // ---------------------------------------------------------
        // Operaciones del servicio
        // ---------------------------------------------------------
        listQueries(connectionId, search) {
            return this.call(connectionId, "queries", { search: search || "" });
        },
        metadata(connectionId, query, full) {
            return this.call(connectionId, "metadata", { query, full: full ? "X" : "" });
        },
        defaults(connectionId, query) {
            return this.call(connectionId, "defaults", { query });
        },
        members(connectionId, query, dim, max) {
            return this.call(connectionId, "members", { query, dim, max: max || 500 });
        },
        runMdx(connectionId, mdx) {
            const t0 = Date.now();
            return this.call(connectionId, "mdx", { mdx }).then(r => {
                console.log("[Draco SAP] MDX en " + (Date.now() - t0) + " ms");
                return r;
            });
        },

        /**
         * Lee una query y construye el "modelo SAP" que guarda el add-in
         * (SapStore, separado de los modelos semánticos de BigQuery).
         */
        async readQueryModel(connectionId, query) {
            const conn = this.getConnection(connectionId);
            const [meta, defs] = await Promise.all([
                this.metadata(connectionId, query, false),
                this.defaults(connectionId, query)
            ]);
            const s = v => (v === undefined || v === null) ? "" : String(v).trim();
            const measures = (meta.measures || []).map(m => ({
                uniqueName: s(m.mes_unam), caption: s(m.mes_cap) || s(m.mes_nam)
            })).filter(m => m.uniqueName);
            const dimensions = (meta.dimensions || [])
                .filter(d => s(d.dim_unam) && s(d.dim_unam) !== "[Measures]" && s(d.dim_type) !== "2")
                .map(d => ({ uniqueName: s(d.dim_unam), caption: s(d.dim_cap) || s(d.dim_nam) }));
            const variables = (defs.variables || []).map(v => ({
                name: s(v.name),
                caption: s(v.caption),
                ordinal: Number(v.ordinal) || 0,
                mandatory: v.mandatory === true || v.mandatory === "X",
                selection: s(v.selection),
                dimension: s(v.dimension),
                defaultValue: s(v.defaultValue),
                defaultText: s(v.defaultTxt),
                source: s(v.source)
            })).sort((a, b) => a.ordinal - b.ordinal);
            return {
                type: "sap",
                version: 1,
                connectionId,
                connectionName: conn ? conn.name : "",
                query,
                cube: s(meta.cube) || s(defs.cube),
                catalog: s(meta.catalog),
                measures,
                dimensions,
                variables,
                globalParameters: defs.globalParameters || null,
                openedAt: new Date().toISOString()
            };
        }
    };

    window.S4 = S4;
})();
