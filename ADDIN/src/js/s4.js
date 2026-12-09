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
        members(connectionId, query, dim, max, hry, lvl) {
            const p = { query, dim, max: max || 500 };
            if (hry) p.hry = hry;
            if (lvl) p.lvl = lvl;
            return this.call(connectionId, "members", p);
        },
        runMdx(connectionId, mdx) {
            const t0 = Date.now();
            return this.call(connectionId, "mdx", { mdx }).then(r => {
                console.log("[Draco SAP] MDX en " + (Date.now() - t0) + " ms");
                return r;
            });
        },

        /**
         * Lee una query y la convierte en un MODELO SEMÁNTICO de Draco (mismo
         * formato que los de BigQuery: { fact, fields }), de SOLO LECTURA:
         *   - tabla de hechos  -> la query (fact.table) sobre su InfoProvider
         *   - ratios           -> medidas
         *   - características  -> dimensiones con atributos:
         *        <DIM>      clave del miembro (Key)
         *        <DIM>_TXT  texto del miembro (atributo de texto de la clave)
         *        resto de atributos de SAP: se listan, desactivados (aún no se consultan)
         *     y sus jerarquías de SAP en «sapHierarchies» (se ven en el modelo;
         *     los informes aún no las usan).
         * Lo de SAP que necesita el motor MDX (nombres únicos) va en «sap».
         */
        async buildSemanticModel(connectionId, query, description) {
            const conn = this.getConnection(connectionId);
            const [meta, defs] = await Promise.all([
                this.metadata(connectionId, query, true),
                this.defaults(connectionId, query)
            ]);
            const s = v => (v === undefined || v === null) ? "" : String(v).trim();
            const taken = new Set();
            const ident = (caption, fallback) => {
                let base = s(caption || fallback).normalize("NFD").replace(/[\u0300-\u036f]/g, "")
                    .toUpperCase().replace(/[^A-Z0-9]+/g, "_").replace(/^_+|_+$/g, "");
                if (!base) base = "CAMPO";
                if (!/^[A-Z_]/.test(base)) base = "F_" + base;
                base = base.slice(0, 60);
                let name = base, n = 2;
                while (taken.has(name)) name = base + "_" + (n++);
                taken.add(name);
                return name;
            };
            const inner = unam => s(unam).replace(/^\[|\]$/g, "");

            const dims = (meta.dimensions || []).filter(d => s(d.dim_unam) && s(d.dim_unam) !== "[Measures]" && s(d.dim_type) !== "2");
            const hierarchies = meta.hierarchies || [];
            const levels = meta.levels || [];
            const properties = meta.properties || [];

            const fields = [];

            dims.forEach(d => {
                const dimUnam = s(d.dim_unam);
                const caption = s(d.dim_cap) || inner(dimUnam);
                const name = ident(caption, inner(dimUnam));
                const txtName = ident(name + "_TXT");
                const attributes = [
                    { name, alias: caption, dataType: "STRING", isKey: true, enabled: true, sap: { kind: "key" } },
                    { name: txtName, alias: caption + " (texto)", dataType: "STRING", isKey: false, enabled: true, sap: { kind: "text" } }
                ];
                // Atributos de SAP (propiedades del nivel): salen en el modelo, desactivados
                const own = inner(dimUnam);
                const seenProp = new Set();
                properties.filter(p => s(p.dim_unam) === dimUnam && s(p.prpty_type) === "1").forEach(p => {
                    const pn = s(p.prpty_nam);
                    const pin = pn.replace(/^\[|\]$/g, "");
                    if (!pn || seenProp.has(pn) || pin.slice(1) === own) return;   // clave/textos de la propia característica
                    seenProp.add(pn);
                    attributes.push({ name: ident(name + "_" + (s(p.prpty_cap) || pin)), alias: s(p.prpty_cap) || pin,
                        dataType: "STRING", isKey: false, enabled: false, sap: { kind: "prop", prop: pn } });
                });
                // Jerarquías: las de la característica con más de un nivel (sin el
                // nivel 00 «Todos»). Incluye la propia característica cuando la
                // query la muestra con jerarquía (HRY_UNAM = DIM_UNAM).
                const hryRaw = hierarchies.filter(h => s(h.dim_unam) === dimUnam && s(h.hry_unam));
                if (!hryRaw.some(h => s(h.hry_unam) === dimUnam)) hryRaw.unshift({ dim_unam: dimUnam, hry_unam: dimUnam, hry_cap: "" });
                const sapHierarchies = [];
                const drHierarchies = [];
                hryRaw.forEach(h => {
                    const hu = s(h.hry_unam);
                    const lv = levels.filter(l => s(l.hry_unam) === hu && Number(l.lvl_number) >= 1)
                        .sort((a, b) => Number(a.lvl_number) - Number(b.lvl_number));
                    if (lv.length < 2) return;                       // plana: no es jerarquía
                    const hCap = (hu === dimUnam || !s(h.hry_cap) || s(h.hry_cap) === caption)
                        ? "Jerarquía " + caption : s(h.hry_cap) || s(h.hry_nam);
                    const hName = ident(hCap);
                    const hIdx = drHierarchies.length + 1;
                    const lvls = lv.map((l, i) => {
                        const lc = s(l.lvl_cap) || s(l.lvl_nam) || ("Nivel " + (i + 1));
                        const an = ident(name + "_H" + hIdx + "_N" + (i + 1));
                        const tn = ident(an + "_TXT");
                        const sapInfo = { hry: hu, lvl: s(l.lvl_unam), level: i + 1, hier: hName, internal: true };
                        attributes.push({ name: an, alias: lc, dataType: "STRING", isKey: false, enabled: true,
                            sap: Object.assign({ kind: "hlevel" }, sapInfo) });
                        attributes.push({ name: tn, alias: lc + " (texto)", dataType: "STRING", isKey: false, enabled: true,
                            sap: Object.assign({ kind: "htext" }, sapInfo) });
                        return { attribute: an, textAttribute: tn, caption: lc, unam: s(l.lvl_unam) };
                    });
                    drHierarchies.push({
                        name: hName,
                        levels: lvls.map(l => ({ attribute: l.attribute, textAttribute: l.textAttribute })),
                        sap: { hry: hu, levels: lvls.map(l => l.unam) }
                    });
                    sapHierarchies.push({ name: hCap, uniqueName: hu, levels: lvls.map(l => l.caption) });
                });
                fields.push({
                    name, alias: caption, dataType: "STRING", type: "DIMENSION", enabled: true,
                    aggregation: "SUM", format: "Auto",
                    relProject: "", relDataset: "", relTable: "",
                    attributes, hierarchies: drHierarchies, sapHierarchies,
                    textAttribute: txtName, calcMembers: {},
                    sap: { dim: dimUnam }
                });
            });

            (meta.measures || []).forEach(m => {
                const unam = s(m.mes_unam);
                if (!unam) return;
                const caption = s(m.mes_cap) || s(m.mes_nam) || unam;
                fields.push({
                    name: ident(caption, s(m.mes_nam)), alias: caption, dataType: "FLOAT", type: "MEASURE", enabled: true,
                    aggregation: "SUM", format: "Auto",
                    relProject: "", relDataset: "", relTable: "", attributes: [], hierarchies: [],
                    sap: { measure: unam }
                });
            });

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

            const cube = s(meta.cube) || s(defs.cube);
            return {
                source: "sap",
                readOnly: true,
                fact: { project: s(meta.catalog) || cube.split("/")[0], dataset: "SAP", table: query },
                fields,
                sap: {
                    connectionId,
                    connectionName: conn ? conn.name : "",
                    query,
                    cube,
                    description: s(description),
                    variables,
                    globalParameters: defs.globalParameters || null,
                    openedAt: new Date().toISOString()
                }
            };
        }
    };

    window.S4 = S4;
})();
