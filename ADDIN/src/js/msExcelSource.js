/**
 * ============================================================
 * EPM ADD-IN — EXCEL / SHAREPOINT (MSX)
 * ============================================================
 * Motor «Excel / SharePoint»: tablas de Excel guardados en OneDrive o
 * SharePoint y listas de SharePoint, consultadas con SQL dentro del propio
 * navegador (DuckDB-WASM). No hay pasarela: los datos van de Microsoft
 * (Graph) a la memoria del panel y no se guardan en disco.
 *
 * No depende de Office.js: el mismo módulo sirve en una web.
 *
 * Login: OAuth 2.0 + PKCE contra Microsoft Entra ID (cliente público,
 * app registrada como "Single-page application"), igual que js/fabric.js.
 * Permisos delegados de Graph: Files.Read.All y Sites.Read.All.
 *
 * Jerarquía (3 niveles, como los demás motores):
 *   Nivel 1 = sitio de SharePoint, o "me" (Mi OneDrive)
 *   Nivel 2 = libro Excel ("<driveId>/<itemId>") o "lists" (listas del sitio)
 *   Tabla   = tabla de Excel (nombre) o lista de SharePoint (nombre)
 *   SQL     = "msx|<nivel1>|<nivel2>"."<tabla>"
 * El nombre del esquema lleva los dos niveles: antes de ejecutar un SQL se
 * buscan esas referencias y se cargan en DuckDB las tablas que falten.
 *
 * Datos: se descargan una vez por sesión (al primer uso) y se quedan en
 * memoria. clearData() los olvida (cerrar sesión, reconectar).
 */
const MSX = {
    KEY: "sharepoint",
    CFG_KEY: "msx_config",
    TOKEN_KEY: "msx_access_token",
    EXPIRES_KEY: "msx_token_expires",
    REFRESH_KEY: "msx_refresh_token",
    ACCOUNT_KEY: "msx_account",
    VERIFIER_KEY: "msx_pkce_verifier",
    STATE_KEY: "msx_oauth_state",

    GRAPH: "https://graph.microsoft.com/v1.0",
    SCOPES: "https://graph.microsoft.com/Files.Read.All https://graph.microsoft.com/Sites.Read.All offline_access openid profile",
    LISTS_ID: "lists",
    ME_ID: "me",
    SCHEMA_PREFIX: "msx|",

    // Librerías que se cargan solo al usar este motor
    DUCKDB_VERSION: "1.33.1-dev57.0",
    DUCKDB_MODULE_URL: "",
    DUCKDB_BUNDLES: null,
    XLSX_URL: "js/vendor/xlsx.full.min.js",

    // ---------------------------------------------------------
    // Configuración de la conexión (no sensible)
    // ---------------------------------------------------------
    normalizeConfig(cfg) {
        const c = cfg || {};
        return {
            tenant: String(c.tenant || "").trim(),
            clientId: String(c.clientId || "").trim()
        };
    },

    clientIdFor(cfg) {
        const c = this.normalizeConfig(cfg);
        const dc = (typeof DracoConfig !== "undefined") ? DracoConfig : {};
        return c.clientId || dc.msGraphClientId || dc.fabricClientId || "";
    },

    validateConfig(cfg) {
        const id = this.clientIdFor(cfg);
        if (!id || /^TU_/.test(id)) {
            return "Falta el ID de aplicación (cliente) de Entra ID: indícalo en la conexión o en js/config.js (msGraphClientId).";
        }
        return null;
    },

    /** Guarda la configuración activa. Si cambia el tenant o la app, la sesión anterior ya no vale. */
    setConfig(cfg) {
        const next = this.normalizeConfig(cfg);
        let prev = null;
        try { prev = localStorage.getItem(this.CFG_KEY); } catch (e) { /* sin acceso */ }
        if (prev && prev !== JSON.stringify(next)) this.fullLogout();
        try { localStorage.setItem(this.CFG_KEY, JSON.stringify(next)); } catch (e) { /* sin acceso */ }
    },

    getConfig() {
        try { return this.normalizeConfig(JSON.parse(localStorage.getItem(this.CFG_KEY) || "{}")); } catch (e) { return this.normalizeConfig({}); }
    },

    tenantSegment() {
        const dc = (typeof DracoConfig !== "undefined") ? DracoConfig : {};
        return this.getConfig().tenant || dc.msGraphTenant || "organizations";
    },

    authorizeUrl() {
        return "https://login.microsoftonline.com/" + encodeURIComponent(this.tenantSegment()) + "/oauth2/v2.0/authorize";
    },

    tokenUrl() {
        return "https://login.microsoftonline.com/" + encodeURIComponent(this.tenantSegment()) + "/oauth2/v2.0/token";
    },

    // ---------------------------------------------------------
    // Sesión. El token de acceso vive en sessionStorage; el refresh token
    // en localStorage (como js/fabric.js) para no pedir login en cada
    // apertura de Excel. Nunca se guarda nada en el libro.
    // ---------------------------------------------------------
    _ss() { try { return window.sessionStorage; } catch (e) { return null; } },
    _ls() { try { return window.localStorage; } catch (e) { return null; } },

    getToken() {
        const s = this._ss();
        if (!s) return null;
        const t = s.getItem(this.TOKEN_KEY);
        const e = parseInt(s.getItem(this.EXPIRES_KEY) || "0", 10);
        return (t && e && Date.now() < e) ? t : null;
    },

    getExpiresAt() {
        const s = this._ss();
        const e = s ? parseInt(s.getItem(this.EXPIRES_KEY) || "0", 10) : 0;
        return isNaN(e) ? 0 : e;
    },

    _hasRefresh() {
        const l = this._ls();
        return !!(l && l.getItem(this.REFRESH_KEY));
    },

    isConnected() {
        return !!this.getToken() || this._hasRefresh();
    },

    getAccountName() {
        const l = this._ls();
        return (l && l.getItem(this.ACCOUNT_KEY)) || "";
    },

    canWrite() { return false; },

    async validateSession() {
        if (!this.isConnected()) return false;
        try { await this.ensureToken(); return true; } catch (e) { return false; }
    },

    /** Cierra la sesión (tokens) y olvida los datos descargados */
    logout() {
        const s = this._ss();
        if (s) [this.TOKEN_KEY, this.EXPIRES_KEY].forEach(k => s.removeItem(k));
        this.clearData();
    },

    fullLogout() {
        this.logout();
        const l = this._ls();
        if (l) [this.REFRESH_KEY, this.ACCOUNT_KEY, this.VERIFIER_KEY, this.STATE_KEY].forEach(k => l.removeItem(k));
    },

    /** Al abrir el panel: renueva el token si hay refresh token */
    async resume() {
        if (this.getToken() || !this._hasRefresh()) return;
        try { await this.ensureToken(); } catch (e) { /* se pedirá login al conectar */ }
    },

    onSessionExpired(source) {
        this.fullLogout();
        const detail = { source: source || "", hadToken: true, provider: this.KEY };
        try { window.dispatchEvent(new CustomEvent("draco-session-expired", { detail })); } catch (e) { /* sin CustomEvent */ }
        try { if (typeof window.dracoSessionExpiredNotice === "function") window.dracoSessionExpiredNotice(detail); } catch (e) { /* sin aviso */ }
    },

    _storeTokens(data) {
        const s = this._ss(), l = this._ls();
        const ttl = (parseInt(data.expires_in || "3600", 10) - 60) * 1000;
        if (s) {
            s.setItem(this.TOKEN_KEY, data.access_token);
            s.setItem(this.EXPIRES_KEY, String(Date.now() + ttl));
        }
        // Entra rota el refresh token: se guarda siempre el último
        if (l && data.refresh_token) l.setItem(this.REFRESH_KEY, data.refresh_token);
        if (l && data.id_token) {
            try {
                const p = JSON.parse(atob(data.id_token.split(".")[1].replace(/-/g, "+").replace(/_/g, "/")));
                const name = p.preferred_username || p.upn || p.email || "";
                if (name) l.setItem(this.ACCOUNT_KEY, name);
            } catch (e) { /* id_token opcional */ }
        }
    },

    async _tokenRequest(fields) {
        const body = new URLSearchParams(Object.assign({ client_id: this.clientIdFor(this.getConfig()) }, fields));
        const res = await fetch(this.tokenUrl(), {
            method: "POST",
            headers: { "Content-Type": "application/x-www-form-urlencoded" },
            body: body.toString()
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok || data.error) {
            const desc = data.error_description || data.error || ("HTTP " + res.status);
            const err = new Error(/AADSTS65001|consent/i.test(desc)
                ? "Faltan permisos de Microsoft Graph (Files.Read.All y Sites.Read.All) en la app de Entra ID, o el consentimiento del administrador."
                : "Inicio de sesión de Microsoft: " + desc);
            err.code = "NO_AUTH";
            throw err;
        }
        this._storeTokens(data);
        return data.access_token;
    },

    /** Token válido, renovado con el refresh token si hace falta */
    async ensureToken() {
        const t = this.getToken();
        if (t) return t;
        const l = this._ls();
        const refresh = l && l.getItem(this.REFRESH_KEY);
        if (!refresh) {
            const err = new Error("No hay sesión de Microsoft (Excel / SharePoint). Conéctate en la pestaña Conexión.");
            err.code = "NO_AUTH";
            throw err;
        }
        try {
            return await this._tokenRequest({ grant_type: "refresh_token", refresh_token: refresh, scope: this.SCOPES });
        } catch (e) {
            this.onSessionExpired("refresh");
            throw e;
        }
    },

    // PKCE (igual que js/fabric.js)
    _random(len) {
        const arr = new Uint8Array(len || 64);
        crypto.getRandomValues(arr);
        return Array.from(arr, b => "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-._~"[b % 66]).join("");
    },

    async _challenge(verifier) {
        const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier));
        return btoa(String.fromCharCode(...new Uint8Array(digest))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
    },

    /** URL de login de Microsoft. redirectUri: página de vuelta (auth-callback-fabric.html). */
    async buildLoginUrl(cfg, redirectUri) {
        this.setConfig(cfg);
        const err = this.validateConfig(cfg);
        if (err) throw new Error(err);
        const verifier = this._random(64);
        const state = this._random(24);
        const l = this._ls();
        l.setItem(this.VERIFIER_KEY, verifier);
        l.setItem(this.STATE_KEY, state);
        l.setItem("msx_redirect_uri", redirectUri);
        return this.authorizeUrl() + "?" + new URLSearchParams({
            response_type: "code",
            client_id: this.clientIdFor(cfg),
            redirect_uri: redirectUri,
            response_mode: "query",
            scope: this.SCOPES,
            state,
            code_challenge: await this._challenge(verifier),
            code_challenge_method: "S256",
            prompt: "select_account"
        }).toString();
    },

    /** ¿Es la vuelta de un login iniciado por este módulo? */
    ownsState(state) {
        const l = this._ls();
        return !!(l && state && l.getItem(this.STATE_KEY) === state);
    },

    /** Respuesta de la página de vuelta: {status, code, state, error} */
    async acceptResponse(response) {
        if (!response || response.status !== "success" || !response.code) return false;
        const l = this._ls();
        const verifier = l.getItem(this.VERIFIER_KEY);
        if (!verifier || response.state !== l.getItem(this.STATE_KEY)) {
            throw new Error("Estado OAuth inválido. Reintenta el inicio de sesión.");
        }
        await this._tokenRequest({
            grant_type: "authorization_code",
            code: response.code,
            redirect_uri: l.getItem("msx_redirect_uri") || "",
            code_verifier: verifier,
            scope: this.SCOPES
        });
        [this.VERIFIER_KEY, this.STATE_KEY, "msx_redirect_uri"].forEach(k => l.removeItem(k));
        return true;
    },

    // Diálogos de Office: comparten la sesión con el panel
    exportForDialog() {
        const token = this.getToken();
        if (!token) return null;
        return { token, expires: this.getExpiresAt(), cfg: this.getConfig() };
    },

    importFromDialog(s) {
        if (!s || !s.token || !s.expires) return;
        // Sin setConfig: no debe cerrar la sesión del panel si su localStorage es compartido
        try { localStorage.setItem(this.CFG_KEY, JSON.stringify(this.normalizeConfig(s.cfg))); } catch (e) { /* sin acceso */ }
        const ss = this._ss();
        if (ss) {
            ss.setItem(this.TOKEN_KEY, s.token);
            ss.setItem(this.EXPIRES_KEY, String(s.expires));
            try { ss.setItem("draco_session_provider", this.KEY); } catch (e) { /* sin acceso */ }
        }
    },

    // ---------------------------------------------------------
    // Microsoft Graph
    // ---------------------------------------------------------
    async graph(pathOrUrl) {
        const url = /^https:/.test(pathOrUrl) ? pathOrUrl : this.GRAPH + pathOrUrl;
        const token = await this.ensureToken();
        const res = await fetch(url, { headers: { Authorization: "Bearer " + token } });
        if (res.status === 401) {
            this.onSessionExpired("query");
            throw new Error("La sesión de Microsoft ha caducado. Vuelve a conectar en la pestaña Conexión.");
        }
        const data = await res.json().catch(() => ({}));
        if (!res.ok) {
            const msg = (data.error && (data.error.message || data.error.code)) || ("HTTP " + res.status);
            const err = new Error("Microsoft Graph: " + msg);
            err.status = res.status;
            throw err;
        }
        return data;
    },

    /** Todas las páginas de una colección (@odata.nextLink) */
    async graphAll(path, max) {
        const limit = max || 5000;
        let out = [], next = path;
        while (next && out.length < limit) {
            const d = await this.graph(next);
            out = out.concat(d.value || []);
            next = d["@odata.nextLink"] || null;
        }
        return out;
    },

    // ---------------------------------------------------------
    // Metadatos: sitio > libro / «Listas» > tabla
    // ---------------------------------------------------------
    async listSites() {
        const out = [{ id: this.ME_ID, label: "Mi OneDrive" }];
        let sites = [];
        try {
            sites = await this.graphAll("/sites?search=*&$select=id,displayName,name,webUrl&$top=200", 1000);
        } catch (e) {
            sites = await this.graphAll("/me/followedSites?$select=id,displayName,name,webUrl", 1000).catch(() => []);
        }
        const seen = new Set();
        sites.forEach(s => {
            if (!s || !s.id || seen.has(s.id)) return;
            seen.add(s.id);
            out.push({ id: s.id, label: s.displayName || s.name || s.webUrl || s.id });
        });
        return out.sort((a, b) => (a.id === this.ME_ID ? -1 : b.id === this.ME_ID ? 1 : a.label.localeCompare(b.label)));
    },

    _isWorkbook(item) {
        return !!(item && item.file && /\.(xlsx|xlsm)$/i.test(item.name || ""));
    },

    _itemLabel(item, driveName) {
        const p = ((item.parentReference && item.parentReference.path) || "").replace(/^\/drive(s\/[^/]+)?\/root:?/, "").replace(/^\//, "");
        return (driveName ? driveName + "/" : "") + (p ? p + "/" : "") + item.name;
    },

    /** Libros Excel del sitio (o de Mi OneDrive) y, en un sitio, la entrada «Listas» */
    async listLevel2(siteId) {
        const sel = "$select=id,name,file,parentReference&$top=200";
        const out = [];
        if (siteId === this.ME_ID) {
            const items = await this.graphAll("/me/drive/root/search(q='.xls')?" + sel, 2000);
            const driveId = (items[0] && items[0].parentReference && items[0].parentReference.driveId) || "";
            items.filter(i => this._isWorkbook(i)).forEach(i => {
                out.push({ id: ((i.parentReference && i.parentReference.driveId) || driveId) + "/" + i.id, label: this._itemLabel(i, "") });
            });
        } else {
            const drives = await this.graphAll("/sites/" + encodeURIComponent(siteId) + "/drives?$select=id,name", 200);
            for (const d of drives) {
                let items = [];
                try { items = await this.graphAll("/drives/" + encodeURIComponent(d.id) + "/root/search(q='.xls')?" + sel, 2000); } catch (e) { items = []; }
                items.filter(i => this._isWorkbook(i)).forEach(i => {
                    out.push({ id: d.id + "/" + i.id, label: this._itemLabel(i, drives.length > 1 ? d.name : "") });
                });
            }
        }
        out.sort((a, b) => a.label.localeCompare(b.label));
        if (siteId !== this.ME_ID) out.unshift({ id: this.LISTS_ID, label: "Listas" });
        return out;
    },

    async listTables(siteId, level2Id) {
        if (level2Id === this.LISTS_ID) {
            const lists = await this._lists(siteId);
            return lists.map(l => ({ id: l.displayName, label: l.displayName }));
        }
        const wb = await this.loadWorkbook(level2Id);
        return Object.keys(wb.tables).sort().map(n => ({ id: n, label: n + " (" + wb.tables[n].sheet + ")" }));
    },

    /** Campos [{name, type}] con los tipos de Draco (STRING, INTEGER, FLOAT, DATE...) */
    async getTableFields(siteId, level2Id, table) {
        const t = await this.loadTable(siteId, level2Id, table);
        return t.columns.map(c => ({ name: c.name, type: c.drType }));
    },

    // ---------------------------------------------------------
    // Datos (en memoria, una vez por sesión)
    // ---------------------------------------------------------
    _workbooks: new Map(),   // "<driveId>/<itemId>" -> Promise<{tables}>
    _listData: new Map(),    // "<siteId>|<lista>"    -> Promise<tabla>
    _listCache: new Map(),   // siteId               -> Promise<[listas]>

    /** Olvida todo lo descargado y lo cargado en DuckDB (la próxima consulta lo vuelve a leer) */
    clearData() {
        this._workbooks.clear();
        this._listData.clear();
        this._listCache.clear();
        this._loaded = new Set();
        if (this._conn) {
            const old = this._conn;
            this._conn = null;
            this._dbPromise = null;
            Promise.resolve(old).then(c => { try { c.close(); } catch (e) { /* ya cerrada */ } }).catch(() => {});
        }
    },

    _splitItem(level2Id) {
        const i = String(level2Id || "").indexOf("/");
        if (i <= 0) throw new Error("Libro no válido: " + level2Id);
        return { driveId: level2Id.slice(0, i), itemId: level2Id.slice(i + 1) };
    },

    async _loadScript(src) {
        if (window.XLSX) return;
        await new Promise((resolve, reject) => {
            const s = document.createElement("script");
            s.src = src;
            s.onload = resolve;
            s.onerror = () => reject(new Error("No se pudo cargar " + src));
            document.head.appendChild(s);
        });
    },

    loadWorkbook(level2Id) {
        if (!this._workbooks.has(level2Id)) {
            const p = (async () => {
                const { driveId, itemId } = this._splitItem(level2Id);
                const meta = await this.graph("/drives/" + encodeURIComponent(driveId) + "/items/" + encodeURIComponent(itemId)
                    + "?$select=id,name,@microsoft.graph.downloadUrl");
                const url = meta["@microsoft.graph.downloadUrl"];
                if (!url) throw new Error("No se pudo leer «" + (meta.name || itemId) + "».");
                const res = await fetch(url);
                if (!res.ok) throw new Error("No se pudo descargar «" + meta.name + "» (HTTP " + res.status + ").");
                const buf = await res.arrayBuffer();
                await this._loadScript(this.XLSX_URL);
                const wb = this.parseWorkbook(buf);
                wb.name = meta.name;
                if (!Object.keys(wb.tables).length) {
                    throw new Error("«" + meta.name + "» no tiene tablas de Excel. Da formato de tabla (Insertar > Tabla) a los datos que quieras usar.");
                }
                return wb;
            })();
            p.catch(() => this._workbooks.delete(level2Id));
            this._workbooks.set(level2Id, p);
        }
        return this._workbooks.get(level2Id);
    },

    // ---------- Lectura del .xlsx (SheetJS + definiciones de tabla del zip) ----------
    _xmlAttrs(tag) {
        const out = {};
        String(tag).replace(/([\w:]+)="([^"]*)"/g, (m, k, v) => { out[k] = this._xmlText(v); return m; });
        return out;
    },

    _xmlText(s) {
        return String(s).replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, "\"").replace(/&apos;/g, "'")
            .replace(/&#(\d+);/g, (m, n) => String.fromCharCode(+n)).replace(/&#x([0-9a-f]+);/gi, (m, n) => String.fromCharCode(parseInt(n, 16)))
            .replace(/&amp;/g, "&");
    },

    _zipText(files, path) {
        const f = files[path];
        if (!f || !f.content) return "";
        return new TextDecoder("utf-8").decode(f.content instanceof Uint8Array ? f.content : new Uint8Array(f.content));
    },

    _resolvePath(baseDir, target) {
        if (target.charAt(0) === "/") return target.slice(1);
        const parts = (baseDir + "/" + target).split("/");
        const out = [];
        parts.forEach(p => { if (p === "..") out.pop(); else if (p && p !== ".") out.push(p); });
        return out.join("/");
    },

    _rels(files, relsPath, baseDir) {
        const out = {};
        const xml = this._zipText(files, relsPath);
        (xml.match(/<Relationship\b[^>]*>/g) || []).forEach(tag => {
            const a = this._xmlAttrs(tag);
            out[a.Id] = { type: a.Type || "", path: this._resolvePath(baseDir, a.Target || "") };
        });
        return out;
    },

    /**
     * {tables: {nombre: {sheet, columns:[{name, sqlType, drType}], rows:[[...]]}}}
     * Solo las tablas de Excel (Insertar > Tabla), con su nombre visible.
     */
    parseWorkbook(buffer) {
        const X = window.XLSX;
        const wb = X.read(new Uint8Array(buffer), { type: "array", bookFiles: true, cellNF: true, cellDates: false, dense: false });
        const files = wb.files || {};
        // hoja -> fichero xl/worksheets/sheetN.xml
        const wbRels = this._rels(files, "xl/_rels/workbook.xml.rels", "xl");
        const sheetPath = {};
        (this._zipText(files, "xl/workbook.xml").match(/<sheet\b[^>]*>/g) || []).forEach(tag => {
            const a = this._xmlAttrs(tag);
            const rel = wbRels[a["r:id"]];
            if (rel) sheetPath[a.name] = rel.path;
        });
        const tables = {};
        Object.keys(sheetPath).forEach(sheetName => {
            const p = sheetPath[sheetName];
            const dir = p.slice(0, p.lastIndexOf("/"));
            const relsPath = dir + "/_rels/" + p.slice(p.lastIndexOf("/") + 1) + ".rels";
            const rels = this._rels(files, relsPath, dir);
            Object.keys(rels).filter(id => /\/table$/.test(rels[id].type)).forEach(id => {
                const xml = this._zipText(files, rels[id].path);
                const head = (xml.match(/<table\b[^>]*>/) || [""])[0];
                if (!head) return;
                const a = this._xmlAttrs(head);
                const names = (xml.match(/<tableColumn\b[^>]*>/g) || []).map(t => this._xmlAttrs(t).name || "");
                const name = a.displayName || a.name;
                tables[name] = this._readTable(X, wb.Sheets[sheetName], sheetName, a, names);
            });
        });
        return { tables };
    },

    _readTable(X, ws, sheetName, attrs, headerNames) {
        const range = X.utils.decode_range(attrs.ref);
        const headerRows = attrs.headerRowCount === "0" ? 0 : 1;
        const totalRows = parseInt(attrs.totalsRowCount || "0", 10) || (attrs.totalsRowShown === "1" && attrs.totalsRowCount ? 1 : 0);
        const nCols = range.e.c - range.s.c + 1;
        const cols = [];
        const used = new Set();
        for (let c = 0; c < nCols; c++) {
            let n = String(headerNames[c] || ("Columna" + (c + 1))).trim() || ("Columna" + (c + 1));
            let u = n, k = 2;
            while (used.has(u.toLowerCase())) u = n + "_" + (k++);
            used.add(u.toLowerCase());
            cols.push({ name: u, kinds: new Set(), allInt: true, allMidnight: true });
        }
        const rows = [];
        for (let r = range.s.r + headerRows; r <= range.e.r - totalRows; r++) {
            const row = new Array(nCols).fill(null);
            let any = false;
            for (let c = 0; c < nCols; c++) {
                const cell = ws ? ws[X.utils.encode_cell({ r, c: range.s.c + c })] : null;
                const v = this._cellValue(X, cell, cols[c]);
                if (v !== null) { row[c] = v; any = true; }
            }
            if (any) rows.push(row);
        }
        cols.forEach((col, i) => {
            const k = col.kinds;
            if (k.size === 1 && k.has("n")) {
                col.sqlType = "DOUBLE";
                col.drType = col.allInt ? "INTEGER" : "FLOAT";
            } else if (k.size === 1 && k.has("d")) {
                col.sqlType = col.allMidnight ? "DATE" : "TIMESTAMP";
                col.drType = col.allMidnight ? "DATE" : "DATETIME";
            } else if (k.size === 1 && k.has("b")) {
                col.sqlType = "BOOLEAN";
                col.drType = "BOOLEAN";
            } else {
                col.sqlType = "VARCHAR";
                col.drType = "STRING";
                // Mezcla de tipos: todo como texto
                if (k.size > 1) rows.forEach(r => { if (r[i] !== null) r[i] = r[i].t; });
            }
            if (col.sqlType === "TIMESTAMP") rows.forEach(r => { if (r[i] !== null) r[i] = r[i].ts; });
            else if (col.sqlType !== "VARCHAR") rows.forEach(r => { if (r[i] !== null) r[i] = r[i].v; });
            else if (k.size <= 1) rows.forEach(r => { if (r[i] !== null) r[i] = r[i].t; });
            delete col.kinds; delete col.allInt; delete col.allMidnight;
        });
        return { sheet: sheetName, columns: cols, rows };
    },

    /** Valor de una celda: {v: valor para su tipo, t: texto} o null. Anota el tipo en col. */
    _cellValue(X, cell, col) {
        if (!cell || cell.v === undefined || cell.v === null || cell.t === "z") return null;
        if (cell.t === "e") return null;   // #N/A, #DIV/0!...
        if (cell.t === "s" || cell.t === "str") {
            const s = String(cell.v);
            if (s === "") return null;
            col.kinds.add("s");
            return { v: s, t: s };
        }
        if (cell.t === "b") {
            col.kinds.add("b");
            return { v: !!cell.v, t: cell.v ? "TRUE" : "FALSE" };
        }
        if (cell.t === "n") {
            if (cell.z && X.SSF.is_date(cell.z)) {
                const d = X.SSF.parse_date_code(cell.v);
                if (d) {
                    const pad = n => String(n).padStart(2, "0");
                    const day = d.y + "-" + pad(d.m) + "-" + pad(d.d);
                    const sec = Math.round(d.S || 0);
                    const midnight = !d.H && !d.M && !sec;
                    if (!midnight) col.allMidnight = false;
                    col.kinds.add("d");
                    const ts = day + " " + pad(d.H || 0) + ":" + pad(d.M || 0) + ":" + pad(sec);
                    return { v: midnight ? day : ts, t: midnight ? day : ts, ts };
                }
            }
            col.kinds.add("n");
            if (!Number.isInteger(cell.v)) col.allInt = false;
            return { v: cell.v, t: String(cell.v) };
        }
        const s = String(cell.v);
        col.kinds.add("s");
        return { v: s, t: s };
    },

    // ---------- Listas de SharePoint ----------
    _lists(siteId) {
        if (!this._listCache.has(siteId)) {
            const p = this.graphAll("/sites/" + encodeURIComponent(siteId) + "/lists?$select=id,displayName,list&$top=200", 2000)
                .then(ls => ls.filter(l => l.list && !l.list.hidden && l.list.template !== "documentLibrary")
                    .sort((a, b) => a.displayName.localeCompare(b.displayName)));
            p.catch(() => this._listCache.delete(siteId));
            this._listCache.set(siteId, p);
        }
        return this._listCache.get(siteId);
    },

    // Columnas de sistema que no aportan nada en un informe
    _LIST_SKIP: /^(ContentType|Attachments|Edit|LinkTitle.*|DocIcon|ItemChildCount|FolderChildCount|AppAuthor|AppEditor|ComplianceAssetId|_.*)$/,

    _listColumnType(col) {
        if (col.number || col.currency) return { sqlType: "DOUBLE", drType: "FLOAT" };
        if (col.boolean) return { sqlType: "BOOLEAN", drType: "BOOLEAN" };
        if (col.dateTime) {
            return col.dateTime.format === "dateOnly" ? { sqlType: "DATE", drType: "DATE" } : { sqlType: "TIMESTAMP", drType: "DATETIME" };
        }
        if (col.calculated) {
            const t = col.calculated.outputType;
            if (t === "number" || t === "currency") return { sqlType: "DOUBLE", drType: "FLOAT" };
            if (t === "boolean") return { sqlType: "BOOLEAN", drType: "BOOLEAN" };
            if (t === "dateTime") return { sqlType: "TIMESTAMP", drType: "DATETIME" };
        }
        return { sqlType: "VARCHAR", drType: "STRING" };
    },

    _loadList(siteId, listName) {
        const key = siteId + "|" + listName;
        if (!this._listData.has(key)) {
            const p = (async () => {
                const lists = await this._lists(siteId);
                const list = lists.find(l => l.displayName === listName) || lists.find(l => l.displayName.toLowerCase() === String(listName).toLowerCase());
                if (!list) throw new Error("La lista «" + listName + "» no existe en el sitio o no tienes acceso.");
                const base = "/sites/" + encodeURIComponent(siteId) + "/lists/" + encodeURIComponent(list.id);
                const colsRaw = await this.graphAll(base + "/columns", 2000);
                const used = new Set();
                const columns = colsRaw.filter(c => !c.hidden && !this._LIST_SKIP.test(c.name) && (!c.readOnly || /^(Title|ID|Created|Modified|Author|Editor)$/.test(c.name)))
                    .map(c => {
                        let n = c.displayName || c.name, u = n, k = 2;
                        while (used.has(u.toLowerCase())) u = n + "_" + (k++);
                        used.add(u.toLowerCase());
                        const person = !!(c.personOrGroup || c.lookup);
                        return Object.assign({ name: u, key: c.name, person }, person ? { sqlType: "VARCHAR", drType: "STRING" } : this._listColumnType(c));
                    });
                const items = await this.graphAll(base + "/items?expand=fields&$top=999", 1000000);
                const rows = items.map(it => columns.map(c => {
                    const f = it.fields || {};
                    let v = f[c.key];
                    if ((v === undefined || v === null) && c.person) v = f[c.key + "LookupId"];
                    if (c.key === "ID" && (v === undefined || v === null)) v = it.id;
                    if (v === undefined || v === null || v === "") return null;
                    if (Array.isArray(v)) v = v.map(x => (x && typeof x === "object") ? (x.LookupValue || x.Email || x.LookupId || "") : x).join("; ");
                    else if (typeof v === "object") v = v.LookupValue || v.Email || v.LookupId || JSON.stringify(v);
                    if (c.sqlType === "DOUBLE") { const n = Number(v); return isFinite(n) ? n : null; }
                    if (c.sqlType === "BOOLEAN") return v === true || v === "true" || v === 1 || v === "1";
                    if (c.sqlType === "DATE") return String(v).slice(0, 10);
                    if (c.sqlType === "TIMESTAMP") return String(v).replace("T", " ").replace(/Z$/, "").slice(0, 19);
                    return String(v);
                }));
                columns.forEach(c => { delete c.key; delete c.person; });
                return { sheet: list.displayName, columns, rows };
            })();
            p.catch(() => this._listData.delete(key));
            this._listData.set(key, p);
        }
        return this._listData.get(key);
    },

    /** Tabla (columnas y filas) de un libro o de una lista */
    async loadTable(siteId, level2Id, table) {
        if (level2Id === this.LISTS_ID) return this._loadList(siteId, table);
        const wb = await this.loadWorkbook(level2Id);
        const t = wb.tables[table] || wb.tables[Object.keys(wb.tables).find(n => n.toLowerCase() === String(table).toLowerCase())];
        if (!t) throw new Error("La tabla «" + table + "» no existe en «" + wb.name + "».");
        return t;
    },

    // ---------------------------------------------------------
    // SQL (DuckDB-WASM)
    // ---------------------------------------------------------
    quoteIdent(name) {
        return '"' + String(name).replace(/"/g, '""') + '"';
    },

    qualify(c1, c2, table) {
        return this.quoteIdent(this.SCHEMA_PREFIX + c1 + "|" + c2) + "." + this.quoteIdent(table);
    },

    /** Referencias "msx|nivel1|nivel2"."tabla" que aparecen en un SQL */
    tableRefs(sql) {
        const re = /"msx\|((?:[^"]|"")*)"\s*\.\s*"((?:[^"]|"")*)"/g;
        const out = [];
        const seen = new Set();
        let m;
        while ((m = re.exec(String(sql)))) {
            const schema = m[1].replace(/""/g, '"');
            const table = m[2].replace(/""/g, '"');
            const i = schema.indexOf("|");
            if (i < 0) continue;
            const ref = { c1: schema.slice(0, i), c2: schema.slice(i + 1), table };
            const k = schema + "\u0000" + table;
            if (!seen.has(k)) { seen.add(k); out.push(ref); }
        }
        return out;
    },

    /** Conexión de DuckDB (se crea al primer uso). Se puede sustituir en pruebas con _createDb. */
    async db() {
        if (!this._dbPromise) {
            this._dbPromise = (this._createDb ? this._createDb() : this._createBrowserDb());
            this._dbPromise.catch(() => { this._dbPromise = null; });
            this._conn = this._dbPromise;
        }
        return this._dbPromise;
    },

    async _createBrowserDb() {
        // DuckDB-WASM desde jsDelivr (unos 30 MB la primera vez; luego lo guarda el navegador).
        // DUCKDB_MODULE_URL / DUCKDB_BUNDLES permiten servirlo desde otro sitio.
        const url = this.DUCKDB_MODULE_URL || ("https://cdn.jsdelivr.net/npm/@duckdb/duckdb-wasm@" + this.DUCKDB_VERSION + "/+esm");
        const duckdb = await import(url);
        const bundle = await duckdb.selectBundle(this.DUCKDB_BUNDLES || duckdb.getJsDelivrBundles());
        const workerUrl = URL.createObjectURL(new Blob(['importScripts("' + bundle.mainWorker + '");'], { type: "text/javascript" }));
        const worker = new Worker(workerUrl);
        const db = new duckdb.AsyncDuckDB(new duckdb.VoidLogger(), worker);
        await db.instantiate(bundle.mainModule, bundle.pthreadWorker);
        URL.revokeObjectURL(workerUrl);
        const conn = await db.connect();
        conn._db = db;
        return conn;
    },

    _loaded: new Set(),
    INSERT_BATCH: 2000,

    /** Carga en DuckDB las tablas que use el SQL y aún no estén */
    async ensureTables(sql) {
        const conn = await this.db();
        for (const ref of this.tableRefs(sql)) {
            const schema = this.SCHEMA_PREFIX + ref.c1 + "|" + ref.c2;
            const key = schema + "\u0000" + ref.table;
            if (this._loaded.has(key)) continue;
            const t = await this.loadTable(ref.c1, ref.c2, ref.table);
            await conn.query("CREATE SCHEMA IF NOT EXISTS " + this.quoteIdent(schema));
            const cols = t.columns.map(c => this.quoteIdent(c.name) + " " + c.sqlType).join(", ");
            const target = this.quoteIdent(schema) + "." + this.quoteIdent(ref.table);
            await conn.query("CREATE OR REPLACE TABLE " + target + " (" + cols + ")");
            // INSERT ... VALUES por bloques: no necesita extensiones de DuckDB
            // (read_json se descargaría la extensión JSON de internet).
            const lit = (v, c) => {
                if (v === null || v === undefined) return "NULL";
                if (c.sqlType === "DOUBLE") return isFinite(v) ? String(v) : "NULL";
                if (c.sqlType === "BOOLEAN") return v ? "TRUE" : "FALSE";
                const s = "'" + String(v).replace(/'/g, "''") + "'";
                return c.sqlType === "VARCHAR" ? s : c.sqlType + " " + s;
            };
            for (let i = 0; i < t.rows.length; i += this.INSERT_BATCH) {
                const chunk = t.rows.slice(i, i + this.INSERT_BATCH)
                    .map(r => "(" + t.columns.map((c, j) => lit(r[j], c)).join(", ") + ")");
                await conn.query("INSERT INTO " + target + " VALUES " + chunk.join(", "));
            }
            this._loaded.add(key);
        }
        return conn;
    },

    /** Ejecuta SQL: {columns:[{name, type}], rows:[[texto]]} (valores como los da BigQuery) */
    async execute(sql) {
        const conn = await this.ensureTables(sql);
        const statement = String(sql || "").replace(/;\s*$/, "");
        let res;
        try {
            res = await conn.query(statement);
        } catch (e) {
            throw new Error("Excel / SharePoint (DuckDB): " + (e && e.message ? e.message : e));
        }
        const fields = res.schema.fields;
        const columns = fields.map(f => ({ name: f.name, type: String(f.type) }));
        const rows = [];
        const n = res.numRows;
        const vecs = fields.map((f, i) => res.getChildAt(i));
        for (let r = 0; r < n; r++) {
            rows.push(vecs.map((v, i) => this._text(v.get(r), fields[i].type)));
        }
        return { columns, rows };
    },

    /** Valor de Arrow -> texto, como los devuelve BigQuery (fechas ISO, números sin formato) */
    _text(v, type) {
        if (v === null || v === undefined) return null;
        const t = String(type);
        const pad = n => String(n).padStart(2, "0");
        const iso = (ms, withTime) => {
            const d = new Date(Number(ms));
            const day = d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
            return withTime ? day + " " + pad(d.getUTCHours()) + ":" + pad(d.getUTCMinutes()) + ":" + pad(d.getUTCSeconds()) : day;
        };
        if (/^Date/.test(t)) return iso(v, false);
        if (/^Timestamp/.test(t)) return iso(v, true);
        if (/^Decimal/.test(t)) return this._decimal(v, type.scale || 0);
        if (typeof v === "bigint") return v.toString();
        if (typeof v === "number") return String(v);
        if (typeof v === "boolean") return v ? "true" : "false";
        if (v && typeof v.toArray === "function") return JSON.stringify(Array.from(v.toArray(), x => (typeof x === "bigint" ? Number(x) : x)));
        return String(v);
    },

    _decimal(v, scale) {
        let words = v;
        if (!(words instanceof Uint32Array)) {
            if (typeof v === "bigint") words = null;
            else if (v && v.buffer) words = new Uint32Array(v.buffer, v.byteOffset, Math.floor(v.byteLength / 4));
        }
        let big;
        if (typeof v === "bigint") big = v;
        else {
            big = 0n;
            for (let i = words.length - 1; i >= 0; i--) big = (big << 32n) + BigInt(words[i]);
            const bits = BigInt(words.length * 32);
            if (words[words.length - 1] & 0x80000000) big -= (1n << bits);
        }
        if (!scale) return big.toString();
        const neg = big < 0n;
        let s = (neg ? -big : big).toString().padStart(scale + 1, "0");
        s = s.slice(0, s.length - scale) + "." + s.slice(s.length - scale);
        return (neg ? "-" : "") + s.replace(/\.?0+$/, "");
    },

    /** Mismo texto JSON que jobs.query de BigQuery (lo que leen los parsers del informe) */
    async runQueryRaw(sql) {
        const { columns, rows } = await this.execute(sql);
        return JSON.stringify({
            kind: "draco#msxQueryResponse",
            schema: { fields: columns.map(c => ({ name: c.name, type: c.type })) },
            rows: rows.map(r => ({ f: r.map(v => ({ v })) })),
            totalRows: String(rows.length),
            jobComplete: true
        }, null, 2);
    },

    /** {fields:[{name}], rows:[{col: valor}]} como BQ.runQuerySql */
    async runQuerySql(sql) {
        const { columns, rows } = await this.execute(sql);
        const names = columns.map(c => c.name);
        return {
            fields: names.map(name => ({ name })),
            rows: rows.map(r => {
                const o = {};
                names.forEach((n, i) => { o[n] = r[i]; });
                return o;
            })
        };
    }
};

if (typeof window !== "undefined") window.MSX = MSX;
if (typeof module !== "undefined" && module.exports) module.exports = MSX;
