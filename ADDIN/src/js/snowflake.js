/**
 * ============================================================
 * EPM ADD-IN — CLIENTE SNOWFLAKE (vía SNOWFLAKE-GATEWAY)
 * ============================================================
 * Snowflake no admite CORS: el add-in no habla con *.snowflakecomputing.com,
 * habla con la pasarela (SNOWFLAKE-GATEWAY/), que en producción despliega el
 * cliente en SU infraestructura (su nube o Snowpark Container Services) y en
 * pruebas puede ser un Cloudflare Worker. La pasarela solo reenvía la SQL API
 * y el canje de tokens OAuth de las cuentas que tiene permitidas.
 *
 * Misma interfaz de sesión que BQ/DBX (getToken, isConnected, getExpiresAt,
 * isAuthError, onSessionExpired, validateSession, logout...) para que el
 * resto del add-in trate igual a los motores a través de Provider.session().
 *
 * Autenticación (config.authMode de la conexión):
 *   "oauth"  Producción. OAuth de Snowflake (Authorization Code + PKCE,
 *            cliente PÚBLICO de una SECURITY INTEGRATION del cliente). La
 *            página de login es la del propio Snowflake; el canje del código
 *            y la renovación pasan por la pasarela (CORS).
 *   "pat"    SOLO PRUEBAS (DracoConfig.allowSnowflakePat). Programmatic
 *            Access Token de Snowflake.
 *
 * SEGURIDAD:
 *   - El access token (10 min en Snowflake) vive en sessionStorage, con
 *     respaldo en localStorage hasta su caducidad para el ribbon/diálogos.
 *   - El refresh token y el PAT recordado se guardan CIFRADOS (AES-GCM 256)
 *     con una CryptoKey NO exportable en IndexedDB: ningún script puede leer
 *     la clave, solo usarla en este perfil de este equipo.
 *   - Nada viaja por la URL ni se guarda en el .xlsx.
 */
const SF = {
    TOKEN_KEY: "sf_access_token",
    EXPIRES_KEY: "sf_token_expires",
    MODE_KEY: "sf_auth_mode",
    CFG_KEY: "sf_active_config",               // config no sensible de la conexión activa
    SECRET_PREFIX: "sf_secret_enc:",           // + tipo + cuenta: refresh token / PAT cifrados
    IDB: "draco-secure",
    IDB_KEY: "sf-secret",
    PAT_HOURS: 8,
    QUERY_MAX_WAIT_MS: 10 * 60 * 1000,
    _pending: null,                            // {state, verifier, cfg, redirectUri}
    _refreshing: null,

    // ---------------------------------------------------------
    // Configuración
    // ---------------------------------------------------------
    patAllowed() {
        return !!(typeof DracoConfig !== "undefined" && DracoConfig.allowSnowflakePat === true);
    },

    normalizeGateway(url) {
        return String(url || "").trim().replace(/\/+$/, "");
    },

    /** "https://xy.snowflakecomputing.com", "ORG-ACCT" o "xy12345.eu-west-1" -> identificador de cuenta */
    normalizeAccount(v) {
        let s = String(v || "").trim();
        s = s.replace(/^https?:\/\//i, "").replace(/\/.*$/, "").replace(/\.snowflakecomputing\.com$/i, "");
        return s;
    },

    normalizeConfig(cfg) {
        const c = cfg || {};
        return {
            authMode: c.authMode === "pat" && this.patAllowed() ? "pat" : "oauth",
            gatewayUrl: this.normalizeGateway(c.gatewayUrl),
            account: this.normalizeAccount(c.account),
            warehouse: String(c.warehouse || "").trim(),
            role: String(c.role || "").trim(),
            database: String(c.database || "").trim(),
            oauthClientId: String(c.oauthClientId || "").trim()
        };
    },

    clientIdFor(cfg) {
        const c = this.normalizeConfig(cfg);
        return c.oauthClientId || (typeof DracoConfig !== "undefined" ? DracoConfig.snowflakeClientId || "" : "");
    },

    /** Devuelve un texto de error o null si la configuración es válida. */
    validateConfig(cfg) {
        if (cfg && cfg.authMode === "pat" && !this.patAllowed()) {
            return "En producción solo se admite el inicio de sesión de Snowflake: edita la conexión.";
        }
        const c = this.normalizeConfig(cfg);
        if (/\.snowflakecomputing\.com/i.test(c.gatewayUrl)) {
            return "Esa es la URL de la cuenta de Snowflake, no la de la pasarela. Snowflake no deja llamarle desde Excel: " +
                "despliega SNOWFLAKE-GATEWAY y pon aquí SU dirección.";
        }
        if (!/^https:\/\/[^\s/?#]+(\/[^\s?#]*)?$/i.test(c.gatewayUrl)
            && !/^http:\/\/localhost(:\d+)?(\/[^\s?#]*)?$/i.test(c.gatewayUrl)) {
            return "Indica la URL (https://...) de la pasarela de Snowflake.";
        }
        if (!/^[a-z0-9][a-z0-9_-]{0,80}(\.[a-z0-9-]{1,40}){0,3}$/i.test(c.account)) {
            return "Indica el identificador de la cuenta de Snowflake (p. ej. MIORG-MICUENTA).";
        }
        if (!c.warehouse) return "Indica el warehouse de Snowflake con el que se lanzan las consultas.";
        if (c.authMode === "oauth" && !this.clientIdFor(c)) {
            return "Indica el client ID de OAuth (SECURITY INTEGRATION de Snowflake del cliente).";
        }
        return null;
    },

    setConfig(cfg) {
        const c = this.normalizeConfig(cfg);
        const prev = this.getConfig();
        // Otra cuenta u otra pasarela: el token anterior no vale ahí.
        if (prev.account && (prev.account.toLowerCase() !== c.account.toLowerCase() || prev.gatewayUrl !== c.gatewayUrl)) {
            this.logout();
        }
        const s = JSON.stringify(c);
        try { localStorage.setItem(this.CFG_KEY, s); } catch (e) { /* sin acceso */ }
        try { sessionStorage.setItem(this.CFG_KEY, s); } catch (e) { /* sin acceso */ }
    },

    getConfig() {
        try {
            return this.normalizeConfig(JSON.parse(sessionStorage.getItem(this.CFG_KEY) || localStorage.getItem(this.CFG_KEY) || "null"));
        } catch (e) { return this.normalizeConfig(null); }
    },

    getGateway() { return this.getConfig().gatewayUrl; },

    // ---------------------------------------------------------
    // Token (mismo esquema que DBX)
    // ---------------------------------------------------------
    _store() { return window.sessionStorage; },
    _local() { try { return window.localStorage; } catch (e) { return null; } },

    setToken(token, expiresAt, mode) {
        const m = mode || "oauth";
        this._store().setItem(this.TOKEN_KEY, token);
        this._store().setItem(this.EXPIRES_KEY, String(expiresAt));
        this._store().setItem(this.MODE_KEY, m);
        const ls = this._local();
        if (ls && m !== "pat") {
            try { ls.setItem(this.TOKEN_KEY, token); ls.setItem(this.EXPIRES_KEY, String(expiresAt)); ls.setItem(this.MODE_KEY, m); } catch (e) { /* sin acceso */ }
        }
    },

    _rehydrate() {
        const ls = this._local();
        if (!ls || this._store().getItem(this.TOKEN_KEY)) return;
        try {
            const t = ls.getItem(this.TOKEN_KEY), e = ls.getItem(this.EXPIRES_KEY);
            if (t && e && Date.now() < parseInt(e, 10)) {
                this._store().setItem(this.TOKEN_KEY, t);
                this._store().setItem(this.EXPIRES_KEY, e);
                this._store().setItem(this.MODE_KEY, ls.getItem(this.MODE_KEY) || "oauth");
            }
        } catch (err) { /* sin acceso */ }
    },

    getToken() {
        this._rehydrate();
        const token = this._store().getItem(this.TOKEN_KEY);
        const expires = this._store().getItem(this.EXPIRES_KEY);
        if (!token || !expires || Date.now() >= parseInt(expires, 10)) return null;
        return token;
    },

    getExpiresAt() {
        this._rehydrate();
        const e = parseInt(this._store().getItem(this.EXPIRES_KEY) || "0", 10);
        return isNaN(e) ? 0 : e;
    },

    _mode() { return this._store().getItem(this.MODE_KEY) || "oauth"; },

    /** Conectado = token válido, o sesión OAuth renovable (refresh token cifrado). */
    isConnected() {
        const c = this.getConfig();
        if (!c.gatewayUrl || !c.account) return false;
        return !!this.getToken() || this.hasSecret("rt", c.account);
    },

    /** La planificación (escritura) en Snowflake aún no está implementada. */
    canWrite() { return false; },

    isAuthError(status) { return status === 401; },

    onSessionExpired(source) {
        const hadToken = !!this._store().getItem(this.TOKEN_KEY);
        if (source === "query") {
            const c = this.getConfig();
            this.forgetSecret(this._mode() === "pat" ? "pat" : "rt", c.account);
        }
        this.logout();
        const detail = { source: source || "", hadToken, provider: "snowflake" };
        try { window.dispatchEvent(new CustomEvent("draco-session-expired", { detail })); } catch (e) { /* sin CustomEvent */ }
        try { if (typeof window.dracoSessionExpiredNotice === "function") window.dracoSessionExpiredNotice(detail); } catch (e) { /* sin aviso */ }
    },

    authExpiredError() {
        const err = new Error("La sesión de Snowflake ha caducado. Vuelve a conectar en la pestaña Conexión.");
        err.code = "AUTH_EXPIRED";
        return err;
    },

    /** Sin consulta de prueba (encendería el warehouse): solo caducidad local. */
    async validateSession() {
        return this.isConnected();
    },

    logout() {
        [this.TOKEN_KEY, this.EXPIRES_KEY, this.MODE_KEY].forEach(k => {
            try { this._store().removeItem(k); } catch (e) { /* sin acceso */ }
        });
        const ls = this._local();
        if (ls) {
            try { ls.removeItem(this.TOKEN_KEY); ls.removeItem(this.EXPIRES_KEY); ls.removeItem(this.MODE_KEY); } catch (e) { /* sin acceso */ }
        }
    },

    /** Cerrar sesión de verdad: también olvida el refresh token y el PAT recordado. */
    fullLogout() {
        const c = this.getConfig();
        this.forgetSecret("rt", c.account);
        this.forgetSecret("pat", c.account);
        this.logout();
    },

    // ---------------------------------------------------------
    // Diálogos: comparten la sesión por la mensajería del Dialog API
    // ---------------------------------------------------------
    exportForDialog() {
        const token = this.getToken();
        if (!token) return null;
        return { token, expires: this.getExpiresAt(), mode: this._mode(), cfg: this.getConfig() };
    },

    importFromDialog(s) {
        if (!s || !s.token || !s.expires || !s.cfg) return;
        this.setConfig(s.cfg);
        this.setToken(s.token, s.expires, s.mode);
        try { sessionStorage.setItem("draco_session_provider", "snowflake"); } catch (e) { /* sin acceso */ }
    },

    // ---------------------------------------------------------
    // Secretos cifrados (refresh token / PAT recordado)
    // ---------------------------------------------------------
    rememberPatDays() {
        const d = typeof DracoConfig !== "undefined" ? Number(DracoConfig.rememberSnowflakePatDays) : 0;
        return isFinite(d) && d > 0 ? d : 0;
    },

    cryptoAvailable() {
        return !!(window.crypto && crypto.subtle && window.indexedDB);
    },

    canRememberPat() {
        return this.patAllowed() && this.rememberPatDays() > 0 && this.cryptoAvailable();
    },

    _secretKey(kind, account) {
        return this.SECRET_PREFIX + kind + ":" + String(account || "").toLowerCase();
    },

    _idb(mode, fn) {
        return new Promise((resolve, reject) => {
            const req = indexedDB.open(this.IDB, 1);
            req.onupgradeneeded = () => req.result.createObjectStore("keys");
            req.onerror = () => reject(req.error);
            req.onsuccess = () => {
                const db = req.result;
                const tx = db.transaction("keys", mode);
                const r = fn(tx.objectStore("keys"));
                tx.oncomplete = () => { db.close(); resolve(r && "result" in r ? r.result : undefined); };
                tx.onerror = () => { db.close(); reject(tx.error); };
            };
        });
    },

    async _cryptoKey(create) {
        let key = await this._idb("readonly", st => st.get(this.IDB_KEY));
        if (!key && create) {
            key = await crypto.subtle.generateKey({ name: "AES-GCM", length: 256 }, false, ["encrypt", "decrypt"]);
            await this._idb("readwrite", st => st.put(key, this.IDB_KEY));
        }
        return key || null;
    },

    hasSecret(kind, account) {
        try {
            const rec = JSON.parse(localStorage.getItem(this._secretKey(kind, account)) || "null");
            return !!(rec && rec.ct && Date.now() < Number(rec.exp));
        } catch (e) { return false; }
    },

    async saveSecret(kind, account, value, ttlMs) {
        if (!this.cryptoAvailable() || !value) return false;
        try {
            const key = await this._cryptoKey(true);
            const iv = crypto.getRandomValues(new Uint8Array(12));
            const ct = await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, new TextEncoder().encode(String(value)));
            const b64 = (buf) => btoa(String.fromCharCode.apply(null, new Uint8Array(buf)));
            localStorage.setItem(this._secretKey(kind, account), JSON.stringify({ v: 1, iv: b64(iv), ct: b64(ct), exp: Date.now() + ttlMs }));
            return true;
        } catch (e) {
            console.warn("[Draco] No se pudo guardar cifrado el secreto de Snowflake:", e);
            return false;
        }
    },

    async readSecret(kind, account) {
        try {
            const rec = JSON.parse(localStorage.getItem(this._secretKey(kind, account)) || "null");
            if (!rec || !rec.ct) return null;
            if (Date.now() >= Number(rec.exp)) { this.forgetSecret(kind, account); return null; }
            const key = await this._cryptoKey(false);
            if (!key) { this.forgetSecret(kind, account); return null; }
            const unb64 = (s) => Uint8Array.from(atob(s), c => c.charCodeAt(0));
            const pt = await crypto.subtle.decrypt({ name: "AES-GCM", iv: unb64(rec.iv) }, key, unb64(rec.ct));
            return new TextDecoder().decode(pt);
        } catch (e) {
            console.warn("[Draco] Secreto de Snowflake ilegible; se descarta:", e);
            this.forgetSecret(kind, account);
            return null;
        }
    },

    forgetSecret(kind, account) {
        try { localStorage.removeItem(this._secretKey(kind, account)); } catch (e) { /* sin acceso */ }
    },

    // ---------------------------------------------------------
    // Login OAuth (Authorization Code + PKCE, cliente público)
    // ---------------------------------------------------------
    _random(len) {
        const bytes = new Uint8Array(len);
        crypto.getRandomValues(bytes);
        const abc = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-._~";
        return Array.from(bytes, b => abc[b % 66]).join("");
    },

    async _challenge(verifier) {
        const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier));
        return btoa(String.fromCharCode(...new Uint8Array(digest))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
    },

    _scope(c) {
        const base = (typeof DracoConfig !== "undefined" && DracoConfig.snowflakeScopes) || "refresh_token";
        return c.role ? base + " session:role:" + c.role : base;
    },

    /** URL de la página de login de Snowflake (se abre en el diálogo de Office). */
    async buildLoginUrl(cfg, redirectUri) {
        const c = this.normalizeConfig(cfg);
        const err = this.validateConfig(c);
        if (err) throw new Error(err);
        const verifier = this._random(64);
        const state = this._random(32);
        this._pending = { state, verifier, cfg: c, redirectUri };
        const host = c.account.toLowerCase().replace(/_/g, "-") + ".snowflakecomputing.com";
        return "https://" + host + "/oauth/authorize?" + new URLSearchParams({
            response_type: "code",
            client_id: this.clientIdFor(c),
            redirect_uri: redirectUri,
            scope: this._scope(c),
            state,
            code_challenge: await this._challenge(verifier),
            code_challenge_method: "S256"
        }).toString();
    },

    /** Respuesta de auth-callback-snowflake.html ({status, code, state} o {error}). */
    async acceptResponse(response) {
        const p = this._pending;
        this._pending = null;
        if (!p || !response || response.state !== p.state) {
            throw new Error("Respuesta de inicio de sesión no válida (state). Vuelve a intentarlo.");
        }
        if (response.status !== "success" || !response.code) return false;
        this.setConfig(p.cfg);
        const data = await this._tokenRequest(p.cfg, {
            grant_type: "authorization_code",
            code: response.code,
            redirect_uri: p.redirectUri,
            client_id: this.clientIdFor(p.cfg),
            code_verifier: p.verifier
        });
        await this._storeTokens(p.cfg, data);
        return true;
    },

    async _tokenRequest(c, fields) {
        let resp;
        try {
            resp = await fetch(c.gatewayUrl + "/oauth/token-request", {
                method: "POST",
                headers: { "Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json", "X-Draco-Account": c.account },
                body: new URLSearchParams(fields).toString(),
                credentials: "omit",
                cache: "no-store"
            });
        } catch (e) {
            throw this._networkError(c.gatewayUrl, e);
        }
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok || data.error) {
            const err = new Error("Snowflake: " + (data.error_description || data.message || data.error || ("HTTP " + resp.status)));
            err.status = resp.status;
            throw err;
        }
        return data;
    },

    async _storeTokens(c, data) {
        if (!data.access_token) throw new Error("Snowflake no ha devuelto un token de acceso.");
        const expiresAt = Date.now() + (parseInt(data.expires_in, 10) || 600) * 1000;
        this.setToken(data.access_token, expiresAt, "oauth");
        if (data.refresh_token) {
            const ttl = (parseInt(data.refresh_token_expires_in, 10) || 7776000) * 1000;
            await this.saveSecret("rt", c.account, data.refresh_token, ttl);
        }
    },

    /** Renueva el access token con el refresh token cifrado. true si lo consigue. */
    async refresh() {
        if (this._refreshing) return this._refreshing;
        this._refreshing = (async () => {
            const c = this.getConfig();
            if (!c.gatewayUrl || !c.account) return false;
            const rt = await this.readSecret("rt", c.account);
            if (!rt) return false;
            try {
                const data = await this._tokenRequest(c, { grant_type: "refresh_token", refresh_token: rt, client_id: this.clientIdFor(c) });
                await this._storeTokens(c, data);
                return true;
            } catch (e) {
                if (e.status === 400 || e.status === 401) this.forgetSecret("rt", c.account);
                console.warn("[Draco] No se pudo renovar la sesión de Snowflake:", e);
                return false;
            }
        })();
        try { return await this._refreshing; } finally { this._refreshing = null; }
    },

    /** Al arrancar el panel: recupera la sesión (refresh token o PAT recordado). */
    async resume() {
        const c = this.getConfig();
        if (!c.account || this.getToken()) return;
        if (this.hasSecret("rt", c.account)) await this.refresh();
        else if (this.hasSecret("pat", c.account)) await this.restoreRememberedPat();
    },

    /** Token válido para la próxima llamada (renueva si caduca en < 60 s). */
    async _ensureToken() {
        const t = this.getToken();
        if (t && this.getExpiresAt() - Date.now() > 60000) return t;
        if (this._mode() !== "pat" && await this.refresh()) return this.getToken();
        if (!t && await this.restoreRememberedPat()) return this.getToken();
        return t;
    },

    // ---------------------------------------------------------
    // PAT (solo pruebas)
    // ---------------------------------------------------------
    connectWithPat(cfg, pat) {
        if (!this.patAllowed()) throw new Error("El acceso con token personal está desactivado.");
        const t = String(pat || "").trim();
        if (t.length < 20 || /\s/.test(t)) throw new Error("El token de acceso programático (PAT) de Snowflake no es válido.");
        this.setConfig(Object.assign({}, cfg, { authMode: "pat" }));
        this.setToken(t, Date.now() + this.PAT_HOURS * 3600 * 1000, "pat");
    },

    async rememberPat(account, pat) {
        if (!this.canRememberPat()) return false;
        return this.saveSecret("pat", account, String(pat).trim(), this.rememberPatDays() * 86400 * 1000);
    },

    hasRememberedPat(account) { return this.hasSecret("pat", account || this.getConfig().account); },

    async restoreRememberedPat(cfg) {
        const c = cfg ? this.normalizeConfig(cfg) : this.getConfig();
        if (!c.account || !this.canRememberPat()) return false;
        const pat = await this.readSecret("pat", c.account);
        if (!pat) return false;
        try { this.connectWithPat(c, pat); return true; } catch (e) { this.forgetSecret("pat", c.account); return false; }
    },

    // ---------------------------------------------------------
    // SQL API v2
    // ---------------------------------------------------------
    _networkError(gw, e) {
        let origin = "";
        try { origin = window.location.origin; } catch (x) { /* sin origen */ }
        return new Error("No se pudo contactar con la pasarela de Snowflake (" + gw + "). Causas posibles: la URL no es correcta " +
            "o no está desplegada; su ALLOWED_ORIGINS no incluye «" + origin + "»; o su ALLOWED_ACCOUNTS no incluye la cuenta. " +
            "Detalle: " + ((e && e.message) || e));
    },

    async _call(method, path, body) {
        const c = this.getConfig();
        const token = await this._ensureToken();
        if (!token || !c.gatewayUrl || !c.account) {
            this.onSessionExpired("no-token");
            throw new Error("No hay una sesión activa de Snowflake. Conéctate en la pestaña Conexión.");
        }
        let resp;
        try {
            resp = await fetch(c.gatewayUrl + path, {
                method,
                headers: {
                    "Authorization": "Bearer " + token,
                    "X-Snowflake-Authorization-Token-Type": this._mode() === "pat" ? "PROGRAMMATIC_ACCESS_TOKEN" : "OAUTH",
                    "X-Draco-Account": c.account,
                    "Content-Type": "application/json",
                    "Accept": "application/json"
                },
                body: body ? JSON.stringify(body) : undefined,
                credentials: "omit",
                cache: "no-store"
            });
        } catch (e) {
            throw this._networkError(c.gatewayUrl, e);
        }
        const data = await resp.json().catch(() => ({}));
        if (this.isAuthError(resp.status)) {
            this.onSessionExpired("query");
            throw this.authExpiredError();
        }
        if (!resp.ok && resp.status !== 202) {
            throw new Error("Error de Snowflake: " + (data.message || ("HTTP " + resp.status)));
        }
        return { status: resp.status, data };
    },

    maxRows() {
        const n = typeof DracoConfig !== "undefined" ? Number(DracoConfig.snowflakeMaxResultRows) : 0;
        return isFinite(n) && n > 0 ? n : 500000;
    },

    /** Ejecuta SQL y espera el resultado: {columns:[{name,type}], rows:[[...]]} (valores ya normalizados). */
    async execute(sql) {
        const c = this.getConfig();
        const statement = String(sql || "").replace(/;\s*$/, "");
        const payload = { statement, timeout: Math.round(this.QUERY_MAX_WAIT_MS / 1000), warehouse: c.warehouse };
        if (c.database) payload.database = c.database;
        if (c.role) payload.role = c.role;
        const t0 = Date.now();
        let { status, data } = await this._call("POST", "/api/v2/statements?requestId=" + crypto.randomUUID(), payload);
        while (status === 202 && data.statementHandle) {
            if (Date.now() - t0 > this.QUERY_MAX_WAIT_MS) {
                this._call("POST", "/api/v2/statements/" + encodeURIComponent(data.statementHandle) + "/cancel").catch(() => {});
                throw new Error("La consulta lleva más de " + (this.QUERY_MAX_WAIT_MS / 60000) + " minutos en Snowflake. Acota el informe (filtros, menos detalle).");
            }
            await new Promise(r => setTimeout(r, 800));
            ({ status, data } = await this._call("GET", "/api/v2/statements/" + encodeURIComponent(data.statementHandle)));
        }
        const meta = data.resultSetMetaData || {};
        const columns = (meta.rowType || []).map(t => ({ name: t.name, type: String(t.type || "").toUpperCase(), scale: t.scale }));
        const total = Number(meta.numRows || 0);
        if (total > this.maxRows()) {
            const msg = `El informe devuelve ${total.toLocaleString("es-ES")} filas (máximo ${this.maxRows().toLocaleString("es-ES")}). `
                + "Quita detalle (p. ej. documento) o añade filtros (sociedad, ejercicio...).";
            if (typeof dracoInfoNotice === "function") dracoInfoNotice("Informe demasiado grande", msg, "warn");
            throw new Error(msg);
        }
        let rows = data.data || [];
        // Resultados grandes: Snowflake los parte en particiones (la 0 viene ya)
        const parts = (meta.partitionInfo || []).length;
        for (let i = 1; i < parts; i++) {
            const r = await this._call("GET", "/api/v2/statements/" + encodeURIComponent(data.statementHandle) + "?partition=" + i);
            rows = rows.concat(r.data.data || []);
        }
        return { columns, rows: rows.map(r => r.map((v, i) => this._value(v, columns[i]))) };
    },

    /**
     * La SQL API devuelve fechas como días desde 1970 y timestamps como
     * segundos epoch: se pasan a texto ISO, como los muestran BigQuery y
     * Databricks. El resto (números, texto, booleanos) llega ya como texto.
     */
    _value(v, col) {
        if (v === null || v === undefined || !col) return v === undefined ? null : v;
        const t = col.type;
        const pad = (n) => String(n).padStart(2, "0");
        const iso = (ms, withTime) => {
            const d = new Date(ms);
            if (isNaN(d.getTime())) return v;
            const day = d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
            return withTime ? day + " " + pad(d.getUTCHours()) + ":" + pad(d.getUTCMinutes()) + ":" + pad(d.getUTCSeconds()) : day;
        };
        if (t === "DATE" && /^-?\d+$/.test(String(v))) return iso(Number(v) * 86400000, false);
        if (t.indexOf("TIMESTAMP") === 0) {
            const sec = parseFloat(String(v).split(" ")[0]);
            return isFinite(sec) ? iso(sec * 1000, true) : v;
        }
        if (t === "TIME" && /^[\d.]+$/.test(String(v))) {
            const s = Math.floor(parseFloat(v));
            return pad(Math.floor(s / 3600)) + ":" + pad(Math.floor(s / 60) % 60) + ":" + pad(s % 60);
        }
        return v;
    },

    /** Mismo texto JSON que jobs.query de BigQuery (lo que leen los parsers del informe). */
    async runQueryRaw(sql) {
        const { columns, rows } = await this.execute(sql);
        return JSON.stringify({
            kind: "draco#snowflakeQueryResponse",
            schema: { fields: columns.map(c => ({ name: c.name, type: c.type })) },
            rows: rows.map(r => ({ f: r.map(v => ({ v: v === undefined ? null : v })) })),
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
    },

    // ---------------------------------------------------------
    // Metadatos (base de datos > esquema > tabla). Los SHOW no encienden
    // el warehouse (servicios de la nube de Snowflake).
    // ---------------------------------------------------------
    quoteIdent(name) {
        return '"' + String(name).replace(/"/g, '""') + '"';
    },

    _meta(sql) {
        if (window.DracoQueryJournal) {
            return window.DracoQueryJournal.track(sql, () => this.execute(sql), { kind: "Metadatos", engine: "Snowflake" });
        }
        return this.execute(sql);
    },

    _col(columns, wanted) {
        const lower = columns.map(c => String(c.name).toLowerCase());
        for (const w of wanted) {
            const i = lower.indexOf(w);
            if (i !== -1) return i;
        }
        return 0;
    },

    async listDatabases() {
        const { columns, rows } = await this._meta("SHOW DATABASES");
        const i = this._col(columns, ["name"]);
        return rows.map(r => r[i]).filter(Boolean).sort();
    },

    async listSchemas(database) {
        const { columns, rows } = await this._meta("SHOW SCHEMAS IN DATABASE " + this.quoteIdent(database));
        const i = this._col(columns, ["name"]);
        return rows.map(r => r[i]).filter(s => s && s !== "INFORMATION_SCHEMA").sort();
    },

    /** Tablas y vistas del esquema. */
    async listTables(database, schema) {
        const { columns, rows } = await this._meta("SHOW OBJECTS IN SCHEMA " + this.quoteIdent(database) + "." + this.quoteIdent(schema));
        const i = this._col(columns, ["name"]);
        const k = columns.map(c => String(c.name).toLowerCase()).indexOf("kind");
        return rows.filter(r => k === -1 || /TABLE|VIEW/i.test(String(r[k]))).map(r => r[i]).filter(Boolean).sort();
    },

    /** Tipos de Snowflake -> los nombres de BigQuery que ya entiende el modelo semántico. */
    normalizeType(t) {
        const s = String(t || "").toUpperCase();
        if (/^(NUMBER|DECIMAL|NUMERIC)\b/.test(s)) {
            const m = s.match(/\(\s*\d+\s*,\s*(\d+)\s*\)/);
            return (!m || Number(m[1]) === 0) ? "INTEGER" : "NUMERIC";
        }
        if (/^(INT|INTEGER|BIGINT|SMALLINT|TINYINT|BYTEINT)\b/.test(s)) return "INTEGER";
        if (/^(FLOAT|DOUBLE|REAL)/.test(s)) return "FLOAT";
        if (/^(VARCHAR|CHAR|CHARACTER|STRING|TEXT)\b/.test(s)) return "STRING";
        if (/^BOOLEAN\b/.test(s)) return "BOOLEAN";
        if (/^DATE\b/.test(s)) return "DATE";
        if (/^(TIMESTAMP_NTZ|DATETIME)\b/.test(s)) return "DATETIME";
        if (/^TIMESTAMP/.test(s)) return "TIMESTAMP";
        if (/^TIME\b/.test(s)) return "TIME";
        if (/^(BINARY|VARBINARY)\b/.test(s)) return "BYTES";
        if (/^ARRAY\b/.test(s)) return "ARRAY";
        if (/^(VARIANT|OBJECT|MAP)\b/.test(s)) return "RECORD";
        return s || "STRING";
    },

    async getTableFields(database, schema, table) {
        const ref = this.quoteIdent(database) + "." + this.quoteIdent(schema) + "." + this.quoteIdent(table);
        let res;
        try { res = await this._meta("DESCRIBE TABLE " + ref); } catch (e) { res = await this._meta("DESCRIBE VIEW " + ref); }
        const { columns, rows } = res;
        const iName = this._col(columns, ["name"]), iType = this._col(columns, ["type"]);
        const k = columns.map(c => String(c.name).toLowerCase()).indexOf("kind");
        return rows.filter(r => k === -1 || String(r[k]).toUpperCase() === "COLUMN")
            .map(r => ({ name: String(r[iName]), type: this.normalizeType(r[iType]) }));
    }
};

window.SF = SF;
