/**
 * ============================================================
 * EPM ADD-IN — CLIENTE BIGQUERY (REST API)
 * ============================================================
 * Envuelve las llamadas a la API REST de BigQuery usando el token
 * OAuth obtenido por login.js.
 *
 * SEGURIDAD: el token se guarda SOLO en sessionStorage (no en
 * localStorage): no se persiste en disco y desaparece al cerrar el
 * panel/Excel. Toda lectura del token pasa por BQ.getToken(). Los
 * diálogos (ventanas aparte) lo piden a quien los abrió por la
 * mensajería del Dialog API (requestSessionFromOpener /
 * handleDialogMessage): nunca viaja por la URL.
 */
const BQ = {
    BASE: "https://bigquery.googleapis.com/bigquery/v2",

    // ---------------------------------------------------------
    // Configuración de la conexión activa (proyecto de facturación
    // opcional y repositorio de modelos semánticos, al estilo
    // LookML). Se guardan junto con el resto de config
    // en Connections, pero se exponen aquí para el resto del código
    // que ya habla con BQ directamente.
    // ---------------------------------------------------------
    getBillingProject() {
        return localStorage.getItem("bq_billing_project") || "";
    },
    setBillingProject(v) {
        if (v) {
            localStorage.setItem("bq_billing_project", String(v).trim());
        } else {
            localStorage.removeItem("bq_billing_project");
        }
    },

    // ---------------------------------------------------------
    // Bucket de Google Cloud Storage donde se guarda una copia del
    // Excel activo al pulsar "Guardar en bucket" (ver js/gcsExport.js).
    // Se guarda junto al resto de config de la conexión BigQuery.
    // ---------------------------------------------------------
    getExportProject() {
        return localStorage.getItem("bq_export_project") || "";
    },
    setExportProject(v) {
        if (v) {
            localStorage.setItem("bq_export_project", String(v).trim());
        } else {
            localStorage.removeItem("bq_export_project");
        }
    },

    getExportBucket() {
        return localStorage.getItem("bq_export_bucket") || "";
    },
    setExportBucket(v) {
        if (v) {
            localStorage.setItem("bq_export_bucket", String(v).trim());
        } else {
            localStorage.removeItem("bq_export_bucket");
        }
    },

    /** { type: "github"|"gitlab"|"azure_devops"|"local"|"", url: "", branch: "", token: "" } */
    getSemanticRepo() {
        try {
            const raw = localStorage.getItem("bq_semantic_repo");
            return raw ? JSON.parse(raw) : { type: "", url: "", branch: "", token: "" };
        } catch (e) {
            return { type: "", url: "", branch: "", token: "" };
        }
    },
    setSemanticRepo(repo) {
        if (repo && (repo.type || repo.url)) {
            localStorage.setItem("bq_semantic_repo", JSON.stringify({
                type: repo.type || "",
                url: (repo.url || "").trim(),
                branch: (repo.branch || "").trim(),
                token: ""   // el PAT no se guarda en disco (auditoría F-06, ver gitSession.js)
            }));
        } else {
            localStorage.removeItem("bq_semantic_repo");
        }
    },

    // ---------------------------------------------------------
    // SEGURIDAD (corrige token-en-URL): los diálogos independientes
    // (Office.context.ui.displayDialogAsync, p.ej. bucketBrowser.html /
    // saveBucket.html) se abren en su propia ventana/proceso y, en varias
    // plataformas de Office, NO comparten localStorage con quien los
    // abrió. ANTES esto se resolvía añadiendo el token OAuth vigente como
    // parámetro en la URL del diálogo — visible en historiales de
    // navegación, en logs de depuración de WebView2 y en cualquier
    // monitorización intermedia. Se sustituye por un pequeño protocolo de
    // mensajería del propio Dialog API de Office: el diálogo pide el
    // token con Office.context.ui.messageParent(), y quien lo abrió
    // responde por dialog.messageChild() — el token nunca viaja por la
    // URL ni queda en ningún sitio persistente.
    // ---------------------------------------------------------
    TOKEN_REQUEST_MESSAGE_TYPE: "epm-bq-token-request",
    TOKEN_RESPONSE_MESSAGE_TYPE: "epm-bq-token-response",

    /** Llamar en el DialogMessageReceived de quien abre el diálogo, ANTES
     *  de tratar el mensaje como la respuesta "de negocio" habitual
     *  (selección de bucket, cierre, etc.): si es una petición de token,
     *  se responde aquí y se corta (return true); si no, el llamante
     *  sigue con su propio manejo del mensaje. */
    handleDialogMessage(dialog, rawMessage) {
        try {
            const msg = JSON.parse(rawMessage);
            if (msg && msg.type === this.TOKEN_REQUEST_MESSAGE_TYPE) {
                const token = this.getToken();
                const expires = this._store().getItem(this.EXPIRES_KEY);
                // Con una conexión de Databricks activa se comparte también
                // su sesión (DBX): el diálogo no tiene por qué ver el
                // localStorage del panel para saber qué motor usar.
                const dbx = (window.Provider && Provider.isDatabricks && Provider.isDatabricks() && window.DBX)
                    ? DBX.exportForDialog() : null;
                // Igual con Snowflake (SF)
                const sf = (!dbx && window.Provider && Provider.isSnowflake && Provider.isSnowflake() && window.SF)
                    ? SF.exportForDialog() : null;
                // Igual con Excel / SharePoint (MSX): el diálogo descarga sus datos con este token
                const msx = (!dbx && !sf && window.Provider && Provider.isSharePoint && Provider.isSharePoint() && window.MSX)
                    ? MSX.exportForDialog() : null;
                dialog.messageChild(JSON.stringify({
                    type: this.TOKEN_RESPONSE_MESSAGE_TYPE,
                    token: token || null,
                    expires: expires || null,
                    provider: dbx ? "databricks" : (sf ? "snowflake" : (msx ? "sharepoint" : "bigquery")),
                    dbx: dbx,
                    sf: sf,
                    msx: msx
                }));
                return true;
            }
        } catch (e) {
            // No era JSON o no era una petición de token: lo trata el llamante.
        }
        return false;
    },

    /** Llamar desde el propio diálogo (bucketBrowser.html/saveBucket.html)
     *  ANTES de comprobar isConnected(): pide el token a quien lo abrió y
     *  espera su respuesta un tiempo corto. Si no hay padre (p.ej. se abre
     *  la página suelta para depurar) o no responde a tiempo, continúa
     *  igualmente y isConnected() dará "no conectado" como siempre. */
    requestSessionFromOpener(timeoutMs = 1200) {
        return new Promise((resolve) => {
            if (typeof Office === "undefined" || !Office.context || !Office.context.ui
                || typeof Office.context.ui.messageParent !== "function"
                || typeof Office.context.ui.addHandlerAsync !== "function") {
                resolve(false);
                return;
            }

            let done = false;
            const finish = (ok) => {
                if (done) return;
                done = true;
                resolve(ok);
            };
            const timer = setTimeout(() => finish(false), timeoutMs);

            try {
                Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => {
                    try {
                        const msg = JSON.parse(arg.message);
                        if (msg && msg.type === this.TOKEN_RESPONSE_MESSAGE_TYPE) {
                            clearTimeout(timer);
                            if (msg.token && msg.expires) {
                                this.setToken(msg.token, msg.expires);
                            }
                            if (msg.provider === "databricks" && msg.dbx && window.DBX) {
                                DBX.importFromDialog(msg.dbx);
                            } else if (msg.provider === "snowflake" && msg.sf && window.SF) {
                                SF.importFromDialog(msg.sf);
                            } else if (msg.provider === "sharepoint" && msg.msx && window.MSX) {
                                MSX.importFromDialog(msg.msx);
                            } else if (msg.provider === "bigquery") {
                                try { sessionStorage.setItem("draco_session_provider", "bigquery"); } catch (e) { /* sin acceso */ }
                            }
                            finish(true);
                        }
                    } catch (e) {
                        // Mensaje que no es la respuesta esperada: se ignora.
                    }
                });
                Office.context.ui.messageParent(JSON.stringify({ type: this.TOKEN_REQUEST_MESSAGE_TYPE }));
            } catch (e) {
                clearTimeout(timer);
                finish(false);
            }
        });
    },

    // ---------------------------------------------------------
    // C1 (auditoría de seguridad): ANTES este bloque sincronizaba el token
    // OAuth de BigQuery en Office.context.document.settings para que el
    // runtime aislado del ribbon (commands.html, sin Shared Runtime) lo
    // pudiera leer. Ese "roaming setting" se persiste dentro del propio
    // .xlsx al guardar el archivo: si el usuario compartía o subía ese
    // Excel mientras el token no había caducado, cualquiera que lo abriera
    // heredaba acceso de lectura/escritura a BigQuery y a Google Cloud
    // Storage con el scope concedido en el login.
    //
    // El manifest real de este add-in SÍ declara Shared Runtime
    // (<Runtimes><Runtime resid="TaskpaneUrl".../>) y los botones del
    // ribbon (AbrirBucketButton, GuardarBucketButton, etc.) son
    // ExecuteFunction sobre ese mismo runtime compartido con taskpane.html
    // — es decir, commands.js YA comparte localStorage con taskpane.js/
    // login.js en producción. El respaldo de document.settings era
    // innecesario (y es lo que embebía el token en el archivo) y se ha
    // eliminado: setToken/getToken/logout usan únicamente localStorage.
    // ---------------------------------------------------------
    TOKEN_KEY: "bigquery_access_token",
    EXPIRES_KEY: "bigquery_token_expires",

    _store() {
        return window.sessionStorage;
    },

    /**
     * Respaldo en localStorage (token de 1 h, nunca en el .xlsx ni en la URL).
     * sessionStorage se pierde al recargar/cerrar el panel o cuando el panel,
     * el ribbon y los diálogos corren en contextos distintos: Draco pedía
     * conexión estando conectado. localStorage lo comparten todos los
     * contextos del add-in y getToken() lo descarta al caducar.
     */
    _local() {
        try { return window.localStorage; } catch (e) { return null; }
    },

    /** Antes borraba el token de localStorage; ahora solo descarta uno caducado. */
    purgeLegacyToken() {
        const ls = this._local();
        if (!ls) return;
        try {
            const exp = parseInt(ls.getItem(this.EXPIRES_KEY) || "0", 10);
            if (!exp || Date.now() >= exp) {
                ls.removeItem(this.TOKEN_KEY);
                ls.removeItem(this.EXPIRES_KEY);
                ls.removeItem(this.SCOPES_KEY);
            }
        } catch (e) { /* sin acceso */ }
    },

    SCOPES_KEY: "bigquery_token_scopes",

    /** Scopes concedidos por Google en el último login (null si se desconocen). */
    getGrantedScopes() {
        this._rehydrate();
        const raw = this._store().getItem(this.SCOPES_KEY);
        return raw ? raw.split(/\s+/).filter(Boolean) : null;
    },

    /**
     * ¿El token permite ESCRIBIR en BigQuery? false si solo se concedió
     * bigquery.readonly (p. ej. el usuario desmarcó el permiso de escritura
     * en la pantalla de consentimiento, o el servicio de autenticación del
     * cliente solo admite lectura). Si no se conocen los scopes, true: la
     * seguridad real la pone IAM al escribir.
     */
    canWriteBigQuery() {
        const scopes = this.getGrantedScopes();
        if (!scopes) return true;
        return scopes.includes("https://www.googleapis.com/auth/bigquery")
            || scopes.includes("https://www.googleapis.com/auth/cloud-platform");
    },

    setToken(token, expiresAt, scope) {
        this._store().setItem(this.TOKEN_KEY, token);
        this._store().setItem(this.EXPIRES_KEY, String(expiresAt));
        if (scope) this._store().setItem(this.SCOPES_KEY, String(scope));
        const ls = this._local();
        if (ls) {
            try {
                ls.setItem(this.TOKEN_KEY, token);
                ls.setItem(this.EXPIRES_KEY, String(expiresAt));
                if (scope) ls.setItem(this.SCOPES_KEY, String(scope));
            } catch (e) { /* sin acceso */ }
        }
    },

    /** Si este contexto no tiene token pero otro lo dejó en localStorage, lo copia aquí. */
    _rehydrate() {
        const ls = this._local();
        if (!ls || this._store().getItem(this.TOKEN_KEY)) return;
        try {
            const t = ls.getItem(this.TOKEN_KEY), e = ls.getItem(this.EXPIRES_KEY);
            if (t && e && Date.now() < parseInt(e, 10)) {
                this._store().setItem(this.TOKEN_KEY, t);
                this._store().setItem(this.EXPIRES_KEY, e);
                const sc = ls.getItem(this.SCOPES_KEY);
                if (sc) this._store().setItem(this.SCOPES_KEY, sc);
            }
        } catch (err) { /* sin acceso */ }
    },

    getToken() {
        this._rehydrate();
        const token = this._store().getItem(this.TOKEN_KEY);
        const expires = this._store().getItem(this.EXPIRES_KEY);
        if (!token || !expires || Date.now() >= parseInt(expires, 10)) {
            if (token) this.logout();   // caducado: no se deja en memoria
            return null;
        }
        return token;
    },

    isConnected() {
        return !!this.getToken();
    },

    /* ---------------------------------------------------------
     * Sesión caducada o rechazada por Google
     * ---------------------------------------------------------
     * isConnected() solo mira la hora de caducidad guardada: un token
     * revocado o caducado antes de tiempo seguía saliendo como «Conectado»
     * y las consultas fallaban en silencio. Ahora cualquier 401 de las APIs
     * de Google (o un error UNAUTHENTICATED) cierra la sesión local y avisa
     * (evento "draco-session-expired" + aviso emergente si el runtime lo
     * tiene, ver dracoSessionExpiredNotice en commands.js).
     * ------------------------------------------------------- */
    isAuthError(status, body) {
        if (status === 401) return true;
        const txt = typeof body === "string" ? body : (body ? JSON.stringify(body) : "");
        return /"status"\s*:\s*"UNAUTHENTICATED"|Invalid Credentials|invalid authentication credentials/i.test(txt);
    },

    onSessionExpired(source) {
        const hadToken = !!this._store().getItem(this.TOKEN_KEY)
            || (() => { try { return !!(this._local() && this._local().getItem(this.TOKEN_KEY)); } catch (e) { return false; } })();
        this.logout();
        this._validatedAt = 0;
        const detail = { source: source || "", hadToken };
        try { window.dispatchEvent(new CustomEvent("draco-session-expired", { detail })); } catch (e) { /* sin CustomEvent */ }
        try { if (typeof window.dracoSessionExpiredNotice === "function") window.dracoSessionExpiredNotice(detail); } catch (e) { /* sin aviso */ }
    },

    /** Error para quien llama tras un 401 (mensaje claro, code AUTH_EXPIRED). */
    authExpiredError() {
        const err = new Error("La sesión de BigQuery ha caducado. Vuelve a conectar en la pestaña Conexión.");
        err.code = "AUTH_EXPIRED";
        return err;
    },

    /**
     * Comprueba contra Google que el token sigue siendo válido (petición
     * mínima: 1 proyecto). Devuelve true/false; si Google lo rechaza, cierra
     * la sesión. Con `maxAgeMs` no repite la comprobación si se hizo hace poco.
     * Un error de red NO se trata como sesión caducada (devuelve true).
     */
    async validateSession(maxAgeMs) {
        const token = this.getToken();
        if (!token) return false;
        if (maxAgeMs && this._validatedAt && Date.now() - this._validatedAt < maxAgeMs) return true;
        try {
            const r = await fetch(`${this.BASE}/projects?maxResults=1`, { headers: { "Authorization": `Bearer ${token}` } });
            if (this.isAuthError(r.status, r.status === 401 ? "" : await r.text().catch(() => ""))) {
                this.onSessionExpired("validate");
                return false;
            }
            this._validatedAt = Date.now();
            return true;
        } catch (e) {
            return true;
        }
    },

    /** Hora (ms) a la que caduca el token guardado, o 0. */
    getExpiresAt() {
        this._rehydrate();
        const e = parseInt(this._store().getItem(this.EXPIRES_KEY) || "0", 10);
        return isNaN(e) ? 0 : e;
    },

    // ---------------------------------------------------------
    // Los diálogos independientes (Office.context.ui.displayDialogAsync,
    // p.ej. bucketBrowser.html / saveBucket.html) se abren en su propia
    // ventana/proceso y, en varias plataformas de Office (sobre todo
    // Office de escritorio), NO comparten localStorage con el panel de
    // tareas que los abrió. Sin esto, el diálogo ve "no conectado" aunque
    // el usuario sí lo esté en el panel. Para evitarlo, quien abre el
    // diálogo añade el token vigente a la URL (ver getSessionQueryParams),
    // y el propio diálogo lo copia a SU localStorage nada más cargar
    // (ver hydrateSessionFromDialogParams), antes de comprobar isConnected().
    //
    // getSessionQueryParams() usa this.getToken() (no localStorage
    // directamente) precisamente para que esto funcione también cuando
    // quien abre el diálogo es el runtime aislado del ribbon: getToken()
    // ya sabe recuperar el token de Office.context.document.settings si
    // su propio localStorage está vacío.
    // ---------------------------------------------------------
    // getSessionQueryParams() / hydrateSessionFromDialogParams() ELIMINADOS:
    // pasaban el token OAuth en claro como parámetro de la URL del diálogo.
    // Sustituidos por el protocolo de mensajería de arriba
    // (handleDialogMessage / requestSessionFromOpener), que no expone el
    // token en ninguna URL. Ver también auth-callback.html (origen
    // concreto en vez de "*" en postMessage) y login.js (comprobación de
    // event.origin al recibir mensajes).

    logout() {
        this._store().removeItem(this.TOKEN_KEY);
        this._store().removeItem(this.EXPIRES_KEY);
        this._store().removeItem(this.SCOPES_KEY);
        const ls = this._local();
        if (ls) {
            try {
                ls.removeItem(this.TOKEN_KEY);
                ls.removeItem(this.EXPIRES_KEY);
                ls.removeItem(this.SCOPES_KEY);
            } catch (e) { /* sin acceso */ }
        }
    },

    /**
     * Proyecto en el que se lanza el job de consulta (jobs.query). Orden:
     * el indicado por quien llama, el de facturación de la conexión y, si
     * no hay ninguno, el proyecto de la primera tabla `p.d.t` del SQL.
     */
    jobProjectFor(sql, preferred) {
        if (preferred) return preferred;
        const billing = this.getBillingProject();
        if (billing) return billing;
        const m = /`([a-z][a-z0-9-]{4,61}[a-z0-9])\.[A-Za-z0-9_]+\.[^`]+`/.exec(String(sql || ""));
        if (m) return m[1];
        throw new Error("No se puede determinar el proyecto de GCP para lanzar la consulta: indica un proyecto de facturación en la conexión.");
    },

    async request(path, options = {}) {
        const token = this.getToken();
        if (!token) {
            const err = new Error("Sesión de BigQuery no válida o expirada. Inicia sesión de nuevo.");
            err.code = "NO_AUTH";
            throw err;
        }
        const response = await fetch(`${this.BASE}${path}`, {
            ...options,
            headers: {
                "Authorization": `Bearer ${token}`,
                "Content-Type": "application/json",
                ...(options.headers || {})
            }
        });
        const data = await response.json().catch(() => ({}));
        if (this.isAuthError(response.status, data)) {
            this.onSessionExpired("request");
            throw this.authExpiredError();
        }
        if (!response.ok || data.error) {
            const msg = (data.error && data.error.message) || `Error HTTP ${response.status}`;
            const err = new Error(msg);
            err.details = data.error;
            throw err;
        }
        return data;
    },

    /** Lista los proyectos GCP visibles para el usuario autenticado */
    async listProjects() {
        const data = await this.request("/projects?maxResults=200");
        return data.projects || [];
    },

    async listDatasets(projectId) {
        const data = await this.request(`/projects/${encodeURIComponent(projectId)}/datasets?maxResults=500`);
        return data.datasets || [];
    },

    async listTables(projectId, datasetId) {
        const data = await this.request(`/projects/${encodeURIComponent(projectId)}/datasets/${encodeURIComponent(datasetId)}/tables?maxResults=500`);
        return data.tables || [];
    },

    /** Devuelve los campos de una tabla como [{name, type}] */
    async getTableFields(projectId, datasetId, tableId) {
        const data = await this.request(`/projects/${encodeURIComponent(projectId)}/datasets/${encodeURIComponent(datasetId)}/tables/${encodeURIComponent(tableId)}`);
        const fields = (data.schema && data.schema.fields) || [];
        return fields.map(f => ({ name: f.name, type: f.type }));
    },

    /** Ejecuta SQL de forma síncrona (jobs.query) */
    async query(projectId, sql) {
        const data = await this.request(`/projects/${encodeURIComponent(projectId)}/queries`, {
            method: "POST",
            body: JSON.stringify({ query: sql, useLegacySql: false, timeoutMs: 30000 })
        });
        return data;
    },

    /** Convierte el resultado de jobs.query en un array de objetos { columna: valor } */
    rowsToObjects(result) {
        const fields = (result.schema && result.schema.fields) || [];
        const rows = result.rows || [];
        return rows.map(r => {
            const obj = {};
            (r.f || []).forEach((cell, i) => {
                obj[fields[i].name] = cell.v;
            });
            return obj;
        });
    },

    /** Igual que query(), pero devuelve {fields:[{name}], rows:[{col: valor}]} ya normalizado */
    async runQuerySql(projectId, sql) {
        const result = await this.query(projectId, sql);
        const fields = (result.schema && result.schema.fields) || [];
        const rows = this.rowsToObjects(result);
        return { fields: fields.map(f => ({ name: f.name })), rows };
    },

    /** Escapa comillas simples para literales SQL */
    esc(value) {
        if (value === null || value === undefined) return "";
        return String(value).replace(/\\/g, "\\\\").replace(/'/g, "\\'");
    },

    /** Convierte un texto libre en un identificador válido de BigQuery */
    toIdentifier(text) {
        return String(text || "")
            .trim()
            .toUpperCase()
            .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
            .replace(/[^A-Z0-9_]+/g, "_")
            .replace(/^_+|_+$/g, "")
            .replace(/^(\d)/, "N$1");
    }
};

// IMPORTANTE: el resto de módulos (commands.js, login.js, gcsSaveBridge.js,
// bucketPickerUI.js) comprueban "window.BQ" antes de usarlo. Sin esta línea,
// "const BQ = {...}" de arriba NO cuelga de window (a diferencia de "var"),
// así que todos esos "window.BQ ? ... : ''" evaluaban siempre a falso, sin
// dar ningún error visible — el origen real de "Conéctate primero".
window.BQ = BQ;

// Limpieza de tokens que versiones anteriores guardaban en localStorage.
BQ.purgeLegacyToken();
