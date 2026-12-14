/**
 * Lógica del Task Pane de Conexiones.
 *
 * Nuevo flujo (menú de conexiones, como Looker):
 *  - Vista "Lista": conexiones ya guardadas (Connections). Un clic
 *    reutiliza sus parámetros y conecta sin volver a preguntarlos.
 *  - Vista "Crear": nombre + origen de datos + campos de BigQuery
 *    (proyecto de facturación y repositorio de modelos semánticos).
 *    Al guardar, se crea la conexión y se lanza el login.
 *
 * Proveedores: BigQuery, Databricks y Snowflake, a través de la capa Provider.
 */
const LoginApp = {
    view: "list",              // "list" | "create"
    selectedProvider: null,    // proveedor elegido en la vista "crear"
    editingConnectionId: null, // != null si la vista "crear" está editando en vez de creando
    authDialog: null,
    pendingConnectionId: null, // conexión para la que se está esperando respuesta OAuth

    PROVIDER_ICONS: {
        // Icono oficial de BigQuery (descargado de cloud.google.com/icons y
        // guardado como assets/bigquery.svg). Si falta, se usa el genérico.
        bigquery: "assets/bigquery.svg",
        // Logotipo oficial si se deja en assets/databricks.svg (descargado de
        // la página de marca de Databricks); si falta, icono genérico embebido.
        databricks: "assets/databricks.svg",
        // Logotipo oficial si se deja en assets/snowflake.svg; si falta, genérico.
        snowflake: "assets/snowflake.svg",
        // SAP S/4HANA: icono genérico propio (js/s4.js, conexión aparte)
        sap: "assets/sap-s4.svg",
        // Excel / SharePoint: icono genérico de tabla (js/msExcelSource.js)
        sharepoint: "assets/excel-sharepoint.svg"
    },

    // Icono genérico de origen de datos EMBEBIDO: no depende de que el
    // servidor tenga ningún fichero (antes salía roto si faltaba el .svg).
    FALLBACK_ICON: "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA0OCA0OCIgd2lkdGg9IjQ4IiBoZWlnaHQ9IjQ4Ij48ZyBmaWxsPSJub25lIiBzdHJva2U9IiM0Mjg1RjQiIHN0cm9rZS13aWR0aD0iMyI+PGVsbGlwc2UgY3g9IjI0IiBjeT0iMTEiIHJ4PSIxNSIgcnk9IjUuNSIvPjxwYXRoIGQ9Ik05IDExdjI2YzAgMyA2LjcgNS41IDE1IDUuNVMzOSA0MCAzOSAzN1YxMSIvPjxwYXRoIGQ9Ik05IDIwYzAgMyA2LjcgNS41IDE1IDUuNVMzOSAyMyAzOSAyME05IDI4LjVjMCAzIDYuNyA1LjUgMTUgNS41czE1LTIuNSAxNS01LjUiLz48L2c+PC9zdmc+Cg==",

    init() {
        // Tokens de Git guardados en disco por versiones anteriores -> a la sesión (F-06).
        if (window.GitSession) GitSession.migrateLegacy();
        // Modo backend: reanuda la renovación automática del token si hay sesión.
        GoogleAuth.resume().finally(() => this.renderList());
        if (window.DBX) {
            // Conexión activa de Databricks con token recordado: se reconecta sola
            const act = Connections.getActive();
            if (act && act.provider === "databricks") DBX.setGateway((act.config || {}).gatewayUrl || "");
            DBX.resume().finally(() => this.renderList());
        }
        if (window.SF) {
            // Conexión activa de Snowflake: se renueva sola con el refresh token cifrado
            const act = Connections.getActive();
            if (act && act.provider === "snowflake") {
                SF.setConfig(act.config || {});
                SF.resume().finally(() => this.renderList());
            }
        }
        if (window.MSX) {
            // Conexión activa de Excel / SharePoint: renueva el token con el refresh token
            const act = Connections.getActive();
            if (act && act.provider === "sharepoint") {
                MSX.setConfig(act.config || {});
                MSX.resume().finally(() => this.renderList());
            }
        }
        this.bindStaticEvents();
        this.renderList();
        this.setupBrowserMessageListener();
        // Sesión rechazada por Google en cualquier consulta (ver BQ.onSessionExpired): lista al día
        window.addEventListener("draco-session-expired", () => this.renderList({ skipValidate: true }));
        // Al volver al panel/Excel se revisa el estado (el token pudo caducar mientras tanto)
        document.addEventListener("visibilitychange", () => { if (!document.hidden) this.renderList(); });
    },

    // =====================================================================
    // Utilidades de UI
    // =====================================================================
    showAlert(msg, isError = false) {
        console.log("[EPM Add-in]:", msg);
        const toastId = this.view === "create" ? "toastMessageCreate" : "toastMessageList";
        const toast = document.getElementById(toastId);
        if (toast) {
            toast.innerText = msg;
            toast.className = `toast-message visible ${isError ? "error" : "info"}`;
            setTimeout(() => toast.classList.remove("visible"), 6000);
        }
    },

    switchView(view) {
        this.view = view;
        document.getElementById("viewList").classList.toggle("hidden", view !== "list");
        document.getElementById("viewCreate").classList.toggle("hidden", view !== "create");
        if (view === "list") {
            this.renderList();
        }
    },

    getProviderDisplayName(providerKey) {
        return Connections.labelFor(providerKey);
    },

    // =====================================================================
    // Eventos que no dependen de contenido generado dinámicamente
    // =====================================================================
    bindStaticEvents() {
        document.getElementById("btnNewConnection").addEventListener("click", () => {
            this.openCreateView(null);
        });

        document.getElementById("btnCancelCreate").addEventListener("click", () => {
            this.switchView("list");
        });

        document.getElementById("btnSaveConnection").addEventListener("click", () => {
            this.saveConnection();
        });

        // En producción solo el servicio de autenticación (auditoría F-10)
        GoogleAuth.applyModeOptions(document.getElementById("bqAuthMode"));
        document.getElementById("bqAuthMode").addEventListener("change", () => this.toggleAuthModeFields());
        // Databricks: el modo token personal (PAT) solo existe en pruebas
        const dbxMode = document.getElementById("dbxAuthMode");
        if (dbxMode) {
            if (!(window.DBX && DBX.patAllowed())) {
                const opt = dbxMode.querySelector('option[value="pat"]');
                if (opt) opt.remove();
                dbxMode.value = "oauth";
            }
            dbxMode.addEventListener("change", () => this.toggleAuthModeFields());
            if (!DBX.canRememberPat()) {
                const row = document.getElementById("dbxPatRememberRow");
                if (row) row.style.display = "none";
                const hint = document.getElementById("dbxPatHint");
                if (hint) hint.textContent = "Solo para pruebas. No se guarda en la conexión: vive en la sesión del panel y se borra al cerrar Excel (máximo 8 horas).";
            } else {
                const hint = document.getElementById("dbxPatHint");
                if (hint) hint.textContent = hint.textContent.replace("30 días", DBX.rememberPatDays() + " días");
            }
        }

        // Snowflake: igual, el PAT solo existe en pruebas
        const sfMode = document.getElementById("sfAuthMode");
        if (sfMode && window.SF) {
            if (!SF.patAllowed()) {
                const opt = sfMode.querySelector('option[value="pat"]');
                if (opt) opt.remove();
                sfMode.value = "oauth";
            }
            sfMode.addEventListener("change", () => this.toggleAuthModeFields());
            if (!SF.canRememberPat()) {
                const row = document.getElementById("sfPatRememberRow");
                if (row) row.style.display = "none";
            }
        }

        // Selector de origen de datos dentro de la vista "crear"
        document.querySelectorAll("#viewCreate .connector-card").forEach(card => {
            card.addEventListener("click", () => {
                document.querySelectorAll("#viewCreate .connector-card").forEach(c => c.classList.remove("selected"));
                card.classList.add("selected");
                this.selectedProvider = card.getAttribute("data-provider");
                this.toggleProviderPanels();
                this.updateSaveButton();
            });
        });

        // Delegación de eventos sobre la lista de conexiones (se regenera dinámicamente)
        document.getElementById("connectionsContainer").addEventListener("click", (e) => {
            const delBtn = e.target.closest(".btn-delete-conn");
            const editBtn = e.target.closest(".btn-edit-conn");
            const logoutBtn = e.target.closest(".btn-logout-conn");
            const card = e.target.closest(".conn-card");
            if (!card) return;
            const id = card.getAttribute("data-id");

            if (delBtn) {
                e.stopPropagation();
                this.handleDeleteClick(delBtn, id);
                return;
            }
            if (editBtn) {
                e.stopPropagation();
                this.openCreateView(id);
                return;
            }
            if (logoutBtn) {
                e.stopPropagation();
                this.logoutConnection(id);
                return;
            }
            this.connectExisting(id);
        });
    },

    // =====================================================================
    // Vista LISTA
    // =====================================================================
    renderList(opts) {
        const container = document.getElementById("connectionsContainer");
        if (!container) return;
        this.scheduleExpiryCheck();
        const connections = Connections.list();
        const activeId = Connections.getActiveId();

        if (connections.length === 0) {
            container.innerHTML = `
                <div class="empty-state">
                    <strong>Todavía no hay conexiones</strong>
                    <span>Crea la primera para empezar a traer datos.</span>
                </div>`;
            return;
        }

        container.innerHTML = connections.map(conn => {
            const isSap = conn.provider === "sap";
            // SAP no es la conexión activa: convive con ella (sesión propia en js/s4.js)
            const isActive = !isSap && conn.id === activeId;
            const isConnectedNow = isSap
                ? !!(window.S4 && S4.isConnected(conn.id))
                : isActive && Provider.key() === conn.provider && Provider.isConnected();
            const icon = this.PROVIDER_ICONS[conn.provider] || "";
            const subtitle = this.buildSubtitle(conn);

            return `
                <div class="conn-card ${isActive ? "active" : ""}" data-id="${conn.id}">
                    <div class="conn-info">
                        <div class="conn-icon"><img src="${icon}" alt="${this.getProviderDisplayName(conn.provider)}" onerror="this.onerror=null;this.src=LoginApp.FALLBACK_ICON"></div>
                        <div class="conn-details">
                            <h3>${this.escapeHtml(conn.name)}</h3>
                            <span>${this.escapeHtml(subtitle)}</span>
                        </div>
                    </div>
                    <div class="conn-side">
                        ${isConnectedNow
                            ? `<button class="badge-status connected btn-logout-conn" title="Cerrar sesión" style="border:none;cursor:pointer;">Conectado</button>`
                            : `<span class="badge-status">Conectar</span>`}
                        <button class="btn-icon btn-edit-conn" title="Editar conexión">✎</button>
                        <button class="btn-icon danger btn-delete-conn" title="Eliminar conexión">✕</button>
                    </div>
                </div>`;
        }).join("");

        // «Conectado» solo miraba la hora de caducidad guardada: se comprueba
        // también contra Google (como mucho una vez por minuto). Si el token
        // ya no vale, se cierra la sesión y la tarjeta pasa a «Conectar».
        const sess = Provider.session();
        if (!(opts && opts.skipValidate) && activeId && Provider.isConnected() && sess && sess.validateSession) {
            sess.validateSession(60000).then(ok => {
                if (!ok) this.renderList({ skipValidate: true });
            });
        }
    },

    /** Repinta la lista justo cuando caduca el token (pasa a «Conectar» sin tener que salir y entrar). */
    scheduleExpiryCheck() {
        if (this._expiryTimer) { clearTimeout(this._expiryTimer); this._expiryTimer = null; }
        const sess = Provider.session();
        const at = (sess && sess.getExpiresAt) ? sess.getExpiresAt() : 0;
        if (!at || !Provider.isConnected()) return;
        const ms = Math.min(at - Date.now() + 1000, 2147483000);
        if (ms > 0) this._expiryTimer = setTimeout(() => this.renderList({ skipValidate: true }), ms);
    },

    buildSubtitle(conn) {
        const label = this.getProviderDisplayName(conn.provider);
        const cfg = conn.config || {};
        if (conn.provider === "bigquery") {
            return cfg.billingProjectId ? `${label} · Facturación: ${cfg.billingProjectId}` : label;
        }
        if (conn.provider === "databricks") {
            let host = "";
            try { host = new URL(cfg.gatewayUrl).host; } catch (e) { /* URL no válida */ }
            const mode = cfg.authMode === "pat" ? " · token personal (pruebas)" : "";
            return host ? `${label} · ${host}${mode}` : label + mode;
        }
        if (conn.provider === "sap") {
            let host = "";
            try { host = new URL(cfg.serviceUrl).host; } catch (e) { /* URL no válida */ }
            const who = (window.S4 && S4.sessionInfo(conn.id)) ? " · " + (S4.sessionInfo(conn.id).user || "") : "";
            return `${label} · ${host || "?"}${cfg.client ? " · mandante " + cfg.client : ""}${who}`;
        }
        if (conn.provider === "sharepoint") {
            const who = (window.MSX && Connections.getActiveId() === conn.id && MSX.getAccountName()) ? " · " + MSX.getAccountName() : "";
            return `${label} · ${cfg.tenant || "cuenta de trabajo"}${who}`;
        }
        if (conn.provider === "snowflake") {
            const mode = cfg.authMode === "pat" ? " · token personal (pruebas)" : "";
            return `${label} · ${cfg.account || "?"}${cfg.warehouse ? " · " + cfg.warehouse : ""}${mode}`;
        }
        return label;
    },

    escapeHtml(str) {
        const div = document.createElement("div");
        div.innerText = str == null ? "" : String(str);
        return div.innerHTML;
    },

    /** Doble clic de seguridad para borrar: primer clic pide confirmación, segundo clic borra. */
    handleDeleteClick(btn, id) {
        if (btn.dataset.confirm === "1") {
            const gone = Connections.getById(id);
            if (gone && gone.provider === "databricks" && window.DBX) DBX.forgetPat((gone.config || {}).gatewayUrl);
            if (gone && gone.provider === "sap" && window.S4) S4.logout(gone.id);
            if (gone && gone.provider === "sharepoint" && window.MSX && Connections.getActiveId() === gone.id) MSX.fullLogout();
            if (gone && gone.provider === "snowflake" && window.SF) {
                SF.forgetSecret("rt", (gone.config || {}).account);
                SF.forgetSecret("pat", (gone.config || {}).account);
            }
            Connections.remove(id);
            this.showAlert("Conexión eliminada.");
            this.renderList();
            return;
        }
        btn.dataset.confirm = "1";
        btn.classList.add("confirm-danger");
        btn.title = "Pulsa de nuevo para confirmar";
        setTimeout(() => {
            btn.dataset.confirm = "";
            btn.classList.remove("confirm-danger");
            btn.title = "Eliminar conexión";
        }, 3000);
    },

    /** Reutiliza los parámetros ya guardados de una conexión y conecta sin volver a preguntarlos. */
    async connectExisting(id) {
        const conn = Connections.getById(id);
        if (!conn) return;

        // SAP: sesión propia, sin tocar la conexión activa del resto del add-in
        if (conn.provider === "sap") {
            await this.connectSap(conn);
            return;
        }

        Connections.setActiveId(conn.id);
        Provider.setKey(conn.provider);
        this.applyConnectionConfig(conn);

        if (!Connections.isImplemented(conn.provider)) {
            this.showAlert(`El conector para ${this.getProviderDisplayName(conn.provider)} estará disponible próximamente.`);
            this.renderList();
            return;
        }

        // Antes bastaba con la hora de caducidad guardada: con el token ya
        // rechazado por Google decía «ya tienes sesión» y no dejaba conectar.
        const sess = Provider.session();
        if (Provider.isConnected() && (!(sess && sess.validateSession) || await sess.validateSession())) {
            this.showAlert(`Ya tienes una sesión activa de ${this.getProviderDisplayName(conn.provider)}.`);
            this.renderList({ skipValidate: true });
            return;
        }

        this.pendingConnectionId = conn.id;
        this.clearMemberCache();   // conexión nueva: valores de filtros/buscador desde la base de datos
        try {
            if (conn.provider === "bigquery") {
                const cfgError = GoogleAuth.validateConfig(conn.config);
                if (cfgError) {
                    this.showAlert(cfgError + " Edita la conexión (✎).", true);
                    return;
                }
                this.startBigQueryAuth(conn);
            } else if (conn.provider === "databricks") {
                const cfgError = DBX.validateConfig(conn.config);
                if (cfgError) {
                    this.showAlert(cfgError + " Edita la conexión (✎).", true);
                    return;
                }
                if (DBX.normalizeConfig(conn.config).authMode === "pat") {
                    if (await DBX.restoreRememberedPat(DBX.normalizeConfig(conn.config).gatewayUrl)) {
                        this.pendingConnectionId = null;
                        this.showAlert("Conectado a Databricks con el token recordado.");
                        this.renderList({ skipValidate: true });
                        return;
                    }
                    // Sin token recordado: hay que volver a pegarlo.
                    this.showAlert("Esta conexión usa un token personal de pruebas: vuelve a introducirlo.");
                    this.openCreateView(conn.id);
                    return;
                }
                this.startDatabricksAuth(conn);
            } else if (conn.provider === "snowflake") {
                const cfgError = SF.validateConfig(conn.config);
                if (cfgError) {
                    this.showAlert(cfgError + " Edita la conexión (✎).", true);
                    return;
                }
                if (SF.normalizeConfig(conn.config).authMode === "pat") {
                    if (await SF.restoreRememberedPat(conn.config)) {
                        this.pendingConnectionId = null;
                        this.showAlert("Conectado a Snowflake con el token recordado.");
                        this.renderList({ skipValidate: true });
                        return;
                    }
                    this.showAlert("Esta conexión usa un token personal de pruebas: vuelve a introducirlo.");
                    this.openCreateView(conn.id);
                    return;
                }
                await this.startSnowflakeAuth(conn);
            } else if (conn.provider === "sharepoint") {
                const cfgError = MSX.validateConfig(conn.config);
                if (cfgError) {
                    this.showAlert(cfgError + " Edita la conexión (✎).", true);
                    return;
                }
                await this.startMicrosoftAuth(conn);
            }
        } catch (err) {
            console.error("Error al conectar:", err);
            this.showAlert("Error al conectar: " + err.message, true);
        }
    },

    /** SAP: pide usuario y contraseña (js/sapPanel.js) y valida con /ping */
    async connectSap(conn) {
        if (!window.S4 || !window.SapLogin) {
            this.showAlert("El conector SAP no está cargado.", true);
            return;
        }
        const cfgError = S4.validateConfig(conn.config);
        if (cfgError) {
            this.showAlert(cfgError + " Edita la conexión (✎).", true);
            return;
        }
        if (S4.isConnected(conn.id)) {
            this.showAlert(`Ya tienes sesión de SAP en «${conn.name}».`);
            return;
        }
        const ok = await SapLogin.prompt(conn.id);
        this.renderList({ skipValidate: true });
        if (ok) {
            const info = S4.sessionInfo(conn.id) || {};
            this.showAlert(`Conectado a SAP como ${info.user || ""} (mandante ${info.client || "?"}, sistema ${info.system || "?"}).`);
        }
    },

    /** Vacía la caché de miembros (buscador de miembros y filtros), ver commands.js. */
    clearMemberCache() {
        try {
            if (typeof window.dracoMemberCacheClear === "function") window.dracoMemberCacheClear();
            else localStorage.removeItem("draco_member_cache_v1");
        } catch (e) { /* sin caché */ }
    },

    /** Cierra la sesión (token OAuth) de una conexión, sin borrar sus parámetros guardados */
    logoutConnection(id) {
        const conn = Connections.getById(id);
        if (!conn) return;

        if (conn.provider === "sap") {
            if (window.S4) S4.logout(conn.id);
            this.showAlert(`Sesión de SAP cerrada para «${conn.name}».`);
            this.renderList();
            return;
        }
        if (conn.provider === "databricks") {
            if (window.DBX) {
                DBX.forgetPat((conn.config || {}).gatewayUrl);   // cerrar sesión = olvidar el token recordado
                DBX.fullLogout();
            }
        } else if (conn.provider === "snowflake") {
            if (window.SF) SF.fullLogout();   // olvida también el refresh token y el PAT recordado
        } else if (conn.provider === "sharepoint") {
            if (window.MSX) MSX.fullLogout();   // olvida también el refresh token y los datos descargados
        } else {
            GoogleAuth.logout();
        }
        this.clearMemberCache();   // al volver a conectar se leen los datos actuales
        this.showAlert(`Sesión cerrada para ${this.getProviderDisplayName(conn.provider)}.`);
        this.renderList();
    },

    /** Carga en BQ los parámetros guardados de una conexión (sin tocar los tokens de sesión) */
    applyConnectionConfig(conn) {
        const cfg = conn.config || {};
        if (conn.provider === "bigquery") {
            BQ.setBillingProject(cfg.billingProjectId || "");
            BQ.setSemanticRepo(cfg.semanticRepo || { type: "", url: "" });
        } else if (conn.provider === "databricks" && window.DBX) {
            DBX.setGateway(cfg.gatewayUrl || "");
        } else if (conn.provider === "snowflake" && window.SF) {
            SF.setConfig(cfg);
        } else if (conn.provider === "sharepoint" && window.MSX) {
            MSX.setConfig(cfg);
        }
    },

    // =====================================================================
    // Vista CREAR / EDITAR
    // =====================================================================
    openCreateView(connectionId) {
        this.editingConnectionId = connectionId;
        this.selectedProvider = null;

        document.getElementById("connName").value = "";
        document.getElementById("bqBillingProject").value = "";
        document.getElementById("bqRepoType").value = "";
        document.getElementById("bqRepoUrl").value = "";
        document.getElementById("bqRepoBranch").value = "";
        document.getElementById("bqRepoToken").value = "";
        document.getElementById("bqAuthMode").value = GoogleAuth.simpleModeAllowed() ? "token" : "backend";
        document.getElementById("bqOAuthClientId").value = "";
        document.getElementById("bqAuthBrokerUrl").value = "";
        const dbxMode = document.getElementById("dbxAuthMode");
        if (dbxMode) {
            dbxMode.value = "oauth";
            document.getElementById("dbxGatewayUrl").value = "";
            document.getElementById("dbxPat").value = "";
            document.getElementById("dbxPat").placeholder = "Token personal de Databricks (dapi...)";
        }
        const sfMode = document.getElementById("sfAuthMode");
        if (sfMode) {
            sfMode.value = "oauth";
            ["sfGatewayUrl", "sfAccount", "sfWarehouse", "sfRole", "sfDatabase", "sfClientId", "sfPat"]
                .forEach(id => { const el = document.getElementById(id); if (el) el.value = ""; });
            document.getElementById("sfPat").placeholder = "Token de acceso programático de Snowflake";
        }
        ["sapServiceUrl", "sapClient", "sapLanguage", "msxTenant", "msxClientId"].forEach(id => { const el = document.getElementById(id); if (el) el.value = ""; });
        const sapLocal = document.getElementById("sapLocalNetwork");
        if (sapLocal) sapLocal.checked = false;
        document.querySelectorAll("#viewCreate .connector-card").forEach(c => c.classList.remove("selected"));

        const title = document.getElementById("createTitle");
        const saveBtn = document.getElementById("btnSaveConnection");

        if (connectionId) {
            const conn = Connections.getById(connectionId);
            if (!conn) return;
            title.innerText = "Editar conexión";
            document.getElementById("connName").value = conn.name;
            this.selectedProvider = conn.provider;

            const cfg = conn.config || {};
            if (conn.provider === "bigquery") {
                document.getElementById("bqBillingProject").value = cfg.billingProjectId || "";
                document.getElementById("bqRepoType").value = (cfg.semanticRepo && cfg.semanticRepo.type) || "";
                document.getElementById("bqRepoUrl").value = (cfg.semanticRepo && cfg.semanticRepo.url) || "";
                document.getElementById("bqRepoBranch").value = (cfg.semanticRepo && cfg.semanticRepo.branch) || "";
                document.getElementById("bqRepoToken").value = GitSession.get(conn.id);
                const auth = GoogleAuth.normalizeConfig(cfg);
                document.getElementById("bqAuthMode").value = auth.authMode;
                document.getElementById("bqOAuthClientId").value = auth.oauthClientId;
                document.getElementById("bqAuthBrokerUrl").value = auth.authBrokerUrl;
            } else if (conn.provider === "databricks" && dbxMode) {
                const auth = DBX.normalizeConfig(cfg);
                dbxMode.value = auth.authMode;
                document.getElementById("dbxGatewayUrl").value = auth.gatewayUrl;
                const remembered = DBX.hasRememberedPat(auth.gatewayUrl);
                document.getElementById("dbxPat").placeholder = remembered
                    ? "Token recordado en este equipo (déjalo vacío para seguir usándolo)"
                    : "Token personal de Databricks (dapi...)";
            } else if (conn.provider === "sap" && window.S4) {
                const c = S4.normalizeConfig(cfg);
                document.getElementById("sapServiceUrl").value = c.serviceUrl;
                document.getElementById("sapClient").value = c.client;
                document.getElementById("sapLanguage").value = c.language;
                document.getElementById("sapLocalNetwork").checked = c.localNetwork;
            } else if (conn.provider === "sharepoint" && window.MSX && document.getElementById("msxTenant")) {
                const c = MSX.normalizeConfig(cfg);
                document.getElementById("msxTenant").value = c.tenant;
                document.getElementById("msxClientId").value = c.clientId;
            } else if (conn.provider === "snowflake" && sfMode) {
                const c = SF.normalizeConfig(cfg);
                sfMode.value = c.authMode;
                document.getElementById("sfGatewayUrl").value = c.gatewayUrl;
                document.getElementById("sfAccount").value = c.account;
                document.getElementById("sfWarehouse").value = c.warehouse;
                document.getElementById("sfRole").value = c.role;
                document.getElementById("sfDatabase").value = c.database;
                document.getElementById("sfClientId").value = c.oauthClientId;
                document.getElementById("sfPat").placeholder = SF.hasRememberedPat(c.account)
                    ? "Token recordado en este equipo (déjalo vacío para seguir usándolo)"
                    : "Token de acceso programático de Snowflake";
            }

            const card = document.querySelector(`#viewCreate .connector-card[data-provider="${conn.provider}"]`);
            if (card) card.classList.add("selected");
        } else {
            title.innerText = "Nueva conexión";
        }

        this.toggleProviderPanels();
        this.updateSaveButton();
        this.switchView("create");
    },

    toggleAuthModeFields() {
        const backend = document.getElementById("bqAuthMode").value === "backend";
        document.getElementById("bqAuthTokenFields").style.display = backend ? "none" : "";
        document.getElementById("bqAuthBackendFields").style.display = backend ? "" : "none";
        const dbxMode = document.getElementById("dbxAuthMode");
        if (dbxMode) document.getElementById("dbxPatFields").style.display = dbxMode.value === "pat" ? "" : "none";
        const sfMode = document.getElementById("sfAuthMode");
        if (sfMode) {
            const pat = sfMode.value === "pat";
            document.getElementById("sfPatFields").style.display = pat ? "" : "none";
            document.getElementById("sfOAuthFields").style.display = pat ? "none" : "";
        }
    },

    toggleProviderPanels() {
        document.getElementById("bigqueryConfigPanel").classList.toggle("visible", this.selectedProvider === "bigquery");
        const dbxPanel = document.getElementById("databricksConfigPanel");
        if (dbxPanel) dbxPanel.classList.toggle("visible", this.selectedProvider === "databricks");
        const sfPanel = document.getElementById("snowflakeConfigPanel");
        if (sfPanel) sfPanel.classList.toggle("visible", this.selectedProvider === "snowflake");
        const sapPanel = document.getElementById("sapConfigPanel");
        if (sapPanel) sapPanel.classList.toggle("visible", this.selectedProvider === "sap");
        const msxPanel = document.getElementById("sharepointConfigPanel");
        if (msxPanel) msxPanel.classList.toggle("visible", this.selectedProvider === "sharepoint");
        this.toggleAuthModeFields();
    },

    updateSaveButton() {
        const btn = document.getElementById("btnSaveConnection");
        if (!this.selectedProvider) {
            btn.disabled = true;
            btn.innerText = "Selecciona un origen de datos";
            return;
        }
        btn.disabled = false;
        const name = this.getProviderDisplayName(this.selectedProvider);
        btn.innerText = this.editingConnectionId ? `Guardar cambios (${name})` : `Crear y conectar (${name})`;
    },

    /** Construye el objeto config a partir de los campos visibles, validando lo mínimo por proveedor */
    collectConfigFromForm() {
        if (this.selectedProvider === "bigquery") {
            return {
                authMode: document.getElementById("bqAuthMode").value,
                oauthClientId: document.getElementById("bqOAuthClientId").value.trim(),
                authBrokerUrl: document.getElementById("bqAuthBrokerUrl").value.trim().replace(/\/+$/, ""),
                billingProjectId: document.getElementById("bqBillingProject").value.trim(),
                semanticRepo: {
                    type: document.getElementById("bqRepoType").value,
                    url: document.getElementById("bqRepoUrl").value.trim(),
                    branch: document.getElementById("bqRepoBranch").value.trim(),
                    token: ""   // el PAT solo vive en la sesión (GitSession, auditoría F-06)
                }
            };
        }
        if (this.selectedProvider === "databricks") {
            // El token personal (modo pruebas) NO se guarda en la conexión.
            return {
                authMode: document.getElementById("dbxAuthMode").value,
                gatewayUrl: DBX.normalizeGateway(document.getElementById("dbxGatewayUrl").value)
            };
        }
        if (this.selectedProvider === "sap") {
            // Usuario y contraseña NO se guardan en la conexión (se piden al conectar).
            return S4.normalizeConfig({
                serviceUrl: document.getElementById("sapServiceUrl").value,
                client: document.getElementById("sapClient").value,
                language: document.getElementById("sapLanguage").value,
                localNetwork: document.getElementById("sapLocalNetwork").checked
            });
        }
        if (this.selectedProvider === "sharepoint") {
            // El token de Microsoft NO se guarda en la conexión.
            return MSX.normalizeConfig({
                tenant: document.getElementById("msxTenant").value,
                clientId: document.getElementById("msxClientId").value
            });
        }
        if (this.selectedProvider === "snowflake") {
            // El token (OAuth o PAT) NO se guarda en la conexión.
            const v = (id) => document.getElementById(id).value;
            return SF.normalizeConfig({
                authMode: v("sfAuthMode"),
                gatewayUrl: v("sfGatewayUrl"),
                account: v("sfAccount"),
                warehouse: v("sfWarehouse"),
                role: v("sfRole"),
                database: v("sfDatabase"),
                oauthClientId: v("sfClientId")
            });
        }
        return {};
    },

    validateConfig(provider, config) {
        if (provider === "bigquery") return GoogleAuth.validateConfig(config);
        if (provider === "sap") return window.S4 ? S4.validateConfig(config) : "El conector SAP no está cargado.";
        if (provider === "sharepoint") return window.MSX ? MSX.validateConfig(config) : "El conector Excel / SharePoint no está cargado.";
        if (provider === "databricks") {
            const err = DBX.validateConfig(config);
            if (err) return err;
            if (DBX.normalizeConfig(config).authMode === "pat" && !document.getElementById("dbxPat").value.trim()
                && !DBX.hasRememberedPat(DBX.normalizeConfig(config).gatewayUrl)) {
                return "Pega el token personal de Databricks (dapi...).";
            }
        }
        if (provider === "snowflake") {
            const err = SF.validateConfig(config);
            if (err) return err;
            if (config.authMode === "pat" && !document.getElementById("sfPat").value.trim() && !SF.hasRememberedPat(config.account)) {
                return "Pega el token de acceso programático (PAT) de Snowflake.";
            }
        }
        return null;
    },

    async saveConnection() {
        if (!this.selectedProvider) return;

        const name = document.getElementById("connName").value.trim();
        const config = this.collectConfigFromForm();
        const validationError = this.validateConfig(this.selectedProvider, config);
        if (validationError) {
            this.showAlert(validationError, true);
            return;
        }

        let conn;
        if (this.editingConnectionId) {
            conn = Connections.update(this.editingConnectionId, {
                name: name || undefined,
                provider: this.selectedProvider,
                config
            });
        } else {
            conn = Connections.create({ name, provider: this.selectedProvider, config });
        }
        // PAT de Git: solo en la sesión (auditoría F-06)
        if (this.selectedProvider === "bigquery") {
            GitSession.set(conn.id, document.getElementById("bqRepoToken").value);
        }

        // SAP: no pasa a ser la conexión activa; se pide usuario/contraseña
        if (conn.provider === "sap") {
            if (window.S4) S4.logout(conn.id);   // config cambiada: sesión nueva
            this.switchView("list");
            await this.connectSap(conn);
            return;
        }

        Connections.setActiveId(conn.id);
        Provider.setKey(conn.provider);
        this.applyConnectionConfig(conn);

        if (!Connections.isImplemented(conn.provider)) {
            this.showAlert(`Conexión guardada. El conector para ${this.getProviderDisplayName(conn.provider)} estará disponible próximamente.`);
            this.switchView("list");
            return;
        }

        this.pendingConnectionId = conn.id;
        this.clearMemberCache();   // conexión nueva: valores de filtros/buscador desde la base de datos
        try {
            if (conn.provider === "bigquery") {
                this.startBigQueryAuth(conn);
            } else if (conn.provider === "databricks") {
                if (DBX.normalizeConfig(conn.config).authMode === "pat") {
                    const patEl = document.getElementById("dbxPat");
                    const pat = patEl.value.trim();
                    const gw = DBX.normalizeConfig(conn.config).gatewayUrl;
                    const remEl = document.getElementById("dbxPatRemember");
                    const remember = !!(remEl && remEl.checked && DBX.canRememberPat());
                    let msg;
                    if (pat) {
                        DBX.connectWithPat(conn.config, pat);
                        if (remember && await DBX.rememberPat(gw, pat)) msg = "Conectado a Databricks. Token recordado en este equipo (cifrado).";
                        else { DBX.forgetPat(gw); msg = "Conectado a Databricks con token personal (solo pruebas)."; }
                    } else if (await DBX.restoreRememberedPat(gw)) {
                        msg = "Conectado a Databricks con el token recordado.";
                    } else {
                        throw new Error("Pega el token personal de Databricks (dapi...).");
                    }
                    patEl.value = "";
                    this.pendingConnectionId = null;
                    this.showAlert(msg);
                    this.switchView("list");
                } else {
                    this.startDatabricksAuth(conn);
                }
            } else if (conn.provider === "snowflake") {
                if (conn.config.authMode === "pat") {
                    const patEl = document.getElementById("sfPat");
                    const pat = patEl.value.trim();
                    const remEl = document.getElementById("sfPatRemember");
                    const remember = !!(remEl && remEl.checked && SF.canRememberPat());
                    let msg;
                    if (pat) {
                        SF.connectWithPat(conn.config, pat);
                        if (remember && await SF.rememberPat(conn.config.account, pat)) msg = "Conectado a Snowflake. Token recordado en este equipo (cifrado).";
                        else { SF.forgetSecret("pat", conn.config.account); msg = "Conectado a Snowflake con token personal (solo pruebas)."; }
                    } else if (await SF.restoreRememberedPat(conn.config)) {
                        msg = "Conectado a Snowflake con el token recordado.";
                    } else {
                        throw new Error("Pega el token de acceso programático (PAT) de Snowflake.");
                    }
                    patEl.value = "";
                    this.pendingConnectionId = null;
                    this.showAlert(msg);
                    this.switchView("list");
                } else {
                    await this.startSnowflakeAuth(conn);
                }
            } else if (conn.provider === "sharepoint") {
                MSX.fullLogout();   // conexión nueva o cambiada: sesión y datos nuevos
                await this.startMicrosoftAuth(conn);
            }
        } catch (err) {
            console.error("Error al iniciar la conexión:", err);
            this.showAlert("Error al iniciar la conexión: " + err.message, true);
        }
    },

    // =====================================================================
    // OAuth: apertura de ventana de login (Office dialog o popup de navegador)
    // =====================================================================
    openAuthWindow(authUrl) {
        const isOfficeEnvironment = typeof Office !== "undefined" &&
            Office.context &&
            Office.context.ui &&
            typeof Office.context.ui.displayDialogAsync === "function";

        if (isOfficeEnvironment) {
            const dialogOptions = { height: 60, width: 40, displayInIframe: false };

            Office.context.ui.displayDialogAsync(authUrl, dialogOptions, (asyncResult) => {
                if (asyncResult.status === Office.AsyncResultStatus.Failed) {
                    console.error("Error al abrir diálogo de autenticación:", asyncResult.error.message);
                    this.showAlert("No se pudo abrir la ventana de login. Código: " + asyncResult.error.code + " - " + asyncResult.error.message, true);
                    return;
                }

                this.authDialog = asyncResult.value;
                this.authDialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
                    this.handleAuthResponse(arg.message);
                });
            });
        } else {
            const width = 500, height = 650;
            const left = (window.screen.width / 2) - (width / 2);
            const top = (window.screen.height / 2) - (height / 2);
            window.open(authUrl, "AuthWindow", `width=${width},height=${height},top=${top},left=${left}`);
        }
    },

    /** Inicia sesión con Google según el modo de la conexión (ver js/google-auth.js) */
    startBigQueryAuth(conn) {
        if (window.location.protocol === "file:") {
            console.error("No se puede ejecutar desde file://. Debes usar un servidor web local (ej. Live Server o http://localhost).");
            this.showAlert("Error: no se puede ejecutar desde un archivo local (file://). Usa Live Server o un servidor HTTP.", true);
            return;
        }

        const redirectUri = new URL("auth-callback.html", window.location.href).href;
        const authUrl = GoogleAuth.buildLoginUrl((conn && conn.config) || {}, redirectUri);
        this.openAuthWindow(authUrl);
    },

    /** Inicia sesión en Databricks a través de la pasarela del cliente (ver js/databricks.js) */
    startDatabricksAuth(conn) {
        if (window.location.protocol === "file:") {
            this.showAlert("Error: no se puede ejecutar desde un archivo local (file://). Usa Live Server o un servidor HTTP.", true);
            return;
        }
        const redirectUri = new URL("auth-callback.html", window.location.href).href;
        const authUrl = DBX.buildLoginUrl((conn && conn.config) || {}, redirectUri);
        this.openAuthWindow(authUrl);
    },

    /** Inicia sesión en Snowflake: login de Snowflake en el diálogo; el canje del código va por la pasarela. */
    async startSnowflakeAuth(conn) {
        if (window.location.protocol === "file:") {
            this.showAlert("Error: no se puede ejecutar desde un archivo local (file://). Usa Live Server o un servidor HTTP.", true);
            return;
        }
        const redirectUri = new URL("auth-callback-snowflake.html", window.location.href).href;
        const authUrl = await SF.buildLoginUrl((conn && conn.config) || {}, redirectUri);
        // El diálogo de Office abre primero una página de draco-epm.es que
        // redirige a la de Snowflake (cada cliente tiene su dominio de cuenta).
        const start = new URL("auth-start-snowflake.html", window.location.href).href;
        this.openAuthWindow(start + "#" + encodeURIComponent(authUrl));
    },

    /**
     * Excel / SharePoint: login de Microsoft (Entra ID) en el diálogo. Vuelve a
     * auth-callback-fabric.html (la misma URI de redirección que Fabric).
     */
    async startMicrosoftAuth(conn) {
        if (window.location.protocol === "file:") {
            this.showAlert("Error: no se puede ejecutar desde un archivo local (file://). Usa Live Server o un servidor HTTP.", true);
            return;
        }
        const redirectUri = new URL("auth-callback-fabric.html", window.location.href).href;
        const authUrl = await MSX.buildLoginUrl((conn && conn.config) || {}, redirectUri);
        // El diálogo de Office abre primero una página de draco-epm.es que
        // redirige a la de Microsoft (como con Snowflake).
        const start = new URL("auth-start-microsoft.html", window.location.href).href;
        this.openAuthWindow(start + "#" + encodeURIComponent(authUrl));
    },

    /**
     * Listener para recibir mensajes cuando se ejecuta fuera del entorno de Office (navegador estándar)
     */
    setupBrowserMessageListener() {
        window.addEventListener("message", (event) => {
            // SEGURIDAD: se comprueba el origen antes de procesar el
            // mensaje (antes se aceptaba cualquier origen). auth-callback.html
            // responde con window.location.origin en vez de "*", así que aquí debe
            // coincidir con el propio origen de este add-in.
            if (event.origin !== window.location.origin) return;
            if (typeof event.data === "string") {
                try {
                    const data = JSON.parse(event.data);
                    if (data.status) {
                        this.handleAuthResponse(event.data);
                    }
                } catch (e) {
                    // Ignorar mensajes de otros orígenes
                }
            }
        });
    },

    /**
     * Maneja la respuesta recibida tras el login, de cualquier proveedor
     */
    async handleAuthResponse(messageString) {
        try {
            const response = JSON.parse(messageString);

            // Excel / SharePoint: vuelve por la página de Fabric (provider "fabric")
            if ((response.provider === "fabric" || response.provider === "sharepoint") && window.MSX
                && (response.status !== "success" || MSX.ownsState(response.state))) {
                if (this.authDialog) { this.authDialog.close(); this.authDialog = null; }
                if (response.status === "success" && await MSX.acceptResponse(response)) {
                    Provider.setKey("sharepoint");
                    if (typeof TaskPaneApp !== "undefined" && typeof TaskPaneApp.applyPlanningGateUI === "function") {
                        TaskPaneApp.applyPlanningGateUI();
                    } else if (window.DracoPlanningGate) {
                        DracoPlanningGate.syncRibbon();
                    }
                    this.showAlert("¡Conexión con Excel / SharePoint establecida con éxito!" + (MSX.getAccountName() ? " (" + MSX.getAccountName() + ")" : ""));
                    this.switchView("list");
                } else {
                    this.showAlert("Error de autenticación con Microsoft: " + (response.error || "Desconocido"), true);
                }
            } else if (response.provider === "snowflake") {
                // Cerrar el diálogo ya: el canje del código tarda un poco
                if (this.authDialog) { this.authDialog.close(); this.authDialog = null; }
                if (await SF.acceptResponse(response)) {
                    Provider.setKey("snowflake");
                    if (typeof TaskPaneApp !== "undefined" && typeof TaskPaneApp.applyPlanningGateUI === "function") {
                        TaskPaneApp.applyPlanningGateUI();
                    } else if (window.DracoPlanningGate) {
                        DracoPlanningGate.syncRibbon();
                    }
                    this.showAlert("¡Conexión con Snowflake establecida con éxito!");
                    this.switchView("list");
                } else {
                    this.showAlert("Error de autenticación con Snowflake: " + (response.error || "Desconocido"), true);
                }
            } else if (response.provider === "databricks") {
                if (DBX.acceptResponse(response)) {
                    Provider.setKey("databricks");
                    if (typeof TaskPaneApp !== "undefined" && typeof TaskPaneApp.applyPlanningGateUI === "function") {
                        TaskPaneApp.applyPlanningGateUI();
                    } else if (window.DracoPlanningGate) {
                        DracoPlanningGate.syncRibbon();
                    }
                    this.showAlert("¡Conexión con Databricks establecida con éxito!");
                    this.switchView("list");
                } else {
                    const err = response.error === "usuario_no_autorizado"
                        ? "tu usuario no pertenece a un dominio autorizado por el cliente"
                        : (response.error || "Desconocido");
                    this.showAlert("Error de autenticación con Databricks: " + err, true);
                }
            } else if (response.provider === "bigquery") {
                // GoogleAuth comprueba el `state` y guarda el token (sessionStorage).
                // Con Shared Runtime (ver manifest), commands.js corre en el
                // mismo proceso que este panel y lo comparte.
                if (GoogleAuth.acceptResponse(response)) {
                    Provider.setKey("bigquery");
                    if (typeof TaskPaneApp !== "undefined" && typeof TaskPaneApp.applyPlanningGateUI === "function") {
                        TaskPaneApp.applyPlanningGateUI();
                    } else if (window.DracoPlanningGate) {
                        DracoPlanningGate.syncRibbon();
                    }
                    if (window.DracoPlanningGate && !DracoPlanningGate.canWrite()) {
                        this.showAlert("Conectado a BigQuery con permiso de solo lectura: la planificación no estará disponible.");
                    } else {
                        this.showAlert("¡Conexión con Google BigQuery establecida con éxito!");
                    }
                    this.switchView("list");
                } else {
                    console.error("Error en autenticación:", response.error);
                    this.showAlert("Error de autenticación: " + (response.error || "Desconocido"), true);
                }
            }
        } catch (err) {
            console.error("Error leyendo respuesta de autenticación:", err);
            this.showAlert("Error al procesar la respuesta de login: " + err.message, true);
        } finally {
            this.pendingConnectionId = null;
            if (this.authDialog) {
                this.authDialog.close();
                this.authDialog = null;
            }
        }
    }
};

// taskpane.html (mostrarVistaEpm) y commands.js usan window.LoginApp para
// repintar la lista al entrar en la pestaña Conexión: con «const» no existía
// en window y esa comprobación no se hacía nunca.
window.LoginApp = LoginApp;

// Inicialización garantizada tras la definición del objeto LoginApp
if (typeof Office !== "undefined") {

    Office.onReady(() => {
        LoginApp.init();
    });
} else {
    document.addEventListener("DOMContentLoaded", () => {
        LoginApp.init();
    });
}
