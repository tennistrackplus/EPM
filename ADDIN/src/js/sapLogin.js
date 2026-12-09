/**
 * ============================================================
 * EPM ADD-IN — VENTANA DE LOGIN DE SAP (dentro del panel)
 * ============================================================
 * SapLogin.prompt(connectionId): pide usuario y contraseña de SAP y los
 * valida con /ping (js/s4.js). La contraseña solo queda en memoria. Si es
 * incorrecta no se reintenta sola (SAP bloquea el usuario tras varios
 * fallos). La usan la pestaña Conexión (login.js) y los informes sobre
 * modelos de SAP (sapReport.js) cuando no hay sesión.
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

    window.SapLogin = SapLogin;
})();
