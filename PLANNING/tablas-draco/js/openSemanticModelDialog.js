/**
 * Diálogo independiente "Abrir modelo semántico (.lkml)".
 * ------------------------------------------------------------------------
 * Se abre con Office.context.ui.displayDialogAsync directamente desde el
 * botón del ribbon "Abrir modelo semántico" (ver commands.js) o desde el
 * botón "📂 Abrir" del taskpane (ver semantic_model.js), en ambos casos a
 * través de js/lkmlOpenBridge.js: es la MISMA página independiente, no un
 * popup superpuesto dentro del taskpane. No tiene acceso al modelo de
 * objetos de Excel ni a Office.context.document.settings (igual que
 * dataPreview.html / hierarchyPreview.html): solo usa las conexiones
 * guardadas (localStorage, compartido con el resto del add-in) y el
 * repositorio Git elegido (GitRepo, vía fetch).
 *
 * Al pulsar "Seleccionar": pide el nombre del modelo semántico (obligatorio),
 * lee el fichero .lkml elegido (local o del repositorio, vía
 * GitRepo.getFileContent), lo convierte en un modelo semántico con
 * LkmlImport.parseContent (ver js/lkmlImport.js) y lo envía a quien abrió
 * el diálogo con Office.context.ui.messageParent(), porque este diálogo NO
 * tiene acceso a SemanticModelStore. Es js/lkmlOpenBridge.js, en el lado
 * que sí tiene ese acceso, quien lo guarda de verdad y cierra el diálogo.
 */

let lkmlSelection = null; // { source: "local"|"server"|"dbx", file?: File, connectionId?, path?, name?, catalog?, schema?, view? }

// Peticiones a quien abrió el diálogo (pestaña Databricks): las consultas a
// Databricks las hace el panel/cinta con su sesión (js/lkmlOpenBridge.js).
let dbxSeq = 0;
const dbxPending = new Map();
function dbxAsk(op, args) {
    return new Promise((resolve, reject) => {
        const id = ++dbxSeq;
        const timer = setTimeout(() => { dbxPending.delete(id); reject(new Error("Databricks no ha respondido a tiempo.")); }, 120000);
        dbxPending.set(id, { resolve, reject, timer });
        Office.context.ui.messageParent(JSON.stringify({ dbxRequest: id, op, args: args || {} }));
    });
}

// Peticiones de la pestaña SAP: las hace el panel con su sesión de SAP
// (js/s4.js en LkmlOpenBridge). La contraseña solo pasa por aquí al iniciar
// sesión y no se guarda en el diálogo.
let sapSeq = 0;
const sapPending = new Map();
function sapAsk(op, args) {
    return new Promise((resolve, reject) => {
        const id = ++sapSeq;
        const timer = setTimeout(() => { sapPending.delete(id); reject(new Error("SAP no ha respondido a tiempo.")); }, 180000);
        sapPending.set(id, { resolve, reject, timer });
        Office.context.ui.messageParent(JSON.stringify({ sapRequest: id, op, args: args || {} }));
    });
}

function sapConnections() {
    try {
        return (typeof Connections !== "undefined" && Connections.list)
            ? Connections.list().filter(c => c.provider === "sap") : [];
    } catch (e) { return []; }
}

function sapListHint(text) {
    const list = document.getElementById("sapQueryList");
    list.classList.add("is-empty");
    list.innerHTML = `<span class="lkml-empty-hint">${draco_escapeHtml(text)}</span>`;
    if (lkmlSelection && lkmlSelection.source === "sap") { lkmlSelection = null; updateLkmlConfirmButtonState(); }
}

async function sapCheckStatus() {
    const connectionId = document.getElementById("sapConnSelect").value;
    document.getElementById("sapLoginBox").style.display = "none";
    document.getElementById("sapSearchBox").style.display = "none";
    if (!connectionId) { sapListHint("Elige una conexión SAP."); return; }
    sapListHint("Comprobando sesión de SAP…");
    try {
        const st = await sapAsk("status", { connectionId });
        if (st && st.connected) {
            document.getElementById("sapSearchBox").style.display = "";
            if (sapFavorites(connectionId).length) sapShowFavorites();
            else sapListHint("Busca una query por su nombre técnico, su vista CDS o parte de su descripción, o pulsa «Ver todas». Márcalas con ☆ para tenerlas como favoritas.");
            document.getElementById("sapSearch").focus();
        } else {
            document.getElementById("sapLoginBox").style.display = "";
            sapListHint("Inicia sesión en SAP para ver las queries.");
            document.getElementById(document.getElementById("sapDlgUser").value ? "sapDlgPwd" : "sapDlgUser").focus();
        }
    } catch (err) {
        sapListHint(err.message || "No se ha podido comprobar la sesión de SAP.");
    }
}

async function sapLogin() {
    const connectionId = document.getElementById("sapConnSelect").value;
    const userEl = document.getElementById("sapDlgUser");
    const pwdEl = document.getElementById("sapDlgPwd");
    const btn = document.getElementById("sapDlgLoginBtn");
    if (!connectionId || !userEl.value.trim() || !pwdEl.value) { showToast("Indica usuario y contraseña de SAP.", "error"); return; }
    btn.disabled = true; btn.textContent = "Conectando…";
    try {
        await sapAsk("login", { connectionId, user: userEl.value.trim(), password: pwdEl.value });
        pwdEl.value = "";
        showToast("Conectado a SAP.");
        await sapCheckStatus();
    } catch (err) {
        pwdEl.value = "";   // no se reintenta con la misma contraseña (bloqueo de usuario en SAP)
        showToast(err.message || "No se ha podido iniciar sesión en SAP.", "error", 8000);
    } finally {
        btn.disabled = false; btn.textContent = "Conectar";
    }
}

// Queries favoritas de SAP: por conexión, en este equipo (localStorage del add-in,
// se mantienen entre versiones y libros). Al abrir se ven solo las favoritas.
function sapFavKey(connectionId) { return "draco_sap_fav_queries_" + connectionId; }
function sapFavorites(connectionId) {
    try { const v = JSON.parse(localStorage.getItem(sapFavKey(connectionId)) || "[]"); return Array.isArray(v) ? v : []; }
    catch (e) { return []; }
}
function sapSetFavorites(connectionId, list) {
    try { localStorage.setItem(sapFavKey(connectionId), JSON.stringify(list)); }
    catch (e) { showToast("No se han podido guardar las favoritas en este equipo.", "error"); }
}
function sapIsFavorite(connectionId, query) {
    return sapFavorites(connectionId).some(f => String(f.query).toUpperCase() === String(query).toUpperCase());
}
function sapToggleFavorite(connectionId, q) {
    const favs = sapFavorites(connectionId);
    const i = favs.findIndex(f => String(f.query).toUpperCase() === String(q.query).toUpperCase());
    if (i >= 0) favs.splice(i, 1);
    else favs.push({ query: q.query, description: q.description || "", infoprovider: q.infoprovider || "" });
    favs.sort((a, b) => String(a.query).localeCompare(String(b.query)));
    sapSetFavorites(connectionId, favs);
    return i < 0;
}

function sapRenderQueries(connectionId, queries, favoritesView) {
    const list = document.getElementById("sapQueryList");
    list.classList.remove("is-empty");
    list.innerHTML = "";
    queries.forEach(q => {
        const generated = !!q.infoprovider;
        const text = q.query + (q.description ? " — " + q.description : "") + (generated ? "" : "  (sin generar: ejecútala una vez en RSRT)");
        const row = dbxRow(generated ? "📊" : "⚠", text, (r) => {
            if (!generated) { showToast("Esta query no está generada todavía: ejecútala una vez en RSRT y vuelve a buscar.", "error", 7000); return; }
            list.querySelectorAll(".lkml-server-item.selected").forEach(el => el.classList.remove("selected"));
            r.classList.add("selected");
            lkmlSelection = { source: "sap", connectionId, query: q.query, description: q.description || "" };
            prefillModelName(q.query + (q.description ? " - " + q.description : ""));
            updateLkmlConfirmButtonState();
        });
        // Estrella: marcar / quitar de favoritas
        const star = document.createElement("button");
        star.type = "button";
        star.style.cssText = "margin-left:auto;background:none;border:none;cursor:pointer;font-size:15px;line-height:1;padding:0 4px;color:var(--brand-primary,#0F6CBD);";
        const paint = () => {
            const fav = sapIsFavorite(connectionId, q.query);
            star.textContent = fav ? "★" : "☆";
            star.title = fav ? "Quitar de favoritas" : "Añadir a favoritas";
        };
        paint();
        star.addEventListener("click", (e) => {
            e.stopPropagation();
            const added = sapToggleFavorite(connectionId, q);
            paint();
            if (!added && favoritesView) {
                row.remove();
                if (!list.querySelector(".lkml-server-item")) sapListHint("No tienes queries favoritas. Busca una query o pulsa «Ver todas» y márcala con ☆.");
            }
        });
        row.style.display = "flex";
        row.style.alignItems = "center";
        row.appendChild(star);
        list.appendChild(row);
    });
}

function sapShowFavorites() {
    const connectionId = document.getElementById("sapConnSelect").value;
    if (!connectionId) return;
    const favs = sapFavorites(connectionId);
    if (!favs.length) { sapListHint("No tienes queries favoritas. Busca una query o pulsa «Ver todas» y márcala con ☆."); return; }
    sapRenderQueries(connectionId, favs, true);
}

async function sapSearch(all) {
    const connectionId = document.getElementById("sapConnSelect").value;
    if (!connectionId) return;
    const search = all === true ? "" : document.getElementById("sapSearch").value.trim();
    if (all === true) document.getElementById("sapSearch").value = "";
    sapListHint("Buscando queries…");
    try {
        const queries = await sapAsk("queries", { connectionId, search });
        if (!queries || !queries.length) { sapListHint("No hay queries que coincidan."); return; }
        sapRenderQueries(connectionId, queries, false);
    } catch (err) {
        sapListHint(err.message || "Error al buscar queries.");
        if (/sesión/i.test(err.message || "")) sapCheckStatus();
    }
}

function initSapTab() {
    const conns = sapConnections();
    if (!conns.length) return;
    document.getElementById("lkmlTabSap").style.display = "";
    const sel = document.getElementById("sapConnSelect");
    sel.innerHTML = conns.map(c => `<option value="${draco_escapeHtml(c.id)}">${draco_escapeHtml(c.name)}</option>`).join("");
    sel.addEventListener("change", sapCheckStatus);
    document.getElementById("lkmlTabSap").addEventListener("click", () => { setLkmlActiveTab("sap"); sapCheckStatus(); });
    document.getElementById("sapDlgLoginBtn").addEventListener("click", sapLogin);
    document.getElementById("sapDlgPwd").addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); sapLogin(); } });
    document.getElementById("sapSearchBtn").addEventListener("click", () => sapSearch(false));
    document.getElementById("sapAllBtn").addEventListener("click", () => sapSearch(true));
    document.getElementById("sapFavBtn").addEventListener("click", sapShowFavorites);
    document.getElementById("sapSearch").addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); sapSearch(false); } });
}

function isDatabricksActive() {
    const active = (typeof Connections !== "undefined" && Connections.getActive) ? Connections.getActive() : null;
    return !!(active && active.provider === "databricks");
}

function fillSelect(sel, items, placeholder) {
    sel.innerHTML = "";
    const first = document.createElement("option");
    first.value = ""; first.textContent = placeholder;
    sel.appendChild(first);
    items.forEach(v => { const o = document.createElement("option"); o.value = v; o.textContent = v; sel.appendChild(o); });
    sel.disabled = false;
}

async function loadDbxCatalogs() {
    const sel = document.getElementById("dbxCatalog");
    try {
        fillSelect(sel, await dbxAsk("catalogs"), "— Elige un catálogo —");
    } catch (err) {
        sel.innerHTML = "<option value=\"\">Error al cargar</option>";
        showToast(err.message, "error", 6000);
    }
}

// La lista de abajo enseña primero los esquemas del catálogo y, al elegir
// uno, sus Metric Views (con una fila para volver a los esquemas).
function dbxRow(icon, text, onPick, extraClass) {
    const row = document.createElement("div");
    row.className = "lkml-server-item" + (extraClass ? " " + extraClass : "");
    row.tabIndex = 0;   // también con teclado: Tab y Enter
    const i = document.createElement("span"); i.textContent = icon;
    const l = document.createElement("span"); l.textContent = text;
    row.appendChild(i); row.appendChild(l);
    row.addEventListener("click", () => onPick(row));
    row.addEventListener("keydown", (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); onPick(row); } });
    return row;
}

function resetDbxViews(hint) {
    const list = document.getElementById("dbxViewList");
    list.classList.add("is-empty");
    list.innerHTML = `<span class="lkml-empty-hint">${draco_escapeHtml(hint)}</span>`;
    if (lkmlSelection && lkmlSelection.source === "dbx") { lkmlSelection = null; updateLkmlConfirmButtonState(); }
}

function setDbxListLabel(text) {
    const lab = document.getElementById("dbxListLabel");
    if (lab) lab.textContent = text;
}

async function loadDbxSchemas() {
    const cat = document.getElementById("dbxCatalog").value;
    setDbxListLabel("Esquema");
    if (!cat) { resetDbxViews("Elige un catálogo para ver sus esquemas."); return; }
    resetDbxViews("Cargando esquemas…");
    try {
        const schemas = await dbxAsk("schemas", { catalog: cat });
        if (document.getElementById("dbxCatalog").value !== cat) return;   // ya se eligió otro catálogo
        if (!schemas.length) { resetDbxViews("Este catálogo no tiene esquemas."); return; }
        const list = document.getElementById("dbxViewList");
        list.classList.remove("is-empty");
        list.innerHTML = "";
        schemas.forEach(sc => list.appendChild(dbxRow("📁", sc, () => loadDbxViews(cat, sc))));
    } catch (err) {
        resetDbxViews(err.message || "Error al listar los esquemas.");
    }
}

async function loadDbxViews(catalog, schema) {
    setDbxListLabel("Metric Views de " + schema);
    resetDbxViews("Cargando Metric Views…");
    try {
        const views = await dbxAsk("views", { catalog, schema });
        if (document.getElementById("dbxCatalog").value !== catalog) return;
        const list = document.getElementById("dbxViewList");
        list.classList.remove("is-empty");
        list.innerHTML = "";
        list.appendChild(dbxRow("⬅", "Volver a los esquemas de " + catalog, () => loadDbxSchemas(), "dbx-back"));
        if (!views.length) {
            const hint = document.createElement("span");
            hint.className = "lkml-empty-hint";
            hint.textContent = "Este esquema no tiene Metric Views.";
            list.appendChild(hint);
            return;
        }
        views.forEach(view => list.appendChild(dbxRow("📊", view, (row) => {
            list.querySelectorAll(".lkml-server-item.selected").forEach(el => el.classList.remove("selected"));
            row.classList.add("selected");
            lkmlSelection = { source: "dbx", catalog, schema, view };
            prefillModelName(String(view).replace(/_metrics$/i, ""));
            updateLkmlConfirmButtonState();
        })));
    } catch (err) {
        resetDbxViews(err.message || "Error al listar las Metric Views.");
    }
}

function showToast(message, type = "success", duration = 3500) {

    const container = document.getElementById("appToastContainer");

    if (!container) {
        alert(message);
        return;
    }

    const toast = document.createElement("div");
    toast.className = `app-toast ${type === "error" ? "error" : "success"}`;
    toast.textContent = (type === "error" ? "⚠ " : "✔ ") + message;

    container.appendChild(toast);

    requestAnimationFrame(() => toast.classList.add("visible"));

    setTimeout(() => {
        toast.classList.remove("visible");
        setTimeout(() => toast.remove(), 250);
    }, duration);

}

function closeDialog() {
    try {
        if (Office.context.ui && typeof Office.context.ui.closeContainer === "function") {
            Office.context.ui.closeContainer();
            return;
        }
    } catch (error) {
        console.error("Error al cerrar el diálogo con closeContainer:", error);
    }
    // Alternativa por si closeContainer no está disponible en este host:
    // el diálogo también es una ventana normal, así que window.close()
    // debería cerrarla igualmente.
    try {
        window.close();
    } catch (error2) {
        console.error("Error al cerrar la ventana del diálogo:", error2);
    }
}

function setLkmlActiveTab(tabId) {
    document.getElementById("lkmlTabServer").classList.toggle("active", tabId === "server");
    document.getElementById("lkmlTabLocal").classList.toggle("active", tabId === "local");
    document.getElementById("lkmlTabDbx").classList.toggle("active", tabId === "dbx");
    document.getElementById("lkmlPanelServer").classList.toggle("active", tabId === "server");
    document.getElementById("lkmlPanelLocal").classList.toggle("active", tabId === "local");
    document.getElementById("lkmlPanelDbx").classList.toggle("active", tabId === "dbx");
    const sapTab = document.getElementById("lkmlTabSap"), sapPanel = document.getElementById("lkmlPanelSap");
    if (sapTab) sapTab.classList.toggle("active", tabId === "sap");
    if (sapPanel) sapPanel.classList.toggle("active", tabId === "sap");
    // La selección es de la pestaña en la que se hizo
    if (lkmlSelection && lkmlSelection.source !== tabId) lkmlSelection = null;
    updateLkmlConfirmButtonState();
}

function populateLkmlConnectionSelect() {
    const select = document.getElementById("lkmlServerConnection");
    if (!select) return;

    const connections = (typeof Connections !== "undefined" && typeof Connections.list === "function")
        ? Connections.list() : [];
    const withRepo = connections.filter(c => {
        const repo = c.config && c.config.semanticRepo;
        return repo && (repo.type === "github" || repo.type === "gitlab") && repo.url;
    });

    select.innerHTML = "";
    if (withRepo.length === 0) {
        select.innerHTML = "<option value=\"\">— Ninguna conexión tiene repositorio configurado —</option>";
        select.disabled = true;
        return;
    }

    select.disabled = false;
    select.innerHTML = "<option value=\"\">— Selecciona una conexión —</option>";
    withRepo.forEach(conn => {
        const opt = document.createElement("option");
        opt.value = conn.id;
        opt.textContent = `${conn.name} (${conn.config.semanticRepo.type === "github" ? "GitHub" : "GitLab"})`;
        select.appendChild(opt);
    });

    const activeId = Connections.getActiveId ? Connections.getActiveId() : null;
    if (activeId && withRepo.some(c => c.id === activeId)) select.value = activeId;
}

// Lista el contenido de la carpeta actual del repositorio de la conexión
// elegida (vía GitRepo: solo metadatos — nombre/ruta/tipo — nunca el
// contenido de ningún fichero). Las carpetas navegan; los .lkml se
// pueden seleccionar.
async function updateLkmlServerList() {
    const list = document.getElementById("lkmlServerList");
    if (!list) return;

    const connectionId = document.getElementById("lkmlServerConnection").value;
    const path = document.getElementById("lkmlServerPath").value.trim();

    if (!connectionId) {
        list.classList.add("is-empty");
        list.innerHTML = "<span class=\"lkml-empty-hint\">Selecciona una conexión para explorar los ficheros .lkml del repositorio.</span>";
        return;
    }

    const conn = Connections.getById(connectionId);
    const repoConfig = conn ? GitSession.repoConfig(conn) : null;   // token de la sesión (F-06)
    if (!repoConfig) return;

    list.classList.add("is-empty");
    list.innerHTML = "<span class=\"lkml-empty-hint\">Cargando…</span>";

    try {
        const items = await GitRepo.listContents(repoConfig, path);

        if (items.length === 0) {
            list.classList.add("is-empty");
            list.innerHTML = "<span class=\"lkml-empty-hint\">Esta carpeta no tiene subcarpetas ni ficheros .lkml.</span>";
            return;
        }

        list.classList.remove("is-empty");
        list.innerHTML = "";
        items.forEach(item => {
            const row = document.createElement("div");
            row.className = "lkml-server-item";
            row.innerHTML = `<span>${item.type === "dir" ? "📁" : "📄"}</span><span>${draco_escapeHtml(item.name)}</span>`;

            if (item.type === "dir") {
                row.addEventListener("click", () => {
                    document.getElementById("lkmlServerPath").value = item.path;
                    lkmlSelection = null;
                    updateLkmlConfirmButtonState();
                    updateLkmlServerList();
                });
            } else {
                row.addEventListener("click", () => {
                    list.querySelectorAll(".lkml-server-item.selected").forEach(el => el.classList.remove("selected"));
                    row.classList.add("selected");
                    lkmlSelection = { source: "server", connectionId, path: item.path, name: item.name };
                    prefillModelName(item.name);
                    updateLkmlConfirmButtonState();
                });
            }
            list.appendChild(row);
        });
    } catch (err) {
        console.error("Error al listar el repositorio:", err);
        list.classList.add("is-empty");
        list.innerHTML = `<span class="lkml-empty-hint">${draco_escapeHtml(err.message || "Error al listar el repositorio.")}</span>`;
    }
}

function updateLkmlConfirmButtonState() {
    const btn = document.getElementById("btnConfirmOpenLkml");
    if (!btn) return;

    const nameInput = document.getElementById("lkmlOpenModelName");
    const modelName = nameInput ? nameInput.value.trim() : "";

    btn.disabled = !lkmlSelection || modelName === "";
}

// Sugiere el nombre del modelo a partir del nombre del fichero (<nombre>.lkml)
// si el usuario todavía no ha escrito uno propio.
function prefillModelName(fileName) {
    const nameInput = document.getElementById("lkmlOpenModelName");
    if (!nameInput || nameInput.value.trim() !== "") return;

    const suggested = (fileName || "").replace(/\.(lkml|ya?ml)$/i, "");
    if (suggested) nameInput.value = suggested;
}

function handleLkmlLocalFile(file) {
    if (!file) return;
    if (!/\.(lkml|ya?ml)$/i.test(file.name)) {
        showToast("Selecciona un fichero .lkml o .yaml (Metric View de Databricks)", "error");
        return;
    }
    lkmlSelection = { source: "local", file };

    document.getElementById("lkmlSelectedFileName").textContent = file.name;
    document.getElementById("lkmlSelectedFile").style.display = "flex";
    prefillModelName(file.name);
    updateLkmlConfirmButtonState();
}

function readFileAsText(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result);
        reader.onerror = () => reject(reader.error || new Error("No se ha podido leer el fichero."));
        reader.readAsText(file);
    });
}

function setImporting(isImporting, label) {
    const btn = document.getElementById("btnConfirmOpenLkml");
    const cancelBtn = document.getElementById("btnCancelOpenLkml");
    if (!btn) return;

    btn.textContent = isImporting ? (label || "Importando…") : "Seleccionar";
    if (cancelBtn) cancelBtn.disabled = isImporting;
    if (isImporting) {
        btn.disabled = true;
    } else {
        updateLkmlConfirmButtonState();
    }
}

function initEvents() {

    document.getElementById("btnCancelOpenLkml").addEventListener("click", closeDialog);

    document.getElementById("lkmlOpenModelName").addEventListener("input", updateLkmlConfirmButtonState);

    document.getElementById("lkmlTabServer").addEventListener("click", () => setLkmlActiveTab("server"));
    document.getElementById("lkmlTabLocal").addEventListener("click", () => setLkmlActiveTab("local"));
    document.getElementById("lkmlTabDbx").addEventListener("click", () => setLkmlActiveTab("dbx"));
    document.getElementById("dbxCatalog").addEventListener("change", loadDbxSchemas);

    document.getElementById("lkmlServerConnection").addEventListener("change", () => {
        lkmlSelection = null;
        document.getElementById("lkmlServerPath").value = "";
        updateLkmlServerList();
        updateLkmlConfirmButtonState();
    });

    document.getElementById("lkmlServerUpBtn").addEventListener("click", () => {
        const pathInput = document.getElementById("lkmlServerPath");
        const parts = pathInput.value.split("/").filter(Boolean);
        parts.pop();
        pathInput.value = parts.join("/");
        lkmlSelection = null;
        updateLkmlConfirmButtonState();
        updateLkmlServerList();
    });

    document.getElementById("lkmlServerPath").addEventListener("keydown", (e) => {
        if (e.key !== "Enter") return;
        lkmlSelection = null;
        updateLkmlConfirmButtonState();
        updateLkmlServerList();
    });

    // Selector de fichero local: clic en la dropzone abre el <input type="file">
    const dropzone = document.getElementById("lkmlDropzone");
    const fileInput = document.getElementById("lkmlFileInput");

    dropzone.addEventListener("click", () => fileInput.click());
    fileInput.addEventListener("change", (e) => handleLkmlLocalFile(e.target.files && e.target.files[0]));

    dropzone.addEventListener("dragover", (e) => {
        e.preventDefault();
        dropzone.classList.add("dragover");
    });
    dropzone.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
    dropzone.addEventListener("drop", (e) => {
        e.preventDefault();
        dropzone.classList.remove("dragover");
        const file = e.dataTransfer.files && e.dataTransfer.files[0];
        handleLkmlLocalFile(file);
    });

    // "Seleccionar": lee el fichero elegido (local o del repositorio),
    // genera el modelo semántico a partir de su LookML (LkmlImport) y lo
    // envía a quien abrió el diálogo (LkmlOpenBridge, ver
    // js/lkmlOpenBridge.js), que es quien tiene acceso a SemanticModelStore
    // para guardarlo de verdad con el nombre indicado.
    document.getElementById("btnConfirmOpenLkml").addEventListener("click", async () => {

        if (!lkmlSelection) return;

        const modelName = document.getElementById("lkmlOpenModelName").value.trim();

        if (!modelName) {
            showToast("Indica el nombre con el que se guardará el modelo semántico.", "error");
            return;
        }

        // Query de SAP: quien abrió el diálogo la lee con su sesión de SAP y
        // la guarda en SapStore (no en los modelos semánticos).
        if (lkmlSelection.source === "sap") {
            setImporting(true, "Leyendo query de SAP…");
            Office.context.ui.messageParent(JSON.stringify({ modelName,
                sapOpen: { connectionId: lkmlSelection.connectionId, query: lkmlSelection.query, description: lkmlSelection.description } }));
            return;
        }

        // Metric View creada por Draco: quien abrió el diálogo lee su modelo
        // (propiedad draco.model) y lo guarda; aquí solo se elige.
        if (lkmlSelection.source === "dbx") {
            setImporting(true, "Leyendo Metric View…");
            Office.context.ui.messageParent(JSON.stringify({ modelName,
                dbxOpen: { catalog: lkmlSelection.catalog, schema: lkmlSelection.schema, view: lkmlSelection.view } }));
            return;
        }

        setImporting(true, "Leyendo fichero…");

        try {

            let content;

            if (lkmlSelection.source === "local") {
                content = await readFileAsText(lkmlSelection.file);
            } else {
                const conn = Connections.getById(lkmlSelection.connectionId);
                const repoConfig = conn ? GitSession.repoConfig(conn) : null;   // token de la sesión (F-06)
                if (!repoConfig) throw new Error("La conexión elegida no tiene un repositorio configurado.");
                content = await GitRepo.getFileContent(repoConfig, lkmlSelection.path);
            }

            setImporting(true, "Generando modelo…");

            // .yaml / .yml: Metric View de Databricks (js/metricViewImport.js); si no, LookML
            const fileName = lkmlSelection.source === "local" ? lkmlSelection.file.name : (lkmlSelection.name || lkmlSelection.path || "");
            const isYaml = /\.ya?ml$/i.test(fileName);
            let model, warnings = [];
            if (isYaml) {
                // Sus tablas son catálogo.esquema.tabla de Databricks: con otra conexión no funcionarían
                // «Connections» es un const global (js/connections.js): no cuelga de window
                const active = (typeof Connections !== "undefined" && Connections.getActive) ? Connections.getActive() : null;
                if (!active || active.provider !== "databricks") {
                    throw new Error("Para abrir una Metric View (.yaml) activa antes una conexión de Databricks en la pestaña Conexión.");
                }
                model = MetricViewImport.parseContent(content);
                warnings = model.warnings || [];
                delete model.warnings;
            } else {
                model = LkmlImport.parseContent(content);
            }

            setImporting(true, "Guardando…");

            if (warnings.length) {
                // Lo que no se ha podido importar se enseña antes de cerrar el diálogo
                showToast("Importado con avisos: " + warnings.slice(0, 4).join(" · ") + (warnings.length > 4 ? ` (y ${warnings.length - 4} más)` : ""), "success", 7000);
                await new Promise(r => setTimeout(r, 4000));
            }

            // Modelo de un repositorio global (Git): queda vinculado a su fichero (js/modelLink.js)
            const origin = lkmlSelection.source === "server"
                ? { kind: "git", ref: { connectionId: lkmlSelection.connectionId, path: lkmlSelection.path }, version: dracoContentHash(content) }
                : null;
            Office.context.ui.messageParent(JSON.stringify({ modelName, model, origin }));

        } catch (err) {
            console.error("Error al leer o generar el modelo semántico:", err);
            setImporting(false);
            showToast("Error al importar el fichero: " + err.message, "error");
        }

    });

    // Si quien nos abrió (LkmlOpenBridge) no ha podido guardar el modelo en
    // SemanticModelStore, nos lo dice aquí para que el usuario lo sepa y
    // pueda reintentar en vez de quedarse sin saber qué ha pasado.
    Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => {

        let payload = null;
        try {
            payload = JSON.parse(arg.message);
        } catch (e) {
            payload = null;
        }

        // Respuesta a una petición de la pestaña Databricks
        if (payload && payload.dbxResponse && dbxPending.has(payload.dbxResponse)) {
            const p = dbxPending.get(payload.dbxResponse);
            dbxPending.delete(payload.dbxResponse);
            clearTimeout(p.timer);
            if (payload.error) p.reject(new Error(payload.error)); else p.resolve(payload.result || []);
            return;
        }

        // Respuesta a una petición de la pestaña SAP
        if (payload && payload.sapResponse && sapPending.has(payload.sapResponse)) {
            const p = sapPending.get(payload.sapResponse);
            sapPending.delete(payload.sapResponse);
            clearTimeout(p.timer);
            if (payload.error) p.reject(new Error(payload.error)); else p.resolve(payload.result);
            return;
        }

        // Aviso informativo (p. ej. campos que no se han podido traer): el diálogo sigue
        if (payload && payload.info) { showToast(payload.info, "success", 7000); return; }

        setImporting(false);
        showToast(
            (payload && payload.error)
                ? `No se ha podido abrir el modelo semántico: ${payload.error}`
                : "No se ha podido abrir el modelo semántico.",
            "error", 8000
        );

    });

}

// Huella FNV-1a del contenido (la misma que js/modelLink.js): versión del fichero de origen
function dracoContentHash(str) {
    let h = 0x811c9dc5;
    const s = String(str === null || str === undefined ? "" : str);
    for (let i = 0; i < s.length; i++) { h ^= s.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; }
    return ("0000000" + h.toString(16)).slice(-8);
}

Office.onReady(async () => {
    // El token de Git vive en la sesión del panel: se pide antes de usar el repositorio (F-06).
    if (window.GitSession) await GitSession.requestFromOpener();
    initEvents();
    setLkmlActiveTab("server");
    // Con Databricks activo: pestaña Databricks (Metric Views creadas por Draco)
    if (isDatabricksActive()) {
        document.getElementById("lkmlTabDbx").style.display = "";
        setLkmlActiveTab("dbx");
        loadDbxCatalogs();
    }
    populateLkmlConnectionSelect();
    updateLkmlServerList();
    // Conexiones SAP guardadas: pestaña SAP (queries de S/4HANA)
    initSapTab();
    // Sin repositorio ni Databricks, pero con SAP: se abre directamente en SAP
    if (!isDatabricksActive() && sapConnections().length
        && document.getElementById("lkmlServerConnection").disabled) {
        setLkmlActiveTab("sap");
        sapCheckStatus();
    }
    updateLkmlConfirmButtonState();
});

// SEGURIDAD (auditoría F-14): todo texto externo (nombres de fichero del
// repositorio, mensajes de error) se escapa antes de meterlo en innerHTML.
function draco_escapeHtml(str) {
    return String(str == null ? "" : str)
        .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}
