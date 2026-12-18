/**
 * git-bridge.js — repositorio Git de modelos del add-in sobre la conexión de Draco Planning
 * ------------------------------------------------------------------------
 * Planning guarda sus conexiones en el mismo sitio que el add-in (localStorage «epm_connections»),
 * pero con semanticRepo { url, branch } SIN «type», y el token de Git (PAT) en la sesión con
 * BQ.getGitPat()/setGitPat() (js/bigquery.js de Planning), no por conexión como GitSession.
 * Este puente hace que los diálogos y el editor del add-in usen eso mismo:
 *   - Connections.list()/getById(): completa semanticRepo.type (github/gitlab) a partir de la URL.
 *   - GitSession.get(): si la sesión del add-in no tiene token, usa el de Planning.
 *   - GitRepo.*: si falta el token, lo pide con el mismo aviso de Planning (BQ._askGitPat) y lo guarda allí.
 * Se carga después de connections.js, gitSession.js y gitRepo.js. Generado por tools/sync-addin.py.
 */
(function () {
    "use strict";

    function planningBQ() {
        let w = window;
        for (let i = 0; i < 8 && w; i++) {
            try { if (w.BQ && typeof w.BQ.getGitPat === "function" && typeof w.BQ.setGitPat === "function") return w.BQ; } catch (e) { /* otro origen */ }
            if (w === w.parent) break;
            w = w.parent;
        }
        return null;
    }

    function repoType(url) {
        try {
            const h = new URL(String(url || "")).hostname;
            if (h === "github.com") return "github";
            if (h === "gitlab.com" || h.indexOf("gitlab.") === 0) return "gitlab";
        } catch (e) { /* URL no válida */ }
        return "";
    }

    function withType(conn) {
        const repo = conn && conn.config && conn.config.semanticRepo;
        if (!repo || repo.type || !repo.url) return conn;
        const type = repoType(repo.url);
        if (!type) return conn;
        return Object.assign({}, conn, { config: Object.assign({}, conn.config, { semanticRepo: Object.assign({}, repo, { type }) }) });
    }

    if (typeof Connections !== "undefined") {
        const list = Connections.list.bind(Connections), getById = Connections.getById.bind(Connections);
        Connections.list = function () { return (list() || []).map(withType); };
        Connections.getById = function (id) { return withType(getById(id)); };
    }

    if (typeof GitSession !== "undefined") {
        const get = GitSession.get.bind(GitSession);
        GitSession.get = function (connId) {
            const own = get(connId);
            if (own) return own;
            const bq = planningBQ();
            return bq ? (bq.getGitPat() || "") : "";
        };
        // En Planning no hay Dialog API: el token ya se comparte por la sesión del navegador
        GitSession.requestFromOpener = function () { return Promise.resolve(true); };
    }

    if (typeof GitRepo !== "undefined") {
        const ensure = async (repoConfig) => {
            if (!repoConfig || repoConfig.token) return repoConfig;
            const bq = planningBQ();
            if (!bq || typeof bq._askGitPat !== "function") return repoConfig;
            const token = await bq._askGitPat(repoConfig.url);
            if (!token) throw new Error("No se ha indicado el token de acceso a Git.");
            bq.setGitPat(token);
            return Object.assign({}, repoConfig, { token: bq.getGitPat() || token });
        };
        ["listContents", "getFileContent", "putFile"].forEach(fn => {
            const orig = GitRepo[fn];
            if (typeof orig !== "function") return;
            GitRepo[fn] = async function (repoConfig, ...rest) {
                return orig.call(GitRepo, await ensure(repoConfig), ...rest);
            };
        });
    }
})();
