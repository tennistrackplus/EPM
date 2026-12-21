/**
 * provider-bridge.js — sustituye a config.js + bigquery.js + provider.js del add-in.
 * Aquí se reutiliza SIEMPRE la conexión ya autenticada de la aplicación anfitriona (PLANNING).
 * Firma distinta a propósito: el Provider del add-in cualifica con (project, dataset, table); el de
 * PLANNING con (dataset, table) porque el proyecto activo ya lo resuelve él. Este puente traduce.
 *
 * La conexión es la de la página de Planning que contiene esta (generador, visor): se busca subiendo
 * por las ventanas padre (un diálogo abierto desde el diseñador o el editor de modelos está un nivel
 * más abajo). La de Planning se reconoce por Provider.listContainers.
 * (Generado por tools/sync-addin.py desde tools/templates/.)
 */
function __dracoPlanningWin() {
    let w = window;
    for (let i = 0; i < 6 && w; i++) {
        try { if (w.Provider && typeof w.Provider.listContainers === "function") return w; } catch (e) { /* otro origen */ }
        if (w === w.parent) break;
        w = w.parent;
    }
    return window.parent;
}
const __dracoP = () => __dracoPlanningWin().Provider;
const __dracoBQ = () => __dracoPlanningWin().BQ;

const Provider = {
    key() { return __dracoP().key(); },
    isDatabricks() { return this.key() === "databricks"; },
    isSnowflake() { return this.key() === "snowflake"; },
    isSharePoint() { return false; },
    qualify(project, dataset, table) { return __dracoP().qualify(dataset, table); },
    esc(v) { return __dracoP().esc(v); },
    runQuery(sql) { return __dracoP().runQuery(sql); },
    limit(sql, n) { return String(sql).replace(/;\s*$/, "") + " LIMIT " + Math.max(0, parseInt(n, 10) || 0); },
    // Tipo de texto para CAST(...) (commands.js lo usa en jerarquías)
    stringType() { return "STRING"; },
    // Editor de modelos semánticos: navegador de tablas (proyecto de Google Cloud > dataset > tabla)
    label() { return "BigQuery"; },
    level1Label() { return "proyecto"; },
    level2Label() { return "dataset"; },
    isConnected() { const b = __dracoBQ(); return !!(b && b.isConnected && b.isConnected()); },
    async listLevel1() { const id = __dracoBQ().getGcpProject(); return id ? [{ id, label: id }] : []; },
    async listLevel2(project) { return (await __dracoP().listContainers()).map(id => ({ id, label: id })); },
    async listTables(project, dataset) { return (await __dracoP().listTablesInContainer(dataset)).map(id => ({ id, label: id })); },
    async getTableFields(project, dataset, table) { return __dracoP().listColumns(dataset, table); },
    // SQL del motor (commands.js) que depende del dialecto: Planning solo es BigQuery (mismo código que js/provider.js del add-in)
    canWrite() { const b = __dracoBQ(); return !(b && typeof b.canWriteBigQuery === "function") || b.canWriteBigQuery(); },
    arrayLiteral(items) { return "[" + (items || []).join(", ") + "]"; },
    idArrayLines(pairs, idFieldName, CRLF) {
        const structs = pairs.map(p => "STRUCT(" + p.id + " AS " + idFieldName + ", (" + p.cond + ") AS COND)");
        return "ARRAY(" + CRLF
            + "    SELECT " + idFieldName + " FROM UNNEST([" + CRLF
            + structs.map(x => "        " + x).join("," + CRLF) + CRLF
            + "    ])" + CRLF
            + "    WHERE COND" + CRLF
            + ")";
    },
    explodeFrom(source, items, sep) {
        const s = sep === undefined ? " " : sep;
        return source + "," + items.map(it => s + "UNNEST(" + it.array + ") AS " + it.alias).join(",");
    }
};
// Por si algún resto de código llama a BQ en vez de a Provider: mismo puente.
// Token y proyecto: los de la sesión de Planning (mismo origen; el token vive en su sessionStorage).
const BQ = {
    runQuery: (sql) => __dracoP().runQuery(sql),
    getBillingProject: () => null,
    getToken: () => __dracoBQ().getToken(),
    isConnected: () => __dracoBQ().isConnected(),
    canWriteBigQuery: () => (__dracoBQ().canWriteBigQuery ? __dracoBQ().canWriteBigQuery() : true),
    jobProjectFor: (sql, preferred) => preferred
        || ((/`([a-z][a-z0-9-]{4,61}[a-z0-9])\.[A-Za-z0-9_]+\.[^`]+`/.exec(String(sql || "")) || [])[1])
        || __dracoBQ().getGcpProject(),
    // Diálogos (vista previa de datos y de jerarquía): la sesión ya es la de Planning, no hay que pedirla
    requestSessionFromOpener: async () => true,
    handleDialogMessage: () => false
};
// Diálogos del add-in que preguntan por otras conexiones
const DBX = { isConnected: () => false };
