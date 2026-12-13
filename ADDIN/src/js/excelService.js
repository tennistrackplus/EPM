/* ==========================================================================
 * ExcelService — traducción de las macros de lectura/escritura del
 * diseñador de informes (frmReportDesigner2 + módulo de filtros).
 * ========================================================================== */

const SVC_CRLF = "\r\n";

/* ---------------------------------------------------------------------
 * Utilidades de rango ("grids"), igual que en commands.js: se carga el
 * used range de una hoja una sola vez y se accede por coordenada absoluta
 * (fila,columna) como hacía ws.Cells(R,C) en VBA.
 * ------------------------------------------------------------------- */

async function getValuesGrid(context, sheetName) {
    const sheet = context.workbook.worksheets.getItem(sheetName);
    const used = sheet.getUsedRangeOrNullObject();
    used.load(["values", "rowIndex", "columnIndex", "isNullObject"]);
    await context.sync();

    if (used.isNullObject) {
        return { values: [], startRow: 0, startCol: 0 };
    }

    return { values: used.values, startRow: used.rowIndex, startCol: used.columnIndex };
}

function cellValue(grid, row1, col1) {
    const r = row1 - 1 - grid.startRow;
    const c = col1 - 1 - grid.startCol;
    if (r < 0 || c < 0 || r >= grid.values.length) return "";
    const rowArr = grid.values[r];
    if (!rowArr || c >= rowArr.length) return "";
    const v = rowArr[c];
    return v === null || v === undefined ? "" : v;
}

function lastRowInColumnValues(grid, col1) {
    const c = col1 - 1 - grid.startCol;
    for (let r = grid.values.length - 1; r >= 0; r--) {
        const rowArr = grid.values[r];
        const v = rowArr && c >= 0 && c < rowArr.length ? rowArr[c] : "";
        if (v !== null && v !== undefined && String(v) !== "") {
            return r + 1 + grid.startRow;
        }
    }
    return grid.startRow;
}

// Convierte {row,col} (base 1) en dirección tipo "B16"
function numToColLetters(n) {
    let s = "";
    while (n > 0) {
        const rem = (n - 1) % 26;
        s = String.fromCharCode(65 + rem) + s;
        n = Math.floor((n - 1) / 26);
    }
    return s;
}

function addressFromRC(row, col) {
    return numToColLetters(col) + row;
}

// Convierte "B16" (o "$B$16") en {row, col} (base 1)
function parseAddress(addr) {
    addr = String(addr).trim();
    if (addr.indexOf("!") !== -1) addr = addr.split("!").pop();
    if (addr.indexOf(":") !== -1) addr = addr.split(":")[0];
    addr = addr.replace(/\$/g, "");
    const m = addr.match(/^([A-Za-z]+)(\d+)$/);
    if (!m) return null;
    const colLetters = m[1].toUpperCase();
    const row = parseInt(m[2], 10);
    let col = 0;
    for (let i = 0; i < colLetters.length; i++) {
        col = col * 26 + (colLetters.charCodeAt(i) - 64);
    }
    return { row, col };
}

/* ---------------------------------------------------------------------
 * BuildFilterValuesSQL / ExistsAttribute / BuildAttributeSQL /
 * ExistsHierarchy / BuildHierarchySQL
 * ------------------------------------------------------------------- */

function existsAttribute(atribGrid, dimension, attributeName) {
    const lastRow = lastRowInColumnValues(atribGrid, 1);
    for (let R = 2; R <= lastRow; R++) {
        if (String(cellValue(atribGrid, R, 2)).toUpperCase() === String(dimension).toUpperCase()
            && String(cellValue(atribGrid, R, 3)).toUpperCase() === String(attributeName).toUpperCase()) {
            return true;
        }
    }
    return false;
}

function svcSelAs(expr, name) {
    return (!name || String(expr) === String(name)) ? String(expr) : String(expr) + " AS " + name;
}

function buildAttributeSQL(atribGrid, dimension, attributeName) {
    const lastRow = lastRowInColumnValues(atribGrid, 1);
    let project = "", dataset = "", table = "", field = "";

    for (let R = 2; R <= lastRow; R++) {
        if (String(cellValue(atribGrid, R, 2)).toUpperCase() === String(dimension).toUpperCase()
            && String(cellValue(atribGrid, R, 3)).toUpperCase() === String(attributeName).toUpperCase()) {
            project = cellValue(atribGrid, R, 4);
            dataset = cellValue(atribGrid, R, 5);
            table = cellValue(atribGrid, R, 6);
            field = cellValue(atribGrid, R, 7);
            break;
        }
    }

    return "SELECT DISTINCT" + SVC_CRLF
        + "    " + field + SVC_CRLF
        + "FROM " + Provider.qualify(project, dataset, table) + SVC_CRLF
        + "ORDER BY " + field;
}

function existsHierarchy(hierGrid, dimension, hierarchy) {
    const lastRow = lastRowInColumnValues(hierGrid, 1);
    for (let R = 2; R <= lastRow; R++) {
        if (String(cellValue(hierGrid, R, 4)).toUpperCase() === String(dimension).toUpperCase()
            && String(cellValue(hierGrid, R, 2)).toUpperCase() === String(hierarchy).toUpperCase()) {
            return true;
        }
    }
    return false;
}

function buildHierarchySQL(hierGrid, dimension, hierarchy) {
    const lastRow = lastRowInColumnValues(hierGrid, 1);
    const fields = [];
    let project = "", dataset = "", table = "";

    for (let R = 2; R <= lastRow; R++) {
        if (String(cellValue(hierGrid, R, 4)).toUpperCase() === String(dimension).toUpperCase()
            && String(cellValue(hierGrid, R, 2)).toUpperCase() === String(hierarchy).toUpperCase()) {
            fields.push(cellValue(hierGrid, R, 9));  // I: DIM_FIELD
            project = cellValue(hierGrid, R, 6);      // F: DIM_PROJECT
            dataset = cellValue(hierGrid, R, 7);      // G: DIM_DATASET
            table = cellValue(hierGrid, R, 8);        // H: DIM_TABLE
        }
    }

    let sql = "SELECT DISTINCT" + SVC_CRLF;
    sql += fields.map(f => "    " + f).join("," + SVC_CRLF);
    sql += SVC_CRLF + "FROM " + Provider.qualify(project, dataset, table) + SVC_CRLF;
    sql += "ORDER BY" + SVC_CRLF;
    sql += fields.map(f => "    " + f).join("," + SVC_CRLF);

    return sql;
}

/* ---------------------------------------------------------------------
 * Consulta de valores para el FILTRO con su texto (ID / Texto / ID y texto)
 * ---------------------------------------------------------------------
 * Igual que buildAttributeSQL/buildHierarchySQL, pero añade detrás de cada
 * columna de ID la columna de texto que define el modelo semántico
 * (dimensión: textAttribute de su clave; jerarquía: levels[i].textAttribute),
 * con alias __draco_txt_N. El filtro se sigue construyendo SIEMPRE por ID:
 * el texto solo se usa para mostrar y buscar en el diálogo.
 * Devuelve { sql, levels:[{ attribute, idCol, txtCol }] } (txtCol = -1 si
 * ese nivel no tiene texto) o null si no existe el campo.
 * ------------------------------------------------------------------- */

function svcUp(v) {
    return String(v === null || v === undefined ? "" : v).trim().toUpperCase();
}

function svcActiveDimensionField(dimension) {
    try {
        const store = window.SemanticModelStore;
        const name = store.getActiveModelName();
        const model = name ? store.getModel(name) : null;
        if (!model || !Array.isArray(model.fields)) return null;
        return model.fields.find(f => f.enabled && f.type === "DIMENSION" && svcUp(f.name) === svcUp(dimension)) || null;
    } catch (e) {
        return null;
    }
}

// DIM_FIELD (expresión SQL) de un atributo, leído de MODEL_ATRIBUTES.
function svcAttributeDimField(atribGrid, dimension, attributeName) {
    const lastRow = lastRowInColumnValues(atribGrid, 1);
    for (let R = 2; R <= lastRow; R++) {
        if (svcUp(cellValue(atribGrid, R, 2)) === svcUp(dimension)
            && svcUp(cellValue(atribGrid, R, 3)) === svcUp(attributeName)) {
            return String(cellValue(atribGrid, R, 7) || "").trim();
        }
    }
    return "";
}

// Atributo de texto de un atributo: el textAttribute de la dimensión si es
// su clave; si no, el de algún nivel de jerarquía que use ese atributo.
function svcTextAttributeFor(field, attrName) {
    if (!field) return "";
    const attrs = field.attributes || [];
    const attr = attrs.find(a => svcUp(a.name) === svcUp(attrName));
    if (attr && attr.isKey && field.textAttribute && svcUp(field.textAttribute) !== svcUp(attrName)) {
        return field.textAttribute;
    }
    for (const h of (field.hierarchies || [])) {
        for (const l of (h.levels || [])) {
            if (svcUp(l.attribute) === svcUp(attrName) && l.textAttribute && svcUp(l.textAttribute) !== svcUp(attrName)) {
                return l.textAttribute;
            }
        }
    }
    return "";
}

function svcBuildIdTextSQL(project, dataset, table, idFields, txtFields, idNames) {
    const select = [];
    const levels = [];
    const orderBy = [];
    idFields.forEach((idf, i) => {
        const name = (idNames && idNames[i]) || idf;
        const lvl = { idCol: select.length, txtCol: -1, attribute: name };
        const sel = svcSelAs(idf, name);
        select.push("    " + sel);
        orderBy.push(sel === String(idf) ? idf : name);
        if (txtFields[i]) {
            lvl.txtCol = select.length;
            select.push("    " + txtFields[i] + " AS __draco_txt_" + (i + 1));
        }
        levels.push(lvl);
    });
    const sql = "SELECT DISTINCT" + SVC_CRLF
        + select.join("," + SVC_CRLF) + SVC_CRLF
        + "FROM " + Provider.qualify(project, dataset, table) + SVC_CRLF
        + "ORDER BY" + SVC_CRLF
        + orderBy.map(f => "    " + f).join("," + SVC_CRLF);
    return { sql, levels };
}

function buildAttributeQueryWithText(atribGrid, dimension, attributeName) {
    const lastRow = lastRowInColumnValues(atribGrid, 1);
    let project = "", dataset = "", table = "", field = "";
    for (let R = 2; R <= lastRow; R++) {
        if (svcUp(cellValue(atribGrid, R, 2)) === svcUp(dimension)
            && svcUp(cellValue(atribGrid, R, 3)) === svcUp(attributeName)) {
            project = cellValue(atribGrid, R, 4);
            dataset = cellValue(atribGrid, R, 5);
            table = cellValue(atribGrid, R, 6);
            field = cellValue(atribGrid, R, 7);
            break;
        }
    }
    const dimField = svcActiveDimensionField(dimension);
    const textAttr = svcTextAttributeFor(dimField, attributeName);
    const textField = textAttr ? svcAttributeDimField(atribGrid, dimension, textAttr) : "";
    return svcBuildIdTextSQL(project, dataset, table, [field], [textField], [attributeName]);
}

function buildHierarchyQueryWithText(hierGrid, atribGrid, dimension, hierarchy) {
    const lastRow = lastRowInColumnValues(hierGrid, 1);
    const fields = [], names = [];
    let project = "", dataset = "", table = "";
    for (let R = 2; R <= lastRow; R++) {
        if (svcUp(cellValue(hierGrid, R, 4)) === svcUp(dimension)
            && svcUp(cellValue(hierGrid, R, 2)) === svcUp(hierarchy)) {
            fields.push(cellValue(hierGrid, R, 9));
            names.push(String(cellValue(hierGrid, R, 11) || cellValue(hierGrid, R, 9)));
            project = cellValue(hierGrid, R, 6);
            dataset = cellValue(hierGrid, R, 7);
            table = cellValue(hierGrid, R, 8);
        }
    }
    const dimField = svcActiveDimensionField(dimension);
    const hier = dimField ? (dimField.hierarchies || []).find(h => svcUp(h.name) === svcUp(hierarchy)) : null;
    const txtFields = fields.map((f, i) => {
        const lvl = hier && hier.levels ? hier.levels[i] : null;
        if (!lvl) return "";
        const textAttr = (lvl.textAttribute && svcUp(lvl.textAttribute) !== svcUp(lvl.attribute))
            ? lvl.textAttribute
            : svcTextAttributeFor(dimField, lvl.attribute);
        return textAttr ? svcAttributeDimField(atribGrid, dimension, textAttr) : "";
    });
    return svcBuildIdTextSQL(project, dataset, table, fields, txtFields, names);
}

/* ---------------------------------------------------------------------
 * ExecuteSQL (idéntico al usado en commands.js)
 * ------------------------------------------------------------------- */

/**
 * Convierte filas normalizadas (array de objetos { COLUMNA: valor }) al
 * mismo formato de texto que devuelve BigQuery y que sabe leer
 * parseMemberJsonTree()/filterModal.js: buscan el literal `"v":` una vez
 * por celda, en el mismo orden columna a columna del SELECT. Copia local
 * (misma lógica que en commands.js) para no depender del orden de carga
 * entre los dos ficheros.
 */
function svcRowsToPseudoBqJson(rows) {
    let out = '{"rows":[';
    rows.forEach((row, i) => {
        if (i > 0) out += ",";
        out += '{"f":[';
        const values = Object.values(row);
        values.forEach((val, j) => {
            if (j > 0) out += ",";
            if (val === null || val === undefined) {
                out += '{"v": null}';
            } else {
                const text = String(val).replace(/\\/g, "\\\\").replace(/"/g, '\\"');
                out += '{"v": "' + text + '"}';
            }
        });
        out += "]}";
    });
    out += "]}";
    return out;
}

// Límite duro en el cliente: si la conexión a BigQuery se queda colgada
// (proxy/VPN/inspección TLS de la red corporativa, o un simple corte de
// red — NO la ejecución de la consulta en sí, que para las tablas que
// consulta el picker/filtro es cuestión de milisegundos), se aborta el
// fetch cuanto antes. Esto importa más de lo que parece: el navegador
// limita a un puñado de conexiones simultáneas por dominio, así que un
// fetch colgado sin abortar nunca ocupa uno de esos huecos para
// SIEMPRE — y cualquier otra consulta a bigquery.googleapis.com (el
// siguiente picker, el siguiente filtro, el propio informe) se queda
// esperando turno detrás de ella, no porque BigQuery esté lento sino
// porque no hay conexión libre. De ahí el síntoma de "se pilla y encima
// deja sin funcionar las consultas siguientes durante un buen rato":
// antes no había NINGÚN timeout aquí, así que ese hueco no se liberaba
// jamás por sí solo. Por eso el margen es corto (bastante por encima del
// propio timeoutMs que se le pide a BigQuery), no largo: esperar más no
// arregla una conexión que nunca iba a responder.
const SVC_CLIENT_TIMEOUT_MS = 12000;
// Límite total (incluyendo el sondeo de getQueryResults más abajo) para
// el caso, distinto, de una consulta legítimamente pesada en otra tabla
// grande que BigQuery sigue ejecutando de verdad (jobComplete:false).
const SVC_MAX_TOTAL_WAIT_MS = 40000;

async function svcFetchWithTimeout(url, options) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), SVC_CLIENT_TIMEOUT_MS);
    try {
        return await fetch(url, Object.assign({}, options, { signal: controller.signal }));
    } catch (err) {
        if (err && err.name === "AbortError") {
            throw new Error(
                "La conexión con BigQuery no respondió en " + (SVC_CLIENT_TIMEOUT_MS / 1000) +
                "s (probable corte de red o proxy). Prueba de nuevo."
            );
        }
        throw err;
    } finally {
        clearTimeout(timer);
    }
}

async function executeSQLBigQuery(sql) {
    // Modelo semántico de SAP: los valores de un campo salen de sus miembros (js/sapReport.js)
    if (typeof window !== "undefined" && window.DracoSapReport) {
        const sapJson = await window.DracoSapReport.maybeMemberQuery(sql);
        if (sapJson !== null) return sapJson;
    }
    // Databricks (pasarela del cliente): mismo formato de texto que BigQuery.
    if (typeof Provider !== "undefined" && Provider.isDatabricks && Provider.isDatabricks()) {
        return await DBX.runQueryRaw(sql);
    }
    // Snowflake (pasarela): mismo formato de texto que BigQuery.
    if (typeof Provider !== "undefined" && Provider.isSnowflake && Provider.isSnowflake()) {
        return await SF.runQueryRaw(sql);
    }
    // Excel / SharePoint (DuckDB en el panel): mismo formato de texto que BigQuery.
    if (typeof Provider !== "undefined" && Provider.isSharePoint && Provider.isSharePoint()) {
        return await MSX.runQueryRaw(sql);
    }

    // BigQuery
    const token = BQ.getToken();

    if (!token) {
        if (BQ.onSessionExpired) BQ.onSessionExpired("no-token");
        throw new Error("No hay una sesión activa de BigQuery. Conéctate en la pestaña Conexión.");
    }

    const projectId = BQ.jobProjectFor(sql);
    const baseUrl = "https://bigquery.googleapis.com/bigquery/v2/projects/" + projectId;
    const headers = {
        "Authorization": "Bearer " + token,
        "Content-Type": "application/json"
    };

    const startedAt = Date.now();

    let response = await svcFetchWithTimeout(baseUrl + "/queries", {
        method: "POST",
        headers,
        // timeoutMs explícito, por debajo de SVC_CLIENT_TIMEOUT_MS (si le
        // pidiéramos a BigQuery más margen del que el propio cliente está
        // dispuesto a esperar, el fetch se abortaría antes de que BigQuery
        // llegase a devolver su "todavía en curso").
        body: JSON.stringify({ query: sql, useLegacySql: false, timeoutMs: SVC_CLIENT_TIMEOUT_MS - 2000 })
    });
    let text = await response.text();

    if (BQ.isAuthError && BQ.isAuthError(response.status, text)) {
        BQ.onSessionExpired("query");
        throw BQ.authExpiredError();
    }
    if (!response.ok) {
        throw new Error("Error de BigQuery (" + response.status + "): " + text);
    }

    // Si la tabla es grande (SELECT DISTINCT + ORDER BY sin LIMIT, como
    // generan buildAttributeSQL/buildHierarchySQL), BigQuery puede devolver
    // el job todavía en curso (jobComplete:false) en vez de esperar más. El
    // parser del picker/filtro (loadJsonTree/parseMemberJsonTree) busca el
    // literal "v": directamente sobre el texto, así que un job incompleto
    // se leía silenciosamente como "sin resultados" — aquí se sondea
    // jobs.getQueryResults hasta que el job termine de verdad, o se avisa
    // con un error claro si se pasa de SVC_MAX_TOTAL_WAIT_MS.
    let parsed;
    try { parsed = JSON.parse(text); } catch (e) { parsed = null; }

    while (parsed && parsed.jobComplete === false && parsed.jobReference && parsed.jobReference.jobId) {
        if (Date.now() - startedAt > SVC_MAX_TOTAL_WAIT_MS) {
            throw new Error(
                "La consulta está tardando demasiado en BigQuery (más de " +
                (SVC_MAX_TOTAL_WAIT_MS / 1000) + "s). Prueba a acotar el campo o vuelve a intentarlo."
            );
        }

        const jobId = encodeURIComponent(parsed.jobReference.jobId);
        const loc = parsed.jobReference.location
            ? "&location=" + encodeURIComponent(parsed.jobReference.location)
            : "";

        response = await svcFetchWithTimeout(
            baseUrl + "/queries/" + jobId + "?timeoutMs=" + (SVC_CLIENT_TIMEOUT_MS - 2000) + loc,
            { method: "GET", headers }
        );
        text = await response.text();

        if (BQ.isAuthError && BQ.isAuthError(response.status, text)) {
            BQ.onSessionExpired("query");
            throw BQ.authExpiredError();
        }
        if (!response.ok) {
            throw new Error("Error de BigQuery (" + response.status + "): " + text);
        }

        try { parsed = JSON.parse(text); } catch (e) { break; }
    }

    return text;
}

/* ---------------------------------------------------------------------
 * ExcelService
 * ------------------------------------------------------------------- */

const ExcelService = {

    /**
     * LoadDimensions + LoadAttributes: dimensiones (antes MODEL_ATRIBUTES),
     * atributos + nombres de jerarquía (antes MODEL_HIER, solo NIVEL=1),
     * y la pseudo-dimensión "MEASURE" con las medidas (antes MODEL_MEASURES).
     * Los datos ya no viven en hojas: se generan al vuelo desde el modelo
     * semántico activo guardado por SemanticModelStore (por ahora, el
     * primero que exista; ver SemanticModelStore.getActiveModelName).
     */
    // modelNameOverride: nombre del modelo semántico a leer directamente,
    // en vez de depender del "modelo activo" global (SemanticModelStore.
    // getActiveModelName/setActiveModelName) — ese estado compartido
    // necesita un paso intermedio (populateModelSelectorMain, en
    // taskpane.js) que lo sincronice con el modelo del informe actual, y
    // si ese paso no llega a completarse a tiempo, aquí no se sabe qué
    // modelo leer y las dimensiones salen vacías (con Shared Runtime, al
    // no depender ya de si el panel llegó a "abrirse" o no, conviene no
    // fiarse de ese intermediario para esta lectura). Si no se pasa,
    // se mantiene el comportamiento de siempre (cae al modelo activo).
    async readDim2Data(modelNameOverride) {
        try {
            {
                const atribGrid = await window.SemanticModelStore.getModelGrid("MODEL_ATRIBUTES", modelNameOverride);
                const hierGrid = await window.SemanticModelStore.getModelGrid("MODEL_HIER", modelNameOverride);
                const measuresGrid = await window.SemanticModelStore.getModelGrid("MODEL_MEASURES", modelNameOverride);

                const order = [];
                const dimensionsMap = {};

                // SAP: el atributo de texto de cada dimensión no se lista
                // (se pide con «Mostrar ID y texto»).
                const sapHidden = (window.DracoSapReport && window.DracoSapReport.hiddenAttributes)
                    ? window.DracoSapReport.hiddenAttributes(modelNameOverride) : null;

                const lastAttrRow = lastRowInColumnValues(atribGrid, 2);
                for (let R = 2; R <= lastAttrRow; R++) {
                    const dimName = String(cellValue(atribGrid, R, 2)).trim();
                    const attrName = String(cellValue(atribGrid, R, 3)).trim();
                    if (!dimName || !attrName) continue;
                    if (sapHidden && sapHidden.has(dimName.toUpperCase() + "|" + attrName.toUpperCase())) continue;

                    if (!dimensionsMap[dimName]) {
                        dimensionsMap[dimName] = { dimension: dimName, hierarchies: [], attributes: [], labels: {} };
                        order.push(dimName);
                    }
                    if (!dimensionsMap[dimName].attributes.includes(attrName)) {
                        dimensionsMap[dimName].attributes.push(attrName);
                    }
                    // H: DISPLAY_NAME (descripción). Vacío si coincide con el nombre.
                    const display = String(cellValue(atribGrid, R, 8) || "").trim();
                    if (display) dimensionsMap[dimName].labels[attrName] = display;
                }

                // Nombres de jerarquía (MODEL_HIER, columna B), solo el nivel 1 marca el nombre único
                const lastHierRow = lastRowInColumnValues(hierGrid, 4);
                for (let R = 2; R <= lastHierRow; R++) {
                    const dimName = String(cellValue(hierGrid, R, 4)).trim(); // D: DIMENSION
                    const hierName = String(cellValue(hierGrid, R, 2)).trim(); // B: HIERARCHY
                    const nivel = Number(cellValue(hierGrid, R, 3));           // C: NIVEL
                    if (!dimName || !hierName || nivel !== 1) continue;

                    if (!dimensionsMap[dimName]) {
                        dimensionsMap[dimName] = { dimension: dimName, hierarchies: [], attributes: [], labels: {} };
                        order.push(dimName);
                    }
                    if (!dimensionsMap[dimName].hierarchies.includes(hierName)) {
                        dimensionsMap[dimName].hierarchies.push(hierName);
                    }
                }

                // Pseudo-dimensión MEASURE (MODEL_MEASURES, columna B)
                const measureNames = [];
                const lastMeasRow = lastRowInColumnValues(measuresGrid, 2);
                for (let R = 2; R <= lastMeasRow; R++) {
                    const name = String(cellValue(measuresGrid, R, 2)).trim();
                    if (name) measureNames.push(name);
                }

                // Descripción de las medidas (alias del modelo), si es distinta del nombre
                const measureLabels = {};
                try {
                    const mName = modelNameOverride || window.SemanticModelStore.getActiveModelName();
                    const model = mName ? window.SemanticModelStore.getModel(mName) : null;
                    ((model && model.fields) || []).forEach(f => {
                        if (f && f.type === "MEASURE" && f.alias && String(f.alias).trim() && String(f.alias).trim() !== f.name) {
                            measureLabels[f.name] = String(f.alias).trim();
                        }
                    });
                } catch (e) { /* sin descripciones: se muestran los nombres */ }

                const dimensionsList = order.map(d => dimensionsMap[d]);
                dimensionsList.push({ dimension: "MEASURE", hierarchies: [], attributes: measureNames, labels: measureLabels });

                return { data: dimensionsList };
            }
        } catch (error) {
            console.error("Error leyendo el modelo semántico (atributos/jerarquías/medidas):", error);
            return { error: "Error al leer los datos del modelo." };
        }
    },

    /**
     * BuildFilterValuesSQL: decide si "name" es un atributo suelto o una
     * jerarquía y genera el SQL correspondiente. Devuelve "" si no existe.
     */
    async buildFilterValuesSQL(dimension, name) {
        const atribGrid = await window.SemanticModelStore.getModelGrid("MODEL_ATRIBUTES");
        const hierGrid = await window.SemanticModelStore.getModelGrid("MODEL_HIER");

        if (existsAttribute(atribGrid, dimension, name)) {
            return buildAttributeSQL(atribGrid, dimension, name);
        }
        if (existsHierarchy(hierGrid, dimension, name)) {
            return buildHierarchySQL(hierGrid, dimension, name);
        }
        return "";
    },

    /**
     * Como buildFilterValuesSQL, pero con las columnas de texto del modelo
     * (ver buildAttributeQueryWithText / buildHierarchyQueryWithText).
     * Lo usa el diálogo de filtro (FilterModal) para el selector
     * ID / Texto / ID y texto. Devuelve null si no existe el campo.
     */
    async buildFilterValuesQuery(dimension, name) {
        const atribGrid = await window.SemanticModelStore.getModelGrid("MODEL_ATRIBUTES");
        const hierGrid = await window.SemanticModelStore.getModelGrid("MODEL_HIER");

        if (existsAttribute(atribGrid, dimension, name)) {
            return buildAttributeQueryWithText(atribGrid, dimension, name);
        }
        if (existsHierarchy(hierGrid, dimension, name)) {
            return buildHierarchyQueryWithText(hierGrid, atribGrid, dimension, name);
        }
        return null;
    },

    /**
     * Devuelve los niveles (nivel + nombre de atributo) de una jerarquía
     * concreta, leídos de MODEL_HIER, para poder listarlos en el panel
     * "Opciones de campo" (expandir hasta nivel / mostrar niveles).
     */
    async getHierarchyLevels(dimension, hierarchy) {
        const hierGrid = await window.SemanticModelStore.getModelGrid("MODEL_HIER");
        const lastRow = lastRowInColumnValues(hierGrid, 4);
        const levels = [];

        for (let R = 2; R <= lastRow; R++) {
            if (String(cellValue(hierGrid, R, 4)).toUpperCase() === String(dimension).toUpperCase()
                && String(cellValue(hierGrid, R, 2)).toUpperCase() === String(hierarchy).toUpperCase()) {
                levels.push({
                    nivel: Number(cellValue(hierGrid, R, 3)),
                    attribute: String(cellValue(hierGrid, R, 5)).trim()
                });
            }
        }

        levels.sort((a, b) => a.nivel - b.nivel);
        return levels;
    },

    /** kind: tipo de consulta para el diario del Diagnóstico (js/queryJournal.js). */
    async executeSQL(sql, kind) {
        if (window.DracoQueryJournal) {
            return await window.DracoQueryJournal.track(sql, () => executeSQLBigQuery(sql), { kind });
        }
        return await executeSQLBigQuery(sql);
    },

    /**
     * LoadFilters + LoadRows + LoadCols + LoadFixed + LoadRanges:
     * lee el estado actual del diseño del informe indicado (o el activo si
     * no se pasa reportId) desde ReportStore (JSON). El único dato que
     * sigue viniendo de la hoja física es el ancla E1 (celda seleccionada
     * al pulsar "Editar informe" la primera vez).
     */
    async loadEditReportDesign(reportId) {
        const id = reportId || (window.ReportStore ? window.ReportStore.getActiveReportId() : null);
        const report = id && window.ReportStore ? window.ReportStore.getReport(id) : null;
        const design = report ? (report.design || {}) : {};

        // ---- Celda de anclaje para la PRIMERA vez que se monta el informe
        // (EDIT_REPORT!E1, sigue siendo física: la escribe captureActiveEditContext
        // en taskpane.js). Si está vacía o no es una dirección válida, se usa
        // A1. Solo se aplica cuando todavía no hay rrAddress/rcAddress
        // guardados (ver RangeAxis.loadFromAddresses en taskpane.js).
        // El ancla guardada en el propio informe manda (EDIT_REPORT!E1 es
        // compartida y cambia al crear otro informe)
        let anchorAddress = design.anchorAddress || "";
        if (!anchorAddress) try {
            anchorAddress = await Excel.run(async (context) => {
                const cell = context.workbook.worksheets.getItem("EDIT_REPORT").getRange("E1");
                cell.load("values");
                await context.sync();
                return String((cell.values && cell.values[0] && cell.values[0][0]) || "").trim();
            });
        } catch (e) {
            // La hoja EDIT_REPORT todavía no existe: sin ancla, se usará A1.
        }

        return {
            filters: design.filters || [],
            rows: design.rows || [],
            columns: design.columns || [],
            rowsStatic: !!design.rowsStatic,
            colsStatic: !!design.colsStatic,
            rrAddress: design.rrAddress || "",
            rcAddress: design.rcAddress || "",
            anchorAddress,
            fieldOptions: design.fieldOptions || {}
        };
    },

    /**
     * SaveFilters + SaveRows + SaveCols + SaveFixed + SaveRanges:
     * guarda el diseño del informe indicado (o el activo) en ReportStore
     * (JSON), expandiendo jerarquías a través de MODEL_HIER igual que hacía
     * antes frmReportDesigner2/esta misma función al escribir en la hoja.
     * YA NO escribe nada en EDIT_REPORT: esa hoja se reserva para el
     * último SQL/JSON (X1/Y1), la hoja/celda activas (D1/E1) y el picker
     * de doble clic del XLAM.
     */
    async saveEditReportDesign(reportId, state) {
        const id = reportId || (window.ReportStore ? window.ReportStore.getActiveReportId() : null);
        if (!id || !window.ReportStore) return;
        await window.ReportStore.saveDesign(id, state);
    },

    /**
     * Guarda las "Propiedades del informe" (modal del taskpane) en
     * ReportStore, para el informe indicado (o el activo). Sustituye a la
     * antigua escritura en EDIT_REPORT!D2:D6 + clave global
     * "draco_reportProperties": ahora cada informe tiene las suyas.
     */
    async saveReportPropertiesToSheetCells(props, reportId) {
        const id = reportId || (window.ReportStore ? window.ReportStore.getActiveReportId() : null);
        if (!id || !window.ReportStore) return;
        await window.ReportStore.saveReportProperties(id, props);
    },

    /**
     * Lista de modelos semánticos disponibles (nombres únicos, ordenados).
     * Usado para rellenar el listbox "Modelo semántico" de Propiedades del
     * informe y, en el futuro, para el selector de modelo semántico del
     * editor de informes.
     */
    async getSemanticModels() {
        return window.SemanticModelStore.listModelNames();
    }
};

window.ExcelService = ExcelService;
window.ReportDesignerUtils = { addressFromRC, parseAddress, numToColLetters };
