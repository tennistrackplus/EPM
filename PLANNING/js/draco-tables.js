/**
 * DracoTables — "Tablas Draco": informes tipo tabla dinámica (los del addin de Excel) dentro de un informe.
 *
 * Una Tabla Draco guarda en DRACO_CONTROL.TABLAS_DRACO:
 *   - DEFINICION_JSON: la definición del informe tal como la guarda el addin (ver exportDefinition());
 *   - SQL_TEXT: el SQL YA GENERADO al guardar en el diseñador. Al refrescar (visor, vista previa) NO se
 *     vuelve a generar: se ejecuta tal cual. Se regenera abriendo el diseñador y guardando.
 *   - CUBO / MOTOR / MODELO_FECHA: sobre qué cubo está, para qué motor es el SQL y la fecha del modelo con
 *     la que se generó (si el cubo se regenera después, la tabla avisa de que el SQL está desfasado).
 *
 * El motor es el MISMO código del addin (PLANNING/tablas-draco/, generado por tools/sync-addin.py) corriendo
 * en un iframe sin interfaz con un "Excel falso" (tablas-draco/js/host-bridge.js). Para ejecutar una tabla:
 * se arranca ese iframe con su definición, se le pasa el SQL guardado, el motor ejecuta la consulta con la
 * conexión de Planning y pinta el resultado en su hoja; de ahí se saca una foto (celdas con su formato) que la
 * página del informe dibuja como HTML. El iframe se conserva para poder expandir/contraer jerarquías sin
 * volver a consultar.
 *
 * Operaciones para la herramienta de informes (ver generador-app.js / visor-app.js): dt.list, dt.design,
 * dt.run, dt.toggle.
 */
const DracoTables = {
    TABLE: "TABLAS_DRACO",
    MAX_FIELD_BYTES: 400000,
    MAX_NAME: 120,
    MAX_DESC: 500,
    MAX_ENGINES: 6,
    ENGINE_URL: "tablas-draco/engine.html?v=20261221a",

    engines: new Map(),      // "proyecto:id" -> { frame, host, stamp, chain, lastUse }
    pending: {},             // precarga: "proyecto:id" -> { pr, at }

    // Los tests (y quien quiera) pueden sustituir cómo se obtiene el modelo de un cubo
    modelLoader: null,

    fail(code, message) { return Informes.fail(code, message); },

    // ---------------------------------------------------------------------
    // Datos (tabla de control). Mismo patrón que Informes: Informes.q() crea la tabla y repite una vez si falta.
    // ---------------------------------------------------------------------
    t() { return Provider.qualifyControl(this.TABLE); },

    /**
     * Literal de texto seguro para BigQuery. Provider.esc() solo protege comillas y barras: BigQuery NO admite
     * saltos de línea reales dentro de '...' ("Unclosed string literal"), y el SQL generado por el addin los lleva (CRLF).
     * Se escriben como \n \r \t (escapes que entiende BigQuery) y vuelven a ser saltos al leerlos.
     */
    lit(v) {
        return "'" + Provider.esc(v == null ? "" : v).replace(/\r/g, "\\r").replace(/\n/g, "\\n").replace(/\t/g, "\\t") + "'";
    },

    // ---------------------------------------------------------------------
    // PROPIEDAD: cada Tabla Draco nueva pertenece a UN informe (columna INFORME_ID). Se borra cuando ningún bloque
    // del informe la usa (al guardarlo) y cuando se borra el informe. 'PEND:<marca>' = creada en un informe que aún
    // no se ha guardado (se asocia al guardarlo; si nunca se guarda, se limpia a los pocos días). NULL = tabla
    // compartida de antes de este cambio: no se borra nunca automáticamente.
    // ---------------------------------------------------------------------
    ownerColP: null,
    /** Añade la columna INFORME_ID en instalaciones anteriores (una vez por sesión; inocuo si ya existe). */
    ensureOwnerCol() {
        if (!this.ownerColP) {
            this.ownerColP = Informes.q(`ALTER TABLE ${this.t()} ADD COLUMN IF NOT EXISTS INFORME_ID STRING`).catch(() => {});
        }
        return this.ownerColP;
    },

    /**
     * Lista sin la definición ni el SQL (pesan). `desfasado`: el cubo cambió después de generar el SQL.
     * scope (opcional): ids de informe (y marca pendiente) cuyas tablas se incluyen, además de las compartidas
     * (sin informe); las de OTROS informes no se ofrecen, para no mezclar tablas entre informes.
     */
    async list(projectId, scope) {
        await Informes.guard();
        await this.ensureOwnerCol();
        const sc = (Array.isArray(scope) ? scope : []).filter(Boolean);
        const where = Array.isArray(scope)
            ? ` AND (t.INFORME_ID IS NULL${sc.length ? ` OR t.INFORME_ID IN (${sc.map(x => `'${Provider.esc(x)}'`).join(", ")})` : ""})`
            : "";
        const rows = await Informes.q(`
            SELECT t.TABLA_DRACO_ID, t.NOMBRE, t.DESCRIPCION, t.CUBO, t.MOTOR, t.SQL_GENERADO, t.MODELO_FECHA,
                   t.FECHA_MODIFICACION, t.INFORME_ID, c.MODELO_YAML_FECHA AS CUBO_FECHA, ${Informes.tsExpr("sm.FECHA_MODIFICACION")} AS SM_FECHA,
                   CASE WHEN t.SQL_TEXT IS NULL OR t.SQL_TEXT = '' THEN 0 ELSE 1 END AS TIENE_SQL
            FROM ${this.t()} t
            LEFT JOIN ${Provider.qualifyControl("CUBOS")} c ON c.PROYECTO_ID = t.PROYECTO_ID AND c.CUBOS = t.CUBO
            LEFT JOIN ${Provider.qualifyControl("INFORMES_MODELOS")} sm ON sm.PROYECTO_ID = t.PROYECTO_ID AND sm.INFORME_ID = t.INFORME_ID AND sm.NOMBRE = t.CUBO
            WHERE t.PROYECTO_ID = '${Provider.esc(projectId)}'${where}
            ORDER BY t.NOMBRE`);
        return rows.map(r => this.toItem(r));
    },

    toItem(r) {
        // list() trae TIENE_SQL calculado; get() trae la fila entera (con SQL_TEXT)
        // Fecha del modelo: la del cubo o, si la tabla es de un modelo semántico del informe, la de ese modelo
        // (MODELO_FECHA se guardó con el mismo formato: DracoTables.cubes -> InformesModelos.list)
        const cuboFecha = (r.CUBO_FECHA !== null && r.CUBO_FECHA !== undefined && r.CUBO_FECHA !== "") ? r.CUBO_FECHA
            : ((r.SM_FECHA !== null && r.SM_FECHA !== undefined && r.SM_FECHA !== "") ? Informes.formatTs(r.SM_FECHA) : "");
        const tieneSql = r.TIENE_SQL !== undefined ? (String(r.TIENE_SQL) === "1" || r.TIENE_SQL === true) : !!(r.SQL_TEXT && String(r.SQL_TEXT).trim());
        return {
            id: r.TABLA_DRACO_ID, nombre: r.NOMBRE, descripcion: r.DESCRIPCION || "", cubo: r.CUBO || "",
            motor: r.MOTOR || "", sqlGenerado: r.SQL_GENERADO || null, tieneSql, informe: r.INFORME_ID || null,
            desfasado: !!(tieneSql && r.CUBO && String(cuboFecha || "") !== String(r.MODELO_FECHA || ""))
        };
    },

    async get(projectId, id) {
        await Informes.guard();
        const rows = await Informes.q(`
            SELECT t.*, c.MODELO_YAML_FECHA AS CUBO_FECHA, ${Informes.tsExpr("sm.FECHA_MODIFICACION")} AS SM_FECHA
            FROM ${this.t()} t
            LEFT JOIN ${Provider.qualifyControl("CUBOS")} c ON c.PROYECTO_ID = t.PROYECTO_ID AND c.CUBOS = t.CUBO
            LEFT JOIN ${Provider.qualifyControl("INFORMES_MODELOS")} sm ON sm.PROYECTO_ID = t.PROYECTO_ID AND sm.INFORME_ID = t.INFORME_ID AND sm.NOMBRE = t.CUBO
            WHERE t.TABLA_DRACO_ID = '${Provider.esc(id)}' AND t.PROYECTO_ID = '${Provider.esc(projectId)}'`);
        if (!rows.length) throw this.fail("NOT_FOUND", "Esa tabla Draco ya no existe (puede que la hayan eliminado).");
        return rows[0];
    },

    /**
     * Crea (sin id) o sobrescribe (con id). definition: objeto; sql: texto. Devuelve { id, nombre }.
     * owner (solo al crear): informe al que pertenece (o 'PEND:...'). Con owner el nombre es opcional (se pone solo)
     * y, si coincide con otro, se hace único. autoName: base del nombre automático (p. ej. el título del bloque).
     */
    async save({ id, projectId, nombre, descripcion, cubo, definition, sql, modeloFecha, owner, autoName }) {
        if (!projectId) throw this.fail("BAD_INPUT", "Falta el proyecto.");
        nombre = String(nombre || "").trim();
        descripcion = String(descripcion || "").trim();
        const newId = id || Provider.newId();
        if (!nombre && owner) nombre = `${String(autoName || cubo || "Tabla").trim().slice(0, 80)} · ${newId.slice(0, 6)}`;
        if (!nombre) throw this.fail("BAD_INPUT", "La tabla Draco necesita un nombre.");
        if (nombre.length > this.MAX_NAME) throw this.fail("BAD_INPUT", `El nombre no puede pasar de ${this.MAX_NAME} caracteres.`);
        if (descripcion.length > this.MAX_DESC) throw this.fail("BAD_INPUT", `La descripción no puede pasar de ${this.MAX_DESC} caracteres.`);
        if (!definition || typeof definition !== "object") throw this.fail("BAD_INPUT", "La definición del informe no es válida.");
        sql = String(sql || "");
        if (!sql.trim()) throw this.fail("NO_SQL", "No se pudo generar el SQL del informe: comprueba que tiene campos en Filas o Columnas y un modelo elegido.");
        const json = JSON.stringify(definition);
        const bytes = (s) => new TextEncoder().encode(s).length;
        if (bytes(json) > this.MAX_FIELD_BYTES) throw this.fail("TOO_BIG", `La definición ocupa ${Math.round(bytes(json) / 1024)} KB y el máximo es ${Math.round(this.MAX_FIELD_BYTES / 1000)} KB.`);
        if (bytes(sql) > this.MAX_FIELD_BYTES) throw this.fail("TOO_BIG", `El SQL ocupa ${Math.round(bytes(sql) / 1024)} KB y el máximo es ${Math.round(this.MAX_FIELD_BYTES / 1000)} KB.`);

        await Informes.guard();
        if (owner) await this.ensureOwnerCol();
        const t = this.t(), pid = Provider.esc(projectId);
        const dup = await Informes.q(`SELECT TABLA_DRACO_ID FROM ${t} WHERE PROYECTO_ID = '${pid}' AND UPPER(NOMBRE) = UPPER('${Provider.esc(nombre)}')`);
        if (dup.some(r => r.TABLA_DRACO_ID !== id)) {
            if (!owner) throw this.fail("NAME_EXISTS", "Ya existe una tabla Draco con ese nombre en este proyecto.");
            nombre = `${nombre.slice(0, this.MAX_NAME - 9)} · ${newId.slice(0, 6)}`;      // de un informe: se hace único
        }

        let exists = false;
        if (id) exists = (await Informes.q(`SELECT TABLA_DRACO_ID FROM ${t} WHERE TABLA_DRACO_ID = '${Provider.esc(id)}' AND PROYECTO_ID = '${pid}'`)).length > 0;
        const motor = Provider.key();
        const mf = modeloFecha === undefined || modeloFecha === null || modeloFecha === "" ? "NULL" : `'${Provider.esc(modeloFecha)}'`;
        if (exists) {
            await Informes.q(`UPDATE ${t} SET NOMBRE = ${this.lit(nombre)}, DESCRIPCION = ${this.lit(descripcion)},
                    CUBO = ${this.lit(cubo || "")}, MOTOR = ${this.lit(motor)},
                    DEFINICION_JSON = ${this.lit(json)}, SQL_TEXT = ${this.lit(sql)},
                    SQL_GENERADO = CURRENT_TIMESTAMP(), MODELO_FECHA = ${mf}, FECHA_MODIFICACION = CURRENT_TIMESTAMP()
                WHERE TABLA_DRACO_ID = '${Provider.esc(id)}' AND PROYECTO_ID = '${pid}'`);
            this.dispose(projectId, id);
            return { id, nombre };
        }
        await Informes.q(`INSERT INTO ${t}
            (TABLA_DRACO_ID, PROYECTO_ID, NOMBRE, DESCRIPCION, CUBO, MOTOR, DEFINICION_JSON, SQL_TEXT, SQL_GENERADO, MODELO_FECHA, ${owner ? "INFORME_ID, " : ""}USUARIO, FECHA_CREACION, FECHA_MODIFICACION)
            VALUES ('${Provider.esc(newId)}', '${pid}', ${this.lit(nombre)}, ${this.lit(descripcion)}, ${this.lit(cubo || "")},
                    ${this.lit(motor)}, ${this.lit(json)}, ${this.lit(sql)}, CURRENT_TIMESTAMP(), ${mf},
                    ${owner ? `'${Provider.esc(owner)}', ` : ""}${Provider.currentUserExpr()}, CURRENT_TIMESTAMP(), CURRENT_TIMESTAMP())`);
        return { id: newId, nombre };
    },

    /** Ids de Tablas Draco que usa un informe: bloques Tabla/Gráfico Draco (en secciones, subsecciones y pestañas) y KPIs de tabla. */
    refsOf(spec) {
        const refs = new Set();
        const walk = (bl) => (bl || []).forEach(b => {
            if (!b) return;
            if ((b.type === "dracoTable" || b.type === "dracoChart") && b.ref) refs.add(String(b.ref));
            if (b.blocks) walk(b.blocks);
            if (b.tabs) b.tabs.forEach(t => walk(t && t.blocks));
        });
        ((spec && spec.sections) || []).forEach(s => walk(s && s.blocks));
        ((spec && spec.dracoKpis) || []).forEach(k => { if (k && k.id && !k.parts) refs.add(String(k.id)); });   // KPI guardado como tabla
        return refs;
    },

    /**
     * Al GUARDAR un informe: sus Tablas Draco quedan alineadas con sus bloques.
     *  1) las creadas mientras el informe no estaba guardado (pending) y que usa, pasan a ser suyas;
     *  2) las que usa pero son de OTRO informe (p. ej. «Guardar como») se copian para él y se cambian en la página;
     *  3) las suyas que ya no usa ningún bloque se borran (y las pendientes de esta sesión que no ha usado);
     *  4) limpieza: tablas pendientes de informes que nunca se guardaron (más de 3 días).
     * Devuelve { spec } si ha cambiado la página (refs de las copias) y { removed }.
     */
    async syncOwned(projectId, informeId, spec, pending) {
        if (!projectId || !informeId) return {};
        await Informes.guard();
        await this.ensureOwnerCol();
        const t = this.t(), pid = Provider.esc(projectId), iid = Provider.esc(informeId);
        const refs = this.refsOf(spec);
        const inList = (ids) => ids.map(x => `'${Provider.esc(x)}'`).join(", ");
        const out = { removed: 0 };
        if (pending && refs.size) {
            await Informes.q(`UPDATE ${t} SET INFORME_ID = '${iid}' WHERE PROYECTO_ID = '${pid}'
                AND INFORME_ID = '${Provider.esc(pending)}' AND TABLA_DRACO_ID IN (${inList([...refs])})`);
        }
        if (refs.size) {
            const foreign = await Informes.q(`SELECT TABLA_DRACO_ID FROM ${t} WHERE PROYECTO_ID = '${pid}'
                AND TABLA_DRACO_ID IN (${inList([...refs])}) AND INFORME_ID IS NOT NULL AND INFORME_ID <> '${iid}'`);
            if (foreign.length) {
                let txt = JSON.stringify(spec);
                for (const r of foreign) {
                    const nid = Provider.newId();
                    await Informes.q(`INSERT INTO ${t}
                        (TABLA_DRACO_ID, PROYECTO_ID, NOMBRE, DESCRIPCION, CUBO, MOTOR, DEFINICION_JSON, SQL_TEXT, SQL_GENERADO, MODELO_FECHA, INFORME_ID, USUARIO, FECHA_CREACION, FECHA_MODIFICACION)
                        SELECT '${Provider.esc(nid)}', PROYECTO_ID, CONCAT(SUBSTR(NOMBRE, 1, ${this.MAX_NAME - 9}), ' · ', '${nid.slice(0, 6)}'), DESCRIPCION, CUBO, MOTOR,
                               DEFINICION_JSON, SQL_TEXT, SQL_GENERADO, MODELO_FECHA, '${iid}', ${Provider.currentUserExpr()}, CURRENT_TIMESTAMP(), CURRENT_TIMESTAMP()
                        FROM ${t} WHERE TABLA_DRACO_ID = '${Provider.esc(r.TABLA_DRACO_ID)}' AND PROYECTO_ID = '${pid}'`);
                    txt = txt.split(JSON.stringify(String(r.TABLA_DRACO_ID))).join(JSON.stringify(nid));
                    refs.delete(String(r.TABLA_DRACO_ID)); refs.add(nid);
                }
                out.spec = JSON.parse(txt);
            }
        }
        const owners = [informeId, pending].filter(Boolean);
        const gone = await Informes.q(`SELECT TABLA_DRACO_ID FROM ${t} WHERE PROYECTO_ID = '${pid}'
            AND INFORME_ID IN (${inList(owners)})${refs.size ? ` AND TABLA_DRACO_ID NOT IN (${inList([...refs])})` : ""}`);
        if (gone.length) {
            await Informes.q(`DELETE FROM ${t} WHERE PROYECTO_ID = '${pid}' AND TABLA_DRACO_ID IN (${inList(gone.map(r => r.TABLA_DRACO_ID))})`);
            gone.forEach(r => this.dispose(projectId, r.TABLA_DRACO_ID));
            out.removed = gone.length;
        }
        const old = "TIMESTAMP_SUB(CURRENT_TIMESTAMP(), INTERVAL 3 DAY)";
        await Informes.q(`DELETE FROM ${t} WHERE PROYECTO_ID = '${pid}' AND INFORME_ID LIKE 'PEND:%' AND FECHA_CREACION < ${old}`).catch(() => {});
        return out;
    },

    /** Al BORRAR un informe: sus Tablas Draco también. */
    async removeOwned(projectId, informeId) {
        if (!projectId || !informeId) return 0;
        await Informes.guard();
        await this.ensureOwnerCol();
        const t = this.t(), pid = Provider.esc(projectId);
        const rows = await Informes.q(`SELECT TABLA_DRACO_ID FROM ${t} WHERE PROYECTO_ID = '${pid}' AND INFORME_ID = '${Provider.esc(informeId)}'`);
        if (rows.length) {
            await Informes.q(`DELETE FROM ${t} WHERE PROYECTO_ID = '${pid}' AND INFORME_ID = '${Provider.esc(informeId)}'`);
            rows.forEach(r => this.dispose(projectId, r.TABLA_DRACO_ID));
        }
        return rows.length;
    },

    // ---------------------------------------------------------------------
    // Cubos y modelos semánticos (los cubos del proyecto = los "modelos" del selector del addin)
    // ---------------------------------------------------------------------
    /**
     * Cubos del proyecto MÁS los modelos semánticos del informe abierto (js/informes-modelos.js):
     * todos son «modelos» para el selector del diseñador, las Tablas y los KPI Draco.
     * scope: informes cuyos modelos se ven ([id del informe, 'PEND:...']); lo fija quien llama
     * (handle con p.scope desde la herramienta, el visor al abrir un informe).
     */
    scope: [],
    _modelListCache: {},       // "proyecto|scope" -> { at, pr }
    async cubes(projectId) {
        const cubes = await this.projectCubes(projectId);
        const scope = (this.scope || []).filter(Boolean);
        if (!scope.length || typeof InformesModelos === "undefined") return cubes;
        let models = [];
        try { models = await this.reportModels(projectId, scope); } catch (e) { console.warn("DracoTables: no se pudieron leer los modelos del informe:", e); }
        return cubes.concat(models.map(m => ({ id: m.id, name: m.name, kind: "model", fecha: m.modificado || "" })));
    },

    /** Lista de modelos de los informes de scope (InformesModelos.list), cacheada 60 s */
    reportModels(projectId, scope) {
        const key = projectId + "|" + scope.join(",");
        let entry = this._modelListCache[key];
        if (!entry || Date.now() - entry.at > 60000) {
            entry = { at: Date.now(), pr: InformesModelos.list(projectId, scope) };
            entry.pr.catch(() => { delete this._modelListCache[key]; });
            this._modelListCache[key] = entry;
        }
        return entry.pr;
    },

    /** Olvida lo cacheado de un modelo del informe (al guardarlo o borrarlo) */
    forgetModel(projectId, id) {
        this._modelListCache = {};
        Object.keys(this._modelCache).forEach(k => { if (k.startsWith(`${projectId}:model:${id}:`)) delete this._modelCache[k]; });
        this.engines.forEach(e => { e.row = null; e.model = null; });   // se releen en la próxima ejecución
    },

    /** Solo los cubos del proyecto (tabla CUBOS) */
    async projectCubes(projectId) {
        const rows = await Provider.runQuery(`
            SELECT CUBO_ID, CUBOS, MODELO_YAML_PATH, MODELO_YAML_FECHA FROM ${Provider.qualifyControl("CUBOS")}
            WHERE PROYECTO_ID = '${Provider.esc(projectId)}' ORDER BY CUBOS`);
        return rows.map(r => ({ id: r.CUBO_ID, name: r.CUBOS, path: r.MODELO_YAML_PATH || "", fecha: r.MODELO_YAML_FECHA || "" }));
    },

    splitQualified(q) {
        const parts = String(q || "").replace(/`/g, "").split(".");
        return { project: parts[0] || "", dataset: parts[1] || "", table: parts.slice(2).join(".") || "" };
    },

    /** LookML ya parseado (js/lkml-parse.js) -> modelo en el formato de SemanticModelStore.saveModel() del addin. */
    lkmlToSemanticModel(lkml) {
        const fact = this.splitQualified(lkml.factTable);
        const fields = [];
        lkml.dimensions.forEach(dim => {
            const dp = this.splitQualified(dim.table);
            fields.push({
                enabled: true, type: "DIMENSION", name: dim.id,
                relProject: dp.project, relDataset: dp.dataset, relTable: dp.table,
                attributes: dim.attributes.map(a => ({ name: a.colId, alias: a.colId, dataType: a.type || "STRING", isKey: !!a.isKey, enabled: true })),
                hierarchies: dim.hierarchies.map(h => Object.assign({ name: h.name, levels: h.levels.map(l => ({ attribute: l.colId })) }, h.emptyValue ? { emptyValue: h.emptyValue } : {}))
            });
        });
        lkml.measures.forEach(m => {
            fields.push({ enabled: true, type: "MEASURE", name: m.column, aggregation: "SUM", format: "#,##0.00" });
        });
        return { fact, fields };
    },

    /**
     * Modelo del cubo en el formato de SemanticModelStore (el que lee el addin):
     *   1) El .lkml que Planning sube a GitHub al guardar el cubo (rápido, sin tocar tablas).
     *   2) Si no hay .lkml (cubo sin generar, GitHub/secreto inaccesible...): se RECONSTRUYE desde el propio cubo, con lo mismo que
     *      Planning usa para generar ese modelo (CUBOS.CAMPOS_JSON + DIMENSIONES + JERARQUIAS).
     * Cacheado por cubo y fecha del modelo. Si ninguna vía funciona, el error cuenta el motivo de cada una.
     */
    _modelCache: {},
    engine() { return Provider.key(); },
    async resolveModel(project, cube, fresh) {
        if (this.modelLoader) return this.modelLoader(project, cube);
        // Modelo semántico del informe: tal cual se guardó (formato del addin)
        if (cube && cube.kind === "model") {
            const mkey = `${project.PROYECTO_ID}:model:${cube.id}:${cube.fecha}`;
            if (!this._modelCache[mkey]) {
                const m = await InformesModelos.get(project.PROYECTO_ID, cube.id);
                if (!m.model || !Array.isArray(m.model.fields) || !m.model.fields.length) {
                    throw this.fail("NO_MODEL", `El modelo semántico «${cube.name}» no tiene campos.`);
                }
                this._modelCache[mkey] = m.model;
            }
            return this._modelCache[mkey];
        }
        const key = `${project.PROYECTO_ID}:${cube.id}:${cube.fecha}`;
        if (this._modelCache[key] && !fresh) return this._modelCache[key];
        const reasons = [];
        let model = null;
        // Primero el cubo de Planning (dimensiones y jerarquías tal como están guardadas, con sus textos);
        // el .lkml de GitHub solo si no se puede leer: no lleva los textos y puede ir por detrás.
        try { model = await this.modelFromCube(project, cube); }
        catch (err) { reasons.push("cubo: " + err.message); }
        if (!model || !model.fields || !model.fields.length) {
            try { model = await this.modelFromLkml(project, cube); }
            catch (err) { reasons.push("GitHub: " + err.message); }
        }
        if (!model || !model.fields || !model.fields.length) {
            console.error(`DracoTables: no se pudo obtener el modelo del cubo «${cube.name}»:`, reasons);
            throw this.fail("NO_MODEL", `No se pudo obtener el modelo del cubo «${cube.name}». ${reasons.join(" · ") || "El cubo no tiene dimensiones ni medidas."}`);
        }
        this._modelCache[key] = model;
        return model;
    },

    /** Vía 1: el .lkml de GitHub. Devuelve null si no existe. */
    async modelFromLkml(project, cube) {
        let path = cube.path ? cube.path.replace(/\.yaml$/i, ".lkml") : null;
        if (!path && typeof SemanticModel !== "undefined") {
            const ident = Provider.toIdentifier(cube.name) || cube.id;
            path = SemanticModel.buildPath(project, ident).replace(/\.yaml$/i, ".lkml");
        }
        if (!path) throw new Error("el cubo no tiene ruta de modelo (.lkml)");
        const text = await GithubRepo.getFile(path, await BQ.getGitRepoConfig());
        if (text === null) throw new Error(`no existe ${path}`);
        return this.lkmlToSemanticModel(LkmlParse.parse(text));
    },

    /** Vía 2: reconstruir el modelo desde el cubo (lo mismo que Planning usa para generar su YAML/.lkml). */
    async modelFromCube(project, cube) {
        if (typeof SemanticModel === "undefined") throw new Error("SemanticModel no está cargado");
        const pid = Provider.esc(project.PROYECTO_ID);
        const rows = await Provider.runQuery(`SELECT CUBO_ID, CUBOS, DESCRIPCION, TABLA, CAMPOS_JSON FROM ${Provider.qualifyControl("CUBOS")}
            WHERE CUBO_ID = '${Provider.esc(cube.id)}' AND PROYECTO_ID = '${pid}'`);
        if (!rows.length) throw new Error("el cubo ya no existe");
        let spec;
        try { spec = JSON.parse(rows[0].CAMPOS_JSON || "{}"); } catch (e) { throw new Error("la definición del cubo no es válida"); }
        spec.dimensions = spec.dimensions || []; spec.measures = spec.measures || [];
        if (!spec.dimensions.length && !spec.measures.length) throw new Error("el cubo no tiene dimensiones ni medidas");
        const ids = spec.dimensions.map(d => d.id).filter(Boolean);
        let dimRows = [], hierRows = [];
        if (ids.length) {
            const inList = ids.map(id => `'${Provider.esc(id)}'`).join(", ");
            [dimRows, hierRows] = await Promise.all([
                Provider.runQuery(`SELECT DIMENSION_ID, DIMENSION, DESCRIPCION, TABLA, CAMPOS_JSON FROM ${Provider.qualifyControl("DIMENSIONES")} WHERE DIMENSION_ID IN (${inList})`),
                Provider.runQuery(`SELECT * FROM ${Provider.qualifyControl("JERARQUIAS")} WHERE DIMENSION_ID IN (${inList})`)
            ]);
        }
        const built = SemanticModel.build(project, { id: rows[0].CUBO_ID, name: rows[0].CUBOS, description: rows[0].DESCRIPCION, table: rows[0].TABLA }, spec, dimRows, hierRows);
        return this.planningModelToSemanticModel(built);
    },

    /** Objeto de SemanticModel.build() -> formato de SemanticModelStore. La dimensión se llama como su columna en la tabla de hechos. */
    planningModelToSemanticModel(m) {
        const project = (m.model && m.model.database) || "", dataset = (m.model && m.model.schema) || "";
        const fks = (m.fact && m.fact.foreign_keys) || [];
        const fields = [];
        (m.dimensions || []).forEach((d, i) => {
            const fk = fks.find(f => f.dimension === d.name) || fks[i];
            fields.push({
                enabled: true, type: "DIMENSION", name: (fk && fk.column) || d.key_column,
                relProject: project, relDataset: d.schema || dataset, relTable: d.table,
                textAttribute: d.description_column && d.description_column !== d.key_column ? d.description_column : "",      // el marcado con 🏷 en la dimensión
                attributes: (d.attributes || []).map(a => ({ name: a.column, alias: a.column, dataType: a.type || "STRING", isKey: !!a.is_key, enabled: true })),
                hierarchies: (d.hierarchies || []).map(h => Object.assign({ name: h.name, levels: (h.levels || []).map(l => Object.assign({ attribute: l.column }, l.text_column ? { textAttribute: l.text_column } : {})) }, h.empty_value ? { emptyValue: h.empty_value } : {}))
            });
        });
        ((m.fact && m.fact.measures) || []).forEach(x => fields.push({ enabled: true, type: "MEASURE", name: x.column, aggregation: "SUM", format: "#,##0.00" }));
        return { fact: { project, dataset, table: m.fact && m.fact.table }, fields };
    },

    // ---------------------------------------------------------------------
    // Definición del informe (lo que se guarda) <-> estado del "Excel falso"
    // ---------------------------------------------------------------------
    /**
     * Extrae la definición del informe ACTIVO del iframe del diseñador. Se guarda lo mínimo para rehacerlo:
     * ajustes del addin (informe, filtros, modelo activo con sus campos) y hojas internas (sin el último SQL/JSON,
     * EDIT_REPORT!X1/Y1, que pesan). No se guarda el resultado pintado: se rehace al ejecutar.
     */
    async exportDefinition(win, host) {
        const settings = Object.assign({}, host.state.taskpaneSettings || {});
        const activeId = String(win.ReportStore.getActiveReportId());
        const reports = JSON.parse(settings.epm_reports || "{}");
        if (!reports[activeId]) throw this.fail("NO_REPORT", "No hay ningún informe diseñado.");
        // INFORMES VINCULADOS: la tabla es el informe PRINCIPAL y se guardan también sus vinculados (se pintan
        // juntos, ver dracoRefreshLinkGroup en commands.js). Sin vinculados, como siempre: solo el informe activo.
        const m = typeof win.dracoLinkGroupMain === "function" ? win.dracoLinkGroupMain(Number(activeId)) : null;
        const reportId = (m === null || m === undefined) ? activeId : String(m);
        const linked = (typeof win.dracoLinkedOf === "function" ? win.dracoLinkedOf(Number(reportId)) : []).map(String).filter(id => reports[id]);
        const groupIds = [reportId, ...linked].filter(id => reports[id]);
        settings.epm_reports = JSON.stringify(Object.fromEntries(groupIds.map(id => [id, reports[id]])));
        settings.epm_activeReportId = Number(reportId);
        const modelName = reports[reportId].semanticModelName || "";
        const models = JSON.parse(settings.epm_semanticModels || "{}");
        const keep = {};
        groupIds.forEach(id => { const mn = reports[id].semanticModelName || ""; if (mn && models[mn]) keep[mn] = models[mn]; });
        settings.epm_semanticModels = JSON.stringify(keep);
        settings.epm_activeSemanticModel = modelName;
        delete settings.epm_reportClipboard;

        const hidden = JSON.parse(JSON.stringify(host.state.hiddenSheets || {}));
        if (hidden.EDIT_REPORT) { delete hidden.EDIT_REPORT["0_23"]; delete hidden.EDIT_REPORT["0_24"]; }   // X1 e Y1
        const def = {
            v: 1, reportId, cubo: modelName, settings,
            linked,                                   // ids de los informes vinculados (vacío si no hay)
            hiddenSheets: hidden, hiddenSheetMerges: host.state.hiddenSheetMerges || {}, namedRanges: host.state.namedRanges || {},
            // Informes Estáticos / Híbridos: las líneas del eje Estático SON el informe (celdas =EPM_VALUE /
            // =EPM_FORMULA de la hoja). Se guardan con su formato; lo pintado desde los datos no (se rehace).
            cells: this.staticCells(host)
        };
        return def;
    },

    /** Celdas de la hoja principal con fórmula EPM_VALUE / EPM_FORMULA (definición del eje Estático). */
    staticCells(host) {
        const out = {}, cells = host.state.cells || {};
        Object.keys(cells).forEach(k => {
            const o = cells[k];
            if (o && typeof o.f === "string" && /^\s*=\s*@?\s*EPM_(VALUE|FORMULA)\s*\(/i.test(o.f)) {
                const copy = JSON.parse(JSON.stringify(o));
                delete copy.db;
                out[k] = copy;
            }
        });
        return out;
    },

    /**
     * CSS de una barra de datos ya calculada por el motor (host-bridge: o.db = {a, p, col, only}; a = eje y
     * p = extremo de la barra, en fracción del ancho de la celda). Fondo con la barra y la línea del eje.
     */
    /** HTML del icono de una celda (semáforo / señales): mismo dibujo en el diseñador y en el visor. */
    iconHtml(ic) {
        if (!ic) return "";
        const name = ic.k === "signs" ? ["Rombo rojo", "Triángulo ámbar", "Círculo verde"][ic.i] : ["Rojo", "Ámbar", "Verde"][ic.i];
        return `<span class="dx-ic dx-ic-${ic.k === "signs" ? "s" : "t"}${Math.max(0, Math.min(2, ic.i | 0))}" role="img" aria-label="${name}" title="${name}"></span>`;
    },

    /* Sangría vista de las jerarquías: el motor da a cada fila la sangría de su nivel (una hoja siempre la del último) y,
       con niveles vacíos por el medio, quedaban huecos. Aquí cada fila va un escalón por debajo del padre que se ve.
       Devuelve { "fila_col": escalones } solo para las celdas de columnas con jerarquía. La raíz no trae sangría (ind
       vacío): cuenta como 0 si lleva el icono ▾/▸ o está entre filas con sangría. Misma regla en informes-herramienta.html. */
    visualIndent(cells, rows, cols) {
        const out = {};
        const txt = (o) => String(o.t != null ? o.t : (o.v == null ? "" : o.v));
        for (let j = 0; j < cols; j++) {
            let first = -1, last = -1;
            for (let i = 0; i < rows; i++) { const o = cells[i + "_" + j]; if (o && o.ind > 0) { if (first < 0) first = i; last = i; } }
            if (first < 0) continue;
            const seq = [];
            for (let i = 0; i < rows; i++) {
                const o = cells[i + "_" + j];
                if (!o || txt(o).trim() === "") continue;
                if (o.ind != null || /^[▸▾]\s/.test(txt(o)) || (i > first && i < last)) seq.push(i);
            }
            if (seq.length < 2) continue;
            const ind = (r) => cells[r + "_" + j].ind || 0;
            if (ind(seq[0]) > ind(seq[seq.length - 1])) seq.reverse();      // nodos debajo de su detalle
            const stk = [];
            seq.forEach(r => { const d = ind(r); while (stk.length && stk[stk.length - 1] >= d) stk.pop(); out[r + "_" + j] = stk.length; stk.push(d); });
        }
        return out;
    },

    barCss(db) {
        if (!db) return "";
        const pc = (x) => (Math.round(x * 1000) / 10) + "%";
        const lo = Math.min(db.a, db.p), hi = Math.max(db.a, db.p);
        const col = /^#[0-9a-f]{3,8}$/i.test(db.col || "") ? db.col : "#70D06A";
        const axis = `linear-gradient(to right, transparent calc(${pc(db.a)} - 0.5px), #1A2233 calc(${pc(db.a)} - 0.5px), #1A2233 calc(${pc(db.a)} + 0.5px), transparent calc(${pc(db.a)} + 0.5px))`;
        const bar = `linear-gradient(to right, transparent ${pc(lo)}, ${col} ${pc(lo)}, ${col} ${pc(hi)}, transparent ${pc(hi)})`;
        return `background-image:${axis},${bar};background-size:100% 70%;background-position:center;background-repeat:no-repeat`;
    },

    stateFromDefinition(def) {
        return {
            rows: 1000, cols: 200,
            cells: def.cells ? JSON.parse(JSON.stringify(def.cells)) : {}, merges: def.merges ? JSON.parse(JSON.stringify(def.merges)) : [],
            colWidths: {}, rowHeights: {},
            taskpaneSettings: JSON.parse(JSON.stringify(def.settings || {})),
            hiddenSheets: JSON.parse(JSON.stringify(def.hiddenSheets || {})),
            hiddenSheetMerges: JSON.parse(JSON.stringify(def.hiddenSheetMerges || {})),
            namedRanges: JSON.parse(JSON.stringify(def.namedRanges || {}))
        };
    },

    // ---------------------------------------------------------------------
    // Motor sin interfaz
    // ---------------------------------------------------------------------
    key(projectId, id) { return projectId + ":" + id; },

    createEngine(state) {
        const frame = document.createElement("iframe");
        frame.setAttribute("aria-hidden", "true");
        frame.style.cssText = "position:absolute;width:0;height:0;border:0;visibility:hidden;";
        const host = { state, selection: { r1: 0, c1: 0, r2: 0, c2: 0 }, cubes: [], resolveModel: async () => null, markDirty() {}, renderGrid() {} };
        frame.__dracoHost = host;
        host.engineFrame = frame;
        const ready = new Promise((resolve) => frame.addEventListener("load", () => resolve()));
        frame.src = this.ENGINE_URL;
        document.body.appendChild(frame);
        return { frame, host, ready, chain: Promise.resolve(), lastUse: Date.now() };
    },

    /**
     * Descarta el motor de una tabla. Sale de la lista AL MOMENTO (la próxima ejecución crea uno nuevo), pero su iframe
     * se elimina cuando termina lo que estuviera ejecutando: si se quitara en mitad de una ejecución, el código del
     * motor seguiría corriendo sin anfitrión ("host-bridge: el iframe no tiene anfitrión") y esa ejecución fallaría.
     */
    dispose(projectId, id) {
        const k = this.key(projectId, id), e = this.engines.get(k);
        if (e) {
            this.engines.delete(k);
            Promise.resolve(e.chain).then(() => { try { e.frame.remove(); } catch (x) { /* nada */ } });
        }
        delete this.pending[k];
    },

    disposeAll() { Array.from(this.engines.keys()).forEach(k => { const [p, ...r] = k.split(":"); this.dispose(p, r.join(":")); }); },

    trimEngines() {
        if (this.engines.size <= this.MAX_ENGINES) return;
        const old = Array.from(this.engines.entries()).sort((a, b) => a[1].lastUse - b[1].lastUse)[0];
        if (old) { const [p, ...r] = old[0].split(":"); this.dispose(p, r.join(":")); }
    },

    /**
     * Texto de un valor numérico según su formato de celda de Excel (#,##0.00 · 0% · 0.0 · #,##0 "€"...), con
     * separadores a la española (1.234,50). Devuelve null si no hay nada que formatear (texto, General, @).
     */
    formatValue(v, nf) {
        if (v === undefined || v === null || v === "" || !nf || nf === "General" || nf === "@") return null;
        const raw = String(v).trim();
        if (!/^-?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(raw)) return null;
        let n = Number(raw);
        if (!isFinite(n)) return null;
        const fmt = String(nf).split(";")[0];
        const lit = fmt.replace(/"([^"]*)"/g, "$1").replace(/\\(.)/g, "$1").replace(/_./g, " ").replace(/\*./g, "");
        const m = lit.match(/^([^#0?,.%]*)([#0?,.]*%?[#0?,.]*)(.*)$/);
        const prefix = m ? m[1] : "", core = m ? m[2] : lit, suffix = m ? m[3] : "";
        const pct = core.indexOf("%") >= 0;
        if (pct) n *= 100;
        const dot = core.indexOf(".");
        const decimals = dot >= 0 ? (core.slice(dot + 1).match(/[0#?]/g) || []).length : 0;
        const grouping = core.slice(0, dot >= 0 ? dot : undefined).indexOf(",") >= 0;
        const neg = n < 0;
        let [ip, fp] = Math.abs(n).toFixed(decimals).split(".");
        if (grouping) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, ".");
        return (neg ? "-" : "") + prefix + ip + (fp ? "," + fp : "") + (pct ? "%" : "") + suffix;
    },

    /** Foto de lo pintado en la hoja: recorte al contenido, con el formato de cada celda. */
    /**
     * PLANIFICACIÓN: rangos de valores (Draco_<id>_Values) de los informes del motor marcados como «Informe de
     * planificación» (reportProperties.planningReport). Son las celdas que se pueden editar, como en Excel.
     */
    planningRanges(host) {
        const st = host.state || {};
        let reports = {};
        try { reports = JSON.parse((st.taskpaneSettings || {}).epm_reports || "{}"); } catch (e) { reports = {}; }
        const out = [];
        Object.keys(reports).forEach(id => {
            const r = reports[id];
            if (!r || !r.reportProperties || !r.reportProperties.planningReport) return;
            const nr = (st.namedRanges || {})["Draco_" + String(id).padStart(3, "0") + "_Values"];
            if (nr && (nr.sheet || "Hoja1") === "Hoja1") out.push({ r1: nr.r1, c1: nr.c1, r2: nr.r2, c2: nr.c2, reportId: id });
        });
        return out;
    },

    /**
     * PLANIFICACIÓN: árbol padre-hijos de las filas y columnas de cada informe editable, en coordenadas de la foto
     * (ver planAxes en tools/templates/engine-api.js). Sin árbol (ejes estáticos) el informe no sale en la lista.
     */
    planTrees(plan, win, r0, c0) {
        const all = (win && win.DracoEngineApi && win.DracoEngineApi.planAxes) || {};
        return plan.map(x => {
            const a = all[x.reportId] || all[Number(x.reportId)];
            if (!a) return null;
            const ax = (e, first, last, base) => {   // líneas del rango: first..last (0-based de la hoja)
                const n = last - first + 1, d = first - e.off, at = (l, v) => Array.from({ length: n }, (_, i) => l[i + d] === undefined ? v : l[i + d]);
                return { at: first - base, key: at(e.key, ""), par: at(e.par, -1).map(p => p < 0 ? -1 : p - d), leaf: at(e.leaf, 0), col: at(e.col, 0), m: at(e.m, 0) };
            };
            return { id: String(x.reportId), rows: ax(a.rows, x.r1, x.r2, r0), cols: ax(a.cols, x.c1, x.c2, c0), add: a.add };
        }).filter(Boolean);
    },

    /** «Planificar solo en» (opciones de la medida): celdas de planificación que la medida no deja editar (host.planBlocked). */
    async refreshPlanBlocked(eng) {
        const host = eng.host, win = eng.frame && eng.frame.contentWindow;
        host.planBlocked = null;
        if (!win || typeof win.dracoPlanBlockedCells !== "function") return;
        try {
            const set = new Set();
            for (const x of this.planningRanges(host)) (await win.dracoPlanBlockedCells(x.reportId, x.r1, x.c1, x.r2, x.c2)).forEach(k => set.add(k));
            host.planBlocked = set.size ? set : null;
        } catch (e) { console.warn("[Draco] No se pudo comprobar «Planificar solo en»:", e); }
    },

    snapshot(host) {
        const cells = host.state.cells || {};
        const plan = this.planningRanges(host);
        let r1 = Infinity, c1 = Infinity, r2 = -1, c2 = -1;
        Object.keys(cells).forEach(k => {
            const o = cells[k];
            if (!o || ((o.v === undefined || o.v === "") && !o.bg)) return;
            const [r, c] = k.split("_").map(Number);
            if (r < r1) r1 = r; if (c < c1) c1 = c; if (r > r2) r2 = r; if (c > c2) c2 = c;
        });
        // las celdas de planificación vacías también tienen que salir (se pueden rellenar)
        plan.forEach(x => { r1 = Math.min(r1, x.r1); c1 = Math.min(c1, x.c1); r2 = Math.max(r2, x.r2); c2 = Math.max(c2, x.c2); });
        if (r2 < 0) return { r0: 0, c0: 0, rows: 0, cols: 0, cells: {}, merges: [] };
        const out = {};
        Object.keys(cells).forEach(k => {
            const [r, c] = k.split("_").map(Number);
            if (r < r1 || r > r2 || c < c1 || c > c2) return;
            const o = cells[k];
            if (!o) return;
            const cell = {};
            ["v", "b", "i", "u", "al", "nf", "ind", "bg", "col", "fs"].forEach(p => { if (o[p] !== undefined && o[p] !== "" && o[p] !== 0) cell[p] = o[p]; });
            const bd = (b) => (b && (b.style === undefined || b.style !== "none")) ? (b.color || "#000000") : 0;
            const edges = { t: bd(o.bt), r: bd(o.br), b: bd(o.bb), l: bd(o.bl) };
            if (edges.t || edges.r || edges.b || edges.l) cell.bd = edges;
            const t = this.formatValue(o.v, o.nf);
            if (t !== null) cell.t = t;                       // texto ya formateado (el HTML no tiene que saber de formatos de Excel)
            if (o.ic) cell.ic = { k: o.ic.k, i: o.ic.i, only: o.ic.only ? 1 : 0 };   // icono (semáforo / señales)
            if (o.db) {                                       // barra de datos (formato condicional), ya como CSS
                cell.bar = this.barCss(o.db);
                if (!cell.al) cell.al = Number(o.v) < 0 ? "left" : "right";
                if (o.db.only) cell.only = 1;
            }
            if (Object.keys(cell).length) out[`${r - r1}_${c - c1}`] = cell;
        });
        // celdas editables (pl): las de los rangos de valores de los informes de planificación
        // (las de cálculos entre miembros no son datos: no se editan)
        const win = host.engineFrame && host.engineFrame.contentWindow;
        const isCalc = (id, r, c) => { try { return !!(win && win.isDracoCalcCell && win.isDracoCalcCell(Number(id), r, c)); } catch (e) { return false; } };
        plan.forEach(x => {
            for (let r = x.r1; r <= x.r2; r++) for (let c = x.c1; c <= x.c2; c++) {
                if (isCalc(x.reportId, r, c)) continue;
                if (host.planBlocked && host.planBlocked.has(r + "_" + c)) continue;   // «Planificar solo en»: no editable
                const k = `${r - r1}_${c - c1}`;
                out[k] = Object.assign(out[k] || {}, { pl: 1 });
            }
        });
        const merges = (host.state.merges || []).filter(m => m.r >= r1 && m.r <= r2 && m.c >= c1 && m.c <= c2)
            .map(m => ({ r: m.r - r1, c: m.c - c1, rowSpan: m.rowSpan, colSpan: m.colSpan }));
        return { r0: r1, c0: c1, rows: r2 - r1 + 1, cols: c2 - c1 + 1, cells: out, merges, planning: plan.length > 0, ax: plan.length ? this.planTrees(plan, win, r1, c1) : [] };
    },

    /**
     * Variables de una tabla guardada (las del diseñador, ver ADDIN/src/js/variablesStore.js):
     * [{ name, dim, attr, value, display }]. Para el futuro selector de variables del generador/visor.
     */
    async variables(project, id) {
        const row = await this.get(project.PROYECTO_ID, id);
        const def = JSON.parse(row.DEFINICION_JSON || "{}");
        let vars = {};
        try { vars = JSON.parse(((def.settings || {}).epm_variables) || "{}"); } catch (e) { vars = {}; }
        return Object.keys(vars).sort().map(name => Object.assign({ name }, vars[name]));
    },

    // ---------------------------------------------------------------------
    // KPIs (bloque "dracoKpi" y $$NOMBRE$$ en los textos)
    // ---------------------------------------------------------------------
    // Un KPI es una Tabla Draco con UNA medida y solo filtros. Al guardarlo, el diseñador guarda en la definición sus
    // piezas (def.kpi = { agg, field, from, joins, conds }, ver buildDracoKpiParts en el addin). Todos los KPIs de un
    // informe se calculan con UNA consulta (kpiSql):
    //   - se agrupan por tabla de hechos + joins: cada grupo lee su tabla de hechos UNA vez;
    //   - cada KPI es una columna de agregación condicional: SUM(IF(<sus filtros>, f.campo, NULL)) AS K_n;
    //   - el WHERE del grupo es el OR de los filtros de sus KPIs (solo se leen las filas que interesan);
    //   - los grupos (una fila cada uno) se unen con CROSS JOIN: el resultado es UNA fila con una columna por KPI.
    // Así 100 KPIs del mismo cubo cuestan una lectura, no 100 (UNION ALL de subconsultas leería la tabla 100 veces).
    _kpiCache: {},
    KPI_TTL: 0,          // sin caché: los KPIs se calculan al entrar y siempre que cambie su definición o sus filtros

    /** Sustituye $NOMBRE$ en un trozo de SQL con los valores de `vars` (escapando según el motor). Lanza si falta alguna. */
    resolveKpiVars(sqlPart, vars) {
        const bq = Provider.key() === "bigquery";
        const escIn = (v) => bq ? String(v).replace(/\\/g, "\\\\").replace(/'/g, "\\'") : String(v).replace(/'/g, "''");
        let out = "", inStr = false, i = 0;
        while (i < sqlPart.length) {
            const ch = sqlPart[i];
            if (ch === "'") {
                if (inStr && !bq && sqlPart[i + 1] === "'") { out += "''"; i += 2; continue; }
                inStr = !inStr; out += ch; i++; continue;
            }
            if (inStr && bq && ch === "\\") { out += sqlPart.substr(i, 2); i += 2; continue; }
            const m = ch === "$" ? /^\$([A-Za-z][A-Za-z0-9_]{0,39})\$/.exec(sqlPart.slice(i)) : null;
            if (m) {
                const k = m[1].toUpperCase();
                if (!Object.prototype.hasOwnProperty.call(vars, k)) throw new Error(`usa la variable $${k}$, que no existe`);
                const v = String(vars[k]);
                out += inStr ? escIn(v) : (/^-?\d+(\.\d+)?$/.test(v.trim()) ? v.trim() : "'" + escIn(v) + "'");
                i += m[0].length; continue;
            }
            out += ch; i++;
        }
        return out;
    },

    /**
     * SQL de todos los KPIs. items: [{ key, parts, conds (ya con las variables resueltas) }].
     * Devuelve { sql, groups: [{ sql, keys: [[col, key]] }] } (los grupos sueltos sirven para reintentar si falla).
     */
    kpiSql(items) {
        const iff = (cond, x) => !cond ? x : `IF(${cond}, ${x}, NULL)`;
        const AGG = { SUM: "SUM", AVG: "AVG", COUNT: "COUNT", MIN: "MIN", MAX: "MAX" };
        const byGroup = new Map();
        items.forEach((it, ix) => {
            // un KPI con agregación de excepción necesita su propia subconsulta (GROUP BY por sus dimensiones de referencia)
            const gk = it.exc ? "exc#" + ix : String(it.parts.from) + "\n" + String(it.parts.joins || "");
            if (!byGroup.has(gk)) byGroup.set(gk, []);
            byGroup.get(gk).push(it);
        });
        // joins de los filtros de la barra: se comparten en todo el grupo (LEFT JOIN 1:1 a dimensiones, no cambia el
        // resultado de los KPIs que no los usan) para seguir leyendo la tabla de hechos UNA vez
        const extraJoins = (lst) => { const m = new Map(); lst.forEach(it => (it.extraJoins || []).forEach(j => m.set(j, 1))); return Array.from(m.keys()); };
        let n = 0;
        const groups = Array.from(byGroup.values()).map(list => {
            const keys = [], cols = [], conds = [];
            let all = true;
            list.forEach(it => {
                const col = "K_" + (n++);
                const cond = it.conds.length ? it.conds.map(c => "(" + c + ")").join(" AND ") : null;
                if (cond) conds.push("(" + cond + ")"); else all = false;
                const x = iff(cond, it.parts.field);
                const agg = String(it.parts.agg || "SUM").toUpperCase();
                let e = agg === "COUNT_DISTINCT" ? `COUNT(DISTINCT ${x})` : (AGG[agg] ? `${AGG[agg]}(${x})` : `${it.parts.agg}(${x})`);
                const sc = Number(it.parts.scale);
                if (isFinite(sc) && sc > 1) e = "(" + e + ") / " + sc;      // factor de escala de la medida
                cols.push("    " + e + " AS " + col);
                keys.push([col, it.key]);
            });
            const first = list[0].parts;
            if (list[0].exc) {
                // AGREGACIÓN DE EXCEPCIÓN: 1) la medida se agrega (con su agregación normal) por las dimensiones de
                // referencia; 2) sobre esos valores se aplica la agregación de excepción (MIN, MAX, AVG...).
                const it = list[0], x = it.exc;
                const inner = cols[0].trim().replace(/ AS K_\d+$/, "");
                const cond = it.conds.length ? it.conds.map(c => "(" + c + ")").join(" AND ") : null;
                const joins = [(first.joins || "").trim()].concat(it.extraJoins || [], x.joins || []).filter(Boolean);
                const outer = x.agg === "COUNT" ? "COUNT(v)" : x.agg + "(v)";
                const sql = "SELECT\n    " + outer + " AS " + keys[0][0] + "\nFROM (\nSELECT\n    " + inner + " AS v\n" + first.from
                    + (joins.length ? "\n" + joins.join("\n") : "") + (cond ? "\nWHERE\n    " + cond : "")
                    + "\nGROUP BY " + x.cols.join(", ") + "\n) xg";
                return { sql, keys };
            }
            const where = (all && conds.length) ? "\nWHERE\n    " + Array.from(new Set(conds)).join("\n    OR ") : "";
            const ej = extraJoins(list);
            return { sql: "SELECT\n" + cols.join(",\n") + "\n" + first.from + "\n" + (first.joins || "").trim() + (ej.length ? "\n" + ej.join("\n") : "") + where, keys };
        });
        const sql = groups.length === 1 ? groups[0].sql
            : "SELECT * FROM\n" + groups.map((g, i) => "(\n" + g.sql + "\n) G" + i).join("\nCROSS JOIN\n");
        return { sql, groups };
    },

    /**
     * Valores de varios KPIs con una consulta (más una a la tabla de control para leer sus definiciones).
     * refs: ids de Tablas Draco que son KPI; variables: { NOMBRE: valor } de la página (opcional).
     * Devuelve { values: { ref: número|null }, errors: { ref: mensaje }, nombres: { ref: nombre } }.
     */
    /**
     * KPIs que viven DENTRO del informe (spec.dracoKpis): la herramienta los manda ya con sus piezas
     * ([{ id, parts, vars }], tomadas de SU copia del informe, nunca de la página). Una sola consulta.
     */
    /** Join y condición de un filtro de la barra sobre un KPI (alias fijo por dimensión: xf_<DIM>). */
    kpiFilterSql(f) {
        if (f.att.fact) { const c = this.kpiValueSql("f." + f.att.name, f.value, f.att.dataType); return c ? { join: null, cond: c } : null; }
        const db = f.fld.relProject || BQ.getGcpProject();
        const table = `\`${db}.${f.fld.relDataset}.${f.fld.relTable}\``;
        const key = (f.fld.attributes || []).find(a => a.isKey) || (f.fld.attributes || [])[0];
        const ok = (x) => /^[A-Za-z_][A-Za-z0-9_]*$/.test(String(x || ""));
        if (!key || !ok(f.fld.name) || !ok(key.name) || !ok(f.att.name)) return null;
        const alias = "xf_" + String(f.fld.name).replace(/[^A-Za-z0-9_]/g, "_");
        const numType = /INT|NUMERIC|FLOAT|DECIMAL|NUMBER|DOUBLE|BIGNUMERIC/i.test(f.att.dataType || "");
        const lit = (v) => (numType && /^-?\d+(\.\d+)?$/.test(String(v).trim())) ? String(v).trim() : "'" + this.resolveKpiVars("'$V$'", { V: String(v) }).slice(1, -1) + "'";
        const vals = Array.isArray(f.value) ? f.value : [f.value];
        const cond = vals.length === 1 ? `${alias}.${f.att.name} = ${lit(vals[0])}` : `${alias}.${f.att.name} IN (${vals.map(lit).join(", ")})`;
        return { join: `LEFT JOIN ${table} ${alias} ON f.${f.fld.name} = ${alias}.${key.name}`, cond };
    },

    /** columna = valor (o IN); null si el nombre no es válido. */
    kpiValueSql(col, value, type) {
        if (!/^[A-Za-z_][A-Za-z0-9_]*\.[A-Za-z_][A-Za-z0-9_]*$/.test(col)) return null;
        const num = /INT|NUMERIC|FLOAT|DECIMAL|NUMBER|DOUBLE/i.test(type || "");
        const lit = (v) => (num && /^-?\d+(\.\d+)?$/.test(String(v).trim())) ? String(v).trim() : "'" + this.resolveKpiVars("'$V$'", { V: String(v) }).slice(1, -1) + "'";
        const vals = (Array.isArray(value) ? value : [value]).map(lit);
        return vals.length === 1 ? `${col} = ${vals[0]}` : `${col} IN (${vals.join(", ")})`;
    },

    /**
     * Condiciones de un KPI cambiando la que tiene sobre un campo por otro valor. Trabaja con las piezas del KPI, así que
     * sirve aunque su modelo no sea un cubo del proyecto. null = el KPI no filtra por ese campo (va como filtro normal).
     */
    kpiOverride(parts, conds, f) {
        const D = String(f.dim || "").toUpperCase(), A = String(f.attr || "").toUpperCase();
        if (f.value === undefined || f.value === null || f.value === "") return null;
        const refsOf = (c) => (String(c).replace(/'(?:[^'\\]|\\.)*'/g, "''").match(/\b(?:f|d\d+)\.[A-Za-z_]\w*/gi) || []);
        let alias = null;
        const re = /JOIN\s+`[^`]+`\s+(\w+)\s+ON\s+f\.(\w+)\s*=\s*\1\.\w+/gi;
        for (let m; (m = re.exec(String(parts.joins || "")));) if (m[2].toUpperCase() === D) alias = m[1];
        if (f.over === "dim") {
            // campo equivalente en otro modelo: sustituye TODO lo que el KPI filtre por esa dimensión (p. ej. «Brasil» de su jerarquía)
            const col = alias ? alias + "." + f.attr : (D === A ? "f." + f.attr : null);
            if (!col) return null;
            const own = (c) => { const x = refsOf(c); return x.length > 0 && x.every(y => y.toUpperCase() === "F." + D || (alias && y.toUpperCase().indexOf(alias.toUpperCase() + ".") === 0)); };
            const same = conds.filter(own).find(c => refsOf(c).every(y => y.toUpperCase() === col.toUpperCase()));
            if (!alias && !conds.some(own)) return null;
            const sql = this.kpiValueSql(col, f.value, same && !/'/.test(same) ? "NUMERIC" : "STRING");
            return sql ? conds.filter(x => !own(x)).concat(sql) : null;
        }
        const mine = ((alias ? [alias + "." + A] : []).concat(D === A ? ["f." + A] : [])).map(x => x.toUpperCase());
        const refs = refsOf;
        const hit = (c) => { const r = refs(c); return r.length > 0 && r.every(x => mine.indexOf(x.toUpperCase()) >= 0); };
        const old = conds.filter(hit);
        if (!old.length) return null;
        const c = this.kpiValueSql(refs(old[0])[0], f.value, /'/.test(old[0]) ? "STRING" : "NUMERIC");
        return c ? conds.filter(x => !hit(x)).concat(c) : null;
    },

    KPI_EXC_AGGS: ["MIN", "MAX", "AVG", "SUM", "COUNT"],

    async kpisInline(project, kpis, variables, filtersByKpi) {
        const out = { values: {}, errors: {}, nombres: {} };
        const list = (kpis || []).filter(k => k && k.id);
        if (!list.length) return out;
        const ck = project.PROYECTO_ID + "|inline|" + JSON.stringify(list.map(k => [k.id, k.parts, k.vars, !!k.trend, k.trendBy || ""])) + "|" + JSON.stringify(variables || {}) + "|" + JSON.stringify(filtersByKpi || {});
        const hit = this._kpiCache[ck];
        if (hit && Date.now() - hit.at < this.KPI_TTL) return hit.res;
        const over = {};
        Object.keys(variables || {}).forEach(k => { const v = variables[k]; over[k.toUpperCase()] = (v && typeof v === "object") ? v.value : v; });
        const items = [];
        for (const k of list) {
            const parts = k.parts;
            if (!parts || !parts.from || !parts.field) { out.errors[k.id] = "Este KPI no está terminado: ábrelo en el diseñador y pulsa Guardar."; continue; }
            const vars = Object.assign({}, k.vars || {}, over);
            let conds;
            try { conds = (parts.conds || []).map(c => this.resolveKpiVars(c, vars)); }
            catch (e) { out.errors[k.id] = "El KPI " + e.message + "."; continue; }
            // filtros de la barra aplicados directamente a este KPI (validados contra el modelo de su cubo)
            const extraJoins = [];
            // los de un interruptor SUSTITUYEN la condición que el KPI ya tenga sobre ese campo (p. ej. su escenario fijo)
            const rest = [];
            let bad = null;
            for (const f0 of ((filtersByKpi || {})[k.id] || [])) {
                try {
                    const f = await this.filterFor(project, k.cubo, f0), r = f && f.over ? this.kpiOverride(parts, conds, f) : null;
                    if (r) { conds = r; continue; }
                    // con campo equivalente indicado para este modelo, o se aplica o se avisa (nunca un número sin filtrar)
                    if (f !== f0 && !(await this.validRuntimeFilters(project, k.cubo, [f])).length) { bad = `No se puede filtrar por ${f.dim}.${f.attr}: el KPI no tiene ese campo.`; break; }
                    rest.push(f);
                } catch (e) { bad = (e && e.message) || String(e); break; }
            }
            if (bad) { out.errors[k.id] = bad; continue; }
            const fl = await this.validRuntimeFilters(project, k.cubo, rest);
            fl.forEach(f => { const x = this.kpiFilterSql(f); if (x) { if (x.join) extraJoins.push(x.join); conds.push(x.cond); } });
            // Agregación de excepción: la pone el diseñador en las piezas del KPI (Opciones de campo de la medida)
            // como { agg, cols: [columnas de referencia], joins: [JOIN que faltan] }; sin ella, nada cambia.
            const pe = parts.exc;
            const exc = (pe && this.KPI_EXC_AGGS.indexOf(String(pe.agg || "").toUpperCase()) >= 0 && Array.isArray(pe.cols) && pe.cols.length)
                ? { agg: String(pe.agg).toUpperCase(), cols: pe.cols, joins: Array.isArray(pe.joins) ? pe.joins : [] } : null;
            items.push({ key: k.id, parts, conds, extraJoins, exc });
        }
        await this.runKpiItems(items, out);
        // TENDENCIA (minigráfico de la tarjeta): serie por periodo de los KPIs que la piden, con las mismas piezas que su
        // valor (tabla, joins, condiciones, agregación y escala) agrupadas por la columna de periodo de la tabla de hechos
        out.trends = {};
        const AGG = { SUM: 1, AVG: 1, COUNT: 1, MIN: 1, MAX: 1 };
        for (const k of list) {
            if (!k.trend) continue;
            const it = items.find(x => x.key === k.id);
            if (!it) continue;
            const col = String(k.trendBy || "PERIODO").trim().toUpperCase();
            if (!/^[A-Z][A-Z0-9_]*$/.test(col)) continue;
            const cond = it.conds.length ? it.conds.map(c => "(" + c + ")").join(" AND ") : null;
            const agg = String(it.parts.agg || "SUM").toUpperCase();
            let e = agg === "COUNT_DISTINCT" ? `COUNT(DISTINCT ${it.parts.field})` : `${AGG[agg] ? agg : "SUM"}(${it.parts.field})`;
            const sc = Number(it.parts.scale);
            if (isFinite(sc) && sc > 1) e = "(" + e + ") / " + sc;
            const joins = [String(it.parts.joins || "").trim()].concat(it.extraJoins || []).filter(Boolean);
            const sql = `SELECT CAST(f.${col} AS STRING) AS P, ${e} AS V\n${it.parts.from}` + (joins.length ? "\n" + joins.join("\n") : "")
                + (cond ? "\nWHERE " + cond : "") + "\nGROUP BY 1\nORDER BY 1";
            try {
                const rows = await Provider.runQuery(sql);
                out.trends[k.id] = rows.map(r => ({ p: String(r.P ?? r.p), v: Number(r.V ?? r.v) })).filter(x => isFinite(x.v)).slice(-24);
            } catch (e2) { /* sin tendencia: la tarjeta se ve igual, sin minigráfico */ }
        }
        this._kpiCache[ck] = { at: Date.now(), res: out };
        return out;
    },

    /** Ejecuta la consulta única de los KPIs y reparte los valores (si falla, grupo a grupo). */
    async runKpiItems(items, out) {
        if (!items.length) return;
        await Informes.guard();
        const { sql, groups } = this.kpiSql(items);
        const take = (row, keys) => keys.forEach(([col, key]) => {
            const v = row ? (row[col] ?? row[col.toLowerCase()]) : null;
            out.values[key] = (v === null || v === undefined || v === "") ? null : Number(v);
        });
        try {
            const res = await Provider.runQuery(sql);
            take(res[0], groups.flatMap(g => g.keys));
        } catch (err) {
            for (const g of groups) {
                try { const r = await Provider.runQuery(g.sql); take(r[0], g.keys); }
                catch (e2) { g.keys.forEach(([, key]) => { out.errors[key] = String(e2.message || e2); }); }
            }
        }
    },

    async kpis(project, refs, variables) {
        refs = Array.from(new Set((refs || []).filter(Boolean)));
        const out = { values: {}, errors: {}, nombres: {} };
        if (!refs.length) return out;
        const vkey = JSON.stringify(variables || {});
        const ck = project.PROYECTO_ID + "|" + refs.slice().sort().join(",") + "|" + vkey;
        const hit = this._kpiCache[ck];
        if (hit && Date.now() - hit.at < this.KPI_TTL) return hit.res;

        await Informes.guard();
        const rows = await Informes.q(`
            SELECT TABLA_DRACO_ID, NOMBRE, DEFINICION_JSON
            FROM ${this.t()}
            WHERE PROYECTO_ID = '${Provider.esc(project.PROYECTO_ID)}'
              AND TABLA_DRACO_ID IN (${refs.map(r => "'" + Provider.esc(r) + "'").join(", ")})`);
        const over = {};
        Object.keys(variables || {}).forEach(k => { const v = variables[k]; over[k.toUpperCase()] = (v && typeof v === "object") ? v.value : v; });
        const items = [];
        const found = new Set();
        rows.forEach(row => {
            const ref = row.TABLA_DRACO_ID; found.add(ref);
            out.nombres[ref] = row.NOMBRE;
            let def = {};
            try { def = JSON.parse(row.DEFINICION_JSON || "{}"); } catch (e) { def = {}; }
            const parts = def.kpi;
            if (!parts || !parts.from || !parts.field) { out.errors[ref] = "No es un KPI (guárdalo desde el diseñador de KPI)."; return; }
            const vars = {};
            try { const d = JSON.parse(((def.settings || {}).epm_variables) || "{}"); Object.keys(d).forEach(k => { vars[k.toUpperCase()] = d[k].value; }); } catch (e) { /* sin variables */ }
            Object.assign(vars, over);
            try { items.push({ key: ref, parts, conds: (parts.conds || []).map(c => this.resolveKpiVars(c, vars)) }); }
            catch (e) { out.errors[ref] = "El KPI " + e.message + "."; }
        });
        refs.forEach(r => { if (!found.has(r)) out.errors[r] = "Este KPI ya no existe."; });

        if (items.length) {
            const { sql, groups } = this.kpiSql(items);
            const take = (row, keys) => keys.forEach(([col, key]) => {
                const v = row ? (row[col] ?? row[col.toLowerCase()]) : null;
                out.values[key] = (v === null || v === undefined || v === "") ? null : Number(v);
            });
            try {
                const res = await Provider.runQuery(sql);
                take(res[0], groups.flatMap(g => g.keys));
            } catch (err) {
                // Un KPI roto no debe tumbar a los demás: se reintenta grupo a grupo.
                for (const g of groups) {
                    try { const r = await Provider.runQuery(g.sql); take(r[0], g.keys); }
                    catch (e2) { g.keys.forEach(([, key]) => { out.errors[key] = String(e2.message || e2); }); }
                }
            }
        }
        this._kpiCache[ck] = { at: Date.now(), res: out };
        return out;
    },

    // ---------------------------------------------------------------------
    // Selector de variable (bloque "dracoVar" del generador)
    // ---------------------------------------------------------------------
    _membersCache: {},

    async cubeByName(project, name) {
        const cube = (await this.cubes(project.PROYECTO_ID)).find(c => c.name === name);
        if (!cube) throw this.fail("NO_CUBE", `El cubo «${name}» ya no existe en este proyecto.`);
        return cube;
    },

    /** Atributos de una dimensión; si es una columna suelta de la tabla de hechos (sin tabla propia), ella misma. */
    attrsOf(f) {
        const l = (f && f.attributes) || [];
        return l.length ? l : [{ name: f.name, alias: f.alias || f.name, dataType: f.dataType || "STRING", isKey: true, enabled: true, fact: true }];
    },

    /** Campos (dimensión · atributo) de un cubo, con los nombres que usan las Tablas Draco (y sus variables). */
    async fields(project, cubeName) {
        const model = await this.resolveModel(project, await this.cubeByName(project, cubeName));
        const out = [];
        (model.fields || []).filter(f => f.type === "DIMENSION" && f.enabled !== false).forEach(f => {
            this.attrsOf(f).filter(a => a.enabled !== false).forEach(a => out.push({
                dim: f.name, attr: a.name, label: String(f.name).toLowerCase() + " · " + String(a.alias || a.name).toLowerCase()
            }));
        });
        return out.sort((a, b) => a.label.localeCompare(b.label));
    },

    /**
     * Atributo con el TEXTO de una dimensión, para los selectores que muestran id y texto. Por orden: el que dice el filtro,
     * el del modelo semántico, el marcado como descriptivo en la dimensión de Planning y, si la dimensión solo tiene la
     * clave y otro atributo, ese otro. null = no hay (se muestra el id).
     */
    async textAttrOf(project, f, attr, wanted) {
        const up = (s) => String(s || "").toUpperCase();
        const find = (n) => n && up(n) !== up(attr) ? (f.attributes || []).find(a => up(a.name) === up(n)) : null;
        if (wanted) {
            const w = find(wanted);
            if (!w) throw this.fail("NO_FIELD", `El atributo de texto «${wanted}» no está en la dimensión «${f.name}».`);
            return w.name;
        }
        const own = (f.attributes || []).find(a => up(a.name) === up(attr));
        if (!own || !(own.isKey || up(attr) === up(f.name))) return null;      // el texto describe la clave, no otro atributo
        const m = find(f.textAttribute);
        if (m) return m.name;
        try {
            const rows = await Provider.runQuery(`SELECT TABLA, CAMPOS_JSON FROM ${Provider.qualifyControl("DIMENSIONES")} WHERE PROYECTO_ID = '${Provider.esc(project.PROYECTO_ID)}'`);
            const last = (s) => up(s).replace(/`/g, "").split(".").pop();
            for (const r of rows.filter(x => last(x.TABLA) === last(f.relTable))) {
                const d = (JSON.parse(r.CAMPOS_JSON || "[]") || []).find(c => c && c.isDescription);
                const a = d && find(Provider.toIdentifier(d.name));
                if (a) return a.name;
            }
        } catch (e) { console.warn("DracoTables: no se pudo leer el atributo descriptivo de", f.name, e); }
        const rest = (f.attributes || []).filter(a => a !== own && a.enabled !== false);
        return rest.length === 1 ? rest[0].name : null;
    },

    /**
     * Valores distintos de un atributo (lista del desplegable). Caché de 10 minutos por cubo/campo.
     * Con text (true o { attr }) devuelve [{ v: id, t: texto }]; si no, la lista de ids.
     */
    async members(project, cubeName, dim, attr, text) {
        const wanted = (text && text.attr) || "";
        const k = [project.PROYECTO_ID, cubeName, dim, attr].join("|").toUpperCase() + (text ? "|T:" + wanted.toUpperCase() : "");
        const hit = this._membersCache[k];
        if (hit && Date.now() - hit.at < 600000) return hit.list;
        const model = await this.resolveModel(project, await this.cubeByName(project, cubeName));
        const f = (model.fields || []).find(x => x.type === "DIMENSION" && String(x.name).toUpperCase() === String(dim).toUpperCase());
        if (!f) throw this.fail("NO_FIELD", `La dimensión «${dim}» no está en el cubo «${cubeName}».`);
        const a = this.attrsOf(f).find(x => String(x.name).toUpperCase() === String(attr).toUpperCase());
        if (!a) throw this.fail("NO_FIELD", `El atributo «${attr}» no está en la dimensión «${dim}».`);
        const src = a.fact ? (model.fact || {}) : { project: f.relProject, dataset: f.relDataset, table: f.relTable };
        const table = `\`${src.project || BQ.getGcpProject()}.${src.dataset}.${src.table}\``;
        const col = /^[A-Za-z_][A-Za-z0-9_]*$/.test(a.name) ? a.name : null;
        if (!col) throw this.fail("BAD_INPUT", "Nombre de atributo no válido.");
        const tx = text ? await this.textAttrOf(project, f, a.name, wanted) : null;
        let list;
        if (tx && /^[A-Za-z_][A-Za-z0-9_]*$/.test(tx)) {
            const rows = await Provider.runQuery(`SELECT ${col} AS V, MAX(${tx}) AS T FROM ${table} WHERE ${col} IS NOT NULL GROUP BY 1 ORDER BY 1 LIMIT 5000`);
            list = rows.map(r => ({ v: String(r.V ?? r.v), t: String(r.T ?? r.t ?? "") }));
        } else {
            const rows = await Provider.runQuery(`SELECT DISTINCT ${col} AS V FROM ${table} WHERE ${col} IS NOT NULL ORDER BY 1 LIMIT 5000`);
            list = rows.map(r => String(r.V ?? r.v ?? Object.values(r)[0]));
            if (text) list = list.map(v => ({ v, t: "" }));
        }
        this._membersCache[k] = { at: Date.now(), list };
        return list;
    },

    /**
     * Árbol de una dimensión para el filtro «Jerarquía»: { leaf, hier, hiers, levels, rows: [[clave, texto, nivel1, ...]] }.
     * hier vacío = la primera jerarquía de la dimensión; si no tiene, sus atributos NIVEL_1, NIVEL_2...; si tampoco, la lista.
     */
    async tree(project, cubeName, dim, hier, text) {
        const wanted = (text && text.attr) || "";
        const k = "TREE|" + [project.PROYECTO_ID, cubeName, dim, hier || "", text ? "T:" + wanted : ""].join("|").toUpperCase();
        const hit = this._membersCache[k];
        if (hit && Date.now() - hit.at < 600000) return hit.list;
        const up = (s) => String(s || "").toUpperCase(), ok = (s) => /^[A-Za-z_][A-Za-z0-9_]*$/.test(String(s || ""));
        const model = await this.resolveModel(project, await this.cubeByName(project, cubeName));
        const f = (model.fields || []).find(x => x.type === "DIMENSION" && up(x.name) === up(dim));
        if (!f) throw this.fail("NO_FIELD", `La dimensión «${dim}» no está en el cubo «${cubeName}».`);
        const attrs = this.attrsOf(f), key = attrs.find(a => a.isKey) || attrs[0], hs = f.hierarchies || [];
        const h = hier ? hs.find(x => up(x.name) === up(hier)) : hs[0];
        if (hier && !h) throw this.fail("NO_FIELD", `La jerarquía «${hier}» no está en la dimensión «${dim}».`);
        let levels = h ? (h.levels || []).map(l => l.attribute)
            : attrs.map(a => a.name).filter(n => /^NIVEL_?\d+$/i.test(n)).sort((a, b) => a.replace(/\D/g, "") - b.replace(/\D/g, ""));
        levels = levels.filter(n => up(n) !== up(key.name) && ok(n));
        const src = key.fact ? (model.fact || {}) : { project: f.relProject, dataset: f.relDataset, table: f.relTable };
        if (!ok(key.name)) throw this.fail("BAD_INPUT", "Nombre de atributo no válido.");
        const tx = text ? await this.textAttrOf(project, f, key.name, wanted) : null;
        const sel = [`${key.name} AS K`, (ok(tx) ? `MAX(${tx})` : "CAST(NULL AS STRING)") + " AS T"].concat(levels.map((n, i) => `${n} AS L${i}`));
        const by = [key.name].concat(levels);
        const rows = await Provider.runQuery(`SELECT ${sel.join(", ")} FROM \`${src.project || BQ.getGcpProject()}.${src.dataset}.${src.table}\` WHERE ${key.name} IS NOT NULL GROUP BY ${by.join(", ")} ORDER BY ${levels.concat(key.name).join(", ")} LIMIT 20000`);
        const none = (h && h.emptyValue) || "-";
        const val = (r, c) => { const v = r[c] ?? r[c.toLowerCase()]; return v === null || v === undefined ? "" : String(v); };
        const list = {
            leaf: key.name, hier: h ? h.name : "", hiers: hs.map(x => x.name), levels,
            rows: rows.map(r => [val(r, "K"), val(r, "T")].concat(levels.map((n, i) => { const v = val(r, "L" + i); return v === none ? "" : v; })))
        };
        this._membersCache[k] = { at: Date.now(), list };
        return list;
    },

    /** Filtro de jerarquía: un nodo elegido se convierte en la lista de miembros que tiene debajo. */
    async treeFilter(project, cubeName, f) {
        const t = await this.tree(project, cubeName, f.dim, f.tree.hier || "", null);
        const up = (s) => String(s || "").toUpperCase();
        const out = { dim: f.dim, attr: t.leaf, rep: f.rep || null, over: f.over };
        if (up(f.attr) === up(t.leaf)) return Object.assign(out, { value: f.value });
        const i = t.levels.findIndex(n => up(n) === up(f.attr));
        const value = i < 0 ? [] : Array.from(new Set(t.rows.filter(r => r[i + 2] === String(f.value)).map(r => r[0])));
        if (!value.length) throw this.fail("NO_MEMBERS", `«${f.value}» no tiene ningún miembro en la jerarquía.`);      // nunca «sin filtrar»
        return Object.assign(out, { value });
    },

    /**
     * Variables que usan las tablas indicadas (las de un informe), agrupadas por nombre:
     * [{ name, dim, attr, value, display, tablas: [nombre], refs: [id] }]. Una tabla que ya no exista se ignora.
     */
    async varsFor(project, refs) {
        const by = {};
        for (const ref of Array.from(new Set(refs || [])).filter(Boolean)) {
            let row;
            try { row = await this.get(project.PROYECTO_ID, ref); } catch (e) { continue; }
            let vars = {};
            try { vars = JSON.parse(((JSON.parse(row.DEFINICION_JSON || "{}").settings || {}).epm_variables) || "{}"); } catch (e) { vars = {}; }
            // solo las que la tabla USA de verdad (su SQL lleva el marcador)
            const used = new Set(String(row.SQL_TEXT || "").match(/\$[A-Za-z][A-Za-z0-9_]*\$/g) || []);
            Object.keys(vars).forEach(name => {
                if (used.size && !used.has("$" + name + "$")) return;
                const v = vars[name];
                const g = by[name] || (by[name] = { name, dim: v.dim, attr: v.attr, value: v.value, display: v.display || v.value, tablas: [], refs: [] });
                g.tablas.push(row.NOMBRE); g.refs.push(ref);
            });
        }
        return Object.values(by).sort((a, b) => a.name.localeCompare(b.name));
    },

    /**
     * Ejecuta una tabla guardada con SU SQL (sin regenerarlo) y devuelve la foto de lo pintado.
     * opts.variables = { NOMBRE: valor | { value, display } } cambia el valor de las variables SOLO en esta
     * ejecución (el SQL guardado lleva los marcadores $NOMBRE$ y se sustituyen al ejecutar).
     */
    async run(project, id, force, opts) {
        try {
            return await this.runOnce(project, id, force, opts);
        } catch (err) {
            // Red de seguridad: el motor se desmontó mientras ejecutaba (p. ej. lo descartó otra petición). Se reintenta
            // una vez con un motor nuevo en vez de mostrar el error.
            if (/no tiene anfitri/i.test(String(err && err.message))) {
                console.warn("DracoTables: el motor se desmontó durante la ejecución; se reintenta con uno nuevo.");
                return await this.runOnce(project, id, "fresh", opts);
            }
            throw err;
        }
    },

    /**
     * Filtros de la barra que se aplican DIRECTAMENTE a una tabla/gráfico/KPI: [{dim, attr, value}] -> solo los que
     * existen en el modelo del cubo (el resto se ignora: ese objeto no tiene ese campo). Devuelve también el campo del
     * modelo (para construir joins de KPI).
     */
    /** Número tecleado ("1.234,5", "1234.5", "-3") -> número, o null si no lo es. */
    parsePlanNumber(v) {
        if (typeof v === "number") return isFinite(v) ? v : null;
        let t = String(v == null ? "" : v).trim().replace(/\s/g, "").replace(/\u2212/g, "-");
        if (!t) return null;
        const lc = t.lastIndexOf(","), ld = t.lastIndexOf(".");
        if (lc > ld) t = t.replace(/\./g, "").replace(",", ".");
        else if (lc >= 0 && ld > lc) t = t.replace(/,/g, "");
        else if (ld >= 0 && /^-?\d{1,3}(\.\d{3})+$/.test(t)) t = t.replace(/\./g, "");
        const n = Number(t);
        return isFinite(n) ? n : null;
    },

    /**
     * Avisa al motor de las celdas escritas. Por cada aviso, el add-in vuelve a leer los ejes del informe y repinta la hoja:
     * al repartir un total las hojas se alternan con sus padres y eran cientos de avisos. Se da uno solo con el rectángulo que
     * las cubre, y el comprobador de celdas planificables del add-in se limita, mientras dura, a las escritas de verdad.
     */
    async firePlanChanges(win, done) {
        const blocks = this.cellBlocks(done), orig = win.buildDracoPlanningMeasureCheckers;
        if (blocks.length < 2 || typeof orig !== "function") {
            for (const x of blocks) await win.__fireExcelEvent("onChanged", x.r1, x.c1, x.r2, x.c2);
            return;
        }
        const mine = new Set(done.map(x => x.r + "_" + x.c));
        const c1 = Math.min(...blocks.map(x => x.c1)), c2 = Math.max(...blocks.map(x => x.c2));
        const r1 = Math.min(...blocks.map(x => x.r1)), r2 = Math.max(...blocks.map(x => x.r2));
        const step = Math.max(1, Math.floor(20000 / (c2 - c1 + 1)));      // el add-in descarta los cambios de más de 20.000 celdas
        let checkers = null;                                              // los ejes no cambian entre un aviso y otro
        win.buildDracoPlanningMeasureCheckers = async function (context, ids) {
            const key = (ids || []).join(",");
            if (!checkers || checkers.key !== key) {
                const own = new Map();
                (await orig(context, ids)).forEach((check, id) => own.set(id, (r, c) => mine.has(r + "_" + c) && check(r, c)));
                checkers = { key, own };
            }
            return checkers.own;
        };
        try {
            for (let r = r1; r <= r2; r += step) {
                const e = Math.min(r2, r + step - 1);
                if (done.some(x => x.r >= r && x.r <= e)) await win.__fireExcelEvent("onChanged", r, c1, e, c2);
            }
        } finally { win.buildDracoPlanningMeasureCheckers = orig; }
    },

    /** Celdas sueltas [{ r, c }] -> rectángulos que las cubren exactamente (sin incluir ninguna otra). */
    cellBlocks(list) {
        const rows = new Map();
        list.forEach(x => { if (!rows.has(x.r)) rows.set(x.r, new Set()); rows.get(x.r).add(x.c); });
        const out = [], open = new Map();
        Array.from(rows.keys()).sort((a, b) => a - b).forEach(r => {
            const cs = Array.from(rows.get(r)).sort((a, b) => a - b);
            for (let i = 0; i < cs.length;) {
                let j = i; while (j + 1 < cs.length && cs[j + 1] === cs[j] + 1) j++;
                const k = cs[i] + "_" + cs[j], o = open.get(k);
                if (o && o.r2 === r - 1) o.r2 = r; else { const n = { r1: r, c1: cs[i], r2: r, c2: cs[j] }; out.push(n); open.set(k, n); }
                i = j + 1;
            }
        });
        return out;
    },

    /**
     * PLANIFICACIÓN (como el botón «Guardar planificación» del add-in): cells = [{ r, c, v }] en coordenadas de la
     * foto que ve la página. Se vuelve a pintar la tabla con los mismos parámetros (mismas posiciones), se comprueba
     * que cada celda es de verdad editable (rango de valores de un informe de planificación), se escriben los valores
     * y se dispara el mismo onChanged que en Excel (lo recoge handleDracoPlanningValueChanged del add-in). Después,
     * la misma secuencia que guardarPlanificacion: cambios reales, dimensiones obligatorias, MERGE y vaciar el
     * registro. Devuelve la tabla recién recalculada y { saved }.
     * Con id, rk y ck (informe y miembros de la fila y la columna) la celda se localiza por sus miembros y no por su
     * posición, y solo se admite si es de detalle: un total o un nodo se grabaría como un miembro que no existe.
     */
    // Aviso de «ya está grabado», antes de releer la tabla: la página lo espera (dt.planSaved) para pedir los KPIs a la vez
    // que la tabla y no después. tk = identificador del guardado, que pone la página en las dos peticiones.
    _planSaved: new Map(),
    planSavedOf(tk) {
        let d = this._planSaved.get(tk);
        if (!d) {
            d = {}; d.promise = new Promise(res => { d.resolve = res; });
            this._planSaved.set(tk, d);
            setTimeout(() => { d.resolve(false); this._planSaved.delete(tk); }, 180000);
        }
        return d;
    },

    async planSave(project, id, cells, opts, tk) {
        const log = this.planLog(cells);
        log.saved = (ok) => { if (tk) this.planSavedOf(String(tk)).resolve(ok); };
        try { return await this.planSaveSteps(project, id, cells, opts, log); }
        catch (err) { log.error = (err && err.message) || String(err); throw err; }
        finally { log.saved(false); log.end(); }      // si ya se avisó de que está grabado, esto no hace nada
    },

    /**
     * Registro de tiempos de un guardado, en la consola del navegador (F12): cuánto tarda cada paso y cada consulta a la
     * base de datos. El último queda en DracoTables.lastPlanLog. Las consultas se miden en Provider.runQuery, por donde
     * pasan todas; si a la vez se refresca otra parte del informe, sus consultas también salen.
     */
    planLog(cells) {
        const t0 = performance.now(), pasos = [], consultas = [], ms = (t) => Math.round(performance.now() - t);
        if (!this._traces) {
            this._traces = new Set();
            const traces = this._traces, orig = Provider.runQuery;
            Provider.runQuery = async function (sql) {
                if (!traces.size) return orig.apply(this, arguments);
                const t = performance.now(), on = Array.from(traces);
                let filas = "", error = "";
                try { const r = await orig.apply(this, arguments); filas = Array.isArray(r) ? r.length : ""; return r; }
                catch (e) { error = (e && e.message) || String(e); throw e; }
                finally { on.forEach(x => x(t, sql, filas, error)); }
            };
        }
        let paso = "";
        const trace = (t, sql, filas, error) => {
            const s = String(sql).replace(/\s+/g, " ").trim();
            const tipo = /^INSERT/i.test(s) ? "Grabar (INSERT)" : /^MERGE/i.test(s) ? "Grabar (MERGE)" : /REPORT_DATA/.test(s) ? "Consulta del informe" : /TABLAS_DRACO/i.test(s) ? "Leer definición de la tabla" : "Otra";
            consultas.push({ paso, tipo, "empieza (ms)": Math.round(t - t0), "tarda (ms)": ms(t), filas, error, sql: s.slice(0, 160) });
        };
        this._traces.add(trace);
        const log = {
            fecha: new Date().toISOString(), celdas: (cells || []).length, pasos, consultas, total: 0, error: "",
            step: async (name, fn) => {
                const t = performance.now(); paso = name;
                try { return await fn(); } finally { pasos.push({ paso: name, "tarda (ms)": ms(t) }); }
            },
            end: () => {
                this._traces.delete(trace); log.total = ms(t0); this.lastPlanLog = log;
                const db = consultas.reduce((s, x) => s + x["tarda (ms)"], 0);
                console.groupCollapsed(`[Draco] Guardar planificación: ${log.total} ms · ${log.celdas} celda(s) · ${consultas.length} consultas (${db} ms)${log.error ? " · ERROR: " + log.error : ""}`);
                console.table(pasos); console.table(consultas); console.groupEnd();
            }
        };
        return log;
    },

    /**
     * Al grabar, cada dimensión va con su CLAVE. Si la tabla enseña también la columna de texto («ID y texto»), el motor se
     * quedaba con la última columna de la dimensión y grababa el texto en lugar del código. Si solo se ve el texto, no se graba.
     */
    planWithoutTexts(win) {
        const orig = win.buildDracoPlanningReportContext;
        if (typeof orig !== "function" || orig.sinTextos) return;
        const up = (s) => String(s || "").trim().toUpperCase();
        win.buildDracoPlanningReportContext = async function (context, reportId) {
            const ctx = await orig.apply(this, arguments);
            const rep = win.ReportStore && win.ReportStore.getReport(reportId);
            const model = rep && win.SemanticModelStore && win.SemanticModelStore.getModel(rep.semanticModelName);
            const texts = {};
            ((model && model.fields) || []).filter(f => f.type === "DIMENSION").forEach(f => {
                const l = [f.textAttribute].concat(...(f.hierarchies || []).map(h => (h.levels || []).map(x => x.textAttribute)));
                texts[up(f.name)] = new Set(l.filter(Boolean).map(up));
            });
            const isText = (it) => !!texts[up(it.dim)] && texts[up(it.dim)].has(up(it.attr));
            const items = ctx.getCrossItemsForWriteback;
            ctx.getCrossItemsForWriteback = function () {
                const all = items.apply(this, arguments), out = all.filter(it => !isText(it));
                // Solo se ve el texto («Texto»): se graba con el código que lo acompaña en la misma fila de la consulta
                // (idAttr/idValue, ver dracoWithIdPartner en el motor), uno por dimensión y atributo.
                all.forEach(it => {
                    if (!isText(it) || !it.idAttr || it.idValue === undefined || it.idValue === null || it.idValue === "") return;
                    if (out.some(x => up(x.dim) === up(it.dim) && up(x.attr) === up(it.idAttr))) return;
                    out.push({ dim: it.dim, attr: it.idAttr, value: it.idValue });
                });
                const lost = all.find(it => isText(it) && !out.some(x => up(x.dim) === up(it.dim)));
                if (lost) throw new Error(`la tabla solo enseña el texto de ${lost.dim}; para planificar tiene que verse también su código (opción «ID y texto»)`);
                return out;
            };
            return ctx;
        };
        win.buildDracoPlanningReportContext.sinTextos = true;
    },

    async planSaveSteps(project, id, cells, opts, log) {
        if (!Array.isArray(cells) || !cells.length) throw this.fail("BAD_INPUT", "No hay cambios que guardar.");
        // Se graba la diferencia con lo último consultado. Lo que hay en el motor es lo que se está viendo, así que no se
        // vuelve a consultar, salvo que no valga: motor nuevo, otros filtros, o un guardado anterior que falló o se quedó
        // sin respuesta (eng.stale), donde no se sabe si llegó a grabarse y repetirlo lo sumaría dos veces.
        const k0 = this.key(project.PROYECTO_ID, id), sig = this.runSig(opts);
        let eng = null;
        for (let i = 0; i < 3; i++) {
            eng = this.engines.get(k0);
            if (eng) await eng.chain;
            if (eng && this.engines.get(k0) === eng && !eng.stale && eng.sig === sig) break;
            eng = null;
            await log.step("1. Releer la tabla antes de grabar", () => this.runOnce(project, id, undefined, opts));
            const e = this.engines.get(k0);
            if (e && !e.stale && e.sig === sig) { eng = e; break; }
        }
        if (!eng) throw this.fail("NO_ENGINE", "No se ha podido preparar la tabla para guardar. Inténtalo de nuevo.");
        // filtros de la barra («Filtrar directamente»): también al GUARDAR. El add-in recompone los filtros del informe al
        // validar (loadReportDefinition) y, sin ellos, grabaría los valores fijos de la tabla (p. ej. REAL viendo PPTO).
        const rf = eng.rf || [];
        const job = eng.chain.then(async () => {
            const win = eng.frame.contentWindow, g = this.snapshot(eng.host);
            win.__dracoRuntimeFilters = rf.length ? rf.map(f => ({ dim: f.dim, attr: f.attr, value: f.value, rep: f.rep })) : null;
            const ranges = this.planningRanges(eng.host);
            const editable = (r, c) => ranges.some(x => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2);
            const store = eng.host.state.cells;
            let written = false;
            try {
                const done = [];
                eng.stale = true;   // hasta la consulta final: si algo falla, el próximo guardado relee antes
                for (const x of cells) {
                    let r = g.r0 + Number(x.r), c = g.c0 + Number(x.c);
                    const tree = x.id === undefined ? null : (g.ax || []).find(a => a.id === String(x.id));
                    if (x.id !== undefined) {
                        const i = tree ? tree.rows.key.indexOf(x.rk) : -1, j = tree ? tree.cols.key.indexOf(x.ck) : -1;
                        if (i < 0 || j < 0) throw this.fail("MOVED", "La tabla ha cambiado desde que la abriste y alguna celda ya no está. Recárgala y vuelve a escribir los cambios.");
                        if (!tree.rows.leaf[i] || !tree.cols.leaf[j]) throw this.fail("NOT_LEAF", "Solo se pueden guardar celdas de detalle, no totales ni nodos de una jerarquía.");
                        r = g.r0 + tree.rows.at + i; c = g.c0 + tree.cols.at + j;
                    }
                    if (!editable(r, c)) throw this.fail("NOT_PLANNING", "Una de las celdas modificadas no se puede editar (no es de un informe de planificación).");
                    const v = this.parsePlanNumber(x.v);
                    if (v === null && String(x.v == null ? "" : x.v).trim() !== "") throw this.fail("BAD_VALUE", `«${x.v}» no es un número válido.`);
                    const k = `${r}_${c}`;
                    store[k] = Object.assign({}, store[k] || {}, { v: v === null ? "" : v });
                    written = true;
                    done.push({ r, c });
                }
                // «Planificar solo en» de la medida (opciones de campo): el motor no marcaría esas celdas y se quedarían sin
                // grabar sin decir nada; se avisa antes.
                if (typeof win.dracoPlanCellsBlocked === "function") {
                    const list = done.map(x => { const rg = ranges.find(g => x.r >= g.r1 && x.r <= g.r2 && x.c >= g.c1 && x.c <= g.c2);
                        return rg ? { reportId: rg.reportId, r: x.r, c: x.c } : null; }).filter(Boolean);
                    const b = list.length ? await win.dracoPlanCellsBlocked(list) : null;
                    if (b) throw this.fail("NOT_ALLOWED", `Esta medida solo se planifica en ${b.reason}: alguna de las celdas modificadas no cumple esa condición.`);
                }
                await log.step("2. Escribir las celdas en el motor", () => this.firePlanChanges(win, done));
                const validation = await log.step("3. Validar los cambios", async () => {
                    this.planWithoutTexts(win);
                    await win.filterDracoPlanningRealChanges();
                    return win.validateDracoPlanningMandatoryDimensions();
                });
                if (!validation.valid) {
                    const errors = (validation.errors || []).map(e => ({ report: e.reportName, cell: e.cell, missing: e.missingDims || [] }));
                    const err = this.fail("INVALID", "Faltan dimensiones obligatorias en " + errors.length + " celda(s): " +
                        errors.slice(0, 3).map(e => e.missing.join(", ")).join(" · ") + ".");
                    err.details = { errors };   // fail() solo lleva código y mensaje
                    throw err;
                }
                if (!validation.rows || !validation.rows.length) return { saved: 0 };
                const ins = await log.step("4. Grabar en la base de datos", () => win.executeDracoPlanningInserts(validation.rows, validation.dimNames));
                if (!ins || !ins.success) throw this.fail("SAVE_FAILED", "No se ha podido guardar: " + ((ins && ins.error) || "error desconocido"));
                return { saved: validation.rows.length };
            } finally {
                // el registro de celdas modificadas se vacía siempre: la página conserva lo tecleado y lo reenvía
                if (written) { try { await win.flushDracoPlanningModifiedCells(); } catch (e) { /* nada */ } }
                win.__dracoRuntimeFilters = null;
            }
        });
        eng.chain = job.catch(() => {});
        const out = await job;
        if (out.saved) log.saved(true);
        const fresh = await log.step("5. Volver a consultar la tabla", () => this.runOnce(project, id, undefined, opts));   // se ve ya lo guardado
        return Object.assign({}, fresh, out);
    },

    // ---------------------------------------------------------------------
    // TABLAS DRACO DEFINIDAS EN EL JSON (p. ej. por un agente de IA)
    //   spec.dracoNew = [{ key, name, description, cube, rows: [...], cols: [...], measures: [...],
    //                      measuresIn: "cols"|"rows", filters: { "DIM.ATTR": ["v1", ...] }, subtotals: true|false }]
    //   campo de un eje: "DIM.ATRIBUTO" o "DIM>Nombre de jerarquía" (despliegue +/-), o con opciones del campo
    //     (las del diseñador): { field: "DIM>Jerarquía", allMembers: true, leavesOnly: true, displayMode: "ID"|"TEXT"|"ID_TEXT", showTotals: true }
    //   filtros: "DIM.ATTR": ["v1", ...]  ·  "DIM.ATTR": { values: [...], exclude: [...] }
    //            "DIM>Jerarquía": { "ATTR": "valor" | [...] }  ·  "DIM>Jerarquía": { include: { "ATTR": ... }, exclude: { "ATTR": ... } }
    //   measuresIn: "filters" (una sola medida, en la zona de filtros, como en el diseñador)
    //   measureOptions: { "MEDIDA": { planificable, numberFormat, decimals, aggregation, planFilter: [{ dim, attr, values }] } }
    //   planning: true (informe de planificación) · dimensionsBehavior: { DIM: { required, mode } } (propiedades del informe)
    // Se valida TODO contra el modelo del cubo antes de crear nada; cada tabla se crea con el mismo motor y el
    // mismo guardado que el diseñador. Devuelve { key: { id, name } }.
    // ---------------------------------------------------------------------
    parseFieldRef(ref) {
        if (ref && typeof ref === "object") {
            if (ref.field) return this.parseFieldRef(String(ref.field));
            return { dim: ref.dim || ref.dimension, attr: ref.attr || ref.attribute, hier: ref.hierarchy || ref.hier };
        }
        const t = String(ref || "").trim();
        const h = t.indexOf(">");
        if (h > 0) return { dim: t.slice(0, h).trim(), hier: t.slice(h + 1).trim() };
        const d = t.indexOf(".");
        return d > 0 ? { dim: t.slice(0, d).trim(), attr: t.slice(d + 1).trim() } : { dim: t, attr: t };
    },

    /** Definición compacta -> campos de la definición del informe (o lista de errores). */
    compileNewDesign(model, d) {
        const errors = [];
        const up = (x) => String(x || "").toUpperCase();
        const dims = {}, meas = {};
        (model.fields || []).forEach(f => { if (f.type === "DIMENSION") dims[up(f.name)] = f; else if (f.type === "MEASURE") meas[up(f.name)] = f; });
        // atributo de una dimensión; las de la tabla de hechos sin atributos (p. ej. ESCENARIO_DEST) se usan como DIM.DIM (su columna)
        const attrOf = (dim, name) => {
            if (!dim) return null;
            const l = dim.attributes || [];
            return l.find(x => up(x.name) === up(name)) || (!l.length && up(name) === up(dim.name) ? { name: dim.name } : null);
        };
        const sub = d.subtotals === true || d.subtotals === "X";
        const fieldOptions = {};
        const OPT_KEYS = ["allMembers", "leavesOnly", "displayMode", "showTotals"];
        const fieldOpts = (ref, zone, dimName, name, isHier) => {
            if (!ref || typeof ref !== "object") return;
            const picked = {};
            OPT_KEYS.forEach(k => { if (ref[k] !== undefined) picked[k] = ref[k]; });
            if (!Object.keys(picked).length) return;
            if (picked.displayMode !== undefined && ["ID", "TEXT", "ID_TEXT"].indexOf(picked.displayMode) < 0) {
                errors.push(`«${d.name || d.key}»: displayMode de ${dimName}.${name} debe ser "ID", "TEXT" o "ID_TEXT".`);
            }
            if (picked.leavesOnly && !isHier) errors.push(`«${d.name || d.key}»: «Solo hojas» (leavesOnly) es para jerarquías; ${dimName}.${name} no lo es.`);
            // mismos valores por defecto que el diseñador al tocar las opciones de un campo
            fieldOptions[`${zone}|${dimName}|${name}`] = Object.assign({ showTotals: false, sortOrder: "none", expandToLevel: null, visibleLevels: null, displayMode: "ID" },
                fieldOptions[`${zone}|${dimName}|${name}`] || {}, picked);
        };
        const axis = (list, zone) => {
            const entries = [], items = [];
            (Array.isArray(list) ? list : []).forEach(ref => {
                const r = this.parseFieldRef(ref);
                const dim = dims[up(r.dim)];
                if (!dim) { errors.push(`«${d.name || d.key}»: la dimensión «${r.dim}» no existe en el cubo ${d.cube}.`); return; }
                if (r.hier) {
                    const h = (dim.hierarchies || []).find(x => up(x.name) === up(r.hier));
                    if (!h) { errors.push(`«${d.name || d.key}»: la dimensión ${dim.name} no tiene la jerarquía «${r.hier}».`); return; }
                    h.levels.forEach((l, i) => entries.push([dim.name, l.attribute, i + 1, h.name, "", ""]));
                    items.push({ dimension: dim.name, name: h.name, isHierarchy: true });
                    fieldOpts(ref, zone, dim.name, h.name, true);
                    return;
                }
                const a = attrOf(dim, r.attr);
                if (!a) { errors.push(`«${d.name || d.key}»: la dimensión ${dim.name} no tiene el atributo «${r.attr}».`); return; }
                entries.push([dim.name, a.name, 1, "", sub ? "X" : "", ""]);
                items.push({ dimension: dim.name, name: a.name, isHierarchy: false });
                if (sub) fieldOptions[`${zone}|${dim.name}|${a.name}`] = { showTotals: true };
                fieldOpts(ref, zone, dim.name, a.name, false);
            });
            return { entries, items };
        };
        const rows = axis(d.rows, "rows");
        // COLUMNAS ESTÁTICAS: "cols": { "static": [ {label, value: {"DIM.ATTR": "valor", ...}, measure?} | {label, formula, format?, icons?} ] }
        // Cada línea de valor es una columna fija (=EPM_VALUE por nivel) y cada línea de fórmula una columna calculada
        // (=EPM_FORMULA) que referencia otras por su nombre: "[Real 2025] - [Ppto 2025]". Igual que en el diseñador.
        const stc = d.cols && !Array.isArray(d.cols) && Array.isArray(d.cols.static) ? d.cols.static : null;
        const cols = stc ? { entries: [], items: [] } : axis(d.cols || d.columns, "columns");
        let stLines = null, stFields = [];
        if (stc) {
            const nm = (l) => String((l && l.label) || "").trim();
            const labels = {};
            stc.forEach((l, i) => {
                const lb = nm(l);
                if (!lb) { errors.push(`«${d.name || d.key}»: la columna ${i + 1} no tiene "label".`); return; }
                if (labels[up(lb)]) errors.push(`«${d.name || d.key}»: la columna «${lb}» está repetida.`);
                labels[up(lb)] = true;
            });
            stLines = [];
            stc.forEach((l, i) => {
                const lb = nm(l);
                if (l && l.formula) {
                    String(l.formula).replace(/\[([^\]]+)\]/g, (m0, ref) => { if (!labels[up(ref.trim())]) errors.push(`«${d.name || d.key}»: la fórmula de «${lb}» usa [${ref}], que no es ninguna columna.`); return m0; });
                    stLines.push({ type: "f", label: lb, formula: String(l.formula), format: l.format || "", icons: l.icons || "" });
                    return;
                }
                const vals = {}, keys = Object.keys((l && l.value) || {});
                if (!keys.length) { errors.push(`«${d.name || d.key}»: la columna «${lb}» necesita "value" o "formula".`); return; }
                keys.forEach(k => {
                    const r = this.parseFieldRef(k), dim = dims[up(r.dim)];
                    const a = attrOf(dim, r.attr);
                    if (!a) { errors.push(`«${d.name || d.key}»: en la columna «${lb}», «${k}» no es un campo del cubo.`); return; }
                    const fk = dim.name + "|" + a.name;
                    if (!stFields.some(f => f.key === fk)) stFields.push({ key: fk, dim: dim.name, attr: a.name });
                    vals[fk] = String(l.value[k]);
                });
                let ms = l.measure ? meas[up(l.measure)] : null;
                if (l.measure && !ms) errors.push(`«${d.name || d.key}»: la medida «${l.measure}» de «${lb}» no existe.`);
                stLines.push({ type: "v", label: lb, vals, measure: ms ? ms.name : null });
            });
            stLines.filter(x => x.type === "v").forEach(x => stFields.forEach(f => {
                if (!(f.key in x.vals)) errors.push(`«${d.name || d.key}»: la columna «${x.label}» no indica ${f.dim}.${f.attr} (todas las columnas de valor deben dar valor a los mismos campos).`);
            }));
            stFields.forEach(f => { cols.entries.push([f.dim, f.attr, 1, "", "", ""]); cols.items.push({ dimension: f.dim, name: f.attr, isHierarchy: false }); });
            if (!stLines.some(x => x.type === "v")) errors.push(`«${d.name || d.key}»: las columnas estáticas necesitan al menos una columna de valor.`);
        }
        const mEntries = [], mItems = [];
        (Array.isArray(d.measures) ? d.measures : []).forEach(m => {
            const f = meas[up(m)];
            if (!f) { errors.push(`«${d.name || d.key}»: la medida «${m}» no existe en el cubo ${d.cube}.`); return; }
            mEntries.push(["MEASURE", f.name, 1, "", "", ""]);
            mItems.push({ dimension: "MEASURE", name: f.name, isHierarchy: false });
        });
        if (!mEntries.length) errors.push(`«${d.name || d.key}»: indica al menos una medida.`);
        if (!d.kpiMode && !rows.entries.length && !cols.entries.length) errors.push(`«${d.name || d.key}»: pon al menos un campo en filas o en columnas.`);
        const filters = [];
        const listOf = (v) => (Array.isArray(v) ? v : (v === undefined || v === null ? [] : [v])).map(String).filter(x => x !== "");
        Object.keys(d.filters || {}).forEach(k => {
            const r = this.parseFieldRef(k);
            const dim = dims[up(r.dim)];
            const fv = d.filters[k];
            // filtro de JERARQUÍA (selector de miembros del diseñador): items { attribute, value } incluidos / excluidos
            if (r.hier) {
                const h = dim && (dim.hierarchies || []).find(x => up(x.name) === up(r.hier));
                if (!h) { errors.push(`«${d.name || d.key}»: el filtro «${k}» no es una jerarquía del cubo.`); return; }
                const plain = fv && typeof fv === "object" && !Array.isArray(fv) && fv.include === undefined && fv.exclude === undefined;
                const toItems = (obj) => {
                    const out = [];
                    Object.keys(obj || {}).forEach(attr => {
                        const a = (dim.attributes || []).find(x => up(x.name) === up(attr));
                        if (!a) { errors.push(`«${d.name || d.key}»: en el filtro «${k}», «${attr}» no es un atributo de ${dim.name}.`); return; }
                        listOf(obj[attr]).forEach(v => out.push({ attribute: a.name, value: v }));
                    });
                    return out;
                };
                if (!fv || typeof fv !== "object" || Array.isArray(fv)) { errors.push(`«${d.name || d.key}»: el filtro de jerarquía «${k}» debe ser { "ATRIBUTO": "valor" } o { include, exclude }.`); return; }
                const items = toItems(plain ? fv : fv.include), excludeItems = plain ? [] : toItems(fv.exclude);
                if (!items.length && !excludeItems.length) return;
                filters.push({ dimension: dim.name, name: h.name, isHierarchy: true, realAttribute: "", value: JSON.stringify({ mode: "list", items, excludeItems }) });
                return;
            }
            const a = attrOf(dim, r.attr);
            if (!a) { errors.push(`«${d.name || d.key}»: el filtro «${k}» no es un campo del cubo.`); return; }
            // { values, exclude }: incluir y/o excluir valores (como el diálogo de filtro del diseñador)
            if (fv && typeof fv === "object" && !Array.isArray(fv)) {
                const values = listOf(fv.values), excludeValues = listOf(fv.exclude);
                if (!values.length && !excludeValues.length) return;
                filters.push({ dimension: dim.name, name: a.name, isHierarchy: false, realAttribute: a.name,
                    value: JSON.stringify({ mode: "list", attribute: a.name, values, ranges: [], excludeValues, excludeRanges: [] }) });
                return;
            }
            const vals = listOf(fv);
            if (!vals.length) return;
            filters.push({ dimension: dim.name, name: a.name, isHierarchy: false, realAttribute: a.name, value: JSON.stringify({ mode: "list", values: vals }) });
        });
        const inRows = d.measuresIn === "rows", inFilters = d.measuresIn === "filters";
        if (inFilters) {
            // como en el diseñador: UNA medida en la zona de filtros (no ocupa fila ni columna)
            if (mItems.length !== 1) errors.push(`«${d.name || d.key}»: con "measuresIn": "filters" va una sola medida.`);
            else filters.push({ dimension: "MEASURE", name: mItems[0].name, isHierarchy: false, realAttribute: mItems[0].name, value: "" });
        }
        const mZone = inFilters ? "filters" : (inRows ? "rows" : "columns");
        const MOPT_KEYS = ["planificable", "numberFormat", "decimals", "aggregation", "planFilter"];
        Object.keys(d.measureOptions || {}).forEach(mn => {
            const f = meas[up(mn)];
            if (!f || !mItems.some(x => x.name === f.name)) { errors.push(`«${d.name || d.key}»: measureOptions «${mn}» no es una medida de la tabla.`); return; }
            const picked = {};
            MOPT_KEYS.forEach(k => { if (d.measureOptions[mn] && d.measureOptions[mn][k] !== undefined) picked[k] = d.measureOptions[mn][k]; });
            fieldOptions[`${mZone}|MEASURE|${f.name}`] = Object.assign({ numberFormat: "number", decimals: 2, aggregation: "", planificable: false,
                dimensionsBehaviorCustom: false, dimensionsBehavior: {} }, picked);
        });
        const mE = inFilters ? [] : mEntries, mI = inFilters ? [] : mItems;
        const er = inRows ? rows.entries.concat(mE) : rows.entries, ec = inRows ? cols.entries : cols.entries.concat(mE);
        const ir = inRows ? rows.items.concat(mI) : rows.items, ic = inRows ? cols.items : cols.items.concat(mI);
        // celdas de inicio: cabeceras de columna desde la fila 2; las filas empiezan debajo (rangos como el diseñador)
        const colL = (n) => { let t = ""; for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) t = String.fromCharCode(65 + (x - 1) % 26) + t; return t; };
        // columnas de cabecera de fila: una por campo (una jerarquía ocupa UNA columna, con sangría por nivel);
        // filas de cabecera de columna: una por nivel de las columnas (cada nivel de una jerarquía es una fila)
        const nr = Math.max(1, ir.length), nc = Math.max(1, ec.length);
        const firstDataRow = 2 + nc, firstValueCol = 2 + nr;
        // celdas del eje estático (hoja principal; claves "fila_columna" desde 0): cabeceras desde la fila 2
        const cells = {};
        if (stLines && !errors.length) {
            const q = (x) => '"' + String(x == null ? "" : x).replace(/"/g, '""') + '"';
            const colOf = {}; stLines.forEach((x, i) => { colOf[up(x.label)] = firstValueCol + i; });
            const defMeasure = mEntries.length ? mEntries[0][1] : "";
            stLines.forEach((x, i) => {
                const col = firstValueCol + i;
                if (x.type === "f") {
                    const expr = x.formula.replace(/\[([^\]]+)\]/g, (m0, ref) => colL(colOf[up(ref.trim())]) + "2");
                    cells[`1_${col - 1}`] = { f: `=EPM_FORMULA(${q(x.label)},${expr},${q(x.format)},${q(x.icons)})`, v: x.label };
                    return;
                }
                // texto visible (4.º argumento de EPM_VALUE): el nombre de la columna arriba; el resto de niveles, en blanco
                stFields.forEach((f, k) => { const disp = k === 0 ? x.label : ""; cells[`${1 + k}_${col - 1}`] = { f: `=EPM_VALUE(${q(f.dim)},${q(f.attr)},${q(x.vals[f.key])},${q(disp)})`, v: disp }; });
                const m = x.measure || defMeasure;
                cells[`${1 + stFields.length}_${col - 1}`] = { f: `=EPM_VALUE("MEASURE",${q(m)},"","")`, v: "" };
            });
        }
        // propiedades del informe: planificación y comportamiento de las dimensiones (pestaña de propiedades del diseñador)
        let props = null;
        if (d.planning !== undefined || d.dimensionsBehavior !== undefined) {
            props = {};
            if (d.planning !== undefined) props.planningReport = !!d.planning;
            if (d.dimensionsBehavior !== undefined) {
                const db = {};
                if (!d.dimensionsBehavior || typeof d.dimensionsBehavior !== "object") errors.push(`«${d.name || d.key}»: "dimensionsBehavior" debe ser un objeto.`);
                else Object.keys(d.dimensionsBehavior).forEach(k => {
                    const dim = dims[up(k)];
                    if (!dim) { errors.push(`«${d.name || d.key}»: dimensionsBehavior «${k}» no es una dimensión del cubo.`); return; }
                    db[dim.name] = Object.assign({ required: false, mode: "null" }, d.dimensionsBehavior[k] || {});
                });
                props.dimensionsBehavior = db;
            }
        }
        return {
            errors, cells, props,
            design: {
                filters, rows: ir, columns: ic, expandedRows: er, expandedCols: ec, rowsStatic: false, colsStatic: !!stLines,
                fieldOptions, resultSheetName: "Hoja1",
                rrAddress: `B${firstDataRow}:${colL(1 + nr)}${firstDataRow}`,
                rcAddress: `${colL(firstValueCol)}2:${colL(firstValueCol)}${1 + nc}`
            }
        };
    },

    /** validateOnly: solo comprueba todas las definiciones (para luego crearlas de una en una, mostrando el avance). */
    /**
     * EXPORTAR / IMPORTAR con el informe (.draco): "dracoTables" = [{ id, name, description, cube, definition }].
     * La definición va completa, tal como se guarda, salvo el modelo semántico; los ajustes que se guardan como texto JSON
     * (epm_reports, epm_variables...) van como objetos para poder leerlos y modificarlos.
     */
    tableToSpec(row) {
        const def = JSON.parse(row.DEFINICION_JSON || "{}"), settings = {};
        Object.keys(def.settings || {}).forEach(k => {
            if (k === "epm_semanticModels") return;
            const v = def.settings[k];
            let o = null;
            if (typeof v === "string" && /^\s*[[{]/.test(v)) { try { o = JSON.parse(v); } catch (e) { o = null; } }
            settings[k] = o || v;
        });
        return { id: String(row.TABLA_DRACO_ID), name: row.NOMBRE || "", description: row.DESCRIPCION || "", cube: row.CUBO || "", definition: Object.assign({}, def, { settings }) };
    },

    /** Tablas Draco que usa una página, para llevarlas en el fichero exportado. */
    async exportSpecs(project, spec) {
        const out = [];
        for (const id of this.refsOf(spec)) {
            try { out.push(this.tableToSpec(await this.get(project.PROYECTO_ID, id))); }
            catch (e) { if (e.code !== "NOT_FOUND") throw e; }      // ya no existe: la página tampoco la pinta
        }
        return out;
    },

    /**
     * Al importar: compara cada tabla del fichero con la guardada. Igual -> no se toca. Distinta -> se reemplaza en el
     * momento, con el MISMO identificador (lo que ya la usa sigue funcionando). Si no existe en este proyecto, o es de otro
     * informe (scope = dueños de este) y ha cambiado -> se crea una nueva. Primero se comprueban todas; con validateOnly, solo eso.
     * Devuelve { map: { id del fichero: id nuevo }, replaced: [nombres], created: [nombres] }.
     */
    async syncFromSpec(project, list, scope, owner, validateOnly) {
        const canon = (v) => Array.isArray(v) ? v.map(canon) : (v && typeof v === "object") ? Object.keys(v).sort().reduce((o, k) => { if (v[k] !== undefined) o[k] = canon(v[k]); return o; }, {}) : v;
        const same = (a, b) => JSON.stringify(canon(a)) === JSON.stringify(canon(b));
        const out = { map: {}, replaced: [], created: [] }, jobs = [];
        for (const x of (Array.isArray(list) ? list : [])) {
            const name = (x && (x.name || x.id)) || "tabla";
            if (!x || !x.id || !x.definition || !x.definition.settings || !x.definition.settings.epm_reports) throw this.fail("INVALID", `La definición de «${name}» no está completa en el fichero.`);
            let row = null;
            try { row = await this.get(project.PROYECTO_ID, x.id); } catch (e) { if (e.code !== "NOT_FOUND") throw e; }
            if (row) {
                const cur = this.tableToSpec(row);
                if (same([cur.name, cur.description, cur.cube, cur.definition], [x.name || "", x.description || "", x.cube || "", x.definition])) continue;
            }
            const mine = row && (!row.INFORME_ID || (scope || []).indexOf(row.INFORME_ID) >= 0);
            jobs.push({ x, name, row, replace: !!mine, built: await this.buildFromSpec(project, x, row) });
        }
        if (validateOnly) return { count: jobs.length };
        for (const j of jobs) {
            const res = await this.save({
                id: j.replace ? j.x.id : null, projectId: project.PROYECTO_ID, nombre: j.x.name || "", descripcion: j.x.description || "", cubo: j.built.cube,
                definition: j.built.definition, sql: j.built.sql, modeloFecha: j.built.modeloFecha, owner: owner || null, autoName: j.name
            });
            if (j.replace) out.replaced.push(res.nombre); else { out.map[j.x.id] = res.id; out.created.push(res.nombre); }
        }
        if (jobs.length) this._kpiCache = {};      // los valores de KPI en caché ya no valen
        return out;
    },

    /** Monta en un motor aparte la tabla que describe el fichero y genera su SQL. No guarda nada: si algo no existe en el cubo, falla aquí. */
    async buildFromSpec(project, x, row) {
        const def = JSON.parse(JSON.stringify(x.definition)), reports = def.settings.epm_reports;
        const old = row ? JSON.parse(row.DEFINICION_JSON || "{}") : {};
        let models = {}, fecha = row ? row.MODELO_FECHA : "";
        try { models = JSON.parse((old.settings || {}).epm_semanticModels || "{}"); } catch (e) { models = {}; }
        const keep = {};
        for (const id of Object.keys(reports)) {
            const mn = reports[id].semanticModelName || x.cube || "";
            if (!models[mn]) {
                const cube = await this.cubeByName(project, mn);
                models[mn] = await this.resolveModel(project, cube);
                if (mn === (x.cube || def.cubo)) fecha = cube.fecha || "";
            }
            keep[mn] = models[mn];
            this.checkSpecFields(x.name || x.id, reports[id].design || {}, models[mn]);
        }
        Object.keys(def.settings).forEach(k => { const v = def.settings[k]; if (v && typeof v === "object") def.settings[k] = JSON.stringify(v); });
        def.settings.epm_semanticModels = JSON.stringify(keep);
        const eng = this.createEngine(this.stateFromDefinition(def));
        try {
            await eng.ready;
            const win = eng.frame.contentWindow;
            await win.Office.onReady();
            const gen = await win.DracoEngineApi.generateSql(Number(def.reportId));
            if (!gen || !gen.sql) throw this.fail("NO_SQL", `«${x.name || x.id}»: no se ha podido generar su consulta.`);
            const definition = await this.exportDefinition(win, eng.host);
            if (def.kpi) definition.kpi = await win.DracoEngineApi.kpiParts();
            return { definition, sql: gen.sql, cube: definition.cubo, modeloFecha: fecha };
        } finally {
            try { eng.frame.remove(); } catch (e) { /* nada */ }
        }
    },

    /**
     * Al abrir una tabla en el diseñador: su definición guarda una copia del modelo. Se cambia por el modelo actual del cubo,
     * para que salga lo que se haya añadido a sus dimensiones. Si no se puede leer, o le falta algo que la tabla usa, se queda la copia.
     */
    async refreshModels(project, cubes, def) {
        const s = def && def.settings;
        if (!s || !s.epm_semanticModels) return;
        let models, reports;
        try { models = JSON.parse(s.epm_semanticModels); reports = JSON.parse(s.epm_reports || "{}"); } catch (e) { return; }
        for (const name of Object.keys(models)) {
            const cube = (cubes || []).find(c => c.name === name);
            if (!cube) continue;
            try {
                const m = await this.resolveModel(project, cube, true);       // recién leído: lo cambiado en dimensiones y jerarquías
                Object.values(reports).filter(r => (r.semanticModelName || name) === name).forEach(r => this.checkSpecFields(r.name || name, r.design || {}, m));
                models[name] = m;
            } catch (e) { console.warn(`DracoTables: la tabla sigue con su copia del modelo «${name}»:`, e.message); }
        }
        s.epm_semanticModels = JSON.stringify(models);
    },

    /** Campos, jerarquías y medidas del diseño que no existen en el modelo (para decirlo antes de tocar nada). */
    checkSpecFields(name, design, model) {
        const up = (s) => String(s || "").toUpperCase(), bad = [];
        const find = (type, n) => (model.fields || []).find(f => f.type === type && up(f.name) === up(n));
        [].concat(design.rows || [], design.columns || [], design.filters || []).forEach(i => {
            if (up(i.dimension) === "MEASURE") { if (!find("MEASURE", i.name)) bad.push(i.name); return; }
            const d = find("DIMENSION", i.dimension);
            if (!d || !((i.isHierarchy ? d.hierarchies : d.attributes) || []).some(a => up(a.name) === up(i.name))) bad.push(`${i.dimension}.${i.name}`);
        });
        if (bad.length) throw this.fail("INVALID", `«${name}»: no existe en el cubo ${Array.from(new Set(bad)).join(", ")}.`);
    },

    async createFromSpec(project, defs, owner, validateOnly) {
        if (!Array.isArray(defs) || !defs.length) return {};
        const cubes = await this.cubes(project.PROYECTO_ID);
        const keys = {}, errors = [], prepared = [];
        for (const d of defs) {
            if (!d || !d.key) { errors.push("Una tabla nueva no tiene «key»."); continue; }
            if (keys[d.key]) { errors.push(`La clave «${d.key}» está repetida.`); continue; }
            keys[d.key] = 1;
            const cube = cubes.find(c => c.name.toUpperCase() === String(d.cube || "").toUpperCase());
            if (!cube) { errors.push(`«${d.name || d.key}»: el cubo «${d.cube}» no existe en este proyecto (hay: ${cubes.map(c => c.name).join(", ") || "ninguno"}).`); continue; }
            const model = await this.resolveModel(project, cube);
            const comp = this.compileNewDesign(model, Object.assign({}, d, { cube: cube.name }));
            if (comp.errors.length) { errors.push(...comp.errors); continue; }
            prepared.push({ d, cube, model, design: comp.design, cells: comp.cells, props: comp.props });
        }
        if (errors.length) {
            const err = this.fail("INVALID", "No se ha creado ninguna tabla. " + errors.slice(0, 6).join(" ") + (errors.length > 6 ? ` (y ${errors.length - 6} más)` : ""));
            err.details = { errors };
            throw err;
        }
        if (validateOnly) return { ok: true, count: prepared.length };
        const out = {};
        for (const p of prepared) out[p.d.key] = await this.createOneFromDesign(project, Object.assign(p, { owner }));
        return out;
    },

    /** Motor temporal con el modelo del cubo y UN informe con ese diseño: fn(win, eng, rep). Se descarta al terminar. */
    async withDesignEngine(p, fn) {
        const eng = this.createEngine(this.stateFromDefinition({}));
        try {
            await eng.ready;
            const win = eng.frame.contentWindow;
            await win.Office.onReady();
            await win.SemanticModelStore.saveModel(p.cube.name, p.model);
            if (win.SemanticModelStore.setActiveModelName) await win.SemanticModelStore.setActiveModelName(p.cube.name);
            const rep = await win.ReportStore.createReport(p.cube.name, "Hoja1");
            await win.ReportStore.updateDesignFields(rep.id, p.design);
            // eje estático: sus celdas =EPM_VALUE / =EPM_FORMULA en la hoja, como si se hubieran escrito en el diseñador
            if (p.cells && Object.keys(p.cells).length) {
                const store = eng.host.state.cells || (eng.host.state.cells = {});
                Object.keys(p.cells).forEach(k => { store[k] = Object.assign({}, store[k] || {}, p.cells[k]); });
            }
            if (win.ReportStore.renameReport) await win.ReportStore.renameReport(rep.id, p.d.name || p.d.label || p.d.key);
            if (p.props && win.ReportStore.saveReportProperties) await win.ReportStore.saveReportProperties(rep.id, p.props);
            return await fn(win, eng, rep);
        } finally {
            try { eng.frame.remove(); } catch (e) { /* nada */ }
        }
    },

    /**
     * KPIs definidos en el JSON (spec.dracoKpisNew): { key, name, label, cube, measure, filters: { "DIM.ATTR": [...] } }.
     * Se validan contra el modelo y se calculan sus piezas con el motor (lo mismo que el diseñador en modo KPI).
     * No se guarda nada: la página los lleva en línea (dracoKpis con cubo, def y parts). Devuelve { key: { cubo, def, parts } }.
     */
    async kpisFromSpec(project, kpis, validateOnly) {
        if (!Array.isArray(kpis) || !kpis.length) return {};
        const cubes = await this.cubes(project.PROYECTO_ID);
        const errors = [], prepared = [], keys = {};
        for (const k of kpis) {
            const label = (k && (k.label || k.name || k.key)) || "KPI";
            if (!k || !k.key) { errors.push("Un KPI nuevo no tiene «key»."); continue; }
            if (keys[k.key]) { errors.push(`La clave de KPI «${k.key}» está repetida.`); continue; }
            keys[k.key] = 1;
            const cube = cubes.find(c => c.name.toUpperCase() === String(k.cube || "").toUpperCase());
            if (!cube) { errors.push(`KPI «${label}»: el cubo «${k.cube}» no existe en este proyecto.`); continue; }
            const model = await this.resolveModel(project, cube);
            // mismo compilador que las tablas: la medida y los filtros; sin filas ni columnas
            const comp = this.compileNewDesign(model, { key: k.key, name: "KPI " + label, cube: cube.name, kpiMode: true, measures: [k.measure], filters: k.filters || {} });
            if (comp.errors.length) { errors.push(...comp.errors); continue; }
            const d = comp.design;
            const measure = d.expandedCols.find(e => e[0] === "MEASURE")[1];
            const design = Object.assign({}, d, {
                rows: [], columns: [], expandedRows: [], expandedCols: [], fieldOptions: {},
                filters: [{ dimension: "MEASURE", name: measure, isHierarchy: false, realAttribute: measure, value: "" }].concat(d.filters)
            });
            prepared.push({ d: Object.assign({}, k, { name: label }), cube, model, design });
        }
        if (errors.length) {
            const err = this.fail("INVALID", "No se ha preparado ningún KPI. " + errors.slice(0, 6).join(" ") + (errors.length > 6 ? ` (y ${errors.length - 6} más)` : ""));
            err.details = { errors };
            throw err;
        }
        if (validateOnly) return { ok: true, count: prepared.length };
        const out = {};
        for (const p of prepared) {
            out[p.d.key] = await this.withDesignEngine(p, async (win, eng) => {
                const parts = await win.DracoEngineApi.kpiParts();
                if (!parts) throw this.fail("NO_KPI", `KPI «${p.d.name}»: no se han podido calcular sus piezas.`);
                const def = await this.exportDefinition(win, eng.host);
                return { cubo: p.cube.name, def, parts };
            });
        }
        return out;
    },

    async createOneFromDesign(project, p) {
        return this.withDesignEngine(p, async (win, eng, rep) => {
            const gen = await win.DracoEngineApi.generateSql(rep.id);
            if (!gen || !gen.sql) throw this.fail("NO_SQL", `«${p.d.name || p.d.key}»: no se ha podido generar su consulta.`);
            const definition = await this.exportDefinition(win, eng.host);
            const res = await this.save({
                id: null, projectId: project.PROYECTO_ID, nombre: p.d.name || p.d.key, descripcion: p.d.description || "Creada desde el JSON del cuadro de mando",
                cubo: p.cube.name, definition, sql: gen.sql, modeloFecha: p.cube.fecha || "", owner: p.owner || null, autoName: p.d.name || p.d.key
            });
            return { id: res.id, name: res.nombre };
        });
    },

    /** Informes de una Tabla Draco: el principal y, si los tiene, sus vinculados ({ id, name, main, axis }). */
    async reportsOf(project, ref) {
        if (!ref) return [];
        let def = null;
        try { def = JSON.parse((await this.get(project.PROYECTO_ID, ref)).DEFINICION_JSON || "{}"); } catch (e) { def = null; }
        if (!def || !def.settings) return [];
        const reports = JSON.parse(def.settings.epm_reports || "{}");
        const ids = [String(def.reportId), ...((def.linked || []).map(String))];
        return ids.filter(id => reports[id]).map((id, i) => {
            const l = reports[id].design && reports[id].design.link;
            return { id, name: reports[id].name || ("Informe " + id), main: i === 0, axis: l ? (l.axis === "cols" ? "cols" : "rows") : null };
        });
    },

    // eng (opcional): motor en el que se guarda el modelo, para leerlo una sola vez
    async validRuntimeFilters(project, cubeName, filters, eng) {
        // f.value: un valor o una lista (filtro de varios valores); f.rep: solo un informe de un grupo vinculado
        const vals = (f) => (Array.isArray(f.value) ? f.value : [f.value]).filter(v => v !== undefined && v !== null && String(v) !== "").map(String);
        const list = (filters || []).filter(f => f && f.dim && f.attr && f.value !== undefined && f.value !== null && vals(f).length);
        if (!list.length || !cubeName) return [];
        let model = eng && eng.model;
        if (!model) {
            try { model = await this.resolveModel(project, await this.cubeByName(project, cubeName)); } catch (e) { return []; }
            if (eng) eng.model = model;
        }
        const out = [];
        const plain = [];
        for (const f0 of list) { const f = await this.filterFor(project, cubeName, f0); plain.push(f.tree ? await this.treeFilter(project, cubeName, f) : f); }
        plain.forEach(f => {
            const fld = (model.fields || []).find(x => x.type === "DIMENSION" && String(x.name).toUpperCase() === String(f.dim).toUpperCase());
            const att = fld && this.attrsOf(fld).find(a => String(a.name).toUpperCase() === String(f.attr).toUpperCase());
            if (fld && att) {
                const v = vals(f);
                out.push({ dim: fld.name, attr: att.name, value: Array.isArray(f.value) ? v : v[0], rep: f.rep || null, fld, att });
            }
        });
        return out;
    },

    /** Con qué variables, filtros y campos del eje se ha ejecutado (para saber si lo que hay en el motor es lo que se ve). */
    /**
     * Filtro de la barra tal como se aplica a un modelo: si el filtro trae un campo equivalente para él (f.alts: [{ cube, dim,
     * attr, pick }]), con ese campo. pick "last": de varios valores solo el mayor (periodos con importes acumulados).
     */
    async filterFor(project, cubeName, f) {
        const up = (s) => String(s || "").toUpperCase();
        const m = f && cubeName && (f.alts || []).find(x => x && x.dim && x.attr && up(x.cube) === up(cubeName));
        if (!m) return f;
        let value = f.tree ? (await this.treeFilter(project, f.cube, f)).value : f.value;      // un nodo: sus miembros, según el modelo del filtro
        if (m.pick === "last" && Array.isArray(value) && value.length) value = value.map(String).sort((a, b) => a.localeCompare(b, "es", { numeric: true })).pop();
        return { dim: m.dim, attr: m.attr, value, rep: f.rep || null, over: "dim" };
    },

    runSig(opts) {
        const o = opts || {};
        return JSON.stringify([o.variables || {}, (o.filters || []).map(f => [f.dim, f.attr, f.value, f.rep || null, f.alts || null]), o.axis || null]);
    },

    async runOnce(project, id, force, opts) {
        const runVars = (opts && opts.variables) || {};
        const runFilters = (opts && opts.filters) || [];
        const k = this.key(project.PROYECTO_ID, id);
        // La definición se lee al entrar (o al recargar) y se queda con el motor: no cambia con el informe abierto. Si se
        // guarda desde el diseñador, save() descarta el motor y se vuelve a leer.
        const live = force === "fresh" ? null : this.engines.get(k);
        const row = (live && live.row) || await this.get(project.PROYECTO_ID, id);
        const item = this.toItem(row);
        if (!item.tieneSql) throw this.fail("NO_SQL", "Esta tabla Draco no tiene SQL generado: ábrela en el diseñador y guárdala.");
        if (row.MOTOR && row.MOTOR !== Provider.key()) {
            throw this.fail("OTHER_ENGINE", `El SQL de esta tabla Draco se generó para ${row.MOTOR} y esta conexión es ${Provider.key()}. Ábrela en el diseñador y guárdala para regenerarlo.`);
        }
        const def = JSON.parse(row.DEFINICION_JSON || "{}");
        const stamp = String(row.FECHA_MODIFICACION || "") + "|" + String(row.SQL_GENERADO || "");
        let eng = this.engines.get(k);
        if (eng && (force === "fresh" || eng.stamp !== stamp)) { this.dispose(project.PROYECTO_ID, id); eng = null; }
        if (!eng) {
            eng = this.createEngine(this.stateFromDefinition(def));
            eng.stamp = stamp; eng.def = def; eng.sql = row.SQL_TEXT;
            this.engines.set(k, eng);
            this.trimEngines();
        }
        eng.row = row;
        eng.lastUse = Date.now();
        const result = eng.chain.then(async () => {
            eng.stale = true;                         // hasta que termine bien, lo que hay en el motor no vale para guardar
            await eng.ready;
            const win = eng.frame.contentWindow;
            await win.Office.onReady();
            if (win.DracoVariables) win.DracoVariables.setOverrides(runVars);
            // Filtros de la barra aplicados directamente: el motor regenera el SQL con ellos (el guardado no los lleva)
            const rf = await this.validRuntimeFilters(project, row.CUBO, runFilters, eng);
            win.__dracoRuntimeFilters = rf.length ? rf.map(f => ({ dim: f.dim, attr: f.attr, value: f.value, rep: f.rep })) : null;
            // Con informes vinculados no se usa el SQL guardado: el motor genera el de cada informe del grupo
            const group = Array.isArray(def.linked) && def.linked.length > 0;
            // Filtro «Campos del eje»: cambia los campos de Filas (o Columnas) del informe en el motor y regenera su SQL
            const axisChanged = await this.applyAxis(win, eng, def, opts && opts.axis);
            try { await win.DracoEngineApi.refresh(def.reportId, (rf.length || group || axisChanged) ? null : row.SQL_TEXT); }
            finally { win.__dracoRuntimeFilters = null; }
            const variables = win.DracoVariables ? win.DracoVariables.list() : [];
            await this.refreshPlanBlocked(eng);
            eng.rf = rf; eng.sig = this.runSig(opts); eng.stale = false;
            return { id, nombre: row.NOMBRE, motor: row.MOTOR || "", sqlGenerado: row.SQL_GENERADO || null, desfasado: item.desfasado, variables, grid: this.snapshot(eng.host) };
        });
        eng.chain = result.catch(() => {});
        return result;
    },

    /**
     * Filtro «Campos del eje» de la barra: pone en el eje de Filas (axis.axis = "rows") o de Columnas ("cols") del
     * informe SOLO los campos elegidos, en ese orden ({dim, attr}); las medidas del eje se conservan al final. Un campo
     * que ya estaba en el diseño conserva su configuración. Se guarda el eje original la primera vez y se repone cuando
     * ya no hay selección. Devuelve true si el eje queda distinto del guardado (hay que regenerar el SQL).
     */
    async applyAxis(win, eng, def, axis) {
        const rep = win.ReportStore && win.ReportStore.getReport(def.reportId);
        if (!rep) return false;
        const d = rep.design || {};
        if (!eng.axisOrig) {
            if (!axis) return false;
            eng.axisOrig = { expandedRows: JSON.parse(JSON.stringify(d.expandedRows || [])), expandedCols: JSON.parse(JSON.stringify(d.expandedCols || [])),
                rows: JSON.parse(JSON.stringify(d.rows || [])), columns: JSON.parse(JSON.stringify(d.columns || [])),
                rrAddress: d.rrAddress || "", rcAddress: d.rcAddress || "" };
        }
        const orig = eng.axisOrig, fields = axis && Array.isArray(axis.fields) ? axis.fields.filter(f => f && f.dim && f.attr) : [];
        let er = orig.expandedRows, ec = orig.expandedCols, ro = orig.rows || [], co = orig.columns || [];
        if (fields.length) {
            const key = (e) => String(e[0]).toUpperCase() + "|" + String(e[1]).toUpperCase();
            const known = {};
            orig.expandedRows.concat(orig.expandedCols).forEach(e => { if (e && e[0] !== "MEASURE") known[key(e)] = e; });
            const entries = fields.map(f => known[key([f.dim, f.attr])] || [f.dim, f.attr, "1", "", "", ""]);
            if (axis.axis === "cols") ec = entries.concat(orig.expandedCols.filter(e => e && e[0] === "MEASURE"));
            else er = entries.concat(orig.expandedRows.filter(e => e && e[0] === "MEASURE"));
            // Los campos del eje (rows/columns) también: el motor pinta según ellos (con solo expandedRows salía el hueco
            // de la columna nueva pero sin datos).
            const fkey = (o) => String(o.dimension).toUpperCase() + "|" + String(o.name).toUpperCase();
            const knownF = {};
            (orig.rows || []).concat(orig.columns || []).forEach(o => { if (o && o.dimension !== "MEASURE" && !o.isHierarchy) knownF[fkey(o)] = o; });
            const items = fields.map(f => knownF[fkey({ dimension: f.dim, name: f.attr })] || { dimension: f.dim, name: f.attr, isHierarchy: false });
            if (axis.axis === "cols") co = items.concat((orig.columns || []).filter(o => o && o.dimension === "MEASURE"));
            else ro = items.concat((orig.rows || []).filter(o => o && o.dimension === "MEASURE"));
        }
        // Con más (o menos) campos en el eje cambia el tamaño de su cabecera (en Excel lo recoloca el panel de diseño).
        // rrAddress y rcAddress son RANGOS ("B4:C4", "D2:D3"; también con $ u hoja): rr = cabeceras de fila (su ancho =
        // columnas de cabecera), rc = cabeceras de columna (su alto = filas de cabecera).
        //   - campos en Filas (+dc): rr se ensancha dc columnas y rc se desplaza dc columnas a la derecha;
        //   - campos en Columnas (+dr): rc se alarga dr filas y rr baja dr filas.
        const dims = (l) => (l || []).filter(e => e && e[0] !== "MEASURE").length;
        const colN = (L) => { let n = 0; for (const ch of L) n = n * 26 + (ch.charCodeAt(0) - 64); return n; };
        const colL = (n) => { let t = ""; for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) t = String.fromCharCode(65 + (x - 1) % 26) + t; return t; };
        const parse = (addr) => {
            const t = String(addr || "").replace(/^.*!/, "").replace(/\$/g, "").trim().toUpperCase();
            const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(t);
            if (!m) return null;
            return { c1: colN(m[1]), r1: Number(m[2]), c2: colN(m[3] || m[1]), r2: Number(m[4] || m[2]) };
        };
        const fmt = (o) => colL(o.c1) + o.r1 + ":" + colL(o.c2) + o.r2;
        const move = (addr, f) => { const o = parse(addr); if (!o) return addr; f(o); o.c1 = Math.max(1, o.c1); o.r1 = Math.max(1, o.r1);
            o.c2 = Math.max(o.c1, o.c2); o.r2 = Math.max(o.r1, o.r2); return fmt(o); };
        const dc = dims(er) - dims(orig.expandedRows), dr = dims(ec) - dims(orig.expandedCols);
        const rr = (dc || dr) ? move(orig.rrAddress, o => { o.c2 += dc; o.r1 += dr; o.r2 += dr; }) : orig.rrAddress;
        const rc = (dc || dr) ? move(orig.rcAddress, o => { o.c1 += dc; o.c2 += dc; o.r2 += dr; }) : orig.rcAddress;
        if (JSON.stringify(d.expandedRows || []) !== JSON.stringify(er) || JSON.stringify(d.expandedCols || []) !== JSON.stringify(ec)
            || JSON.stringify(d.rows || []) !== JSON.stringify(ro) || JSON.stringify(d.columns || []) !== JSON.stringify(co)
            || (d.rcAddress || "") !== rc || (d.rrAddress || "") !== rr) {
            await win.ReportStore.updateDesignFields(def.reportId, { expandedRows: JSON.parse(JSON.stringify(er)), expandedCols: JSON.parse(JSON.stringify(ec)),
                rows: JSON.parse(JSON.stringify(ro)), columns: JSON.parse(JSON.stringify(co)), rcAddress: rc, rrAddress: rr });
        }
        return JSON.stringify(er) !== JSON.stringify(orig.expandedRows) || JSON.stringify(ec) !== JSON.stringify(orig.expandedCols);
    },

    /** Clic en el +/- de una jerarquía: el motor repinta desde su caché, sin volver a consultar. */
    async toggle(project, id, r, c) {
        const eng = this.engines.get(this.key(project.PROYECTO_ID, id));
        if (!eng) throw this.fail("NOT_READY", "La tabla todavía no está cargada.");
        eng.lastUse = Date.now();
        const sn = this.snapshot(eng.host);
        const result = eng.chain.then(async () => {
            const win = eng.frame.contentWindow;
            await win.__fireExcelEvent("onSingleClicked", sn.r0 + r, sn.c0 + c);
            await this.refreshPlanBlocked(eng);
            return { id, grid: this.snapshot(eng.host) };
        });
        eng.chain = result.catch(() => {});
        return result;
    },

    // ---------------------------------------------------------------------
    // Precarga: el visor la lanza en cuanto conoce el informe, mientras se dibuja la página
    // ---------------------------------------------------------------------
    prefetch(project, spec) {
        const walk = (blocks) => (blocks || []).forEach(b => {
            if (!b) return;
            if (b.type === "dracoTable" && b.ref) {
                const k = this.key(project.PROYECTO_ID, b.ref);
                if (!this.pending[k]) { const pr = this.run(project, b.ref); pr.catch(() => {}); this.pending[k] = { pr, at: Date.now() }; }
            } else if (b.type === "tabs") (b.tabs || []).forEach(t => walk(t.blocks));
        });
        ((spec && spec.sections) || []).forEach(s => walk(s.blocks));
    },

    takePending(project, id) {
        const k = this.key(project.PROYECTO_ID, id), x = this.pending[k];
        if (!x) return null;
        delete this.pending[k];
        return (Date.now() - x.at < 60000) ? x.pr : null;
    },

    // ---------------------------------------------------------------------
    // Despacho de peticiones de la herramienta / de la página
    // ---------------------------------------------------------------------
    async handle(project, op, p, ui) {
        if (!project) throw this.fail("BAD_INPUT", "No hay ningún proyecto seleccionado.");
        p = p || {};
        // Modelos semánticos del informe abierto: los ve todo lo que liste cubos (ver cubes())
        if (Array.isArray(p.scope) && p.scope.filter(Boolean).length) this.scope = p.scope.filter(Boolean);
        try {
            switch (op) {
                case "dt.list": return await this.list(project.PROYECTO_ID, Array.isArray(p.scope) ? p.scope : undefined);
                case "dt.run": {
                    // p.variables / p.filters (opcionales): valores de variables y filtros de la barra para ESTA ejecución
                    // p.axis (opcional): campos del eje elegidos en un filtro «Campos del eje» de la barra
                    const hasVars = (p.variables && Object.keys(p.variables).length) || (p.filters && p.filters.length) || p.axis;
                    const pre = (p.force || hasVars) ? null : this.takePending(project, p.ref);
                    return pre ? await pre : await this.run(project, p.ref, p.force ? "fresh" : undefined, { variables: p.variables || {}, filters: p.filters || [], axis: p.axis || null });
                }
                case "dt.variables": return await this.variables(project, p.ref);
                case "dt.cubes": return (await this.cubes(project.PROYECTO_ID)).map(c => ({ name: c.name, kind: c.kind || "cube" }));
                case "dt.fields": return await this.fields(project, p.cube);
                case "dt.members": return await this.members(project, p.cube, p.dim, p.attr, p.text ? { attr: p.textAttr || "" } : null);
                case "dt.tree": return await this.tree(project, p.cube, p.dim, p.hier || "", p.text ? { attr: p.textAttr || "" } : null);
                case "dt.varsFor": return await this.varsFor(project, p.refs || []);
                case "dt.reports": return await this.reportsOf(project, p.ref);
                case "dt.exportSpecs":    // definición de las Tablas Draco de una página (Exportar .draco)
                    return await this.exportSpecs(project, p.spec || {});
                case "dt.syncFromSpec":   // al importar: reemplaza las tablas cuya definición ha cambiado
                    return await this.syncFromSpec(project, p.tables || [], p.scope || [], p.owner || null, !!p.validateOnly);
                case "dt.createFromSpec":   // Tablas Draco definidas en el JSON de una página (p. ej. por un agente de IA)
                    return await this.createFromSpec(project, p.defs || [], p.owner || null, !!p.validateOnly);
                case "dt.kpisFromSpec":     // KPIs definidos en el JSON de una página: sus piezas SQL (no se guarda nada)
                    return await this.kpisFromSpec(project, p.kpis || [], !!p.validateOnly);
                case "dt.planSave":   // planificación: guarda los valores tecleados en la tabla del informe
                    return await this.planSave(project, p.ref, p.cells || [], { variables: p.variables || {}, filters: p.filters || [], axis: p.axis || null }, p.tk || null);
                case "dt.planSaved":  // espera a que ese guardado esté grabado (false = no se ha grabado nada)
                    return await this.planSavedOf(String(p.tk || "")).promise;
                case "dt.kpis":
                    // KPIs del informe (con sus piezas, los añade la herramienta); si no vienen, el formato antiguo por id
                    return Array.isArray(p.kpis) ? await this.kpisInline(project, p.kpis, p.variables || null, p.filters || null)
                                                 : await this.kpis(project, p.refs || [], p.variables || null);
                case "dt.toggle": return await this.toggle(project, p.ref, p.r, p.c);
                case "dt.design":
                    if (!ui || typeof ui.openDesigner !== "function") throw this.fail("NOT_AVAILABLE", "El diseñador solo está disponible en el generador de informes.");
                    return await ui.openDesigner(project, p.ref || null, { kpi: !!p.kpi, def: p.def || null, nombre: p.nombre || "", owner: p.owner || null, autoName: p.autoName || "" });
                default: throw this.fail("NOT_AVAILABLE", "Esta función todavía no está disponible.");
            }
        } catch (err) {
            throw Informes.asError(err);
        }
    }
};

window.DracoTables = DracoTables;
