/**
 * ============================================================
 * DRACO PLANNING — EJECUCIÓN DE FLUJOS EN EL NAVEGADOR
 * ============================================================
 * Ejecuta un flujo de carga sin bucket ni Cloud Run: lee el fichero, aplica el mapeo de cada interfaz y graba en la
 * tabla del cubo con la sesión de BigQuery del usuario. Es la misma secuencia que python/flow_runner.py y deja el mismo
 * rastro en FLUJOS_RUNS / FLUJOS_RUN_STEPS, así que el Monitor no nota la diferencia.
 *
 * Se usa cuando DracoConfig.flowRunnerMode no es "cloud". Entra por los dos puntos por los que ya pasan la pantalla de
 * flujos y los informes: Storage.upload (aquí solo guarda el fichero en memoria) y FlowRun.callOrchestrator.
 *
 * Límites: la pestaña debe seguir abierta, no sirve para flujos programados y el fichero debe caber en una petición.
 * Cada paso graba con UN solo INSERT: o entran todas sus filas o ninguna.
 */
const FlowLocal = {
    MAX_JSON: 8 * 1024 * 1024,      // BigQuery admite 10 MB por petición
    MAX_ERRORS: 5,
    _files: new Map(),              // ruta de storage -> File
    _running: 0,

    enabled() { return DracoConfig.flowRunnerMode !== "cloud"; },

    /** En vez de subir el fichero, se queda en memoria hasta que lo lea su paso. */
    keep(file, path) { this._files.set(path, file); return path; },

    // ------------------------------------------------------------
    // Orquestador
    // ------------------------------------------------------------
    /** Apunta la ejecución y la deja en marcha; vuelve enseguida para que se vea en el Monitor. */
    async start(flujoId, variables, runId) {
        const flow = await this.loadFlow(flujoId);
        const files = {};
        Object.values(variables).forEach(v => { if (typeof v === "string" && this._files.has(v)) { files[v] = this._files.get(v); this._files.delete(v); } });
        const e = Provider.esc, q = (t) => Provider.qualifyControl(t);
        await Provider.runQuery(`INSERT INTO ${q("FLUJOS_RUNS")}
            (RUN_ID, PROYECTO_ID, FLUJO_ID, ESTADO, VARIABLES_JSON, MENSAJE, USUARIO, FECHA_INICIO, FECHA_FIN)
            VALUES ('${e(runId)}', '${e(flow.proyectoId)}', '${e(flujoId)}', 'EN_CURSO', '${e(JSON.stringify(variables))}', '', ${Provider.currentUserExpr()}, CURRENT_TIMESTAMP(), NULL)`);
        if (flow.steps.length) {
            await Provider.runQuery(`INSERT INTO ${q("FLUJOS_RUN_STEPS")}
                (RUN_ID, PASO_ID, ORDEN, INTERFAZ_ID, ESTADO, FILAS, MENSAJE, FECHA_INICIO, FECHA_FIN)
                VALUES ${flow.steps.map(s => `('${e(runId)}', '${e(s.id)}', ${s.orden}, '${e(s.interfazId)}', 'PENDIENTE', NULL, '', NULL, NULL)`).join(", ")}`);
        }
        this.last = this.work(flow, variables, files, runId);
    },

    async work(flow, variables, files, runId) {
        this._running++;
        let state = "OK", msg = "";
        try {
            for (const step of flow.steps) {
                await this.mark(runId, step.id, "EN_CURSO");
                try {
                    const n = await this.runStep(flow, step, variables, files, runId);
                    await this.mark(runId, step.id, "OK", n);
                } catch (err) {
                    console.error("[Draco] Paso del flujo con error:", err);
                    const m = (err && err.message) || String(err);
                    await this.mark(runId, step.id, "ERROR", null, m);
                    state = "ERROR"; msg = `Fallo en el paso ${step.orden + 1}: ${m}`;
                    break;
                }
            }
        } catch (err) { state = "ERROR"; msg = (err && err.message) || String(err); }
        try {
            await Provider.runQuery(`UPDATE ${Provider.qualifyControl("FLUJOS_RUNS")} SET ESTADO = '${state}', MENSAJE = '${Provider.esc(msg.slice(0, 1500))}', FECHA_FIN = CURRENT_TIMESTAMP()
                WHERE RUN_ID = '${Provider.esc(runId)}'`);
        } catch (err) { console.error("[Draco] No se pudo cerrar la ejecución del flujo:", err); }
        finally { this._running--; }
        return state;
    },

    async mark(runId, pasoId, estado, filas, msg) {
        const sets = [`ESTADO = '${estado}'`, `MENSAJE = '${Provider.esc((msg || "").slice(0, 1500))}'`];
        if (filas !== null && filas !== undefined) sets.push(`FILAS = ${Number(filas)}`);
        sets.push(estado === "EN_CURSO" ? "FECHA_INICIO = CURRENT_TIMESTAMP()" : "FECHA_FIN = CURRENT_TIMESTAMP()");
        await Provider.runQuery(`UPDATE ${Provider.qualifyControl("FLUJOS_RUN_STEPS")} SET ${sets.join(", ")}
            WHERE RUN_ID = '${Provider.esc(runId)}' AND PASO_ID = '${Provider.esc(pasoId)}'`);
    },

    // ------------------------------------------------------------
    // Definiciones
    // ------------------------------------------------------------
    async loadFlow(flujoId) {
        const w = `WHERE FLUJO_ID = '${Provider.esc(flujoId)}'`, q = (t) => Provider.qualifyControl(t);
        const [f, chain, targets] = await Promise.all([
            Provider.runQuery(`SELECT F.PROYECTO_ID, P.DATASET FROM ${q("FLUJOS")} F JOIN ${q("PROYECTOS")} P ON P.PROYECTO_ID = F.PROYECTO_ID WHERE F.FLUJO_ID = '${Provider.esc(flujoId)}'`),
            Provider.runQuery(`SELECT PASO_ID, INTERFAZ_ID, ORDEN FROM ${q("FLUJOS_INTERFACES")} ${w} ORDER BY ORDEN`),
            Provider.runQuery(`SELECT PASO_ID, GRUPO, CLAVE, TIPO, VALOR FROM ${q("FLUJOS_INTERFACES_TARGETS")} ${w}`)
        ]);
        if (!f[0]) throw new Error("No se ha encontrado el flujo o su proyecto.");
        if (!chain.length) throw new Error("El flujo no tiene ninguna interfaz en la cadena.");
        const steps = chain.map((c, i) => ({ id: c.PASO_ID, interfazId: c.INTERFAZ_ID, orden: i, targets: { file: {}, filter: {}, mapping: {} } }));
        targets.forEach(t => {
            const s = steps.find(x => x.id === t.PASO_ID), g = String(t.GRUPO || "").toLowerCase();
            if (s && s.targets[g]) s.targets[g][t.CLAVE] = { variable: String(t.TIPO).toUpperCase() === "VARIABLE", value: t.VALOR };
        });
        return { proyectoId: f[0].PROYECTO_ID, dataset: f[0].DATASET, steps };
    },

    async loadInterface(id) {
        const w = `WHERE INTERFAZ_ID = '${Provider.esc(id)}'`, q = (t) => Provider.qualifyControl(t);
        const [head, values, inputs, filters, mapping] = await Promise.all([
            Provider.runQuery(`SELECT * FROM ${q("INTERFACES")} ${w}`),
            Provider.runQuery(`SELECT CARACTERISTICA, VALOR FROM ${q("INTERFACES_VALUES")} ${w}`),
            Provider.runQuery(`SELECT CAMPO, TIPO FROM ${q("INTERFACES_INPUT")} ${w} ORDER BY ORDEN`),
            Provider.runQuery(`SELECT CAMPO, TIPO, VALOR FROM ${q("INTERFACES_INPUT_FILTERS")} ${w}`),
            Provider.runQuery(`SELECT CAMPO_DESTINO, TIPO, VALOR FROM ${q("INTERFACES_MAPPING")} ${w}`)
        ]);
        const h = head[0];
        if (!h) throw new Error("La interfaz de este paso ya no existe.");
        const code = [h.INPUT_TRANSFORM_CODE, h.OUTPUT_TRANSFORM_CODE].some(c => String(c || "").trim());
        if (code || h.MAPPING_MODE === "CODIGO" || mapping.some(m => m.TIPO === "FUNCION")) {
            throw new Error(`La interfaz «${h.INTERFAZ}» usa código Python, que ya no se admite. Redefínela con mapeo visual y fórmulas.`);
        }
        if (!mapping.length) throw new Error(`La interfaz «${h.INTERFAZ}» no tiene ningún campo mapeado.`);
        const v = {};
        values.forEach(x => { v[x.CARACTERISTICA] = x.VALOR; });
        return { name: h.INTERFAZ, isFile: h.TIPO === "FICHERO", origin: h.ORIGEN, cuboId: h.CUBO_ID, values: v, inputs, filters, mapping };
    },

    async loadCube(flow, cuboId) {
        const rows = await Provider.runQuery(`SELECT CUBOS, TABLA, CAMPOS_JSON FROM ${Provider.qualifyControl("CUBOS")}
            WHERE CUBO_ID = '${Provider.esc(cuboId)}' AND PROYECTO_ID = '${Provider.esc(flow.proyectoId)}'`);
        if (!rows[0]) throw new Error("El cubo destino de la interfaz ya no existe.");
        const spec = JSON.parse(rows[0].CAMPOS_JSON || "{}");
        const cols = await Provider.listColumns(flow.dataset, rows[0].TABLA);
        if (!cols.length) throw new Error(`No se ha encontrado la tabla ${rows[0].TABLA} del cubo «${rows[0].CUBOS}».`);
        return { name: rows[0].CUBOS, table: Provider.qualify(flow.dataset, rows[0].TABLA), cols, dims: spec.dimensions || [], measures: spec.measures || [] };
    },

    // ------------------------------------------------------------
    // Un paso: leer -> filtrar y mapear -> comprobar -> grabar
    // ------------------------------------------------------------
    async runStep(flow, step, variables, files, runId) {
        const itf = await this.loadInterface(step.interfazId);
        const cube = await this.loadCube(flow, itf.cuboId);
        const resolve = (t) => !t ? undefined : (t.variable ? variables[t.value] : t.value);
        let data;
        if (itf.isFile) {
            const path = [step.targets.file.ruta_storage, step.targets.file.ruta_local].map(resolve).find(p => p && files[p]);
            // un solo fichero en la pantalla: no hay duda de cuál es, aunque no se haya asignado en el flujo
            const file = files[path] || (Object.keys(files).length === 1 ? Object.values(files)[0] : null);
            if (!file) throw new Error(`No hay fichero para la interfaz «${itf.name}». Elígelo en la pantalla y asigna su variable a «Ruta storage» en el flujo.`);
            data = await this.readFile(file, itf);
            if (!data.rows.length) return 0;    // fichero vacío (o solo cabecera): nada que cargar, el paso termina bien
        } else {
            data = await this.readTable(itf.origin);
        }
        const out = this.map(itf, cube, data, step, resolve, variables);
        if (!out.rows.length) return 0;
        await this.checkMembers(flow, cube, out);
        return this.insert(cube, out, `${String(runId).replace(/-/g, "").slice(0, 32)}-${step.orden}`);      // BigQuery admite 36 caracteres
    },

    map(itf, cube, data, step, resolve, variables) {
        const dec = itf.values.SEPARADOR_DECIMAL === "," ? "," : ".";
        const up = (s) => String(s == null ? "" : s).trim().toUpperCase();
        const index = new Map(data.columns.map((c, i) => [up(c), i]));
        const colOf = (name) => {
            const i = index.get(up(name));
            if (i === undefined) throw new Error(`El fichero no tiene la columna «${name}». Columnas encontradas: ${data.columns.slice(0, 20).join(" | ")}.`);
            return i;
        };
        // destinos: columna física y tipo real de la tabla del cubo
        const targets = itf.mapping.map(m => {
            const col = cube.cols.find(c => up(c.name) === up(m.CAMPO_DESTINO));
            if (!col) throw new Error(`El cubo «${cube.name}» no tiene el campo ${m.CAMPO_DESTINO}.`);
            const t = { name: Provider.ident(col.name, "columna"), type: String(col.type).toUpperCase() };
            if (m.TIPO === "CAMPO") { const i = colOf(m.VALOR); t.get = (r) => r.cells[i]; }
            else if (m.TIPO === "CONSTANTE") t.get = () => m.VALOR;
            else if (m.TIPO === "VARIABLE") {
                const tg = step.targets.mapping[m.CAMPO_DESTINO], v = resolve(tg);
                if (!tg) throw new Error(`Falta asignar en el flujo la variable de ${m.CAMPO_DESTINO}.`);
                const val = v && typeof v === "object" ? JSON.stringify(v) : v;
                t.get = () => val;
            } else if (m.TIPO === "FORMULA") {
                const f = this.formula(m.VALOR);
                t.get = (r) => f((n) => {
                    if (index.has(up(n))) return this.operand(r.cells[index.get(up(n))], dec);
                    if (Object.prototype.hasOwnProperty.call(variables, n)) return this.operand(variables[n], dec);
                    throw new Error(`no existe «${n}»`);
                });
            } else throw new Error(`Tipo de mapeo no admitido en ${m.CAMPO_DESTINO}: ${m.TIPO}.`);
            return t;
        });
        // medidas sin mapear = 0 (igual que flow_runner.py)
        cube.measures.forEach(m => {
            const id = Provider.toIdentifier(m.name), col = cube.cols.find(c => up(c.name) === up(id));
            if (col && !targets.some(t => up(t.name) === up(id))) targets.push({ name: Provider.ident(col.name, "columna"), type: String(col.type).toUpperCase(), get: () => 0 });
        });
        const filters = itf.filters.map(f => {
            const i = colOf(f.CAMPO);
            if (f.TIPO !== "VARIABLE") return (r) => String(r.cells[i] == null ? "" : r.cells[i]).trim() === String(f.VALOR == null ? "" : f.VALOR).trim();
            const tg = step.targets.filter[f.CAMPO];
            if (!tg) throw new Error(`Falta asignar en el flujo la variable del filtro ${f.CAMPO}.`);
            let v = resolve(tg);
            if (v && typeof v === "object" && !Array.isArray(v)) v = (v.low || v.high) ? [{ sign: "I", option: v.low && v.high ? "BT" : (v.low ? "GE" : "LE"), low: v.low || v.high, high: v.high }] : [];
            return Array.isArray(v) ? (r) => this.matches(r.cells[i], v) : (r) => String(r.cells[i] == null ? "" : r.cells[i]).trim() === String(v == null ? "" : v).trim();
        });

        const rows = [], lines = [], errors = [];
        let bad = 0;
        data.rows.forEach(r => {
            if (!filters.every(f => f(r))) return;
            const row = targets.map(t => {
                try { return this.convert(t.get(r), t.type, dec); }
                catch (e) { bad++; if (errors.length < this.MAX_ERRORS) errors.push(`línea ${r.line}, ${t.name}: ${e.message}`); return null; }
            });
            rows.push(row); lines.push(r.line);
        });
        if (bad) throw new Error(`El fichero tiene ${bad} valor(es) no válidos y no se ha cargado nada. ${errors.join("; ")}${bad > errors.length ? "…" : "."}`);
        return { targets, rows, lines };
    },

    /** Los valores de cada dimensión tienen que existir en su tabla: si no, la fila se cargaría y no se vería en los informes. */
    async checkMembers(flow, cube, out) {
        const ids = cube.dims.map(d => d.id).filter(Boolean);
        if (!ids.length) return;
        const dimRows = await Provider.runQuery(`SELECT DIMENSION_ID, DIMENSION, TABLA, CAMPOS_JSON FROM ${Provider.qualifyControl("DIMENSIONES")}
            WHERE DIMENSION_ID IN (${ids.map(i => `'${Provider.esc(i)}'`).join(", ")})`);
        const problems = await Promise.all(cube.dims.map(async d => {
            const i = out.targets.findIndex(t => t.name.toUpperCase() === String(d.colId || "").toUpperCase());
            const dim = dimRows.find(x => x.DIMENSION_ID === d.id);
            if (i < 0 || !dim || !dim.TABLA) return null;
            const first = new Map();
            out.rows.forEach((r, n) => { if (r[i] !== null && !first.has(r[i])) first.set(r[i], out.lines[n]); });
            if (!first.size) return null;
            let found, sample = [];
            try {
                const table = Provider.dimTable({ DATASET: flow.dataset }, dim), key = Provider.ident(Provider.dimKeyColumn(dim), "columna");
                found = new Set((await this.query(`SELECT DISTINCT CAST(${key} AS STRING) AS K FROM ${table} WHERE CAST(${key} AS STRING) IN UNNEST(JSON_VALUE_ARRAY(@valores))`,
                    { valores: JSON.stringify(Array.from(first.keys())) })).rows.map(r => String(r.K)));
                if (Array.from(first.keys()).every(v => found.has(v))) return null;
                sample = (await this.query(`SELECT DISTINCT CAST(${key} AS STRING) AS K FROM ${table} WHERE ${key} IS NOT NULL ORDER BY K LIMIT 5`, {})).rows.map(r => r.K);
            } catch (e) { console.warn(`[Draco] No se han podido comprobar los valores de ${dim.DIMENSION}:`, e); return null; }
            const miss = Array.from(first.keys()).filter(v => !found.has(v));
            return `${dim.DIMENSION}: no existe ${miss.slice(0, 5).map(v => `«${v}» (línea ${first.get(v)})`).join(", ")}${miss.length > 5 ? ` y ${miss.length - 5} más` : ""}` +
                (sample.length ? `. Ejemplos válidos: ${sample.join(", ")}` : "");
        }));
        const list = problems.filter(Boolean);
        if (list.length) throw new Error(`Hay valores que no existen en sus dimensiones y no se ha cargado nada. ${list.join(". ")}.`);
    },

    /** Un único INSERT con todas las filas en un parámetro JSON. requestId: si se pierde la respuesta, repetir no duplica. */
    async insert(cube, out, requestId) {
        const json = JSON.stringify(out.rows);
        if (new Blob([json]).size > this.MAX_JSON) throw new Error("El fichero es demasiado grande para cargarlo desde el navegador. Divídelo en varios.");
        const cols = out.targets.map(t => `\`${t.name}\``).join(", ");
        const vals = out.targets.map((t, i) => {
            if (!/^[A-Z0-9]+(\(\d+(,\s*\d+)?\))?$/.test(t.type)) throw new Error(`Tipo de columna no admitido en ${t.name}: ${t.type}.`);
            return `CAST(JSON_VALUE(f, '$[${i}]') AS ${t.type})`;
        }).join(", ");
        const sql = `INSERT INTO ${cube.table} (${cols}) SELECT ${vals} FROM UNNEST(JSON_QUERY_ARRAY(@filas)) AS f`;
        const res = await this.query(sql, { filas: json }, requestId);
        return res.affected === null ? out.rows.length : res.affected;
    },

    /** Consulta con parámetros de texto; espera a que termine aunque tarde más de 30 s. */
    async query(sql, params, requestId) {
        const pid = BQ.getGcpProject();
        const opts = {
            parameterMode: "NAMED",
            queryParameters: Object.keys(params).map(k => ({ name: k, parameterType: { type: "STRING" }, parameterValue: { value: params[k] } }))
        };
        if (requestId) opts.requestId = requestId;
        let r;
        try { r = await BQ.query(pid, sql, opts); }
        catch (e) {
            if (!requestId || !(e instanceof TypeError)) throw e;       // solo si no hubo respuesta (corte de red)
            await new Promise(res => setTimeout(res, 1500));
            r = await BQ.query(pid, sql, opts);
        }
        while (r.jobComplete === false) {
            const j = r.jobReference;
            r = await BQ.request(`/projects/${encodeURIComponent(j.projectId)}/queries/${encodeURIComponent(j.jobId)}?timeoutMs=30000${j.location ? "&location=" + encodeURIComponent(j.location) : ""}`);
        }
        return { rows: BQ.rowsToObjects(r), affected: r.numDmlAffectedRows === undefined ? null : Number(r.numDmlAffectedRows) };
    },

    // ------------------------------------------------------------
    // Lectura: { columns: [nombre], rows: [{ line, cells }] }
    // ------------------------------------------------------------
    async readTable(origin) {
        const p = String(origin || "").replace(/`/g, "").split(".");
        if (p.length < 2 || p.length > 3) throw new Error(`La tabla de origen «${origin}» no es válida (dataset.tabla).`);
        const table = p.length === 3
            ? `\`${Provider.projectId(p[0])}.${Provider.ident(p[1], "dataset")}.${Provider.ident(p[2], "tabla")}\`` : Provider.qualify(p[0], p[1]);
        const rows = (await this.query(`SELECT TO_JSON_STRING(t) AS J FROM ${table} t LIMIT 20001`, {})).rows.map(r => JSON.parse(r.J));
        if (rows.length > 20000) throw new Error("La tabla de origen tiene más de 20.000 filas: es demasiado para cargarla desde el navegador.");
        return this.fromObjects(rows);
    },

    fromObjects(list) {
        const columns = [];
        list.forEach(o => Object.keys(o || {}).forEach(k => { if (columns.indexOf(k) < 0) columns.push(k); }));
        return { columns, rows: list.map((o, i) => ({ line: i + 1, cells: columns.map(c => o[c] === undefined ? null : o[c]) })) };
    },

    async readFile(file, itf) {
        const v = itf.values, type = String(itf.origin || "csv").toLowerCase();
        let grid;
        if (type === "xlsx" || type === "xls") grid = this.readExcel(await file.arrayBuffer());
        else if (type === "csv" || type === "txt" || type === "json") {
            const enc = v.CODIFICACION || "UTF-8";
            let text;
            try { text = new TextDecoder(enc, { fatal: true }).decode(await file.arrayBuffer()); }
            catch (e) { throw new Error(`«${file.name}» no está en ${enc}. Cambia la codificación en la interfaz o guarda el fichero en ${enc}.`); }
            if (type === "json") {
                let j;
                try { j = JSON.parse(text); } catch (e) { throw new Error(`«${file.name}» no es un JSON válido.`); }
                const d = this.fromObjects(Array.isArray(j) ? j : [j]);
                return d;    // sin filas: el paso termina bien con 0 (ver runStep)
            }
            grid = this.parseCsv(text, v.SEPARADOR_CAMPO || ",");
        } else throw new Error(`Tipo de fichero no admitido todavía: ${type}.`);

        const head = v.TIENE_CABECERA === "false" ? 0 : Math.max(1, parseInt(v.LINEAS_CABECERA || "1", 10) || 1);
        let columns, rows;
        if (head) {
            if (!grid.length) return { columns: [], rows: [] };    // fichero vacío: el paso termina bien con 0 (ver runStep)
            columns = (grid[head - 1] ? grid[head - 1].cells : []).map(c => String(c == null ? "" : c).trim());
            rows = grid.slice(head);
        } else {
            // sin cabecera: campo_1, campo_2... (los nombres que propone la interfaz), o los suyos si se han renombrado
            const n = grid.reduce((m, r) => Math.max(m, r.cells.length), 0);
            columns = Array.from({ length: n }, (_, i) => (itf.inputs[i] && itf.inputs[i].CAMPO) || `campo_${i + 1}`);
            rows = grid;
        }
        return { columns, rows };    // solo cabecera (o nada): 0 filas, el paso termina bien (ver runStep)
    },

    parseCsv(text, sep) {
        const out = [];
        let cells = [], cur = "", quoted = false, was = false, line = 1, start = 1;
        const endRow = () => {
            cells.push(was ? cur : cur.trim());
            if (cells.length > 1 || cells[0] !== "") out.push({ line: start, cells });
            cells = []; cur = ""; was = false;
        };
        text = text.replace(/^\uFEFF/, "");
        for (let i = 0; i < text.length; i++) {
            const c = text[i];
            if (quoted) {
                if (c === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else quoted = false; }
                else { if (c === "\n") line++; cur += c; }
            } else if (c === '"' && cur.trim() === "") { quoted = true; was = true; cur = ""; }
            else if (c === sep) { cells.push(was ? cur : cur.trim()); cur = ""; was = false; }
            else if (c === "\n" || c === "\r") { if (c === "\r" && text[i + 1] === "\n") i++; endRow(); line++; start = line; }
            else if (!was) cur += c;
        }
        if (quoted) throw new Error(`Hay unas comillas sin cerrar a partir de la línea ${start}.`);
        if (cur !== "" || cells.length) endRow();
        return out;
    },

    readExcel(buf) {
        if (typeof XLSX === "undefined") throw new Error("No se ha podido cargar el lector de Excel (vendor/xlsx.full.min.js). Guarda el fichero como CSV.");
        const wb = XLSX.read(new Uint8Array(buf), { type: "array", cellNF: true }), ws = wb.Sheets[wb.SheetNames[0]];
        if (!ws || !ws["!ref"]) return [];
        const R = XLSX.utils.decode_range(ws["!ref"]), out = [];
        for (let r = R.s.r; r <= R.e.r; r++) {
            const cells = [];
            for (let c = R.s.c; c <= R.e.c; c++) {
                const x = ws[XLSX.utils.encode_cell({ r, c })];
                if (!x || x.v === undefined || x.t === "e") cells.push(x && x.t === "e" ? (x.w || "#ERROR") : null);
                else if (x.t === "n" && x.z && XLSX.SSF.is_date(x.z)) cells.push(XLSX.SSF.format("yyyy-mm-dd", x.v));
                else cells.push(typeof x.v === "string" ? x.v.trim() : x.v);
            }
            if (cells.some(v => v !== null && v !== "")) out.push({ line: r + 1, cells });
        }
        return out;
    },

    // ------------------------------------------------------------
    // Valores
    // ------------------------------------------------------------
    /** Texto -> número en texto normalizado ("1.234,5" -> "1234.5"), o null si no es un número. */
    number(v, dec) {
        if (typeof v === "number") return isFinite(v) ? String(v) : null;
        const s = String(v).trim(), th = dec === "," ? "\\." : ",", d = dec === "," ? "," : "\\.";
        if (new RegExp(`^[+-]?\\d{1,3}(${th}\\d{3})+(${d}\\d+)?$`).test(s)) return s.replace(new RegExp(th, "g"), "").replace(dec, ".").replace(/^\+/, "");
        if (new RegExp(`^[+-]?(\\d+(${d}\\d*)?|${d}\\d+)([eE][+-]?\\d+)?$`).test(s)) return s.replace(dec, ".").replace(/^\+/, "");
        return null;
    },

    operand(v, dec) {
        if (v === null || v === undefined || v === "") throw new Error("hay un campo vacío en la fórmula");
        const n = this.number(v, dec);
        return n === null ? String(v) : Number(n);
    },

    /** Valor -> texto que BigQuery convierte al tipo de la columna (null = vacío). Lanza error si no encaja. */
    convert(v, type, dec) {
        if (v === null || v === undefined || v === "") return null;
        const t = type.replace(/\(.*$/, ""), s = String(v).trim();
        if (t === "STRING") return String(v);
        if (/^(NUMERIC|BIGNUMERIC|FLOAT64|FLOAT|INT64|INTEGER)$/.test(t)) {
            const n = this.number(v, dec);
            if (n === null) throw new Error(`«${s}» no es un número`);
            if (/^INT/.test(t) && !Number.isInteger(Number(n))) throw new Error(`«${s}» no es un número entero`);
            return /^INT/.test(t) && !/^-?\d+$/.test(n) ? String(Number(n)) : n;
        }
        if (t === "DATE") {
            let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s), p = m && [m[1], m[2], m[3]];
            if (!p) { m = /^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/.exec(s); p = m && [m[3], m[2], m[1]]; }
            const iso = p && `${p[0]}-${p[1].padStart(2, "0")}-${p[2].padStart(2, "0")}`, d = iso && new Date(iso + "T00:00:00Z");
            if (!iso || isNaN(d) || d.toISOString().slice(0, 10) !== iso) throw new Error(`«${s}» no es una fecha válida (dd/mm/aaaa o aaaa-mm-dd)`);
            return iso;
        }
        if (t === "BOOL" || t === "BOOLEAN") {
            if (/^(true|1|s[ií]|x|verdadero)$/i.test(s)) return "true";
            if (/^(false|0|no|falso)$/i.test(s)) return "false";
            throw new Error(`«${s}» no es un valor sí/no`);
        }
        return s;
    },

    /** Select-options (incluir/excluir + operador), como matches_select_options de interface_loader.py. */
    matches(value, rows) {
        if (!rows.length) return true;
        const num = (x) => (x === null || x === undefined || x === "" || isNaN(Number(x))) ? x : Number(x);
        const one = (r) => {
            const op = String(r.option || "EQ").toUpperCase(), v = num(value), lo = num(r.low), hi = num(r.high);
            const like = () => new RegExp("^" + String(r.low).replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".") + "$").test(String(value));
            const between = () => v !== null && v !== "" && lo <= v && v <= hi;
            switch (op) {
                case "EQ": return v === lo;
                case "NE": return v !== lo;
                case "GT": return v > lo;
                case "GE": return v >= lo;
                case "LT": return v < lo;
                case "LE": return v <= lo;
                case "BT": return between();
                case "NB": return !between();
                case "CP": return like();
                case "NP": return !like();
                default: return false;
            }
        };
        const ex = (r) => String(r.sign || "I").toUpperCase() === "E", inc = rows.filter(r => !ex(r));
        return (!inc.length || inc.some(one)) && !rows.filter(ex).some(one);
    },

    /** Compila una fórmula (+ - * / % ** y paréntesis, números, 'textos' y campos) sin usar eval. */
    formula(text) {
        const src = String(text || ""), tok = [];
        const re = /\s*(?:(\d+\.?\d*(?:[eE][+-]?\d+)?|\.\d+)|("[^"]*"|'[^']*')|([\p{L}_][\p{L}\p{N}_]*)|(\*\*|[-+*/%()]))/uy;
        while (re.lastIndex < src.length) {
            if (!src.slice(re.lastIndex).trim()) break;
            const at = re.lastIndex, m = re.exec(src);
            if (!m) throw new Error(`Fórmula no válida: «${src}» (cerca de «${src.slice(at).trim().slice(0, 12)}»).`);
            tok.push(m[1] !== undefined ? { n: Number(m[1]) } : m[2] !== undefined ? { s: m[2].slice(1, -1) } : m[3] !== undefined ? { id: m[3] } : { op: m[4] });
        }
        let i = 0;
        const fail = () => { throw new Error(`Fórmula no válida: «${src}».`); };
        const is = (...o) => tok[i] && o.indexOf(tok[i].op) >= 0;
        const bin = (op, a, b) => (g) => {
            const x = a(g), y = b(g);
            if (op === "+" && (typeof x === "string" || typeof y === "string")) return String(x) + String(y);
            if (typeof x !== "number" || typeof y !== "number") throw new Error(`la fórmula opera con «${typeof x === "number" ? y : x}», que no es un número`);
            if ((op === "/" || op === "%") && y === 0) throw new Error("división por cero en la fórmula");
            return op === "+" ? x + y : op === "-" ? x - y : op === "*" ? x * y : op === "/" ? x / y : op === "%" ? x - y * Math.floor(x / y) : Math.pow(x, y);
        };
        const atom = () => {
            const t = tok[i++];
            if (!t) return fail();
            if (t.n !== undefined) return () => t.n;
            if (t.s !== undefined) return () => t.s;
            if (t.id !== undefined) return (g) => g(t.id);
            if (t.op === "(") { const e = sum(); if (!is(")")) fail(); i++; return e; }
            return fail();
        };
        const pow = () => { const a = atom(); if (!is("**")) return a; i++; return bin("**", a, unary()); };
        const unary = () => { if (is("-")) { i++; const a = unary(); return bin("-", () => 0, a); } if (is("+")) { i++; return unary(); } return pow(); };
        const prod = () => { let a = unary(); while (is("*", "/", "%")) { const op = tok[i++].op; a = bin(op, a, unary()); } return a; };
        const sum = () => { let a = prod(); while (is("+", "-")) { const op = tok[i++].op; a = bin(op, a, prod()); } return a; };
        const f = sum();
        if (i < tok.length) fail();
        return f;
    }
};

window.FlowLocal = FlowLocal;
window.addEventListener("beforeunload", (e) => { if (FlowLocal._running) { e.preventDefault(); e.returnValue = ""; } });
