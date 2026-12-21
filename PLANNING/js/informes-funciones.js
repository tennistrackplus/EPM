/**
 * ============================================================
 * DRACO PLANNING — FUNCIONES DESDE LOS INFORMES
 * ============================================================
 * Atiende las peticiones "fn.*" de la acción «Ejecutar función» de botones y tarjetas de un informe
 * (informes-herramienta.html), igual que js/informes-flujos.js con "fl.*". Reutiliza js/functions.js
 * (mismo SQL que Draco ▸ Funciones ▸ Ejecutar, mismo registro en FUNCIONES_RUNS) con la sesión del usuario.
 *
 *   fn.list      -> funciones del proyecto            [{ id, name, type }]
 *   fn.describe  -> variables de su pantalla          { id, name, type, vars: [{ name, label, type, multi }] }
 *   fn.run       -> { ref, values: { NOMBRE: valor | [valores] } } ejecuta y espera   { runId, saved }
 *   fn.start     -> { ref, values: { NOMBRE: valor }, sel: { VARIABLE_ID: [{sign, option, low, high}] } }
 *                   lanza sin esperar (bloque «Función de Planning»)                    { runId, name }
 *   fn.status    -> última ejecución de la función, con el formato del monitor de flujos { run, steps }
 */
const InformesFunciones = {
    fail(code, message) { const e = new Error(message); e.code = code; return e; },

    async list(project) {
        await Informes.guard();
        const rows = await Provider.runQuery(`SELECT FUNCION_ID, NOMBRE, TIPO FROM ${Provider.qualifyControl("FUNCIONES")}
            WHERE PROYECTO_ID = '${Provider.esc(project.PROYECTO_ID)}' ORDER BY NOMBRE`);
        return rows.map(r => ({ id: r.FUNCION_ID, name: r.NOMBRE, type: r.TIPO }));
    },

    async open(project, ref) {
        if (!ref) throw this.fail("BAD_INPUT", "No se ha indicado la función.");
        await Informes.guard();
        const rows = await Provider.runQuery(`SELECT * FROM ${Provider.qualifyControl("FUNCIONES")}
            WHERE PROYECTO_ID = '${Provider.esc(project.PROYECTO_ID)}' AND FUNCION_ID = '${Provider.esc(ref)}' LIMIT 1`);
        if (!rows.length) throw this.fail("NOT_FOUND", "La función ya no existe en este proyecto.");
        const F = Object.create(Functions);       // misma lógica que la pantalla de Funciones, sin tocar su estado
        F.project = project;
        F.record = rows[0];
        F.runScreen = F.parseScreen(rows[0].VARIABLES_JSON);
        return F;
    },

    async describe(project, ref) {
        const F = await this.open(project, ref);
        // pantalla con el formato de los flujos de carga (un frame de Funciones lleva "variables"; el de flujos, "blocks")
        const blocks = (F.runScreen.blocks || []).map(b => b.kind === "frame"
            ? { kind: "frame", title: b.title || "", blocks: (b.variables || []).map(v => ({ kind: "variable", variable: v })) }
            : b);
        return {
            id: ref, name: F.record.NOMBRE, type: F.record.TIPO,
            title: F.runScreen.title || F.record.NOMBRE,
            chain: [{ id: "fn", name: F.record.NOMBRE }],      // el monitor la pinta como un único paso
            blocks, options: {},
            vars: F.flatVars(F.runScreen).map(v => ({ name: v.name, label: v.label || v.name, type: v.type || "", multi: !!(v.selectMode && v.selectMode !== "unico") }))
        };
    },

    /** Lanza sin esperar (bloque «Función de Planning»): values por nombre; sel (select-options) por id de variable. */
    async start(project, ref, given, sel) {
        const F0 = await this.open(project, ref);
        sel = sel || {};
        const vals = Object.assign({}, given || {});
        F0.flatVars(F0.runScreen).forEach(v => {
            if (v.selectMode && v.selectMode !== "unico") vals[v.name] = { rows: sel[v.id] || [] };
        });
        return this.run(project, ref, vals, { wait: false, F: F0 });
    },

    async status(project, ref) {
        await Informes.guard();
        const own = await Provider.runQuery(`SELECT FUNCION_ID FROM ${Provider.qualifyControl("FUNCIONES")}
            WHERE PROYECTO_ID = '${Provider.esc(project.PROYECTO_ID)}' AND FUNCION_ID = '${Provider.esc(ref)}' LIMIT 1`);
        if (!own.length) throw this.fail("NOT_FOUND", "La función ya no existe en este proyecto.");
        const rows = await Provider.runQuery(`SELECT RUN_ID, ESTADO, MENSAJE, FECHA_INICIO, FECHA_FIN FROM ${Provider.qualifyControl(Functions.RUN_TABLE)}
            WHERE PROYECTO_ID = '${Provider.esc(project.PROYECTO_ID)}' AND FUNCION_ID = '${Provider.esc(ref)}' ORDER BY FECHA_INICIO DESC LIMIT 1`);
        const r = rows[0];
        if (!r) return { run: null, steps: {} };
        const run = { id: r.RUN_ID, estado: r.ESTADO, mensaje: r.MENSAJE || "", inicio: r.FECHA_INICIO == null ? "" : String(r.FECHA_INICIO), fin: r.FECHA_FIN == null ? "" : String(r.FECHA_FIN) };
        return { run, steps: { fn: { estado: r.ESTADO, filas: null, mensaje: r.MENSAJE || "" } } };
    },

    async run(project, ref, given, opt) {
        opt = opt || {};
        const F = opt.F || await this.open(project, ref);
        const rec = F.record;
        await F.loadCubes();
        const cube = F.cubes.find(c => c.id === rec.CUBO_ID);
        if (!cube) throw this.fail("NOT_FOUND", `El cubo de la función «${rec.NOMBRE}» ya no existe.`);
        const config = F.safeParse(rec.CONFIG_JSON, F.defaultConfig(rec.TIPO, cube));
        // valores: por nombre; una lista va como select-options (varios valores) o se queda con el primero
        const values = {};
        F.flatVars(F.runScreen).forEach(v => {
            const k = Object.keys(given || {}).find(x => x.toUpperCase() === String(v.name).toUpperCase());
            let val = k === undefined ? "" : given[k];
            const multi = v.selectMode && v.selectMode !== "unico";
            if (multi && val && Array.isArray(val.rows))      // select-options tal cual (bloque «Función de Planning»)
                values[v.name] = val.rows.filter(r => (r.low || "").toString().trim() !== "").map(r => ({
                    sign: r.sign === "E" ? "E" : "I", option: r.option || "EQ", low: String(r.low || ""), high: F.selOptNeedsHigh(r.option) ? String(r.high || "") : "" }));
            else if (multi) values[v.name] = (Array.isArray(val) ? val : (val === "" || val == null ? [] : [val])).map(x => ({ sign: "I", option: "EQ", low: String(x), high: "" }));
            else values[v.name] = Array.isArray(val) ? (val.length ? String(val[0]) : "") : (val == null ? "" : val);
        });
        const sql = rec.TIPO === "FORMULA"
            ? await F.buildFormulaSql(project, cube, config, values, F.runScreen)
            : F.buildFunctionSql(rec, cube, config, values);
        if (!sql) {
            if (rec.TIPO === "FORMULA") {                                       // ningún SELECT devuelve filas: nada que grabar
                if (opt.wait === false) throw this.fail("NOTHING", "Ningún SELECT de la fórmula devuelve filas: no hay nada que grabar.");
                return { runId: null, saved: false };
            }
            throw this.fail("BAD_INPUT", `No se ha podido generar el SQL de «${rec.NOMBRE}»: revisa sus medidas y variables.`);
        }
        const runId = Provider.newId();
        const q = (s) => String(s).replace(/\\/g, "\\\\").replace(/'/g, "\\'").replace(/\r/g, "\\r").replace(/\n/g, "\\n");
        await Provider.runQuery(`INSERT INTO ${Provider.qualifyControl(F.RUN_TABLE)}
            (RUN_ID, PROYECTO_ID, FUNCION_ID, ESTADO, SQL_TEXT, VARIABLES_JSON, USUARIO, FECHA_INICIO)
            VALUES ('${Provider.esc(runId)}', '${Provider.esc(project.PROYECTO_ID)}', '${Provider.esc(ref)}',
                    'EN_CURSO', '${q(sql)}', '${q(JSON.stringify(values))}', ${Provider.currentUserExpr()}, CURRENT_TIMESTAMP())`);
        if (opt.wait === false) {                 // el bloque sigue la ejecución con fn.status
            F.runInBackground(runId, sql);
            return { runId, name: rec.NOMBRE };
        }
        await F.runInBackground(runId, sql);      // espera; deja OK o ERROR en FUNCIONES_RUNS
        const st = await Provider.runQuery(`SELECT ESTADO, MENSAJE FROM ${Provider.qualifyControl(F.RUN_TABLE)} WHERE RUN_ID = '${Provider.esc(runId)}'`);
        const r = st[0] || {};
        if (r.ESTADO !== "OK") throw this.fail("RUN_FAILED", `La función «${rec.NOMBRE}» ha fallado: ${r.MENSAJE || "error desconocido"}`);
        return { runId, saved: true };
    },

    async handle(project, op, p) {
        if (!project) throw this.fail("BAD_INPUT", "No hay ningún proyecto seleccionado.");
        p = p || {};
        try {
            switch (op) {
                case "fn.list": return await this.list(project);
                case "fn.describe": return await this.describe(project, p.ref);
                case "fn.run": return await this.run(project, p.ref, p.values || {});
                case "fn.start": return await this.start(project, p.ref, p.values || {}, p.sel);
                case "fn.status": return await this.status(project, p.ref);
                default: throw this.fail("NOT_AVAILABLE", "Esta función todavía no está disponible.");
            }
        } catch (err) {
            throw Informes.asError(err);
        }
    }
};

window.InformesFunciones = InformesFunciones;
