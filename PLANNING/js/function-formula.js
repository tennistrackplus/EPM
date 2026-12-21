/**
 * ============================================================
 * DRACO PLANNING — FUNCIÓN «FÓRMULA» (SQL sobre el cubo)
 * ============================================================
 * Cada línea dice DÓNDE se graba (izquierda) y DE DÓNDE sale el valor (un SELECT):
 *
 *   [ZRIAC, ESCENARIO=REAL, SEGMENTO=@SEGMENTO] =
 *   SELECT SOCIEDAD, PERIODO, BIC_ZCEPGN, DATE_DIFF(FECHA_FIN, FECHA_INI, DAY) AS VALOR
 *   FROM DRACO_POC.V_CONTRATOS
 *   WHERE PERIODO = @PERIODO
 *
 * - Izquierda: la medida destino y valores fijos de dimensiones (texto, 'texto' o @VARIABLE de la pantalla).
 * - SELECT: devuelve el resto de dimensiones del cubo con sus nombres y la columna VALOR (o el nombre de la medida).
 *   Una dimensión que no está ni a la izquierda ni en el SELECT se graba NULL.
 *   {CUBO} es el propio cubo ya sumado (para leer otra combinación). @VARIABLE: valor de la pantalla de variables.
 * - Se graba la DIFERENCIA con lo que ya hay en cada combinación (el cubo suma filas): el resultado queda igual a VALOR.
 *   Las combinaciones que no devuelve el SELECT no se tocan.
 * - Todas las líneas van en una transacción de BigQuery: se graba todo o nada.
 */
const FunctionFormula = {
    fail(msg) { const e = new Error(msg); e.code = "FORMULA"; return e; },

    /** Texto -> [{ line, measure, fixed: [{name, raw}], select }] */
    parse(text) {
        const src = String(text || "").replace(/\r\n?/g, "\n");
        // quita comentarios de línea "--" fuera de comillas
        const clean = src.split("\n").map(l => {
            let q = null;
            for (let i = 0; i < l.length; i++) {
                const ch = l[i];
                if (q) { if (ch === q && l[i - 1] !== "\\") q = null; continue; }
                if (ch === "'" || ch === '"' || ch === "`") { q = ch; continue; }
                if (ch === "-" && l[i + 1] === "-") return l.slice(0, i);
            }
            return l;
        });
        // cada fórmula empieza en una línea por «[»; la parte entre corchetes puede ocupar varias líneas
        const full = clean.join("\n"), out = [];
        const re = /(^|\n)[ \t]*\[([^\]]*)\][ \t]*=/g;
        const starts = [];
        let m;
        while ((m = re.exec(full))) starts.push({ at: m.index + m[1].length, end: re.lastIndex, lhs: m[2] });
        const lineAt = (i) => full.slice(0, i).split("\n").length;
        const before = full.slice(0, starts.length ? starts[0].at : full.length);
        if (before.trim()) throw this.fail(`Línea ${lineAt(full.indexOf(before.trim()))}: cada fórmula empieza por [MEDIDA, DIMENSIÓN=valor, …] = SELECT …`);
        starts.forEach((st, i) => out.push({ line: lineAt(st.at), lhs: st.lhs.replace(/\s+/g, " "), select: full.slice(st.end, i + 1 < starts.length ? starts[i + 1].at : full.length) }));
        if (!out.length) throw this.fail("La fórmula está vacía. Escribe, por ejemplo: [MEDIDA, ESCENARIO=REAL] = SELECT … AS VALOR FROM …");
        return out.map(s => {
            const parts = s.lhs.split(",").map(x => x.trim()).filter(Boolean);
            if (!parts.length) throw this.fail(`Línea ${s.line}: falta la medida entre corchetes.`);
            const measure = parts[0];
            if (measure.indexOf("=") >= 0) throw this.fail(`Línea ${s.line}: lo primero entre corchetes es la medida destino (sin «=»).`);
            const fixed = parts.slice(1).map(p => {
                const k = p.indexOf("=");
                if (k <= 0) throw this.fail(`Línea ${s.line}: «${p}» debe ser DIMENSIÓN=valor.`);
                return { name: p.slice(0, k).trim(), raw: p.slice(k + 1).trim() };
            });
            const select = s.select.trim().replace(/;\s*$/, "").trim();
            if (!/^(select|with)\b/i.test(select)) throw this.fail(`Línea ${s.line}: después del «=» va un SELECT.`);
            return { line: s.line, measure, fixed, select };
        });
    },

    NUM_TYPES: /^(NUMBER|NUMERIC|BIGNUMERIC|DECIMAL|INTEGER|INT|INT64|FLOAT|FLOAT64|DOUBLE)$/i,

    /** Tipo de BigQuery de una medida del cubo (para grabar la diferencia con su tipo) */
    sqlType(t) {
        const u = String(t || "").toUpperCase();
        if (/BIGNUMERIC/.test(u)) return "BIGNUMERIC";
        if (/NUMERIC|DECIMAL/.test(u)) return "NUMERIC";
        if (/^(INT|INTEGER|INT64)$/.test(u)) return "INT64";
        return "FLOAT64";
    },

    /** Literal SQL de una variable de la pantalla (lista de valores -> ('a', 'b') para usar con IN). */
    varLiteral(name, values, types) {
        const key = Object.keys(values || {}).find(k => k.toUpperCase() === String(name).toUpperCase());
        if (key === undefined) return null;
        let v = values[key];
        const num = this.NUM_TYPES.test(String((types || {})[key] || ""));
        const lit = (x) => {
            const s = String(x == null ? "" : x);
            if (num) { if (!/^-?\d+(\.\d+)?$/.test(s.trim())) throw this.fail(`La variable @${key} debe ser un número («${s}»).`); return s.trim(); }
            return "'" + Provider.esc(s) + "'";
        };
        if (Array.isArray(v)) {
            const vals = v.filter(r => r && r.sign !== "E" && (!r.option || r.option === "EQ") && String(r.low || "") !== "").map(r => r.low);
            if (!vals.length) throw this.fail(`La variable @${key} no tiene valor.`);
            return vals.length === 1 ? lit(vals[0]) : "(" + vals.map(lit).join(", ") + ")";
        }
        if (v === true || v === false) return v ? "TRUE" : "FALSE";
        if (v === undefined || v === null || String(v) === "") throw this.fail(`La variable @${key} no tiene valor.`);
        return lit(v);
    },

    /** Sustituye @VARIABLE (fuera de comillas) por su literal. Deja @@sistema y nombres que no son variables. */
    substVars(sql, values, types) {
        let out = "", q = null;
        for (let i = 0; i < sql.length; i++) {
            const ch = sql[i];
            if (q) { out += ch; if (ch === q && sql[i - 1] !== "\\") q = null; continue; }
            if (ch === "'" || ch === '"' || ch === "`") { q = ch; out += ch; continue; }
            if (ch === "@" && sql[i + 1] !== "@" && sql[i - 1] !== "@") {
                const m = /^[A-Za-z_][A-Za-z0-9_]*/.exec(sql.slice(i + 1));
                if (m) {
                    const lit = this.varLiteral(m[0], values, types);
                    if (lit !== null) { out += lit; i += m[0].length; continue; }
                }
            }
            out += ch;
        }
        return out;
    },

    /**
     * SQL (script con transacción) para una fórmula. cube: { table (cualificada), dims: [{colId, name}], measures: [{name}] }.
     * Es asíncrona: consulta una fila de cada SELECT para saber qué columnas devuelve.
     * Devuelve { sql, skipped: [líneas sin filas] } o sql null si ninguna línea devuelve nada.
     */
    async compile(cube, text, values, types, opts) {
        const additive = !!(opts && opts.additive);   // «Solo insertar»: se graba VALOR tal cual (se suma a lo que haya)
        const up = (s) => String(s || "").toUpperCase();
        const dims = cube.dims || [];
        // tipo de cada columna del cubo (INFORMATION_SCHEMA): fijos, NULL y columnas del SELECT se convierten a él
        const colType = (c) => (cube.colTypes || {})[up(c)] || "";
        const asType = (expr, c) => { const t = colType(c); return t ? `CAST(${expr} AS ${t})` : expr; };
        const dimOf = (n) => dims.find(d => up(d.colId) === up(n) || up(d.name) === up(n));
        const cuboSql = "(SELECT " + dims.map(d => d.colId).join(", ")
            + (dims.length ? ", " : "") + (cube.measures || []).map(m => `SUM(${m.name}) AS ${m.name}`).join(", ")
            + ` FROM ${cube.table}` + (dims.length ? " GROUP BY " + dims.map(d => d.colId).join(", ") : "") + ")";
        const stmts = [], skipped = [];
        for (const f of this.parse(text)) {
            const meas = (cube.measures || []).find(m => up(m.name) === up(f.measure));
            if (!meas) throw this.fail(`Línea ${f.line}: «${f.measure}» no es una medida del cubo (hay: ${(cube.measures || []).map(m => m.name).join(", ")}).`);
            const fixed = {};
            f.fixed.forEach(x => {
                const d = dimOf(x.name);
                if (!d) throw this.fail(`Línea ${f.line}: «${x.name}» no es una dimensión del cubo.`);
                let raw = x.raw;
                if (/^@[A-Za-z_]\w*$/.test(raw)) {
                    const lit = this.varLiteral(raw.slice(1), values, types);
                    if (lit === null) throw this.fail(`Línea ${f.line}: la variable ${raw} no está en la pantalla de la función.`);
                    if (/^\(/.test(lit)) throw this.fail(`Línea ${f.line}: ${raw} tiene varios valores; a la izquierda va uno solo.`);
                    fixed[d.colId] = lit;
                } else {
                    raw = raw.replace(/^'(.*)'$/s, "$1").replace(/^"(.*)"$/s, "$1");
                    if (raw === "") throw this.fail(`Línea ${f.line}: falta el valor de ${x.name}.`);
                    fixed[d.colId] = "'" + Provider.esc(raw) + "'";
                }
            });
            const sel = this.substVars(f.select.split("{CUBO}").join(cuboSql), values, types);
            // qué columnas devuelve el SELECT (una fila basta; sin filas no hay nada que grabar)
            let probe;
            try { probe = await Provider.runQuery(`SELECT * FROM (\n${sel}\n) LIMIT 1`); }
            catch (e) { throw this.fail(`Línea ${f.line}: el SELECT no se puede ejecutar: ${e.message || e}`); }
            if (!probe || !probe.length) { skipped.push(f.line); continue; }
            const cols = Object.keys(probe[0]);
            const col = (n) => cols.find(c => up(c) === up(n));
            const valCol = col("VALOR") || col(meas.name);
            if (!valCol) throw this.fail(`Línea ${f.line}: el SELECT tiene que devolver la columna VALOR (o ${meas.name}).`);
            const dimExpr = dims.map(d => {
                if (fixed[d.colId] !== undefined) return `${asType(fixed[d.colId], d.colId)} AS ${d.colId}`;
                const c = col(d.colId) || col(d.name);
                return c ? `${asType("s.`" + c + "`", d.colId)} AS ${d.colId}` : `${asType("NULL", d.colId)} AS ${d.colId}`;
            });
            const n = dims.length;
            const fixedWhere = Object.keys(fixed).map(c => `${c} = ${asType(fixed[c], c)}`);
            const on = dims.map(d => `S.${d.colId} IS NOT DISTINCT FROM C.${d.colId}`).join(" AND ") || "TRUE";
            const grp = n ? " GROUP BY " + dims.map((d, i) => i + 1).join(", ") : "";
            if (additive) {
                stmts.push(
                    `-- línea ${f.line}: ${meas.name} (solo insertar)\n`
                    + `INSERT INTO ${cube.table} (${dims.map(d => d.colId).concat([meas.name]).join(", ")})\n`
                    + `SELECT ${dimExpr.concat([`CAST(SUM(s.\`${valCol}\`) AS ${this.sqlType(meas.type)})`]).join(", ")}\n  FROM (\n${sel}\n  ) s${grp}\n`
                    + `HAVING SUM(s.\`${valCol}\`) IS NOT NULL AND SUM(s.\`${valCol}\`) != 0`);
                continue;
            }
            stmts.push(
                `-- línea ${f.line}: ${meas.name}\n`
                + `INSERT INTO ${cube.table} (${dims.map(d => d.colId).concat([meas.name]).join(", ")})\n`
                + `WITH S AS (\n  SELECT ${dimExpr.concat([`SUM(s.\`${valCol}\`) AS V`]).join(", ")}\n  FROM (\n${sel}\n  ) s${grp}\n),\n`
                + `C AS (\n  SELECT ${dims.map(d => d.colId).concat([`SUM(${meas.name}) AS V`]).join(", ")}\n  FROM ${cube.table}`
                + (fixedWhere.length ? `\n  WHERE ${fixedWhere.join(" AND ")}` : "") + (n ? `\n  GROUP BY ${dims.map(d => d.colId).join(", ")}` : "") + `\n)\n`
                + `SELECT ${dims.map(d => "S." + d.colId).concat([`CAST(S.V - IFNULL(C.V, 0) AS ${this.sqlType(meas.type)})`]).join(", ")}\n`
                + `FROM S LEFT JOIN C ON ${on}\n`
                + `WHERE S.V IS NOT NULL AND ABS(S.V - IFNULL(C.V, 0)) > 1e-9`);
        }
        if (!stmts.length) return { sql: null, skipped };
        return { sql: "BEGIN TRANSACTION;\n\n" + stmts.join(";\n\n") + ";\n\nCOMMIT TRANSACTION;", skipped };
    }
};

window.FunctionFormula = FunctionFormula;
