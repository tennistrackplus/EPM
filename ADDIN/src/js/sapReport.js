/**
 * ============================================================
 * EPM ADD-IN — INFORMES SOBRE MODELOS DE SAP: MDX EN LUGAR DE SQL
 * ============================================================
 * El informe se diseña y se pinta exactamente igual que con BigQuery. Solo
 * cambian dos puntos del motor (commands.js / excelService.js):
 *
 *  1) buildSQL(): si el modelo semántico activo es de SAP, en vez del SQL
 *     devuelve un objeto { sapMdx: true, text, plan } (buildQuery).
 *  2) Ejecución: ese objeto se ejecuta como MDX contra el servicio SICF
 *     (execute) y el resultado se devuelve con EL MISMO FORMATO de texto que
 *     el SQL final de un informe dinámico:
 *         ROW_ID, COLUMN_ID, campos de Columns, campos de Rows, medidas
 *     (ROW_ID / COLUMN_ID = DENSE_RANK por los campos de cada eje, con su
 *     orden), así que jsonTo3MatricesCore lo pinta sin cambios.
 *  3) Valores de un campo (filtros, buscador de miembros): el
 *     «SELECT DISTINCT campo FROM …» que genera excelService se responde con
 *     los miembros de la característica (maybeMemberQuery).
 *
 * Correspondencia de atributos (ver S4.buildSemanticModel):
 *   <DIM>      -> clave del miembro (de su nombre único [dim].[CLAVE])
 *   <DIM>_TXT  -> texto del miembro (MEMBER_CAPTION)
 * Filtros: por clave o por texto (el texto se traduce a claves con la lista
 * de miembros). Si la característica está en un eje se restringe su
 * conjunto; si no, va al WHERE (un miembro) o a un miembro AGGREGATE.
 *
 * Variables de la query: la primera vez que se actualiza un informe se
 * copian los valores por defecto del modelo y quedan CONGELADOS para ese
 * informe (SapStore, ver js/sapStore.js).
 *
 * Pendiente: informes fijos/híbridos, jerarquías de SAP en los ejes,
 * subtotales, cálculos entre miembros y atributos de navegación.
 */
(function () {

    const U = (v) => String(v === null || v === undefined ? "" : v).trim().toUpperCase();

    // -----------------------------------------------------------------
    // Modelo
    // -----------------------------------------------------------------
    function activeModel() {
        try {
            const sms = window.SemanticModelStore;
            const name = sms && sms.getActiveModelName ? sms.getActiveModelName() : "";
            const model = name ? sms.getModel(name) : null;
            return model && model.source === "sap" ? { name, model } : null;
        } catch (e) { return null; }
    }

    function isActive() { return !!activeModel(); }

    function dimFields(model) {
        return (model.fields || []).filter(f => f && f.type === "DIMENSION" && f.sap && f.sap.dim);
    }

    function findDim(model, dimName) {
        return dimFields(model).find(f => U(f.name) === U(dimName)) || null;
    }

    function findAttr(dimField, attrName) {
        return ((dimField && dimField.attributes) || []).find(a => U(a.name) === U(attrName)) || null;
    }

    function findAttrAnywhere(model, attrName) {
        for (const f of dimFields(model)) {
            const a = findAttr(f, attrName);
            if (a) return { dim: f, attr: a };
        }
        return null;
    }

    function measureUnam(model, name) {
        const f = (model.fields || []).find(x => x && x.type === "MEASURE" && U(x.name) === U(name));
        return f && f.sap ? f.sap.measure : "";
    }

    // Clave del miembro: lo de dentro del último [...] de su nombre único
    function keyOf(uniqueName) {
        const m = /\.\[((?:[^\]]|\]\])*)\]$/.exec(String(uniqueName || ""));
        return m ? m[1].replace(/\]\]/g, "]") : String(uniqueName || "");
    }

    function memberRef(dimUnam, key) {
        return dimUnam + ".[" + String(key).replace(/\]/g, "]]") + "]";
    }

    function attrKind(attr) {
        return (attr && attr.sap && attr.sap.kind) || "key";
    }

    // -----------------------------------------------------------------
    // Plan (sale de ReportState, el mismo estado que usa buildSQL)
    // -----------------------------------------------------------------
    function makePlan(model) {
        const axisField = (f, axis) => {
            const attrName = f.SqlAttr || f.AttributeName;
            const dim = findDim(model, f.Dimension);
            if (!dim) throw new Error(`SAP: la dimensión «${f.Dimension}» no está en el modelo.`);
            const attr = findAttr(dim, attrName);
            if (!attr) throw new Error(`SAP: el campo «${attrName}» no es un atributo de «${f.Dimension}».`);
            if (attrKind(attr) === "prop") throw new Error(`SAP: el atributo «${attr.alias || attr.name}» todavía no se puede usar en informes (solo clave y texto).`);
            const out = { axis, dim: dim.sap.dim, kind: attrKind(attr), desc: f.Sort === "DESC" };
            if (out.kind === "hlevel" || out.kind === "htext") {
                const h = (dim.hierarchies || []).find(x => x.sap && x.sap.hry === attr.sap.hry);
                if (!h) throw new Error(`SAP: no se encuentra la jerarquía de «${attr.alias || attr.name}».`);
                out.hry = h.sap.hry;
                out.levels = h.sap.levels;          // nombres únicos de los niveles 1..n
                out.level = attr.sap.level;         // nivel (1..n) de este campo
            }
            return out;
        };
        const cols = (ReportState.Columns || []).map(f => axisField(f, "C"));
        const rows = (ReportState.Rows || []).map(f => axisField(f, "R"));

        const dims = [];
        [...cols, ...rows].forEach(a => { if (!dims.includes(a.dim)) dims.push(a.dim); });

        // Características mostradas con jerarquía: hasta qué nivel se piden
        const hier = {};
        [...cols, ...rows].forEach(a => {
            if (a.kind !== "hlevel" && a.kind !== "htext") return;
            const h = hier[a.dim] || (hier[a.dim] = { hry: a.hry, levels: a.levels, maxLevel: 0 });
            if (h.hry !== a.hry) throw new Error("SAP: no se pueden usar dos jerarquías de la misma característica en un informe.");
            h.maxLevel = Math.max(h.maxLevel, a.level);
        });
        [...cols, ...rows].forEach(a => {
            if (hier[a.dim] && a.kind !== "hlevel" && a.kind !== "htext") {
                throw new Error("SAP: una característica no puede ir a la vez con jerarquía y como campo suelto en el mismo informe.");
            }
        });

        const measures = (ReportState.Measures || []).map(m => {
            const u = measureUnam(model, m.Name);
            if (!u) throw new Error(`SAP: la medida «${m.Name}» no es un ratio de la query.`);
            return u;
        });

        const filters = [];
        (ReportState.Filters || []).forEach(f => {
            if (!f || String(f.Value || "").trim() === "") return;
            const dim = findDim(model, f.Dimension);
            if (!dim) return;
            const attr = findAttr(dim, f.AttributeName);
            if (!attr) throw new Error(`SAP: no se puede filtrar por «${f.AttributeName}» (jerarquías de Draco no disponibles en SAP).`);
            const kind = attrKind(attr);
            if (kind === "prop") throw new Error(`SAP: todavía no se puede filtrar por el atributo «${attr.alias || attr.name}».`);
            if (kind === "hlevel" || kind === "htext") throw new Error(`SAP: todavía no se puede filtrar por nodos de jerarquía («${attr.alias || attr.name}»). Filtra por la característica.`);
            const parsed = (typeof parseStoredFilterValue === "function") ? parseStoredFilterValue(f.Value) : null;
            if (!parsed) return;
            const itemVal = (it) => (it && typeof it === "object") ? (it.value !== undefined ? it.value : it.display) : it;
            let include = [], exclude = [];
            if (parsed.mode === "values" || parsed.mode === "mixed") {
                (parsed.include === false ? exclude : include).push(...(parsed.values || []));
            } else {
                include.push(...(parsed.values || []), ...(parsed.items || []).map(itemVal));
                exclude.push(...(parsed.excludeValues || []), ...(parsed.excludeItems || []).map(itemVal));
            }
            if ((parsed.ranges && parsed.ranges.length) || (parsed.excludeRanges && parsed.excludeRanges.length) || parsed.mode === "range") {
                throw new Error(`SAP: los filtros por rango todavía no están disponibles («${f.AttributeName}»). Usa una lista de valores.`);
            }
            include = include.map(String).filter(v => v.trim() !== "");
            exclude = exclude.map(String).filter(v => v.trim() !== "");
            if (include.length || exclude.length) filters.push({ dim: dim.sap.dim, kind, include, exclude, label: f.AttributeName });
        });

        return { cols, rows, dims, measures, filters, hier };
    }

    // -----------------------------------------------------------------
    // MDX
    // -----------------------------------------------------------------
    function sapVariablesClause(vars) {
        const parts = (vars || [])
            .filter(v => v && v.defaultValue)
            .map(v => `  ${v.name} INCLUDING '${String(v.defaultValue).replace(/'/g, "''")}'`);
        return parts.length ? "\nSAP VARIABLES\n" + parts.join("\n") : "";
    }

    /** Claves de un filtro (los textos se traducen con captionMaps[dim]: TEXTO -> [claves]) */
    function filterKeys(flt, values, captionMaps) {
        if (flt.kind !== "text") return values;
        const map = captionMaps && captionMaps[flt.dim];
        if (!map) return values;   // sin traducir (solo en la vista previa del SQL)
        const out = [];
        values.forEach(v => (map.get(U(v)) || []).forEach(k => out.push(k)));
        return out;
    }

    function buildMdx(model, plan, captionMaps, variables) {
        const cube = (model.sap && model.sap.cube) || "";
        const withs = [];
        const slicer = [];

        const setFor = (dim) => {
            const h = plan.hier && plan.hier[dim];
            if (h) {
                if (plan.filters.some(f => f.dim === dim)) {
                    throw new Error("SAP: todavía no se puede filtrar una característica que va con jerarquía en el informe.");
                }
                // Nodos de los niveles 1..maxLevel: cada nodo trae ya su valor agregado (subtotal)
                const lv = [];
                for (let i = 1; i <= h.maxLevel; i++) {
                    const u = (h.levels && h.levels[i - 1]) || (dim + ".[LEVEL" + String(i).padStart(2, "0") + "]");
                    lv.push(u + ".MEMBERS");
                }
                return lv.length === 1 ? lv[0] : "{" + lv.join(", ") + "}";
            }
            let set = dim + ".[LEVEL01].MEMBERS";
            plan.filters.filter(f => f.dim === dim).forEach(f => {
                const inc = filterKeys(f, f.include, captionMaps);
                const exc = filterKeys(f, f.exclude, captionMaps);
                if (f.include.length) set = "{" + (inc.length ? inc.map(k => memberRef(dim, k)).join(", ") : "") + "}";
                if (exc.length) set = "EXCEPT(" + set + ", {" + exc.map(k => memberRef(dim, k)).join(", ") + "})";
            });
            return set;
        };

        // Filtros de características que no están en los ejes
        let nCalc = 0;
        const offAxis = Array.from(new Set(plan.filters.filter(f => !plan.dims.includes(f.dim)).map(f => f.dim)));
        offAxis.forEach(dim => {
            const fs = plan.filters.filter(f => f.dim === dim);
            const onlyOne = fs.length === 1 && !fs[0].exclude.length && filterKeys(fs[0], fs[0].include, captionMaps).length === 1;
            if (onlyOne) {
                slicer.push(memberRef(dim, filterKeys(fs[0], fs[0].include, captionMaps)[0]));
            } else {
                const name = dim + ".[DRACO_F" + (++nCalc) + "]";
                withs.push(`  MEMBER ${name} AS 'AGGREGATE(${setFor(dim)})'`);
                slicer.push(name);
            }
        });

        const measures = plan.measures.length ? plan.measures : [firstMeasure(model)];
        let rowsExpr = "";
        plan.dims.forEach(dim => { rowsExpr = rowsExpr ? `CROSSJOIN(${rowsExpr}, ${setFor(dim)})` : setFor(dim); });

        let mdx = withs.length ? "WITH\n" + withs.join("\n") + "\n" : "";
        mdx += "SELECT\n  NON EMPTY {" + measures.join(", ") + "} ON COLUMNS";
        if (rowsExpr) mdx += ",\n  NON EMPTY " + rowsExpr + "\n    DIMENSION PROPERTIES MEMBER_CAPTION ON ROWS";
        mdx += "\nFROM [" + cube + "]";
        if (slicer.length) mdx += "\nWHERE (" + slicer.join(", ") + ")";
        mdx += sapVariablesClause(variables);
        return mdx;
    }

    function firstMeasure(model) {
        const f = (model.fields || []).find(x => x && x.type === "MEASURE" && x.sap && x.sap.measure);
        if (!f) throw new Error("SAP: la query no tiene ratios.");
        return f.sap.measure;
    }

    // -----------------------------------------------------------------
    // Punto 1: buildSQL -> objeto MDX (síncrono)
    // -----------------------------------------------------------------
    function buildQuery() {
        const a = activeModel();
        if (!a) throw new Error("SAP: el modelo activo no es de SAP.");
        if (typeof hasAnySubtotalMarked === "function" && hasAnySubtotalMarked()) {
            console.warn("[Draco SAP] Los subtotales todavía no se calculan en informes de SAP: se ignoran.");
        }
        const plan = makePlan(a.model);
        const text = buildMdx(a.model, plan, null, (a.model.sap && a.model.sap.variables) || []);
        return {
            sapMdx: true,
            modelName: a.name,
            reportId: (typeof ReportState !== "undefined") ? ReportState.ReportId : null,
            plan,
            text,
            toString() { return this.text; }
        };
    }

    // -----------------------------------------------------------------
    // Sesión y variables congeladas
    // -----------------------------------------------------------------
    async function ensureSession(model) {
        const connId = model.sap && model.sap.connectionId;
        if (!window.S4 || !S4.getConnection(connId)) {
            throw new Error("SAP: la conexión de este modelo ya no existe. Vuelve a crearla en la pestaña Conexión y abre de nuevo la query.");
        }
        if (S4.isConnected(connId)) return connId;
        if (window.SapLogin && await SapLogin.ensure(connId)) return connId;
        throw new Error("SAP: no hay sesión. Conéctate en la pestaña Conexión.");
    }

    async function reportVariables(modelName, model, reportId) {
        const key = String(reportId === null || reportId === undefined ? "0" : reportId);
        let entry = window.SapStore ? SapStore.getReportVars(key) : null;
        if (!entry || entry.modelName !== modelName) {
            entry = {
                modelName,
                query: model.sap && model.sap.query,
                variables: JSON.parse(JSON.stringify((model.sap && model.sap.variables) || [])),
                frozenAt: new Date().toISOString()
            };
            if (window.SapStore) {
                try { await SapStore.saveReportVars(key, entry); } catch (e) { console.warn("[Draco SAP] No se pudieron guardar las variables del informe:", e); }
            }
        }
        const missing = entry.variables.filter(v => v.mandatory && !v.defaultValue);
        if (missing.length) {
            throw new Error("SAP: faltan valores para variables obligatorias: " + missing.map(v => v.caption || v.name).join(", ")
                + ". (La edición de variables llegará en la siguiente fase.)");
        }
        return entry.variables;
    }

    // Árbol de una jerarquía: NOMBRE_ÚNICO -> { unam, caption, parent, level }
    async function hierarchyTree(connId, model, dim, h) {
        const tree = new Map();
        for (let i = 1; i <= h.maxLevel; i++) {
            const lvl = (h.levels && h.levels[i - 1]) || (dim + ".[LEVEL" + String(i).padStart(2, "0") + "]");
            const members = await S4.members(connId, model.sap.query, dim, 100000, h.hry, lvl);
            (members || []).forEach(mb => {
                const unam = String(mb.mem_unam || "");
                if (!unam) return;
                tree.set(U(unam), { unam, caption: String(mb.mem_cap || mb.mem_caption || ""), parent: String(mb.parent_unam || ""), level: i });
            });
        }
        // Un padre que no está en los niveles pedidos (p. ej. el nodo «Todos») corta la rama
        tree.forEach(n => { if (n.parent && !tree.has(U(n.parent))) n.parent = ""; });
        if (![...tree.values()].some(n => n.parent) && h.maxLevel > 1) {
            console.warn("[Draco SAP] La jerarquía " + h.hry + " no trae padres (PARENT_UNAM): los niveles superiores saldrán vacíos.");
        }
        return tree;
    }

    // Texto (en mayúsculas) -> [claves] de una característica
    async function captionMap(connId, model, dim) {
        const members = await S4.members(connId, model.sap.query, dim, 50000);
        const map = new Map();
        (members || []).forEach(m => {
            const cap = U(m.mem_cap || m.mem_caption || "");
            const key = keyOf(m.mem_unam);
            if (!cap) return;
            if (!map.has(cap)) map.set(cap, []);
            map.get(cap).push(key);
        });
        return map;
    }

    // -----------------------------------------------------------------
    // Resultado con el formato de texto de BigQuery
    // -----------------------------------------------------------------
    // Mismo texto que BigQuery (y que rowsToPseudoBqJson de commands.js):
    // «"v": "valor"» CON espacio tras los dos puntos, porque los lectores del
    // motor (jsonTo3MatricesCore, árbol de miembros…) escanean el texto
    // buscando ese literal y cuentan con el espacio.
    function bqJson(names, rows) {
        const str = (v) => JSON.stringify(String(v));
        let out = '{"schema":{"fields":[' + names.map(n => '{"name":' + str(n) + '}').join(",") + ']},"rows":[';
        out += rows.map(r => '{"f":[' + r.map(v => (v === null || v === undefined) ? '{"v": null}' : '{"v": ' + str(v) + '}').join(",") + ']}').join(",");
        return out + "]}";
    }

    function cmpValues(a, b) {
        const an = a === null || a === undefined, bn = b === null || b === undefined;
        if (an || bn) return an && bn ? 0 : (an ? -1 : 1);
        const na = Number(a), nb = Number(b);
        if (a !== "" && b !== "" && isFinite(na) && isFinite(nb)) return na - nb;
        return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: "base" });
    }

    function denseRank(records, idxs, fields) {
        if (!fields.length) return records.map(() => 1);
        const keyOfRec = r => idxs.map(i => r[i]);
        const uniq = [];
        const seen = new Map();
        records.forEach(r => {
            const k = JSON.stringify(keyOfRec(r));
            if (!seen.has(k)) { seen.set(k, uniq.length); uniq.push(keyOfRec(r)); }
        });
        const order = uniq.map((v, i) => i).sort((x, y) => {
            for (let j = 0; j < fields.length; j++) {
                const c = cmpValues(uniq[x][j], uniq[y][j]);
                if (c !== 0) return fields[j].desc ? -c : c;
            }
            return 0;
        });
        const rank = new Map();
        order.forEach((u, pos) => rank.set(JSON.stringify(uniq[u]), pos + 1));
        return records.map(r => rank.get(JSON.stringify(keyOfRec(r))));
    }

    function toRecords(result, plan, trees) {
        const axis = n => {
            const ax = (result.axes || []).find(a => Number(a.axis) === n);
            return ax ? (ax.tuples || []).slice().sort((a, b) => a.ordinal - b.ordinal) : [];
        };
        const colTuples = axis(0);
        const nC = colTuples.length;
        const rowTuples = plan.dims.length ? axis(1) : [{ members: [] }];
        const cells = new Map((result.cells || []).map(c => [Number(c.ordinal), c]));
        const axisFields = [...plan.cols, ...plan.rows];
        const nMeas = plan.measures.length;

        // Posición de cada ratio pedido en el eje de columnas (NON EMPTY puede quitar alguno)
        const measIdx = plan.measures.map((u, k) => {
            const i = colTuples.findIndex(t => (t.members || []).some(m => U(m.uniqueName) === U(u)));
            return i >= 0 ? i : (nC === plan.measures.length ? k : -1);
        });

        // Miembro de cada dimensión dentro de la tupla. El BAPI no siempre
        // informa la dimensión del miembro, así que se prueba en este orden:
        // 1) campo dimension, 2) prefijo «[DIM].» del nombre único,
        // 3) posición (las tuplas siguen el orden del CROSSJOIN = plan.dims).
        const memberFor = (members, dim) => {
            const D = U(dim);
            let m = members.find(x => x && U(x.dimension) === D);
            if (m) return m;
            m = members.find(x => x && U(x.uniqueName || x.unique_name).startsWith(D + "."));
            if (m) return m;
            const pos = plan.dims.findIndex(d => U(d) === D);
            return (pos >= 0 && members.length === plan.dims.length) ? members[pos] : null;
        };

        if (rowTuples.length && plan.dims.length) {
            console.log("[Draco SAP] primera tupla de filas:", JSON.stringify(rowTuples[0]));
        }

        // Nivel f.level de la rama del miembro m (null si m está por encima)
        const hierValue = (m, f, tree) => {
            if (!m) return null;
            const unam = m.uniqueName || m.unique_name || "";
            const chain = [];   // del nivel 1 al del miembro
            let node = tree && tree.get(U(unam));
            if (node) {
                let guard = 0;
                while (node && guard++ < 50) { chain.unshift(node); node = node.parent ? tree.get(U(node.parent)) : null; }
            } else {
                // sin árbol: solo el propio miembro, en su nivel (LVL_NUMBER del eje)
                const lvl = Number(m.level) || 1;
                for (let i = 1; i < lvl; i++) chain.push(null);
                chain.push({ unam, caption: m.caption || "" });
            }
            const n = chain[f.level - 1];
            if (f.level > chain.length || !n) return null;
            return f.kind === "htext" ? (n.caption || keyOf(n.unam)) : keyOf(n.unam);
        };

        const records = [];
        rowTuples.forEach((t, ri) => {
            const members = t.members || [];
            const rec = axisFields.map(f => {
                const m = memberFor(members, f.dim);
                if (f.kind === "hlevel" || f.kind === "htext") return hierValue(m, f, trees && trees[f.dim]);
                if (!m) return "";
                const unam = m.uniqueName || m.unique_name || "";
                const cap = m.caption || "";
                if (f.kind === "text") return cap || keyOf(unam);
                return unam ? keyOf(unam) : cap;
            });
            for (let k = 0; k < nMeas; k++) {
                const ci = measIdx[k];
                const c = ci >= 0 ? cells.get(ci + ri * nC) : null;
                const raw = c ? String(c.value == null ? "" : c.value).trim() : "";
                const n = Number(raw);
                rec.push(raw !== "" && isFinite(n) ? n : null);
            }
            records.push(rec);
        });
        return records;
    }

    // -----------------------------------------------------------------
    // Punto 2: ejecutar el objeto MDX -> texto tipo BigQuery
    // -----------------------------------------------------------------
    async function execute(q) {
        const model = window.SemanticModelStore.getModel(q.modelName);
        if (!model || model.source !== "sap") throw new Error("SAP: el modelo «" + q.modelName + "» ya no existe.");
        const connId = await ensureSession(model);
        const variables = await reportVariables(q.modelName, model, q.reportId);

        const captionMaps = {};
        for (const f of q.plan.filters) {
            if (f.kind === "text" && !captionMaps[f.dim]) captionMaps[f.dim] = await captionMap(connId, model, f.dim);
        }
        const mdx = buildMdx(model, q.plan, captionMaps, variables);
        q.text = mdx;
        console.log("[Draco SAP] MDX ->\n" + mdx);

        const trees = {};
        for (const dim of Object.keys(q.plan.hier || {})) trees[dim] = await hierarchyTree(connId, model, dim, q.plan.hier[dim]);

        const result = await S4.runMdx(connId, mdx);
        const records = toRecords(result, q.plan, trees);

        const nCols = q.plan.cols.length, nRows = q.plan.rows.length;
        const colIdx = q.plan.cols.map((_, i) => i);
        const rowIdx = q.plan.rows.map((_, i) => nCols + i);
        // OJO (herencia del VBA, ver buildFinalSelect): ROW_ID sale de «Columns» y COLUMN_ID de «Rows»
        const rowIds = denseRank(records, colIdx, q.plan.cols);
        const colIds = denseRank(records, rowIdx, q.plan.rows);

        const out = records.map((r, i) => [rowIds[i], colIds[i], ...r]);
        out.sort((a, b) => (a[0] - b[0]) || (a[1] - b[1]));

        // Nombres de columna solo informativos (el pintado lee por posición).
        // Se sacan del plan y no de ReportState: con «Actualizar todos» las
        // consultas van en paralelo y ReportState puede ser ya de otro informe.
        const names = ["ROW_ID", "COLUMN_ID",
            ...q.plan.cols.map((_, i) => "C" + (i + 1)),
            ...q.plan.rows.map((_, i) => "R" + (i + 1)),
            ...q.plan.measures.map((_, i) => "M" + (i + 1))];
        return bqJson(names, out);
    }

    // -----------------------------------------------------------------
    // Punto 3: valores de un campo (SELECT DISTINCT … FROM …)
    // -----------------------------------------------------------------
    function splitSelectList(list) {
        const out = [];
        let depth = 0, cur = "";
        for (const ch of list) {
            if (ch === "(") depth++;
            if (ch === ")") depth--;
            if (ch === "," && depth === 0) { out.push(cur); cur = ""; } else cur += ch;
        }
        if (cur.trim()) out.push(cur);
        return out.map(x => x.trim()).filter(Boolean);
    }

    async function maybeMemberQuery(sql) {
        if (typeof sql !== "string") return null;
        const a = activeModel();
        if (!a) return null;
        const m = /^\s*SELECT\s+DISTINCT\s+([\s\S]+?)\s+FROM\s+/i.exec(sql);
        if (!m) return null;

        const cols = splitSelectList(m[1]).map(item => {
            const as = /^(.+?)\s+AS\s+([A-Za-z0-9_]+)$/i.exec(item);
            const expr = (as ? as[1] : item).trim().replace(/^[`"]|[`"]$/g, "");
            const name = as ? as[2] : expr;
            const hit = findAttrAnywhere(a.model, expr);
            if (!hit) throw new Error(`SAP: no se pueden leer los valores de «${expr}».`);
            if (attrKind(hit.attr) === "prop") throw new Error(`SAP: todavía no se pueden leer los valores del atributo «${hit.attr.alias || hit.attr.name}».`);
            return { name, dim: hit.dim.sap.dim, kind: attrKind(hit.attr), attr: hit.attr };
        });
        const dims = Array.from(new Set(cols.map(c => c.dim)));
        if (dims.length !== 1) throw new Error("SAP: solo se pueden listar valores de una característica a la vez.");

        const connId = await ensureSession(a.model);

        // Niveles de una jerarquía: una fila por nodo del nivel más bajo pedido, con su rama
        const hcols = cols.filter(c => c.kind === "hlevel" || c.kind === "htext");
        if (hcols.length) {
            if (hcols.length !== cols.length) throw new Error("SAP: no se pueden mezclar niveles de jerarquía con otros campos.");
            const hry = hcols[0].attr.sap.hry;
            const dimField = findDim(a.model, (dimFields(a.model).find(f => f.sap.dim === dims[0]) || {}).name);
            const h = ((dimField && dimField.hierarchies) || []).find(x => x.sap && x.sap.hry === hry);
            if (!h) throw new Error("SAP: no se encuentra la jerarquía.");
            const maxLevel = Math.max(...hcols.map(c => c.attr.sap.level));
            const tree = await hierarchyTree(connId, a.model, dims[0], { hry, levels: h.sap.levels, maxLevel });
            const out = [];
            tree.forEach(n => {
                if (n.level !== maxLevel) return;
                const chain = [];
                let x = n, guard = 0;
                while (x && guard++ < 50) { chain.unshift(x); x = x.parent ? tree.get(U(x.parent)) : null; }
                out.push(hcols.map(c => {
                    const nd = chain[c.attr.sap.level - 1];
                    if (!nd) return null;
                    return c.kind === "htext" ? (nd.caption || keyOf(nd.unam)) : keyOf(nd.unam);
                }));
            });
            return bqJson(cols.map(c => c.name), out);
        }

        const members = await S4.members(connId, a.model.sap.query, dims[0], 50000);
        const seen = new Set();
        const rows = [];
        (members || []).forEach(mb => {
            const r = cols.map(c => c.kind === "text" ? String(mb.mem_cap || mb.mem_caption || "") : keyOf(mb.mem_unam));
            const k = JSON.stringify(r);
            if (seen.has(k)) return;
            seen.add(k);
            rows.push(r);
        });
        rows.sort((x, y) => cmpValues(x[0], y[0]));
        return bqJson(cols.map(c => c.name), rows);
    }

    /** «DIM|ATRIBUTO» que el taskpane no lista en un modelo de SAP (textos y niveles internos) */
    function hiddenAttributes(modelName) {
        try {
            const sms = window.SemanticModelStore;
            const name = modelName || (sms && sms.getActiveModelName && sms.getActiveModelName());
            const model = name ? sms.getModel(name) : null;
            if (!model || model.source !== "sap") return null;
            const out = new Set();
            dimFields(model).forEach(f => (f.attributes || []).forEach(a => {
                const k = attrKind(a);
                if (k === "text" || (a.sap && a.sap.internal)) out.add(U(f.name) + "|" + U(a.name));
            }));
            return out;
        } catch (e) { return null; }
    }

    /** Informes fijos / híbridos: aún no (se avisa claro en vez de lanzar SQL contra SAP) */
    function assertDynamicOnly(kind) {
        if (isActive()) {
            throw new Error(`SAP: de momento los informes sobre queries de SAP solo pueden ser dinámicos (este es ${kind}).`);
        }
    }

    window.DracoSapReport = { isActive, buildQuery, execute, maybeMemberQuery, assertDynamicOnly, hiddenAttributes, _buildMdx: buildMdx, _makePlan: makePlan, _toRecords: toRecords, _keyOf: keyOf };
})();
