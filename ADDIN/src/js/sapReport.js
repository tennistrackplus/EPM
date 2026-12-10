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

    // Jerarquía de SAP por su nombre MDX ([CARACT(30) JERARQUÍA]) -> característica a la que pertenece
    function hryOwner(model, unam) {
        for (const f of dimFields(model)) {
            if ((f.attributes || []).some(a => a.sap && a.sap.hry === unam)) return f.sap.dim;
        }
        return null;
    }
    const isHryDim = (model, unam) => !!hryOwner(model, unam);
    const baseChar = (model, unam) => hryOwner(model, unam) || unam;

    // Campo del informe -> { dim (nombre MDX), kind (key|text|prop), sapOrder }.
    // Las jerarquías de SAP se consultan como una dimensión más: su nombre MDX y clave/texto.
    function sapTarget(dimField, attr) {
        const k = attrKind(attr);
        if (k === "hry" || k === "hrytxt") return { dim: attr.sap.hry, kind: k === "hry" ? "key" : "text", sapOrder: true };
        return { dim: dimField.sap.dim, kind: k, sapOrder: false };
    }
    const normUnam = v => U(v).replace(/\s+/g, " ");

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
            const t = sapTarget(dim, attr);
            return { axis, dim: t.dim, kind: t.kind, desc: f.Sort === "DESC", sapOrder: t.sapOrder, attrName: attr.name };
        };
        const cols = (ReportState.Columns || []).map(f => axisField(f, "C"));
        const rows = (ReportState.Rows || []).map(f => axisField(f, "R"));

        const dims = [];
        [...cols, ...rows].forEach(a => { if (!dims.includes(a.dim)) dims.push(a.dim); });
        const bases = new Map();
        dims.forEach(d => {
            const b = baseChar(model, d);
            if (bases.has(b)) throw new Error("SAP: no se puede poner en el mismo informe una característica y su jerarquía (o dos jerarquías de la misma característica).");
            bases.set(b, d);
        });

        const measures = (ReportState.Measures || []).map(m => {
            const u = measureUnam(model, m.Name);
            if (!u) throw new Error(`SAP: la medida «${m.Name}» no es un ratio de la query.`);
            return u;
        });

        const filters = readFilters(model);

        filters.forEach(f => {
            const ax = bases.get(baseChar(model, f.dim));
            if (ax && ax !== f.dim) throw new Error("SAP: no se puede filtrar por otra jerarquía (o por la característica) de una característica que ya está en el informe con otra vista. Filtra por la misma que tienes en filas o columnas.");
        });
        return { cols, rows, dims, measures, filters };
    }

    // Filtros del informe (ReportState.Filters) -> [{dim, kind, include, exclude, label}]
    // skipBase: características (nombre MDX base) cuyos filtros no se aplican (ejes Estáticos)
    function readFilters(model, skipBase) {
        const filters = [];
        (ReportState.Filters || []).forEach(f => {
            if (!f || String(f.Value || "").trim() === "") return;
            const dim = findDim(model, f.Dimension);
            if (!dim) return;
            const parsed = (typeof parseStoredFilterValue === "function") ? parseStoredFilterValue(f.Value) : null;
            if (!parsed) return;
            let attr = findAttr(dim, f.AttributeName);
            if (!attr) {
                // Filtro por una jerarquía de SAP (por su nombre): su atributo de nodos
                const h = (dim.hierarchies || []).find(x => U(x.name) === U(f.AttributeName));
                if (h && h.levels && h.levels[0]) attr = findAttr(dim, h.levels[0].attribute);
            }
            if (!attr) {
                // Filtro de jerarquía guardado sin atributo: cada nodo elegido lleva el suyo
                const it = [...(parsed.items || []), ...(parsed.excludeItems || [])].find(x => x && typeof x === "object" && x.attribute);
                if (it) attr = findAttr(dim, it.attribute);
            }
            if (!attr) throw new Error(`SAP: no se puede filtrar por «${f.AttributeName || f.Dimension}».`);
            const target = sapTarget(dim, attr);
            const kind = target.kind;
            if (kind === "prop") throw new Error(`SAP: todavía no se puede filtrar por el atributo «${attr.alias || attr.name}».`);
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
            if (include.length || exclude.length) filters.push({ dim: target.dim, kind, include, exclude, label: f.AttributeName });
        });
        return skipBase ? filters.filter(f => !skipBase.has(baseChar(model, f.dim))) : filters;
    }

    // -----------------------------------------------------------------
    // MDX
    // -----------------------------------------------------------------
    // Valores de una variable: values (editados en el popup) o el valor por defecto de la query
    function varValues(v) {
        if (!v) return [];
        if (Array.isArray(v.values)) return v.values.map(x => String(x)).filter(x => x !== "");
        return (v.defaultValue !== undefined && v.defaultValue !== null && String(v.defaultValue) !== "") ? [String(v.defaultValue)] : [];
    }

    function sapVariablesClause(vars) {
        const parts = [];
        (vars || []).forEach(v => varValues(v).forEach(val =>
            parts.push(`  ${v.name} INCLUDING '${String(val).replace(/'/g, "''")}'`)));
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
            const hry = isHryDim(model, dim);
            let set = hry ? dim + ".MEMBERS" : dim + ".[LEVEL01].MEMBERS";
            // En una jerarquía de SAP, elegir un nodo es elegir el nodo y todo lo que cuelga de él
            const ref = k => hry ? "DESCENDANTS(" + memberRef(dim, k) + ", 0, SELF_AND_AFTER)" : memberRef(dim, k);
            plan.filters.filter(f => f.dim === dim).forEach(f => {
                const inc = filterKeys(f, f.include, captionMaps);
                const exc = filterKeys(f, f.exclude, captionMaps);
                if (f.include.length) set = "{" + (inc.length ? inc.map(ref).join(", ") : "") + "}";
                if (exc.length) set = "EXCEPT(" + set + ", {" + exc.map(ref).join(", ") + "})";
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
                let set = setFor(dim);
                if (isHryDim(model, dim)) {
                    // Jerarquía fuera de los ejes: se agregan solo los nodos elegidos (cada nodo ya
                    // suma lo que cuelga de él; con sus descendientes se contaría dos veces)
                    if (fs.some(f => f.exclude.length)) throw new Error("SAP: excluir nodos de una jerarquía que no está en filas ni columnas todavía no está disponible. Elige los nodos que quieres.");
                    const keys = [];
                    fs.forEach(f => filterKeys(f, f.include, captionMaps).forEach(k => keys.push(k)));
                    set = "{" + keys.map(k => memberRef(dim, k)).join(", ") + "}";
                }
                const name = dim + ".[DRACO_F" + (++nCalc) + "]";
                withs.push(`  MEMBER ${name} AS 'AGGREGATE(${set})'`);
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
        const missing = entry.variables.filter(v => v.mandatory && !varValues(v).length);
        if (missing.length) {
            throw new Error("SAP: faltan valores para variables obligatorias: " + missing.map(v => v.caption || v.name).join(", ")
                + ". Haz doble clic en una variable de la zona Filtros para rellenarlas.");
        }
        return entry.variables;
    }

    // Texto (en mayúsculas) -> [claves] de una característica
    // Miembros de una dimensión: de una característica, por /members; de una
    // jerarquía de SAP, todos sus nodos con una MDX (.MEMBERS), en el orden de SAP.
    async function listMembers(connId, model, dim) {
        if (!isHryDim(model, dim)) return S4.members(connId, model.sap.query, dim, 50000);
        const mdx = "SELECT\n  {" + firstMeasure(model) + "} ON COLUMNS,\n  " + dim + ".MEMBERS\n    DIMENSION PROPERTIES MEMBER_CAPTION ON ROWS"
            + "\nFROM [" + ((model.sap && model.sap.cube) || "") + "]" + sapVariablesClause((model.sap && model.sap.variables) || []);
        const res = await S4.runMdx(connId, mdx);
        const ax = (res.axes || []).find(a => Number(a.axis) === 1);
        return ((ax && ax.tuples) || []).slice().sort((a, b) => a.ordinal - b.ordinal)
            .map(t => (t.members || [])[0]).filter(Boolean)
            .map(m => ({ mem_unam: m.uniqueName || m.unique_name || "", mem_cap: m.caption || "", level: Number(m.level) || 0 }));
    }

    async function captionMap(connId, model, dim) {
        const members = await listMembers(connId, model, dim);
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
        const na = Number(a), nb = Number(b);
        if (a !== "" && b !== "" && isFinite(na) && isFinite(nb)) return na - nb;
        return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: "base" });
    }

    function denseRank(records, idxs, fields) {
        if (!fields.length) return records.map(() => 1);
        // Jerarquías de SAP: en el orden en que SAP devuelve los nodos (padre y debajo sus hijos)
        const ord = records.sapOrder;
        const keyAt = (r, n) => idxs.map((i, j) => (fields[j].sapOrder && ord) ? ord[n][i] : r[i]);
        const uniq = [];
        const seen = new Map();
        const keys = records.map((r, n) => keyAt(r, n));
        keys.forEach(kv => {
            const k = JSON.stringify(kv);
            if (!seen.has(k)) { seen.set(k, uniq.length); uniq.push(kv); }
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
        return keys.map(kv => rank.get(JSON.stringify(kv)));
    }

    function toRecords(result, plan) {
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
            m = members.find(x => x && normUnam(x.uniqueName || x.unique_name).startsWith(normUnam(dim) + "."));
            if (m) return m;
            const pos = plan.dims.findIndex(d => U(d) === D);
            return (pos >= 0 && members.length === plan.dims.length) ? members[pos] : null;
        };

        if (rowTuples.length && plan.dims.length) {
            console.log("[Draco SAP] primera tupla de filas:", JSON.stringify(rowTuples[0]));
        }

        const records = [];
        const orders = [];          // por registro: posición en SAP del miembro de cada campo del eje
        const levels = [];          // por registro: nivel (LVL_NUMBER) del miembro de cada campo del eje
        const firstPos = new Map(); // dim|nombre único -> primera posición en el eje
        rowTuples.forEach((t, ri) => {
            const members = t.members || [];
            levels.push(axisFields.map(f => { const m = memberFor(members, f.dim); return m ? Number(m.level) || 0 : 0; }));
            orders.push(axisFields.map(f => {
                const m = memberFor(members, f.dim);
                const k = f.dim + "|" + (m ? (m.uniqueName || m.unique_name || m.caption || "") : "");
                if (!firstPos.has(k)) firstPos.set(k, ri);
                return firstPos.get(k);
            }));
            const rec = axisFields.map(f => {
                const m = memberFor(members, f.dim);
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
        records.sapOrder = orders;
        records.sapLevel = levels;
        return records;
    }

    // -----------------------------------------------------------------
    // Punto 2: ejecutar el objeto MDX -> texto tipo BigQuery
    // -----------------------------------------------------------------
    async function execute(q) {
        if (q.mode === "fixed") return executeFixed(q);
        if (q.mode === "hybrid") return executeHybrid(q);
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

        const result = await S4.runMdx(connId, mdx);
        const records = toRecords(result, q.plan);

        // Sangría de las jerarquías de SAP para el pintado: campo|valor -> nivel (desde 0)
        const indent = new Map();
        [...q.plan.cols, ...q.plan.rows].forEach((f, j) => {
            if (!f.sapOrder) return;
            const lv = records.map((r, n) => records.sapLevel[n][j]);
            const min = lv.length ? Math.min(...lv) : 0;
            records.forEach((r, n) => {
                const v = r[j];
                if (v === null || v === undefined || v === "") return;
                indent.set(U(f.attrName) + "|" + String(v), lv[n] - min);
            });
        });
        sapIndents.set(String(q.reportId), indent);

        // Árbol de cada jerarquía de SAP (para contraer/expandir): clave del nodo -> clave del padre.
        // Los nodos llegan en el orden de SAP (cada nodo y debajo sus hijos), así que el padre
        // de un nodo es el último nodo anterior de nivel menor.
        const parents = new Map();
        [...q.plan.cols, ...q.plan.rows].forEach((f, j) => {
            if (!f.sapOrder || f.kind !== "key") return;
            const nodes = new Map();   // clave -> { ord, level }
            records.forEach((r, n) => {
                const v = r[j];
                if (v === null || v === undefined || v === "" || nodes.has(String(v))) return;
                nodes.set(String(v), { ord: records.sapOrder[n][j], level: records.sapLevel[n][j] });
            });
            const sorted = [...nodes.entries()].sort((a, b) => a[1].ord - b[1].ord);
            const stack = [];
            const pm = new Map();
            sorted.forEach(([key, nd]) => {
                while (stack.length && stack[stack.length - 1].level >= nd.level) stack.pop();
                pm.set(key, stack.length ? stack[stack.length - 1].key : null);
                stack.push({ key, level: nd.level });
            });
            parents.set(U(f.attrName), pm);
            // El selector de miembros también usa estos niveles (por si su consulta sale de la caché)
            const lvm = memberLevels.get(f.dim) || new Map();
            nodes.forEach((nd, key) => { if (!lvm.has(key)) lvm.set(key, nd.level); });
            memberLevels.set(f.dim, lvm);
        });
        sapParents.set(String(q.reportId), parents);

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
            const t = sapTarget(hit.dim, hit.attr);
            return { name, dim: t.dim, kind: t.kind };
        });
        const dims = Array.from(new Set(cols.map(c => c.dim)));
        if (dims.length !== 1) throw new Error("SAP: solo se pueden listar valores de una característica a la vez.");

        const connId = await ensureSession(a.model);
        const members = await listMembers(connId, a.model, dims[0]);
        if (isHryDim(a.model, dims[0])) {
            const lv = new Map();
            (members || []).forEach(mb => lv.set(keyOf(mb.mem_unam), Number(mb.level) || 0));
            memberLevels.set(dims[0], lv);
        }
        const seen = new Set();
        const rows = [];
        (members || []).forEach(mb => {
            const r = cols.map(c => c.kind === "text" ? String(mb.mem_cap || mb.mem_caption || "") : keyOf(mb.mem_unam));
            const k = JSON.stringify(r);
            if (seen.has(k)) return;
            seen.add(k);
            rows.push(r);
        });
        if (!isHryDim(a.model, dims[0])) rows.sort((x, y) => cmpValues(x[0], y[0]));   // jerarquía: orden de SAP
        return bqJson(cols.map(c => c.name), rows);
    }

    // Nivel de cada nodo de las jerarquías de SAP leídas para el selector de miembros
    const memberLevels = new Map();   // nombre MDX de la jerarquía -> (clave -> nivel)

    /**
     * Selector de miembros (filterModal.js): en una jerarquía de SAP los nodos
     * llegan en una sola columna y en el orden de SAP; se les pone la
     * profundidad de su nivel para que el selector los pinte como árbol.
     */
    /**
     * Igual que applyTreeDepth, pero si falta el nivel de algún nodo (p. ej. la
     * lista de miembros salió de la caché de la sesión y solo conocemos los
     * niveles de lo que trajo el informe), lee antes la jerarquía completa.
     */
    async function ensureTreeDepth(dimName, items) {
        try {
            const a = activeModel();
            if (!a || !Array.isArray(items)) return;
            const dimField = findDim(a.model, dimName);
            if (!dimField) return;
            const hrys = (dimField.attributes || []).filter(at => at.sap && at.sap.kind === "hry").map(at => at.sap.hry);
            if (!hrys.length) return;
            const known = v => hrys.some(h => memberLevels.has(h) && memberLevels.get(h).has(String(v)));
            const missing = items.some(it => it && !it.calc && it.value !== undefined && !known(it.value));
            if (missing) {
                const connId = await ensureSession(a.model);
                for (const h of hrys) {
                    const hryAttr = (dimField.attributes || []).find(at => at.sap && at.sap.kind === "hry" && at.sap.hry === h);
                    if (!hryAttr || !items.some(it => U(it.attribute) === U(hryAttr.name) || U(it.attribute) === U(hryAttr.name + "_TXT"))) continue;
                    const members = await listMembers(connId, a.model, h);
                    const lv = memberLevels.get(h) || new Map();
                    (members || []).forEach(mb => lv.set(keyOf(mb.mem_unam), Number(mb.level) || 0));
                    memberLevels.set(h, lv);
                }
            }
        } catch (e) { console.warn("[Draco SAP] No se pudieron leer los niveles de la jerarquía:", e); }
        applyTreeDepth(dimName, items);
    }

    function applyTreeDepth(dimName, items) {
        try {
            const a = activeModel();
            if (!a || !Array.isArray(items)) return;
            const dimField = findDim(a.model, dimName);
            if (!dimField) return;
            const lvByAttr = new Map();
            (dimField.attributes || []).forEach(at => {
                if (at.sap && at.sap.kind === "hry" && memberLevels.has(at.sap.hry)) lvByAttr.set(U(at.name), memberLevels.get(at.sap.hry));
            });
            if (!lvByAttr.size) return;
            // Por el atributo del nodo; si la consulta lo trae con otro nombre, por la clave del nodo
            const allMaps = [...lvByAttr.values()];
            const levelOf = it => {
                const m = lvByAttr.get(U(it.attribute));
                if (m && m.has(String(it.value))) return m.get(String(it.value));
                for (const mm of allMaps) if (mm.has(String(it.value))) return mm.get(String(it.value));
                return undefined;
            };
            const hits = items.filter(it => it && !it.calc && levelOf(it) !== undefined);
            if (!hits.length) return;
            const levels = hits.map(levelOf);
            const known = levels.filter(l => l !== undefined);
            const min = known.length ? Math.min(...known) : 0;
            hits.forEach((it, i) => { if (levels[i] !== undefined) it.depth = levels[i] - min; });
        } catch (e) { console.warn("[Draco SAP] No se pudo pintar el árbol del selector:", e); }
    }

    // Sangrías y árboles del último refresco de cada informe (ver execute)
    const sapIndents = new Map();
    const sapParents = new Map();

    /**
     * Contraer/expandir un eje con una jerarquía de SAP (equivalente SAP de
     * filterAndCompactDracoAxis de commands.js, que saca el árbol de las
     * columnas de nivel; aquí la jerarquía es UNA columna y el árbol sale del
     * nivel y el orden de SAP). Devuelve null si el eje no tiene jerarquías de
     * SAP (se usa entonces la función de siempre). Mismo resultado:
     * { dict (renumerado 1..N), idMap (viejo -> nuevo), indicators (▾/▸) }.
     * Las filas se quedan en el orden de SAP.
     */
    function filterAndCompactAxis(reportId, dict, count, collapsedSet, flags, fields) {
        const trees = sapParents.get(String(reportId));
        if (!trees || !trees.size || !fields) return null;
        const clean = v => {
            let t = String(v === null || v === undefined ? "" : v).trim();
            if (t.length > 1 && t[0] === '"' && t[t.length - 1] === '"') t = t.slice(1, -1);
            return t;
        };
        const isNull = v => String(v).toLowerCase().indexOf("null") === 0;
        // Posiciones del eje que son la clave de una jerarquía de SAP
        const hpos = [];
        for (let k = 1; k <= count; k++) {
            const f = fields[k];
            const tree = f && trees.get(U(f.attr));
            if (tree) hpos.push({ k, tree });
        }
        if (!hpos.length) return null;

        // Clave de nodo con el mismo formato que dracoCollapseKey (posición § valores hasta ella),
        // con el valor de la jerarquía cambiado por el del antepasado que toque
        const nodeKey = (V, k, value) => {
            const parts = [];
            for (let i = 1; i < k; i++) parts.push(String(V[i]));
            parts.push(String(value));
            return k + "\u00A7" + parts.join("\u241F");
        };
        const ancestors = (tree, v) => {
            const out = [];
            let p = tree.get(clean(v)), guard = 0;
            while (p !== null && p !== undefined && guard++ < 100) { out.push(p); p = tree.get(p); }
            return out;
        };

        const items = [...dict.values()].map(V => ({ oldId: Number(V[0]), V })).sort((a, b) => a.oldId - b.oldId);
        const parentKeys = new Set();
        items.forEach(it => hpos.forEach(({ k, tree }) => {
            if (isNull(it.V[k])) return;
            ancestors(tree, it.V[k]).forEach(a => parentKeys.add(nodeKey(it.V, k, a)));
        }));

        const kept = items.filter(it => !hpos.some(({ k, tree }) =>
            !isNull(it.V[k]) && ancestors(tree, it.V[k]).some(a => collapsedSet.has(nodeKey(it.V, k, a)))));

        // Columna/fila física del campo en la posición k (ordinal de los campos de NIVEL=1)
        const fieldAtPos = pos => { let n = 0; for (let i = 1; i <= pos; i++) if (Number(flags[i]) === 1) n++; return n; };

        const dictOut = new Map(), idMap = new Map(), indicators = [];
        kept.forEach((it, idx) => {
            const newId = idx + 1;
            idMap.set(it.oldId, newId);
            const arr = it.V.slice();
            arr[0] = newId;
            dictOut.set(String(newId), arr);
            hpos.forEach(({ k }) => {
                if (isNull(it.V[k])) return;
                const key = nodeKey(it.V, k, clean(it.V[k]));
                if (parentKeys.has(key)) indicators.push({ newId, field: fieldAtPos(k), nodeKey: key, collapsed: collapsedSet.has(key) });
            });
        });
        return { dict: dictOut, idMap, indicators };
    }
    /** Sangría (nivel del nodo) de un valor de una jerarquía de SAP en el informe; null si no aplica */
    function indentFor(reportId, attr, rawValue) {
        const m = sapIndents.get(String(reportId));
        if (!m || !m.size) return null;
        let v = String(rawValue === null || rawValue === undefined ? "" : rawValue).trim();
        if (v.length > 1 && v[0] === '"' && v[v.length - 1] === '"') v = v.slice(1, -1);
        const k = U(attr) + "|" + v;
        return m.has(k) ? m.get(k) : null;
    }

    // -----------------------------------------------------------------
    // Informes estáticos e híbridos: una TUPLA por línea EPM_VALUE
    // -----------------------------------------------------------------
    // Condiciones de una línea ({Dimension, AttributeName, Value}) -> [{dim, kind, value}]
    function lineConds(model, defs) {
        return (defs || []).map(d => {
            const dimField = findDim(model, d.Dimension);
            if (!dimField) throw new Error(`SAP: la dimensión «${d.Dimension}» de una línea no está en el modelo.`);
            let attr = findAttr(dimField, d.AttributeName);
            if (!attr) {
                const h = (dimField.hierarchies || []).find(x => U(x.name) === U(d.AttributeName));
                if (h && h.levels && h.levels[0]) attr = findAttr(dimField, h.levels[0].attribute);
            }
            if (!attr) throw new Error(`SAP: «${d.AttributeName}» no es un campo de «${d.Dimension}».`);
            const t = sapTarget(dimField, attr);
            if (t.kind === "prop") throw new Error(`SAP: el atributo «${attr.alias || attr.name}» todavía no se puede usar en líneas.`);
            return { dim: t.dim, kind: t.kind, value: String(d.Value === null || d.Value === undefined ? "" : d.Value) };
        });
    }

    // Tuplas MDX de un eje estático: todas con las mismas características y en el
    // mismo orden (las que una línea no usa van con su miembro [All]); la medida,
    // si se pasa, va al final de la tupla.
    function tuplesFor(lines, captionMaps) {
        const dims = [];
        lines.forEach(l => l.conds.forEach(c => { if (!dims.includes(c.dim)) dims.push(c.dim); }));
        return lines.map(l => {
            const parts = dims.map(d => {
                const c = l.conds.find(x => x.dim === d);
                if (!c) return d + ".[All]";
                let key = c.value;
                if (c.kind === "text") {
                    const keys = (captionMaps[d] && captionMaps[d].get(U(c.value))) || [];
                    if (!keys.length) throw new Error(`SAP: no se encuentra el miembro con texto «${c.value}».`);
                    key = keys[0];
                }
                return memberRef(d, key);
            });
            if (l.measure) parts.push(l.measure);
            return parts.length === 1 ? parts[0] : "(" + parts.join(", ") + ")";
        });
    }

    async function captionMapsForLines(connId, model, lines) {
        const maps = {};
        for (const l of lines) for (const c of l.conds) {
            if (c.kind === "text" && !maps[c.dim]) maps[c.dim] = await captionMap(connId, model, c.dim);
        }
        return maps;
    }

    function measureByName(model, name) {
        const u = name ? measureUnam(model, name) : "";
        if (name && !u) throw new Error(`SAP: la medida «${name}» no es un ratio de la query.`);
        return u || firstMeasure(model);
    }


    // Filtros en estático/híbrido: los de las características de los ejes dinámicos
    // recortan su conjunto; el resto va al WHERE (un valor) o a un AGGREGATE.
    function filterClauses(model, filters, axisDims, captionMaps) {
        const withs = [], slicer = [];
        const restrict = (dim, baseSet) => {
            const hry = isHryDim(model, dim);
            const ref = k => hry ? "DESCENDANTS(" + memberRef(dim, k) + ", 0, SELF_AND_AFTER)" : memberRef(dim, k);
            let set = baseSet;
            filters.filter(f => f.dim === dim).forEach(f => {
                const inc = filterKeys(f, f.include, captionMaps);
                const exc = filterKeys(f, f.exclude, captionMaps);
                if (f.include.length) set = "{" + inc.map(ref).join(", ") + "}";
                if (exc.length) set = "EXCEPT(" + set + ", {" + exc.map(ref).join(", ") + "})";
            });
            return set;
        };
        let n = 0;
        Array.from(new Set(filters.filter(f => !axisDims.includes(f.dim)).map(f => f.dim))).forEach(dim => {
            const fs = filters.filter(f => f.dim === dim);
            const hry = isHryDim(model, dim);
            const inc = [];
            fs.forEach(f => filterKeys(f, f.include, captionMaps).forEach(k => inc.push(k)));
            const hasExc = fs.some(f => f.exclude.length);
            if (!hasExc && inc.length === 1) { slicer.push(memberRef(dim, inc[0])); return; }
            let set;
            if (hry) {
                if (hasExc) throw new Error("SAP: excluir nodos de una jerarquía que no está en filas ni columnas todavía no está disponible. Elige los nodos que quieres.");
                set = "{" + inc.map(k => memberRef(dim, k)).join(", ") + "}";
            } else {
                set = restrict(dim, dim + ".[LEVEL01].MEMBERS");
            }
            const name = dim + ".[DRACO_F" + (++n) + "]";
            withs.push(`  MEMBER ${name} AS 'AGGREGATE(${set})'`);
            slicer.push(name);
        });
        return { withs, slicer, restrict };
    }

    async function captionMapsForFilters(connId, model, filters, maps) {
        for (const f of filters || []) if (f.kind === "text" && !maps[f.dim]) maps[f.dim] = await captionMap(connId, model, f.dim);
        return maps;
    }

    function baseSetOf(lines, model) {
        const set = new Set();
        lines.forEach(l => l.conds.forEach(c => set.add(baseChar(model, c.dim))));
        return set;
    }

    /** Estático (los dos ejes con líneas EPM_VALUE). Lo llama buildSQLFixed de commands.js. */
    function buildFixedQuery(args) {
        const a = activeModel();
        const model = a.model;
        const group = (defs) => {
            const m = new Map();
            (defs || []).forEach(d => { if (!m.has(d.R)) m.set(d.R, []); m.get(d.R).push(d); });
            return [...m.entries()].sort((x, y) => Number(x[0]) - Number(y[0])).map(([R, ds]) => ({ id: Number(R), conds: lineConds(model, ds) }));
        };
        const spec = {
            rows: group(args.rowsDefs), cols: group(args.colDefs),
            rowFallback: Number(args.rowFallback) || 1, colFallback: Number(args.colFallback) || 1,
            measure: measureByName(model, args.measureName)
        };
        // Filtros del informe (no los de las características que ya filtran las líneas)
        spec.filters = readFilters(model, baseSetOf([...spec.rows, ...spec.cols], model));
        const q = { sapMdx: true, mode: "fixed", modelName: a.name, reportId: (typeof ReportState !== "undefined") ? ReportState.ReportId : null, spec, toString() { return this.text; } };
        try { q.text = fixedMdx(model, spec, {}, (model.sap && model.sap.variables) || []); } catch (e) { q.text = "(MDX: " + e.message + ")"; }
        return q;
    }

    function fixedMdx(model, spec, captionMaps, variables) {
        const cube = (model.sap && model.sap.cube) || "";
        const rowT = tuplesFor(spec.rows, captionMaps);
        const colT = tuplesFor(spec.cols, captionMaps);
        const fc = filterClauses(model, spec.filters || [], [], captionMaps);
        let mdx, where = "";
        if (colT.length) {
            mdx = "SELECT\n  {" + colT.join(",\n   ") + "} ON COLUMNS";
            if (rowT.length) mdx += ",\n  {" + rowT.join(",\n   ") + "} ON ROWS";
            where = spec.measure;
        } else {
            mdx = "SELECT\n  {" + spec.measure + "} ON COLUMNS";
            if (rowT.length) mdx += ",\n  {" + rowT.join(",\n   ") + "} ON ROWS";
        }
        if (fc.withs.length) mdx = "WITH\n" + fc.withs.join("\n") + "\n" + mdx;
        mdx += "\nFROM [" + cube + "]";
        const slicer = (where ? [where] : []).concat(fc.slicer);
        if (slicer.length) mdx += "\nWHERE (" + slicer.join(", ") + ")";
        return mdx + sapVariablesClause(variables);
    }

    async function executeFixed(q) {
        const model = window.SemanticModelStore.getModel(q.modelName);
        if (!model || model.source !== "sap") throw new Error("SAP: el modelo «" + q.modelName + "» ya no existe.");
        const connId = await ensureSession(model);
        const variables = await reportVariables(q.modelName, model, q.reportId);
        const maps = await captionMapsForLines(connId, model, [...q.spec.rows, ...q.spec.cols]);
        await captionMapsForFilters(connId, model, q.spec.filters, maps);
        const mdx = fixedMdx(model, q.spec, maps, variables);
        q.text = mdx;
        console.log("[Draco SAP] MDX (estático) ->\n" + mdx);
        const res = await S4.runMdx(connId, mdx);
        const cells = new Map((res.cells || []).map(c => [Number(c.ordinal), c]));
        const rowIds = q.spec.rows.length ? q.spec.rows.map(l => l.id) : [q.spec.rowFallback];
        const colIds = q.spec.cols.length ? q.spec.cols.map(l => l.id) : [q.spec.colFallback];
        // Eje 0 = columnas (si hay líneas de columnas; si no, la medida), eje 1 = filas
        const out = [];
        rowIds.forEach((rid, ri) => colIds.forEach((cid, ci) => {
            const c = cells.get(ci + ri * colIds.length);
            const raw = c ? String(c.value == null ? "" : c.value).trim() : "";
            const n = Number(raw);
            out.push([rid, cid, raw !== "" && isFinite(n) ? n : null]);
        }));
        return bqJson(["ROW_ID", "COLUMN_ID", "VALUE"], out);
    }

    /** Híbrido (un eje con líneas EPM_VALUE y el otro dinámico). Lo llama buildSQLHybrid de commands.js. */
    function buildHybridQuery(plan, lines, defaultMeasure) {
        const a = activeModel();
        const model = a.model;
        // Eje dinámico: características (o jerarquías de SAP) de sus columnas
        const dyn = plan.dynCols.map(c => {
            const dimField = findDim(model, c.dim);
            const attr = dimField && findAttr(dimField, c.attr);
            if (!attr) throw new Error(`SAP: «${c.attr}» no es un campo de «${c.dim}».`);
            const t = sapTarget(dimField, attr);
            if (t.kind === "prop") throw new Error(`SAP: el atributo «${attr.alias || attr.name}» todavía no se puede usar en informes.`);
            return Object.assign({}, t, { attrName: attr.name });
        });
        const dynMeasures = (plan.dynMeasures || []).map(n => measureByName(model, n));
        const spec = {
            staticLines: lines.filter(l => l.id > 0).map(l => ({
                id: l.id, conds: lineConds(model, l.defs),
                measure: dynMeasures.length ? "" : measureByName(model, l.measure || defaultMeasure),
                measureName: l.measure || defaultMeasure
            })),
            dyn, dynMeasures,
            measureNames: plan.measureCols.map(m => m.name),
            dynMeasureNames: plan.dynMeasures || []
        };
        spec.filters = readFilters(model, baseSetOf(spec.staticLines, model));
        const q = { sapMdx: true, mode: "hybrid", modelName: a.name, reportId: (typeof ReportState !== "undefined") ? ReportState.ReportId : null, spec, toString() { return this.text; } };
        try { q.text = hybridMdx(model, spec, {}, (model.sap && model.sap.variables) || []); } catch (e) { q.text = "(MDX: " + e.message + ")"; }
        return q;
    }

    function hybridMdx(model, spec, captionMaps, variables) {
        const cube = (model.sap && model.sap.cube) || "";
        let staticSet = "{" + tuplesFor(spec.staticLines, captionMaps).join(",\n   ") + "}";
        if (spec.dynMeasures.length) staticSet = "CROSSJOIN(" + staticSet + ", {" + spec.dynMeasures.join(", ") + "})";
        const dims = [];
        spec.dyn.forEach(t => { if (!dims.includes(t.dim)) dims.push(t.dim); });
        const fc = filterClauses(model, spec.filters || [], dims, captionMaps);
        let rowsExpr = "";
        dims.forEach(d => {
            const set = fc.restrict(d, isHryDim(model, d) ? d + ".MEMBERS" : d + ".[LEVEL01].MEMBERS");
            rowsExpr = rowsExpr ? `CROSSJOIN(${rowsExpr}, ${set})` : set;
        });
        let mdx = (fc.withs.length ? "WITH\n" + fc.withs.join("\n") + "\n" : "") + "SELECT\n  " + staticSet + " ON COLUMNS";
        if (rowsExpr) mdx += ",\n  NON EMPTY " + rowsExpr + "\n    DIMENSION PROPERTIES MEMBER_CAPTION ON ROWS";
        mdx += "\nFROM [" + cube + "]";
        if (fc.slicer.length) mdx += "\nWHERE (" + fc.slicer.join(", ") + ")";
        return mdx + sapVariablesClause(variables);
    }

    async function executeHybrid(q) {
        const model = window.SemanticModelStore.getModel(q.modelName);
        if (!model || model.source !== "sap") throw new Error("SAP: el modelo «" + q.modelName + "» ya no existe.");
        const connId = await ensureSession(model);
        const variables = await reportVariables(q.modelName, model, q.reportId);
        const maps = await captionMapsForLines(connId, model, q.spec.staticLines);
        await captionMapsForFilters(connId, model, q.spec.filters, maps);
        const mdx = hybridMdx(model, q.spec, maps, variables);
        q.text = mdx;
        console.log("[Draco SAP] MDX (híbrido) ->\n" + mdx);
        const res = await S4.runMdx(connId, mdx);

        const sp = q.spec;
        const nM = sp.dynMeasures.length;
        const nStatic = sp.staticLines.length * (nM || 1);   // tuplas del eje 0
        const cells = new Map((res.cells || []).map(c => [Number(c.ordinal), c]));
        const ax1 = (res.axes || []).find(a => Number(a.axis) === 1);
        const rowTuples = sp.dyn.length ? ((ax1 && ax1.tuples) || []).slice().sort((a, b) => a.ordinal - b.ordinal) : [{ members: [] }];
        const dimsOrder = [];
        sp.dyn.forEach(t => { if (!dimsOrder.includes(t.dim)) dimsOrder.push(t.dim); });
        const memberOf = (members, dim) => {
            let m = members.find(x => x && normUnam(x.uniqueName || x.unique_name).startsWith(normUnam(dim) + "."));
            if (m) return m;
            const pos = dimsOrder.indexOf(dim);
            return (pos >= 0 && members.length === dimsOrder.length) ? members[pos] : null;
        };
        const num = c => { const raw = c ? String(c.value == null ? "" : c.value).trim() : ""; const n = Number(raw); return raw !== "" && isFinite(n) ? n : null; };
        const mIdx = new Map(sp.measureNames.map((n, k) => [U(n), k]));

        // Resultado con el formato del híbrido: LINE_ID, DYN_ID, P_ID, campos dinámicos, una columna por medida.
        // DYN_ID = orden de SAP del miembro dinámico (en las jerarquías, cada nodo y debajo sus hijos).
        const out = [];
        // Sangría de las jerarquías de SAP del eje dinámico (la usa jsonPaintHybrid): campo|valor -> nivel
        const indent = new Map();
        const minLv = new Map();
        rowTuples.forEach(t => sp.dyn.forEach(d => {
            if (!d.sapOrder) return;
            const m = memberOf(t.members || [], d.dim);
            if (m) minLv.set(d.dim, Math.min(minLv.has(d.dim) ? minLv.get(d.dim) : Infinity, Number(m.level) || 0));
        }));
        rowTuples.forEach((t, ri) => {
            const members = t.members || [];
            sp.dyn.forEach(d => {
                if (!d.sapOrder) return;
                const m = memberOf(members, d.dim);
                if (!m) return;
                const unam = m.uniqueName || m.unique_name || "";
                const v = d.kind === "text" ? (m.caption || keyOf(unam)) : (unam ? keyOf(unam) : (m.caption || ""));
                indent.set(U(d.attrName) + "|" + String(v), (Number(m.level) || 0) - (minLv.get(d.dim) || 0));
            });
            const attrs = sp.dyn.map(d => {
                const m = memberOf(members, d.dim);
                if (!m) return null;
                const unam = m.uniqueName || m.unique_name || "";
                return d.kind === "text" ? (m.caption || keyOf(unam)) : (unam ? keyOf(unam) : (m.caption || ""));
            });
            sp.staticLines.forEach((l, li) => {
                const vals = new Array(sp.measureNames.length).fill(null);
                if (nM) {
                    sp.dynMeasureNames.forEach((name, k) => {
                        const j = mIdx.get(U(name));
                        if (j !== undefined) vals[j] = num(cells.get(li * nM + k + ri * nStatic));
                    });
                } else {
                    const j = mIdx.get(U(l.measureName));
                    if (j !== undefined) vals[j] = num(cells.get(li + ri * nStatic));
                }
                if (vals.every(v => v === null) && sp.dyn.length) return;   // sin datos para esta línea
                out.push([l.id, ri + 1, ri + 1, ...attrs, ...vals]);
            });
        });
        sapIndents.set(String(q.reportId), indent);
        const names = ["LINE_ID", "DYN_ID", "P_ID", ...sp.dyn.map((_, i) => "D" + (i + 1)), ...sp.measureNames.map((_, i) => "M" + (i + 1))];
        return bqJson(names, out);
    }

    // -----------------------------------------------------------------
    // Variables de la query en la zona Filtros (una etiqueta por variable
    // con valor; doble clic -> popup con TODAS las variables)
    // -----------------------------------------------------------------
    function variablesForReport(reportId) {
        const a = activeModel();
        if (!a) return null;
        const key = String(reportId === null || reportId === undefined ? "0" : reportId);
        const entry = window.SapStore ? SapStore.getReportVars(key) : null;
        const vars = (entry && entry.modelName === a.name) ? entry.variables
            : JSON.parse(JSON.stringify((a.model.sap && a.model.sap.variables) || []));
        return { modelName: a.name, model: a.model, key, variables: vars };
    }

    async function saveVariablesForReport(reportId, variables) {
        const info = variablesForReport(reportId);
        if (!info) return;
        await SapStore.saveReportVars(info.key, {
            modelName: info.modelName,
            query: info.model.sap && info.model.sap.query,
            variables,
            frozenAt: new Date().toISOString()
        });
    }

    let varsDialogOpen = false;
    function openVariablesDialog(reportId) {
        const info = variablesForReport(reportId);
        if (!info || varsDialogOpen) return Promise.resolve(false);
        varsDialogOpen = true;
        const payload = info.variables.map(v => ({
            name: v.name, caption: v.caption || v.name, mandatory: !!v.mandatory,
            single: String(v.selection || "").toUpperCase() === "P", values: varValues(v)
        }));
        const build = (typeof DRACO_BUILD !== "undefined") ? DRACO_BUILD : "1";
        const url = new URL("sapVariablesDialog.html?v=" + encodeURIComponent(build), window.location.href).href;
        return new Promise(resolve => {
            const finish = (r) => { varsDialogOpen = false; resolve(r); };
            Office.context.ui.displayDialogAsync(url, { height: 60, width: 50, displayInIframe: false }, res => {
                if (res.status === Office.AsyncResultStatus.Failed) { console.error("[Draco SAP] Variables:", res.error && res.error.message); finish(false); return; }
                const dialog = res.value;
                let settled = false;
                const close = () => { try { dialog.close(); } catch (e) { /* cerrado */ } };
                dialog.addEventHandler(Office.EventType.DialogMessageReceived, async arg => {
                    let p; try { p = JSON.parse(arg.message); } catch (e) { return; }
                    if (p.type === "ready") { dialog.messageChild(JSON.stringify({ type: "init", query: info.model.sap && info.model.sap.query, variables: payload })); return; }
                    if (p.type === "cancel") { settled = true; close(); finish(false); return; }
                    if (p.type === "apply") {
                        settled = true; close();
                        const byName = new Map((p.variables || []).map(v => [v.name, v.values || []]));
                        const vars = info.variables.map(v => Object.assign({}, v, { values: byName.has(v.name) ? byName.get(v.name).map(String) : varValues(v) }));
                        try { await saveVariablesForReport(reportId, vars); } catch (e) { console.error("[Draco SAP] No se pudieron guardar las variables:", e); }
                        finish(true);
                    }
                });
                dialog.addEventHandler(Office.EventType.DialogEventReceived, () => { if (!settled) finish(false); });
            });
        });
    }

    /** Etiquetas de variables en la zona Filtros (las pinta taskpane.js tras los filtros). */
    function renderVariableTags(container, reportId, onChange) {
        try {
            if (!container || reportId === null || reportId === undefined || !isActive()) return;
            const info = variablesForReport(reportId);
            if (!info || !info.variables.length) return;
            const withValue = info.variables.filter(v => varValues(v).length);
            const items = withValue.length
                ? withValue.map(v => ({ text: (v.caption || v.name) + ": " + varValues(v).join(", "), v }))
                : [{ text: "Variables: (vacío · doble clic para elegir)", v: null }];
            items.forEach(it => {
                const tag = document.createElement("div");
                tag.className = "dropped-tag sap-var-tag";
                tag.draggable = false;
                tag.style.borderLeft = "3px solid var(--brand-primary, #0F6CBD)";
                tag.style.background = "var(--brand-primary-light, #EBF3FC)";
                tag.title = "Variable de la query de SAP. Doble clic para cambiar las variables.";
                const icon = document.createElement("span");
                icon.textContent = "\u{1D465} ";
                icon.style.cssText = "font-family:Georgia,'Times New Roman',serif;font-style:italic;font-weight:700;color:var(--brand-primary,#0F6CBD);";
                const title = document.createElement("span");
                title.className = "dropped-tag-title";
                title.textContent = it.text;       // textContent: los valores vienen del usuario/SAP
                tag.appendChild(icon);
                tag.appendChild(title);
                tag.addEventListener("dblclick", async e => {
                    e.stopPropagation();
                    const changed = await openVariablesDialog(reportId);
                    if (changed && typeof onChange === "function") onChange();
                });
                container.appendChild(tag);
            });
        } catch (e) { console.warn("[Draco SAP] Etiquetas de variables:", e); }
    }

    /** «DIM|ATRIBUTO» que el taskpane no lista en un modelo de SAP (los atributos de texto) */
    function hiddenAttributes(modelName) {
        try {
            const sms = window.SemanticModelStore;
            const name = modelName || (sms && sms.getActiveModelName && sms.getActiveModelName());
            const model = name ? sms.getModel(name) : null;
            if (!model || model.source !== "sap") return null;
            const out = new Set();
            dimFields(model).forEach(f => (f.attributes || []).forEach(a => {
                if (attrKind(a) === "text" || (a.sap && a.sap.internal)) out.add(U(f.name) + "|" + U(a.name));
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

    window.DracoSapReport = { isActive, applyTreeDepth, ensureTreeDepth, renderVariableTags, openVariablesDialog, buildQuery, buildFixedQuery, buildHybridQuery, execute, maybeMemberQuery, assertDynamicOnly, hiddenAttributes, indentFor, filterAndCompactAxis, _buildMdx: buildMdx, _makePlan: makePlan, _toRecords: toRecords, _keyOf: keyOf };
})();
