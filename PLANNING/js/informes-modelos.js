/**
 * ============================================================
 * DRACO PLANNING — INFORMES · MODELOS SEMÁNTICOS
 * ============================================================
 * Modelos semánticos de un informe, como los de un libro de Excel: cada
 * informe tiene los suyos (creados o abiertos en el generador), se copian
 * con «Guardar como» y se borran con el informe. Junto a los cubos del
 * proyecto, son los modelos que pueden usar sus Tablas, Gráficos y KPI Draco.
 *
 * Tabla de control: DRACO_CONTROL.INFORMES_MODELOS (ver js/schema.js).
 *   INFORME_ID = id del informe, o 'PEND:...' mientras el informe no se ha
 *   guardado (mismo patrón que TABLAS_DRACO). Al guardar el informe, los
 *   pendientes pasan a ser suyos (syncOwned).
 *   MODELO_JSON = el modelo en el formato del addin (SemanticModelStore).
 *
 * Los nombres son únicos en el informe y no pueden coincidir con un cubo:
 * las Tablas Draco y los KPI guardan el modelo por su NOMBRE (campo CUBO).
 *
 * Operaciones de la herramienta de informes (generador-app.js):
 *   sm.list   { scope }                      -> [{ id, name, origin, modificado }]
 *   sm.get    { id }                         -> { id, name, model, origin }
 *   sm.save   { id?, owner, name, model, origin? } -> { id, name }
 *   sm.delete { id }                         -> { id }
 */
const InformesModelos = {
    TABLE: "INFORMES_MODELOS",
    MAX_NAME: 120,
    MAX_BYTES: 900000,

    t() { return Provider.qualifyControl(this.TABLE); },
    fail(code, message) { return Informes.fail(code, message); },
    lit(v) { return DracoTables.lit(v); },
    inList(ids) { return ids.map(x => `'${Provider.esc(x)}'`).join(", "); },

    /** Modelos de los informes indicados (scope: [id del informe, 'PEND:...']) */
    async list(projectId, scope) {
        const owners = (scope || []).filter(Boolean);
        if (!projectId || !owners.length) return [];
        await Informes.guard();
        const rows = await Informes.q(`SELECT MODELO_ID, NOMBRE, ORIGEN_JSON, INFORME_ID, ${Informes.tsExpr("FECHA_MODIFICACION")} AS MODIFICADO
            FROM ${this.t()} WHERE PROYECTO_ID = '${Provider.esc(projectId)}' AND INFORME_ID IN (${this.inList(owners)})
            ORDER BY NOMBRE`);
        return rows.map(r => ({
            id: r.MODELO_ID, name: r.NOMBRE, owner: r.INFORME_ID,
            origin: this.parse(r.ORIGEN_JSON), modificado: Informes.formatTs(r.MODIFICADO)
        }));
    },

    parse(txt) {
        if (!txt) return null;
        try { return JSON.parse(txt); } catch (e) { return null; }
    },

    async get(projectId, id) {
        await Informes.guard();
        const rows = await Informes.q(`SELECT MODELO_ID, NOMBRE, MODELO_JSON, ORIGEN_JSON, INFORME_ID, ${Informes.tsExpr("FECHA_MODIFICACION")} AS MODIFICADO
            FROM ${this.t()} WHERE PROYECTO_ID = '${Provider.esc(projectId)}' AND MODELO_ID = '${Provider.esc(id)}'`);
        if (!rows.length) throw this.fail("NOT_FOUND", "El modelo semántico ya no existe.");
        const r = rows[0];
        const model = this.parse(r.MODELO_JSON);
        if (!model) throw this.fail("BAD_JSON", `El modelo «${r.NOMBRE}» guardado no se puede leer.`);
        return { id: r.MODELO_ID, name: r.NOMBRE, owner: r.INFORME_ID, model, origin: this.parse(r.ORIGEN_JSON), fecha: String(r.MODIFICADO || "") };
    },

    async save(projectId, { id, owner, name, model, origin }) {
        await Informes.guard();
        const nombre = String(name || "").trim();
        if (!nombre) throw this.fail("BAD_INPUT", "El modelo semántico necesita un nombre.");
        if (nombre.length > this.MAX_NAME) throw this.fail("BAD_INPUT", `El nombre no puede pasar de ${this.MAX_NAME} caracteres.`);
        if (!model || typeof model !== "object" || !Array.isArray(model.fields)) throw this.fail("BAD_INPUT", "El modelo semántico no es válido.");
        const json = JSON.stringify(model);
        if (new Blob([json]).size > this.MAX_BYTES) throw this.fail("TOO_BIG", `El modelo «${nombre}» es demasiado grande para guardarlo.`);

        const pid = Provider.esc(projectId);
        let ownerId = owner;
        if (id) {
            const cur = await Informes.q(`SELECT INFORME_ID FROM ${this.t()} WHERE PROYECTO_ID = '${pid}' AND MODELO_ID = '${Provider.esc(id)}'`);
            if (!cur.length) throw this.fail("NOT_FOUND", "El modelo semántico ya no existe.");
            ownerId = cur[0].INFORME_ID;
        }
        if (!ownerId) throw this.fail("BAD_INPUT", "Falta el informe al que pertenece el modelo.");

        // Nombre único: ni otro modelo del informe ni un cubo del proyecto
        const dup = await Informes.q(`SELECT MODELO_ID FROM ${this.t()} WHERE PROYECTO_ID = '${pid}' AND INFORME_ID = '${Provider.esc(ownerId)}'
            AND LOWER(NOMBRE) = LOWER(${this.lit(nombre)})${id ? ` AND MODELO_ID <> '${Provider.esc(id)}'` : ""}`);
        if (dup.length) throw this.fail("NAME_EXISTS", `Ya hay un modelo semántico «${nombre}» en este informe.`);
        const cubes = await DracoTables.projectCubes(projectId);
        if (cubes.some(c => String(c.name).toLowerCase() === nombre.toLowerCase())) {
            throw this.fail("NAME_EXISTS", `Ya hay un cubo «${nombre}» en el proyecto: elige otro nombre para el modelo.`);
        }

        const originSql = origin ? this.lit(JSON.stringify(origin)) : "NULL";
        if (id) {
            await Informes.q(`UPDATE ${this.t()} SET NOMBRE = ${this.lit(nombre)}, MODELO_JSON = ${this.lit(json)}, ORIGEN_JSON = ${originSql},
                USUARIO = ${Provider.currentUserExpr()}, FECHA_MODIFICACION = CURRENT_TIMESTAMP()
                WHERE PROYECTO_ID = '${pid}' AND MODELO_ID = '${Provider.esc(id)}'`);
        } else {
            id = Provider.newId();
            await Informes.q(`INSERT INTO ${this.t()}
                (MODELO_ID, PROYECTO_ID, INFORME_ID, NOMBRE, MODELO_JSON, ORIGEN_JSON, USUARIO, FECHA_CREACION, FECHA_MODIFICACION)
                VALUES ('${Provider.esc(id)}', '${pid}', '${Provider.esc(ownerId)}', ${this.lit(nombre)}, ${this.lit(json)}, ${originSql},
                        ${Provider.currentUserExpr()}, CURRENT_TIMESTAMP(), CURRENT_TIMESTAMP())`);
        }
        DracoTables.forgetModel(projectId, id);
        return { id, name: nombre };
    },

    async remove(projectId, id) {
        await Informes.guard();
        await Informes.q(`DELETE FROM ${this.t()} WHERE PROYECTO_ID = '${Provider.esc(projectId)}' AND MODELO_ID = '${Provider.esc(id)}'`);
        DracoTables.forgetModel(projectId, id);
        return { id };
    },

    /**
     * Al GUARDAR un informe:
     *  - pending ('PEND:...'): los modelos creados antes del primer guardado pasan a ser suyos;
     *  - from (otro informe, «Guardar como»): se copian sus modelos para el informe nuevo.
     */
    async syncOwned(projectId, informeId, { pending, from } = {}) {
        if (!projectId || !informeId) return;
        await Informes.guard();
        const t = this.t(), pid = Provider.esc(projectId), iid = Provider.esc(informeId);
        if (pending && pending !== informeId) {
            await Informes.q(`UPDATE ${t} SET INFORME_ID = '${iid}' WHERE PROYECTO_ID = '${pid}' AND INFORME_ID = '${Provider.esc(pending)}'`);
        }
        if (from && from !== informeId && !String(from).startsWith("PEND:")) {
            const src = await Informes.q(`SELECT MODELO_ID FROM ${t} WHERE PROYECTO_ID = '${pid}' AND INFORME_ID = '${Provider.esc(from)}'`);
            for (const r of src) {
                await Informes.q(`INSERT INTO ${t}
                    (MODELO_ID, PROYECTO_ID, INFORME_ID, NOMBRE, MODELO_JSON, ORIGEN_JSON, USUARIO, FECHA_CREACION, FECHA_MODIFICACION)
                    SELECT '${Provider.esc(Provider.newId())}', PROYECTO_ID, '${iid}', NOMBRE, MODELO_JSON, ORIGEN_JSON,
                           ${Provider.currentUserExpr()}, CURRENT_TIMESTAMP(), CURRENT_TIMESTAMP()
                    FROM ${t} WHERE PROYECTO_ID = '${pid}' AND MODELO_ID = '${Provider.esc(r.MODELO_ID)}'`);
            }
        }
        const old = "TIMESTAMP_SUB(CURRENT_TIMESTAMP(), INTERVAL 3 DAY)";
        await Informes.q(`DELETE FROM ${t} WHERE PROYECTO_ID = '${pid}' AND INFORME_ID LIKE 'PEND:%' AND FECHA_CREACION < ${old}`).catch(() => {});
    },

    /** Al BORRAR un informe: sus modelos también. */
    async removeOwned(projectId, informeId) {
        if (!projectId || !informeId) return;
        await Informes.guard();
        await Informes.q(`DELETE FROM ${this.t()} WHERE PROYECTO_ID = '${Provider.esc(projectId)}' AND INFORME_ID = '${Provider.esc(informeId)}'`);
    },

    async handle(project, op, p) {
        if (!project) throw this.fail("BAD_INPUT", "No hay ningún proyecto seleccionado.");
        p = p || {};
        const pid = project.PROYECTO_ID;
        try {
            switch (op) {
                case "sm.list": return await this.list(pid, p.scope || []);
                case "sm.get": {
                    const m = await this.get(pid, p.id);
                    return { id: m.id, name: m.name, model: m.model, origin: m.origin };
                }
                case "sm.save": return await this.save(pid, { id: p.id || null, owner: p.owner || null, name: p.name, model: p.model, origin: p.origin || null });
                case "sm.delete": return await this.remove(pid, p.id);
                default: throw this.fail("NOT_AVAILABLE", "Esta función todavía no está disponible.");
            }
        } catch (err) {
            throw Informes.asError(err);
        }
    }
};

window.InformesModelos = InformesModelos;
