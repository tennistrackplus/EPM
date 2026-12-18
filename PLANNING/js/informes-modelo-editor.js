/**
 * ============================================================
 * DRACO PLANNING — INFORMES · EDITOR DE MODELOS SEMÁNTICOS
 * ============================================================
 * Ventana con el MISMO editor de modelos semánticos del add-in de Excel
 * (tablas-draco/modelo.html, generado por tools/sync-addin.py): crear un
 * modelo, abrirlo desde LookML/YAML (fichero o Git), editar sus campos,
 * jerarquías y medidas, y guardarlo como LookML.
 *
 * En Excel los modelos viven en el libro; aquí, en el informe
 * (js/informes-modelos.js): cada «Guardar» del editor guarda el modelo en
 * el informe, y «Eliminar» lo quita (ver tools/templates/model-editor.js).
 *
 *   InformesModeloEditor.open(project, { owner, scope, action, select })
 *     owner  : informe al que pertenecen los modelos nuevos (id o 'PEND:...')
 *     scope  : informes cuyos modelos se cargan ([id, 'PEND:...'])
 *     action : "new" | "open" | null   (pulsa ese botón al abrir)
 *     select : modelo que se muestra al abrir
 *   -> Promise que se resuelve al cerrar: { changed }
 */
const InformesModeloEditor = {
    URL: "tablas-draco/modelo.html?v=20261218n",
    ctx: null,

    async open(project, opts) {
        if (this.ctx) throw Object.assign(new Error("El editor de modelos ya está abierto."), { code: "BUSY" });
        opts = opts || {};
        const pid = project.PROYECTO_ID;
        const scope = (opts.scope || []).filter(Boolean);
        const owner = opts.owner || scope[0] || null;
        if (!owner) throw Object.assign(new Error("Falta el informe al que pertenecen los modelos."), { code: "BAD_INPUT" });

        // Modelos del informe (con su definición) e id de cada nombre
        const list = await InformesModelos.list(pid, scope);
        const models = [];
        const ids = {};
        for (const m of list) {
            try {
                const full = await InformesModelos.get(pid, m.id);
                models.push({ name: full.name, model: full.model });
                ids[full.name] = { id: full.id, origin: full.origin };
            } catch (err) {
                UI.toast(`No se pudo leer el modelo «${m.name}»: ${err.message}`, "error");
            }
        }

        return new Promise((resolve) => {
            const ctx = this.ctx = { project, resolve, changed: false };
            const overlay = document.createElement("div");
            overlay.className = "modal-overlay visible dtd-overlay";
            overlay.innerHTML = `
                <div class="dtd-modal" role="dialog" aria-label="Modelos semánticos del informe">
                    <div class="dtd-head">
                        <strong class="dtd-title">Modelos semánticos del informe</strong>
                        <span class="dtd-spacer"></span>
                        <span id="smeStatus" class="dtd-status" role="status"></span>
                        <button type="button" class="btn btn-primary" id="smeClose">Cerrar</button>
                    </div>
                    <div class="dtd-body" style="justify-content:center;background:var(--surface-muted,#f8fafc)">
                        <iframe id="smeFrame" title="Editor de modelos semánticos" style="width:min(560px,100%);height:100%;border:0;border-left:1px solid var(--border-default,#e2e8f0);border-right:1px solid var(--border-default,#e2e8f0);background:#fff"></iframe>
                    </div>
                </div>`;
            document.body.appendChild(overlay);
            ctx.overlay = overlay;
            const status = (t) => { const el = overlay.querySelector("#smeStatus"); if (el) el.textContent = t || ""; };

            const frame = overlay.querySelector("#smeFrame");
            frame.__dracoHost = {
                state: { taskpaneSettings: {} },
                selection: { r1: 0, c1: 0, r2: 0, c2: 0 },
                markDirty() {},
                renderGrid() {},
                models,
                select: opts.select || null,
                action: opts.action || null,
                onSave: async (name, model) => {
                    status("Guardando «" + name + "»…");
                    try {
                        const cur = ids[name];
                        // De dónde se abrió (Git...): lo deja el diálogo «Abrir» en model.origin
                        const origin = (model && model.origin) || (cur && cur.origin) || null;
                        const r = await InformesModelos.save(pid, { id: cur ? cur.id : null, owner, name, model, origin });
                        ids[name] = { id: r.id, origin };
                        ctx.changed = true;
                    } finally { status(""); }
                },
                onDelete: async (name) => {
                    const cur = ids[name];
                    if (!cur) return;
                    await InformesModelos.remove(pid, cur.id);
                    delete ids[name];
                    ctx.changed = true;
                }
            };
            frame.src = this.URL;
            overlay.querySelector("#smeClose").addEventListener("click", () => this.close());
            ctx.keyHandler = (e) => { if (e.key === "Escape" && !document.querySelector(".wte-dialog-overlay")) this.close(); };
            document.addEventListener("keydown", ctx.keyHandler);
        });
    },

    close() {
        const ctx = this.ctx;
        if (!ctx) return;
        document.removeEventListener("keydown", ctx.keyHandler);
        ctx.overlay.remove();
        this.ctx = null;
        if (ctx.changed) DracoTables.forgetModel(ctx.project.PROYECTO_ID, "");
        ctx.resolve({ changed: ctx.changed });
    }
};

window.InformesModeloEditor = InformesModeloEditor;
