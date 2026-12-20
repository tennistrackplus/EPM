/**
 * ============================================================
 * DRACO PLANNING — JERARQUÍAS DE DIMENSIÓN
 * ============================================================
 * Permite definir jerarquías (ej. Geografía: País → Región →
 * Ciudad) arrastrando atributos de la dimensión a una lista de
 * niveles ordenada, con vista previa en vivo sobre los datos reales.
 */
const Hierarchies = {
    TABLE: "JERARQUIAS",
    ID_COL: "JERARQUIA_ID",
    list: [],
    editingId: null,
    editLevels: [], // array de colId, nivel superior primero
    editTexts: {},  // { colId del nivel: colId del atributo con su texto }
    dragFromIdx: null,

    async render(container, project, dim, onBack) {
        this.container = container;
        this.project = project;
        this.dim = dim;
        this.onBack = onBack;
        this.fields = Dimensions.parseFields(dim).map(f => ({ ...f, colId: Provider.toIdentifier(f.name) }));
        this.fullTable = Provider.dimTable(project, dim);

        container.innerHTML = `
            <div class="module-header">
                <div>
                    <button class="btn-back" id="btnBackToDims2">← Dimensiones</button>
                    <h3>Jerarquías: ${UI.escapeHtml(dim[Dimensions.NAME_COL])}</h3>
                    <p>Define agrupaciones de niveles sobre los atributos de esta dimensión.</p>
                </div>
                <button class="btn btn-primary btn-sm" id="btnNewHier">+ Nueva jerarquía</button>
            </div>
            <div id="hierListWrap"><span class="spinner"></span></div>
            <div id="hierEditorWrap"></div>
        `;

        document.getElementById("btnBackToDims2").addEventListener("click", () => this.onBack());
        document.getElementById("btnNewHier").addEventListener("click", () => this.openEditor(null));
        await this.loadList();
    },

    async loadList() {
        const wrap = document.getElementById("hierListWrap");
        try {
            // SELECT *: VALOR_VACIO solo existe tras la migración del esquema (DracoSchema.evolve)
            const sql = `SELECT *
                         FROM ${Provider.qualifyControl(this.TABLE)}
                         WHERE DIMENSION_ID = '${Provider.esc(this.dim[Dimensions.ID_COL])}'
                         ORDER BY JERARQUIA`;
            this.list = await Provider.runQuery(sql);

            if (!this.list.length) {
                wrap.innerHTML = `<div class="module-empty">Todavía no hay jerarquías para esta dimensión.</div>`;
                return;
            }

            wrap.innerHTML = `
                <div class="hier-chip-list">
                    ${this.list.map(h => {
                        const levels = this.safeParse(h.NIVELES_JSON);
                        const names = levels.map(colId => (this.fields.find(f => f.colId === colId) || {}).name || colId).join(" → ");
                        return `
                            <div class="hier-chip-card">
                                <div>
                                    <strong>${UI.escapeHtml(h.JERARQUIA)}</strong>
                                    <span class="hier-chip-levels">${UI.escapeHtml(names || "(sin niveles)")}</span>
                                    ${this.textsLabel(h, levels)}
                                    ${h.VALOR_VACIO ? `<span class="hier-chip-levels">Valor vacío: ${UI.escapeHtml(h.VALOR_VACIO)}</span>` : ""}
                                </div>
                                <div class="row-actions">
                                    <button data-edit-hier="${h[this.ID_COL]}" title="Editar">✎</button>
                                    <button data-del-hier="${h[this.ID_COL]}" class="danger" title="Eliminar">🗑</button>
                                </div>
                            </div>`;
                    }).join("")}
                </div>`;

            wrap.querySelectorAll("[data-edit-hier]").forEach(btn =>
                btn.addEventListener("click", () => this.openEditor(btn.dataset.editHier)));
            wrap.querySelectorAll("[data-del-hier]").forEach(btn =>
                btn.addEventListener("click", () => this.remove(btn.dataset.delHier)));
        } catch (err) {
            wrap.innerHTML = `<div class="module-empty">Error al cargar jerarquías: ${UI.escapeHtml(err.message)}</div>`;
        }
    },

    /** Textos guardados: { NIVEL: ATRIBUTO } */
    parseTexts(json) {
        try { const o = JSON.parse(json || "{}"); return o && typeof o === "object" && !Array.isArray(o) ? o : {}; } catch (e) { return {}; }
    },

    fieldName(colId) { return (this.fields.find(f => f.colId === colId) || {}).name || colId; },

    /** Solo los textos que valen: de un nivel de la jerarquía, con un atributo que existe y que no es otro nivel */
    validTexts(levels, texts) {
        const out = {};
        levels.forEach(l => { const t = texts[l]; if (t && !levels.includes(t) && this.fields.some(f => f.colId === t)) out[l] = t; });
        return out;
    },

    textsLabel(h, levels) {
        const t = this.validTexts(levels, this.parseTexts(h.TEXTOS_JSON)), k = Object.keys(t);
        return k.length ? `<span class="hier-chip-levels">Texto: ${UI.escapeHtml(k.map(l => this.fieldName(l) + " = " + this.fieldName(t[l])).join(", "))}</span>` : "";
    },

    safeParse(json) {
        try { return JSON.parse(json || "[]"); } catch (e) { return []; }
    },

    openEditor(id) {
        const editing = id ? this.list.find(h => h[this.ID_COL] === id) : null;
        this.editingId = id;
        this.editLevels = editing ? this.safeParse(editing.NIVELES_JSON) : [];
        this.editTexts = editing ? this.validTexts(this.editLevels, this.parseTexts(editing.TEXTOS_JSON)) : {};
        this.closeTextMenu();

        const wrap = document.getElementById("hierEditorWrap");
        wrap.innerHTML = `
            <div class="hier-editor-box">
                <div class="form-row" style="align-items:flex-end;">
                    <div class="form-group" style="flex:1;">
                        <label>Nombre de la jerarquía</label>
                        <input type="text" id="hierNameInput" placeholder="Ej. Geografía" value="${editing ? UI.escapeHtml(editing.JERARQUIA) : ""}">
                    </div>
                    <div class="form-group" style="flex:1;">
                        <label title="Ese valor en un nivel significa que el nodo no tiene hijo ahí (p. ej. ---). Varios separados por |">Valor vacío (opcional)</label>
                        <input type="text" id="hierEmptyInput" placeholder="Ej. ---  (varios con |)" value="${editing && editing.VALOR_VACIO ? UI.escapeHtml(editing.VALOR_VACIO) : ""}">
                    </div>
                    <button class="btn btn-secondary btn-sm" id="btnCancelHier">Cancelar</button>
                    <button class="btn btn-primary btn-sm" id="btnSaveHier">Guardar jerarquía</button>
                </div>

                <div class="hierarchy-editor">
                    <div class="hierarchy-pool-col">
                        <div class="hierarchy-col-label">Atributos disponibles (clic para añadir)</div>
                        <div id="hierPoolList" class="hierarchy-pool-list"></div>
                    </div>
                    <div class="hierarchy-levels-col">
                        <div class="hierarchy-col-label">Niveles: superior → inferior (arrastra para reordenar)</div>
                        <div id="hierLevelsList" class="hierarchy-levels-list"></div>
                    </div>
                    <div class="hierarchy-preview-col">
                        <div class="hierarchy-col-label">Vista previa con datos reales</div>
                        <div id="hierPreviewTree" class="hierarchy-preview-tree"></div>
                    </div>
                </div>
            </div>
        `;

        document.getElementById("btnCancelHier").addEventListener("click", () => { this.closeTextMenu(); wrap.innerHTML = ""; });
        document.getElementById("btnSaveHier").addEventListener("click", () => this.save());

        document.getElementById("hierEmptyInput").addEventListener("change", () => this.updatePreview());
        this.renderPoolAndLevels();
        this.updatePreview();
    },

    /** Valores del campo «Valor vacío» (separados por |), sin espacios ni repetidos */
    emptyTokens() {
        const el = document.getElementById("hierEmptyInput");
        const toks = String((el && el.value) || "").split("|").map(t => t.trim()).filter(t => t !== "");
        return Array.from(new Set(toks));
    },

    /** Menú del botón «Tx» de un nivel: elegir el atributo con su texto, o quitarlo. */
    openTextMenu(btn) {
        const level = btn.dataset.textLevel, again = this._textMenu && this._textMenu.level === level;
        this.closeTextMenu();
        if (again) return;
        const cur = this.editTexts[level] || "";
        const used = Object.keys(this.editTexts).filter(l => l !== level).map(l => this.editTexts[l]);
        const opts = this.fields.filter(f => !this.editLevels.includes(f.colId) && !used.includes(f.colId));
        const menu = document.createElement("div");
        menu.className = "hier-text-menu";
        menu.setAttribute("role", "menu");
        menu.innerHTML = `<div class="hier-text-menu-title">Texto de ${UI.escapeHtml(this.fieldName(level))}</div>`
            + (opts.length
                ? opts.map(f => `<button type="button" role="menuitemradio" aria-checked="${f.colId === cur}" class="${f.colId === cur ? "on" : ""}" data-pick-text="${UI.escapeHtml(f.colId)}">${UI.escapeHtml(f.name)}</button>`).join("")
                : `<div class="hier-text-menu-empty">No quedan atributos libres: el texto no puede ser otro nivel.</div>`)
            + (cur ? `<button type="button" role="menuitem" class="hier-text-menu-del" data-pick-text="">Quitar texto</button>` : "");
        document.body.appendChild(menu);
        const r = btn.getBoundingClientRect(), m = menu.getBoundingClientRect();
        menu.style.left = Math.max(8, Math.min(r.right - m.width, window.innerWidth - m.width - 8)) + "px";
        menu.style.top = (r.bottom + 4 + m.height > window.innerHeight ? Math.max(8, r.top - m.height - 4) : r.bottom + 4) + "px";
        menu.querySelectorAll("[data-pick-text]").forEach(b => b.addEventListener("click", () => {
            if (b.dataset.pickText) this.editTexts[level] = b.dataset.pickText; else delete this.editTexts[level];
            this.closeTextMenu();
            this.renderPoolAndLevels();
            this.updatePreview();
        }));
        const out = (e) => { if (e.type === "scroll" ? !menu.contains(e.target) : (e.type === "keydown" ? e.key === "Escape" : !menu.contains(e.target) && !btn.contains(e.target))) this.closeTextMenu(); };
        ["mousedown", "keydown", "scroll"].forEach(t => document.addEventListener(t, out, true));
        btn.setAttribute("aria-expanded", "true");
        this._textMenu = { level, close: () => { menu.remove(); btn.setAttribute("aria-expanded", "false"); ["mousedown", "keydown", "scroll"].forEach(t => document.removeEventListener(t, out, true)); } };
        const first = menu.querySelector("button.on") || menu.querySelector("button");
        if (first) first.focus({ preventScroll: true });
    },

    closeTextMenu() {
        if (this._textMenu) { this._textMenu.close(); this._textMenu = null; }
    },

    renderPoolAndLevels() {
        this.closeTextMenu();
        this.editTexts = this.validTexts(this.editLevels, this.editTexts);      // al quitar un nivel, o usar el texto como nivel
        const poolEl = document.getElementById("hierPoolList");
        const levelsEl = document.getElementById("hierLevelsList");

        const available = this.fields.filter(f => !this.editLevels.includes(f.colId));
        poolEl.innerHTML = available.length
            ? available.map(f => `<button type="button" class="hier-chip" data-add="${f.colId}">${UI.escapeHtml(f.name)} <span>＋</span></button>`).join("")
            : `<div class="hierarchy-pool-empty">Todos los atributos están ya en la jerarquía.</div>`;

        poolEl.querySelectorAll("[data-add]").forEach(btn => {
            btn.addEventListener("click", () => {
                this.editLevels.push(btn.dataset.add);
                this.renderPoolAndLevels();
                this.updatePreview();
            });
        });

        levelsEl.innerHTML = this.editLevels.length
            ? this.editLevels.map((colId, idx) => {
                const f = this.fields.find(x => x.colId === colId);
                const tx = this.editTexts[colId], txName = tx ? UI.escapeHtml(this.fieldName(tx)) : "";
                return `
                    <div class="hier-level-chip" draggable="true" data-idx="${idx}">
                        <span class="hier-level-num">${idx + 1}</span>
                        <span class="hier-level-name">${UI.escapeHtml(f ? f.name : colId)}${tx ? `<span class="hier-level-text">${txName}</span>` : ""}</span>
                        <button type="button" class="hier-level-tx${tx ? " on" : ""}" data-text-level="${UI.escapeHtml(colId)}" aria-haspopup="menu" aria-expanded="false" title="${tx ? `Texto: ${txName}` : "Elegir el atributo con el texto de este nivel"}">Tx</button>
                        <button type="button" class="hierarchy-chip-btn-remove" data-remove-level="${idx}" title="Quitar">✕</button>
                    </div>`;
            }).join("")
            : `<div class="hierarchy-levels-empty">Añade atributos desde la columna de la izquierda.</div>`;

        levelsEl.querySelectorAll("[data-text-level]").forEach(btn => btn.addEventListener("click", () => this.openTextMenu(btn)));
        levelsEl.querySelectorAll("[data-remove-level]").forEach(btn => {
            btn.addEventListener("click", () => {
                this.editLevels.splice(parseInt(btn.dataset.removeLevel, 10), 1);
                this.renderPoolAndLevels();
                this.updatePreview();
            });
        });

        this.bindDrag(levelsEl);
    },

    bindDrag(levelsEl) {
        const chips = levelsEl.querySelectorAll(".hier-level-chip");
        chips.forEach(chip => {
            chip.addEventListener("dragstart", () => {
                this.dragFromIdx = parseInt(chip.dataset.idx, 10);
                chip.classList.add("dragging");
            });
            chip.addEventListener("dragend", () => chip.classList.remove("dragging"));
            chip.addEventListener("dragover", (e) => e.preventDefault());
            chip.addEventListener("drop", (e) => {
                e.preventDefault();
                const toIdx = parseInt(chip.dataset.idx, 10);
                if (this.dragFromIdx === null || this.dragFromIdx === toIdx) return;
                const [moved] = this.editLevels.splice(this.dragFromIdx, 1);
                this.editLevels.splice(toIdx, 0, moved);
                this.dragFromIdx = null;
                this.renderPoolAndLevels();
                this.updatePreview();
            });
        });
    },

    async updatePreview() {
        const box = document.getElementById("hierPreviewTree");
        if (!box) return;
        if (!this.editLevels.length) {
            box.innerHTML = `<div class="hierarchy-pool-empty">Añade al menos un nivel para ver la vista previa.</div>`;
            return;
        }

        box.innerHTML = `<span class="spinner"></span>`;
        try {
            const cols = this.editLevels.join(", ");
            // Alias = nombre del nivel: en una tabla vinculada las columnas pueden no estar en mayúsculas
            const sql = `SELECT DISTINCT ${this.editLevels.map(c => `${c} AS ${c}`).concat(Object.keys(this.editTexts).map(l => `${this.editTexts[l]} AS ${this.editTexts[l]}`)).join(", ")} FROM ${this.fullTable} ORDER BY ${cols} LIMIT 300`;
            const rows = await Provider.runQuery(sql);
            box.innerHTML = rows.length
                ? this.buildTreeHtml(rows, this.editLevels, 0, new Set(this.emptyTokens()))
                : `<div class="hierarchy-pool-empty">La tabla todavía no tiene datos que previsualizar.</div>`;
        } catch (err) {
            box.innerHTML = `<div class="hierarchy-pool-empty">No se pudo generar la vista previa: ${UI.escapeHtml(err.message)}</div>`;
        }
    },

    /** Agrupa filas planas en un árbol anidado según el orden de niveles */
    buildTreeHtml(rows, levels, depth, empties) {
        if (depth >= levels.length) return "";
        const col = levels[depth];
        const groups = new Map();
        rows.forEach(r => {
            // «Valor vacío»: el nodo padre no tiene hijo en este nivel (no se pinta)
            if (empties && depth > 0 && r[col] !== null && r[col] !== undefined && empties.has(String(r[col]).trim())) return;
            const key = r[col] ?? "(vacío)";
            if (!groups.has(key)) groups.set(key, []);
            groups.get(key).push(r);
        });

        const items = Array.from(groups.entries()).slice(0, 50).map(([key, subRows]) => `
            <li class="hier-preview-node">
                <div class="hier-preview-label"><span class="hier-preview-level-tag">N${depth + 1}</span><span class="hier-preview-value">${UI.escapeHtml(key)}${this.editTexts[col] && subRows[0][this.editTexts[col]] ? ` <span class="hier-level-text">${UI.escapeHtml(subRows[0][this.editTexts[col]])}</span>` : ""}</span></div>
                ${depth + 1 < levels.length ? `<ul class="hier-preview-children">${this.buildTreeHtml(subRows, levels, depth + 1, empties)}</ul>` : ""}
            </li>`).join("");

        return `<ul class="hier-preview-root">${items}</ul>`;
    },

    async save() {
        const name = document.getElementById("hierNameInput").value.trim();
        if (!name) {
            UI.toast("Indica un nombre para la jerarquía.", "error");
            return;
        }
        if (!this.editLevels.length) {
            UI.toast("Añade al menos un nivel.", "error");
            return;
        }

        const levelsJson = JSON.stringify(this.editLevels).replace(/\\/g, "\\\\").replace(/'/g, "\\'");
        const emptyValue = this.emptyTokens().join(" | ");
        const texts = this.validTexts(this.editLevels, this.editTexts);
        const textsSql = Object.keys(texts).length ? `'${Provider.esc(JSON.stringify(texts))}'` : "NULL";

        try {
            // Proyectos creados antes de que existiera esta columna
            await Provider.runQuery(`ALTER TABLE ${Provider.qualifyControl(this.TABLE)} ADD COLUMN IF NOT EXISTS TEXTOS_JSON STRING`);
            if (this.editingId) {
                const sql = `UPDATE ${Provider.qualifyControl(this.TABLE)}
                    SET JERARQUIA = '${Provider.esc(name)}', NIVELES_JSON = '${levelsJson}', VALOR_VACIO = ${emptyValue ? `'${Provider.esc(emptyValue)}'` : "NULL"}, TEXTOS_JSON = ${textsSql}, FECHA_MODIFICACION = CURRENT_TIMESTAMP()
                    WHERE ${this.ID_COL} = '${Provider.esc(this.editingId)}'`;
                await Provider.runQuery(sql);
                UI.toast(`Jerarquía "${name}" actualizada.`, "success");
            } else {
                const id = Provider.newId();
                const sql = `INSERT INTO ${Provider.qualifyControl(this.TABLE)}
                    (${this.ID_COL}, DIMENSION_ID, PROYECTO_ID, JERARQUIA, NIVELES_JSON, VALOR_VACIO, TEXTOS_JSON, USUARIO, FECHA_CREACION, FECHA_MODIFICACION)
                    VALUES ('${Provider.esc(id)}', '${Provider.esc(this.dim[Dimensions.ID_COL])}', '${Provider.esc(this.project.PROYECTO_ID)}',
                            '${Provider.esc(name)}', '${levelsJson}', ${emptyValue ? `'${Provider.esc(emptyValue)}'` : "NULL"}, ${textsSql}, ${Provider.currentUserExpr()}, CURRENT_TIMESTAMP(), CURRENT_TIMESTAMP())`;
                await Provider.runQuery(sql);
                UI.toast(`Jerarquía "${name}" creada.`, "success");
            }

            this.closeTextMenu();
            document.getElementById("hierEditorWrap").innerHTML = "";
            await this.loadList();
        } catch (err) {
            UI.toast("Error al guardar la jerarquía: " + err.message, "error");
        }
    },

    async remove(id) {
        const hier = this.list.find(h => h[this.ID_COL] === id);
        if (!hier) return;
        const ok = await UI.confirm("Eliminar jerarquía", `Se eliminará la jerarquía <strong>${UI.escapeHtml(hier.JERARQUIA)}</strong>.`);
        if (!ok) return;

        try {
            await Provider.runQuery(`DELETE FROM ${Provider.qualifyControl(this.TABLE)} WHERE ${this.ID_COL} = '${Provider.esc(id)}'`);
            UI.toast(`Jerarquía "${hier.JERARQUIA}" eliminada.`, "success");
            await this.loadList();
        } catch (err) {
            UI.toast("Error al eliminar la jerarquía: " + err.message, "error");
        }
    }
};
