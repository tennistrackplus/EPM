/**
 * sapVariablesDialog.js — ventana "Variables de SAP" (sapVariablesDialog.html)
 * ------------------------------------------------------------------------
 * Ventana de Office independiente que abre DracoSapReport.openVariablesDialog
 * (js/sapReport.js) al hacer doble clic en una variable de la zona Filtros.
 * Muestra TODAS las variables de la query; cada una es un campo de fichas:
 * se escribe un valor, Enter lo convierte en ficha y × la quita.
 *
 *   padre -> diálogo  { type:"init", query, variables:[{name, caption, mandatory, single, values}] }
 *   diálogo -> padre  { type:"ready" } | { type:"apply", variables:[{name, values}] } | { type:"cancel" }
 */
(function () {
    "use strict";

    let vars = [];
    const send = (p) => { try { Office.context.ui.messageParent(JSON.stringify(p)); } catch (e) { console.error(e); } };
    const $ = (id) => document.getElementById(id);

    function el(tag, cls, text) {
        const n = document.createElement(tag);
        if (cls) n.className = cls;
        if (text !== undefined) n.textContent = text;   // textContent: valores de usuario/SAP
        return n;
    }

    function render() {
        const grid = $("grid");
        grid.innerHTML = "";
        vars.forEach((v, idx) => {
            const field = el("div", "field");
            field.dataset.idx = String(idx);
            const label = el("label", null, v.caption);
            label.title = v.caption + " (" + v.name + ")";
            if (v.mandatory) label.appendChild(el("span", "req", "*"));
            field.appendChild(label);

            const box = el("div", "tokens");
            const input = el("input");
            input.type = "text";
            input.setAttribute("aria-label", v.caption);
            input.placeholder = v.values.length ? "" : (v.single ? "Valor" : "Valores");

            const drawChips = () => {
                box.querySelectorAll(".filter-chip").forEach(c => c.remove());
                v.values.forEach((val, i) => {
                    const chip = el("span", "filter-chip");
                    chip.appendChild(el("span", "chip-label", val));
                    const x = el("button", "chip-remove", "×");
                    x.type = "button";
                    x.title = "Quitar";
                    x.addEventListener("click", (e) => { e.stopPropagation(); v.values.splice(i, 1); drawChips(); input.focus(); });
                    chip.appendChild(x);
                    box.insertBefore(chip, input);
                });
                input.placeholder = v.values.length ? "" : (v.single ? "Valor" : "Valores");
                field.classList.remove("invalid");
            };
            const commit = () => {
                const t = input.value.trim();
                if (!t) return false;
                if (v.single) v.values = [t];
                else if (!v.values.includes(t)) v.values.push(t);
                input.value = "";
                drawChips();
                return true;
            };
            input.addEventListener("keydown", (e) => {
                if (e.key === "Enter") {
                    e.preventDefault();
                    commit();
                } else if (e.key === "Backspace" && !input.value && v.values.length) {
                    v.values.pop();
                    drawChips();
                } else if (e.key === "Escape") {
                    send({ type: "cancel" });
                }
            });
            input.addEventListener("blur", commit);           // lo escrito sin Enter también cuenta
            box.addEventListener("click", () => input.focus());
            box.appendChild(input);
            field.appendChild(box);
            grid.appendChild(field);
            drawChips();
        });
        const first = grid.querySelector("input");
        if (first) first.focus();
    }

    function apply() {
        // Lo que quede escrito sin Enter en cada campo
        document.querySelectorAll(".field").forEach(f => {
            const v = vars[Number(f.dataset.idx)];
            const inp = f.querySelector("input");
            const t = inp && inp.value.trim();
            if (v && t) { if (v.single) v.values = [t]; else if (!v.values.includes(t)) v.values.push(t); inp.value = ""; }
        });
        const missing = vars.filter(v => v.mandatory && !v.values.length);
        document.querySelectorAll(".field").forEach(f => {
            const v = vars[Number(f.dataset.idx)];
            f.classList.toggle("invalid", !!(v && v.mandatory && !v.values.length));
        });
        if (missing.length) {
            $("msg").textContent = "Faltan obligatorias: " + missing.map(v => v.caption).join(", ");
            return;
        }
        send({ type: "apply", variables: vars.map(v => ({ name: v.name, values: v.values.slice() })) });
    }

    Office.onReady(() => {
        $("btnClose").addEventListener("click", () => send({ type: "cancel" }));
        $("btnCancel").addEventListener("click", () => send({ type: "cancel" }));
        $("btnApply").addEventListener("click", apply);
        Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => {
            let p; try { p = JSON.parse(arg.message); } catch (e) { return; }
            if (p.type !== "init") return;
            vars = (p.variables || []).map(v => ({
                name: String(v.name), caption: String(v.caption || v.name),
                mandatory: !!v.mandatory, single: !!v.single,
                values: (v.values || []).map(String)
            }));
            $("sub").textContent = p.query ? "· " + p.query : "";
            render();
        });
        send({ type: "ready" });
    });
})();
