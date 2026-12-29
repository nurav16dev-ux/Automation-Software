/* Formula Rules page (Admin): the Main Report formulas the Daily Stock Report
   writes on every 12/2/4/6 PM run. Needs the Provider Credentials password. */
(function () {
    "use strict";
    if (typeof pages === "object") pages["formula-rules"] = "Formula Rules";

    const section = document.getElementById("page-formula-rules");
    if (!section) return;
    const body = section.querySelector("#formulaRulesBody");
    const status = section.querySelector("#formulaRulesStatus");
    let password = "";
    let rules = [];
    let fixes = [];
    let filterText = "";
    let filterColumn = "";
    let onlyCorrected = false;

    const esc = value => String(value ?? "").replace(/[&<>"']/g, c => (
        { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

    function say(message, state) {
        status.textContent = message || "";
        status.dataset.state = state || "";
        status.hidden = !message;
    }

    async function call(path, options = {}) {
        const response = await fetch("/api/formula-rules" + path, {
            ...options,
            headers: { "Content-Type": "application/json", "X-Formula-Rules-Password": password, ...(options.headers || {}) }
        });
        const payload = await response.json().catch(() => ({}));
        if (response.status === 401) { password = ""; renderUnlock(); }
        if (!response.ok) throw new Error(payload.detail || "Something went wrong.");
        return payload;
    }

    function renderUnlock() {
        body.innerHTML = `
            <form class="panel credential-access-panel" id="formulaRulesUnlock">
                <div class="credential-access-heading">
                    <span class="credential-access-icon" aria-hidden="true">
                        <svg viewBox="0 0 24 24" fill="none"><rect x="4" y="10" width="16" height="11" rx="2" stroke="currentColor" stroke-width="1.8"></rect><path d="M8 10V7a4 4 0 0 1 8 0v3" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"></path><circle cx="12" cy="15.5" r="1" fill="currentColor"></circle></svg>
                    </span>
                    <div><h2>Unlock Formula Rules</h2><p>Use the same password as Provider Credentials.</p></div>
                </div>
                <label class="form-label" for="formulaRulesPassword">Page password</label>
                <input class="form-select" id="formulaRulesPassword" type="password" autocomplete="off" required>
                <button class="primary-button full-button" type="submit">Continue</button>
            </form>`;
        body.querySelector("form").addEventListener("submit", async event => {
            event.preventDefault();
            const input = body.querySelector("#formulaRulesPassword");
            try {
                say("Checking password…", "pending");
                const response = await fetch("/api/formula-rules/unlock", {
                    method: "POST", headers: { "Content-Type": "application/json" },
                    body: JSON.stringify({ password: input.value })
                });
                const payload = await response.json().catch(() => ({}));
                if (!response.ok) throw new Error(payload.detail || "Could not unlock.");
                password = input.value;
                await load();
            } catch (error) {
                input.value = "";
                say(error.message, "error");
            }
        });
    }

    async function load() {
        say("Loading rules…", "pending");
        const payload = await call("");
        rules = payload.rules || [];
        fixes = payload.last_run_fixes || [];
        say("", "");
        renderList();
    }

    function visibleRules() {
        const text = filterText.trim().toLowerCase();
        return rules.filter(rule =>
            (!filterColumn || rule.column === filterColumn) &&
            (!onlyCorrected || rule.original || rule.changes) &&
            (!text || rule.party.toLowerCase().includes(text) || rule.template.toLowerCase().includes(text)));
    }

    function fixesPanel() {
        if (!fixes.length) return `<div class="panel"><h2>Last report</h2><p>No report has been generated with the rules yet.</p></div>`;
        const label = { reset: "Formula corrected", kept_typed_value: "Typed value kept", kept_manual_amount: "Hand-added amount kept" };
        const counts = {};
        fixes.forEach(f => { counts[f.action] = (counts[f.action] || 0) + 1; });
        const summary = Object.entries(counts).map(([a, n]) => `${n} ${esc((label[a] || a).toLowerCase())}`).join(", ");
        return `<details class="panel"><summary><strong>Last report (run ${esc(fixes[0].run)}):</strong> ${summary}</summary>
            <div class="table-responsive"><table class="admin-users-table formula-rules-table">
            <thead><tr><th>Cell</th><th>Party</th><th>What happened</th><th>Before</th><th>Rule</th></tr></thead><tbody>
            ${fixes.map(f => `<tr><td>${esc(f.cell)}</td><td>${esc(f.party)}</td><td>${esc(label[f.action] || f.action)}</td>
                <td><code>${esc(f.old)}</code></td><td><code>${esc(f.formula)}</code></td></tr>`).join("")}
            </tbody></table></div></details>`;
    }

    function renderList() {
        const columns = [...new Set(rules.map(r => r.column))].sort((a, b) => a.length - b.length || a.localeCompare(b));
        const shown = visibleRules();
        const limit = 400;
        body.innerHTML = `
            ${fixesPanel()}
            <div class="panel">
                <div class="formula-rules-toolbar">
                    <input class="form-select" type="search" id="formulaRulesSearch" placeholder="Search party or formula" value="${esc(filterText)}">
                    <select class="form-select" id="formulaRulesColumn"><option value="">All columns</option>
                        ${columns.map(c => `<option ${c === filterColumn ? "selected" : ""}>${esc(c)}</option>`).join("")}</select>
                    <label><input type="checkbox" id="formulaRulesCorrected" ${onlyCorrected ? "checked" : ""}> Only corrected or edited</label>
                    <span>${shown.length} of ${rules.length} rules</span>
                </div>
                <div class="table-responsive"><table class="admin-users-table formula-rules-table">
                    <thead><tr><th>Party (column G)</th><th>Column</th><th>Rule formula</th><th>Last change</th><th></th></tr></thead>
                    <tbody>${shown.slice(0, limit).map(rule => `
                        <tr class="${rule.active ? "" : "is-off"}" data-rule="${rule.id}">
                            <td>${esc(rule.party)}${rule.active ? "" : "<small>Switched off</small>"}</td>
                            <td>${esc(rule.column)}</td>
                            <td><code>${esc(rule.template)}</code>${rule.original ? `<small>Corrected from the ${esc(rule.seeded_from || "seed")} formula: <code>${esc(rule.original)}</code></small>` : ""}</td>
                            <td>${esc(rule.updated_by)}<small>${rule.updated_at ? esc(new Date(rule.updated_at).toLocaleString()) : ""}</small></td>
                            <td><button type="button" class="secondary-button" data-edit-rule="${rule.id}">Edit</button></td>
                        </tr>`).join("")}
                    </tbody></table></div>
                ${shown.length > limit ? `<p>Showing the first ${limit}. Search or pick a column to see the rest.</p>` : ""}
            </div>`;
        const search = body.querySelector("#formulaRulesSearch");
        search.addEventListener("input", () => { filterText = search.value; renderSoon(); });
        body.querySelector("#formulaRulesColumn").addEventListener("change", e => { filterColumn = e.target.value; renderList(); });
        body.querySelector("#formulaRulesCorrected").addEventListener("change", e => { onlyCorrected = e.target.checked; renderList(); });
        body.querySelectorAll("[data-edit-rule]").forEach(button =>
            button.addEventListener("click", () => openEditor(Number(button.dataset.editRule))));
    }

    let renderTimer = 0;
    function renderSoon() {
        clearTimeout(renderTimer);
        renderTimer = setTimeout(() => {
            renderList();
            const search = body.querySelector("#formulaRulesSearch");
            search.focus();
            search.setSelectionRange(search.value.length, search.value.length);
        }, 250);
    }

    async function openEditor(id) {
        const rule = rules.find(r => r.id === id);
        const row = body.querySelector(`tr[data-rule="${id}"]`);
        if (!rule || !row) return;
        body.querySelectorAll(".formula-rule-editor").forEach(el => el.remove());
        const editor = document.createElement("tr");
        editor.className = "formula-rule-editor";
        editor.innerHTML = `<td colspan="5">
            <label class="form-label">Rule formula for ${esc(rule.party)}, column ${esc(rule.column)}. Write {r} for this party's row.</label>
            <textarea class="form-select" rows="3" spellcheck="false">${esc(rule.template)}</textarea>
            <label class="form-label">Why are you changing it? (kept in the history)</label>
            <input class="form-select" type="text" maxlength="300">
            <label><input type="checkbox" ${rule.active ? "checked" : ""}> Use this rule (untick to leave this cell as it is in the report)</label>
            <p class="formula-rule-check" role="status" aria-live="polite"></p>
            <div class="formula-rule-actions">
                <button type="button" class="secondary-button" data-act="check">Check formula</button>
                <button type="button" class="primary-button" data-act="save" disabled>Save</button>
                <button type="button" class="secondary-button" data-act="close">Close</button>
            </div>
            <div class="formula-rule-history"><small>Loading history…</small></div></td>`;
        row.after(editor);
        const [textarea] = editor.getElementsByTagName("textarea");
        const [note, active] = editor.querySelectorAll("input");
        const result = editor.querySelector(".formula-rule-check");
        const save = editor.querySelector('[data-act="save"]');
        let checked = "";
        textarea.addEventListener("input", () => { save.disabled = true; checked = ""; result.textContent = ""; });
        active.addEventListener("change", () => { if (!active.checked) save.disabled = false; });
        editor.querySelector('[data-act="close"]').addEventListener("click", () => editor.remove());
        editor.querySelector('[data-act="check"]').addEventListener("click", async () => {
            try {
                result.textContent = "Checking…";
                const check = await call("/check", { method: "POST", body: JSON.stringify({ template: textarea.value, rule_id: id }) });
                if (!check.ok) { result.textContent = check.problems.join(" "); result.dataset.state = "error"; return; }
                result.dataset.state = "success";
                result.textContent = "The formula is valid." +
                    (check.example ? ` In the last report it becomes ${check.example.cell}: ${check.example.formula}` : "") +
                    (check.warning ? " " + check.warning : "");
                checked = textarea.value;
                save.disabled = false;
            } catch (error) { result.textContent = error.message; result.dataset.state = "error"; }
        });
        save.addEventListener("click", async () => {
            if (active.checked && checked !== textarea.value) { result.textContent = "Check the formula before saving."; return; }
            try {
                save.disabled = true;
                await call(`/${id}`, { method: "PUT", body: JSON.stringify({ template: textarea.value, is_active: active.checked, note: note.value }) });
                say(`Saved the rule for ${rule.party}, column ${rule.column}. It applies from the next report.`, "success");
                await load();
            } catch (error) { result.textContent = error.message; result.dataset.state = "error"; save.disabled = false; }
        });
        try {
            const history = await call(`/${id}/history`);
            editor.querySelector(".formula-rule-history").innerHTML = history.length
                ? `<strong>History</strong><ul>${history.map(h => `<li>${esc(new Date(h.at).toLocaleString())}, ${esc(h.by)}: <code>${esc(h.old)}</code> → <code>${esc(h.new)}</code>${h.note ? ` (${esc(h.note)})` : ""}</li>`).join("")}</ul>`
                : "<small>No changes since the rules were stored.</small>";
        } catch (error) { editor.querySelector(".formula-rule-history").textContent = error.message; }
    }

    new MutationObserver(() => {
        if (!section.classList.contains("active")) return;
        if (password) load().catch(error => say(error.message, "error"));
        else renderUnlock();
    }).observe(section, { attributes: true, attributeFilter: ["class"] });
})();
