/* =====================================
   RUPEEBIZ CENTRAL DATA HUB
   FRONTEND PROTOTYPE
   ===================================== */

/* Sign-in guard: any API call that says "Please sign in" brings back the sign-in screen. */
const hubRawFetch = window.fetch.bind(window);
window.fetch = async (...args) => {
    const response = await hubRawFetch(...args);
    if (response.status === 401) {
        const url = String(args[0] && args[0].url ? args[0].url : args[0]);
        if (url.includes("/api/") && !url.includes("/api/auth/")) {
            response.clone().json().then(data => {
                // Only when someone was signed in; before sign-in the card is already showing.
                if (data && data.login && typeof hubUser !== "undefined" && hubUser) {
                    // Say why (for example "Not used for 12 hours"), so the cause is never a guess.
                    showAuthScreen("Your sign-in has ended. Please sign in again."
                        + (data.reason ? " Reason: " + data.reason : ""));
                    console.warn("Hub sign-in ended on", url, "-", data.reason || "no reason given");
                }
            }).catch(() => {});
        }
    }
    return response;
};


/* ---------- PAGE CONFIGURATION ---------- */

const pages = {
    overview: "Overview",
    "admin-dashboard": "Admin Dashboard",
    "provider-mrobo": "MROBO",
    "provider-realrobo": "RealROBO",
    "provider-apis": "APIs",
    today: "Today",
    history: "Processing History",
    files: "Generated Reports",
    schedule: "Schedule",
    rbdata: "RB Data Report",
    summary: "RB Summary Report",
    stock: "Daily Stock Report",
    purchase: "Purchase Tracker",
    sales: "Daily Sales Report",
    credentials: "Provider Credentials",
    exceptions: "Exception Management",
    approvals: "Approvals",
    audit: "Audit History"
};
let providerCredentialsAccessPassword = "";
let apisAccessPassword = "";  // APIs page password; cleared when you leave the page

function setApisLocked(locked) {
    const form = document.getElementById("apisUnlockForm");
    const content = document.getElementById("apisContent");
    if (!form || !content) return;
    form.hidden = !locked;
    content.hidden = locked;
    if (locked) {
        apisAccessPassword = "";
        form.reset();
    }
}

document.getElementById("apisUnlockForm")?.addEventListener("submit", async event => {
    event.preventDefault();
    const form = event.currentTarget;
    const input = form.querySelector("#apisPassword");
    const status = form.querySelector("#apisUnlockStatus");
    const button = form.querySelector('button[type="submit"]');
    button.disabled = true;
    status.hidden = false;
    status.textContent = "Checking password…";
    try {
        const response = await fetch("/api/providers/apis/unlock", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ password: input.value }),
            cache: "no-store"
        });
        const payload = await response.json().catch(() => ({}));
        if (!response.ok) {
            input.value = "";
            throw new Error(payload.detail || "Could not unlock the APIs page.");
        }
        const password = input.value;
        apisAccessPassword = password;
        status.textContent = "Loading APIs…";
        await addApiIdPanels(password);
        setupApisBatch();
        setApisLocked(false);
        apisAccessPassword = password;
        status.textContent = "";
        status.hidden = true;
    } catch (error) {
        status.textContent = error.message;
    } finally {
        button.disabled = false;
    }
});


// The APIs page opens without a password (the hub only runs on this PC).
async function openApisPage() {
    const form = document.getElementById("apisUnlockForm");
    if (form) form.hidden = true;
    try {
        await addApiIdPanels(apisAccessPassword);
    } catch (error) {
        console.warn("Could not load the added API IDs:", error);
    }
    setupApisBatch();
    setApisLocked(false);
    loadCardTimers();
}


// IDs added in Settings > Provider Credentials get their own panel (a copy of
// the API's existing panel) so each can be downloaded on its own.
async function addApiIdPanels(password) {
    let added = [], hidden = [], inactive = [], renamed = [];
    try {
        const response = await fetch("/api/providers/apis/added-ids", {
            cache: "no-store", headers: { "X-Apis-Password": password }
        });
        if (response.ok) ({ added = [], hidden = [], inactive = [], renamed = [] } = await response.json());
    } catch {}
    for (const item of added) {
        const selector = `#apisContent [data-transactions-provider="${CSS.escape(item.provider)}"]`;
        const existing = [...document.querySelectorAll(selector)];
        if (!existing.length || existing.some(b => b.dataset.transactionsAccount === item.account)) continue;
        // An API with no built-in ID (SanjogPay): its placeholder panel becomes the first added ID.
        const template = existing.map(b => b.closest(".panel")).find(p => p?.dataset.apiTemplate === "true");
        if (template) {
            delete template.dataset.apiTemplate;
            template.querySelector("h2").textContent = item.name;
            template.querySelector("[data-transactions-provider]").dataset.transactionsAccount = item.account;
            continue;
        }
        // A single-ID API's button now downloads only its own (first) ID.
        existing.forEach(b => { if (!b.dataset.transactionsAccount) b.dataset.transactionsAccount = "01"; });
        const lastPanel = existing[existing.length - 1].closest(".panel");
        const panel = lastPanel.cloneNode(true);
        panel.querySelector("h2").textContent = item.name;
        panel.dataset.addedId = "true";
        panel.querySelector(".card-timer")?.remove();  // gets its own timer box
        const status = panel.querySelector('[role="status"]');
        if (status) status.textContent = "";
        const button = panel.querySelector("[data-transactions-provider]");
        button.dataset.transactionsAccount = item.account;
        button.disabled = false;
        button.addEventListener("click", () => onProviderOperationClick(button));
        lastPanel.after(panel);
    }
    // A placeholder panel with no ID added in Settings yet is not shown.
    document.querySelectorAll('#apisContent [data-api-template="true"]').forEach(panel => panel.remove());
    // Built-in IDs renamed in Settings show their new name.
    for (const item of renamed) {
        const buttons = [...document.querySelectorAll(`#apisContent [data-transactions-provider="${CSS.escape(item.provider)}"]`)];
        const match = buttons.find(b => (b.dataset.transactionsAccount || "01") === item.account);
        const title = match?.closest(".panel")?.querySelector("h2");
        if (title) title.textContent = item.name;
    }
    // IDs moved to the Archive in Settings have no button here.
    for (const item of hidden) {
        const buttons = [...document.querySelectorAll(`#apisContent [data-transactions-provider="${CSS.escape(item.provider)}"]`)];
        const match = buttons.find(b => (b.dataset.transactionsAccount || "01") === item.account);
        match?.closest(".panel")?.remove();
    }
    // Active / Inactive switch on every API panel; only Active IDs download.
    const inactiveKeys = new Set(inactive.map(item => item.provider + ":" + item.account));
    document.querySelectorAll("#apisContent [data-transactions-provider]").forEach((button, index) => {
        const panel = button.closest(".panel");
        if (!panel.dataset.apiPanel) {
            panel.dataset.apiPanel = String(index);
            const toggle = document.createElement("label");
            toggle.className = "apis-active-switch";
            toggle.innerHTML = '<input type="checkbox" data-api-active checked><span class="apis-switch-track" aria-hidden="true"></span><span class="apis-switch-label">Active</span>';
            toggle.querySelector("input").addEventListener("change", event => toggleApiActive(panel, event.currentTarget));
            panel.prepend(toggle);
        }
        const key = button.dataset.transactionsProvider + ":" + (button.dataset.transactionsAccount || "01");
        setApiPanelActive(panel, !inactiveKeys.has(key));
    });
    arrangeApiSections();
}


const apisTiles = new Map();  // "rdp:02" -> its tile in Bulk

function apiPanelKey(button) {
    return button.dataset.transactionsProvider
        + (button.dataset.transactionsAccount ? ":" + button.dataset.transactionsAccount : "");
}


function setApiPanelActive(panel, active) {
    panel.dataset.inactive = String(!active);
    const box = panel.querySelector("[data-api-active]");
    if (box) box.checked = active;
    const label = panel.querySelector(".apis-switch-label");
    if (label) label.textContent = active ? "Active" : "Inactive";
    const button = panel.querySelector("[data-transactions-provider]");
    if (button && !providerWorkspaceBusy) button.disabled = !active;
    const tile = button ? apisTiles.get(apiPanelKey(button)) : null;
    if (tile) {
        tile.classList.toggle("is-inactive", !active);
        tile.dataset.state = active ? "active" : "inactive";

        const tick = tile.querySelector("input");
        tick.disabled = !active;
        if (!active) tick.checked = false;
        tick.dispatchEvent(new Event("change", { bubbles: true }));  // refresh the Bulk counts
    }
}


// All / Active / Inactive pills (Single and Bulk share the choice). IDs stay
// where they are; the pills only filter what is shown.
let apisStateFilter = "all";
try { apisStateFilter = localStorage.getItem("rupeebiz-apis-state") || "all"; } catch {}
let apisBulkApplyView = null;  // set by the Bulk picker

function stateFilterPills(container, counts) {
    container.querySelectorAll(".apis-state-pill").forEach(pill => pill.remove());
    [["all", "All"], ["active", "Active"], ["inactive", "Non-Active"]].forEach(([id, label]) => {
        const pill = document.createElement("button");
        pill.type = "button";
        pill.className = "apis-filter apis-state-pill";
        pill.dataset.state = id;
        pill.setAttribute("role", "tab");
        pill.setAttribute("aria-selected", String(apisStateFilter === id));
        pill.innerHTML = (id === "all" ? "" : '<span class="apis-dot"></span>') + '<span></span><span class="apis-filter-count"></span>';
        pill.querySelector("span:not(.apis-dot)").textContent = label;
        pill.querySelector(".apis-filter-count").textContent = String(counts[id]);
        pill.addEventListener("click", () => {
            apisStateFilter = id;
            try { localStorage.setItem("rupeebiz-apis-state", id); } catch {}
            arrangeApiSections();
        });
        // Before the search box (if any), so the box never has to move while typing.
        container.insertBefore(pill, container.querySelector(":scope > .apis-single-search"));
    });
}

const API_GROUP_NAMES = {
    kohinoor: "Kohinoor", a2z: "A2Z", instant: "Instant Recharge", rr: "RRR Recharge", nexora: "Nexora",
    rpee: "Rechargepee", allbills: "Allbill", newbansal: "Bansal", digitalbiz: "Digitalbiz", kai: "KAI",
    marvalpay: "Marval Nixo", mrecharge: "Mrecharge", o2pay: "O2pay", rdp: "RDP Pakhi",
    rex: "Recharge Exchange (Erech)", rpay: "Rechargepay", yepe: "Ye-Pe", allinone: "All In One (AOP SR Comm)",
    ambika: "Ambika", friends: "Friends", brother: "Brothers", goyalpay: "Goyal", sanjogpay: "SanjogPay", ytcpay: "YTC", jri: "JRI", prorecharge: "ProRecharge",
};
function apiGroupName(provider) {
    return API_GROUP_NAMES[provider] || provider;
}


// Single page: one card per API (A to Z), each ID a row with its switch and button.
function groupApiPanels(content) {
    let wrap = document.getElementById("apisGroups");
    if (!wrap) {
        wrap = document.createElement("div");
        wrap.id = "apisGroups";
        wrap.className = "apis-groups";
        wrap.innerHTML = '<div class="apis-table-head" aria-hidden="true"><span>ID name</span><span>Status</span><span>Download</span></div>';
        (document.getElementById("apisActiveTitle") || document.getElementById("apisBatch"))?.after(wrap);
    }
    const panels = [...content.querySelectorAll(".panel[data-api-panel]")];
    const byProvider = new Map();
    panels.forEach(panel => {
        const provider = panel.querySelector("[data-transactions-provider]").dataset.transactionsProvider;
        if (!byProvider.has(provider)) byProvider.set(provider, []);
        byProvider.get(provider).push(panel);
    });
    [...byProvider.entries()]
        .sort(([a], [b]) => apiGroupName(a).localeCompare(apiGroupName(b)))
        .forEach(([provider, items]) => {
            let group = wrap.querySelector(`.apis-group[data-provider="${CSS.escape(provider)}"]`);
            if (!group) {
                group = document.createElement("section");
                group.className = "apis-group";
                group.dataset.provider = provider;
                group.innerHTML = '<header class="apis-group-head"><h3></h3><span class="apis-group-count"></span></header><div class="apis-group-rows"></div>';
                group.querySelector("h3").textContent = apiGroupName(provider);
                group.dataset.search = apiGroupName(provider).toLowerCase();
            }
            wrap.append(group);  // keeps A to Z order
            const rows = group.querySelector(".apis-group-rows");
            items.sort((a, b) => (a.querySelector("[data-transactions-provider]").dataset.transactionsAccount || "01")
                .localeCompare(b.querySelector("[data-transactions-provider]").dataset.transactionsAccount || "01"))
                .forEach(panel => rows.append(panel));
        });
    return wrap;
}

function arrangeApiSections() {
    const content = document.getElementById("apisContent");
    if (!content) return;
    let bar = document.getElementById("apisActiveTitle");
    if (!bar) {
        bar = document.createElement("div");
        bar.id = "apisActiveTitle";
        bar.className = "panel apis-section-title";
        bar.setAttribute("role", "tablist");
        document.getElementById("apisBatch")?.after(bar);
    }
    const term = (document.getElementById("apisSingleSearch")?.value || "").trim().toLowerCase();
    const wrap = groupApiPanels(content);
    const panels = [...document.querySelectorAll("#apisContent .panel[data-api-panel]")];
    const inactive = panels.filter(panel => panel.dataset.inactive === "true").length;
    const shows = panel => (apisStateFilter === "all"
        || (apisStateFilter === "inactive") === (panel.dataset.inactive === "true"))
        && (!term || (panel.closest(".apis-group")?.dataset.search || "").includes(term)
            || (panel.querySelector("h2")?.textContent || "").toLowerCase().includes(term));
    panels.forEach(panel => panel.classList.toggle("apis-row-hidden", !shows(panel)));
    wrap.querySelectorAll(".apis-group").forEach(group => {
        const rows = [...group.querySelectorAll(".panel[data-api-panel]")];
        const visible = rows.filter(shows).length;
        const off = rows.filter(panel => panel.dataset.inactive === "true").length;
        group.hidden = !visible;
        // The API name header shows only when the API has more than one ID.
        group.classList.toggle("is-single", rows.length === 1);
        group.dataset.search = (group.querySelector("h3")?.textContent || "").toLowerCase();
        group.querySelector(".apis-group-count").textContent = `${rows.length} ID${rows.length === 1 ? "" : "s"}`
            + (off ? ` · ${off} inactive` : "");
    });
    const counts = { all: panels.length, active: panels.length - inactive, inactive };
    content.dataset.stateFilter = apisStateFilter;
    stateFilterPills(bar, counts);
    let finder = document.getElementById("apisSingleSearch");
    if (!finder) {
        const box = document.createElement("label");
        box.className = "apis-single-search";
        box.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="11" cy="11" r="7" fill="none" stroke="currentColor" stroke-width="2"/><path d="m20 20-3.5-3.5" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg><input id="apisSingleSearch" type="search" placeholder="Search API or ID" aria-label="Search API or ID">';
        bar.append(box);
        finder = box.querySelector("input");
        finder.addEventListener("input", arrangeApiSections);
    } else {
        // Keep it after the pills, but only move it when needed: moving the box
        // while typing takes the cursor out of it after every letter.
        if (bar.lastElementChild !== finder.parentElement) bar.append(finder.parentElement);
    }

    let empty = document.getElementById("apisStateEmpty");
    if (!empty) {
        empty = document.createElement("div");
        empty.id = "apisStateEmpty";
        empty.className = "panel apis-state-empty";
        content.append(empty);
    }
    empty.textContent = apisStateFilter === "inactive" ? "No inactive IDs. Switch an ID off to make it Inactive." : "No active IDs.";
    empty.textContent = term ? "No API or ID matches your search." : empty.textContent;
    empty.hidden = panels.some(shows);
    if (apisBulkApplyView) apisBulkApplyView();
}


async function toggleApiActive(panel, box) {
    const button = panel.querySelector("[data-transactions-provider]");
    const status = panel.querySelector('[role="status"]');
    const active = box.checked;
    box.disabled = true;
    try {
        const response = await fetch(
            `/api/providers/apis/ids/${encodeURIComponent(button.dataset.transactionsProvider)}/${encodeURIComponent(button.dataset.transactionsAccount || "01")}/${active ? "activate" : "deactivate"}`,
            { method: "POST", headers: { "X-Apis-Password": apisAccessPassword } }
        );
        const payload = await response.json().catch(() => ({}));
        if (response.status === 404 && !payload.detail?.startsWith("Unknown API")) {
            throw new Error("Close and restart run.bat once so the Hub can save Active / Inactive.");
        }
        if (!response.ok) throw new Error(payload.detail || "Could not change this ID.");
        setApiPanelActive(panel, active);
        arrangeApiSections();
        showPopupCard(panel.querySelector("h2")?.textContent || "ID", active ? "Active · it will be downloaded" : "Inactive · it will not be downloaded", !active);
    } catch (error) {
        box.checked = !active;
        if (status) { status.hidden = false; status.textContent = error.message; }
    } finally {
        box.disabled = false;
    }
}


/* ---------- REPORT CONFIGURATION ---------- */

const reportDetails = {

    rbdata: {
        title: "RB Data Report",
        number: "01",
        icon: "▤",
        description:
            "Match bulk transactions with API and robotics records to identify transaction-level differences and reconcile company margins.",
        cards: [
            ["Source Files", "mRobo / realRobo / API"],
            ["Purpose", "Data Matching"],
            ["Output", "Reconciled Data"]
        ]
    },

    summary: {
        title: "RB Summary Report",
        number: "02",
        icon: "▣",
        description:
            "Centralized account-wise sales, receivables, payables, opening balances, closing balances and transaction summaries.",
        cards: [
            ["Accounts", "Account-wise"],
            ["Purpose", "Financial Summary"],
            ["Output", "Balance Report"]
        ]
    },

    stock: {
        title: "Daily Stock Report",
        number: "03",
        icon: "▥",
        description:
            "Track vendor-level sales, purchases, receipts, payments, balance differences and closing reconciliation.",
        cards: [
            ["Frequency", "Daily"],
            ["Purpose", "Vendor Reconciliation"],
            ["Output", "Daily Stock"]
        ]
    },

    purchase: {
        title: "Automated Purchase Tracker",
        number: "04",
        icon: "▧",
        description:
            "Track monthly account-wise purchases, transaction totals, payment movements, receipts and reconciliation.",
        cards: [
            ["Frequency", "Monthly"],
            ["Purpose", "Purchase Tracking"],
            ["Output", "Monthly Tracker"]
        ]
    },

    sales: {
        title: "Daily Sales Report",
        number: "05",
        icon: "⌁",
        description:
            "Compare account and operator sales, previous-day sales and highest-sale references to identify drops and routing issues.",
        cards: [
            ["Frequency", "Daily"],
            ["Purpose", "Sales Monitoring"],
            ["Output", "Sales Analysis"]
        ]
    }
};

/* ---------- SAMPLE EXCEPTIONS ---------- */

let exceptions = [
    {
        id: 1,
        issue: "Sales mismatch",
        report: "RB Data Report",
        priority: "High",
        status: "Open"
    },
    {
        id: 2,
        issue: "Closing balance difference",
        report: "RB Summary Report",
        priority: "Medium",
        status: "Open"
    },
    {
        id: 3,
        issue: "Vendor reconciliation",
        report: "Daily Stock Report",
        priority: "High",
        status: "Open"
    },
    {
        id: 4,
        issue: "Missing source file",
        report: "RB Data Report",
        priority: "Medium",
        status: "Open"
    },
    {
        id: 5,
        issue: "Sales drop detected",
        report: "Daily Sales Report",
        priority: "High",
        status: "Open"
    },
    {
        id: 6,
        issue: "Unmatched transaction",
        report: "RB Data Report",
        priority: "Low",
        status: "Open"
    },
    {
        id: 7,
        issue: "Purchase difference",
        report: "Purchase Tracker",
        priority: "Medium",
        status: "Open"
    },
    {
        id: 8,
        issue: "Balance verification",
        report: "Daily Stock Report",
        priority: "Low",
        status: "Open"
    }
];


/* ---------- SAMPLE APPROVALS ---------- */

let approvals = [
    {
        id: 1,
        request: "RB Data Report Review",
        module: "RB Data Report",
        date: "Today",
        status: "Pending"
    },
    {
        id: 2,
        request: "Purchase Tracker Review",
        module: "Purchase Tracker",
        date: "Today",
        status: "Pending"
    },
    {
        id: 3,
        request: "Daily Sales Review",
        module: "Daily Sales Report",
        date: "Today",
        status: "Pending"
    }
];


/* ---------- DATA STORAGE IN SESSION ---------- */

// Report uploads (Daily Stock ...) kept in this browser so they survive a restart;
// downloads and fetches come from the database (/api/history).
let processingHistory = [];
try { processingHistory = JSON.parse(localStorage.getItem("rupeebiz-processing-history") || "[]"); } catch { processingHistory = []; }
if (!Array.isArray(processingHistory)) processingHistory = [];
processingHistory.forEach(item => { if (item.status === "Processing") item.status = "Stopped"; });
let savedRunHistory = [];
let auditHistory = [];
let selectedFiles = [];
let activeReport;
const reportDrafts = new Map();
const processingReports = new Set();
const reportUpload = document.getElementById("reportUpload");
const stockUpload = document.getElementById("stockUpload");
const sourceType = document.getElementById("sourceType");
let processingCount = 128;

let toastTimer;


/* ---------- CONSISTENT DATE FORMAT ---------- */

function formatIsoDateForDisplay(value) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(value || "")) return value || "";
    const [year, month, day] = value.split("-");
    return `${day}/${month}/${year}`;
}

function parseDisplayDate(value) {
    const match = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec((value || "").trim());
    if (!match) return "";
    const [, day, month, year] = match;
    const date = new Date(Number(year), Number(month) - 1, Number(day));
    if (
        date.getFullYear() !== Number(year)
        || date.getMonth() !== Number(month) - 1
        || date.getDate() !== Number(day)
    ) return "";
    return `${year}-${month}-${day}`;
}

function setupCustomDatePickers(root = document) {
    root.querySelectorAll('input[type="date"]:not([data-date-picker-enhanced])').forEach(nativeInput => {
        nativeInput.dataset.datePickerEnhanced = "true";

        const wrapper = document.createElement("div");
        wrapper.className = "date-picker-control";

        const displayInput = document.createElement("input");
        displayInput.type = "text";
        displayInput.className = "form-select date-display-input";
        displayInput.placeholder = "dd/mm/yyyy";
        displayInput.inputMode = "numeric";
        displayInput.autocomplete = "off";
        displayInput.required = nativeInput.required;
        displayInput.value = formatIsoDateForDisplay(nativeInput.value);

        if (nativeInput.id) {
            const originalId = nativeInput.id;
            displayInput.id = `${originalId}-display`;
            document.querySelectorAll(`label[for="${originalId}"]`).forEach(label => {
                label.setAttribute("for", displayInput.id);
            });
        }

        const calendarButton = document.createElement("button");
        calendarButton.type = "button";
        calendarButton.className = "date-picker-button";
        calendarButton.setAttribute("aria-label", "Open calendar");
        calendarButton.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M7 2v2M17 2v2M3.5 9h17M5 4h14a2 2 0 0 1 2 2v13a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2Z"/></svg>';

        nativeInput.classList.add("native-date-input");
        nativeInput.required = false;

        nativeInput.parentNode.insertBefore(wrapper, nativeInput);
        wrapper.append(displayInput, nativeInput, calendarButton);

        const syncDisplayToNative = () => {
            const isoDate = parseDisplayDate(displayInput.value);
            if (isoDate) {
                nativeInput.value = isoDate;
                displayInput.setCustomValidity("");
            } else if (displayInput.value) {
                nativeInput.value = "";
                displayInput.setCustomValidity("Enter a valid date in dd/mm/yyyy format.");
            } else {
                nativeInput.value = "";
                displayInput.setCustomValidity("");
            }
        };

        displayInput.addEventListener("input", () => {
            let digits = displayInput.value.replace(/\D/g, "").slice(0, 8);
            if (digits.length >= 5) {
                digits = `${digits.slice(0, 2)}/${digits.slice(2, 4)}/${digits.slice(4)}`;
            } else if (digits.length >= 3) {
                digits = `${digits.slice(0, 2)}/${digits.slice(2)}`;
            }
            displayInput.value = digits;
            syncDisplayToNative();
        });

        displayInput.addEventListener("blur", syncDisplayToNative);

        nativeInput.addEventListener("change", () => {
            displayInput.value = formatIsoDateForDisplay(nativeInput.value);
            displayInput.setCustomValidity("");
        });

        calendarButton.addEventListener("click", () => {
            if (typeof nativeInput.showPicker === "function") {
                try {
                    nativeInput.showPicker();
                    return;
                } catch (error) {
                    // Fall through for browsers that reject showPicker in this context.
                }
            }
            nativeInput.click();
        });
    });
}


/* ---------- ELEMENTS ---------- */

const sidebar = document.getElementById("sidebar");
const menuToggle = document.getElementById("menuToggle");
const themeButtons = document.querySelectorAll(".theme-picker");
const breadcrumbTitle = document.getElementById("breadcrumbTitle");

const fileInput = document.getElementById("fileInput");
const browseBtn = document.getElementById("browseBtn");
const dropZone = document.getElementById("dropZone");
const selectedFilesContainer = document.getElementById("selectedFiles");
const processBtn = document.getElementById("processBtn");

const toast = document.getElementById("toast");


/* ---------- TOAST ---------- */

function showToast(message) {

    toast.textContent = message;
    toast.classList.add("show");

    clearTimeout(toastTimer);

    toastTimer = setTimeout(() => {
        toast.classList.remove("show");
    }, 3000);
}


/* ---------- AUDIT ---------- */

function auditTimeText(when) {
    const day = when.toLocaleDateString("en-GB", { day: "2-digit", month: "2-digit", year: "numeric" }).replace(/\//g, "-");
    const time = when.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
    return when.toDateString() === new Date().toDateString() ? time : day + " " + time;
}

function addAudit(event, details) {

    auditHistory.unshift({
        event,
        details,
        time: auditTimeText(new Date())
    });

    renderAudit();
    // Saved in PostgreSQL so the list is still there after sign-out (page visits are saved by navigateTo).
    if (event !== "Navigation" && typeof hubUser !== "undefined" && hubUser) {
        fetch("/api/activity/audit", { method: "POST", headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ event: String(event), details: String(details ?? "") }) }).catch(() => {});
    }
}

// Every button press goes to Audit History (and the database): "<button> · <page>".
// Left out: menu items (saved as Navigation), theme picks (saved as Theme Changed),
// show/hide password eyes, calendar buttons and the sign-in screen.
document.addEventListener("click", event => {
    if (typeof hubUser === "undefined" || !hubUser) return;
    const control = event.target.closest("button, [role='button'], a[href], input[type='submit'], input[type='button']");
    if (!control || control.closest(".nav-item, .theme-picker, .password-eye, .date-picker-button, .auth-signout, .auth-card")) return;
    const label = (control.getAttribute("aria-label") || control.innerText || control.value || control.title || "")
        .replace(/\s+/g, " ").trim().slice(0, 80);
    if (!label) return;
    const page = (typeof breadcrumbTitle !== "undefined" && breadcrumbTitle?.textContent || "").trim();
    addAudit("Button clicked", page ? `${label} · ${page}` : label);
}, true);

async function loadAuditHistory() {
    // The signed-in person's earlier Audit History from the database, newest first.
    try {
        const response = await fetch("/api/activity/mine?limit=200", { credentials: "same-origin" });
        if (!response.ok) return;
        const data = await response.json();
        auditHistory = (data.rows || []).map(row => ({
            event: row.event, details: row.details, time: auditTimeText(new Date(row.at))
        }));
        renderAudit();
    } catch {}
}


function renderAudit() {

    const tbody = document.getElementById("auditTable");

    if (!auditHistory.length) {
        tbody.innerHTML = `
            <tr>
                <td colspan="3" class="empty-cell">
                    No session activity recorded yet.
                </td>
            </tr>
        `;
        return;
    }

    tbody.innerHTML = auditHistory.map(item => `
        <tr>
            <td>${escapeHTML(item.event)}</td>
            <td>${escapeHTML(item.details)}</td>
            <td>${escapeHTML(item.time)}</td>
        </tr>
    `).join("");
}


/* ---------- HTML ESCAPING ---------- */

function escapeHTML(value) {

    return String(value).replace(/[&<>"']/g, character => {

        const replacements = {
            "&": "&amp;",
            "<": "&lt;",
            ">": "&gt;",
            '"': "&quot;",
            "'": "&#39;"
        };

        return replacements[character];

    });
}


/* ---------- NAVIGATION ---------- */

// Sections not opened to users yet: their sidebar item shows "Soon" and opens a Coming soon page.
// Remove a name from this list to open that section again.
// Reports are not kept in the browser's report library for now (Admin report library /
// Generated Reports). Set this to true to keep them again.
const STORE_REPORTS_IN_LIBRARY = false;

const COMING_SOON_PAGES = ["rbdata", "summary", "purchase", "sales", "exceptions", "approvals", "files"];

// The Overview number cards (Files Processed, Reports Available, Open Exceptions, Pending Approvals)
// are hidden for now. Set this to true to show them again.
const SHOW_OVERVIEW_STATS = false;

function comingSoonSection(page) {
    let section = document.getElementById("page-coming-soon");
    if (!section) {
        section = document.createElement("section");
        section.className = "page";
        section.id = "page-coming-soon";
        section.innerHTML = `<div class="coming-soon">
            <div class="coming-soon-icon" aria-hidden="true">🚧</div>
            <span class="coming-soon-chip">Coming soon</span>
            <h1 data-coming-soon-title></h1>
            <p>This section is being built and will open here soon.</p>
            <button type="button" class="secondary-button" data-coming-soon-back>← Back to Overview</button></div>`;
        section.querySelector("[data-coming-soon-back]").addEventListener("click", () => navigateTo("overview"));
        document.getElementById("page-overview").parentElement.append(section);
    }
    section.querySelector("[data-coming-soon-title]").textContent = pages[page];
    return section;
}

function markComingSoonNav() {
    COMING_SOON_PAGES.forEach(page => {
        const item = document.querySelector(`.nav-item[data-page="${page}"]`);
        if (!item || item.querySelector(".nav-soon")) return;
        item.classList.add("is-coming-soon");
        item.querySelector(".nav-badge")?.remove();
        const chip = document.createElement("span");
        chip.className = "nav-soon";
        chip.textContent = "Soon";
        item.append(chip);
    });
}
markComingSoonNav();
if (!SHOW_OVERVIEW_STATS) {
    document.querySelectorAll("#page-overview .stats-grid").forEach((grid) => { grid.hidden = true; });
}

function navigateTo(page) {

    if (!pages[page]) {
        return;
    }

    if (page === "provider-apis") openApisPage();  // no password: the page opens straight away

    if (page !== "credentials") {
        providerCredentialsAccessPassword = "";
        const credentialsContainer = document.getElementById("providerCredentialsForms");
        if (credentialsContainer?.querySelector("[data-provider-credential-form]")) {
            renderProviderCredentialsUnlockForm();
        }
    }

    document.querySelectorAll(".page").forEach(section => {
        section.classList.remove("active");
    });

    const target = document.getElementById("page-" + page);

    if (!target) {
        return;
    }

    const comingSoon = COMING_SOON_PAGES.includes(page);
    (comingSoon ? comingSoonSection(page) : target).classList.add("active");

    document.querySelectorAll(".nav-item").forEach(button => {
        button.classList.remove("active");
    });

    const activeNav = document.querySelector(
        `.nav-item[data-page="${page.startsWith("provider-") ? "overview" : page}"]`
    );

    if (activeNav) {
        activeNav.classList.add("active");
    }

    breadcrumbTitle.textContent = pages[page];

    sidebar.classList.remove("open");

    if (reportDetails[page] && !comingSoon) {
        renderReportPage(page);
    }

    if (page === "files" || page === "admin-dashboard") renderReportLibrary();
    const publish = document.getElementById("publishReport");
    if (publish) publish.hidden = !STORE_REPORTS_IN_LIBRARY;
    if (page === "admin-dashboard") loadAdminUsers();
    if (page === "stock") showStockPrevious();
    if (page === "schedule") { loadSchedules(); pollFlowLive(); }
    if (page === "history") { loadSchedules(); loadProcessingHistory(); }
    if (page === "today") loadToday(); else stopTodayRefresh();
    if (page === "provider-mrobo" || page === "provider-realrobo") { loadCardTimers(); pollFlowLive(); }
    if (page === "provider-apis") pollFlowLive();
    if (page === "credentials") {
        if (providerCredentialsAccessPassword) {
            loadProviderCredentials();
        } else {
            renderProviderCredentialsUnlockForm();
        }
    }

    window.scrollTo({
        top: 0,
        behavior: "smooth"
    });

    addAudit("Navigation", "Opened " + pages[page]);
    if (typeof hubUser !== "undefined" && hubUser) {  // page visits go to the activity log in PostgreSQL
        fetch("/api/activity/page", { method: "POST", headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ page, title: pages[page] }) }).catch(() => {});
    }
}


function setProviderCredentialsStatus(message, state) {
    const status = document.getElementById("providerCredentialsStatus");
    status.textContent = message;
    status.dataset.state = state || "";
    status.hidden = !message;
}


function renderProviderCredentialsUnlockForm() {
    const container = document.getElementById("providerCredentialsForms");
    container.classList.remove("credential-tabbed");
    container.innerHTML = `
        <form class="panel credential-access-panel" id="providerCredentialsUnlockForm">
            <div class="credential-access-heading">
                <span class="credential-access-icon" aria-hidden="true">
                    <svg viewBox="0 0 24 24" fill="none">
                        <rect x="4" y="10" width="16" height="11" rx="2" stroke="currentColor" stroke-width="1.8"></rect>
                        <path d="M8 10V7a4 4 0 0 1 8 0v3" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"></path>
                        <circle cx="12" cy="15.5" r="1" fill="currentColor"></circle>
                    </svg>
                </span>
                <div>
                    <h2>Unlock Provider Credentials</h2>
                    <p>Enter the page password to manage provider account logins.</p>
                </div>
            </div>
            <label class="form-label" for="providerCredentialsPassword">Page password</label>
            <input class="form-select" id="providerCredentialsPassword" type="password" autocomplete="off" required>
            <button class="primary-button full-button" type="submit">Continue</button>
        </form>
    `;
    setProviderCredentialsStatus("", "");
    container.querySelector("form").addEventListener("submit", event => {
        event.preventDefault();
        unlockProviderCredentials(event.currentTarget);
    });
}


function confirmProviderCredentialDeletion(providerLabel, accountId) {
    return confirmCredentialAction({
        title: "Delete this account?",
        message: `Delete ${providerLabel} Account ${accountId}? Its username and password will be cleared. Other account numbers will not change.`,
        action: "Delete account",
    });
}


function confirmCredentialAction({ title, message, action, tone = "danger" }) {
    const dialog = document.getElementById("providerCredentialConfirmDialog");
    dialog.querySelector("#providerCredentialConfirmTitle").textContent = title;
    dialog.querySelector("[data-credential-confirm-message]").textContent = message;
    dialog.querySelector("[data-credential-confirm-delete]").textContent = action;
    dialog.dataset.tone = tone;

    return new Promise(resolve => {
        dialog.addEventListener(
            "close",
            () => resolve(dialog.returnValue === "delete"),
            { once: true }
        );
        dialog.querySelector("[data-credential-confirm-cancel]").onclick = () => {
            dialog.close("cancel");
        };
        dialog.querySelector("[data-credential-confirm-delete]").onclick = () => {
            dialog.close("delete");
        };
        dialog.addEventListener(
            "click",
            event => {
                if (event.target === dialog) {
                    dialog.close("cancel");
                }
            },
            { once: true }
        );
        dialog.showModal();
    });
}


async function unlockProviderCredentials(form) {
    const passwordInput = form.querySelector("#providerCredentialsPassword");
    const button = form.querySelector('button[type="submit"]');
    const password = passwordInput.value;
    button.disabled = true;
    setProviderCredentialsStatus("Checking password…", "pending");

    try {
        const response = await fetch("/api/settings/provider-credentials/unlock", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ password })
        });
        const payload = await response.json().catch(() => ({}));
        if (!response.ok) {
            if (response.status === 401) {
                passwordInput.value = "";
            }
            throw new Error(payload.detail || "Could not unlock provider credentials.");
        }

        providerCredentialsAccessPassword = password;
        const loaded = await loadProviderCredentials();
        if (!loaded) {
            providerCredentialsAccessPassword = "";
            renderProviderCredentialsUnlockForm();
            setProviderCredentialsStatus(
                "The password was accepted, but provider settings could not be loaded.",
                "error"
            );
            return;
        }
        setProviderCredentialsStatus("Provider credentials unlocked.", "success");
    } catch (error) {
        setProviderCredentialsStatus(
            error.message || "Could not unlock provider credentials.",
            "error"
        );
    } finally {
        button.disabled = false;
    }
}


const EYE_ICON = '<svg class="eye-open" viewBox="0 0 24 24" aria-hidden="true"><path d="M2 12s3.6-7 10-7 10 7 10 7-3.6 7-10 7S2 12 2 12z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/><circle cx="12" cy="12" r="3" fill="none" stroke="currentColor" stroke-width="1.8"/></svg>'
    + '<svg class="eye-closed" viewBox="0 0 24 24" aria-hidden="true"><path d="M3 3l18 18M10.6 5.1A10.6 10.6 0 0 1 12 5c6.4 0 10 7 10 7a17 17 0 0 1-3.2 4M6.6 6.6A17 17 0 0 0 2 12s3.6 7 10 7a9.9 9.9 0 0 0 5.4-1.6M9.9 9.9a3 3 0 0 0 4.2 4.2" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>';


// The eye button: shows what is typed, or loads the saved password (one at a time).
async function togglePasswordVisibility(form, button) {
    const input = button.parentElement.querySelector("input");
    const row = button.closest("[data-credential-account]");
    const showing = input.type === "text";
    if (showing) {
        input.type = "password";
        // A saved password that was only looked at goes back to "leave blank to keep".
        if (input.dataset.revealed && input.value === input.dataset.revealed) input.value = "";
        delete input.dataset.revealed;
    } else {
        if (!input.value && button.dataset.revealPassword === "saved") {
            button.disabled = true;
            try {
                const response = await fetch(
                    `/api/settings/provider-credentials/${encodeURIComponent(form.dataset.providerCredentialForm)}/${encodeURIComponent(row.dataset.credentialAccount)}/password`,
                    { cache: "no-store", headers: { "X-Provider-Credentials-Password": providerCredentialsAccessPassword } }
                );
                const payload = await response.json().catch(() => ({}));
                if (response.status === 404) throw new Error("Close and restart run.bat once so the Hub can show saved passwords.");
                if (!response.ok) throw new Error(payload.detail || "Could not show the saved password.");
                input.value = payload.password || "";
                input.dataset.revealed = input.value;
            } catch (error) {
                setProviderCredentialsStatus(error.message, "error");
                return;
            } finally {
                button.disabled = false;
            }
        }
        input.type = "text";
    }
    button.classList.toggle("is-showing", !showing);
    button.setAttribute("aria-label", showing ? "Show password" : "Hide password");
    button.title = showing ? "Show password" : "Hide password";
}


function renderProviderCredentialRow(provider, account, isSaved, rowClass = "") {
    const accountId = escapeHTML(account.account_id);
    const isConfigured = Boolean(account.username && account.password_configured);
    const status = account.state === "inactive" ? "Inactive"
        : isConfigured ? "Configured" : isSaved ? "Incomplete" : "Not saved";
    const statusKey = account.state === "inactive" ? "inactive"
        : isConfigured ? "configured" : isSaved ? "incomplete" : "empty";
    // Saved rows are read-only until Edit is pressed; a new empty row starts in edit mode.
    const editing = !isSaved;
    const locked = editing ? "" : " disabled";
    const label = `${escapeHTML(provider.label)} Account ${accountId}`;
    const name = account.name ? escapeHTML(account.name) : "Account " + accountId;
    return `
        <tr class="${rowClass}${editing ? " credential-editing" : ""}" data-credential-account="${accountId}" data-credential-saved="${isSaved}"${account.added ? ' data-credential-added="true"' : ""}>
            ${provider.id === "apis" ? `<th scope="row"><span class="credential-name-text">${name}</span>${account.added ? ' <span class="credential-added-tag">Added</span>' : ""}<input class="form-select credential-input credential-name-input" type="text" maxlength="60" data-credential-name value="${escapeHTML(account.name || "")}" data-original="${escapeHTML(account.name || "")}" autocomplete="off" aria-label="${label} ID name"></th>` : ""}
            <td><input class="form-select credential-input" type="text" data-credential-username value="${escapeHTML(account.username || "")}" data-original="${escapeHTML(account.username || "")}" autocomplete="username" aria-label="${label} username"${locked}></td>
            <td><div class="password-field"><input class="form-select credential-input" type="password" data-credential-password autocomplete="new-password" placeholder="${account.password_configured ? "Saved · type to change" : "Enter password"}" aria-label="${label} new password"${locked}><button class="password-eye" type="button" data-reveal-password="${account.password_configured ? "saved" : ""}" aria-label="Show password" title="Show password">${EYE_ICON}</button></div></td>
            <td><span class="credential-state" data-status="${statusKey}">${status}</span></td>
            <td><div class="credential-row-actions">
                <button class="action-button credential-edit-button" type="button" data-edit-account aria-label="Edit ${label}">Edit</button>
                <button class="action-button credential-row-save" type="button" data-row-save aria-label="Save ${label}">Save</button>
                <button class="action-button credential-row-cancel" type="button" data-row-cancel aria-label="Cancel editing ${label}">Cancel</button>
                <button class="action-button danger credential-delete-button" type="button" data-delete-account="${accountId}" aria-label="Delete ${label}">Delete</button>
            </div></td>
        </tr>
    `;
}


// Edit button: unlock one row (name, username, password) without touching the others.
function setCredentialRowEditing(row, editing) {
    row.classList.toggle("credential-editing", editing);
    row.querySelectorAll("[data-credential-username], [data-credential-password]")
        .forEach(input => input.disabled = !editing);
    if (!editing) {
        row.querySelectorAll("[data-original]").forEach(input => input.value = input.dataset.original);
        const password = row.querySelector("[data-credential-password]");
        password.value = "";
        password.type = "password";
        delete password.dataset.revealed;
        row.querySelector("[data-reveal-password]")?.classList.remove("is-showing");
        return;
    }
    const first = row.querySelector("[data-credential-name]") || row.querySelector("[data-credential-username]");
    first?.focus();
    first?.select?.();
}


async function saveProviderCredentialRow(form, row, button) {
    const provider = form.dataset.providerCredentialForm;
    const accountId = row.dataset.credentialAccount;
    const nameInput = row.querySelector("[data-credential-name]");
    const usernameInput = row.querySelector("[data-credential-username]");
    const passwordInput = row.querySelector("[data-credential-password]");
    const newName = nameInput ? nameInput.value.trim() : "";
    const nameChanged = Boolean(nameInput) && newName !== nameInput.dataset.original;
    const username = usernameInput.value.trim();
    const password = passwordInput.dataset.revealed && passwordInput.value === passwordInput.dataset.revealed
        ? "" : passwordInput.value;
    const loginChanged = username !== usernameInput.dataset.original || Boolean(password);
    if (nameInput && !newName) {
        setProviderCredentialsStatus("Enter a name for the ID.", "error");
        nameInput.focus();
        return;
    }
    if (!nameChanged && !loginChanged) {
        setCredentialRowEditing(row, false);
        setProviderCredentialsStatus("Nothing changed.", "");
        return;
    }
    const headers = {
        "Content-Type": "application/json",
        "X-Provider-Credentials-Password": providerCredentialsAccessPassword
    };
    const done = [];
    button.disabled = true;
    setProviderCredentialsStatus("Saving…", "pending");
    try {
        if (loginChanged) {
            const response = await fetch("/api/settings/provider-credentials/" + encodeURIComponent(provider), {
                method: "POST", headers,
                body: JSON.stringify({ accounts: [{ account_id: accountId, username, password }] })
            });
            const payload = await response.json().catch(() => ({}));
            if (response.status === 401) { providerCredentialsAccessPassword = ""; renderProviderCredentialsUnlockForm(); }
            if (!response.ok) throw new Error(payload.detail || "Could not save the login.");
            done.push("Login saved.");
        }
        if (nameChanged) {
            const response = await fetch(`/api/settings/provider-credentials/apis/accounts/${encodeURIComponent(accountId)}`, {
                method: "PUT", headers, body: JSON.stringify({ name: newName })
            });
            const payload = await response.json().catch(() => ({}));
            if (response.status === 401) { providerCredentialsAccessPassword = ""; renderProviderCredentialsUnlockForm(); }
            if (response.status === 405 || response.status === 404) throw new Error("Close and restart run.bat once so the Hub can rename IDs.");
            if (!response.ok) throw new Error(payload.detail || "Could not rename the ID.");
            done.push(payload.detail || "ID renamed.");
        }
        const refreshed = await loadProviderCredentials();
        setProviderCredentialsStatus(
            refreshed ? done.join(" ") + " Changes apply to the next run." : done.join(" ") + " The settings could not be reloaded.",
            refreshed ? "success" : "error"
        );
    } catch (error) {
        const prefix = done.length ? done.join(" ") + " " : "";
        if (done.length) await loadProviderCredentials();
        setProviderCredentialsStatus(prefix + (error.message || "Could not save."), "error");
    } finally {
        button.disabled = false;
    }
}


function renderApiAddIdPanel(provider) {
    if (!provider.groups) return "";
    const options = provider.groups
        .map(group => `<option value="${escapeHTML(group.id)}">${escapeHTML(group.label)}</option>`).join("");
    return `
        <div class="api-add-id" data-api-add hidden>
            <div class="api-add-id-head">
                <h3>Add a new ID</h3>
                <p>It is listed under its API, gets its own button on the APIs page and its own sheet in the day's workbook.</p>
            </div>
            <div class="api-add-id-grid">
                <label><span>API</span><select class="form-select" data-add-group><option value="">Choose API…</option>${options}</select></label>
                <label><span>ID name</span><input class="form-select" type="text" maxlength="60" data-add-name placeholder="e.g. Roam All Allbill New_77" autocomplete="off"></label>
                <label><span>Username</span><input class="form-select" type="text" data-add-username autocomplete="off"></label>
                <label><span>Password</span><div class="password-field"><input class="form-select" type="password" data-add-password autocomplete="new-password"><button class="password-eye" type="button" data-reveal-password="" aria-label="Show password" title="Show password">${EYE_ICON}</button></div></label>
            </div>
            <div class="api-add-id-actions">
                <button class="primary-button" type="button" data-add-save>Add ID</button>
                <button class="secondary-button" type="button" data-add-cancel>Cancel</button>
            </div>
        </div>`;
}


function openApiAddIdPanel(form, groupId = "") {
    const panel = form.querySelector("[data-api-add]");
    if (!panel) return;
    panel.hidden = false;
    if (groupId) panel.querySelector("[data-add-group]").value = groupId;
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
    panel.querySelector(groupId ? "[data-add-name]" : "[data-add-group]").focus();
}


async function saveApiAddId(form, button) {
    const panel = form.querySelector("[data-api-add]");
    const value = selector => panel.querySelector(selector).value;
    const body = {
        group: value("[data-add-group]"),
        name: value("[data-add-name]").trim(),
        username: value("[data-add-username]").trim(),
        password: value("[data-add-password]"),
    };
    if (!body.group || !body.name || !body.username || !body.password) {
        setProviderCredentialsStatus("Choose the API and enter the ID name, username and password.", "error");
        return;
    }
    button.disabled = true;
    setProviderCredentialsStatus(`Adding ${body.name}…`, "pending");
    try {
        const response = await fetch("/api/settings/provider-credentials/apis/accounts", {
            method: "POST",
            headers: {
                "Content-Type": "application/json",
                "X-Provider-Credentials-Password": providerCredentialsAccessPassword,
            },
            body: JSON.stringify(body),
        });
        const payload = await response.json().catch(() => ({}));
        if (!response.ok) {
            if (response.status === 401) {
                providerCredentialsAccessPassword = "";
                renderProviderCredentialsUnlockForm();
            }
            throw new Error(payload.detail || "Could not add the ID.");
        }
        await loadProviderCredentials();
        const row = document.querySelector(`[data-provider-credential-form="apis"] [data-credential-account="${CSS.escape(payload.account_id || "")}"]`);
        row?.classList.add("credential-row-new");
        row?.scrollIntoView({ behavior: "smooth", block: "center" });
        setProviderCredentialsStatus(payload.detail || "ID added.", "success");
    } catch (error) {
        setProviderCredentialsStatus(error.message || "Could not add the ID.", "error");
    } finally {
        button.disabled = false;
    }
}


// APIs: a heading with the API's name, then each of its IDs underneath.
function groupApiAccounts(accounts) {
    const groups = new Map();
    accounts.forEach(account => {
        const group = account.group || "Other";
        if (!groups.has(group)) groups.set(group, []);
        groups.get(group).push(account);
    });
    return [...groups.entries()]
        .sort(([a], [b]) => a.localeCompare(b))
        .map(([group, items]) => [group, items.sort((a, b) => Number(a.account_id) - Number(b.account_id))]);
}


// APIs: deleted IDs wait here, by API, with Restore and Delete.
function renderApiArchive(provider) {
    if (!provider.groups) return "";
    const archived = provider.accounts.filter(account => account.state === "archived");
    const body = archived.length
        ? groupApiAccounts(archived).map(([group, items]) => `
            <tr class="credential-group-row"><th colspan="4"><span class="credential-group-name">${escapeHTML(group)}</span><span class="credential-group-count">${items.length} ID${items.length === 1 ? "" : "s"}</span></th></tr>
            ${items.map(account => `
            <tr data-archived-account="${escapeHTML(account.account_id)}" data-archived-name="${escapeHTML(account.name || "")}">
                <th scope="row">${escapeHTML(account.name || "Account " + account.account_id)}${account.added ? ' <span class="credential-added-tag">Added</span>' : ""}</th>
                <td class="archive-username">${escapeHTML(account.username || "–")}</td>
                <td><span class="archive-state">Archived · not downloaded</span></td>
                <td class="archive-actions">
                    <button class="action-button archive-restore-button" type="button" data-archive-restore>Restore</button>
                    <button class="action-button danger credential-delete-button" type="button" data-archive-delete>Delete</button>
                </td>
            </tr>`).join("")}`).join("")
        : '<tr><td colspan="4" class="archive-empty">No archived IDs. Deleting an API ID moves it here, so it can be restored.</td></tr>';
    return `
        <section class="credential-archive">
            <div class="credential-archive-head">
                <h3>Archive</h3>
                <span class="credential-group-count">${archived.length} ID${archived.length === 1 ? "" : "s"}</span>
                <p>Archived IDs keep their login but are not downloaded. Restore puts one back; Delete removes it for good.</p>
            </div>
            <div class="table-responsive">
                <table>
                    <thead><tr><th>ID</th><th>USERNAME</th><th>STATUS</th><th>ACTION</th></tr></thead>
                    <tbody>${body}</tbody>
                </table>
            </div>
        </section>`;
}


async function apiArchiveAction(form, row, button, action) {
    const name = row.dataset.archivedName
        || row.querySelector("th")?.childNodes[0]?.textContent.trim() || "this ID";
    const accountId = row.dataset.archivedAccount || row.dataset.credentialAccount;
    const prompts = {
        archive: { title: "Move to Archive?", message: `${name} moves to the Archive. Its login is kept, but it is not downloaded until you restore it.`, action: "Move to Archive", tone: "neutral" },
        delete: { title: "Delete for good?", message: `${name} and its login are removed permanently. This cannot be undone. Sheets already saved are kept.`, action: "Delete permanently" },
    };
    if (prompts[action] && !await confirmCredentialAction(prompts[action])) return;
    button.disabled = true;
    const busy = { archive: "Moving to Archive", restore: "Restoring", delete: "Deleting" }[action];
    setProviderCredentialsStatus(`${busy} ${name}…`, "pending");
    try {
        const url = action === "delete"
            ? `/api/settings/provider-credentials/apis/${encodeURIComponent(accountId)}`
            : `/api/settings/provider-credentials/apis/accounts/${encodeURIComponent(accountId)}/${action}`;
        const response = await fetch(url, {
            method: action === "delete" ? "DELETE" : "POST",
            headers: { "X-Provider-Credentials-Password": providerCredentialsAccessPassword },
        });
        const payload = await response.json().catch(() => ({}));
        if (!response.ok) {
            if (response.status === 401) {
                providerCredentialsAccessPassword = "";
                renderProviderCredentialsUnlockForm();
            }
            throw new Error(payload.detail || "Could not update the ID.");
        }
        await loadProviderCredentials();
        const detail = action === "delete" ? `${name} deleted permanently.` : payload.detail;
        setProviderCredentialsStatus(detail || "Done.", "success");
        showToast(detail || "Done.");
    } catch (error) {
        setProviderCredentialsStatus(error.message || "Could not update the ID.", "error");
    } finally {
        button.disabled = false;
    }
}


function renderProviderCredentialRows(provider) {
    const accounts = provider.accounts
        .filter(account => account.state !== "archived")
        .filter(account => account.name || account.username || account.password_configured);
    const row = (account, rowClass = "") => renderProviderCredentialRow(provider, account,
        Boolean(account.username || account.password_configured), rowClass);
    if (!accounts.some(account => account.group)) return accounts.map(account => row(account)).join("");
    // Same as the APIs page: the API name header only for APIs with more than one ID.
    return groupApiAccounts(accounts)
        .map(([group, items]) => items.length === 1
            ? row(items[0], "credential-single-row")
            : `
            <tr class="credential-group-row"><th colspan="5"><span class="credential-group-name">${escapeHTML(group)}</span><span class="credential-group-count">${items.length} IDs</span></th></tr>
            ${items.map((account, index) => row(account,
                "credential-grouped-row" + (index === items.length - 1 ? " credential-grouped-last" : ""))).join("")}`)
        .join("");
}


function updateProviderCredentialCapacity(form) {
    const accountLimit = Number(form.dataset.accountLimit);
    const visibleAccounts = form.querySelectorAll("[data-credential-account]").length;
    const count = form.querySelector("[data-account-count]");
    const addButton = form.querySelector("[data-add-account]");
    if (form.dataset.providerCredentialForm === "apis") {
        count.textContent = `${visibleAccounts} IDs`;
        addButton.disabled = false;
        return;
    }
    count.textContent = `${visibleAccounts} / ${accountLimit} account slots`;
    addButton.disabled = visibleAccounts >= accountLimit;
}


function addProviderCredentialAccount(form) {
    const accountLimit = Number(form.dataset.accountLimit);
    const usedIds = new Set(
        Array.from(form.querySelectorAll("[data-credential-account]"))
            .map(row => row.dataset.credentialAccount)
    );
    let accountId = "";
    for (let number = 1; number <= accountLimit; number += 1) {
        const candidate = String(number).padStart(2, "0");
        if (!usedIds.has(candidate)) {
            accountId = candidate;
            break;
        }
    }

    if (!accountId) {
        setProviderCredentialsStatus(
            `This provider already has the maximum of ${accountLimit} account slots.`,
            "error"
        );
        return;
    }

    const provider = {
        id: form.dataset.providerCredentialForm,
        label: form.dataset.providerLabel,
    };
    const account = {
        account_id: accountId,
        username: "",
        password_configured: false,
    };
    const tbody = form.querySelector("tbody");
    const nextRow = Array.from(tbody.querySelectorAll("[data-credential-account]"))
        .find(row => Number(row.dataset.credentialAccount) > Number(accountId));
    if (nextRow) {
        nextRow.insertAdjacentHTML(
            "beforebegin",
            renderProviderCredentialRow(provider, account, false)
        );
    } else {
        tbody.insertAdjacentHTML(
            "beforeend",
            renderProviderCredentialRow(provider, account, false)
        );
    }
    updateProviderCredentialCapacity(form);
    form.querySelector(
        `[data-credential-account="${accountId}"] [data-credential-username]`
    ).focus();
}


async function deleteProviderCredentialAccount(form, row, button) {
    const accountId = row.dataset.credentialAccount;
    if (form.dataset.providerCredentialForm === "apis") {
        await apiArchiveAction(form, row, button, "archive");
        return;
    }
    if (row.dataset.credentialSaved !== "true") {
        row.remove();
        updateProviderCredentialCapacity(form);
        return;
    }

    const provider = form.dataset.providerCredentialForm;
    const providerLabel = form.dataset.providerLabel;
    if (!await confirmProviderCredentialDeletion(providerLabel, accountId)) {
        return;
    }

    button.disabled = true;
    setProviderCredentialsStatus(`Deleting ${providerLabel} Account ${accountId}…`, "pending");
    try {
        const response = await fetch(
            `/api/settings/provider-credentials/${encodeURIComponent(provider)}/${encodeURIComponent(accountId)}`,
            {
                method: "DELETE",
                headers: {
                    "X-Provider-Credentials-Password": providerCredentialsAccessPassword,
                },
            }
        );
        const payload = await response.json().catch(() => ({}));
        if (!response.ok) {
            if (response.status === 401) {
                providerCredentialsAccessPassword = "";
                renderProviderCredentialsUnlockForm();
            }
            throw new Error(payload.detail || "Could not delete provider account.");
        }

        row.remove();
        updateProviderCredentialCapacity(form);
        setProviderCredentialsStatus(
            payload.detail || "Account deleted. Changes apply to the next provider run.",
            "success"
        );
    } catch (error) {
        setProviderCredentialsStatus(
            error.message || "Could not delete provider account.",
            "error"
        );
    } finally {
        button.disabled = false;
    }
}


function renderProviderCredentialForms(providers) {
    const container = document.getElementById("providerCredentialsForms");
    const apis = providers.find(provider => provider.groups);
    const archivedCount = apis ? apis.accounts.filter(account => account.state === "archived").length : 0;
    // One page per provider (tabs), and the Archive behind its own button on the right.
    const toolbar = `
        <div class="credential-tabs-bar">
            <div class="credential-tabs" role="tablist">
                ${providers.map(provider => `<button type="button" role="tab" data-credential-tab="${escapeHTML(provider.id)}">${escapeHTML(provider.label)}<span class="credential-tab-count">${provider.accounts.filter(a => a.state !== "archived" && (a.name || a.username || a.password_configured)).length}</span></button>`).join("")}
            </div>
            ${apis ? `<button type="button" class="credential-archive-button" data-credential-tab="archive"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 4h18v4H3zM5 8h14v12H5zM10 12h4" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round" stroke-linecap="round"/></svg>Archive<span class="credential-tab-count">${archivedCount}</span></button>` : ""}
        </div>`;
    const archivePanel = apis
        ? `<div class="panel credential-archive-panel" data-credential-view="archive">${renderApiArchive(apis)}</div>`
        : "";
    container.classList.add("credential-tabbed");
    container.innerHTML = toolbar + providers.map(provider => `
        <form class="panel provider-credential-form" data-credential-view="${escapeHTML(provider.id)}" data-provider-credential-form="${escapeHTML(provider.id)}" data-provider-label="${escapeHTML(provider.label)}" data-account-limit="${provider.accounts.length}">
            <div class="panel-heading">
                <div>
                    <h2>${escapeHTML(provider.label)}</h2>
                    <p>Delete clears only that account’s login details. Account numbers are not shifted.</p>
                </div>
            </div>
            <div class="credential-account-actions">
                <button class="secondary-button" type="button" data-add-account>${provider.id === "apis" ? "+ Add API ID" : "Add account"}</button>
                <span class="credential-state" data-account-count></span>
            </div>
            ${renderApiAddIdPanel(provider)}
            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>${provider.id === "apis" ? "<th>ACCOUNT</th>" : ""}<th>USERNAME</th><th>PASSWORD</th><th>STATUS</th><th>ACTION</th></tr>
                    </thead>
                    <tbody>
                        ${renderProviderCredentialRows(provider)}
                    </tbody>
                </table>
            </div>
            <button class="primary-button full-button" type="submit">Save ${escapeHTML(provider.label)} credentials</button>
        </form>
    `).join("") + archivePanel;

    const views = [...container.querySelectorAll("[data-credential-view]")];
    const tabs = [...container.querySelectorAll("[data-credential-tab]")];
    const showView = id => {
        if (!views.some(view => view.dataset.credentialView === id)) id = views[0]?.dataset.credentialView;
        views.forEach(view => view.hidden = view.dataset.credentialView !== id);
        tabs.forEach(tab => tab.setAttribute("aria-selected", String(tab.dataset.credentialTab === id)));
        try { localStorage.setItem("rupeebiz-credentials-view", id); } catch {}
    };
    tabs.forEach(tab => tab.addEventListener("click", () => showView(tab.dataset.credentialTab)));
    let savedView = "";
    try { savedView = localStorage.getItem("rupeebiz-credentials-view") || ""; } catch {}
    showView(savedView);

    container.querySelector(".credential-archive-panel")?.addEventListener("click", event => {
        const target = event.target instanceof Element ? event.target : null;
        const restore = target?.closest("[data-archive-restore]");
        const remove = target?.closest("[data-archive-delete]");
        const button = restore || remove;
        if (button) apiArchiveAction(null, button.closest("[data-archived-account]"), button, restore ? "restore" : "delete");
    });

    container.querySelectorAll("[data-provider-credential-form]").forEach(form => {
        updateProviderCredentialCapacity(form);
        // Enter in the Add ID fields adds the ID instead of saving the whole table.
        form.querySelector("[data-api-add]")?.addEventListener("keydown", event => {
            if (event.key !== "Enter" || event.target instanceof HTMLButtonElement) return;
            event.preventDefault();
            saveApiAddId(form, form.querySelector("[data-add-save]"));
        });
        form.addEventListener("keydown", event => {
            const row = event.target instanceof Element ? event.target.closest(".credential-editing[data-credential-account]") : null;
            if (event.key === "Escape" && row && row.dataset.credentialSaved === "true") {
                setCredentialRowEditing(row, false);
                return;
            }
            if (event.key !== "Enter" || !row || event.target instanceof HTMLButtonElement) return;
            event.preventDefault();
            saveProviderCredentialRow(form, row, row.querySelector("[data-row-save]"));
        });
        form.addEventListener("submit", event => {
            event.preventDefault();
            saveProviderCredentialForm(form);
        });
        form.addEventListener("click", event => {
            const target = event.target instanceof Element ? event.target : null;
            const eye = target?.closest("[data-reveal-password]");
            if (eye) {
                togglePasswordVisibility(form, eye);
                return;
            }
            const addButton = target?.closest("[data-add-account]");
            if (addButton) {
                if (form.querySelector("[data-api-add]")) openApiAddIdPanel(form);
                else addProviderCredentialAccount(form);
                return;
            }
            const groupAdd = target?.closest("[data-add-to-group]");
            if (groupAdd) {
                openApiAddIdPanel(form, groupAdd.dataset.addToGroup);
                return;
            }
            const addSave = target?.closest("[data-add-save]");
            if (addSave) {
                saveApiAddId(form, addSave);
                return;
            }
            if (target?.closest("[data-add-cancel]")) {
                const panel = form.querySelector("[data-api-add]");
                panel.querySelectorAll("input").forEach(input => input.value = "");
                panel.hidden = true;
                return;
            }

            const editRow = target?.closest("[data-credential-account]");
            if (target?.closest("[data-edit-account]")) {
                setCredentialRowEditing(editRow, true);
                return;
            }
            const rowSave = target?.closest("[data-row-save]");
            if (rowSave) {
                saveProviderCredentialRow(form, editRow, rowSave);
                return;
            }
            if (target?.closest("[data-row-cancel]")) {
                if (editRow.dataset.credentialSaved !== "true") {
                    editRow.remove();  // a new row that was never saved
                    updateProviderCredentialCapacity(form);
                } else {
                    setCredentialRowEditing(editRow, false);
                }
                return;
            }

            const deleteButton = target?.closest("[data-delete-account]");
            if (deleteButton) {
                const row = deleteButton.closest("[data-credential-account]");
                deleteProviderCredentialAccount(form, row, deleteButton);
            }
        });
    });
}


async function loadProviderCredentials() {
    const container = document.getElementById("providerCredentialsForms");
    if (!providerCredentialsAccessPassword) {
        renderProviderCredentialsUnlockForm();
        return false;
    }
    setProviderCredentialsStatus("", "");
    container.innerHTML = '<div class="panel">Loading provider settings…</div>';

    try {
        const response = await fetch("/api/settings/provider-credentials", {
            cache: "no-store",
            headers: {
                "X-Provider-Credentials-Password": providerCredentialsAccessPassword
            }
        });
        const payload = await response.json().catch(() => ({}));
        if (!response.ok) {
            if (response.status === 401) {
                providerCredentialsAccessPassword = "";
                renderProviderCredentialsUnlockForm();
            }
            throw new Error(payload.detail || "Could not load provider credentials.");
        }
        if (!Array.isArray(payload.providers) || !payload.providers.length) {
            throw new Error("The Hub returned no provider credential settings.");
        }
        renderProviderCredentialForms(payload.providers);
        return true;
    } catch (error) {
        container.innerHTML = "";
        setProviderCredentialsStatus(
            location.protocol === "file:"
                ? "Open the Hub at http://127.0.0.1:8770 to load provider settings."
                : error.message || "Could not load provider credentials.",
            "error"
        );
        return false;
    }
}


async function saveProviderCredentialForm(form) {
    const provider = form.dataset.providerCredentialForm;
    const button = form.querySelector('button[type="submit"]');
    const accounts = Array.from(form.querySelectorAll("[data-credential-account]"))
        .map(row => ({
            account_id: row.dataset.credentialAccount,
            username: row.querySelector("[data-credential-username]").value,
            password: row.querySelector("[data-credential-password]").value
        }))
        .filter(account => account.username.trim() || account.password);

    if (!accounts.length) {
        setProviderCredentialsStatus("Enter a username or password change before saving.", "error");
        return;
    }

    button.disabled = true;
    setProviderCredentialsStatus("Saving provider credentials…", "pending");
    try {
        const response = await fetch(
            "/api/settings/provider-credentials/" + encodeURIComponent(provider),
            {
                method: "POST",
                headers: {
                    "Content-Type": "application/json",
                    "X-Provider-Credentials-Password": providerCredentialsAccessPassword
                },
                body: JSON.stringify({ accounts })
            }
        );
        const payload = await response.json().catch(() => ({}));
        if (!response.ok) {
            if (response.status === 401) {
                providerCredentialsAccessPassword = "";
                renderProviderCredentialsUnlockForm();
            }
            throw new Error(payload.detail || "Could not save provider credentials.");
        }

        const refreshed = await loadProviderCredentials();
        setProviderCredentialsStatus(
            refreshed
                ? "Credentials saved. Changes apply to the next provider run."
                : "Credentials were saved, but the settings could not be reloaded.",
            refreshed ? "success" : "error"
        );
    } catch (error) {
        setProviderCredentialsStatus(
            error.message || "Could not save provider credentials.",
            "error"
        );
    } finally {
        button.disabled = false;
    }
}


/* ---------- NAVIGATION BUTTONS ---------- */

document.querySelectorAll("[data-refresh-page]").forEach(control => {
    control.addEventListener("click", event => {
        event.preventDefault();
        window.location.reload();
    });
});

document.querySelectorAll("[data-page]").forEach(button => {

    button.addEventListener("click", () => {

        const page = button.dataset.page;

        navigateTo(page);

    });

});


/* ---------- DASHBOARD SHORTCUTS ---------- */

document.querySelectorAll("[data-goto]").forEach(element => {

    element.addEventListener("click", () => {

        navigateTo(element.dataset.goto);

    });

});


/* ---------- REPORT PAGES ---------- */



function renderReportPage(page) {

    const details = reportDetails[page];

    const container = document.getElementById("page-" + page);

    if (!details || !container) {
        return;
    }

    if (page !== "stock" && page !== "purchase") {
        if (activeReport) reportDrafts.set(activeReport, { files: selectedFiles, source: sourceType.value });
        if (page !== "rbdata") {
            const uploadPanel = reportUpload.querySelector(".panel");
            uploadPanel.querySelector(".upload-mode")?.remove();
            uploadPanel.classList.remove("playwright-upload");
            for (const option of sourceType.options) option.disabled = false;
        }
        const draft = reportDrafts.get(page);
        activeReport = page;
        selectedFiles = draft?.files ?? [];
        sourceType.value = draft?.source ?? "mRobo";
    }

    container.innerHTML = `

        <div class="page-heading">

            <div>
                <h1>${details.title}</h1>
                <p>Reporting module ${details.number} · Prototype interface</p>
            </div>

            <button class="secondary-button" data-goto="files">
                View generated reports
            </button>

        </div>

        <p class="report-description">
            ${details.description}
        </p>

        <div class="report-overview-grid">

            ${details.cards.map(card => `
                <div class="report-mini-card">
                    <span>${escapeHTML(card[0])}</span>
                    <h3>${escapeHTML(card[1])}</h3>
                </div>
            `).join("")}

        </div>

    `;

    if (page === "purchase") {
        container.insertAdjacentHTML("beforeend", `
            <form class="panel" id="purchaseDailyForm">
                <h2>Update the Monthly Purchase Tracker</h2>
                <p>Upload the six sources for a business date. Excel updates that date in the monthly workbook using the existing Tracker formulas.</p>
                <label class="form-label" for="purchaseDate">Business date</label>
                <input id="purchaseDate" name="business_date" class="form-select" type="date" required>
                ${[
                    ["mrobo", "MROBO Stat Report"],
                    ["realrobo", "RealROBO Statistics"],
                    ["icici", "ICICI"],
                    ["icici_second", "ICICI (2)"],
                    ["hdfc", "HDFC"],
                    ["idfc", "IDFC"]
                ].map(([name, label]) => `
                    <label class="form-label" for="purchase-${name}">${label}</label>
                    <input id="purchase-${name}" name="${name}" class="form-select" type="file" accept=".xls,.xlsx,.xlsm,.xlsb,.xlt,.xltx,.xltm,.csv" required>
                `).join("")}
                <button class="primary-button full-button" type="submit" value="monthly">Generate Monthly Tracker</button>
                <button class="secondary-button" type="submit" value="daily-review">Generate Daily Input Review</button>
                <p role="status"></p>
            </form>`);
        container.querySelector("#purchaseDailyForm").addEventListener("submit", generatePurchaseDailyReview);
    } else {
        if (page !== "stock") {
            reportUpload.querySelector(".date-range-fields").hidden = page !== "rbdata";
        }
        container.append(page === "stock" ? stockUpload : reportUpload);
        if (page !== "stock") renderSelectedFiles();
    }

    if (["stock", "purchase", "rbdata"].includes(page)) {
        setupUploadMode(page, container);
    }

    setupCustomDatePickers(container);

    container.querySelectorAll("[data-goto]").forEach(button => {

        button.addEventListener("click", () => {
            navigateTo(button.dataset.goto);
        });

    });

}

const uploadModes = new Map();

async function runProviderAction(operation, button, panel, status, standalone = false) {
    if (operation === "export" || operation === "stat") {
        await exportProviderStatistics(
            button,
            operation === "export" ? "rbdata" : "stock",
            panel,
            status,
            standalone
        );
    } else if (operation === "purchase") {
        await downloadPurchaseReport(button, panel, status);
    } else if (operation === "update") {
        await runProviderPurchaseUpdate(button, panel, status);
    } else if (operation === "transactions") {
        await downloadProviderTransactions(button, panel, status);
    }
}

async function downloadProviderTransactions(button, panel, status, { saveFile = true, operation = "transactions", deferSave = false } = {}) {
    const provider = button.dataset.transactionsProvider;
    const account = button.dataset.transactionsAccount || "";  // one ID of a multi-ID API
    const panelName = account ? (panel.querySelector("h2")?.textContent || "") : "";
    const label = panelName || { kohinoor: "MU Airtel Kohinoor Kalyani", a2z: "NE Airtel A2Z SB Multi", instant: "PB Airtel Instant Ridhi", rr: "PB Airtel RRR", nexora: "Roam Airtel Nexora Livelong Digital New", rpee: "Rechargepee (AXOM_922 / Zaman Telecom)", allbills: "Allbill", newbansal: "Roam All Bansal", digitalbiz: "Roam All Digitalbiz Teknova Services", kai: "Roam All KAI", marvalpay: "Marval Nixo New", mrecharge: "Roam All Mrecharge Manchanda", o2pay: "Roam All O2pay", rdp: "Roam All RDP Pakhi New", rex: "Roam All Rech I / II / III Erech", rpay: "ROAM All Rechargepay Swamiraj", yepe: "Roam All Ye-Pe New", allinone: "Roam Jio AOP SR Comm New", ambika: "Roam VI Ambika", friends: "Roam VI Friends MJ", brother: "UPE Airtel Brothers SP CO", goyalpay: "UPE Airtel Goyal Multi", sanjogpay: "SanjogPay", ytcpay: "UPW Airtel YTC Shri Ram", jri: "Roam All JRI", prorecharge: "Roam All ProRecharge" }[provider] || provider;
    // The APIs page has one shared date for every portal (To date = From date).
    const fromDate = (panel.querySelector("input[name=date_from]") || document.getElementById("apis-from"))?.value || "";
    const toDate = (panel.querySelector("input[name=date_to]") || document.getElementById("apis-to"))?.value || fromDate;
    status.hidden = false;
    if (!fromDate) {
        status.textContent = "Choose the date in Report date at the top of this page first.";
        return;
    }
    if (toDate < fromDate) {
        status.textContent = "From date must be on or before To date.";
        return;
    }
    if (location.protocol !== "http:" || location.port !== "8770"
        || !["127.0.0.1", "localhost"].includes(location.hostname)) {
        status.textContent = "Open the RupeeBiz Hub from its local server on port 8770 first.";
        return;
    }
    button.disabled = true;
    status.textContent = "";
    if (saveFile) warnOtpBefore([provider]);  // a bulk run (saveFile false) warns once for all its APIs
    let liveAccounts = [];
    let runError = "";
    const onLive = event => { liveAccounts = event.detail || []; };
    panel.addEventListener("api-live", onLive);
    try {
        const file = await runProviderDownloadJob(
            provider,
            operation,
            Object.assign(account ? { date_from: fromDate, date_to: toDate, account } : { date_from: fromDate, date_to: toDate },
                deferSave && operation === "transactions" ? { defer_save: "1" } : {}),
            panel,
            status
        );
        if (saveFile) downloadReport({ name: file.name, blob: file });
        status.textContent = "";  // no success line: the results table shows each account
        // A single API run ends here, so its pop-up stays until closed; in a bulk run
        // the "Bulk download · Completed" pop-up is the one that stays.
        showApiSavedPopup(panel.querySelector("h2")?.textContent || label, liveAccounts,
            operation === "ocpm" ? "Balance saved" : (file && file.deferred ? "Downloaded" : "Sheet saved"), "ID", saveFile,
            file && file.reportPath ? file.reportPath : "");
        if (saveFile) {  // a bulk run writes one Audit History line for all APIs instead
            addAudit(operation === "ocpm" ? "Balance Fetch" : "Transaction History Download", label + " · " + formatIsoDateForDisplay(fromDate)
                + " to " + formatIsoDateForDisplay(toDate));
        }
        return file;
    } catch (error) {
        status.textContent = error.message;
        runError = error.message;
        return null;
    } finally {
        panel.removeEventListener("api-live", onLive);
        button.disabled = false;
        // A single API run saves its live summary to Downloads (a bulk run saves one for all APIs).
        if (saveFile) {
            saveApiLiveSummary(panel.querySelector("h2")?.textContent || label, fromDate,
                [{ api: panel.querySelector("h2")?.textContent || label, accounts: liveAccounts, error: runError }]);
        }
    }
}

/* ---------- TODAY PAGE ---------- */
// One page for the day: what ran, what failed and which files were saved (from the
// hub's download history). Refreshes every 30 seconds while it is open.

const TODAY_OPERATIONS = { transactions: "Transaction History", stat: "Statistics", purchase: "Purchase Report", update: "Purchase Update",
    export: "Export Report", ocpm: "Balance", workbook: "Saved the day's workbook" };
let todayTimer = null;

function stopTodayRefresh() {
    if (todayTimer) clearInterval(todayTimer);
    todayTimer = null;
}

async function loadToday() {
    const body = document.getElementById("todayRows");
    if (!body) return;
    if (!todayTimer) todayTimer = setInterval(() => {
        if (document.getElementById("page-today")?.classList.contains("active")) loadToday(); else stopTodayRefresh();
    }, 30000);
    let data;
    try {
        const response = await fetch("/api/today", { cache: "no-store" });
        data = await response.json().catch(() => ({}));
        if (!response.ok) throw new Error(typeof data.detail === "string" ? data.detail : "Could not load today's runs.");
    } catch (error) {
        body.innerHTML = "";
        const tr = body.insertRow();
        const td = tr.insertCell();
        td.colSpan = 7;
        td.className = "empty-cell";
        td.textContent = error.message;
        return;
    }
    const runs = Array.isArray(data.runs) ? data.runs : [];
    const running = Array.isArray(data.running) ? data.running : [];
    const ok = run => run.status === "completed";
    const todayNote = document.getElementById("todayNote");
    if (todayNote) {
        todayNote.textContent = data.warning || "Newest first. Open a saved file straight from here.";
        todayNote.classList.toggle("warning-note", Boolean(data.warning));
    }
    const failed = runs.filter(run => run.status === "failed");
    const set = (id, text) => { const el = document.getElementById(id); if (el) el.textContent = text; };
    set("todayDate", "Every download started from the hub on " + formatIsoDateForDisplay(data.date || "")
        + ", by a person or a timer.");
    set("todayRuns", String(runs.length));
    set("todaySaved", String(runs.filter(run => ok(run) && run.file_path).length));
    set("todayFailed", String(failed.length));
    set("todayFailedNote", failed.length ? "need a look" : "all good");
    set("todayRunning", String(running.length));
    set("todayRunningNote", running.length
        ? running.map(job => job.label + " " + (TODAY_OPERATIONS[job.operation] || job.operation || "")).join(", ")
        : "nothing running");
    body.innerHTML = "";
    if (!runs.length) {
        const td = body.insertRow().insertCell();
        td.colSpan = 7;
        td.className = "empty-cell";
        td.textContent = "Nothing has run today yet.";
        return;
    }
    runs.forEach(run => {
        const tr = body.insertRow();
        tr.dataset.state = run.status;
        const cell = text => { const td = tr.insertCell(); td.textContent = text; return td; };
        cell(liveTime(run.finished_at) || "–");
        const what = cell((run.label || run.provider) + " · " + (TODAY_OPERATIONS[run.operation] || run.operation)
            + (run.account ? " · " + run.account : ""));
        if (run.started_by) {
            const by = document.createElement("small");
            by.className = "today-by";
            by.textContent = "by " + run.started_by;
            what.append(by);
        }
        const dates = run.date_from ? formatIsoDateForDisplay(run.date_from)
            + (run.date_to && run.date_to !== run.date_from ? " to " + formatIsoDateForDisplay(run.date_to) : "") : "–";
        cell(dates);
        const result = tr.insertCell();
        const pill = document.createElement("span");
        pill.className = "apis-pill";
        pill.dataset.state = ok(run) ? "saved" : (run.status === "skipped" || run.status === "stopped") ? "skipped" : "failed";
        pill.textContent = ok(run) ? (run.file_path ? "Saved" : "Downloaded")
            : run.status === "skipped" ? "Skipped" : run.status === "stopped" ? "Stopped" : "Failed";
        result.append(pill);
        cell(run.row_count ? Number(run.row_count).toLocaleString("en-IN") : "–");
        const file = tr.insertCell();
        if (run.file_path) {
            const name = document.createElement("span");
            name.className = "today-file";
            name.textContent = run.file_name || run.file_path;
            file.append(name);
            if (run.file_exists) file.append(reportActionButtons(run.file_path));
            else { const gone = document.createElement("small"); gone.textContent = " (not found now)"; file.append(gone); }
        } else file.textContent = "–";
        cell(run.status === "failed" ? (run.detail || "Failed.") : (run.detail || ""));
    });
}

document.getElementById("todayRefresh")?.addEventListener("click", () => loadToday());

/* ---------- "OTP NEEDED" WARNING BEFORE A RUN ---------- */

// Rechargepee, YePe and GoyalPay can ask for a login OTP. The bot keeps each portal's
// sign-in after the first OTP, so the warning shows only when this PC has no recent one.
const OTP_PORTALS = ["rpee", "yepe", "goyalpay", "sanjogpay"];

async function warnOtpBefore(providers) {
    const asked = [...new Set(providers)].filter(p => OTP_PORTALS.includes(p));
    if (!asked.length) return;
    try {
        const response = await fetch("/api/providers/otp-check?providers=" + encodeURIComponent(asked.join(",")),
            { cache: "no-store" });
        if (!response.ok) return;
        const portals = (await response.json()).portals || {};
        const needed = asked.filter(p => portals[p] && !portals[p].remembered).map(p => portals[p].label);
        if (!needed.length) return;
        showPopupCard("OTP may be needed · " + needed.join(", "),
            "Keep the phone with that number ready. The bot checks Gmail first; if it can't find the code, "
            + "open the bot's Chrome from the taskbar and type the OTP within 90 seconds. After that the portal "
            + "remembers this PC.", true, true);
    } catch {}  // a warning must never stop the run
}

/* ---------- START / END TIMES IN THE LIVE SUMMARIES ---------- */

const providerJobTimes = new Map();  // job id -> { started, finished } from the hub

// Per running job: usual duration and ID count ("about N min left") and whether Stop fits.
const providerJobInfo = new Map();

function providerTimeLeft(info, done, startedAt) {
    if (!info) return "";
    const elapsed = startedAt ? Math.max(0, (Date.now() - new Date(startedAt).getTime()) / 1000) : 0;
    const total = info.expected_ids || 0;
    let remaining;
    if (done && total > done) remaining = (elapsed / done) * (total - done);
    else if (info.expected) remaining = info.expected - elapsed;
    else return "";
    if (!Number.isFinite(remaining)) return "";
    if (remaining <= 20) return "Almost done…";
    const mins = Math.round(remaining / 60);
    return (mins < 1 ? "Less than a minute left" : `About ${mins} min left`)
        + (total ? ` · ${done} of about ${total} IDs done` : "");
}

function noteJobTimes(job) {
    if (job && job.job_id && job.started_at) {
        providerJobTimes.set(job.job_id, { started: job.started_at, finished: job.finished_at || null });
    }
}

function liveTime(value) {
    if (!value) return "";
    const moment = value instanceof Date ? value : new Date(value);
    if (Number.isNaN(moment.getTime())) return "";
    return moment.toLocaleTimeString("en-IN", { hour: "numeric", minute: "2-digit", second: "2-digit", hour12: true });
}

function liveDuration(from, to) {
    const start = from instanceof Date ? from : new Date(from);
    const end = to ? (to instanceof Date ? to : new Date(to)) : new Date();
    const seconds = Math.max(0, Math.round((end - start) / 1000));
    if (!Number.isFinite(seconds)) return "";
    const h = Math.floor(seconds / 3600), m = Math.floor((seconds % 3600) / 60), s = seconds % 60;
    if (h) return `${h} h ${m} min`;
    if (m) return `${m} min ${s} s`;
    return `${s} s`;
}

// "Started 3:54:10 pm · Ended 4:02:33 pm · Took 8 min 23 s" (or "Running for ..." while it runs).
function liveTimesLine(started, finished, running) {
    if (!started) return null;
    const line = document.createElement("p");
    line.className = "live-times";
    const parts = [`<span>Started <b>${liveTime(started)}</b></span>`];
    if (!running && finished) {
        parts.push(`<span>Ended <b>${liveTime(finished)}</b></span>`, `<span>Took <b>${liveDuration(started, finished)}</b></span>`);
    } else {
        parts.push(`<span>Ended <b>–</b></span>`, `<span>Running for <b>${liveDuration(started)}</b></span>`);
    }
    line.innerHTML = parts.join("");
    return line;
}

// Earliest start and latest end of a list of ID rows (each with started_at / finished_at).
function accountsSpan(accounts) {
    const starts = accounts.map(a => a.started_at).filter(Boolean).sort();
    const ends = accounts.map(a => a.finished_at).filter(Boolean).sort();
    return { started: starts[0] || null, finished: ends[ends.length - 1] || null };
}

// The live summary of an API download as a CSV in the browser's Downloads folder
// (opens in Excel): one line per ID, or one per API when it reported no IDs.
function saveApiLiveSummary(title, reportDate, apis) {
    const quote = value => {
        const text = String(value ?? "");
        return /[",\n\r]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
    };
    const lines = [["API", "ID", "Status", "Rows", "Details", "Error", "Report date", "Started", "Ended", "Took"]];
    const day = reportDate ? formatIsoDateForDisplay(reportDate) : "";
    const times = (from, to) => from ? [liveTime(from), liveTime(to), to ? liveDuration(from, to) : ""] : ["", "", ""];
    const all = [];
    apis.forEach(api => {
        const accounts = Array.isArray(api.accounts) ? api.accounts : [];
        if (!accounts.length) {
            lines.push([api.api, "", api.error ? "FAILED" : (api.status || ""), "", api.details || "", api.error || "", day,
                ...times(api.startedAt, api.finishedAt)]);
            all.push({ started_at: api.startedAt, finished_at: api.finishedAt });
            return;
        }
        accounts.forEach(account => {
            lines.push([api.api, account.account || "", account.status || "",
                account.rows ?? "", account.details || "", account.error || (api.error && !account.status ? api.error : ""), day,
                ...times(account.started_at, account.finished_at)]);
            all.push(account);
        });
    });
    const span = accountsSpan(all.map(a => ({ started_at: a.started_at instanceof Date ? a.started_at.toISOString() : a.started_at,
        finished_at: a.finished_at instanceof Date ? a.finished_at.toISOString() : a.finished_at })));
    if (span.started) lines.push([], ["Whole run", "", "", "", "", "", day, ...times(span.started, span.finished)]);
    const now = new Date();
    const pad = number => String(number).padStart(2, "0");
    const stamp = `${pad(now.getDate())}-${pad(now.getMonth() + 1)}-${now.getFullYear()} ${pad(now.getHours())}.${pad(now.getMinutes())}`;
    const safeTitle = String(title || "API").replace(/[\\/:*?"<>|]+/g, " ").trim().slice(0, 80);
    const csv = "\ufeff" + lines.map(line => line.map(quote).join(",")).join("\r\n");
    downloadReport({ name: `Live summary - ${safeTitle} - ${stamp}.csv`, blob: new Blob([csv], { type: "text/csv;charset=utf-8" }) });
}


// Collects the per-account rows a provider job reports while it runs. With
// popupLabel set (MROBO / RealROBO), each account gets its own pop-up as it finishes.
function watchJobAccounts(panel, popupLabel = "") {
    const watch = { accounts: [], seen: new Map(), pending: new Map() };
    watch.update = accounts => {
        watch.accounts = accounts || [];
        if (!popupLabel) return;
        watch.accounts.forEach(account => idPopupStep(watch, popupLabel, account));
    };
    // Failures that were never retried (e.g. a wrong password): shown when the run ends.
    watch.flush = () => { if (popupLabel) flushIdPopups(watch, popupLabel); };
    watch.onLive = event => watch.update(event.detail);
    panel.addEventListener("api-live", watch.onLive);
    watch.stop = () => panel.removeEventListener("api-live", watch.onLive);
    return watch;
}


// One ID's result -> its pop-up. A first failure gets no pop-up yet: a failed ID
// runs once more after the loop (RETRYING, then its new result), so its pop-up
// comes after that retry ("Done on retry" / "Failed again"). A failure that is not
// retried is shown by flushIdPopups() when the run ends.
function idPopupStep(state, label, account) {
    const key = String(account.account || "");
    const status = String(account.status || "").trim().toUpperCase();
    if (!key || !status) return;
    if (status === "RETRYING") {
        if (state.seen.has(key)) state.seen.set(key, "RETRYING");
        state.pending.delete(key);
        return;
    }
    const before = state.seen.get(key);
    const retried = before === "RETRYING"
        || (/FAIL|ERROR|PARTIAL|TIMEOUT/.test(before || "") && before !== status);
    if (before !== undefined && !retried) return;
    state.seen.set(key, status);
    const ok = ID_OK_STATUSES.includes(status) && !account.error;
    if (!ok && !retried) { state.pending.set(key, account); return; }
    state.pending.delete(key);
    showIdPopup(label, account, retried);
}


function flushIdPopups(state, label) {
    state.pending.forEach(account => showIdPopup(label, account, false));
    state.pending.clear();
}


// Every status a script reports for an ID that worked (MROBO Purchase says DOWNLOADED).
const ID_OK_STATUSES = ["SUCCESS", "CLICKED", "SAVED", "COMPLETED", "DONE", "UPDATED", "DOWNLOADED", "NO PURCHASES"];


function showIdPopup(label, account, retried = false) {
    const status = String(account.status || "").toUpperCase();
    const ok = ID_OK_STATUSES.includes(status) && !account.error;
    const rows = Number(account.rows) || 0;
    // The ID name is the heading; the report and result go underneath.
    showPopupCard(
        `${account.account} · ${ok ? (retried ? "Done on retry" : "Done") : (retried ? "Failed again" : "Failed")}`,
        label + (ok
            ? (rows ? ` · ${rows.toLocaleString("en-IN")} rows` : " · Saved")
            : ` · ${account.error || status.toLowerCase() || "not saved"}`),
        !ok
    );
}


// Last pop-up of a MROBO / RealROBO run: every ID done and the centralized file made.
function showCentralizedPopup(label, accounts, fileName = "", path = "") {
    const total = accounts.length;
    const good = accounts.filter(a => ID_OK_STATUSES
        .includes(String(a.status || "").toUpperCase()) && !a.error).length;
    showPopupCard(
        `${label} · Completed`,
        (total ? `${good} of ${total} IDs saved and centralized` : "Centralized")
            + (fileName ? ` · ${fileName}` : ""),
        total > 0 && good < total,
        true,
        0,
        openReportActions(path)
    );
}


// A pop-up for each sheet or report saved (they stack during a bulk download).
function showApiSavedPopup(name, accounts = [], savedTitle = "Sheet saved", unit = "ID", final = false, path = "") {
    const rows = accounts.reduce((sum, a) => sum + (Number(a.rows) || 0), 0);
    const problems = accounts.filter(a => a.error);
    showPopupCard(
        problems.length ? savedTitle + " with problems" : savedTitle,
        name + (rows ? ` · ${rows.toLocaleString("en-IN")} rows` : "")
            + (problems.length ? ` · ${problems.length} ${unit}${problems.length === 1 ? "" : "s"} failed` : ""),
        problems.length > 0,
        final,
        0,
        openReportActions(path)
    );
}


// "Open file" / "Open folder" for a saved report: the hub opens it on this PC
// (Excel, or File Explorer with the file selected).
async function openReport(path, what = "file") {
    if (!path) return;
    try {
        const response = await fetch("/api/files/open", {
            method: "POST",
            headers: { "Content-Type": "application/x-www-form-urlencoded" },
            body: new URLSearchParams({ path, what }),
            cache: "no-store"
        });
        const result = await response.json().catch(() => ({}));
        if (!response.ok) throw new Error(typeof result.detail === "string" ? result.detail : "Could not open it.");
    } catch (error) {
        showPopupCard(what === "folder" ? "Could not open the folder" : "Could not open the file", error.message, true);
    }
}

function openReportActions(path) {
    if (!path) return [];
    return [
        { label: "Open file", run: () => openReport(path, "file") },
        { label: "Open folder", run: () => openReport(path, "folder") }
    ];
}

function reportActionButtons(path, className = "report-open-actions") {
    const wrap = document.createElement("span");
    wrap.className = className;
    openReportActions(path).forEach(action => {
        const button = document.createElement("button");
        button.type = "button";
        button.className = "report-open-button";
        button.textContent = action.label;
        button.title = path;
        button.addEventListener("click", action.run);
        wrap.append(button);
    });
    return wrap;
}

function showPopupCard(heading, detail, warn = false, final = false, duration = 0, actions = []) {
    let stack = document.getElementById("apiPopups");
    if (!stack) {
        stack = document.createElement("div");
        stack.id = "apiPopups";
        stack.className = "api-popups";
        stack.setAttribute("aria-live", "polite");
        document.body.append(stack);
    }
    const popup = document.createElement("div");
    popup.className = "api-popup" + (warn ? " api-popup-warn" : "") + (final ? " api-popup-final" : "");
    popup.setAttribute("role", "status");
    const icon = document.createElement("span");
    icon.className = "api-popup-icon";
    icon.textContent = warn ? "!" : "✓";
    const text = document.createElement("div");
    const title = document.createElement("strong");
    title.textContent = heading;
    const line = document.createElement("span");
    line.textContent = detail;
    text.append(title, line);
    if (actions.length) {
        const bar = document.createElement("span");
        bar.className = "api-popup-actions";
        actions.forEach(action => {
            const button = document.createElement("button");
            button.type = "button";
            button.textContent = action.label;
            button.addEventListener("click", action.run);
            bar.append(button);
        });
        text.append(bar);
    }
    const close = document.createElement("button");
    close.type = "button";
    close.className = "api-popup-close";
    close.setAttribute("aria-label", "Close");
    close.textContent = "×";
    const dismiss = () => { popup.classList.add("leaving"); setTimeout(() => popup.remove(), 250); };
    close.addEventListener("click", dismiss);
    popup.append(icon, text, close);
    stack.append(popup);
    // Trim old pop-ups, but never a final (centralized / summary) one.
    let extra = stack.children.length - 6;
    for (const old of [...stack.children]) {
        if (extra <= 0) break;
        if (old !== popup && !old.classList.contains("api-popup-final")) { old.remove(); extra -= 1; }
    }
    // The final pop-up of a download or update stays until you close it with ×.
    if (!final) setTimeout(dismiss, duration || 7000);
}


// One pop-up per error or warning the job reports, as it happens (errors stay 15 s).
function showJobAlert(alert) {
    const level = String(alert.level || "error");
    showPopupCard(alert.title || "Error", alert.message || "", level !== "info", false,
        level === "error" ? 15000 : 10000);
}

function setupUploadMode(page, container) {
    const isRbData = page === "rbdata";
    const isStock = !isRbData && page !== "purchase";
    const panel = container.querySelector(isRbData ? "#reportUpload > .panel" : "form");
    panel.querySelector(".upload-mode")?.remove();
    panel.querySelectorAll(".report-downloads, .stock-update").forEach(part => part.remove());  // Daily Stock keeps them in the form
    panel.insertAdjacentHTML("afterbegin", `
        <div class="upload-mode">
            <fieldset class="upload-mode-options">
                <legend>Upload method</legend>
                <label><input type="radio" name="upload-method-${page}" value="manual"> Manual Upload</label>
                <label><input type="radio" name="upload-method-${page}" value="playwright"> Playwright Upload</label>
            </fieldset>
            <section class="report-downloads" aria-label="Playwright downloads" hidden>
                <div class="panel-heading">
                    <h2>Fetch provider files</h2>
                    <p>${isStock ? "Stat runs MROBO first, then RealROBO." : "Upload the remaining files below."}</p>
                </div>
                ${isStock ? `
                    <div class="provider-actions stock-fetch-actions" role="group" aria-label="MROBO and RealROBO actions">
                        <button class="primary-button" type="button" data-stock-run="stat">Stat</button>
                        <button class="stock-see-summary" type="button" data-stock-see="stat" hidden>See live summary ↓</button>
                    </div>
                    <div class="stock-fetch" data-stock-fetch="stat" aria-live="off"></div>` : [["mrobo", "MROBO"], ["realrobo", "RealROBO"]].map(([source, name]) => `
                    <div class="provider-actions" role="group" aria-label="${name} actions">
                        <button class="secondary-button" type="button" data-download-source="${source}">${isRbData ? "Export" : "Stat"} ${name}</button>
                    </div>`).join("")}
                <p role="status" data-download-status hidden></p>
            </section>
        </div>`);
    const mode = panel.querySelector(".upload-mode");
    const downloads = mode.querySelector(".report-downloads");
    if (isStock) {  // under "2 Provider data", where the two files belong
        downloads.classList.add("stock-downloads");
        panel.querySelector("#stockMrobo").closest(".stock-step").querySelector("header").after(downloads);
        // Update Purchase comes first: under the page title, above "1 Report details".
        panel.querySelector(".stock-title").insertAdjacentHTML("afterend", `
            <section class="stock-step stock-downloads stock-update" aria-label="Update Purchase" hidden>
                <div class="panel-heading">
                    <h2>Update Purchase</h2>
                    <p>Runs MROBO first, then RealROBO.</p>
                </div>
                <div class="provider-actions stock-fetch-actions">
                    <button class="primary-button" type="button" data-stock-run="update">Update Purchase</button>
                    <button class="stock-see-summary" type="button" data-stock-see="update" hidden>See live summary ↓</button>
                </div>
                <div class="stock-fetch" data-stock-fetch="update" aria-live="off"></div>
                <p role="status" data-stock-update-status hidden></p>
            </section>`);
    }
    const status = downloads.querySelector("[data-download-status]");
    if (page === "purchase") {
        const purchaseDateLabel = panel.querySelector('label[for="purchaseDate"]');
        const purchaseDateInput = panel.querySelector("#purchaseDate");
        if (purchaseDateLabel && purchaseDateInput) {
            const purchaseDateField = document.createElement("div");
            purchaseDateField.className = "purchase-date-field";
            purchaseDateLabel.before(purchaseDateField);
            purchaseDateField.append(purchaseDateLabel, purchaseDateInput);
            mode.insertBefore(purchaseDateField, downloads);
        }

        mode.insertAdjacentHTML("beforeend", `
            <section class="purchase-report-exports panel" aria-label="Purchase Report downloads">
                <div class="panel-heading">
                    <h2>Download Purchase Reports</h2>
                    <p>RealROBO uses All Parties. MROBO exports and sorts the selected business date.</p>
                </div>
                <div class="provider-actions" role="group" aria-label="Purchase Report downloads">
                    <button class="secondary-button" type="button" data-purchase-report-export="realrobo">Purchase RealROBO</button>
                    <button class="secondary-button" type="button" data-purchase-report-export="mrobo">Purchase MROBO</button>
                </div>
                <p role="status" data-purchase-export-status hidden></p>
            </section>`);
        const exportStatus = mode.querySelector("[data-purchase-export-status]");
        mode.querySelectorAll('[data-purchase-report-export]:not(:disabled)').forEach(button => {
            button.addEventListener("click", async () => {
                if (workspaceRole() !== "employee") return;
                await runProviderAction("purchase", button, mode, exportStatus);
            });
        });
    }
    const fields = isRbData ? [] : [...panel.querySelectorAll('input[type="file"]')];
    for (const input of fields) {
        if (input.closest(".upload-file-field")) continue;
        const label = panel.querySelector(`label[for="${input.id}"]`);
        const field = document.createElement("div");
        field.className = "upload-file-field";
        label.before(field);
        field.append(label, input);
        const hint = document.createElement("p");
        hint.className = "upload-drop-hint";
        hint.textContent = "Drag and drop a file here or browse.";
        field.append(hint);
        field.addEventListener("dragover", event => {
            event.preventDefault();
            field.classList.add("drag-over");
        });
        field.addEventListener("dragleave", () => field.classList.remove("drag-over"));
        field.addEventListener("drop", event => {
            event.preventDefault();
            field.classList.remove("drag-over");
            const files = event.dataTransfer.files;
            const allowed = input.accept.split(",");
            if (files.length !== 1 || !allowed.some(ext => files[0].name.toLowerCase().endsWith(ext))) {
                hint.textContent = "Drop one file in an accepted format: " + allowed.join(", ");
                return;
            }
            input.files = files;
            input.dispatchEvent(new Event("change", { bubbles: true }));
        });
        input.addEventListener("change", () => {
            hint.textContent = "Drag and drop a file here or browse.";
        });
    }
    function applyMode(method) {
        const automated = method === "playwright";
        uploadModes.set(page, method);
        panel.classList.toggle("playwright-upload", automated);
        downloads.hidden = !automated;
        if (isStock) {
            panel.querySelector(".stock-update").hidden = !automated;
            stockFetchSummary.hidden = !automated;
        }
        for (const input of fields) {
            const provider = ["mrobo", "realrobo"].includes(input.name);
            input.closest(".upload-file-field").hidden = automated && provider;
            input.required = !input.hasAttribute("data-optional") && !(automated && provider);
        }
        if (isRbData) {
            const providers = ["mRobo", "realRobo"];
            for (const option of sourceType.options) {
                option.disabled = automated && providers.includes(option.value);
            }
            if (automated && providers.includes(sourceType.value)) sourceType.value = "API";
        }
    }
    mode.querySelectorAll('input[type="radio"]').forEach(input => {
        input.checked = input.value === (uploadModes.get(page) ?? "manual");
        input.addEventListener("change", () => applyMode(input.value));
    });
    panel.querySelectorAll("[data-stock-see]").forEach(link => {
        link.addEventListener("click", () => {
            Object.values(stockFetchTables[link.dataset.stockSee]).find(place => place.firstChild)
                ?.scrollIntoView({ behavior: "smooth", block: "start" });
        });
    });
    panel.querySelectorAll("[data-stock-run]").forEach(button => {
        button.addEventListener("click", () => runStockFetch(button.dataset.stockRun));
    });
    if (isStock) renderStockFetch();
    downloads.querySelectorAll("[data-download-source]").forEach(button => {
        button.addEventListener("click", async () => {
            if (workspaceRole() !== "employee") return;
            status.hidden = false;
            await runProviderAction(page === "rbdata" ? "export" : "stat", button, panel, status);
        });
    });
    applyMode(uploadModes.get(page) ?? "manual");
}

function getRbDataDateRange(panel) {
    const fromInput = panel.querySelector('input[name="date_from"]');
    const toInput = panel.querySelector('input[name="date_to"]');
    const fromDate = fromInput?.value ?? "";
    const toDate = toInput?.value ?? "";

    if (!fromDate || !toDate) {
        return { fromDate, toDate, error: "Choose both From and To dates." };
    }
    if (fromDate > toDate) {
        return { fromDate, toDate, error: "From date must be on or before To date." };
    }
    return { fromDate, toDate, error: "" };
}

const providerAccountResultsByPanel = new WeakMap();

const providerDownloadResultColumns = [
    { label: "Username", field: "account" },
    { label: "Status", field: "status" },
    { label: "Rows", field: "rows" },
    { label: "File", field: "filename" },
    { label: "Error / note", field: "error" }
];

const providerUpdateResultColumns = [
    { label: "Username", field: "account" },
    { label: "Status", field: "status" },
    { label: "Operators", field: "details" },
    { label: "Error", field: "error" }
];

function getProviderAccountResultsTarget(panel) {
    // Daily Stock: MROBO and RealROBO each have their own table, below Generate Report.
    if (panel === stockUpload && stockFetch.table) return stockFetch.table;
    // APIs page: show the live summary right under the API that is running, not at the
    // bottom of the long list where it can't be seen. (The Bulk view has its own summary.)
    if (panel.closest("#apisContent")) return panel;
    const providerPage = panel.closest(".provider-page");
    return providerPage?.querySelector(".provider-operations")
        || panel.closest(".provider-operations")
        || panel;
}

function clearProviderAccountResults(panel) {
    const resultsTarget = getProviderAccountResultsTarget(panel);
    providerAccountResultsByPanel.delete(resultsTarget);
    resultsTarget.querySelector("[data-provider-account-results]")?.remove();
}

// Live summary for a provider job (MROBO, RealROBO and single API runs), in the
// same style as the APIs bulk summary: counts, progress bar and a status pill per ID.
function providerAccountState(account) {
    const status = String(account.status || "").toUpperCase();
    if (account.error || /FAIL|ERROR|NOT|MISSING|UNSUPPORTED|INVALID/.test(status)) return "failed";
    if (["SUCCESS", "CLICKED", "SAVED", "COMPLETED", "DONE", "UPDATED", "DOWNLOADED", "NO PURCHASES"].includes(status)) return "saved";
    return status ? "running" : "waiting";
}

// "Attempted: Airtel: CLICKED; Vodafone: FAILED; Clicked: Airtel" -> one small chip per
// operator (green when clicked, red otherwise), instead of a long line of text.
function operatorChips(text) {
    const value = String(text || "");
    let pairs = [];
    const attempted = value.match(/^Attempted:\s*(.*?)(?:;\s*Clicked:.*)?$/i);
    const completed = value.match(/^Completed:\s*(.*)$/i);
    if (attempted) {
        pairs = attempted[1].split(";").map(part => part.split(":").map(t => t.trim())).filter(([name]) => name);
    } else if (completed) {
        if (/^none$/i.test(completed[1].trim())) return null;
        pairs = completed[1].split(",").map(name => [name.trim(), "CLICKED"]).filter(([name]) => name);
    }
    if (!pairs.length) return null;
    const wrap = document.createElement("span");
    wrap.className = "op-chips";
    pairs.forEach(([name, state = ""]) => {
        const ok = /CLICKED|DONE|SUCCESS|COMPLETED/i.test(state);
        const chip = document.createElement("span");
        chip.className = "op-chip" + (ok ? "" : " op-chip-bad");
        chip.textContent = (ok ? "✓ " : "✕ ") + name + (ok || !state ? "" : " · " + state.toLowerCase());
        chip.title = name + ": " + (state || "not clicked");
        wrap.append(chip);
    });
    return wrap;
}

function renderProviderAccountResults(
    panel,
    accounts,
    jobId = null,
    title = "Account results",
    columns = providerDownloadResultColumns,
    jobState = "running"
) {
    const resultsTarget = getProviderAccountResultsTarget(panel);
    const isWideResultsTarget = resultsTarget !== panel;
    let accountResults = providerAccountResultsByPanel.get(resultsTarget);
    if (!accountResults) {
        accountResults = new Map();
        providerAccountResultsByPanel.set(resultsTarget, accountResults);
    }

    if (jobId) {
        accounts.forEach((account, index) => {
            const key = jobId + ":" + (account.account || index);
            accountResults.set(key, account);
        });
    }

    let container = resultsTarget.querySelector("[data-provider-account-results]");
    if (!container) {
        container = document.createElement("section");
        container.className = "provider-account-results provider-live-summary";
        if (isWideResultsTarget) container.classList.add("provider-account-results-wide");
        container.dataset.providerAccountResults = "";
        container.setAttribute("aria-live", "polite");
        resultsTarget.append(container);
    }

    container.hidden = false;
    container.replaceChildren();
    const savedAccounts = [...accountResults.values()];
    const running = jobState === "running";
    const states = savedAccounts.map(providerAccountState);
    const good = states.filter(state => state === "saved").length;
    const bad = states.filter(state => state === "failed").length;
    container.dataset.running = String(running);

    const heading = document.createElement("div");
    heading.className = "apis-summary-head";
    const headingTitle = document.createElement("h3");
    headingTitle.textContent = title;
    const chip = document.createElement("span");
    chip.className = "provider-summary-chip";
    chip.dataset.state = running ? "running" : (bad ? "failed" : "saved");
    chip.textContent = running ? "Live summary" : "Finished";
    headingTitle.append(" ", chip);
    const actions = document.createElement("div");
    actions.className = "apis-summary-stats";
    actions.innerHTML = `<span><b>${good}</b> done</span><span><b>${bad}</b> failed</span>`
        + `<span><b>${savedAccounts.length}</b> ID${savedAccounts.length === 1 ? "" : "s"} reported</span>`;
    if (savedAccounts.length && !running) {
        const clearButton = document.createElement("button");
        clearButton.type = "button";
        clearButton.className = "secondary-button provider-account-results-clear";
        clearButton.textContent = "Clear results";
        clearButton.addEventListener("click", () => {
            clearProviderAccountResults(resultsTarget);  // this table, also when two are shown
            if (panel === stockUpload) renderStockFetch();
        });
        actions.append(clearButton);
    }
    heading.append(headingTitle, actions);

    // The total number of IDs is not known up front, so the bar moves while running
    // and fills when the job ends (amber when an ID failed).
    const bar = document.createElement("div");
    bar.className = "apis-progress provider-progress-bar";
    bar.dataset.state = running ? "running" : (bad ? "failed" : "saved");
    const fill = document.createElement("span");
    if (!running) fill.style.width = "100%";
    bar.append(fill);
    container.append(heading, bar);
    const info = jobId ? providerJobInfo.get(jobId) : null;
    if (running && jobId && info && !info.bulk) {  // Stop: ends this run; IDs already done stay saved
        const stopButton = document.createElement("button");
        stopButton.type = "button";
        stopButton.className = "provider-stop-button";
        stopButton.textContent = info.stopping ? "Stopping…" : "■ Stop";
        stopButton.disabled = Boolean(info.stopping);
        stopButton.addEventListener("click", async () => {
            if (!confirm(`Stop ${title}? IDs that are already done stay saved.`)) return;
            info.stopping = true;
            stopButton.disabled = true;
            stopButton.textContent = "Stopping…";
            try {
                const response = await fetch(info.stopUrl || ("/api/providers/downloads/jobs/" + encodeURIComponent(jobId) + "/stop"),
                    { method: "POST", cache: "no-store" });
                if (!response.ok) throw new Error("Could not stop the run.");
            } catch (error) {
                info.stopping = false;
                stopButton.disabled = false;
                stopButton.textContent = "■ Stop";
                showJobAlert({ level: "error", title: "Could not stop", message: error.message });
            }
        });
        actions.prepend(stopButton);
    }
    const jobTimes = providerJobTimes.get(jobId) || accountsSpan(savedAccounts);
    if (running && info) {
        const left = providerTimeLeft(info, good + bad, jobTimes.started);
        if (left) {
            const eta = document.createElement("p");
            eta.className = "provider-eta";
            eta.textContent = left;
            container.append(eta);
        }
    }
    const timesLine = liveTimesLine(jobTimes.started, jobTimes.finished, running);
    if (timesLine) container.append(timesLine);

    if (!savedAccounts.length) {
        const waiting = document.createElement("p");
        waiting.className = "provider-account-results-empty";
        waiting.textContent = running
            ? "Starting… each ID appears here as soon as it finishes."
            : "No ID results were reported.";
        container.append(waiting);
        return;
    }

    const statusText = { waiting: "Waiting", running: "Working", saved: "Done", failed: "Failed" };
    if (savedAccounts.some(account => account.started_at)) {
        columns = [...columns, { label: "Start", field: "started_at", time: true }, { label: "End", field: "finished_at", time: true }];
    }
    const tableWrap = document.createElement("div");
    tableWrap.className = "provider-account-results-table-wrap";
    const table = document.createElement("table");
    table.className = "apis-summary-table provider-summary-table";
    table.dataset.columnCount = String(columns.length + 1);
    const header = document.createElement("thead");
    const headerRow = document.createElement("tr");
    ["#", ...columns.map(column => column.label)].forEach(label => {
        const cell = document.createElement("th");
        cell.scope = "col";
        cell.textContent = label === "Username" ? "ID" : label;
        headerRow.append(cell);
    });
    header.append(headerRow);
    const body = document.createElement("tbody");
    savedAccounts.forEach((account, index) => {
        const row = document.createElement("tr");
        row.dataset.state = states[index];
        const number = document.createElement("td");
        number.textContent = String(index + 1);
        row.append(number);
        for (const column of columns) {
            const cell = document.createElement("td");
            const value = account[column.field];
            if (column.field === "status") {
                const pill = document.createElement("span");
                pill.className = "apis-pill";
                pill.dataset.state = states[index];
                // An ID that simply had no purchases that day is not an error.
                const noPurchases = String(account.status || "").toUpperCase() === "NO PURCHASES";
                pill.textContent = noPurchases ? "No purchases" : statusText[states[index]];
                cell.append(pill);
            } else if (column.field === "error" && !value && account.details
                && !columns.some(other => other.field === "details")) {
                cell.textContent = String(account.details);
            } else if (column.field === "details" && operatorChips(value)) {
                cell.append(operatorChips(value));
            } else if (column.field === "rows" && value !== undefined && value !== null && value !== "") {
                cell.textContent = Number(value).toLocaleString("en-IN");
            } else if (column.time) {
                cell.className = "live-time-cell";
                cell.textContent = liveTime(value) || "–";
            } else {
                cell.textContent = value === undefined || value === null || value === "" ? "–" : String(value);
            }
            row.append(cell);
        }
        body.append(row);
    });
    table.append(header, body);
    tableWrap.append(table);
    container.append(tableWrap);
}

async function saveProviderPurchaseSummary(label, accounts) {
    const csvCell = value => {
        let text = String(value ?? "");
        if (/^[\s]*[=+\-@]/.test(text)) text = "'" + text;
        return '"' + text.replaceAll('"', '""') + '"';
    };
    const rows = [
        providerUpdateResultColumns.map(column => column.label),
        ...accounts.map(account =>
            providerUpdateResultColumns.map(column => account[column.field] ?? "")
        )
    ];
    const contents = rows.map(row => row.map(csvCell).join(",")).join("\r\n");
    const timestamp = new Date().toISOString().replace(/[:.]/g, "-");
    const name = label + " Purchase Update Summary " + timestamp + ".csv";
    try {
        await saveReports([new File([contents], name, { type: "text/csv" })], "Provider Purchase Update");
    } catch (error) {
        throw new Error(
            "The purchase update finished, but its summary could not be saved to Generated Reports: "
            + error.message
        );
    }
    return name;
}

// The bot's own last log line -> a short, plain status line.
// MROBO / RealROBO bots print their own lines (one ID after another, then one combined file).
const ROBO_STEP_RULES = [
    [/RETRY/i, "Trying the failed IDs once more…"],
    [/^PROCESSING:|^ACCOUNT\b/i, "Starting this ID…"],
    [/Opening M-Robotics|Opening RealRobo|Logging in|Username and password entered|Login submitted|PIN screen|PIN digits|Configuring location|location accepted|location permission/i, "Signing in…"],
    [/Login completed|Opening Reports|Opening Stats|Stats page|Statistics page/i, "Signed in. Opening the report…"],
    [/Selecting .*date|Selected requested date|Verifying selected|Requested date verified|export date confirmed|Selected date range|Setting the date/i, "Choosing the date…"],
    [/Looking for Export|Exporting|Export has|Clicking Export/i, "Downloading the file from the portal…"],
    [/Update Purchase menu|Clicking Update Purchase|Clicking .*\.\.\.$|Clicked /i, "Clicking Update Purchase…"],
    [/REPORT DOWNLOADED|Saved file:|downloaded All purchase|^SUCCESS:|rows in r/i, "Downloaded. Moving to the next ID…"],
    [/Resetting .*session|session reset|cookie cleanup|storage cleanup/i, "Signing out before the next ID…"],
    [/CONSOLIDAT|CENTRALIZ|Centralized|^Reading|ACCOUNT-WISE|Numeric text|Verification/i, "Building the combined file…"],
];

function friendlyStep(line, provider = "") {
    const text = String(line || "").trim();
    if (!text) return "";
    if (provider === "mrobo" || provider === "realrobo") {
        for (const [pattern, friendly] of ROBO_STEP_RULES) if (pattern.test(text)) return friendly;
        return text.length > 110 ? text.slice(0, 107) + "…" : text;
    }
    const rules = [
        [/Gmail opened for the OTP|reading it from Gmail/i, "Waiting for the login OTP email (up to 90 seconds)…"],
        [/asked for a login OTP/i, "The portal asked for an OTP…"],
        [/is open in Excel/i, "The day's file is open in Excel: close it so the sheet can be saved"],
        [/Signed in to|Login completed|Already signed in/i, "Signed in. Opening the report…"],
        [/Logging in|Login submitted|Browser location set|Configuring location/i, "Signing in…"],
        [/clicking Search|searches slowly|Opening Reports|report opened/i, "Searching the report…"],
        [/Clicking Export|waiting up to .* send the file|Export button/i, "Downloading the file from the portal…"],
        [/rows downloaded|Portal file saved|downloaded .* for/i, "Downloaded. Saving into the day's workbook (can take 1–3 minutes)…"],
        [/waiting sheet|Saved to sheet|rows on sheet/i, "Saved on its sheet. Finishing…"],
        [/CENTRALIZ|Dates changed from text/i, "Building the combined file…"],
        [/RETRY/i, "Trying the failed IDs once more…"],
    ];
    for (const [pattern, friendly] of rules) if (pattern.test(text)) return friendly;
    return text.length > 110 ? text.slice(0, 107) + "…" : text;
}


// "ID 3 of 12 · Mr Sahil: Signing in…" (the ID is left out once the bot is past the IDs).
function liveStepText(job, provider) {
    const step = friendlyStep(job.step || "", provider);
    if (!step) return "";
    const who = job.step_account || "";
    return who && !/combined file|failed IDs/i.test(step) ? who + ": " + step : step;
}


async function runProviderDownloadJob(provider, operation, payload, panel, status, clearPrevious = true) {
    const providerName = (payload.account && (operation === "transactions" || operation === "ocpm") && panel.querySelector("h2")?.textContent) || { realrobo: "RealROBO", mrobo: "MROBO", kohinoor: "MU Airtel Kohinoor Kalyani", a2z: "NE Airtel A2Z SB Multi", instant: "PB Airtel Instant Ridhi", rr: "PB Airtel RRR", nexora: "Roam Airtel Nexora Livelong Digital New", rpee: "Rechargepee (AXOM_922 / Zaman Telecom)", allbills: "Allbill", newbansal: "Roam All Bansal", digitalbiz: "Roam All Digitalbiz Teknova Services", kai: "Roam All KAI", marvalpay: "Marval Nixo New", mrecharge: "Roam All Mrecharge Manchanda", o2pay: "Roam All O2pay", rdp: "Roam All RDP Pakhi New", rex: "Roam All Rech I / II / III Erech", rpay: "ROAM All Rechargepay Swamiraj", yepe: "Roam All Ye-Pe New", allinone: "Roam Jio AOP SR Comm New", ambika: "Roam VI Ambika", friends: "Roam VI Friends MJ", brother: "UPE Airtel Brothers SP CO", goyalpay: "UPE Airtel Goyal Multi", sanjogpay: "SanjogPay", ytcpay: "UPW Airtel YTC Shri Ram", jri: "Roam All JRI", prorecharge: "Roam All ProRecharge" }[provider] || provider;
    const reportName = {
        stat: "Statistics Report",
        purchase: "Purchase Report",
        export: "Export Report",
        transactions: "Transaction History",
        ocpm: "Balance (opening / purchase / margin / closing)"
    }[operation] || "Provider Report";
    const resultTitle = providerName + " " + reportName;
    if (clearPrevious) clearProviderAccountResults(panel);
    renderProviderAccountResults(panel, [], null, resultTitle);
    const startHeaders = { "Content-Type": "application/x-www-form-urlencoded" };
    if (operation === "transactions" || operation === "ocpm") startHeaders["X-APIs-Password"] = apisAccessPassword;
    let startResponse;
    for (let attempt = 0; ; attempt++) {
        startResponse = await fetch("/api/providers/downloads/" + provider + "/" + operation, {
            method: "POST",
            headers: startHeaders,
            body: new URLSearchParams(payload),
            cache: "no-store"
        });
        // Right after a Skip the stopped bot may need a moment to close: try again briefly.
        if (startResponse.status !== 409 || !panel.dataset.afterSkip || attempt >= 20) break;
        await new Promise(resolve => setTimeout(resolve, 1000));
    }
    const started = await startResponse.json().catch(() => ({}));
    if (!startResponse.ok) {
        throw new Error(typeof started.detail === "string" ? started.detail : "Could not start the " + operation + " download.");
    }
    if (!started.job_id) throw new Error("The server did not return a download job ID.");
    if (started.chrome_note) showPopupCard("Bot Chrome", started.chrome_note, true);
    panel.dataset.jobId = started.job_id;  // the APIs bulk summary's Skip button stops this job

    const jobUrl = "/api/providers/downloads/jobs/" + encodeURIComponent(started.job_id);
    let alertsShown = 0;
    let reportPath = "";  // full path of the saved report (Open file / Open folder)
    while (true) {
        await new Promise(resolve => setTimeout(resolve, 900));
        if (panel.dataset.skipNow) {  // Skip pressed and the hub stopped this API's bot: move on now
            const skipped = new Error(panel.dataset.skipNow);
            skipped.skipped = true;
            throw skipped;
        }
        const response = await fetch(jobUrl, { cache: "no-store" });
        const job = await response.json().catch(() => ({}));
        noteJobTimes(job);
        const info = providerJobInfo.get(started.job_id) || { bulk: Boolean(payload.defer_save) };
        info.expected = job.expected || 0;
        info.expected_ids = job.expected_ids || 0;
        providerJobInfo.set(started.job_id, info);
        if (!response.ok) {
            throw new Error(typeof job.detail === "string" ? job.detail : "Could not read live account results.");
        }
        renderProviderAccountResults(
            panel,
            Array.isArray(job.accounts) ? job.accounts : [],
            started.job_id,
            resultTitle,
            providerDownloadResultColumns,
            job.status
        );
        // Live rows for the APIs page bulk summary table.
        panel.dispatchEvent(new CustomEvent("api-live", { detail: Array.isArray(job.accounts) ? job.accounts : [] }));
        // The bot's latest step (e.g. "Signing in…", "Saving to API 24-12-2026.xlsx"), so a
        // long step never looks frozen.
        const step = liveStepText(job, provider);
        panel.dispatchEvent(new CustomEvent("api-step", { detail: step }));
        if (step) status.hidden = false;
        status.textContent = step ? "Now: " + step
            : (panel.closest(".provider-page") ? "Starting…" : resultTitle + " in progress. "
                + (job.completed_accounts || 0) + " account result(s) received.");
        const alerts = Array.isArray(job.alerts) ? job.alerts : [];
        alerts.slice(alertsShown).forEach(showJobAlert);
        alertsShown = Math.max(alertsShown, alerts.length);
        if (job.status === "failed") {
            const detail = job.detail || "The provider download failed.";
            // A failure the script did not report itself still gets its own pop-up.
            if (!alerts.some(alert => alert.level === "error")) {
                showJobAlert({ level: "error", title: providerName + " · failed", message: detail });
            }
            throw new Error(detail);
        }
        if (job.status === "completed") { reportPath = job.report_file || ""; break; }
        if (job.status === "skipped") {
            const skipped = new Error(job.detail || "Skipped.");
            skipped.skipped = true;
            throw skipped;
        }
        if (job.status === "stopped") {  // Stop button
            showJobAlert({ level: "warning", title: providerName + " · stopped", message: job.detail || "Stopped." });
            const stopped = new Error(job.detail || "Stopped.");
            stopped.stopped = true;
            throw stopped;
        }
        if (job.status !== "running") {
            throw new Error("The provider download returned an unknown job status.");
        }
    }

    const fileResponse = await fetch(jobUrl + "/file", { cache: "no-store" });
    if (payload.defer_save && fileResponse.ok
        && (fileResponse.headers.get("Content-Type") || "").includes("json")) {
        // Bulk run: the sheet waits and the day's workbook is written once at the end.
        const result = await fileResponse.json().catch(() => ({}));
        if (result.deferred) return { deferred: true, name: "", detail: result.detail || "" };
    }
    if (!fileResponse.ok) {
        const result = await fileResponse.json().catch(() => ({}));
        throw new Error(typeof result.detail === "string" ? result.detail : "The completed workbook could not be downloaded.");
    }
    const blob = await fileResponse.blob();
    const disposition = fileResponse.headers.get("Content-Disposition") || "";
    const filenameMatch = disposition.match(/filename\*?=(?:UTF-8''|")?([^";]+)/i);
    const filename = filenameMatch
        ? decodeURIComponent(filenameMatch[1].replace(/"/g, ""))
        : provider + "_" + operation + ".xlsx";
    const saved = new File([blob], filename, {
        type: blob.type || "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });
    saved.reportPath = reportPath;
    return saved;
}

async function downloadPurchaseReport(button, mode, status) {
    const provider = button.dataset.purchaseReportExport;
    const label = provider === "realrobo" ? "RealROBO" : "MROBO";
    const selectedDate = mode.querySelector("#purchaseDate, input[name=business_date]")?.value || "";
    if (!selectedDate) {
        status.hidden = false;
        status.textContent = "Choose the Business date before downloading the Purchase Report.";
        return;
    }
    const fromDate = selectedDate;
    const toDate = selectedDate;
    if (location.protocol !== "http:" || location.port !== "8770"
        || !["127.0.0.1", "localhost"].includes(location.hostname)) {
        status.hidden = false;
        status.textContent = "Open the RupeeBiz Hub from its local server on port 8770 first.";
        return;
    }
    const buttons = [...mode.querySelectorAll('[data-purchase-report-export]:not(:disabled)')];
    buttons.forEach(item => item.disabled = true);
    status.hidden = false;
    status.textContent = "";
    const watch = watchJobAccounts(mode, label + " Purchase Report");
    try {
        const file = await runProviderDownloadJob(
            provider,
            "purchase",
            { date_from: fromDate, date_to: toDate },
            mode,
            status
        );
        downloadReport({ name: file.name, blob: file });
        status.textContent = "";  // no success line: the results table shows each account
        addAudit("Purchase Report Download", label + " · " + formatIsoDateForDisplay(fromDate));
        watch.flush();
        showCentralizedPopup(label + " Purchase Report", watch.accounts, file.name, file.reportPath);
    } catch (error) {
        status.textContent = error.message;
    } finally {
        watch.stop();
        watch.flush();  // run ended early: still show its failed IDs
        buttons.forEach(item => item.disabled = false);
    }
}


async function runProviderPurchaseUpdate(button, panel, status) {
    const provider = button.dataset.purchaseUpdate;
    const label = provider === "mrobo" ? "MROBO" : "RealROBO";
    if (location.protocol !== "http:" || location.port !== "8770"
        || !["127.0.0.1", "localhost"].includes(location.hostname)) {
        status.textContent = "Open the RupeeBiz Hub from its local server on port 8770 first.";
        return;
    }

    const actionButtons = [...panel.querySelectorAll(".provider-actions button")];
    actionButtons.forEach(item => item.disabled = true);
    const resultTitle = label + " Purchase Update";
    clearProviderAccountResults(panel);
    renderProviderAccountResults(
        panel,
        [],
        null,
        resultTitle,
        providerUpdateResultColumns
    );
    status.textContent = "";
    const watch = watchJobAccounts(panel, label + " Purchase Update");
    watch.stop();  // fed from the polling below, not from live events
    const result = { ok: false, error: "", stopped: false, failedIds: 0 };
    try {
        const startResponse = await fetch("/api/providers/purchase-update/" + provider, {
            method: "POST",
            cache: "no-store"
        });
        const started = await startResponse.json().catch(() => ({}));
        if (!startResponse.ok) {
            throw new Error(typeof started.detail === "string" ? started.detail : label + " purchase update could not start.");
        }

        const jobId = started.job_id;
        if (!jobId) throw new Error("The server did not return a purchase update job ID.");
        if (started.chrome_note) showPopupCard("Bot Chrome", started.chrome_note, true);
        const info = { stopUrl: "/api/providers/purchase-update/jobs/" + encodeURIComponent(jobId) + "/stop" };
        providerJobInfo.set(jobId, info);

        while (true) {
            await new Promise(resolve => setTimeout(resolve, 1500));
            const pollResponse = await fetch("/api/providers/purchase-update/jobs/" + encodeURIComponent(jobId), {
                cache: "no-store"
            });
            const job = await pollResponse.json().catch(() => ({}));
            noteJobTimes(job);
            info.expected = job.expected || 0;
            info.expected_ids = job.expected_ids || 0;
            if (!pollResponse.ok) {
                throw new Error(typeof job.detail === "string" ? job.detail : "Could not read the purchase update status.");
            }
            renderProviderAccountResults(
                panel,
                Array.isArray(job.accounts) ? job.accounts : [],
                jobId,
                resultTitle,
                providerUpdateResultColumns,
                job.status
            );
            watch.update(Array.isArray(job.accounts) ? job.accounts : []);
            if (job.status === "running") {
                // The bot's current ID and step, so a long run never looks frozen.
                const step = liveStepText(job, provider);
                status.hidden = !step;
                status.textContent = step ? "Now: " + step : "";
                continue;
            }
            // No status line and no summary file: the results table above is the only output.
            if (job.status === "completed") {
                status.textContent = "";
                addAudit("Provider Purchase Update", label + " · finished");
                result.ok = true;
                result.failedIds = watch.accounts.filter(account => providerAccountState(account) === "failed").length;
                watch.flush();
                showCentralizedPopup(label + " Purchase Update", Array.isArray(job.accounts) ? job.accounts : []);
                break;
            }
            if (job.status === "stopped") {  // Stop button
                showJobAlert({ level: "warning", title: label + " Purchase Update · stopped", message: job.detail || "Stopped." });
                status.textContent = job.detail || "Stopped.";
                Object.assign(result, { error: status.textContent, stopped: true });
                break;
            }
            throw new Error(job.detail || (label + " purchase updater failed."));
        }
    } catch (error) {
        status.textContent = error.message;
        result.error = error.message;
    } finally {
        watch.flush();
        actionButtons.forEach(item => item.disabled = false);
    }
    return result;
}

async function exportProviderStatistics(button, page, panel, status, standalone = false) {
    const provider = button.dataset.downloadSource;
    const label = provider === "mrobo" ? "MROBO" : "RealROBO";
    const isDataExport = page === "rbdata";
    if (location.protocol !== "http:" || location.port !== "8770"
        || !["127.0.0.1", "localhost"].includes(location.hostname)) {
        status.textContent = "Open the RupeeBiz Hub from its local server on port 8770 first.";
        return;
    }

    let requestStart;
    let requestEnd;
    if (page === "rbdata" && !standalone) {
        const range = getRbDataDateRange(panel);
        if (range.error) {
            status.textContent = range.error;
            panel.querySelector(!range.fromDate ? 'input[name="date_from"]' : 'input[name="date_to"]')?.focus();
            return;
        }
        requestStart = range.fromDate;
        requestEnd = range.toDate;
    } else {
        const dateInput = panel.querySelector('input[name="business_date"]');
        requestStart = dateInput?.value ?? "";
        requestEnd = requestStart;
        if (!requestStart) {
            status.textContent = "Choose the Business date before fetching the provider report.";
            dateInput?.focus();
            return;
        }
    }

    const statButtons = [...panel.querySelectorAll('.provider-actions [data-download-source]:not([data-operator])')];
    statButtons.forEach(item => item.disabled = true);
    const totalDates = Math.floor(
        (Date.parse(requestEnd + "T00:00:00Z") - Date.parse(requestStart + "T00:00:00Z")) / 86400000
    ) + 1;
    let fetchedCount = 0;
    let currentDate = requestStart;
    const watch = watchJobAccounts(panel, label + " " + (isDataExport ? "Export" : "Statistics"));
    const result = { ok: false, error: "", stopped: false, failedIds: 0, rows: 0, file: null };
    try {
        while (true) {
            status.textContent = standalone ? "" : "Starting " + (isDataExport ? "Export Report" : "Statistics") + " for "
                + label + " (" + (fetchedCount + 1) + "/" + totalDates + ") on "
                + formatIsoDateForDisplay(currentDate) + ".";
            const file = await runProviderDownloadJob(
                provider,
                isDataExport ? "export" : "stat",
                { business_date: currentDate },
                panel,
                status,
                fetchedCount === 0
            );

            if (standalone) {
                // Provider workspace downloads do not modify report upload drafts.
            } else if (page === "rbdata") {
                sourceType.value = provider === "mrobo" ? "mRobo" : "realRobo";
                addFiles([file]);
            } else {
                const input = panel.querySelector(`input[type="file"][name="${provider}"]`);
                if (!input) throw new Error("Could not find the " + label + " upload field on this report page.");
                const transfer = new DataTransfer();
                transfer.items.add(file);
                input.files = transfer.files;
                input.dispatchEvent(new Event("change", { bubbles: true }));
            }

            result.file = file;
            result.rows = watch.accounts.reduce((sum, account) => sum + (Number(account.rows) || 0), 0);
            result.failedIds = watch.accounts.filter(account => providerAccountState(account) === "failed").length;
            downloadReport({ name: file.name, blob: file });
            addAudit(isDataExport ? "Provider export fetched" : "Provider Statistics fetched", label + " · " + file.name);
            watch.flush();
            showCentralizedPopup(`${label} ${isDataExport ? "Export" : "Statistics"} ${formatIsoDateForDisplay(currentDate)}`,
                watch.accounts, file.name, file.reportPath);
            watch.seen.clear();  // the next date's accounts pop up again
            fetchedCount += 1;
            if (currentDate === requestEnd) break;
            currentDate = new Date(Date.parse(currentDate + "T00:00:00Z") + 86400000).toISOString().slice(0, 10);
        }

        status.textContent = standalone ? "" : page === "rbdata"
            ? label + " Export Report files from " + formatIsoDateForDisplay(requestStart) + " through " + formatIsoDateForDisplay(requestEnd) + " fetched and attached (" + fetchedCount + " files)."
            : label + " Statistics report for " + formatIsoDateForDisplay(requestStart) + " fetched, downloaded, and attached.";
        result.ok = true;
    } catch (error) {
        Object.assign(result, { error: error.message, stopped: Boolean(error.stopped) });
        status.textContent = page === "rbdata" && fetchedCount
            ? "Fetched " + fetchedCount + " of " + totalDates + " reports before stopping. " + error.message
            : error.message;
    } finally {
        watch.stop();
        watch.flush();  // run ended early: still show its failed IDs
        statButtons.forEach(item => item.disabled = false);
    }
    return result;
}

/* ---------- DAILY STOCK: one Update Purchase button (top) and one Stat button (step 2) ---------- */
// Each button runs MROBO first, then RealROBO. A failed part can be tried again on its own.
const stockFetchProviders = [["mrobo", "MROBO"], ["realrobo", "RealROBO"]];
const stockFetch = { running: false, parts: { update: {}, stat: {} }, files: {}, note: "", table: null };
// One live summary place per button and provider. Kept outside the page's HTML, so a run that is
// going on stays visible when the page is opened again.
const stockFetchTables = Object.fromEntries(["update", "stat"].map(operation =>
    [operation, Object.fromEntries(stockFetchProviders.map(([provider]) => {
        const place = document.createElement("div");
        place.className = "stock-fetch-table";
        place.dataset.stockTable = provider;
        return [provider, place];
    }))]));

// All live summaries sit below Generate Report; the button used last comes first.
const stockFetchSummary = document.createElement("div");
stockFetchSummary.className = "stock-fetch-summary";
function orderStockFetchTables(first) {
    for (const operation of [first, first === "stat" ? "update" : "stat"]) {
        stockFetchSummary.append(...Object.values(stockFetchTables[operation]));
    }
}
orderStockFetchTables("update");

function stockFetchTime(ms) {
    const seconds = Math.max(0, Math.floor(ms / 1000));
    return Math.floor(seconds / 60) + ":" + String(seconds % 60).padStart(2, "0");
}

// The file this page fetched is still the one attached (not one chosen by hand since).
function stockFetchedFile(provider) {
    const fetched = stockFetch.files[provider];
    const attached = stockUpload.elements[provider]?.files[0];
    return fetched && attached && attached.name === fetched.name && attached.size === fetched.size ? attached : null;
}

function clearStockFetched(providers = stockFetchProviders.map(([provider]) => provider)) {
    let cleared = false;
    for (const provider of providers) {
        if (stockFetchedFile(provider)) {
            stockUpload.elements[provider].value = "";
            cleared = true;
        }
        delete stockFetch.files[provider];
        delete stockFetch.parts.stat[provider];
        clearProviderAccountResults(stockFetchTables.stat[provider]);
    }
    return cleared;
}

function renderStockFetch() {
    const boxes = stockUpload.querySelectorAll("[data-stock-fetch]");
    if (!boxes.length) return;
    if (stockFetchSummary.parentElement !== stockUpload) stockUpload.append(stockFetchSummary);
    stockFetchSummary.hidden = !stockUpload.classList.contains("playwright-upload");
    stockUpload.querySelectorAll("[data-stock-run]").forEach(button => button.disabled = stockFetch.running);
    document.getElementById("stockDate").disabled = stockFetch.running;
    for (const box of boxes) renderStockFetchPart(box, box.dataset.stockFetch);
}

function renderStockFetchPart(box, operation) {
    stockUpload.querySelector(`[data-stock-see="${operation}"]`).hidden =
        !Object.values(stockFetchTables[operation]).some(place => place.firstChild);
    box.replaceChildren();
    if (operation === "stat" && stockFetch.note) {
        const note = document.createElement("p");
        note.className = "stock-fetch-note";
        note.textContent = stockFetch.note;
        box.append(note);
    }
    const parts = stockFetch.parts[operation];
    if (Object.keys(parts).length) {
        const list = document.createElement("ul");
        list.className = "stock-progress-steps stock-fetch-list";
        for (const [provider, label] of stockFetchProviders) {
            const part = parts[provider] || { state: "waiting" };
            const item = document.createElement("li");
            item.className = { running: "is-active", done: "is-done", failed: "is-failed" }[part.state] || "";
            const text = document.createElement("span");
            text.textContent = label + " · " + (part.state === "running"
                ? "running " + stockFetchTime(Date.now() - part.startedAt)
                : part.text || "waiting");
            item.append(text);
            if (part.state === "failed") {
                const retry = document.createElement("button");
                retry.type = "button";
                retry.className = "secondary-button stock-fetch-retry";
                retry.textContent = "Retry " + label;
                retry.disabled = stockFetch.running;
                retry.addEventListener("click", () => runStockFetch(operation, [provider]));
                item.append(retry);
            }
            list.append(item);
        }
        box.append(list);
    }
}

async function runStockFetch(operation, only = null) {
    if (workspaceRole() !== "employee" || stockFetch.running) return;
    const status = stockUpload.querySelector(operation === "stat" ? "[data-download-status]" : "[data-stock-update-status]");
    status.hidden = false;
    status.textContent = "";
    if (operation === "stat" && !document.getElementById("stockDate").value) {
        status.textContent = "Choose the Business date before clicking Stat.";
        document.getElementById("stockDate").focus();
        return;
    }
    const providers = stockFetchProviders.filter(([provider]) => !only || only.includes(provider));
    stockFetch.running = true;
    stockFetch.note = "";
    if (operation === "stat") clearStockFetched(providers.map(([provider]) => provider));
    for (const [provider] of providers) {
        stockFetch.parts[operation][provider] = { state: "waiting" };
        clearProviderAccountResults(stockFetchTables[operation][provider]);
    }
    if (!only) orderStockFetchTables(operation);
    const timer = setInterval(renderStockFetch, 1000);
    try {
        let stopped = false;
        for (const [provider] of providers) {
            const part = stockFetch.parts[operation][provider];
            if (stopped) {
                Object.assign(part, { state: "failed", text: "not started, because the run was stopped" });
                continue;
            }
            Object.assign(part, { state: "running", startedAt: Date.now() });
            stockFetch.table = stockFetchTables[operation][provider];
            renderStockFetch();
            let result;
            try {
                // Same jobs as the single buttons, one after the other.
                result = operation === "stat"
                    ? await exportProviderStatistics({ dataset: { downloadSource: provider } }, "stock", stockUpload, status)
                    : await runProviderPurchaseUpdate({ dataset: { purchaseUpdate: provider } }, stockUpload, status);
            } catch (error) {
                result = { ok: false, error: error.message };
            }
            const took = stockFetchTime(Date.now() - part.startedAt);
            if (result?.ok) {
                const at = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
                const failedIds = result.failedIds ? " · " + result.failedIds + " ID(s) failed, see its table below Generate Report" : "";
                if (operation === "stat") stockFetch.files[provider] = result.file;
                Object.assign(part, { state: "done", text: (operation === "stat"
                    ? result.file.name + (result.rows ? " · " + result.rows.toLocaleString("en-IN") + " rows" : "") + " · fetched at " + at
                    : "done at " + at) + " (" + took + ")" + failedIds });
            } else {
                stopped = Boolean(result?.stopped);
                // It never started: no empty table that still says "Live summary".
                if (stockFetch.table.querySelector(".provider-account-results-empty")) {
                    clearProviderAccountResults(stockFetch.table);
                }
                Object.assign(part, { state: "failed",
                    text: "failed: " + (result?.error || status.textContent || "no details were returned") });
            }
        }
    } finally {
        clearInterval(timer);
        stockFetch.running = false;
        stockFetch.table = null;
        status.textContent = operation === "stat" && stockFetchProviders.every(([provider]) => stockFetchedFile(provider))
            ? "MROBO and RealROBO are attached. Add the bank statement, then click Generate Report." : "";
        status.hidden = !status.textContent;
        renderStockFetch();
    }
}

// Update Purchase and Stat go by the Business date only, never by the report cutoff.
// Files fetched for one date must not go into another date's report.
document.getElementById("stockDate")?.addEventListener("change", () => {
    if (clearStockFetched()) {
        stockFetch.note = "The Business date changed, so the fetched MROBO and RealROBO files were removed. Click Stat again.";
        const status = stockUpload.querySelector("[data-download-status]");
        if (status) { status.textContent = ""; status.hidden = true; }
    }
    renderStockFetch();
});

function needsProviderFiles(form) {
    if (form === stockUpload && stockFetch.running) {
        showToast("Wait for the MROBO / RealROBO run to finish, then click Generate Report.");
        return true;
    }
    if (!form.classList.contains("playwright-upload")) return false;
    if (["mrobo", "realrobo"].every(name => form.elements[name].files.length)) return false;
    const status = form.querySelector("[data-download-status]");
    status.hidden = false;
    status.textContent = form === stockUpload
        ? "Click Stat to fetch and attach MROBO and RealROBO before generating the report."
        : "Click Stat MROBO and Stat RealROBO to fetch and attach both provider reports before generating the report.";
    return true;
}


/* ---------- THEME ---------- */

const themeNames = {light:"Classic Light",dark:"Classic Dark",genz:"Bold Gen Z",cyberpunk:"Cyberpunk",liquid:"Liquid Gloss",gold:"Midnight Gold",pastel:"Pastel Studio"};
function closeThemes() {
    themeButtons.forEach(p => {p.querySelector('.theme-gallery').hidden=true; p.querySelector('.theme-more').setAttribute('aria-expanded','false');});
}
function updateTheme(theme) {
    if (!Object.hasOwn(themeNames,theme)) theme='dark';
    document.body.classList.remove(...Object.keys(themeNames));
    document.body.classList.add(theme);
    themeButtons.forEach(p => {
        p.querySelector('.theme-switch').dataset.current=theme;
        p.querySelector('.theme-more').classList.toggle('custom-active', !['light','dark'].includes(theme));
        p.querySelectorAll('[data-pick-theme]').forEach(b=>b.setAttribute('aria-pressed',String(b.dataset.pickTheme===theme)));
    });
}
let savedTheme='dark';
try { savedTheme=localStorage.getItem('rupeebiz-theme') || 'dark'; } catch {}
updateTheme(savedTheme);
themeButtons.forEach(p=>{
    const arrow=p.querySelector('.theme-more'), gallery=p.querySelector('.theme-gallery');
    arrow.addEventListener('click',()=>{const open=gallery.hidden;closeThemes();gallery.hidden=!open;arrow.setAttribute('aria-expanded',String(open));});
    p.querySelectorAll('[data-pick-theme]').forEach(b=>b.addEventListener('click',()=>{
        const theme=b.dataset.pickTheme;updateTheme(theme);closeThemes();
        try {localStorage.setItem('rupeebiz-theme',theme);} catch {}
        addAudit('Theme Changed',themeNames[theme]);
        if(b.classList.contains('theme-tile')) arrow.focus();
    }));
});
document.addEventListener('click',e=>{if(!e.target.closest('.theme-picker'))closeThemes();});
document.addEventListener('keydown',e=>{if(e.key==='Escape'){const p=[...themeButtons].find(p=>!p.querySelector('.theme-gallery').hidden);closeThemes();p?.querySelector('.theme-more').focus();}});
window.addEventListener('hashchange',closeThemes);

/* ---------- MOBILE SIDEBAR ---------- */

menuToggle.addEventListener("click", () => {

    sidebar.classList.toggle("open");

});


/* ---------- NOTIFICATIONS ---------- */

document.getElementById("notificationBtn").addEventListener("click", () => {

    showToast("You have 8 demo exceptions and 3 demo approvals.");

});


/* ---------- FILE SELECTION ---------- */

browseBtn.addEventListener("click", () => {

    fileInput.click();

});


fileInput.addEventListener("change", () => {

    addFiles(fileInput.files);

    fileInput.value = "";

});


function addFiles(files) {

    const acceptedExtensions = [".xlsx", ".xls", ".csv", ".json"];

    Array.from(files).forEach(file => {

        const extension = file.name.toLowerCase().slice(
            file.name.lastIndexOf(".")
        );

        if (!acceptedExtensions.includes(extension)) {

            showToast("Unsupported file: " + file.name);

            return;
        }

        const duplicate = selectedFiles.some(
            item => item.name === file.name && item.size === file.size
        );

        if (!duplicate) {
            selectedFiles.push(file);
        }

    });

    renderSelectedFiles();

}


function renderSelectedFiles() {

    selectedFilesContainer.innerHTML = "";

    selectedFiles.forEach((file, index) => {

        const item = document.createElement("div");

        item.className = "file-item";

        item.innerHTML = `
            <span>
                ▤ ${escapeHTML(file.name)}
                <small>(${formatFileSize(file.size)})</small>
            </span>

            <button title="Remove file" aria-label="Remove file">
                ×
            </button>
        `;

        item.querySelector("button").addEventListener("click", () => {

            selectedFiles.splice(index, 1);

            renderSelectedFiles();

        });

        selectedFilesContainer.appendChild(item);

    });

    const busy = processingReports.has(activeReport);
    processBtn.disabled = busy || selectedFiles.length === 0;
    processBtn.textContent = busy ? "Processing demo..." : "Process Selected Files →";

}


function formatFileSize(bytes) {

    if (bytes < 1024) {
        return bytes + " B";
    }

    if (bytes < 1024 * 1024) {
        return (bytes / 1024).toFixed(1) + " KB";
    }

    return (bytes / (1024 * 1024)).toFixed(2) + " MB";

}


/* ---------- DRAG AND DROP ---------- */

dropZone.addEventListener("dragover", event => {

    event.preventDefault();

    dropZone.classList.add("drag-over");

});


dropZone.addEventListener("dragleave", () => {

    dropZone.classList.remove("drag-over");

});


dropZone.addEventListener("drop", event => {

    event.preventDefault();

    dropZone.classList.remove("drag-over");

    addFiles(event.dataTransfer.files);

});


dropZone.addEventListener("click", event => {

    if (
        event.target === dropZone ||
        event.target.classList.contains("upload-symbol") ||
        event.target.tagName === "H3" ||
        event.target.tagName === "P"
    ) {

        fileInput.click();

    }

});


/* ---------- PROCESSING ---------- */

async function generatePurchaseDailyReview(event) {
    event.preventDefault();
    if (workspaceRole() !== "employee") return;
    const form = event.currentTarget;
    if (needsProviderFiles(form)) return;
    const monthly = event.submitter?.value !== "daily-review";
    const status = form.querySelector('[role="status"]');
    if (location.port !== "8770" || !["127.0.0.1", "localhost"].includes(location.hostname)) {
        status.textContent = "Open the local FastAPI Hub on port 8770 and select the files there.";
        return;
    }
    const buttons = [...form.querySelectorAll('button[type="submit"]')];
    if (buttons.some(button => button.disabled)) return;
    buttons.forEach(button => button.disabled = true);
    status.textContent = monthly ? "Updating the monthly Tracker in Excel. Keep this page open."
        : "Checking daily inputs. Large bank files may take a few minutes.";
    try {
        const data = new FormData(form);
        const route = monthly ? "monthly" : "daily-review";
        const response = await fetch("/api/reports/purchase-tracker/" + route, {
            method: "POST", body: data
        });
        if (!response.ok) {
            const result = await response.json().catch(() => ({}));
            throw new Error(typeof result.detail === "string" ? result.detail : "Could not prepare provider inputs.");
        }
        const title = monthly ? "Monthly Tracker" : "Daily Input Review";
        const timestamp = new Date().toISOString().replace(/[:.]/g, "-");
        const mime = response.headers.get("Content-Type") || "";
        const extension = mime.includes(".binary.") ? ".xlsb" : ".xlsx";
        const name = "Purchase Tracker " + title + " " + data.get("business_date") + " - " + timestamp + extension;
        const file = new File([await response.blob()], name, { type: response.headers.get("Content-Type") });
        try {
            await saveReports([file], "Purchase Tracker · " + title);
            status.textContent = title + " saved to Generated Reports.";
        } catch {
            downloadReport({ name, blob: file });
            status.textContent = title + " downloaded.";
        }
    } catch (error) {
        status.textContent = error.message;
    } finally {
        buttons.forEach(button => button.disabled = false);
    }
}

processBtn.addEventListener("click", simulateProcessing);

/* Daily Stock progress card: spinner, steps and a running timer while Excel works. */
function showStockProgress(box) {
    const steps = [
        [0, "Checking the uploaded files"],
        [8, "Filling MROBO, RealROBO and bank sheets"],
        [25, "Applying the formula rules"],
        [40, "Calculating the workbook in Excel"],
        [150, "Saving the report"]
    ];
    const card = document.createElement("div");
    card.className = "stock-progress";
    card.innerHTML = `
        <div class="stock-progress-head">
            <span class="stock-spinner" aria-hidden="true"></span>
            <div><strong>Generating your report</strong><small>This usually takes 3 to 4 minutes. Keep this page open.</small></div>
            <span class="stock-progress-time">0:00</span>
        </div>
        <div class="stock-progress-bar"><span></span></div>
        <ol class="stock-progress-steps">${steps.map(([, label]) => `<li>${label}</li>`).join("")}</ol>`;
    box.className = "notice stock-result-box";
    box.hidden = false;
    box.replaceChildren(card);
    const started = Date.now();
    const time = card.querySelector(".stock-progress-time");
    const bar = card.querySelector(".stock-progress-bar span");
    const items = [...card.querySelectorAll("li")];
    const tick = () => {
        const seconds = Math.floor((Date.now() - started) / 1000);
        time.textContent = `${Math.floor(seconds / 60)}:${String(seconds % 60).padStart(2, "0")}`;
        bar.style.width = Math.min(95, 100 * (1 - Math.exp(-seconds / 90))) + "%";
        const current = steps.reduce((at, [from], index) => seconds >= from ? index : at, 0);
        items.forEach((item, index) => {
            item.classList.toggle("is-done", index < current);
            item.classList.toggle("is-active", index === current);
        });
    };
    tick();
    const timer = setInterval(tick, 1000);
    let stopped = false;
    return () => { if (!stopped) { stopped = true; clearInterval(timer); } };
}

function showStockError(box, text) {
    const card = document.createElement("div");
    card.className = "stock-error";
    const head = document.createElement("div");
    head.className = "stock-result-head";
    const icon = document.createElement("span");
    icon.className = "stock-error-icon";
    icon.textContent = "!";
    const title = document.createElement("strong");
    title.textContent = "The report could not be generated";
    head.append(icon, title);
    const detail = document.createElement("p");
    detail.textContent = text || "Please check the files and try again.";
    card.append(head, detail);
    box.className = "notice stock-result-box";
    box.hidden = false;
    box.replaceChildren(card);
}

/* Daily Stock result card: what was made, where it was saved, and what to check. */
function showStockResult(box, info) {
    const el = (tag, cls, text) => {
        const node = document.createElement(tag);
        if (cls) node.className = cls;
        if (text !== undefined) node.textContent = text;
        return node;
    };
    const [hh, mm] = String(info.cutoff || "").split(":").map(Number);
    const cutoffLabel = Number.isFinite(hh) ? `${(hh % 12) || 12}${mm ? ":" + String(mm).padStart(2, "0") : ""} ${hh < 12 ? "AM" : "PM"}` : "";
    const card = el("div", "stock-result");
    const head = el("div", "stock-result-head");
    head.append(el("span", "stock-result-tick", "✓"),
        el("strong", "", `${cutoffLabel} report ready`.trim()),
        el("span", "stock-result-run", info.runId ? `Run ${info.runId}` : ""));
    card.append(head);
    const place = folder => "Saved in " + folder.split(/[\\/]/).join(" › ");
    const megabytes = size => size < 1e5 ? "0.1 MB" : (size / 1e6).toFixed(1) + " MB";
    if (info.mainOnly) {
        card.append(el("p", "stock-result-where", "Main report (final) · " + megabytes(info.mainOnlySize)),
            el("p", "stock-result-file", info.mainOnly),
            ...(info.mainOnlySavedTo ? [el("p", "stock-result-where", place(info.mainOnlySavedTo))] : []),
            el("p", "stock-result-where", "Daily stock report (make changes in this one)"));
    }
    card.append(el("p", "stock-result-file", info.name));
    card.append(el("p", "stock-result-where", place(info.savedTo || "Desktop/DAILY REPORT STORE")));
    if (info.previousUsed) card.append(el("p", "stock-result-where", "Made from the saved report " + info.previousUsed));
    const chips = el("div", "stock-result-chips");
    const [mrobo, realrobo, bank] = info.rows;
    [["MROBO rows", mrobo], ["RealROBO rows", realrobo], ["Bank entries", bank], ["Formulas corrected", info.fixes]]
        .forEach(([label, value]) => {
            if (value === undefined || value === "" || Number.isNaN(Number(value))) return;
            const chip = el("span", "stock-result-chip");
            chip.append(el("b", "", Number(value).toLocaleString()), document.createTextNode(" " + label));
            chips.append(chip);
        });
    if (info.size) {
        const chip = el("span", "stock-result-chip", "File size ");
        chip.append(el("b", "", (info.size / 1e6).toFixed(1) + " MB"));
        chips.append(chip);
    }
    card.append(chips);
    if (info.mainOnlyNote) {
        card.append(el("p", "stock-result-note", "The Main report file was not made, because " + info.mainOnlyNote + ". The Daily stock report is complete."));
    }
    if (info.sizeNote) {
        card.append(el("p", "stock-result-note", "The file was kept at full size, because " + info.sizeNote + "."));
    }
    if (info.issueCount) {
        card.append(el("p", "stock-result-note",
            `${info.issueCount.toLocaleString()} cells show #N/A, #VALUE! or #REF!. They come from the previous report ` +
            "(for example Yesterday diff or a missing Payment Details name). All other figures are calculated normally."));
    }
    box.className = "notice stock-result-box";
    box.replaceChildren(card);
}

// The previous report always comes from the DAILY STOCK REPORT folder. Show which one, with the live summary.
// Returns what has to be fixed first, or "" when the report can be made.
let stockPreviousCheck = 0;
async function showStockPrevious() {
    const day = document.getElementById("stockDate").value;
    const cutoff = document.getElementById("stockCutoff").value;
    const check = ++stockPreviousCheck;
    const show = (title, text, problem) => {
        if (check === stockPreviousCheck) {
            const card = document.getElementById("stockPrevious");
            const strong = document.createElement("strong");
            const line = document.createElement("span");
            strong.textContent = title;
            line.textContent = text;
            card.replaceChildren(strong, line);
            card.classList.toggle("is-problem", problem);
            card.hidden = !(day && cutoff);
        }
        return problem ? text : "";
    };
    if (!day || !cutoff) return show("", "Choose the date and the cutoff time.", true);
    let found;
    try {
        const response = await fetch("/api/reports/daily-stock/previous?" + new URLSearchParams({ business_date: day, cutoff_time: cutoff }));
        if (!response.ok) throw new Error();
        found = await response.json();
        if (typeof found.found !== "boolean") throw new Error();
    } catch {
        return show("Previous report", "The saved report could not be checked. Restart the Hub and try again.", true);
    }
    if (found.close) return show("Previous report", `${found.close} is open in Excel. Save and close it before you generate the report.`, true);
    if (!found.found) {
        const [year, month, date] = day.split("-");
        return show("Previous report not found", `No earlier report of ${date}-${month}-${year} is saved. Save the team's 10 AM file in `
            + "Desktop › DAILY REPORT STORE › DAILY STOCK REPORT, with the date and time in its name, for example "
            + `"Daily stock report ${date}-${month}-${year} 10 AM.xlsm".`, true);
    }
    const when = new Date(found.when).toLocaleString([], { day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" });
    return show("Previous report: " + found.name, `${found.source === "uploaded" ? "Uploaded" : "Last saved"} ${when}. The new report starts from this file.`
        + (found.open ? " It is open in Excel: save it first, or the unsaved changes are left out." : ""), false);
}
for (const id of ["stockDate", "stockCutoff"]) {
    document.getElementById(id)?.addEventListener("change", showStockPrevious);
}
window.addEventListener("focus", () => {  // the team may have just saved it in Excel
    if (stockUpload.closest(".page.active")) showStockPrevious();
});

stockUpload.addEventListener("submit", async event => {
    event.preventDefault();
    if (workspaceRole() !== "employee") return;
    if (needsProviderFiles(stockUpload)) return;
    const message = document.getElementById("stockStatus");
    const fallback = document.getElementById("stockFallback");
    message.hidden = false;
    message.className = "notice";
    fallback.replaceChildren();
    const isHubServer = location.protocol === "http:" && location.port === "8770"
        && ["127.0.0.1", "localhost"].includes(location.hostname);
    if (!isHubServer) {
        const link = document.createElement("a");
        link.href = "http://127.0.0.1:8770/#employee";
        link.textContent = "Open the FastAPI Hub";
        message.replaceChildren("Start RupeeBiz Hub.cmd, then ", link,
            " and reselect your files. This page only serves the frontend.");
        return;
    }
    const form = new FormData(stockUpload);
    const inputs = [["mrobo", "MROBO"], ["realrobo", "RealROBO"], ["payments", "Bank payments"]];
    const button = stockUpload.querySelector("button[type=submit]");
    if (button.disabled) return;
    button.disabled = true;
    const previousProblem = await showStockPrevious();
    if (previousProblem) {  // never make an incomplete report
        button.disabled = false;
        showStockError(message, previousProblem);
        return;
    }
    const stopProgress = showStockProgress(message);
    const now = new Date();
    const time = `${formatIsoDateForDisplay(`${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`)} ${now.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" })}`;
    const run = inputs.map(([key, source]) => ({
        name: form.get(key).name, source, report: "Daily Stock Report", time, status: "Processing", at: now.toISOString()
    }));
    processingHistory.unshift(...run);
    renderHistory();
    try {
        const response = await fetch("/api/reports/daily-stock", { method: "POST", body: form });
        if (!response.ok) {
            const result = await response.json().catch(() => ({}));
            throw new Error(typeof result.detail === "string" ? result.detail : "Check the business date and all three Excel uploads.");
        }
        const day = form.get("business_date");
        const cutoff = form.get("cutoff_time");
        const scope = response.headers.get("X-Report-Scope");
        const runId = response.headers.get("X-Report-Run-Id");
        const issueCount = Number(response.headers.get("X-Report-Issues") || 0);
        const partial = scope === "partial-bank-preview";
        const preview = partial || scope === "bank-preview";
        const bankMessage = partial
            ? "The preview includes mapped payments. Fields that need prior closing balances or billing are blank."
            : "The preview includes mapped payments. Other amounts come from the reference workbook.";
        const name = response.headers.get("X-Report-Filename") || ("Main Report " + day + " " + cutoff.replace(":", "")
            + (partial ? " - partial bank preview" : preview ? " - bank preview" : "") + ".xlsx");
        const file = new File([await response.blob()], name, { type: response.headers.get("Content-Type") });
        const label = "Daily Stock Report · " + cutoff
            + (partial ? " · Partial bank preview" : preview ? " · Bank preview" : "");
        run.forEach(item => item.status = issueCount ? "Needs review" : preview ? "Bank preview" : "Completed");
        processingCount += run.length;
        document.getElementById("statFiles").textContent = processingCount.toLocaleString();
        addAudit("Main Report generated", day + " · " + cutoff + " · " + label + (runId ? " · Run " + runId : ""));
        try {
            await saveReports([file], label);
            stopProgress();
            if (preview) {
                message.textContent = "Bank preview saved to Generated Reports. " + bankMessage;
            } else {
                showStockResult(message, {
                    name, runId, issueCount, cutoff,
                    rows: (response.headers.get("X-Report-Rows") || "").split(","),
                    fixes: Number(response.headers.get("X-Formula-Fixes") || 0),
                    size: file.size,
                    mainOnly: decodeURIComponent(response.headers.get("X-Main-Only") || ""),
                    mainOnlySavedTo: decodeURIComponent(response.headers.get("X-Main-Only-Saved-To") || ""),
                    mainOnlySize: Number(response.headers.get("X-Main-Only-Size") || 0),
                    mainOnlyNote: decodeURIComponent(response.headers.get("X-Main-Only-Note") || ""),
                    // No such header: the Hub was not restarted since the size reduction was added.
                    previousUsed: decodeURIComponent(response.headers.get("X-Previous-Used") || ""),
                    sizeNote: response.headers.has("X-Size-Note") ? decodeURIComponent(response.headers.get("X-Size-Note"))
                        : "the Hub is still running the old version. Close the Hub window, start run.bat again and press Ctrl + F5",
                    savedTo: decodeURIComponent(response.headers.get("X-Report-Saved-To") || "")
                });
            }
        } catch {
            message.textContent = "Main Report generated. The browser could not save it in Generated Reports.";
            const download = document.createElement("button");
            download.type = "button";
            download.className = "secondary-button";
            download.textContent = "Download Main Report";
            download.addEventListener("click", () => downloadReport({ name, blob: file }));
            fallback.append(download);
        }
    } catch (error) {
        run.forEach(item => item.status = "Failed");
        stopProgress();
        showStockError(message, error.message);
    } finally {
        stopProgress();
        renderHistory();
        button.disabled = false;
    }
});


function simulateProcessing() {

    if (workspaceRole() !== "employee" || !reportUpload.closest(".page.active") || processingReports.has(activeReport)) return;

    if (!selectedFiles.length) {
        showToast("Select files first.");
        return;
    }

    const source = sourceType.value;
    const reportKey = activeReport;
    const reportName = reportDetails[reportKey].title;
    let dateRange = "";
    if (reportKey === "rbdata") {
        const range = getRbDataDateRange(reportUpload.querySelector(".panel"));
        if (range.error) {
            showToast(range.error);
            reportUpload.querySelector(!range.fromDate ? 'input[name="date_from"]' : 'input[name="date_to"]')?.focus();
            return;
        }
        dateRange = formatIsoDateForDisplay(range.fromDate) + " to " + formatIsoDateForDisplay(range.toDate);
    }

    const filesToProcess = [...selectedFiles];

    selectedFiles = [];
    processingReports.add(reportKey);
    renderSelectedFiles();

    showToast("Simulating file processing...");

    setTimeout(() => {

        filesToProcess.forEach(file => {

            const time = new Date().toLocaleTimeString([], {
                hour: "2-digit",
                minute: "2-digit"
            });

            processingHistory.unshift({

                name: file.name,
                source,
                report: reportName,
                time,
                status: "Simulated",
                at: new Date().toISOString()

            });

        });

        processingCount += filesToProcess.length;

        document.getElementById("statFiles").textContent =
            processingCount.toLocaleString();

        renderHistory();

        addAudit(
            "Simulated Processing",
            filesToProcess.length + " file(s) · " + reportName + (dateRange ? " · " + dateRange : "")
        );

        processingReports.delete(reportKey);
        renderSelectedFiles();
        saveProcessingSummary(filesToProcess, source, reportName, dateRange);

    }, 1200);

}


/* ---------- PROCESSING HISTORY ---------- */

function historyStatusClass(status) {
    const text = String(status || "").toLowerCase();
    if (/success|completed|saved|done/.test(text)) return "success";
    if (/fail|error|stopped/.test(text)) return "warning";
    if (/processing|running|pending/.test(text)) return "pending";
    return "neutral";
}


let historyFilter = "all";

function historyAccountState(account) {
    const status = String(account.status || "").toUpperCase();
    if (account.error || /FAIL|ERROR|INVALID|MISSING|UNSUPPORTED/.test(status)) return "failed";
    if (/SUCCESS|CLICKED|SAVED|COMPLETED|DONE|UPDATED|DOWNLOADED|NO DATA|NOT SET UP/.test(status)) return "saved";
    return "running";
}

function historyStarted(iso) {
    if (!iso) return "–";
    const moment = new Date(iso);
    if (Number.isNaN(moment.getTime())) return String(iso);
    return moment.toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" }) + ", "
        + moment.toLocaleTimeString("en-IN", { hour: "2-digit", minute: "2-digit", hour12: true });
}

function historyTook(from, to) {
    if (!from || !to) return "–";
    const seconds = Math.max(0, Math.round((new Date(to) - new Date(from)) / 1000));
    if (!Number.isFinite(seconds)) return "–";
    return seconds >= 60 ? `${Math.floor(seconds / 60)}m ${String(seconds % 60).padStart(2, "0")}s` : `${seconds}s`;
}

function historyIdTime(account) {
    return account.started_at && account.finished_at ? historyTook(account.started_at, account.finished_at) : "–";
}

// Processing History, like the ROBO Portal: one row per run, click it to see each ID.
function renderHistory() {
    const tbody = document.getElementById("historyTable");
    if (!tbody) return;
    try { localStorage.setItem("rupeebiz-processing-history", JSON.stringify(processingHistory.slice(0, 300))); } catch {}
    const day = iso => iso ? formatIsoDateForDisplay(String(iso).slice(0, 10)) : "";
    const runs = savedRunHistory.map(run => {
        const accounts = Array.isArray(run.accounts) ? run.accounts : [];
        const span = run.date_from ? (run.date_to && run.date_to !== run.date_from
            ? `${day(run.date_from)} to ${day(run.date_to)}` : day(run.date_from)) : "–";
        const what = run.operation === "ocpm" ? "Balance" : (TODAY_OPERATIONS[run.operation] || run.operation || "Download");
        return {
            kind: run.operation === "update" ? "update" : "download",
            started: run.started_at || run.finished_at, finished: run.finished_at,
            title: `${run.label || run.provider || ""} ${what}` + (run.account ? ` · ID ${run.account}` : ""),
            date: span, status: run.status || "", detail: run.detail || "", accounts,
            file: run.file_exists ? run.file_path : "", fileName: run.file_name || "",
            isUpdate: run.operation === "update", rebuilt: run.rebuilt, sort: run.started_at || run.finished_at || "",
            byTimer: run.started_by === "Scheduler"
        };
    });
    const uploads = processingHistory.map(item => ({
        kind: "upload", started: item.at, finished: null, title: `${item.report || "Upload"} · ${item.source || ""}`,
        date: "–", status: item.status || "", detail: item.name || "", accounts: [], file: "", upload: true,
        sort: item.at || ""
    }));
    // Manual page: runs a person started (timer runs are on the Timer page).
    let items = [...runs, ...uploads].filter(item => !item.byTimer)
        .sort((a, b) => String(b.sort).localeCompare(String(a.sort)));
    items = items.filter(item => historyFilter === "all" ? true
        : historyFilter === "failed" ? (/fail|stopped/i.test(item.status) || item.accounts.some(a => historyAccountState(a) === "failed"))
        : item.kind === historyFilter);
    tbody.replaceChildren();
    if (typeof historyProblem === "string" && historyProblem) {
        const td = tbody.insertRow().insertCell();
        td.colSpan = 6; td.className = "empty-cell warning-note"; td.textContent = historyProblem;
    }
    if (!items.length) {
        const td = tbody.insertRow().insertCell();
        td.colSpan = 6; td.className = "empty-cell"; td.textContent = "No runs yet.";
        return;
    }
    items.forEach(item => {
        const tr = tbody.insertRow();
        tr.className = "ph-run";
        const good = item.accounts.filter(a => historyAccountState(a) === "saved").length;
        const bad = item.accounts.filter(a => historyAccountState(a) === "failed").length;
        const stopped = item.status === "stopped";
        const state = item.upload ? (/fail|error/i.test(item.status) ? "failed" : "saved")
            : item.status === "running" ? "running"
            : (bad || item.status === "failed" || stopped) ? "failed" : "saved";
        const pill = document.createElement("span");
        pill.className = "ph-pill";
        pill.dataset.state = state;
        pill.textContent = item.upload ? (item.status || "Uploaded")
            : item.accounts.length ? (stopped ? "Stopped · " : "") + `${good} of ${item.accounts.length} done` + (bad ? ` · ${bad} failed` : "")
            : stopped ? "Stopped" : item.status === "completed" ? "Done" : item.status === "skipped" ? "Skipped" : "Failed";
        const cells = [historyStarted(item.started), item.title + (item.rebuilt ? " (from log)" : ""), item.date, pill,
            historyTook(item.started, item.finished)];
        cells.forEach(value => { const td = tr.insertCell(); if (value instanceof Node) td.append(value); else td.textContent = value || "–"; });
        const details = tr.insertCell();
        const note = item.detail && (state === "failed" || item.upload) ? item.detail : (item.fileName || "");
        if (note) { const span = document.createElement("span"); span.textContent = note.length > 140 ? note.slice(0, 137) + "…" : note;
            if (state === "failed" && !item.upload) span.className = "ph-error"; details.append(span); }
        if (item.file) {
            const wrap = document.createElement("span"); wrap.className = "ph-open";
            [["file", "Open file"], ["folder", "Open folder"]].forEach(([what, text]) => {
                const button = document.createElement("button"); button.type = "button"; button.textContent = text;
                button.addEventListener("click", event => { event.stopPropagation(); openReport(item.file, what); });
                wrap.append(button);
            });
            details.append(wrap);
        }
        if (!note && !item.file) details.textContent = "–";
        if (!item.accounts.length) return;
        tr.title = "Click to see the IDs";
        tr.classList.add("ph-clickable");
        const detailRow = tbody.insertRow(); detailRow.className = "ph-ids"; detailRow.hidden = true;
        const holder = detailRow.insertCell(); holder.colSpan = 6;
        tr.addEventListener("click", () => {
            detailRow.hidden = !detailRow.hidden;
            tr.classList.toggle("open", !detailRow.hidden);
            if (detailRow.hidden || holder.childElementCount) return;
            const table = document.createElement("table");
            table.innerHTML = `<thead><tr><th>#</th><th>ID</th><th>Status</th><th>${item.isUpdate ? "Operators" : "Rows"}</th><th>Error</th><th>Time taken</th></tr></thead>`;
            const body = document.createElement("tbody");
            item.accounts.forEach((account, index) => {
                const st = historyAccountState(account);
                const row = body.insertRow(); row.dataset.state = st;
                row.insertCell().textContent = String(index + 1);
                row.insertCell().textContent = account.account || "–";
                const p = document.createElement("span"); p.className = "ph-pill"; p.dataset.state = st;
                p.textContent = { saved: "Done", failed: "Failed", running: "Working" }[st]; row.insertCell().append(p);
                row.insertCell().textContent = (item.isUpdate ? account.details : account.rows) || "–";
                const err = row.insertCell(); err.textContent = account.error || "–"; if (account.error) err.className = "ph-error";
                row.insertCell().textContent = historyIdTime(account);
            });
            table.append(body); holder.append(table);
        });
    });
}

// Manual / Timer toggle on Processing History (remembered on this PC).
function showHistoryView(view) {
    view = view === "timer" ? "timer" : "manual";
    document.querySelectorAll("#historyView button").forEach(b => b.setAttribute("aria-selected", String(b.dataset.view === view)));
    document.querySelectorAll("[data-history-view]").forEach(panel => { panel.hidden = panel.dataset.historyView !== view; });
    const note = document.getElementById("historyViewNote");
    if (note) note.textContent = view === "timer"
        ? "Your timers and every run they started."
        : "Every download, fetch and report upload you started, last 30 days.";
    try { localStorage.setItem("rupeebiz-history-view", view); } catch {}
}
document.addEventListener("click", event => {
    const button = event.target.closest("#historyView button");
    if (button) showHistoryView(button.dataset.view);
});
try { showHistoryView(localStorage.getItem("rupeebiz-history-view") || "manual"); } catch { showHistoryView("manual"); }

document.addEventListener("click", event => {  // All / With failures / Downloads / Purchase Update / Uploads
    const button = event.target.closest("#historyFilters button");
    if (!button) return;
    historyFilter = button.dataset.filter;
    document.querySelectorAll("#historyFilters button").forEach(b => b.setAttribute("aria-pressed", String(b === button)));
    renderHistory();
});

// The last 30 days of downloads, from the database: still there after run.bat restarts.
let historyProblem = "";
async function loadProcessingHistory() {
    historyProblem = "";
    try {
        const response = await fetch("/api/history?days=30", { cache: "no-store" });
        const data = await response.json().catch(() => ({}));
        if (response.ok) {
            savedRunHistory = data.runs || [];
            historyProblem = data.warning || "";
        } else {
            historyProblem = response.status === 404
                ? "The hub is running an older version. Close the black run.bat window, start run.bat again, then press Ctrl+F5."
                : (typeof data.detail === "string" ? data.detail : "The run history could not be loaded.");
        }
    } catch {
        historyProblem = "The hub could not be reached. Start run.bat, then press Ctrl+F5.";
    }
    renderHistory();
}


/* ---------- EXCEPTIONS ---------- */

function renderExceptions() {

    const tbody = document.getElementById("exceptionTable");

    tbody.innerHTML = exceptions.map(item => {

        const priorityClass =
            item.priority === "High" ? "warning" :
            item.priority === "Medium" ? "pending" :
            "neutral";

        const statusClass =
            item.status === "Open" ? "warning" : "success";

        return `
            <tr>

                <td>${escapeHTML(item.issue)}</td>

                <td>${escapeHTML(item.report)}</td>

                <td>
                    <span class="status ${priorityClass}">
                        ${escapeHTML(item.priority)}
                    </span>
                </td>

                <td>
                    <span class="status ${statusClass}">
                        ${escapeHTML(item.status)}
                    </span>
                </td>

                <td>
                    ${
                        item.status === "Open"
                        ?
                        `<button class="action-button"
                            data-exception="${item.id}">
                            Mark Reviewed
                        </button>`
                        :
                        `<span class="status success">Reviewed</span>`
                    }
                </td>

            </tr>
        `;

    }).join("");

    tbody.querySelectorAll("[data-exception]").forEach(button => {

        button.addEventListener("click", () => {

            const id = Number(button.dataset.exception);

            const item = exceptions.find(e => e.id === id);

            if (item) {

                item.status = "Reviewed";

                renderExceptions();

                const openCount = exceptions.filter(
                    e => e.status === "Open"
                ).length;

                document.getElementById("statExceptions").textContent =
                    openCount;

                addAudit(
                    "Exception Reviewed",
                    item.issue
                );

                showToast("Marked as reviewed.");

            }

        });

    });

}


/* ---------- APPROVALS ---------- */

function renderApprovals() {

    const tbody = document.getElementById("approvalTable");

    tbody.innerHTML = approvals.map(item => {

        const statusClass =
            item.status === "Pending" ? "pending" : "success";

        return `
            <tr>

                <td>${escapeHTML(item.request)}</td>

                <td>${escapeHTML(item.module)}</td>

                <td>${escapeHTML(item.date)}</td>

                <td>
                    <span class="status ${statusClass}">
                        ${escapeHTML(item.status)}
                    </span>
                </td>

                <td>

                    ${
                        item.status === "Pending"
                        ?
                        `<button class="action-button success"
                            data-approval="${item.id}">
                            Approve Demo
                        </button>`
                        :
                        `<span class="status success">
                            Approved
                        </span>`
                    }

                </td>

            </tr>
        `;

    }).join("");

    tbody.querySelectorAll("[data-approval]").forEach(button => {

        button.addEventListener("click", () => {

            const id = Number(button.dataset.approval);

            const item = approvals.find(a => a.id === id);

            if (item) {

                item.status = "Approved";

                renderApprovals();

                const pendingCount = approvals.filter(
                    a => a.status === "Pending"
                ).length;

                document.getElementById("statApprovals").textContent =
                    pendingCount;

                addAudit(
                    "Demo Approval",
                    item.request
                );

                showToast("Demo approval recorded.");

            }

        });

    });

}


/* ---------- INITIALIZATION ---------- */

renderExceptions();
renderApprovals();
renderHistory();
renderAudit();

/* ---------- DEMO WORKSPACES AND SHARED REPORTS ---------- */

const accessLanding = document.getElementById("accessLanding");
const employeeWorkspace = document.getElementById("employeeWorkspace");
const adminWorkspace = document.getElementById("adminWorkspace");
const previewDialog = document.getElementById("reportPreview");
const publishInput = document.getElementById("publishInput");
const reportStore = "reports";
const maxReportSize = 25 * 1024 * 1024;
const reportExtensions = /\.(xlsx|xls|csv|json|pdf|txt)$/i;
const libraryEvents = typeof BroadcastChannel === "function" ? new BroadcastChannel("rupeebiz-reports") : null;
let reportDatabase;
let libraryRequest = 0;

function workspaceRole() {
    return location.hash.slice(1);
}

function showWorkspace(restoreFocus = true) {
    if (typeof hubUser === "undefined" || !hubUser) return;  // not signed in yet
    let role = workspaceRole();
    if (role === "admin" && hubUser.role !== "admin") role = "employee";
    accessLanding.hidden = role === "employee" || role === "admin";
    employeeWorkspace.hidden = role !== "employee";
    adminWorkspace.hidden = role !== "admin";
    showAccessNetwork(!accessLanding.hidden);
    if (previewDialog.open) previewDialog.close();
    if (role === "employee") {
        navigateTo("overview");
        employeeWorkspace.querySelector(".nav-item.active")?.focus();
    } else if (role === "admin") {
        navigateTo("admin-dashboard");
        adminWorkspace.querySelector("#page-admin-dashboard h1").focus();
    } else if (restoreFocus) {
        accessLanding.querySelector(".access-choice").focus();
    }
    window.scrollTo(0, 0);
}

function openReportDatabase() {
    if (!reportDatabase) {
        reportDatabase = new Promise((resolve, reject) => {
            const request = indexedDB.open("rupeebiz-central-data-hub", 1);
            request.onupgradeneeded = () => request.result.createObjectStore(reportStore, { keyPath: "id", autoIncrement: true });
            request.onsuccess = () => resolve(request.result);
            request.onerror = () => reject(request.error);
        }).catch(error => {
            reportDatabase = null;
            throw error;
        });
    }
    return reportDatabase;
}

async function saveReports(files, report) {
    if (!STORE_REPORTS_IN_LIBRARY) return;
    const db = await openReportDatabase();
    await new Promise((resolve, reject) => {
        const tx = db.transaction(reportStore, "readwrite");
        const store = tx.objectStore(reportStore);
        for (const file of files) {
            store.add({ name: file.name, blob: file, report, created: Date.now() });
        }
        tx.oncomplete = resolve;
        tx.onabort = () => reject(tx.error);
    });
    libraryEvents?.postMessage("updated");
    renderReportLibrary();
}

async function saveProcessingSummary(files, source, reportName, dateRange = "") {
    const csvCell = value => {
        let text = String(value);
        if (/^[\s]*[=+\-@]/.test(text)) text = "'" + text;
        return '"' + text.replaceAll('"', '""') + '"';
    };
    const rows = [["Input file", "Source", "Requested report", "Date range", "Status"],
        ...files.map(file => [file.name, source, reportName, dateRange, "Simulation only"])];
    const contents = rows.map(row => row.map(csvCell).join(",")).join("\r\n");
    const name = "Processing summary " + new Date().toISOString().replace(/[:.]/g, "-") + ".csv";
    try {
        await saveReports([new File([contents], name, { type: "text/csv" })], "Demo processing summary");
        showToast("Demo processing summary saved to Generated Reports.");
    } catch {
        showToast("The demo finished, but the browser could not save its summary.");
    }
}

async function renderReportLibrary() {
    const role = workspaceRole();
    if (role !== "employee" && role !== "admin") return;
    const container = document.getElementById(role === "admin" ? "adminLibrary" : "employeeLibrary");
    const current = ++libraryRequest;
    if (!STORE_REPORTS_IN_LIBRARY) {
        // Frozen for now: old reports stay in this browser but are not listed.
        const paused = document.createElement("p");
        paused.className = "library-empty";
        paused.textContent = "The report library is paused for now. Reports are not stored or shown here.";
        container.replaceChildren(paused);
        return;
    }
    try {
        const db = await openReportDatabase();
        const files = await new Promise((resolve, reject) => {
            const request = db.transaction(reportStore).objectStore(reportStore).getAll();
            request.onsuccess = () => resolve(request.result);
            request.onerror = () => reject(request.error);
        });
        if (current !== libraryRequest || workspaceRole() !== role) return;
        container.replaceChildren();
        if (!files.length) {
            const empty = document.createElement("p");
            empty.className = "library-empty";
            empty.textContent = "No reports published yet.";
            container.append(empty);
            return;
        }
        for (const file of files.reverse()) {
            const row = document.createElement("article");
            row.className = "report-library-row";
            const info = document.createElement("div");
            const name = document.createElement("h3");
            name.textContent = file.name;
            const metadata = document.createElement("p");
            metadata.textContent = [file.report, formatFileSize(file.blob.size), new Date(file.created).toLocaleString()].join(" · ");
            info.append(name, metadata);
            const actions = document.createElement("div");
            actions.className = "library-actions";
            const view = document.createElement("button");
            view.type = "button";
            view.className = "workspace-switch";
            view.textContent = "View";
            view.addEventListener("click", () => previewReport(file));
            const download = document.createElement("button");
            download.type = "button";
            download.className = "primary-button";
            download.textContent = "Download";
            download.addEventListener("click", () => downloadReport(file));
            actions.append(view, download);
            row.append(info, actions);
            container.append(row);
        }
    } catch {
        if (current === libraryRequest) container.textContent = "The report library is unavailable in this browser.";
    }
}

function downloadReport(file) {
    const link = document.createElement("a");
    const url = URL.createObjectURL(file.blob);
    link.href = url;
    link.download = file.name;
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
}

async function previewReport(file) {
    const content = document.getElementById("previewContent");
    document.getElementById("previewName").textContent = file.name;
    document.getElementById("previewDetails").textContent = file.report + " · " + formatFileSize(file.blob.size);
    const preview = document.createElement("pre");
    preview.textContent = "Loading preview…";
    content.replaceChildren(preview);
    previewDialog.showModal();
    try {
        if (/\.xls(?:x|m|b)?$/i.test(file.name) && location.port === "8770"
            && ["127.0.0.1", "localhost"].includes(location.hostname)) {
            preview.textContent = "Reading the workbook and preparing charts…";
            const data = new FormData();
            data.append("workbook", file.blob, file.name);
            const response = await fetch("/api/reports/infographic", { method: "POST", body: data });
            if (response.ok) {
                const summary = await response.json();
                if (summary?.charts.length) {
                    if (preview.isConnected && previewDialog.open) renderReportInfographic(content, summary);
                    return;
                }
            }
        }
        if (/\.(csv|json|txt)$/i.test(file.name)) {
            preview.textContent = (await file.blob.slice(0, 24000).text()) || "This file is empty.";
            if (file.blob.size > 24000) preview.append("\nPreview truncated. Download the complete file to see the remaining content.");
        } else if (/\.xlsx$/i.test(file.name)) {
            preview.textContent = await previewWorksheet(file.blob);
        } else {
            preview.textContent = "This format can be viewed after downloading the original file.";
        }
    } catch {
        preview.textContent = "Preview unavailable. Download the original report to open it.";
    }
}

function renderReportInfographic(content, summary) {
    const amountFormat = new Intl.NumberFormat("en-IN", {
        style: "currency", currency: "INR", maximumFractionDigits: 2
    });
    const countFormat = new Intl.NumberFormat("en-IN");
    const percentFormat = new Intl.NumberFormat("en-IN", { style: "percent", maximumFractionDigits: 1 });
    const palette = ["#4169e1", "#14a899", "#8b5cf6", "#f59e0b", "#0ea5e9", "#e45980", "#629b34", "#b9692f"];
    const number = (value, unit) => (unit === "INR" ? amountFormat : countFormat).format(value);
    content.innerHTML = `
        <div class="report-infographic">
            <h3>${escapeHTML(summary.title)}</h3>
            <p>${escapeHTML(summary.note)}</p>
            <div class="report-charts">${summary.charts.map(chart => {
                const max = Math.max(...chart.points.map(point => Math.abs(point.value)), 0) || 1;
                const signed = chart.points.some(point => point.value < 0) || chart.title === "Closing differences";
                const total = chart.points.reduce((sum, point) => sum + point.value, 0);
                const showShare = !signed && total > 0;
                let angle = 0;
                const slices = showShare ? chart.points.map((point, index) => {
                    const start = angle;
                    angle += point.value / total * 360;
                    return `${palette[index % palette.length]} ${start}deg ${angle}deg`;
                }).join(", ") : "";
                return `<section class="report-chart">
                    <h4>${escapeHTML(chart.title)}</h4>
                    <div class="report-chart-body ${showShare ? "has-share" : ""}">
                    <div>
                    ${signed ? '<div class="report-axis" aria-hidden="true"><span>Negative</span><span>Zero</span><span>Positive</span></div>' : ""}
                    <ul>${chart.points.map((point, index) => {
                        const color = signed ? (point.value < 0 ? "var(--orange)" : "var(--accent)")
                            : palette[index % palette.length];
                        const width = Math.abs(point.value) / max * (signed ? 50 : 100);
                        const start = signed ? (point.value < 0 ? 50 - width : 50) : 0;
                        return `
                        <li>
                            <div class="report-bar-label">
                                <span>${escapeHTML(point.label)}</span>
                                <strong>${number(point.value, chart.unit)}${showShare
                                    ? ` <small>${percentFormat.format(point.value / total)}</small>` : ""}</strong>
                            </div>
                            <div class="report-bar-track ${signed ? "is-signed" : ""}" aria-hidden="true">
                                <div class="report-bar" style="left:${start}%;width:${width}%;background:${color}"></div>
                            </div>
                            ${point.detail ? `<small>${escapeHTML(point.detail)}</small>` : ""}
                        </li>`;
                    }).join("")}</ul>
                    </div>
                    ${showShare ? `<figure class="report-share">
                        <div class="report-donut" style="background:conic-gradient(${slices})" aria-hidden="true"></div>
                        <figcaption><strong>${number(total, chart.unit)}</strong><span>Total of displayed rows</span></figcaption>
                    </figure>` : ""}
                    </div>
                </section>`;
            }).join("")}</div>
        </div>`;
}

async function previewWorksheet(blob) {
    const bytes = await blob.arrayBuffer();
    const view = new DataView(bytes);
    const decoder = new TextDecoder();
    const parser = new DOMParser();
    const records = new Map();
    let footer = bytes.byteLength - 22;
    const minFooter = Math.max(0, footer - 65535);
    while (footer >= minFooter && view.getUint32(footer, true) !== 0x06054b50) footer--;
    if (footer < minFooter) throw new Error("Missing workbook directory");
    let pos = view.getUint32(footer + 16, true);
    for (let count = view.getUint16(footer + 10, true); count > 0; count--) {
        if (view.getUint32(pos, true) !== 0x02014b50) throw new Error("Invalid workbook directory");
        const length = view.getUint16(pos + 28, true);
        const name = decoder.decode(new Uint8Array(bytes, pos + 46, length));
        records.set(name, { method: view.getUint16(pos + 10, true), size: view.getUint32(pos + 20, true),
            expanded: view.getUint32(pos + 24, true), offset: view.getUint32(pos + 42, true) });
        pos += 46 + length + view.getUint16(pos + 30, true) + view.getUint16(pos + 32, true);
    }

    async function readXml(name) {
        const entry = records.get(name);
        if (!entry || entry.expanded > 12 * 1024 * 1024) throw new Error("Worksheet preview limit");
        const offset = entry.offset + 30 + view.getUint16(entry.offset + 26, true) + view.getUint16(entry.offset + 28, true);
        let payload = new Blob([new Uint8Array(bytes, offset, entry.size)]);
        if (entry.method === 8) {
            const reader = payload.stream().pipeThrough(new DecompressionStream("deflate-raw")).getReader();
            const chunks = [];
            let size = 0;
            while (true) {
                const { done, value } = await reader.read();
                if (done) break;
                size += value.byteLength;
                if (size > 12 * 1024 * 1024) {
                    await reader.cancel();
                    throw new Error("Worksheet preview limit");
                }
                chunks.push(value);
            }
            payload = new Blob(chunks);
        } else if (entry.method !== 0) {
            throw new Error("Unsupported workbook compression");
        }
        return parser.parseFromString(await payload.text(), "application/xml");
    }

    const sheetPath = [...records.keys()].find(key => /^xl\/worksheets\/sheet\d+\.xml$/.test(key));
    const sheet = await readXml(sheetPath);
    const shared = records.has("xl/sharedStrings.xml")
        ? Array.from((await readXml("xl/sharedStrings.xml")).getElementsByTagNameNS("*", "si"), item => item.textContent)
        : [];
    const rows = Array.from(sheet.getElementsByTagNameNS("*", "row")).slice(0, 25);
    const lines = rows.map(row => Array.from(row.getElementsByTagNameNS("*", "c")).slice(0, 12).map(cell => {
        const raw = cell.getElementsByTagNameNS("*", "v")[0]?.textContent || "";
        if (cell.getAttribute("t") === "s") return shared[Number(raw)] || "";
        if (cell.getAttribute("t") === "inlineStr") return cell.getElementsByTagNameNS("*", "is")[0]?.textContent || "";
        return raw;
    }).join("\t"));
    return lines.length ? ["Worksheet preview · up to 25 rows and 12 cells per row", "", ...lines].join("\n") : "No worksheet data to preview.";
}

document.querySelectorAll("[data-role-route]").forEach(button => button.addEventListener("click", () => {
    const next = button.dataset.roleRoute;
    if (workspaceRole() === next) showWorkspace();
    else location.hash = next;
}));
window.addEventListener("hashchange", showWorkspace);
window.addEventListener("focus", renderReportLibrary);
libraryEvents?.addEventListener("message", renderReportLibrary);
document.getElementById("publishReport").addEventListener("click", () => {
    if (workspaceRole() === "employee") publishInput.click();
});
publishInput.addEventListener("change", async () => {
    const files = Array.from(publishInput.files);
    publishInput.value = "";
    if (workspaceRole() !== "employee" || !files.length) return;
    if (files.some(file => !reportExtensions.test(file.name) || file.size > maxReportSize)) {
        showToast("Choose supported report files no larger than 25 MB each.");
        return;
    }
    try {
        await saveReports(files, "Employee-published report");
        showToast("Published to the shared report library.");
    } catch {
        showToast("The browser could not save these reports.");
    }
});
function createAccessNetwork(canvas) {
    const context = canvas.getContext("2d");
    if (!context) return () => {};
    const reduceMotion = matchMedia("(prefers-reduced-motion: reduce)");
    let active = false;
    let frame;
    let width = 0;
    let height = 0;
    let seed = 5348;
    function random() {
        seed = (Math.imul(1664525, seed) + 1013904223) >>> 0;
        return seed / 4294967296;
    }
    const points = Array.from({ length: 82 }, (_, index) => ({
        x: random(),
        y: random(),
        phase: index * 2.39996,
        radius: 1.8 + (index % 5) * .33
    }));

    function render(time = 0) {
        const dark = document.body.classList.contains("dark");
        const clock = reduceMotion.matches ? 0 : time;
        context.clearRect(0, 0, width, height);
        const color = dark ? "48, 214, 251" : "0, 121, 161";
        const reach = width < 540 ? 106 : 153;
        const nodes = points.slice(0, width < 540 ? 48 : points.length).map(point => ({
            x: point.x * width + 13 * Math.sin(clock / 2400 + point.phase),
            y: point.y * height + 13 * Math.cos(clock / 2800 + point.phase),
            radius: point.radius
        }));
        for (let i = 0; i < nodes.length; i++) {
            const a = nodes[i];
            for (let j = i + 1; j < nodes.length; j++) {
                const b = nodes[j];
                const distance = Math.hypot(a.x - b.x, a.y - b.y);
                if (distance >= reach) continue;
                context.strokeStyle = `rgba(${color},${(1 - distance / reach) * (dark ? .46 : .33)})`;
                context.beginPath();
                context.moveTo(a.x, a.y);
                context.lineTo(b.x, b.y);
                context.stroke();
            }
        }
        context.fillStyle = `rgba(${color},${dark ? .86 : .62})`;
        if (dark) {
            context.shadowBlur = 9;
            context.shadowColor = "#26ccf0";
        }
        for (const node of nodes) {
            context.beginPath();
            context.arc(node.x, node.y, node.radius, 0, Math.PI * 2);
            context.fill();
        }
        context.shadowBlur = 0;
        if (active && !reduceMotion.matches) frame = requestAnimationFrame(render);
    }

    function refresh() {
        cancelAnimationFrame(frame);
        if (!active) return;
        width = canvas.clientWidth;
        height = canvas.clientHeight;
        const scale = Math.min(devicePixelRatio || 1, 2);
        canvas.width = Math.round(width * scale);
        canvas.height = Math.round(height * scale);
        context.setTransform(scale, 0, 0, scale, 0, 0);
        render();
    }

    window.addEventListener("resize", refresh);
    reduceMotion.addEventListener("change", refresh);
    new MutationObserver(refresh).observe(document.body, { attributes: true, attributeFilter: ["class"] });
    return visible => {
        active = visible;
        refresh();
    };
}

const showAccessNetwork = createAccessNetwork(document.getElementById("accessNetwork"));

/* =====================================
   SIGN-IN: password, then a 6-digit code from an authenticator app
   ===================================== */
const authScreen = document.getElementById("authScreen");
// The sign-in card sits on the login page itself (animated network background, header, themes).
const authCard = authScreen.querySelector(".auth-card");
const accessPanel = accessLanding.querySelector(".access-panel");
accessLanding.querySelector(".access-content").prepend(authCard);
const authForms = { login: document.getElementById("authLogin"), setup: document.getElementById("authSetup"), code: document.getElementById("authCode"), email: document.getElementById("authEmail"), signup: document.getElementById("authSignup") };
const authError = document.getElementById("authError");
const authSub = document.getElementById("authSub");
const authBack = document.getElementById("authBack");
var hubUser = null;

function authStep(step, message = "") {
    if (typeof hideAuthPasswords === "function") hideAuthPasswords();
    Object.entries(authForms).forEach(([name, form]) => { form.hidden = name !== step; });
    authSub.textContent = { login: "Enter your username and password.", setup: "Set up 2-step verification (one time only).", code: "Enter the 6-digit code from your authenticator app.", email: "Check your email for a sign-in code.", signup: "The admin turns it on before you can sign in." }[step];
    authBack.hidden = step === "login" || step === "signup";
    document.getElementById("authTitle").textContent = step === "signup" ? "Create your account" : "Sign in to RupeeBiz Automation";
    authError.textContent = message;
    const field = authForms[step].querySelector("input");
    if (field) { if (step !== "login") field.value = ""; setTimeout(() => field.focus(), 30); }
}

function showAuthScreen(message = "") {
    hubUser = null;
    auditHistory = [];  // the next person sees only their own history
    if (typeof renderAudit === "function") renderAudit();
    authScreen.hidden = true;
    authCard.hidden = false;
    accessPanel.hidden = true;
    accessLanding.hidden = false;
    employeeWorkspace.hidden = true;
    adminWorkspace.hidden = true;
    showAccessNetwork(true);
    authStep("login", message);
}

async function authJson(url, body) {
    const response = await hubRawFetch(url, {
        method: body === undefined ? "GET" : "POST",
        headers: body === undefined ? {} : { "Content-Type": "application/json" },
        body: body === undefined ? undefined : JSON.stringify(body),
        credentials: "same-origin",
    });
    const data = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(data.detail || "Something went wrong. Try again.");
    return data;
}

async function showTwoStepSetup() {
    const setup = await authJson("/api/auth/totp/setup");
    document.getElementById("authAccount").textContent = setup.account;
    document.getElementById("authSecret").textContent = setup.secret;
    const box = document.getElementById("authQr");
    box.textContent = "";
    if (typeof qrcode === "function") {
        const code = qrcode(0, "L");
        code.addData(setup.uri);
        code.make();
        box.innerHTML = code.createSvgTag({ cellSize: 5, margin: 3, scalable: true });
    }
    authStep("setup");
}

function applySignedInUser(user) {
    hubUser = user;
    loadAuditHistory();
    authScreen.hidden = true;
    authCard.hidden = true;
    accessPanel.hidden = false;
    const isAdmin = user.role === "admin";
    document.body.classList.toggle("is-employee-user", !isAdmin);  // employees: no demo tag, bell or workspace switch
    document.querySelectorAll('.access-choice[data-role-route="admin"]').forEach(button => { button.hidden = !isAdmin; });
    document.querySelectorAll(".user-info strong").forEach(el => { el.textContent = user.display_name || user.username; });
    document.querySelectorAll(".access-header, .topbar-right").forEach(header => {
        header.querySelector(".auth-user")?.remove();  // a different person may have signed in
        const chip = document.createElement("div");
        chip.className = "auth-user";
        chip.innerHTML = `<span class="auth-user-name"></span>${isAdmin ? '<button type="button" class="auth-activity">Activity log</button>' : ""}<button type="button" class="auth-signout">Sign out</button>`;
        chip.querySelector(".auth-user-name").textContent = `${user.display_name || user.username} · ${user.role}`;
        header.appendChild(chip);
    });
    // Open the employee workspace straight away (admins can use Switch workspace for Admin).
    if (workspaceRole() !== "admin" || !isAdmin) {
        history.replaceState(null, "", location.pathname + location.search + "#employee");
    }
    showWorkspace(false);
}

authForms.login.addEventListener("submit", async event => {
    event.preventDefault();
    const data = new FormData(authForms.login);
    authError.textContent = "";
    try {
        const result = await authJson("/api/auth/login", { username: data.get("username"), password: data.get("password") });
        authForms.login.querySelector('[name="password"]').value = "";
        if (result.next === "done") applySignedInUser(result);
        else if (result.next === "email") {
            document.getElementById("authEmailLabel").textContent = `Enter the 6-digit code sent to ${result.sent_to} (valid 5 minutes)`;
            authStep("email");
        }
        else if (result.next === "setup") await showTwoStepSetup();
        else authStep("code");
    } catch (error) {
        authError.textContent = error.message;
    }
});

[authForms.setup, authForms.code, authForms.email].forEach(form => form.addEventListener("submit", async event => {
    event.preventDefault();
    authError.textContent = "";
    try {
        const url = form === authForms.email ? "/api/auth/email/verify" : "/api/auth/totp/verify";
        const user = await authJson(url, { code: new FormData(form).get("code") });
        applySignedInUser(user);
    } catch (error) {
        authError.textContent = error.message;
        if (/sign in with your password/i.test(error.message)) authStep("login", error.message);
    }
}));

authBack.addEventListener("click", () => authStep("login"));
document.getElementById("authResend").addEventListener("click", async () => {
    authError.textContent = "";
    try {
        const result = await authJson("/api/auth/email/resend", {});
        authError.textContent = `A new code was sent to ${result.sent_to}.`;
    } catch (error) {
        authError.textContent = error.message;
        if (/sign in with your password/i.test(error.message)) authStep("login", error.message);
    }
});

document.addEventListener("click", async event => {
    if (event.target.closest(".auth-signout")) {
        await hubRawFetch("/api/auth/logout", { method: "POST", credentials: "same-origin" }).catch(() => {});
        location.hash = "";
        showAuthScreen("You have signed out.");
    } else if (event.target.closest(".auth-activity")) {
        openActivityLog();
    }
});

/* Admin: activity log (everything done in the hub, newest first) */
const activityDialog = document.getElementById("activityDialog");
const activityRows = document.getElementById("activityRows");
const activityFilter = document.getElementById("activityFilter");
let activityData = [];

function renderActivity() {
    const term = activityFilter.value.trim().toLowerCase();
    activityRows.textContent = "";
    activityData.filter(row => !term || `${row.username || ""} ${row.action}`.toLowerCase().includes(term)).forEach(row => {
        const tr = document.createElement("tr");
        const details = row.details && Object.keys(row.details).length ? JSON.stringify(row.details) : "";
        [new Date(row.at).toLocaleString(), row.username || "-", row.action, row.status ?? "", row.ip || "", details].forEach((value, index) => {
            const td = document.createElement("td");
            td.textContent = value;
            if (index === 3 && Number(value) >= 400) td.className = "activity-bad";
            tr.appendChild(td);
        });
        activityRows.appendChild(tr);
    });
}

async function openActivityLog() {
    if (!activityDialog.open) activityDialog.showModal();
    activityRows.innerHTML = "<tr><td colspan='6'>Loading…</td></tr>";
    try {
        activityData = (await authJson("/api/admin/activity?limit=500")).rows;
        renderActivity();
    } catch (error) {
        activityRows.innerHTML = "";
        const tr = document.createElement("tr");
        tr.innerHTML = "<td colspan='6'></td>";
        tr.firstChild.textContent = error.message;
        activityRows.appendChild(tr);
    }
}
activityFilter.addEventListener("input", renderActivity);
document.getElementById("activityRefresh").addEventListener("click", openActivityLog);
document.getElementById("activityClose").addEventListener("click", () => activityDialog.close());

// Eye button on every password box of the sign-in card: show / hide what you typed.
const AUTH_EYE = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M2 12s3.6-7 10-7 10 7 10 7-3.6 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/></svg>';
const AUTH_EYE_OFF = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 3l18 18"/><path d="M10.6 5.1A10.9 10.9 0 0 1 12 5c6.4 0 10 7 10 7a17.6 17.6 0 0 1-3.2 4.1M6.6 6.6A17.4 17.4 0 0 0 2 12s3.6 7 10 7a10.6 10.6 0 0 0 5.4-1.6"/><path d="M9.9 9.9a3 3 0 0 0 4.2 4.2"/></svg>';
document.querySelectorAll('.auth-card input[type="password"]').forEach(input => {
    const wrap = document.createElement("span");
    wrap.className = "auth-pass";
    input.replaceWith(wrap);
    const eye = document.createElement("button");
    eye.type = "button";
    eye.className = "auth-eye";
    eye.setAttribute("aria-label", "Show password");
    eye.innerHTML = AUTH_EYE;
    eye.addEventListener("click", () => {
        const show = input.type === "password";
        input.type = show ? "text" : "password";
        eye.innerHTML = show ? AUTH_EYE_OFF : AUTH_EYE;
        eye.setAttribute("aria-label", show ? "Hide password" : "Show password");
        input.focus();
    });
    wrap.append(input, eye);
});
// Passwords go back to hidden whenever the card changes step or is submitted.
function hideAuthPasswords() {
    document.querySelectorAll(".auth-card .auth-pass input").forEach(input => { input.type = "password"; });
    document.querySelectorAll(".auth-card .auth-eye").forEach(eye => { eye.innerHTML = AUTH_EYE; eye.setAttribute("aria-label", "Show password"); });
}
Object.values(authForms).forEach(form => form?.addEventListener("submit", hideAuthPasswords));

document.getElementById("authShowSignup")?.addEventListener("click", () => {
    authForms.signup.reset();
    authStep("signup");
});
document.querySelector("[data-auth-show-login]")?.addEventListener("click", () => authStep("login"));
authForms.signup?.addEventListener("submit", async event => {
    event.preventDefault();
    const data = new FormData(authForms.signup);
    authError.textContent = "";
    if (data.get("password") !== data.get("confirm")) {
        authError.textContent = "The two passwords are not the same.";
        return;
    }
    try {
        await authJson("/api/auth/signup", {
            username: data.get("username"), display_name: data.get("display_name"),
            email: data.get("email"), password: data.get("password")
        });
        const username = data.get("username");
        authForms.signup.reset();
        authStep("login", "");
        authForms.login.querySelector('[name="username"]').value = username;
        authError.classList.add("auth-ok");
        authError.textContent = "Account created. Ask the admin to turn it on, then sign in here.";
    } catch (error) {
        authError.textContent = error.message;
    }
});
authForms.login.addEventListener("input", () => authError.classList.remove("auth-ok"));

(async function startHub() {
    try {
        const me = await authJson("/api/auth/me");
        if (me.signed_in) applySignedInUser(me);
        else showAuthScreen();
    } catch (error) {
        showAuthScreen(error.message);
    }
})();

const hubHelpTopics = [
    ["How do I upload source files?", 
        "Open the report you want to run. On Daily Stock, Purchase Tracker, and RB Data, choose Manual Upload to select the files yourself. Daily Stock needs MROBO, RealROBO, and the raw HDFC statement. Purchase Tracker needs the two provider exports and four bank statements."],
    ["How does Playwright Upload work?", 
        "On RB Data, choose a From and To date, then select Playwright Upload and click Export MROBO or Export RealROBO to run each provider's Export Report automation for every date in the range. On Daily Stock, choose the Business date and click Stat: it fetches MROBO, then RealROBO, and attaches both. Update Purchase does the same two in one click. On Purchase Tracker, choose the Business date first and click the matching Stat button. Chrome must be running with remote debugging on port 9222."],
    ["How do I update the Purchase Tracker?", 
        "Select a business date in Purchase Tracker and upload MROBO, RealROBO, ICICI, ICICI (2), HDFC, and IDFC. Generate Monthly Tracker updates that date in the monthly workbook and recalculates the existing formulas. Generate Daily Input Review checks source coverage and flags possible overlaps or missing allocations."],
    ["Where can I download my report?", 
        "Open Generated Reports in the sidebar. Find your report and select Download. The admin workspace can also view and download available reports in the same Hub browser."],
    ["What does Exception Management show?", 
        "The Exceptions page currently shows demo entries. Live Purchase Tracker upload errors appear on the report page. Generate Daily Input Review to check for missing source dates, missing bank party allocations, and possible ICICI overlaps."],
    ["How do I view a report as charts?",
        "Open Generated Reports or the Admin report library and select View. The Hub shows charts for the Monthly Purchase Tracker, Daily Stock Report, and Daily Input Review. Use Download to open the complete workbook in Excel."],
    ["Which files does the Daily Stock Report need?",
        "Choose the business date and provide MROBO Today and RealROBO Today plus the saved Bank_today workbook or a raw HDFC statement. Select Generate Main Report. A partial preview leaves fields blank when the corresponding balances or billing entries are unavailable."],
    ["Which business date should I choose?",
        "Use the date recorded inside the source files. For Daily Stock, choose the date of the current reporting cutoff. For Purchase Tracker, choose the day you want to update in the monthly workbook. If the review shows no rows, check the dates inside the export."],
    ["What can an admin do in the Hub?",
        "Use Switch workspace and choose Admin to open the report library. Admins can view and download reports available in that browser. Use the Employee workspace to upload files and generate reports."]
];

const hubHelpOpen = document.getElementById("hubHelpOpen");
const hubHelpPanel = document.getElementById("hubHelpPanel");
const hubHelpQuestions = document.getElementById("hubHelpQuestions");
const hubHelpReply = document.getElementById("hubHelpReply");
const hubHelpClose = document.getElementById("hubHelpClose");

function showHelpReply(answer) {
    hubHelpReply.hidden = false;
    hubHelpReply.textContent = answer;
}

for (const [question, answer] of hubHelpTopics) {
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = question;
    button.addEventListener("click", () => showHelpReply(answer));
    hubHelpQuestions.append(button);
}

function toggleHubHelp(open) {
    hubHelpPanel.hidden = !open;
    hubHelpOpen.setAttribute("aria-expanded", String(open));
    hubHelpOpen.setAttribute("aria-label", open ? "Close RupeeBiz help" : "Open RupeeBiz help");
    (open ? hubHelpClose : hubHelpOpen).focus();
}

hubHelpOpen.addEventListener("click", () => toggleHubHelp(hubHelpPanel.hidden));
hubHelpClose.addEventListener("click", () => toggleHubHelp(false));
hubHelpPanel.addEventListener("keydown", event => {
    if (event.key === "Escape") {
        event.preventDefault();
        toggleHubHelp(false);
    }
});

// Almost every run is for the previous day, so the download dates start at yesterday
// (this PC's date). Any date can still be picked.
function yesterdayIso() {
    const day = new Date();
    day.setDate(day.getDate() - 1);
    return `${day.getFullYear()}-${String(day.getMonth() + 1).padStart(2, "0")}-${String(day.getDate()).padStart(2, "0")}`;
}
document.querySelectorAll('#apis-from, input[type="date"][id^="mrobo-"], input[type="date"][id^="realrobo-"]')
    .forEach(input => { if (!input.value) input.value = yesterdayIso(); });
setupCustomDatePickers(document);

/* Dedicated provider workspaces */
let providerWorkspaceBusy = false;

/* APIs page: tick several APIs and download them one after another.
   Built once, after the page is unlocked and any added IDs have their panels. */
let apisBatchReady = false;
function setupApisBatch() {
    if (apisBatchReady) return;
    apisBatchReady = true;
    const list = document.getElementById("apisBatchList");
    const run = document.getElementById("apisBatchRun");
    const status = document.getElementById("apisBatchStatus");
    const summary = document.getElementById("apisBatchSummary");
    const counter = document.getElementById("apisBatchCount");
    const dateLine = document.getElementById("apisBatchDate");
    const filters = document.getElementById("apisFilters");
    const search = document.getElementById("apisSearch");
    const dateInput = document.getElementById("apis-from");
    if (!list || !run || !status || !summary || !filters) return;
    const storageKey = "rupeebiz-apis-selected";
    let saved = [];
    try { saved = JSON.parse(localStorage.getItem(storageKey) || "[]"); } catch {}
    const buttons = [...document.querySelectorAll("#apisContent [data-transactions-provider]")];
    // Each ID has its own tile: "rdp:02" for one ID of a multi-ID API, "kai" for single-ID APIs.
    const apiKey = button => button.dataset.transactionsProvider
        + (button.dataset.transactionsAccount ? ":" + button.dataset.transactionsAccount : "");
    const apiName = button => button.closest(".panel")?.querySelector("h2")?.textContent || apiKey(button);
    const apiReport = button => button.closest(".panel")?.querySelector("p")?.textContent || "";
    const check = '<svg viewBox="0 0 12 12" aria-hidden="true"><path d="M2.5 6.2 5 8.6l4.5-5" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>';

    // One tile per API ID, A to Z (not grouped by operator).
    const tiles = [...buttons].sort((a, b) => apiName(a).localeCompare(apiName(b))).map(button => {
        const isActive = button.closest(".panel")?.dataset.inactive !== "true";
        const tile = document.createElement("label");
        tile.className = "apis-tile";
        tile.dataset.state = isActive ? "active" : "inactive";
        tile.dataset.search = apiName(button).toLowerCase();
        const box = document.createElement("input");
        box.type = "checkbox";
        box.value = apiKey(button);
        box.checked = saved.includes(box.value)
            || (button.dataset.transactionsAccount === "01" && saved.includes(button.dataset.transactionsProvider));
        const top = document.createElement("span");
        top.className = "apis-tile-top";
        const badge = document.createElement("span");
        badge.className = "apis-op";
        badge.textContent = apiGroupName(button.dataset.transactionsProvider);
        const mark = document.createElement("span");
        mark.className = "apis-check";
        mark.innerHTML = check;
        top.append(mark);  // no API name badge on the tile
        const name = document.createElement("span");
        name.className = "apis-tile-name";
        name.textContent = apiName(button);
        const sub = document.createElement("span");
        sub.className = "apis-tile-sub";
        sub.textContent = apiReport(button);
        tile.append(box, top, name);  // no report line on the tile
        list.append(tile);
        apisTiles.set(apiKey(button), tile);
        if (button.closest(".panel")?.dataset.inactive === "true") {
            tile.classList.add("is-inactive");
            box.checked = false;
            box.disabled = true;
        }
        return tile;
    });
    const empty = document.createElement("div");
    empty.className = "apis-empty";
    empty.textContent = "No API matches your search.";
    empty.hidden = true;
    list.append(empty);

    // All / Active / Inactive pills (shared with the Single view).
    const boxes = () => tiles.map(tile => tile.querySelector("input"));
    const visibleTiles = () => tiles.filter(tile => !tile.hidden);
    const applyView = () => {
        const term = (search?.value || "").trim().toLowerCase();
        // Active IDs first, then Non-Active, each A to Z.
        [...tiles].sort((a, b) => (a.dataset.state === "inactive") - (b.dataset.state === "inactive")
            || a.dataset.search.localeCompare(b.dataset.search)).forEach(tile => list.insertBefore(tile, empty));
        // All / Active / Non-Active. Non-Active tiles can't be ticked; switch them on the Single page.
        tiles.forEach(tile => {
            tile.hidden = (apisStateFilter !== "all" && tile.dataset.state !== apisStateFilter)
                || (term && !tile.dataset.search.includes(term));
        });
        empty.hidden = visibleTiles().length > 0;
        refresh();
    };
    apisBulkApplyView = applyView;
    const refresh = () => {
        const ticked = boxes().filter(b => b.checked);
        const inactiveCount = tiles.filter(tile => tile.dataset.state === "inactive").length;
        stateFilterPills(filters, { all: tiles.length, active: tiles.length - inactiveCount, inactive: inactiveCount });
        if (counter) counter.textContent = ticked.length
            ? `${ticked.length} API${ticked.length === 1 ? "" : "s"} selected`
            : "No APIs selected";
        if (dateLine) dateLine.textContent = dateInput?.value
            ? "Report date: " + formatIsoDateForDisplay(dateInput.value)
            : "Choose the report date above";
        if (!providerWorkspaceBusy) {
            run.textContent = ticked.length ? `Download ${ticked.length} API${ticked.length === 1 ? "" : "s"}` : "Download selected";
            run.disabled = !ticked.length;
        }
        try { localStorage.setItem(storageKey, JSON.stringify(ticked.map(b => b.value))); } catch {}
    };
    list.addEventListener("change", refresh);
    search?.addEventListener("input", applyView);
    dateInput?.addEventListener("change", refresh);
    document.getElementById("apisSelectAll")?.addEventListener("click", () => {
        visibleTiles().forEach(tile => {
            const box = tile.querySelector("input");
            if (!box.disabled) box.checked = true;  // Inactive IDs stay unticked
        });
        refresh();
    });
    document.getElementById("apisSelectNone")?.addEventListener("click", () => {
        boxes().forEach(b => b.checked = false);
        refresh();
    });
    applyView();

    // Single / Bulk switch: Single shows every API with its own button; Bulk shows
    // the tile picker and the live summary instead.
    const content = document.getElementById("apisContent");
    const modeButtons = [...document.querySelectorAll("[data-apis-mode]")];
    const setMode = mode => {
        if (providerWorkspaceBusy) return;  // keep the view while a download runs
        content.dataset.mode = mode;
        modeButtons.forEach(b => b.setAttribute("aria-selected", String(b.dataset.apisMode === mode)));
        try { localStorage.setItem("rupeebiz-apis-mode", mode); } catch {}
    };
    modeButtons.forEach(b => b.addEventListener("click", () => setMode(b.dataset.apisMode)));
    let savedMode = "single";
    try { savedMode = localStorage.getItem("rupeebiz-apis-mode") || "single"; } catch {}
    setMode(savedMode === "bulk" ? "bulk" : "single");

    // Live summary: progress bar plus one row per chosen API, updated while it runs.
    const statusText = { waiting: "Waiting", running: "Downloading", saved: "Saved", failed: "Not saved", skipped: "Skipped" };
    let bulkIsOcpm = false;
    const renderSummary = (rows, finished = false) => {
        const done = rows.filter(r => r.state === "saved").length;
        const bad = rows.filter(r => r.state === "failed").length;
        const skippedCount = rows.filter(r => r.state === "skipped").length;
        const head = document.createElement("div");
        head.className = "apis-summary-head";
        const title = document.createElement("h3");
        title.textContent = (bulkIsOcpm ? "Balance fetch · " : "") + (finished ? "Download summary" : "Live summary");
        const stats = document.createElement("div");
        stats.className = "apis-summary-stats";
        stats.innerHTML = `<span><b>${done}</b> saved</span><span><b>${bad}</b> not saved</span>`
            + (skippedCount ? `<span><b>${skippedCount}</b> skipped</span>` : "")
            + `<span><b>${rows.length - done - bad - skippedCount}</b> to go</span>`;
        head.append(title, stats);
        if (finished && bad && !providerWorkspaceBusy) {
            const retry = document.createElement("button");
            retry.type = "button";
            retry.className = "apis-retry-failed";
            retry.dataset.retryFailed = "1";
            retry.textContent = `Retry failed only (${bad})`;
            retry.title = "Run again only the APIs that were not saved";
            head.append(retry);
        }
        if (finished && lastBulkWorkbook && !providerWorkspaceBusy) head.append(reportActionButtons(lastBulkWorkbook));
        const bar = document.createElement("div");
        bar.className = "apis-progress";
        const fill = document.createElement("span");
        fill.style.width = (rows.length ? Math.round(((done + bad + skippedCount) / rows.length) * 100) : 0) + "%";
        bar.append(fill);
        const times = key => rows.map(r => r[key]).filter(Boolean).sort((a, b) => a - b);
        const runStart = times("startedAt")[0];
        const runEnd = finished ? times("finishedAt").pop() : null;
        const timesLine = liveTimesLine(runStart, runEnd, !finished);
        const table = document.createElement("table");
        table.className = "apis-summary-table";
        table.innerHTML = "<thead><tr><th>#</th><th>API</th><th>Status</th><th>Rows</th><th>Start</th><th>End</th><th>Details</th></tr></thead>";
        const body = document.createElement("tbody");
        rows.forEach((row, index) => {
            const tr = document.createElement("tr");
            tr.dataset.state = row.state;
            const cells = [String(index + 1), row.name, null, row.rows || "–",
                liveTime(row.startedAt) || "–", liveTime(row.finishedAt) || "–", row.details || ""];
            cells.forEach(value => {
                const td = document.createElement("td");
                if (value === null) {
                    const pill = document.createElement("span");
                    pill.className = "apis-pill";
                    pill.dataset.state = row.state;
                    pill.textContent = statusText[row.state] || row.state;
                    td.append(pill);
                    // Skip: stop this API now (running) or leave it out (waiting); the run goes on.
                    if (!finished && (row.state === "running" || row.state === "waiting")) {
                        const skip = document.createElement("button");
                        skip.type = "button";
                        skip.className = "apis-skip";
                        skip.dataset.skipIndex = String(index);
                        skip.disabled = Boolean(row.skipRequested);
                        skip.textContent = row.skipRequested ? "Skipping…" : "Skip";
                        skip.title = row.state === "running" ? "Stop this API and go on with the next one" : "Leave this API out of this run";
                        td.append(skip);
                    }
                    // Retry: run again just this one API that was not saved.
                    if (finished && row.state === "failed" && row.button && !providerWorkspaceBusy) {
                        const again = document.createElement("button");
                        again.type = "button";
                        again.className = "apis-skip apis-retry-one";
                        again.dataset.retryIndex = String(index);
                        again.textContent = "Retry";
                        again.title = "Run again only this API";
                        td.append(again);
                    }
                } else {
                    td.textContent = value;
                }
                tr.append(td);
            });
            body.append(tr);
        });
        table.append(body);
        summary.replaceChildren(...[head, bar, timesLine, table].filter(Boolean));
        summary.hidden = false;
    };

    let bulkRows = [];
    const skipBulkRow = async index => {
        const row = bulkRows[index];
        if (!row || row.skipRequested || !(row.state === "running" || row.state === "waiting")) return;
        if (row.state === "waiting") {  // left out when its turn comes
            row.skipRequested = true;
            row.state = "skipped";
            row.details = "Skipped before it started.";
            row.startedAt = row.finishedAt = new Date();
            renderSummary(bulkRows);
            return;
        }
        row.skipRequested = true;
        renderSummary(bulkRows);
        const panel = row.button?.closest(".panel");
        for (let attempt = 0; attempt < 20; attempt++) {  // the job may still be starting
            const jobId = panel?.dataset.jobId;
            if (jobId) {
                const response = await fetch("/api/providers/downloads/jobs/" + encodeURIComponent(jobId) + "/skip",
                    { method: "POST", cache: "no-store" }).catch(() => null);
                if (response && (response.status === 404 || response.status === 405)) {
                    row.skipRequested = false;
                    row.details = "Skip did not work: restart run.bat once so the hub has the Skip feature.";
                    renderSummary(bulkRows);
                    return;
                }
                const result = await response?.json().catch(() => ({})) || {};
                if (result.skipped || (result.status && result.status !== "running")) {
                    panel.dataset.skipNow = "Skipped by you.";
                    return;
                }
            }
            await new Promise(resolve => setTimeout(resolve, 500));
        }
        row.skipRequested = false;
        row.details = "Could not skip this API. Try again.";
        renderSummary(bulkRows);
    };
    summary.addEventListener("click", event => {
        const button = event.target.closest("[data-skip-index]");
        if (button) skipBulkRow(Number(button.dataset.skipIndex));
        const retryOne = event.target.closest("[data-retry-index]");
        if (retryOne) {
            const row = bulkRows[Number(retryOne.dataset.retryIndex)];
            if (row?.button) runBulk(lastBulkOperation, [row.key]);
        }
        if (event.target.closest("[data-retry-failed]")) {
            const failed = bulkRows.filter(r => r.state === "failed" && r.button).map(r => r.key);
            if (failed.length) runBulk(lastBulkOperation, failed);
        }
    });

    const ocpmRun = document.getElementById("apisOcpmRun");
    let lastBulkOperation = "transactions";
    let lastBulkWorkbook = "";  // full path of the day's workbook the last bulk run saved
    const runBulk = async (operation, onlyKeys = null) => {
        const ocpm = operation === "ocpm";
        lastBulkOperation = operation;
        if (workspaceRole() !== "employee") return;
        if (!providerWorkspaceBusy) bulkIsOcpm = ocpm;
        status.hidden = false;
        if (providerWorkspaceBusy) {
            status.textContent = "Another download is still running.";
            return;
        }
        // "Retry failed only" passes the APIs that were not saved; otherwise the ticked APIs.
        const chosen = onlyKeys || boxes().filter(b => b.checked).map(b => b.value);
        if (!chosen.length) {
            status.textContent = "Select at least one API.";
            return;
        }
        if (!dateInput?.value) {
            status.textContent = "Choose the report date first.";
            return;
        }
        // A retry keeps the other rows of the last summary and runs only the chosen ones again.
        const chosenSet = new Set(chosen);
        const isRetry = Boolean(onlyKeys) && bulkRows.length && chosen.every(key => bulkRows.some(r => r.key === key));
        const rows = isRetry ? bulkRows : chosen.map(key => {
            const button = buttons.find(b => apiKey(b) === key);
            return { key, button, name: button ? apiName(button) : key, state: "waiting", rows: "", details: "" };
        });
        rows.forEach(row => {
            row.deferred = false;  // sheets from the earlier run were already saved
            if (isRetry && chosenSet.has(row.key)) {
                Object.assign(row, { state: "waiting", rows: "", details: "", accounts: [], skipRequested: false,
                                     startedAt: undefined, finishedAt: undefined });
            }
        });
        bulkRows = rows;
        lastBulkWorkbook = "";
        warnOtpBefore(rows.map(r => r.key.split(":")[0]));
        renderSummary(rows);
        summary.scrollIntoView({ behavior: "smooth", block: "nearest" });
        providerWorkspaceBusy = true;
        run.disabled = true;
        if (ocpmRun) ocpmRun.disabled = true;
        list.querySelectorAll("input").forEach(b => b.disabled = true);
        let workbook = null;
        try {
            for (const [index, row] of rows.entries()) {
                if (!chosenSet.has(row.key)) continue;  // retry: this one is already done
                if (!row.button) { row.state = "failed"; row.details = "Not found on this page."; row.startedAt = row.finishedAt = new Date(); continue; }
                if (row.state === "skipped") continue;
                const panel = row.button.closest(".panel");
                delete panel.dataset.jobId;
                delete panel.dataset.skipNow;
                if (rows.slice(0, index).some(r => r.state === "skipped" && r.startedAt !== r.finishedAt)) panel.dataset.afterSkip = "1";
                const panelStatus = panel.querySelector('[role="status"]');
                status.textContent = isRetry ? `Retrying: ${row.name}` : `${index + 1} of ${rows.length}: ${row.name}`;
                if (ocpm && ocpmRun) ocpmRun.textContent = "Fetching Balance…"; else run.textContent = "Downloading…";
                row.state = "running";
                row.startedAt = new Date();
                renderSummary(rows);
                const onLive = event => {
                    const accounts = event.detail || [];
                    row.accounts = accounts;
                    const total = accounts.reduce((sum, a) => sum + (Number(a.rows) || 0), 0);
                    row.rows = total ? total.toLocaleString("en-IN") : "";
                    row.details = accounts.map(a => a.error || a.details || a.status).filter(Boolean).join("; ");
                    renderSummary(rows);
                };
                // The bot's current step under Details while it runs (until it reports an ID result).
                const onStep = event => {
                    if (row.state !== "running" || (row.accounts && row.accounts.length)) return;
                    if (event.detail && row.details !== event.detail) { row.details = event.detail; renderSummary(rows); }
                };
                panel.addEventListener("api-live", onLive);
                panel.addEventListener("api-step", onStep);
                const file = await downloadProviderTransactions(row.button, panel, panelStatus,
                    { saveFile: false, operation, deferSave: !ocpm });
                panel.removeEventListener("api-live", onLive);
                panel.removeEventListener("api-step", onStep);
                row.finishedAt = new Date();
                delete panel.dataset.skipNow;
                delete panel.dataset.afterSkip;
                if (row.skipRequested && !file) {
                    row.state = "skipped";
                    row.details = "Skipped by you.";
                } else if (file && file.deferred) {
                    row.state = "saved";
                    row.deferred = true;
                    row.details = "Downloaded · goes into the day's file at the end of this run";
                } else if (file) {
                    row.state = "saved";
                    row.details = row.details || (ocpm ? "Saved in the Balance workbook" : "Saved on its sheet");
                    workbook = file;
                } else {
                    row.state = "failed";
                    row.details = panelStatus?.textContent || row.details || "Download failed.";
                }
                renderSummary(rows);
            }
            // One save for every downloaded API, instead of rewriting the large file after each one.
            const waiting = rows.filter(r => r.deferred && r.state === "saved");
            if (waiting.length) {
                status.textContent = `Saving ${waiting.length} sheet(s) into the day's workbook in one go (can take a few minutes)…`;
                run.textContent = "Saving…";
                waiting.forEach(r => { r.details = "Saving into the day's file…"; });
                renderSummary(rows);
                try {
                    const response = await fetch("/api/providers/downloads/flush", {
                        method: "POST",
                        headers: { "Content-Type": "application/x-www-form-urlencoded", "X-APIs-Password": apisAccessPassword },
                        body: new URLSearchParams({ date_from: dateInput.value, date_to: dateInput.value }),
                        cache: "no-store"
                    });
                    const result = await response.json().catch(() => ({}));
                    if (!response.ok) throw new Error(typeof result.detail === "string" ? result.detail : "The day's workbook could not be saved.");
                    workbook = { name: result.file || "", reportPath: result.path || "" };
                    waiting.forEach(r => { r.details = "Saved on its sheet"; });
                } catch (error) {
                    waiting.forEach(r => {
                        r.state = "failed";
                        r.details = "Downloaded, but not saved into the day's file: " + error.message
                            + " Close the file if it is open, then press Retry failed only.";
                    });
                }
                renderSummary(rows);
            }
        } finally {
            providerWorkspaceBusy = false;
            if (ocpmRun) { ocpmRun.disabled = false; ocpmRun.textContent = "Fetch Balance"; }
            list.querySelectorAll("input").forEach(b => b.disabled = b.closest(".apis-tile")?.classList.contains("is-inactive"));
            refresh();
        }
        // Bulk saves into the day's workbook on Z: (1. Reports\<year>\<MM.Month>\API) only: no separate download.
        lastBulkWorkbook = (workbook && workbook.reportPath) || "";
        renderSummary(rows, true);
        saveApiLiveSummary(ocpm ? "Balance fetch" : "Bulk download", dateInput?.value || "", rows.map(r => ({
            api: r.name, accounts: r.accounts || [], status: r.state, details: r.details,
            startedAt: r.startedAt, finishedAt: r.finishedAt,
            error: r.state === "failed" ? r.details : "" })));
        const savedCount = rows.filter(r => r.state === "saved").length;
        status.textContent = `Finished: ${savedCount} of ${rows.length} saved.`;
        const failedCount = rows.filter(r => r.state === "failed").length;
        const skippedCount = rows.filter(r => r.state === "skipped").length;
        addAudit(ocpm ? "Balance fetch (bulk)" : "Bulk download", [
            formatIsoDateForDisplay(dateInput?.value || ""),
            `${savedCount} of ${rows.length} APIs saved`,
            failedCount ? `${failedCount} failed` : "",
            skippedCount ? `${skippedCount} skipped` : ""].filter(Boolean).join(" · "));
        if (ocpm) {
            showPopupCard("Balance fetch · Completed", `${savedCount} of ${rows.length} APIs saved in ${workbook ? workbook.name : "the Balance workbook"} (1. Reports\\…\\API)`,
                savedCount < rows.length, true, 0, openReportActions(lastBulkWorkbook));
        } else {
            showPopupCard("Bulk download · Completed", `${savedCount} of ${rows.length} APIs saved as sheets in ${workbook ? workbook.name : "the day's workbook"} (Z:\\1. Reports\\…\\API)`,
                savedCount < rows.length, true, 0, openReportActions(lastBulkWorkbook));
        }
    };
    run.addEventListener("click", () => runBulk("transactions"));
    ocpmRun?.addEventListener("click", () => runBulk("ocpm"));

}
async function onProviderOperationClick(button) {
    if (workspaceRole() !== 'employee' || providerWorkspaceBusy) return;
    if (button.closest('.panel')?.dataset.inactive === 'true') return;  // Inactive IDs are not downloaded
    const panel = button.closest('.provider-update-actions, .panel');
    const status = panel.querySelector('[role="status"]');
    const operation = button.dataset.providerOperation;
    if (operation === 'update' && !window.confirm('Run the purchase update for this provider?')) return;
    providerWorkspaceBusy = true;
    try {
        await runProviderAction(operation, button, panel, status, true);
    } finally { providerWorkspaceBusy = false; }
}
document.querySelectorAll('[data-provider-operation]').forEach(button => {
    button.addEventListener('click', () => onProviderOperationClick(button));
});


// ---------------------------------------------------------------------------
// Single ID download (MROBO / RealROBO): one ID, then either added to that date's
// centralized workbook (only its rows are replaced) or saved as its own workbook.
async function loadSingleIds(panel) {
    const select = panel.querySelector("[data-single-id-select]");
    const previous = select.value;
    try {
        const response = await fetch(`/api/providers/${panel.dataset.singleId}/ids`, { cache: "no-store" });
        if (response.status === 404) {  // the page is new but the hub server is still the old one
            select.replaceChildren(new Option("Restart run.bat to load the IDs", ""));
            return;
        }
        const data = await response.json();
        if (!response.ok) throw new Error(data.detail || "Could not load the IDs.");
        select.replaceChildren();
        if (!data.ids.length) {
            select.append(new Option("No IDs in Provider Credentials", ""));
            return;
        }
        select.append(new Option("Choose an ID", ""));
        data.ids.forEach(item => select.append(new Option(`${item.name} (Account ${item.account})`, item.account)));
        if ([...select.options].some(option => option.value === previous)) select.value = previous;
    } catch (error) {
        select.replaceChildren(new Option("Could not load IDs", ""));
    }
}

function askSingleIdMode(message) {
    const dialog = document.getElementById("singleIdModeDialog");
    dialog.querySelector("[data-single-id-message]").textContent = message;
    return new Promise(resolve => {
        dialog.returnValue = "";
        dialog.addEventListener("close", () => resolve(dialog.returnValue || null), { once: true });
        dialog.querySelectorAll("[data-single-id-mode]").forEach(button => {
            button.onclick = () => dialog.close(button.dataset.singleIdMode);
        });
        dialog.querySelector("[data-single-id-cancel]").onclick = () => dialog.close("");
        dialog.onclick = event => { if (event.target === dialog) dialog.close(""); };
        dialog.showModal();
    });
}

async function runSingleIdDownload(panel) {
    const provider = panel.dataset.singleId;
    const label = provider === "realrobo" ? "RealROBO" : "MROBO";
    const status = panel.querySelector('p[role="status"]');
    const select = panel.querySelector("[data-single-id-select]");
    const operation = panel.querySelector("[data-single-id-report]").value;
    const reportName = { stat: "Statistics", purchase: "Purchase", export: "Export" }[operation];
    const day = panel.querySelector('input[name="business_date"]').value;
    status.hidden = false;
    if (!select.value) { status.textContent = "Choose the ID first."; select.focus(); return; }
    if (!day) { status.textContent = "Choose the Business date first."; return; }
    if (location.protocol !== "http:" || location.port !== "8770"
        || !["127.0.0.1", "localhost"].includes(location.hostname)) {
        status.textContent = "Open the RupeeBiz Hub from its local server on port 8770 first.";
        return;
    }
    const idName = select.selectedOptions[0].textContent.replace(/ \(Account \d+\)$/, "");
    const mode = await askSingleIdMode(
        `${label} ${reportName} for ${idName} on ${formatIsoDateForDisplay(day)}.`);
    if (!mode) return;
    const button = panel.querySelector("[data-single-id-run]");
    button.disabled = true;
    status.textContent = "";
    const watch = watchJobAccounts(panel, `${label} ${reportName}`);
    const payload = operation === "purchase"
        ? { date_from: day, date_to: day, account: select.value, single_mode: mode }
        : { business_date: day, account: select.value, single_mode: mode };
    try {
        const file = await runProviderDownloadJob(provider, operation, payload, panel, status);
        downloadReport({ name: file.name, blob: file });
        status.textContent = "";
        addAudit(`Single ID ${reportName}`, `${label} · ${idName} · ${formatIsoDateForDisplay(day)} · `
            + (mode === "merge" ? "added to centralized" : "separate"));
        watch.flush();
        showCentralizedPopup(`${label} ${reportName} · ${idName}`
            + (mode === "merge" ? " · added to centralized" : " · separate sheet"), watch.accounts, file.name, file.reportPath);
    } catch (error) {
        status.textContent = error.message;
    } finally {
        watch.stop();
        watch.flush();  // run ended early: still show its failed IDs
        button.disabled = false;
    }
}

function initSingleIdPanels() {
    document.querySelectorAll("[data-single-id]").forEach(panel => {
        loadSingleIds(panel);
        panel.querySelector("[data-single-id-select]").addEventListener("focus", () => loadSingleIds(panel));
        panel.querySelector("[data-single-id-run]").addEventListener("click", () => runSingleIdDownload(panel));
    });
}
// The Single ID card stays hidden until its button at the top of the page is pressed.
document.addEventListener("click", event => {
    const toggle = event.target.closest("[data-single-id-toggle]");
    if (!toggle) return;
    const panel = document.getElementById(toggle.dataset.singleIdToggle);
    panel.hidden = !panel.hidden;
    toggle.setAttribute("aria-expanded", String(!panel.hidden));
    toggle.classList.toggle("is-open", !panel.hidden);
    if (!panel.hidden) { loadSingleIds(panel); panel.scrollIntoView({ behavior: "smooth", block: "nearest" }); }
});
if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", initSingleIdPanels);
else initSingleIdPanels();


/* ---------- SCHEDULE PAGE (timers that start downloads by themselves) ---------- */

const SCHEDULE_DAYS = [["mon", "Mon"], ["tue", "Tue"], ["wed", "Wed"], ["thu", "Thu"], ["fri", "Fri"], ["sat", "Sat"], ["sun", "Sun"]];
let scheduleTimer = null;

function scheduleText(value) {
    const span = document.createElement("span");
    span.textContent = value == null ? "" : String(value);
    return span.innerHTML;
}

function scheduleWhen(iso) {
    if (!iso) return "";
    const when = new Date(iso);
    return when.toLocaleString("en-IN", { day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" });
}

function scheduleStatus(status) {
    const value = status || "not run yet";
    const kind = value === "done" ? "ok" : (value === "failed" || value === "stopped") ? "bad"
        : value === "partly failed" ? "warn" : "info";
    return `<span class="schedule-status schedule-status-${kind}">${scheduleText(value)}</span>`;
}

function setupScheduleForm(jobs) {
    const select = document.getElementById("scheduleJob");
    if (select && !select.options.length) {
        Object.entries(jobs).forEach(([key, label]) => select.add(new Option(label, key)));
    }
    const days = document.getElementById("scheduleDays");
    if (days && !days.querySelector("input")) {
        SCHEDULE_DAYS.forEach(([key, label]) => {
            const item = document.createElement("label");
            item.innerHTML = `<input type="checkbox" value="${key}" checked> ${label}`;
            days.appendChild(item);
        });
    }
}

async function loadSchedules() {
    clearTimeout(scheduleTimer);
    const rows = document.getElementById("scheduleRows");
    const runs = document.getElementById("scheduleRuns");
    const note = document.getElementById("scheduleNote");
    if (!rows) return;
    let data;
    try {
        const response = await fetch("/api/schedules", { cache: "no-store" });
        data = await response.json().catch(() => ({}));
        if (!response.ok) throw new Error(data.detail || "Could not load the schedules.");
    } catch (error) {
        note.textContent = error.message;
        return;
    }
    setupScheduleForm(data.jobs || {});
    addFlowTimers();
    fillFlowTimers(data);
    document.getElementById("scheduleForm").hidden = !data.can_edit;
    note.textContent = data.can_edit ? "" : "Your account cannot add or change timers.";
    rows.innerHTML = data.schedules.length ? data.schedules.map(item => {
        const days = item.days.length === 7 ? "Every day"
            : item.days.map(day => (SCHEDULE_DAYS.find(entry => entry[0] === day) || [day, day])[1]).join(", ");
        const actions = data.can_edit ? `
            <button type="button" class="secondary-button" data-schedule-action="${item.enabled ? "off" : "on"}" data-schedule-id="${item.id}">${item.enabled ? "Pause" : "Turn on"}</button>
            <button type="button" class="secondary-button" data-schedule-action="run-now" data-schedule-id="${item.id}">Run now</button>
            <button type="button" class="secondary-button danger" data-schedule-action="delete" data-schedule-id="${item.id}">Delete</button>` : "";
        return `<tr class="${item.enabled ? "" : "schedule-paused"}">
            <td>${scheduleText(cardTimerName(item.job) || item.label)}${item.enabled ? "" : " <small>(paused)</small>"}</td>
            <td>${scheduleText(item.time)}</td>
            <td>${scheduleText(days)}</td>
            <td>${item.job.startsWith("flow:") ? "Set per step" : item.date_rule === "today" ? "Today" : "Yesterday"}</td>
            <td>${scheduleStatus(item.last_status)}${item.last_run_date && item.last_status ? ` <small>${scheduleText(item.last_run_date)}</small>` : ""}</td>
            <td class="schedule-actions">${actions}</td></tr>`;
    }).join("") : `<tr><td colspan="6">No timers yet.</td></tr>`;
    runs.innerHTML = data.runs.length ? data.runs.map(run => `<tr>
            <td>${scheduleText(scheduleWhen(run.started_at))}</td>
            <td>${scheduleText(cardTimerName(run.job) || run.label)}</td>
            <td>${scheduleText(run.report_date)}</td>
            <td>${scheduleStatus(run.status)}</td>
            <td class="schedule-detail">${scheduleText(run.detail)}</td></tr>`).join("")
        : `<tr><td colspan="5">No scheduled runs yet.</td></tr>`;
    // Keep the page fresh while it is open.
    if (["page-schedule", "page-history"].some(id => document.getElementById(id)?.classList.contains("active"))) {
        scheduleTimer = setTimeout(loadSchedules, 20000);
    }
}

document.getElementById("scheduleForm")?.addEventListener("submit", async event => {
    event.preventDefault();
    const status = document.getElementById("scheduleFormStatus");
    const days = [...document.querySelectorAll("#scheduleDays input:checked")].map(box => box.value);
    status.textContent = "Saving...";
    try {
        const response = await fetch("/api/schedules", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
                job: document.getElementById("scheduleJob").value,
                time: document.getElementById("scheduleTime").value,
                days,
                date_rule: document.getElementById("scheduleDateRule").value
            })
        });
        const data = await response.json().catch(() => ({}));
        if (!response.ok) throw new Error(data.detail || "Could not save the timer.");
        status.textContent = "Timer added. You can see, pause or delete it on the Processing History page.";
        loadSchedules();
    } catch (error) {
        status.textContent = error.message;
    }
});

document.getElementById("scheduleRows")?.addEventListener("click", async event => {
    const button = event.target.closest("[data-schedule-action]");
    if (!button) return;
    const action = button.dataset.scheduleAction;
    const id = button.dataset.scheduleId;
    if (action === "delete" && !window.confirm("Delete this timer?")) return;
    button.disabled = true;
    try {
        const response = await fetch(action === "delete" ? `/api/schedules/${id}` : `/api/schedules/${id}/${action}`,
            { method: action === "delete" ? "DELETE" : "POST" });
        const data = await response.json().catch(() => ({}));
        if (!response.ok) throw new Error(data.detail || "That did not work.");
    } catch (error) {
        document.getElementById("scheduleNote").textContent = error.message;
    }
    loadSchedules();
});


/* ---------- TIMER BOX ON EACH DOWNLOAD CARD ---------- */

// The schedule job a card's button stands for, e.g. "mrobo:stat", "apis:rex:02".
function cardTimerJob(button) {
    if (button.dataset.transactionsProvider) return "apis:" + apiPanelKey(button);
    const provider = button.dataset.downloadSource || button.dataset.purchaseReportExport;
    const operation = button.dataset.providerOperation;
    return provider && ["stat", "export", "purchase"].includes(operation) ? `${provider}:${operation}` : "";
}

function cardTimerName(job) {
    const button = [...document.querySelectorAll(".provider-operations .panel button")].find(b => cardTimerJob(b) === job);
    const title = button?.closest(".panel")?.querySelector("h2")?.textContent || "";
    if (!title) return "";
    if (job.startsWith("apis:")) return title;
    if (job.startsWith("flow:")) return "";
    return (job.startsWith("mrobo:") ? "MROBO " : "RealROBO ") + title;
}

function addCardTimerBoxes() {
    const panels = [];
    // MROBO / RealROBO use one daily flow timer for the whole page (see flowTimer below).
    document.querySelectorAll("#apisContent .panel [data-transactions-provider]").forEach(button => {
        const job = cardTimerJob(button);
        const panel = button.closest(".panel");
        if (!job || !panel || panel.closest(".single-id-panel")) return;
        panels.push([panel, job]);
    });
    const shared = document.querySelector("#apisContent .apis-shared-dates");
    if (shared) panels.push([shared, "apis:all"]);
    panels.forEach(([panel, job]) => {
        let box = panel.querySelector(".card-timer");
        if (box && box.dataset.timerJob === job) return;
        box?.remove();
        box = document.createElement("div");
        box.className = "card-timer";
        box.dataset.timerJob = job;
        box.innerHTML = `
            <div class="card-timer-head"><span aria-hidden="true">⏰</span> ${job === "apis:all" ? "Daily timer for all active APIs" : "Daily timer"}</div>
            <div class="card-timer-row">
                <input type="time" class="form-select" aria-label="Time">
                <select class="form-select" aria-label="Report date">
                    <option value="yesterday">Yesterday's date</option>
                    <option value="today">Today's date</option>
                </select>
            </div>
            <div class="card-timer-row">
                <button type="button" class="secondary-button" data-card-timer="save">Set timer</button>
                <button type="button" class="secondary-button danger" data-card-timer="remove" hidden>Remove</button>
            </div>
            <p class="card-timer-status" role="status" aria-live="polite"></p>`;
        box.addEventListener("click", event => {
            const action = event.target.closest("[data-card-timer]")?.dataset.cardTimer;
            if (action) saveCardTimer(box, action);
        });
        panel.appendChild(box);
    });
}

function fillCardTimers(data) {
    const byJob = {};
    (data.schedules || []).forEach(item => (byJob[item.job] = byJob[item.job] || []).push(item));
    document.querySelectorAll(".card-timer").forEach(box => {
        const list = byJob[box.dataset.timerJob] || [];
        const timer = list[0];
        const time = box.querySelector("input[type=time]");
        const rule = box.querySelector("select");
        const status = box.querySelector(".card-timer-status");
        box.dataset.timerIds = list.map(item => item.id).join(",");
        time.value = timer ? timer.time : "";
        rule.value = timer ? timer.date_rule : "yesterday";
        box.classList.toggle("is-set", Boolean(timer && timer.enabled));
        box.querySelector('[data-card-timer="remove"]').hidden = !timer || !data.can_edit;
        box.querySelector('[data-card-timer="save"]').hidden = !data.can_edit;
        time.disabled = rule.disabled = !data.can_edit;
        let text = "No timer set.";
        if (timer) {
            text = timer.enabled ? `Runs every day at ${timer.time}` : `Paused (set for ${timer.time})`;
            if (timer.days.length !== 7) text = `${timer.enabled ? "Runs" : "Paused:"} at ${timer.time} on ${timer.days.join(", ")}`;
            if (timer.last_status) text += ` · last run: ${timer.last_status}`;
            if (list.length > 1) text += ` · ${list.length - 1} more on the Schedule page`;
        }
        status.textContent = text;
    });
}

async function loadCardTimers() {
    addCardTimerBoxes();
    try {
        const response = await fetch("/api/schedules", { cache: "no-store" });
        const data = await response.json().catch(() => ({}));
        if (!response.ok) throw new Error(data.detail || "Could not load the timers.");
        fillCardTimers(data);
        fillFlowTimers(data);
    } catch (error) {
        document.querySelectorAll(".card-timer-status").forEach(status => (status.textContent = error.message));
    }
}

async function saveCardTimer(box, action) {
    const status = box.querySelector(".card-timer-status");
    const time = box.querySelector("input[type=time]").value;
    try {
        let response;
        if (action === "save") {
            if (!time) throw new Error("Choose a time first.");
            response = await fetch("/api/schedules/card", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ job: box.dataset.timerJob, time, date_rule: box.querySelector("select").value })
            });
        } else {
            const id = (box.dataset.timerIds || "").split(",")[0];
            if (!id) return;
            response = await fetch(`/api/schedules/${id}`, { method: "DELETE" });
        }
        const data = await response.json().catch(() => ({}));
        if (response.status === 404 && data.detail === "Not Found") {
            throw new Error("The hub is still running the old version. Close run.bat, open it again, then refresh this page.");
        }
        if (!response.ok) throw new Error(data.detail || "That did not work.");
    } catch (error) {
        status.textContent = error.message;
        return;
    }
    loadCardTimers();
}


/* ---------- ONE DAILY TIMER FOR MROBO + REALROBO ---------- */
// Steps run one after another: each starts when the one before it has finished.

const PURCHASE_UPDATE_JOBS_URL = "/api/providers/purchase-update/jobs/";
const FLOW_STEPS = [["update", "Update Purchase", false], ["stat", "Statistics", true],
    ["purchase", "Purchase Report", true], ["export", "Export Report", true]];

// One combined timer for both portals, shown on the MROBO and the RealROBO page.
// Fixed order: MROBO update, RealROBO update, a wait, MROBO's 3 sheets, RealROBO's 3 sheets.
const ROBO_FLOW_ROWS = [
    ["mrobo", "update"], ["realrobo", "update"], ["wait", "wait"],
    ["mrobo", "stat"], ["mrobo", "purchase"], ["mrobo", "export"],
    ["realrobo", "stat"], ["realrobo", "purchase"], ["realrobo", "export"]];
const ROBO_FLOW_DEFAULT_WAIT = 20;
const ROBO_DOWNLOAD_COLUMNS = [["stat", "Statistics"], ["purchase", "Purchase"], ["export", "Export"]];

function roboStepKey(step) {
    return step.operation === "wait" ? "wait" : `${step.provider}:${step.operation}`;
}

function roboRowLabel(provider, operation) {
    return `${provider === "mrobo" ? "MROBO" : "RealROBO"} ${FLOW_STEPS.find(entry => entry[0] === operation)?.[1] || operation}`;
}

function addFlowTimers() {
    ["schedule"].forEach(pageName => {
        const page = document.getElementById("page-" + pageName);
        if (!page || page.querySelector(".flow-timer")) return;
        const panel = document.createElement("div");
        panel.className = "panel flow-timer flow-card";
        panel.dataset.flowProvider = "robo";
        const dateSelect = (key, label) => `<select class="form-select flow-date" data-flow-date="${key}" aria-label="${label} date">
            <option value="yesterday">Yesterday</option><option value="today">Today</option></select>`;
        const updateCheck = provider => {
            const key = `${provider}:update`;
            return `<label class="flow-check" data-robo-row="${key}"><input type="checkbox" data-flow-step="${key}" checked>
                <span>${provider === "mrobo" ? "MROBO" : "RealROBO"}</span></label>`;
        };
        const downloadRow = provider => `<div class="flow-grid-row">
            <div class="flow-grid-name">${provider === "mrobo" ? "MROBO" : "RealROBO"}</div>
            ${ROBO_DOWNLOAD_COLUMNS.map(([operation, title]) => {
                const key = `${provider}:${operation}`;
                const label = roboRowLabel(provider, operation);
                return `<div class="flow-cell" data-robo-row="${key}">
                    <label class="flow-check"><input type="checkbox" data-flow-step="${key}" checked><span class="flow-cell-title">${title}</span></label>
                    ${dateSelect(key, label)}</div>`;
            }).join("")}</div>`;
        panel.innerHTML = `
            <div class="flow-card-head">
                <div class="flow-card-title">
                    <span class="flow-card-icon" aria-hidden="true">⏰</span>
                    <div><h2>Daily auto-run</h2><p>MROBO + RealROBO, every day, each step after the one before it finishes.</p></div>
                </div>
                <div class="flow-card-when">
                    <span class="flow-chip" data-flow-chip>Not set</span>
                    <label class="flow-time-field"><span>Start time</span><input type="time" class="form-select" data-flow-time></label>
                </div>
            </div>
            <ol class="flow-stages">
                <li class="flow-stage">
                    <span class="flow-stage-num">1</span>
                    <div class="flow-stage-body">
                        <div class="flow-stage-head"><h3>Update purchase</h3><span>MROBO first, then RealROBO · no date needed</span></div>
                        <div class="flow-checks">${updateCheck("mrobo")}${updateCheck("realrobo")}</div>
                    </div>
                </li>
                <li class="flow-stage">
                    <span class="flow-stage-num">2</span>
                    <div class="flow-stage-body">
                        <div class="flow-stage-head"><h3>Wait</h3><span>gives the portals time to finish updating · 0 = no wait</span></div>
                        <div class="flow-wait" data-robo-row="wait">
                            <input type="number" min="0" max="120" step="1" class="form-select flow-wait-input" data-flow-wait
                                value="${ROBO_FLOW_DEFAULT_WAIT}" aria-label="Minutes to wait"><span>minutes</span>
                        </div>
                    </div>
                </li>
                <li class="flow-stage">
                    <span class="flow-stage-num">3</span>
                    <div class="flow-stage-body">
                        <div class="flow-stage-head"><h3>Download sheets</h3><span>MROBO's 3 sheets, then RealROBO's 3 · choose the report date for each</span></div>
                        <div class="flow-grid">${downloadRow("mrobo")}${downloadRow("realrobo")}</div>
                    </div>
                </li>
            </ol>
            <div class="flow-card-foot">
                <p class="flow-timer-status" role="status" aria-live="polite"></p>
                <div class="flow-timer-actions">
                    <button type="button" class="secondary-button danger" data-flow-action="remove" hidden>Remove</button>
                    <button type="button" class="secondary-button" data-flow-action="pause" hidden>Pause</button>
                    <button type="button" class="secondary-button danger" data-flow-action="stop" hidden>Stop now</button>
                    <button type="button" class="secondary-button" data-flow-action="run-now" hidden>Run now</button>
                    <button type="button" class="primary-button" data-flow-action="save">Save timer</button>
                </div>
            </div>
            <div class="flow-extra">
                <div class="flow-extra-head">
                    <span class="flow-card-icon small" aria-hidden="true">＋</span>
                    <div><h3>Add a single timer</h3><p>One download at its own time, for example All APIs. See or change them in Processing History.</p></div>
                </div>
            </div>`;
        panel.addEventListener("click", event => {
            const action = event.target.closest("[data-flow-action]")?.dataset.flowAction;
            if (action) flowTimerAction(panel, action);
        });
        // The Schedule page refreshes every 20 s: don't overwrite what is being typed.
        panel.addEventListener("input", event => {
            if (!event.target.closest(".flow-extra")) panel.dataset.dirty = "1";
        });
        page.querySelector(".page-heading").after(panel);
        // "Add a timer" lives inside this card now.
        const form = document.getElementById("scheduleForm");
        if (form) {
            form.classList.remove("panel");
            form.querySelector("h2")?.remove();
            panel.querySelector(".flow-extra").append(form);
        }
    });
}

function fillFlowTimers(data) {
    document.querySelectorAll(".flow-timer").forEach(panel => {
        const timer = (data.schedules || []).find(item => item.job === "flow:" + panel.dataset.flowProvider);
        panel.dataset.timerId = timer ? timer.id : "";
        panel.dataset.enabled = timer && timer.enabled ? "1" : "";
        if (!panel.dataset.dirty) panel.querySelector("[data-flow-time]").value = timer ? timer.time : "";
        const steps = timer && timer.steps ? Object.fromEntries(timer.steps.map(step => [roboStepKey(step), step])) : null;
        if (!panel.dataset.dirty) ROBO_FLOW_ROWS.forEach(([provider, operation]) => {
            if (operation === "wait") {
                panel.querySelector("[data-flow-wait]").value = steps ? (steps.wait ? steps.wait.minutes : 0) : ROBO_FLOW_DEFAULT_WAIT;
                return;
            }
            const key = `${provider}:${operation}`;
            panel.querySelector(`[data-flow-step="${key}"]`).checked = steps ? Boolean(steps[key]) : true;
            const date = panel.querySelector(`[data-flow-date="${key}"]`);
            if (date) date.value = steps && steps[key] ? steps[key].date_rule : "yesterday";
        });
        panel.querySelectorAll("input, select").forEach(field => (field.disabled = !data.can_edit));
        panel.querySelector('[data-flow-action="save"]').hidden = !data.can_edit;
        ["pause", "run-now", "remove"].forEach(action =>
            (panel.querySelector(`[data-flow-action="${action}"]`).hidden = !timer || !data.can_edit));
        panel.querySelector('[data-flow-action="pause"]').textContent = timer && timer.enabled ? "Pause" : "Turn on";
        panel.classList.toggle("is-set", Boolean(timer && timer.enabled));
        const chip = panel.querySelector("[data-flow-chip]");
        if (chip) {
            chip.textContent = !timer ? "Not set" : timer.enabled ? `Active · ${timer.time}` : "Paused";
            chip.dataset.state = !timer ? "none" : timer.enabled ? "on" : "off";
        }
        let text = data.can_edit ? "No timer set. Choose a start time and press Save timer."
            : "No timer set. Your account cannot set timers.";
        if (timer) {
            text = timer.enabled ? `Runs every day at ${timer.time}.` : `Paused (set for ${timer.time}).`;
            if (timer.last_status) text += ` Last run: ${timer.last_status}${timer.last_detail ? " - " + timer.last_detail.slice(0, 300) + (timer.last_detail.length > 300 ? "..." : "") : ""}`;
        }
        panel.querySelector(".flow-timer-status").textContent = text;
    });
}

async function flowTimerAction(panel, action) {
    const status = panel.querySelector(".flow-timer-status");
    const id = panel.dataset.timerId;
    let url, options;
    if (action === "save") {
        const time = panel.querySelector("[data-flow-time]").value;
        const steps = ROBO_FLOW_ROWS.filter(([provider, operation]) => operation !== "wait"
                && panel.querySelector(`[data-flow-step="${provider}:${operation}"]`).checked)
            .map(([provider, operation]) => ({ provider, operation,
                date_rule: panel.querySelector(`[data-flow-date="${provider}:${operation}"]`)?.value || "yesterday" }));
        const wait = Number(panel.querySelector("[data-flow-wait]").value || 0);
        if (!time) { status.textContent = "Choose a start time first."; return; }
        if (!steps.length) { status.textContent = "Tick at least one step."; return; }
        if (!Number.isInteger(wait) || wait < 0 || wait > 120) { status.textContent = "Wait must be 0 to 120 whole minutes."; return; }
        steps.push({ operation: "wait", minutes: wait });
        url = "/api/schedules/flow/" + panel.dataset.flowProvider;
        options = { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ time, steps }) };
    } else if (action === "stop") {
        url = "/api/schedules/stop"; options = { method: "POST" };
    } else if (!id) {
        return;
    } else if (action === "remove") {
        if (!window.confirm("Remove this daily timer?")) return;
        url = `/api/schedules/${id}`; options = { method: "DELETE" };
    } else {
        const verb = action === "pause" ? (panel.dataset.enabled ? "off" : "on") : "run-now";
        url = `/api/schedules/${id}/${verb}`; options = { method: "POST" };
    }
    status.textContent = "Saving...";
    try {
        const response = await fetch(url, options);
        const data = await response.json().catch(() => ({}));
        if (response.status === 404 && data.detail === "Not Found") {
            throw new Error("The hub is still running the old version. Close run.bat, open it again, then refresh this page.");
        }
        if (!response.ok) throw new Error(data.detail || "That did not work.");
    } catch (error) {
        status.textContent = error.message;
        return;
    }
    if (action === "save" || action === "remove") delete panel.dataset.dirty;
    await loadSchedules();
    if (action === "run-now") status.textContent = "Starting... each step shows its progress in a few seconds.";
    if (action === "stop") status.textContent = "Stopping the current run...";
    pollFlowLive();
}

// Live view of a timer run on the MROBO / RealROBO page: step states in the timer panel,
// and the running step's per-ID results in the same Live summary as a button download.
let flowLiveTimer = null;
let flowLiveLast = null;
let flowWasRunning = false;

function flowStepBadge(state) {
    return { done: "✓ done", failed: "✗ failed", running: "● running", skipped: "– skipped", waiting: "waiting" }[state] || state;
}

async function pollFlowLive() {
    clearTimeout(flowLiveTimer);
    const pageOpen = ["page-schedule", "page-provider-mrobo", "page-provider-realrobo", "page-provider-apis"]
        .some(id => document.getElementById(id)?.classList.contains("active"));
    if (!pageOpen) return;
    let current = null;
    try {
        const response = await fetch("/api/schedules/live", { cache: "no-store" });
        if (response.ok) current = (await response.json()).current;
    } catch {}
    renderApiTimerLive(current);
    document.querySelectorAll(".flow-timer").forEach(panel => {
        const mine = current && current.job === "flow:" + panel.dataset.flowProvider;
        panel.querySelector('[data-flow-action="stop"]').hidden = !mine;
        panel.classList.toggle("is-running", Boolean(mine));
        ROBO_FLOW_ROWS.forEach(([provider, operation]) => {
            const key = operation === "wait" ? "wait" : `${provider}:${operation}`;
            const item = panel.querySelector(`[data-robo-row="${key}"]`);
            let badge = item.querySelector(".flow-step-state");
            const step = mine ? current.steps.find(entry => roboStepKey(entry) === key) : null;
            if (!step) { badge?.remove(); return; }
            if (!badge) {
                badge = document.createElement("span");
                badge.className = "flow-step-state";
                item.appendChild(badge);
            }
            badge.dataset.state = step.state;
            badge.textContent = flowStepBadge(step.state) + (step.date ? ` · ${step.date.split("-").reverse().join("-")}` : "")
                + (step.operation === "wait" && step.state === "running" && step.detail ? ` · ${step.detail}` : "");
            badge.title = step.detail || "";
        });
        if (mine) {
            const running = current.steps.find(entry => entry.state === "running");
            panel.querySelector(".flow-timer-status").textContent = !running ? "Running now..."
                : running.operation === "wait" ? `Waiting before the downloads: ${running.detail || ""}`
                : `Running now: ${roboRowLabel(running.provider, running.operation)}`;
        }
    });
    // Per-ID live results of the running step (any timer run, also single downloads from the Schedule page).
    if (current && current.job_id) {
        const step = current.steps.find(entry => entry.state === "running");
        const page = document.getElementById("page-provider-" + (step?.provider || ""));
        const panel = page?.querySelector(".provider-operations .panel");
        if (step && panel && page.classList.contains("active")) {
            const url = current.kind === "update"
                ? PURCHASE_UPDATE_JOBS_URL + encodeURIComponent(current.job_id)
                : "/api/providers/downloads/jobs/" + encodeURIComponent(current.job_id);
            try {
                const response = await fetch(url, { cache: "no-store" });
                const job = await response.json().catch(() => ({}));
                noteJobTimes(job);
                if (response.ok) {
                    const name = (step.provider === "mrobo" ? "MROBO " : "RealROBO ")
                        + (FLOW_STEPS.find(entry => entry[0] === step.operation)?.[1] || step.operation);
                    if (flowLiveLast !== current.job_id) clearProviderAccountResults(panel);
                    flowLiveLast = current.job_id;
                    renderProviderAccountResults(panel, Array.isArray(job.accounts) ? job.accounts : [], current.job_id,
                        name + " (timer)", current.kind === "update" ? providerUpdateResultColumns : providerDownloadResultColumns,
                        job.status || "running");
                }
            } catch {}
        }
    }
    await timerRunPopups(current);
    if (document.getElementById("page-schedule")?.classList.contains("active")) await renderScheduleLive(current);
    if (!current && flowWasRunning) {
        flowLiveLast = null;
        loadCardTimers();  // run ended: show its result on the timer panel
        if (document.getElementById("page-schedule")?.classList.contains("active")) loadSchedules();
    }
    flowWasRunning = Boolean(current);
    flowLiveTimer = setTimeout(pollFlowLive, current ? 2000 : 5000);
}


/* ---------- USERS ON THE ADMIN DASHBOARD (what manage_users.bat does) ---------- */
function adminEsc(value) {
    return String(value ?? "").replace(/[&<>"']/g, ch => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[ch]);
}

async function loadAdminUsers(message = "") {
    const rows = document.getElementById("adminUsersRows");
    const status = document.getElementById("adminUsersStatus");
    if (!rows) return;
    let users;
    try {
        const response = await fetch("/api/admin/users", { cache: "no-store" });
        const data = await response.json().catch(() => ({}));
        if (response.status === 404) throw new Error("Close run.bat, open it again, then refresh this page to manage users here.");
        if (!response.ok) throw new Error(data.detail || "Could not load the users.");
        users = data.users || [];
    } catch (error) {
        rows.innerHTML = `<tr><td colspan="6">${adminEsc(error.message)}</td></tr>`;
        return;
    }
    status.textContent = message;
    const me = (hubUser?.username || "").toLowerCase();
    const waiting = users.filter(user => user.waiting).length;
    const pending = document.getElementById("adminUsersPending");
    pending.hidden = !waiting;
    pending.textContent = `${waiting} waiting for approval`;
    rows.innerHTML = users.length ? users.map(user => {
        const self = user.username.toLowerCase() === me;
        const state = user.waiting ? ["waiting", "Waiting for approval"] : user.active ? ["on", "On"] : ["off", "Off"];
        const last = user.last_login ? new Date(user.last_login).toLocaleString("en-IN", { day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" }) : "Never";
        const toggle = self ? "" : user.waiting
            ? `<button type="button" class="primary-button" data-user-act="approve">Approve</button>`
            : `<button type="button" class="secondary-button${user.active ? " danger" : ""}" data-user-act="${user.active ? "off" : "on"}">${user.active ? "Turn off" : "Turn on"}</button>`;
        return `<tr data-user="${adminEsc(user.username)}" class="${user.waiting ? "is-waiting" : ""}${!user.active && !user.waiting ? " is-off" : ""}">
            <td><strong>${adminEsc(user.display_name || user.username)}</strong><small>${adminEsc(user.username)}${self ? " · you" : ""}</small></td>
            <td><div class="admin-user-email"><input type="email" class="form-select" value="${adminEsc(user.email)}" placeholder="name@example.com" data-user-email aria-label="Email for ${adminEsc(user.username)}"><button type="button" class="secondary-button" data-user-act="email">Save</button></div></td>
            <td><select class="form-select" data-user-role ${self ? "disabled" : ""} aria-label="Role for ${adminEsc(user.username)}">
                <option value="employee" ${user.role === "employee" ? "selected" : ""}>Employee</option>
                <option value="admin" ${user.role === "admin" ? "selected" : ""}>Admin</option></select></td>
            <td><span class="admin-user-state" data-state="${state[0]}">${state[1]}</span>${user.locked ? '<small>Locked after wrong passwords</small>' : ""}</td>
            <td>${adminEsc(last)}</td>
            <td><div class="admin-user-actions">${toggle}<button type="button" class="secondary-button" data-user-act="password">Reset password</button></div>
                <div class="admin-user-password" hidden>
                    <input type="password" class="form-select" data-user-password placeholder="New password (10+ letters and numbers)" autocomplete="new-password" aria-label="New password">
                    <label><input type="checkbox" data-user-two-step> Also reset 2-step</label>
                    <button type="button" class="primary-button" data-user-act="password-save">Set password</button>
                </div></td></tr>`;
    }).join("") : `<tr><td colspan="6">No users yet.</td></tr>`;
}

async function changeAdminUser(username, change, doneText) {
    const status = document.getElementById("adminUsersStatus");
    status.textContent = "Saving…";
    try {
        const response = await fetch("/api/admin/users/" + encodeURIComponent(username), {
            method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(change) });
        const data = await response.json().catch(() => ({}));
        if (!response.ok) throw new Error(data.detail || "That did not work.");
        await loadAdminUsers(doneText);
        showPopupCard(username, doneText);
    } catch (error) {
        status.textContent = error.message;
    }
}

document.getElementById("adminUsersRows")?.addEventListener("click", event => {
    const button = event.target.closest("[data-user-act]");
    const row = event.target.closest("tr[data-user]");
    if (!button || !row) return;
    const username = row.dataset.user;
    const act = button.dataset.userAct;
    if (act === "approve" || act === "on") changeAdminUser(username, { active: true }, `${username} is turned on and can sign in now.`);
    else if (act === "off") {
        if (window.confirm(`Turn off ${username}? They are signed out straight away.`)) changeAdminUser(username, { active: false }, `${username} is turned off.`);
    } else if (act === "email") changeAdminUser(username, { email: row.querySelector("[data-user-email]").value.trim() }, `Email saved for ${username}.`);
    else if (act === "password") {
        const box = row.querySelector(".admin-user-password");
        box.hidden = !box.hidden;
        if (!box.hidden) box.querySelector("input").focus();
    } else if (act === "password-save") {
        const password = row.querySelector("[data-user-password]").value;
        if (password.length < 10) { document.getElementById("adminUsersStatus").textContent = "The new password needs at least 10 characters, with letters and numbers."; return; }
        changeAdminUser(username, { password, reset_two_step: row.querySelector("[data-user-two-step]").checked },
            `New password set for ${username}. Give it to them in person; they are signed out everywhere.`);
    }
});

document.getElementById("adminUsersRows")?.addEventListener("change", event => {
    const select = event.target.closest("[data-user-role]");
    const row = event.target.closest("tr[data-user]");
    if (select && row) changeAdminUser(row.dataset.user, { role: select.value }, `${row.dataset.user} is now ${select.value === "admin" ? "an admin" : "an employee"}.`);
});


/* ---------- POP-UPS FOR A TIMER RUN ---------- */
// Same pop-ups as a button download: one per ID as it finishes, then one when the
// step's centralized file is made (or the step failed).
let timerPopupJob = null;  // { jobId, kind, label, seen }

function timerJobUrl(kind, jobId) {
    return kind === "update" ? PURCHASE_UPDATE_JOBS_URL + encodeURIComponent(jobId)
        : "/api/providers/downloads/jobs/" + encodeURIComponent(jobId);
}

function timerPopupAccounts(entry, accounts) {
    if (!entry.pending) entry.pending = new Map();
    (accounts || []).forEach(account => idPopupStep(entry, entry.label, account));
}

async function timerRunPopups(current) {
    const jobId = current && current.job_id;
    if (timerPopupJob && timerPopupJob.jobId !== jobId) {
        // The step ended: its last IDs, then the closing pop-up.
        const entry = timerPopupJob;
        timerPopupJob = null;
        try {
            const response = await fetch(timerJobUrl(entry.kind, entry.jobId), { cache: "no-store" });
            const job = await response.json().catch(() => ({}));
            noteJobTimes(job);
            if (response.ok) {
                const accounts = Array.isArray(job.accounts) ? job.accounts : [];
                timerPopupAccounts(entry, accounts);
                flushIdPopups(entry, entry.label);
                if (job.status === "completed" || job.status === "done" || job.status === "success") {
                    showCentralizedPopup(entry.label + (entry.kind === "update" ? "" : " (timer)"), accounts);
                } else {
                    showPopupCard(`${entry.label} · ${job.status || "Failed"}`, job.detail || "Not completed.", true, true);
                }
            }
        } catch {}
    }
    if (!jobId) return;
    if (!timerPopupJob) {
        const step = current.steps.find(entry => entry.state === "running");
        if (!step) return;
        timerPopupJob = {
            jobId, kind: current.kind, seen: new Map(),
            label: scheduleStepName(step) + (step.date ? " " + step.date.split("-").reverse().join("-") : "")
        };
    }
    try {
        const response = await fetch(timerJobUrl(timerPopupJob.kind, jobId), { cache: "no-store" });
        const job = await response.json().catch(() => ({}));
        noteJobTimes(job);
        if (response.ok && timerPopupJob) {
            if (!timerPopupJob.primed) {
                // Page opened partway through a step: don't pop up the IDs that finished before.
                timerPopupJob.primed = true;
                (job.accounts || []).forEach(account => {
                    const status = String(account.status || "").trim().toUpperCase();
                    if (account.account && status) timerPopupJob.seen.set(String(account.account), status);
                });
            } else {
                timerPopupAccounts(timerPopupJob, job.accounts);
            }
        }
    } catch {}
}


/* ---------- LIVE SUMMARY OF A TIMER RUN ON THE SCHEDULE PAGE ---------- */
// One summary per step, listed one under the other, like on the MROBO / RealROBO pages.
// Steps stay listed after they finish, until the next timer run starts.
let scheduleLive = { runKey: null, steps: {} };

function scheduleStepName(step) {
    if (step.provider === "mrobo" || step.provider === "realrobo") return roboRowLabel(step.provider, step.operation);
    return String(step.provider || "").toUpperCase() + (step.account ? ` ID ${step.account}` : "") + " transactions";
}

async function renderScheduleLive(current) {
    const page = document.getElementById("page-schedule");
    let box = document.getElementById("scheduleLiveSummary");
    if (!box) {
        box = document.createElement("div");
        box.id = "scheduleLiveSummary";
        box.className = "schedule-live-summary";
        const anchor = page.querySelector(".flow-timer") || page.querySelector(".page-heading");
        anchor.after(box);
    }
    if (current) {
        const runKey = `${current.schedule_id}:${current.started_at}`;
        if (scheduleLive.runKey !== runKey) {  // a new run: drop the last run's summaries
            scheduleLive = { runKey, steps: {} };
            box.replaceChildren();
        }
        const index = current.steps.findIndex(step => step.state === "running");
        if (index >= 0 && current.job_id && !scheduleLive.steps[index]) {
            const step = current.steps[index];
            const host = document.createElement("div");
            host.className = "schedule-live-step";
            box.append(host);
            scheduleLive.steps[index] = {
                jobId: current.job_id, kind: current.kind, host, final: false,
                name: `${index + 1}. ${scheduleStepName(step)}${step.date ? " · " + step.date.split("-").reverse().join("-") : ""}`
            };
        }
    }
    for (const entry of Object.values(scheduleLive.steps)) {
        if (entry.final) continue;
        const url = entry.kind === "update"
            ? PURCHASE_UPDATE_JOBS_URL + encodeURIComponent(entry.jobId)
            : "/api/providers/downloads/jobs/" + encodeURIComponent(entry.jobId);
        try {
            const response = await fetch(url, { cache: "no-store" });
            const job = await response.json().catch(() => ({}));
            noteJobTimes(job);
            if (!response.ok) { entry.final = true; continue; }
            const state = job.status || "running";
            renderProviderAccountResults(entry.host, Array.isArray(job.accounts) ? job.accounts : [], entry.jobId,
                entry.name, entry.kind === "update" ? providerUpdateResultColumns : providerDownloadResultColumns, state);
            if (state !== "running") entry.final = true;
        } catch {}
    }
}


/* ---------- LIVE SUMMARY OF A TIMER RUN ON THE APIS PAGE ---------- */

function apiTimerName(provider, account) {
    const buttons = [...document.querySelectorAll(`#apisContent [data-transactions-provider="${CSS.escape(provider)}"]`)];
    const pick = account ? buttons.find(b => (b.dataset.transactionsAccount || "01") === account) : buttons[0];
    const title = pick?.closest(".panel")?.querySelector("h2")?.textContent || provider.toUpperCase();
    return !account && buttons.length > 1 ? title + " (all IDs)" : title;
}

let apiTimerJobRows = {};  // step index -> per-ID rows of that step's job

async function renderApiTimerLive(current) {
    const content = document.getElementById("apisContent");
    if (!content) return;
    let box = document.getElementById("apiTimerLive");
    const mine = current && String(current.job || "").startsWith("apis:");
    if (!mine) {
        if (box && box.dataset.running === "true") {  // run just ended: keep the last view, marked finished
            box.dataset.running = "false";
            box.querySelector(".provider-summary-chip").textContent = "Finished";
            box.querySelector(".provider-summary-chip").dataset.state = "saved";
            box.querySelector(".apis-progress").dataset.state = "saved";
            const ended = box.dataset.startedAt && liveTimesLine(box.dataset.startedAt, new Date(), false);
            if (ended) box.querySelector(".live-times")?.replaceWith(ended);
        }
        return;
    }
    if (!box) {
        box = document.createElement("section");
        box.id = "apiTimerLive";
        box.className = "panel api-timer-live provider-live-summary";
        (content.querySelector(".apis-shared-dates") || content.firstElementChild)?.after(box);
    }
    box.dataset.running = "true";
    box.dataset.startedAt = current.started_at || "";
    const running = current.steps.findIndex(step => step.state === "running");
    if (running >= 0 && current.job_id) {
        try {
            const response = await fetch("/api/providers/downloads/jobs/" + encodeURIComponent(current.job_id), { cache: "no-store" });
            if (response.ok) apiTimerJobRows[running] = (await response.json()).accounts || [];
        } catch {}
    }
    const done = current.steps.filter(step => step.state === "done").length;
    const failed = current.steps.filter(step => step.state === "failed" || step.state === "skipped").length;
    const total = current.steps.length;
    const rows = current.steps.map((step, index) => {
        const ids = apiTimerJobRows[index] || [];
        const idText = ids.length ? ids.map(row => `${row.account}: ${row.status}${row.rows ? " (" + row.rows + " rows)" : ""}`).join(", ") : "";
        const detail = step.state === "running" ? (idText || "Working...") : (step.detail || idText);
        return `<tr><td>${index + 1}</td><td>${scheduleText(apiTimerName(step.provider, step.account))}</td>
            <td>${scheduleText((step.date || "").split("-").reverse().join("-"))}</td>
            <td><span class="flow-step-state" data-state="${step.state}">${flowStepBadge(step.state)}</span></td>
            <td>${liveTime(step.started_at) || "–"}</td><td>${liveTime(step.finished_at) || "–"}</td>
            <td class="schedule-detail">${scheduleText(detail)}</td></tr>`;
    }).join("");
    box.innerHTML = `
        <div class="apis-summary-head">
            <h3>${scheduleText(current.label || "APIs")} (timer) <span class="provider-summary-chip" data-state="running">Live summary</span></h3>
            <div class="apis-summary-stats"><span><b>${done}</b> done</span><span><b>${failed}</b> failed</span><span><b>${total}</b> total</span>
            <button type="button" class="secondary-button danger" id="apiTimerStop">Stop now</button></div>
        </div>
        <div class="apis-progress provider-progress-bar" data-state="running"><span style="width:${total ? Math.round((done + failed) / total * 100) : 0}%"></span></div>
        ${liveTimesLine(current.started_at, null, true)?.outerHTML || ""}
        <div class="table-responsive"><table class="schedule-table">
            <thead><tr><th>#</th><th>API</th><th>Date</th><th>Status</th><th>Start</th><th>End</th><th>Details</th></tr></thead>
            <tbody>${rows}</tbody></table></div>`;
    box.querySelector("#apiTimerStop").onclick = async () => {
        await fetch("/api/schedules/stop", { method: "POST" });
        pollFlowLive();
    };
}


// ---------- Bot Chrome badge: checked every 15 s; click it to open the bot Chrome when it is closed ----------
function setBotChromeBadge(state, word, tip) {
    const badge = document.getElementById("chromeBadge");
    if (!badge) return;
    badge.dataset.ready = state;
    badge.dataset.clickable = String(state === "false");
    badge.querySelector(".cb-state").textContent = word;
    badge.title = tip;
}
async function checkBotChrome() {
    try {
        const response = await fetch("/api/chrome", { cache: "no-store" });
        if (!response.ok) throw new Error();
        if ((await response.json()).ready) {
            setBotChromeBadge("true", "Ready", "The minimized Chrome the bots use is open.");
        } else {
            setBotChromeBadge("false", "Closed", "The bots' Chrome is closed. Click to open it (it is also opened when a download starts).");
        }
    } catch {
        setBotChromeBadge("unknown", "Restart", "Could not check the bot Chrome. Close the Hub and start run.bat again.");
    }
}
document.addEventListener("DOMContentLoaded", () => {
    const badge = document.getElementById("chromeBadge");
    if (!badge) return;
    badge.addEventListener("click", async () => {
        if (badge.dataset.ready !== "false") return;
        badge.disabled = true;
        setBotChromeBadge("unknown", "Opening…", "Opening the bot Chrome…");
        try {
            const response = await fetch("/api/chrome/open", { method: "POST", cache: "no-store" });
            const result = await response.json().catch(() => ({}));
            if (!response.ok) showPopupCard("Bot Chrome", result.detail || "Could not open the bot Chrome.", true);
        } finally {
            badge.disabled = false;
            checkBotChrome();
        }
    });
    checkBotChrome();
    setInterval(checkBotChrome, 15000);
});
