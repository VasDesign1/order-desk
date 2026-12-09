// ============================================================
// desk.js — the Order Desk page around the two tabs.
// order-inbox.js and ai-bot.js are straight copies of the files in
// the Sales Tool repo. They expect the page to provide the sign-in,
// the Wiise and SharePoint settings and a few small helpers; this
// file provides exactly those, under the same names.
// ============================================================

// ---- Wiise (Business Central) and SharePoint: same settings as the Sales Tool ----
const BC_CONFIG = {
    clientId:    "d3cafbe8-5c68-49c1-aa8d-79ccb834868e",
    tenantId:    "68c88731-a731-4307-bb12-28557affd0ca",
    environment: "Production",
    companyName: "VICAIR Pty Ltd",
};
const BC_TENANT_DOMAIN = "VicAirPtyLtd.onmicrosoft.com";
const BC_API_BASE = "https://api.businesscentral.dynamics.com/v2.0/" + BC_TENANT_DOMAIN + "/" + BC_CONFIG.environment;
const BC_API_URL  = BC_API_BASE + "/api/v2.0";
const BC_ODATA_URL = BC_API_BASE + "/ODataV4";
const BC_SCOPES   = ["https://api.businesscentral.dynamics.com/.default"];
// The same SharePoint folder as the Sales Tool, so the history, rule books and catalogue are shared.
const SP_CONFIG = {
    host:   "vicairptyltd.sharepoint.com",
    folder: "Vic Air Shared Docs Folder/03.0 Corporate/3.05 IT and Communications/bc-tools/sales-tool",
};
const GRAPH_SCOPES = ["https://graph.microsoft.com/Files.ReadWrite.All"];
const GRAPH_API = "https://graph.microsoft.com/v1.0";

// Trial: one user for now, the same rule as the two tabs in the Sales Tool.
const RESTRICTED_NAV_OWNER = "faiko@vicair.com.au";

// ---- Sign-in (MSAL). The return address is the site root, the same one the Sales Tool uses. ----
let bcMsalInstance = null, bcAccessToken = null;
function initMsal() {
    if (bcMsalInstance) return;
    bcMsalInstance = new msal.PublicClientApplication({
        auth: { clientId: BC_CONFIG.clientId, authority: "https://login.microsoftonline.com/" + BC_CONFIG.tenantId, redirectUri: window.location.origin },
        cache: { cacheLocation: "sessionStorage" }
    });
}
async function bcGetToken() {
    initMsal();
    const accounts = bcMsalInstance.getAllAccounts();
    if (accounts.length > 0) {
        try {
            const result = await bcMsalInstance.acquireTokenSilent({ scopes: BC_SCOPES, account: accounts[0] });
            bcAccessToken = result.accessToken; return result.accessToken;
        } catch (e) { /* fall through */ }
    }
    const result = await bcMsalInstance.loginPopup({ scopes: BC_SCOPES });
    bcAccessToken = result.accessToken; return result.accessToken;
}
function normalizeSignInName(u) {
    u = (u || "").toLowerCase();
    const ext = u.indexOf("#ext#");
    if (ext > 0) { const local = u.slice(0, ext); const i = local.lastIndexOf("_"); if (i > 0) u = local.slice(0, i) + "@" + local.slice(i + 1); }
    return u;
}
function currentSignInName() {
    try {
        initMsal();
        const accounts = bcMsalInstance.getAllAccounts();
        if (accounts.length) return normalizeSignInName(accounts[0].username || (accounts[0].idTokenClaims || {}).preferred_username || (accounts[0].idTokenClaims || {}).email || "");
    } catch (e) { /* MSAL unavailable → not signed in */ }
    return "";
}

// ---- Wiise company ----
let bcCompanyId = null;
async function bcGetCompanyId() {
    if (bcCompanyId) return bcCompanyId;
    const token = await bcGetToken();
    const resp = await fetch(BC_API_URL + "/companies", { headers: { "Authorization": "Bearer " + token, "Accept": "application/json" } });
    if (!resp.ok) throw new Error("Wiise answered " + resp.status + " when asked for the company list.");
    const companies = (await resp.json()).value || [];
    if (!companies.length) throw new Error("No companies found.");
    const target = BC_CONFIG.companyName.toLowerCase();
    const match = companies.find(c => (c.name || "").toLowerCase() === target)
               || companies.find(c => (c.displayName || "").toLowerCase() === target)
               || companies[0];
    bcCompanyId = match.id;
    return bcCompanyId;
}

// ---- SharePoint ----
function spEncPath(p) { return p.split("/").filter(Boolean).map(encodeURIComponent).join("/"); }
async function spDriveId(token) {
    const cached = sessionStorage.getItem("spDriveId:" + SP_CONFIG.host);
    if (cached) return cached;
    const h = { Authorization: "Bearer " + token };
    const site = await fetch(GRAPH_API + "/sites/" + SP_CONFIG.host + ":/?$select=id", { headers: h });
    if (!site.ok) throw new Error("SharePoint site lookup failed (HTTP " + site.status + ")");
    const drive = await fetch(GRAPH_API + "/sites/" + (await site.json()).id + "/drive?$select=id", { headers: h });
    if (!drive.ok) throw new Error("SharePoint library lookup failed (HTTP " + drive.status + ")");
    const id = (await drive.json()).id;
    sessionStorage.setItem("spDriveId:" + SP_CONFIG.host, id);
    return id;
}

// ---- Small helpers the tabs call ----
function escapeHtml(s) {
    if (s == null) return "";
    return String(s).replace(/[&<>"']/g, c => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;" }[c]));
}
function escapeAttr(s) { return escapeHtml(s); }
function melbourneTodayISO() {
    return new Intl.DateTimeFormat("en-CA", { timeZone: "Australia/Melbourne", year: "numeric", month: "2-digit", day: "2-digit" }).format(new Date());
}
const BC_DOC_PAGES = { "Sales Quote": 41, "Sales Order": 42, "Blanket Sales Order": 507, "Posted Sales Invoice": 132 };
function bcDocLink(docType, docNo) {
    const page = BC_DOC_PAGES[docType] || 132;
    return "https://businesscentral.dynamics.com/" + BC_CONFIG.tenantId + "/" + BC_CONFIG.environment
        + "?page=" + page + "&filter=" + encodeURIComponent("'No.' IS '" + docNo + "'");
}
// Small ↗ link that opens the document in Wiise. The style text is kept word for word: the Order Inbox swaps it for a bigger one in two places.
function wiiseDocLinkHtml(docType, docNo) {
    if (!docNo) return "";
    return ' <a href="' + escapeAttr(bcDocLink(docType, docNo)) + '" target="_blank" rel="noopener"'
        + ' title="Open ' + escapeAttr(docNo) + ' in Wiise" onclick="event.stopPropagation()"'
        + ' style="text-decoration:none; font-size:11px; opacity:0.7;">↗</a>';
}

// ---- Loading card ----
function setBusyDetail(t) { const d = document.getElementById("busyDetail"); if (d) d.textContent = t || ""; }
function showBusy(title, detail) {
    const w = document.getElementById("busyWrap"); if (!w) return;
    document.getElementById("busyTitle").textContent = title || "Loading…";
    setBusyDetail(detail);
    setBusyProgress(0, true);
    w.classList.add("on");
}
function hideBusy() { const w = document.getElementById("busyWrap"); if (w) w.classList.remove("on"); }
let busyFrac = 0;
function setBusyProgress(frac, reset) {
    busyFrac = reset ? 0 : Math.max(busyFrac, Math.min(1, frac || 0));
    const pct = Math.round(busyFrac * 100);
    const bar = document.getElementById("busyBar"), lbl = document.getElementById("busyPct");
    if (bar) { if (reset) { bar.style.transition = "none"; bar.style.width = "0%"; void bar.offsetWidth; bar.style.transition = ""; } else bar.style.width = pct + "%"; }
    if (lbl) lbl.textContent = pct + "%";
}
async function finishBusy() {
    setBusyProgress(1);
    await new Promise(r => setTimeout(r, 600));
}

// ---- Excel export (same file layout as the Sales Tool) ----
function downloadXLSX(rows, sheetName, baseName, opts) {
    if (typeof XLSX === "undefined") { alert("The Excel library has not loaded yet. Check your connection and try again."); return; }
    if (!rows.length) { alert("Nothing to export."); return; }
    opts = opts || {};
    const moneyCols = new Set(opts.money || []), pctCols = new Set(opts.percent || []), intCols = new Set(opts.integer || []);
    const headers = Object.keys(rows[0]);
    const ws = XLSX.utils.json_to_sheet(rows, { header: headers });
    const range = XLSX.utils.decode_range(ws["!ref"] || "A1");
    ws["!autofilter"] = { ref: XLSX.utils.encode_range(range) };
    ws["!views"] = [{ state: "frozen", ySplit: 1 }];
    ws["!cols"] = headers.map(h => {
        let maxLen = h.length;
        for (const r of rows) {
            const v = r[h];
            let s;
            if (v == null) s = "";
            else if (typeof v === "number") {
                if (moneyCols.has(h))    s = "$" + Math.abs(v).toLocaleString("en-AU", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
                else if (pctCols.has(h)) s = (v * 100).toFixed(2) + "%";
                else if (intCols.has(h)) s = v.toLocaleString("en-AU");
                else                     s = v.toString();
            } else s = String(v);
            if (s.length > maxLen) maxLen = s.length;
        }
        return { wch: Math.min(Math.max(maxLen + 2, 8), 60) };
    });
    for (let R = 1; R <= range.e.r; ++R) {
        for (let C = 0; C <= range.e.c; ++C) {
            const cell = ws[XLSX.utils.encode_cell({ r: R, c: C })];
            if (!cell || cell.t !== "n") continue;
            const h = headers[C];
            if      (moneyCols.has(h)) cell.z = '"$"#,##0.00;[Red]"-$"#,##0.00';
            else if (pctCols.has(h))   cell.z = "0.00%";
            else if (intCols.has(h))   cell.z = "#,##0";
        }
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName || "Export");
    XLSX.writeFile(wb, baseName + ".xlsx");
}

// ============================================================
// The page itself: sign-in docket, the two tabs, day / night.
// ============================================================
const DESK_TABS = { orderInbox: () => window.renderOrderInbox && window.renderOrderInbox(), aiBot: () => window.renderAiBot && window.renderAiBot() };
const deskEl = id => document.getElementById(id);
const deskIsLocal = () => /^(localhost|127\.0\.0\.1)$/.test(location.hostname);

function deskShowTab(name) {
    if (!DESK_TABS[name]) name = "orderInbox";
    document.querySelectorAll("[data-desk-content]").forEach(s => { s.style.display = s.dataset.deskContent === name ? "" : "none"; });
    document.querySelectorAll("[data-desk-tab]").forEach(b => { const on = b.dataset.deskTab === name; b.classList.toggle("on", on); b.setAttribute("aria-selected", on ? "true" : "false"); });
    try { localStorage.setItem("orderDeskTab", name); } catch (e) {}
    if (location.hash.slice(1) !== name) history.replaceState(null, "", "#" + name);
    document.title = (name === "aiBot" ? "AI Bot" : "Order Inbox") + " · Order Desk";
    DESK_TABS[name]();
    if (window.deskViews) window.deskViews.refresh();
}

function deskGateMsg(text, bad) { const m = deskEl("deskGateMsg"); m.textContent = text || ""; m.classList.toggle("bad", !!bad); }

// Opens the desk if the signed-in person is on the trial (or on a local preview with demo data).
function deskEnter(demo) {
    const me = currentSignInName();
    if (!demo && me !== RESTRICTED_NAV_OWNER) {
        deskGateMsg(me ? "You are signed in as " + me + ". The Order Desk is on trial with one user for now." : "", true);
        deskEl("deskOther").style.display = me ? "" : "none";
        return false;
    }
    deskEl("deskGate").style.display = "none";
    deskEl("deskApp").style.display = "";
    deskEl("deskWho").textContent = demo ? "Demo data" : me;
    let tab = location.hash.slice(1);
    if (!DESK_TABS[tab]) { try { tab = localStorage.getItem("orderDeskTab"); } catch (e) { tab = ""; } }
    deskShowTab(tab);
    return true;
}

function deskSignOut() {
    // Signs this browser tab out of the Order Desk only; Wiise and Outlook stay signed in.
    try { Object.keys(sessionStorage).forEach(k => sessionStorage.removeItem(k)); } catch (e) {}
    location.reload();
}

// The five looks. Each one is only a different set of styles (skins.css); the tabs and what they do are the same.
const DESK_SKINS = [
    ["pulse",     "Pulse",        "Side menu · history as figures and charts",   "linear-gradient(135deg, #f5f7fb 55%, #2563eb 55%)", "layout"],
    ["flow",      "Flow",         "Inbox rail on the left · history as a board", "linear-gradient(135deg, #fff7f0 55%, #ea5a2a 55%)", "layout"],
    ["journal",   "Journal",      "One centred column · history as a timeline",  "linear-gradient(135deg, #f7f2e8 55%, #8c2f39 55%)", "layout"],
    ["almanac",   "Almanac",      "Add button in the corner · history as a calendar", "linear-gradient(135deg, #0f3d4a 55%, #e9a23b 55%)", "layout"],
    ["mailroom",  "Mailroom",     "Slim toolbar · history with a reading pane",  "linear-gradient(135deg, #eceef3 55%, #6d4aff 55%)", "layout"],
    ["docket",    "Docket",       "Counter paper, ink and copper",        "linear-gradient(135deg, #f3efe6 55%, #b2552a 55%)"],
    ["control",   "Control Room", "Side menu, dense grid, amber",         "linear-gradient(135deg, #161b22 55%, #ffb000 55%)"],
    ["blueprint", "Blueprint",    "Drafting sheet, ruled and squared",    "linear-gradient(135deg, #0d2f6b 55%, #ffd43b 55%)"],
    ["block",     "Block Print",  "Thick outlines, loud colour",          "linear-gradient(135deg, #ffd60a 55%, #111 55%)"],
    ["soft",      "Soft",         "Rounded, calm, rows as cards",         "linear-gradient(135deg, #eef3f0 55%, #2f7d5b 55%)"],
];
function deskSkinNow() { const k = document.documentElement.dataset.skin; return DESK_SKINS.some(x => x[0] === k) ? k : "docket"; }
function deskSkinSet(k) {
    document.documentElement.dataset.skin = k;
    try { localStorage.setItem("orderDeskSkin", k); } catch (e) {}
    deskSkinDraw();
    if (window.deskViews) window.deskViews.refresh();
}
function deskSkinDraw() {
    const now = deskSkinNow(), m = deskEl("deskSkinMenu");
    deskEl("deskSkin").textContent = "Look: " + DESK_SKINS.find(x => x[0] === now)[1];
    const opt = x => '<button class="skin-opt' + (x[0] === now ? " on" : "") + '" role="menuitemradio" aria-checked="' + (x[0] === now) + '" data-skin-k="' + x[0] + '"><span class="skin-sw" style="background:' + x[3] + '"></span><span><b>' + x[1] + "</b><small>" + x[2] + "</small></span></button>";
    m.innerHTML = '<div class="skin-h">Layouts: a different way to work</div>' + DESK_SKINS.filter(x => x[4]).map(opt).join("") + '<div class="skin-h">Themes: the same layout, restyled</div>' + DESK_SKINS.filter(x => !x[4]).map(opt).join("");
}
function deskSkinOpen(open) { deskEl("deskSkinMenu").hidden = !open; deskEl("deskSkin").setAttribute("aria-expanded", open ? "true" : "false"); }

function deskModeLabel() { deskEl("deskMode").textContent = document.documentElement.dataset.mode === "night" ? "Day" : "Night"; }

function deskStart() {
    const now = new Date();
    deskEl("deskDocketDate").textContent = now.toLocaleDateString("en-AU", { timeZone: "Australia/Melbourne", day: "2-digit", month: "short", year: "numeric" });
    deskEl("deskDocketNo").textContent = melbourneTodayISO().replace(/-/g, "").slice(2);
    deskModeLabel();

    deskEl("deskSignIn").addEventListener("click", async () => {
        const b = deskEl("deskSignIn");
        b.disabled = true; deskGateMsg("Waiting for the Microsoft sign-in window…");
        try { await bcGetToken(); deskGateMsg(""); deskEnter(false); }
        catch (e) { deskGateMsg("The sign-in did not finish. If no window opened, allow pop-ups for this page and try again.", true); }
        b.disabled = false;
    });
    deskEl("deskOther").addEventListener("click", deskSignOut);
    deskEl("deskOut").addEventListener("click", deskSignOut);
    deskEl("deskDemo").addEventListener("click", () => deskEnter(true));
    deskEl("deskMode").addEventListener("click", () => {
        const night = document.documentElement.dataset.mode !== "night";
        if (night) document.documentElement.dataset.mode = "night"; else delete document.documentElement.dataset.mode;
        try { localStorage.setItem("orderDeskMode", night ? "night" : "day"); } catch (e) {}
        deskModeLabel();
    });
    document.documentElement.dataset.skin = deskSkinNow();
    deskSkinDraw();
    deskEl("deskSkin").addEventListener("click", e => { e.stopPropagation(); deskSkinOpen(deskEl("deskSkinMenu").hidden); });
    deskEl("deskSkinMenu").addEventListener("click", e => { const b = e.target.closest("[data-skin-k]"); if (b) { deskSkinSet(b.dataset.skinK); deskSkinOpen(false); } });
    document.addEventListener("click", e => { if (!e.target.closest(".skin-pick")) deskSkinOpen(false); });
    document.addEventListener("keydown", e => { if (e.key === "Escape") deskSkinOpen(false); });
    document.querySelectorAll("[data-desk-tab]").forEach(b => b.addEventListener("click", () => deskShowTab(b.dataset.deskTab)));
    window.addEventListener("hashchange", () => { if (deskEl("deskApp").style.display !== "none" && DESK_TABS[location.hash.slice(1)]) deskShowTab(location.hash.slice(1)); });

    // Already signed in on this browser tab: straight to the desk.
    if (currentSignInName()) { deskEnter(false); return; }
    // A local preview has no sign-in: everything there is pretend data and nothing is sent anywhere.
    if (deskIsLocal()) deskEl("deskDemo").style.display = "";
}
