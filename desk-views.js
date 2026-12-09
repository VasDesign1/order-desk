// ============================================================
// desk-views.js — the "layout" looks of the Order Desk.
// order-inbox.js and ai-bot.js stay exact copies of the Sales Tool
// files. They draw their history as a table; in a layout look this
// file hides that table and shows the same records another way
// (overview with charts, board, timeline, calendar, reading pane).
// Every card it draws carries the same click markers as the row it
// stands for and sits inside the tab's own box, so a click is handled
// by the tab's own code: opening details, sending a document and the
// Wiise links all work exactly as in the table.
// ============================================================
(function () {
    "use strict";
    const SIG = { pulse: ["pulse", "Overview"], flow: ["board", "Board"], journal: ["timeline", "Timeline"], almanac: ["calendar", "Calendar"], mailroom: ["mail", "Reading pane"] };
    const $ = id => document.getElementById(id);
    const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
    const skin = () => document.documentElement.dataset.skin;
    const on = () => !!SIG[skin()];
    const TZ = "Australia/Melbourne";
    const dayKey = d => d ? new Intl.DateTimeFormat("en-CA", { timeZone: TZ, year: "numeric", month: "2-digit", day: "2-digit" }).format(d) : "";
    const hhmm = d => d ? new Intl.DateTimeFormat("en-AU", { timeZone: TZ, hour: "2-digit", minute: "2-digit", hourCycle: "h23" }).format(d) : "";
    const dayShort = d => d ? new Intl.DateTimeFormat("en-AU", { timeZone: TZ, day: "numeric", month: "short" }).format(d) : "";
    const keyDate = k => new Date(k + "T12:00:00");            // a calendar day, safe from time-zone edges
    const dayLong = k => new Intl.DateTimeFormat("en-AU", { weekday: "long", day: "numeric", month: "long" }).format(keyDate(k));
    const money = v => "US$" + (v > 0 && v < 0.1 ? v.toFixed(3) : (v || 0).toFixed(2));
    const aud = v => "$" + (v || 0).toLocaleString("en-AU", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const plural = (n, w) => n + " " + w + (n === 1 ? "" : "s");

    // ---------- the records, read from what each tab has drawn ----------
    function oiRecords() {
        const head = [...document.querySelectorAll("#oiHistHead tr.oi-sub th")].map(th => th.dataset.k);
        const store = {};
        try { const v = JSON.parse(localStorage.getItem("bcstOrderInboxHistory") || "[]"); (Array.isArray(v) ? v : (v.rows || [])).forEach(r => { store[r.hid || r.ts] = r; }); } catch (e) { /* the drawn cells are enough */ }
        return [...document.querySelectorAll("#oiHistBody > tr[data-act=hist]")].map(tr => {
            const c = {}; [...tr.children].forEach((td, i) => { c[head[i]] = td; });
            const txt = k => c[k] ? c[k].textContent.trim() : "";
            const key = tr.dataset.ts, s = store[key] || {}, chip = c.status && c.status.querySelector(".oi-chip");
            const state = s.state || (s.so ? "created" : s.ts ? "read" : chip && /oi-c-ok/.test(chip.className) ? "created" : chip && /oi-c-bad/.test(chip.className) ? "failed" : "read");
            let d = s.ts ? new Date(s.ts) : null;
            if (!d || isNaN(d)) { const m = txt("ts").match(/(\d\d)\/(\d\d)\/(\d\d)(?:\d\d)?\D+(\d\d):(\d\d)/); d = m ? new Date(2000 + +m[3], +m[2] - 1, +m[1], +m[4], +m[5]) : null; }
            const docs = [["confirm", "Confirmation"], ["pick", "Pick instructions"], ["work", "Work order"]].map(x => ({ label: x[1], html: c[x[0]] ? c[x[0]].innerHTML.trim() : "" })).filter(x => x.html);
            const sent = docs.filter(x => /oi-d-sent/.test(x.html)).length;
            const det = tr.nextElementSibling && tr.nextElementSibling.classList.contains("oi-histd") ? tr.nextElementSibling.firstElementChild.innerHTML : "";
            const usd = s.usd != null ? +s.usd : parseFloat(txt("usd").replace(/[^\d.]/g, "")) || 0;
            return { key: key, attrs: 'data-act="hist" data-ts="' + esc(key) + '"', d: d, title: s.subject || txt("subject") || "(no subject)", sub: s.cust || txt("cust"), by: txt("by"),
                st: state === "created" ? "ok" : state === "failed" ? "bad" : "warn", stLabel: state === "created" ? "Order created" : state === "failed" ? "Read failed" : "No order yet",
                stage: state !== "created" ? "read" : docs.length && sent === docs.length ? "done" : "created",
                soHtml: state === "created" && c.so ? c.so.innerHTML : "", n: s.lines ? s.lines.length : +txt("lines") || 0, nWord: "line", usd: usd, test: !!s.testKey || /TEST KEY/.test(txt("usd")),
                docs: docs, detail: det, open: tr.classList.contains("on") };
        });
    }
    function abRecords() {
        const rows = window.aiBot && typeof window.aiBot.history === "function" ? (window.aiBot.history() || []) : [];
        return rows.map(r => {
            const tr = document.querySelector('#abHist tr.ab-hr[data-id="' + String(r.id).replace(/"/g, '\\"') + '"]');
            const openTd = tr && tr.nextElementSibling && tr.nextElementSibling.querySelector("td.ab-open");
            const d = r.at ? new Date(r.at) : null;
            return { key: String(r.id), attrs: 'data-ab="hist-row" data-id="' + esc(r.id) + '"', d: d && !isNaN(d) ? d : null, title: r.custName || r.custNo || "Customer", sub: (r.custNo || "") + (r.cash ? " · no account" : ""), by: "",
                st: r.order ? "ok" : r.quote ? "warn" : "bad", stLabel: r.order ? "Order placed" : r.quote ? "Quote only" : "Chat only", stage: r.order ? "created" : r.quote ? "quote" : "talk",
                soHtml: tr ? ((r.order ? tr.children[3].innerHTML.replace(/<span class="ab-chip[^>]*>[^<]*<\/span>/, "") : "") || (r.quote ? tr.children[2].innerHTML : "")) : esc(r.order || r.quote || ""),
                n: r.said || 0, nWord: "message", usd: +r.usd || 0, test: r.key === "test", total: +r.total || 0, docs: [], detail: openTd ? openTd.innerHTML : "", open: !!openTd };
        });
    }
    const TABS = {
        oi: { root: "oiRoot", view: "deskOiView", records: oiRecords, word: "email", made: "Orders created", none: "Nothing read yet. Emails you read show up here.",
              stages: [["read", "Read, no order"], ["created", "Order created"], ["done", "Paperwork sent"]],
              origRow: k => document.querySelector('#oiHistBody tr[data-act=hist][data-ts="' + String(k).replace(/"/g, '\\"') + '"]') },
        ab: { root: "abRoot", view: "deskAbView", records: abRecords, word: "chat", made: "Orders placed", none: "No chats yet. Every chat shows up here with what it cost.",
              stages: [["talk", "Chat only"], ["quote", "Quote made"], ["created", "Order placed"]],
              origRow: k => document.querySelector('#abHist tr.ab-hr[data-id="' + String(k).replace(/"/g, '\\"') + '"]') },
    };
    const UI = { oi: { last: null, month: null, day: null, more: false }, ab: { last: null, month: null, day: null, more: false } };

    // ---------- small pieces ----------
    const stChip = r => '<span class="dv-st dv-' + r.st + '">' + r.stLabel + "</span>";
    const usdHtml = r => '<span class="dv-usd">' + money(r.usd) + (r.test ? ' <i class="dv-test">TEST KEY</i>' : "") + "</span>";
    const docsHtml = r => r.docs.length ? '<div class="dv-docs">' + r.docs.map(x => '<span class="dv-doc"><i>' + x.label + "</i>" + x.html + "</span>").join("") + "</div>" : "";
    function card(r, cls) {
        return '<article class="dv-card dv-b-' + r.st + (r.open ? " dv-open" : "") + (cls ? " " + cls : "") + '" ' + r.attrs + ' tabindex="0" title="Open the details">'
            + '<header>' + stChip(r) + '<time>' + (r.d ? dayShort(r.d) + " · " + hhmm(r.d) : "") + "</time></header>"
            + "<h4>" + esc(r.title) + "</h4>" + (r.sub ? '<p class="dv-sub">' + esc(r.sub) + "</p>" : "")
            + '<div class="dv-meta">' + (r.soHtml ? '<span class="dv-so">' + r.soHtml + "</span>" : "") + (r.total ? "<span>" + aud(r.total) + "</span>" : "") + "<span>" + plural(r.n, r.nWord) + "</span>" + (r.by ? "<span>" + esc(r.by) + "</span>" : "") + usdHtml(r) + "</div>"
            + docsHtml(r) + "</article>";
    }
    function line(r) {
        return '<div class="dv-line dv-b-' + r.st + (r.open ? " dv-open" : "") + '" ' + r.attrs + ' tabindex="0" title="Open the details"><span class="dv-dot dv-' + r.st + '"></span><time>' + (r.d ? dayShort(r.d) + " " + hhmm(r.d) : "") + "</time>"
            + '<span class="dv-lt"><b>' + esc(r.title) + "</b><small>" + esc(r.sub || "") + "</small></span>" + '<span class="dv-so">' + (r.soHtml || '<i class="dv-dim">' + r.stLabel + "</i>") + "</span>"
            + '<span class="dv-ld">' + r.docs.map(x => x.html).join("") + "</span>" + usdHtml(r) + "</div>";
    }
    function stats(recs) {
        const made = recs.filter(r => r.st === "ok").length, usd = recs.reduce((a, r) => a + r.usd, 0);
        return { n: recs.length, made: made, rate: recs.length ? Math.round(made * 100 / recs.length) : 0, usd: usd, avg: recs.length ? usd / recs.length : 0, total: recs.reduce((a, r) => a + (r.total || 0), 0) };
    }
    function kpis(recs, T) {
        const s = stats(recs), t = (a, b, c) => '<div class="dv-kpi"><small>' + a + "</small><b>" + b + "</b>" + (c ? "<span>" + c + "</span>" : "") + "</div>";
        return '<div class="dv-kpis">' + t(T.word === "email" ? "Emails read" : "Chats", s.n) + t(T.made, s.made, s.rate + "% of all") + (T.word === "chat" ? t("Ordered, incl. GST", aud(s.total)) : "")
            + t("AI cost", money(s.usd), "about " + money(s.avg) + " each") + "</div>";
    }
    function byDay(recs) { const m = {}; recs.forEach(r => { const k = dayKey(r.d); if (k) (m[k] || (m[k] = [])).push(r); }); return m; }

    // ---------- the five ways to show the history ----------
    function vPulse(recs, T, u) {
        const m = byDay(recs), keys = Object.keys(m).sort(), last = keys.length ? keyDate(keys[keys.length - 1]) : new Date(), days = [];
        for (let i = 13; i >= 0; i--) { const d = new Date(last); d.setDate(d.getDate() - i); const k = d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); days.push([k, m[k] || []]); }
        const top = Math.max(1, ...days.map(x => x[1].length));
        const bars = days.map(x => { const ok = x[1].filter(r => r.st === "ok").length, rest = x[1].length - ok;
            return '<div class="dv-bar" title="' + dayLong(x[0]) + ": " + plural(x[1].length, T.word) + ", " + ok + ' with an order"><div class="dv-bar-n">' + (x[1].length || "") + '</div><div class="dv-bar-col"><i class="dv-warn" style="height:' + (rest * 100 / top) + '%"></i><i class="dv-ok" style="height:' + (ok * 100 / top) + '%"></i></div><small>' + (+x[0].slice(8)) + "</small></div>"; }).join("");
        const s = stats(recs), C = 2 * Math.PI * 42, okLen = s.n ? C * s.made / s.n : 0;
        const donut = '<svg viewBox="0 0 100 100" class="dv-donut" role="img" aria-label="' + s.rate + '% ended in an order"><circle cx="50" cy="50" r="42" class="dv-ring"/><circle cx="50" cy="50" r="42" class="dv-ring-ok" stroke-dasharray="' + okLen.toFixed(1) + " " + (C - okLen).toFixed(1) + '" transform="rotate(-90 50 50)"/><text x="50" y="49" text-anchor="middle" class="dv-donut-n">' + s.rate + '%</text><text x="50" y="63" text-anchor="middle" class="dv-donut-s">to an order</text></svg>';
        const cust = {}; recs.forEach(r => { const k = T.word === "email" ? (r.sub || "Unknown") : r.title; (cust[k] || (cust[k] = { n: 0, ok: 0 })).n++; if (r.st === "ok") cust[k].ok++; });
        const tops = Object.keys(cust).sort((a, b) => cust[b].n - cust[a].n).slice(0, 5), tmax = tops.length ? cust[tops[0]].n : 1;
        const shown = u.more ? recs : recs.slice(0, 8);
        return kpis(recs, T)
            + '<div class="dv-grid3"><section class="dv-box"><h4>Last 14 days</h4><div class="dv-bars">' + bars + '</div><p class="dv-legend"><i class="dv-ok"></i>With an order <i class="dv-warn"></i>Without</p></section>'
            + '<section class="dv-box dv-center"><h4>Outcome</h4>' + donut + "</section>"
            + '<section class="dv-box"><h4>Busiest customers</h4>' + (tops.length ? tops.map(k => '<div class="dv-hbar"><span>' + esc(k) + "</span><div><i style=\"width:" + (cust[k].n * 100 / tmax) + '%"></i></div><b>' + cust[k].n + "</b></div>").join("") : '<p class="dv-dim">Nothing yet.</p>') + "</section></div>"
            + '<section class="dv-box"><h4>Latest ' + T.word + "s</h4><div class=\"dv-lines\">" + shown.map(line).join("") + "</div>" + (recs.length > 8 ? '<button class="dv-more" data-dv="more">' + (u.more ? "Show fewer" : "Show all " + recs.length) + "</button>" : "") + "</section>";
    }
    function vBoard(recs, T) {
        return '<div class="dv-board">' + T.stages.map(sg => { const list = recs.filter(r => r.stage === sg[0]);
            return '<section class="dv-col dv-col-' + sg[0] + '"><header><h4>' + sg[1] + "</h4><b>" + list.length + "</b><small>" + money(list.reduce((a, r) => a + r.usd, 0)) + "</small></header>" + (list.length ? list.map(r => card(r)).join("") : '<p class="dv-dim dv-pad">Nothing here.</p>') + "</section>"; }).join("") + "</div>";
    }
    function vTimeline(recs, T) {
        const m = byDay(recs), keys = Object.keys(m).sort().reverse(), undated = recs.filter(r => !r.d);
        return kpis(recs, T) + '<div class="dv-time">' + keys.map(k => '<section><header><h4>' + dayLong(k) + "</h4><span>" + plural(m[k].length, T.word) + " · " + money(m[k].reduce((a, r) => a + r.usd, 0)) + "</span></header>"
            + m[k].map(r => '<div class="dv-tl"><time>' + hhmm(r.d) + '</time><span class="dv-dot dv-' + r.st + '"></span>' + card(r) + "</div>").join("") + "</section>").join("")
            + (undated.length ? "<section><header><h4>No date</h4></header>" + undated.map(r => '<div class="dv-tl"><time></time><span class="dv-dot dv-' + r.st + '"></span>' + card(r) + "</div>").join("") + "</section>" : "") + "</div>";
    }
    function vCalendar(recs, T, u) {
        const m = byDay(recs), keys = Object.keys(m).sort(), today = dayKey(new Date());
        if (!u.month) u.month = (keys[keys.length - 1] || today).slice(0, 7);
        const y = +u.month.slice(0, 4), mo = +u.month.slice(5) - 1, first = new Date(y, mo, 1), lead = (first.getDay() + 6) % 7, dim = new Date(y, mo + 1, 0).getDate();
        const inMonth = keys.filter(k => k.slice(0, 7) === u.month);
        if (!u.day || u.day.slice(0, 7) !== u.month) u.day = inMonth[inMonth.length - 1] || null;
        const top = Math.max(1, ...inMonth.map(k => m[k].length));
        let cells = ""; for (let i = 0; i < lead; i++) cells += '<div class="dv-cal-x"></div>';
        for (let dn = 1; dn <= dim; dn++) {
            const k = u.month + "-" + String(dn).padStart(2, "0"), list = m[k] || [], ok = list.filter(r => r.st === "ok").length;
            cells += '<button class="dv-cal-d' + (list.length ? " dv-has" : "") + (k === u.day ? " dv-sel" : "") + (k === today ? " dv-today" : "") + '" data-dv="cal-day" data-day="' + k + '"' + (list.length ? ' style="--heat:' + (list.length / top).toFixed(2) + '"' : " disabled") + ' title="' + dayLong(k) + (list.length ? ": " + plural(list.length, T.word) : "") + '"><b>' + dn + "</b>"
                + (list.length ? '<span class="dv-cal-n">' + (ok ? '<i class="dv-ok">' + ok + "</i>" : "") + (list.length - ok ? '<i class="dv-warn">' + (list.length - ok) + "</i>" : "") + "</span><small>" + money(list.reduce((a, r) => a + r.usd, 0)) + "</small>" : "") + "</button>";
        }
        const monthRecs = recs.filter(r => dayKey(r.d).slice(0, 7) === u.month), sel = u.day ? (m[u.day] || []) : [];
        return '<div class="dv-cal-wrap"><section class="dv-box dv-cal"><header><button class="dv-nav" data-dv="cal-prev" aria-label="Month before">‹</button><h4>' + new Intl.DateTimeFormat("en-AU", { month: "long", year: "numeric" }).format(first) + '</h4><button class="dv-nav" data-dv="cal-next" aria-label="Month after">›</button></header>'
            + '<div class="dv-cal-h">' + ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"].map(x => "<span>" + x + "</span>").join("") + '</div><div class="dv-cal-g">' + cells + '</div><p class="dv-legend"><i class="dv-ok"></i>With an order <i class="dv-warn"></i>Without · the darker the day, the busier</p></section>'
            + '<div class="dv-cal-side">' + kpis(monthRecs, T) + '<section class="dv-box"><h4>' + (u.day ? dayLong(u.day) : "Pick a day") + "</h4>" + (sel.length ? sel.map(r => card(r)).join("") : '<p class="dv-dim">' + (monthRecs.length ? "Click a day in the calendar to see what was read." : "Nothing in this month.") + "</p>") + "</section></div></div>";
    }
    function vMail(recs, T, u, open) {
        return '<div class="dv-mail"><div class="dv-mail-list">' + recs.map(r => '<div class="dv-mi dv-b-' + r.st + (open && open.key === r.key ? " dv-open" : "") + '" ' + r.attrs + ' tabindex="0"><span class="dv-dot dv-' + r.st + '"></span><div><b>' + esc(r.title) + "</b><small>" + esc(r.sub || "") + "</small></div><time>" + (r.d ? dayShort(r.d) + "<br>" + hhmm(r.d) : "") + "</time></div>").join("") + "</div>"
            + '<div class="dv-mail-pane">' + (open ? detailHtml(open, false) : kpis(recs, T) + '<p class="dv-dim dv-pad">Pick ' + (T.word === "email" ? "an email" : "a chat") + " on the left to read it here.</p>") + "</div></div>";
    }
    function detailHtml(r, closable) {
        return '<div class="dv-det"><header>' + stChip(r) + "<time>" + (r.d ? dayLong(dayKey(r.d)) + " · " + hhmm(r.d) : "") + "</time>" + '<span class="dv-x" role="button" tabindex="0" ' + r.attrs + ' aria-label="Close the details" title="Close">×</span></header>'
            + "<h3>" + esc(r.title) + "</h3>" + '<div class="dv-meta">' + (r.soHtml ? '<span class="dv-so">' + r.soHtml + "</span>" : "") + (r.total ? "<span>" + aud(r.total) + "</span>" : "") + "<span>" + plural(r.n, r.nWord) + "</span>" + usdHtml(r) + "</div>"
            + docsHtml(r) + '<div class="dv-det-body">' + r.detail + "</div></div>";
    }
    const VIEWS = { pulse: vPulse, board: vBoard, timeline: vTimeline, calendar: vCalendar, mail: vMail };

    // ---------- drawing ----------
    function ensure(tab) {
        const T = TABS[tab], root = $(T.root); if (!root) return null;
        let box = $(T.view);
        if (!box) {
            const anchor = tab === "oi" ? document.querySelector("#oiHist .panel > .panel-header") : $("abHist");
            if (!anchor) return null;
            box = document.createElement("div"); box.id = T.view; box.className = "dv";
            anchor.parentNode.insertBefore(box, anchor.nextSibling);
            box.addEventListener("click", e => own(tab, e));
            box.addEventListener("click", e => single(tab, e), true);
            box.addEventListener("keydown", e => { if ((e.key === "Enter" || e.key === " ") && e.target.matches(".dv-card, .dv-line, .dv-mi, .dv-x")) { e.preventDefault(); e.target.click(); } });
            const watch = tab === "oi" ? $("oiHistBody") : $("abHist");
            new MutationObserver(() => later(tab)).observe(watch, { childList: true, subtree: tab === "ab" });
        }
        return box;
    }
    // A click on a card: remember which one, and close any other open one first so only one set of details shows.
    function single(tab, e) {
        const T = TABS[tab], el = e.target.closest(tab === "oi" ? "[data-act=hist]" : "[data-ab=hist-row]");
        if (!el || e.target.closest("a, button")) return;
        const key = tab === "oi" ? el.dataset.ts : el.dataset.id;
        UI[tab].last = key;
        T.records().filter(r => r.open && r.key !== key).forEach(r => { const row = T.origRow(r.key); if (row) row.click(); });
    }
    // This file's own buttons (they carry data-dv, never the tab's markers).
    function own(tab, e) {
        const b = e.target.closest("[data-dv]"); if (!b) return;
        const u = UI[tab], a = b.dataset.dv, root = $(TABS[tab].root);
        if (a === "view") root.classList.toggle("dv-table", b.dataset.v === "table");
        else if (a === "more") u.more = !u.more;
        else if (a === "cal-day") u.day = b.dataset.day;
        else if (a === "cal-prev" || a === "cal-next") { const d = new Date(+u.month.slice(0, 4), +u.month.slice(5) - 1 + (a === "cal-next" ? 1 : -1), 1); u.month = d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0"); u.day = null; }
        draw(tab);
    }
    const pending = {};
    function later(tab) { if (pending[tab]) return; pending[tab] = requestAnimationFrame(() => { pending[tab] = 0; draw(tab); }); }
    let unfoldTries = 0;
    function draw(tab) {
        if (!on()) return;
        const T = TABS[tab], box = ensure(tab); if (!box) return;
        // The Order Inbox table must have every column group unfolded, so the document buttons exist to be shown on the cards.
        if (tab === "oi") { const folded = [...document.querySelectorAll("#oiHistHead th.oi-grp")].find(th => /^\s*▸/.test(th.textContent)); if (folded && unfoldTries < 12) { unfoldTries++; folded.click(); return; } }
        const sig = SIG[skin()], root = $(T.root), table = root.classList.contains("dv-table"), u = UI[tab], recs = T.records();
        const opens = recs.filter(r => r.open), open = opens.find(r => r.key === u.last) || opens[0] || null;
        let h = '<div class="dv-bar-top"><div class="dv-seg" role="tablist"><button data-dv="view" data-v="sig" class="' + (table ? "" : "on") + '">' + sig[1] + '</button><button data-dv="view" data-v="table" class="' + (table ? "on" : "") + '">Table</button></div>'
            + '<span class="dv-count">' + plural(recs.length, T.word) + (tab === "oi" ? " shown" : "") + "</span></div>";
        if (!table) {
            h += '<div class="dv-body dv-v-' + sig[0] + '">' + (recs.length ? VIEWS[sig[0]](recs, T, u, open) : '<p class="dv-empty">' + T.none + "</p>") + "</div>";
            if (open && sig[0] !== "mail") h += '<div class="dv-shade" ' + open.attrs + '></div><aside class="dv-drawer" role="dialog" aria-label="Details">' + detailHtml(open, true) + "</aside>";
        }
        const y = box.querySelector(".dv-drawer"), keep = y ? y.scrollTop : 0;
        box.innerHTML = h;
        const y2 = box.querySelector(".dv-drawer"); if (y2 && keep) y2.scrollTop = keep;
    }

    // ---------- the AI key controls live under the "AI" button in a layout look ----------
    const HOME = {};
    function aiDock() {
        [["oiRoot", ["oiKeyBtn", "oiAiSwitch"]], ["abRoot", ["abCost", "abAiSwitch"]]].forEach(x => {
            const root = $(x[0]); if (!root) return;
            let pop = root.querySelector(":scope > .desk-aipop");
            if (on()) {
                if (!pop) { pop = document.createElement("div"); pop.className = "desk-aipop"; pop.innerHTML = "<h4>AI reading and key</h4>"; root.appendChild(pop); }
                x[1].forEach(id => { const el = $(id); if (el && el.parentNode !== pop) { const ph = document.createComment("home of " + id); el.parentNode.insertBefore(ph, el); HOME[id] = ph; pop.appendChild(el); } });
            } else x[1].forEach(id => { const el = $(id), ph = HOME[id]; if (el && ph && ph.parentNode) { ph.parentNode.insertBefore(el, ph); ph.remove(); delete HOME[id]; } });
        });
        if (!on()) document.documentElement.classList.remove("desk-ai-open");
    }

    function refresh() {
        document.documentElement.dataset.kind = on() ? "layout" : "theme";
        aiDock();
        if (!on()) return;
        unfoldTries = 0;
        draw("oi"); draw("ab");
    }
    document.addEventListener("click", e => {
        if (e.target.closest("#deskAi")) document.documentElement.classList.toggle("desk-ai-open");
        else if (!e.target.closest(".desk-aipop")) document.documentElement.classList.remove("desk-ai-open");
    });
    document.addEventListener("keydown", e => {
        if (e.key !== "Escape") return;
        document.documentElement.classList.remove("desk-ai-open");
        const x = document.querySelector("[data-desk-content]:not([style*='none']) .dv-drawer .dv-x"); if (x) x.click();
    });
    window.deskViews = { refresh: refresh, isLayout: on };
})();
