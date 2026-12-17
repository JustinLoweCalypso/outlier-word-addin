/* Social Schedule Word add-in v1.0.0 - Calypso Solutions for Outlier Comms.
   While open in a Word schedule, every minute:
     1. read this doc's waiting items from the SharePoint list "Word Pending Notes" (Microsoft Graph, as the signed-in person)
     2. for each: find table/row, check the date line still matches, add the note line or make the date bright green
     3. mark the item Done / Skipped with what happened.
   Never changes Sue's own text. Never deletes anything. */
(function () {
  "use strict";
  const CFG = window.OUTLIER_CFG;
  const $ = (id) => document.getElementById(id);
  const GRAPH = "https://graph.microsoft.com/v1.0";
  let pca = null, listId = null, docName = "", busy = false, who = "", timer = null;

  function setState(cls, text) { const s = $("state"); s.className = "state " + (cls || ""); s.textContent = text; }
  function norm(t) { return (t || "").replace(/[‘’]/g, "'").replace(/[“”]/g, '"').replace(/\s+/g, " ").trim().toLowerCase(); }
  function perthNow() {
    return new Date().toLocaleString("en-AU", { timeZone: "Australia/Perth", day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit", hour12: false }).replace(",", "");
  }
  function addLog(text, cls) {
    const ul = $("log");
    if (ul.firstChild && ul.firstChild.classList && ul.firstChild.classList.contains("muted")) ul.innerHTML = "";
    const li = document.createElement("li");
    li.textContent = new Date().toLocaleTimeString("en-AU", { hour: "2-digit", minute: "2-digit" }) + " " + text;
    if (cls) li.className = cls;
    ul.insertBefore(li, ul.firstChild);
    while (ul.children.length > 40) ul.removeChild(ul.lastChild);
  }

  function fileName(url) {
    if (!url) return "";
    const clean = url.split("?")[0].split("#")[0];
    try { return decodeURIComponent(clean.substring(clean.lastIndexOf("/") + 1)); } catch (e) { return clean; }
  }

  // ---------- sign-in ----------
  // 1) Word's own sign-in (Nested App Authentication) where Word offers it - no windows, no clicks.
  // 2) Otherwise Office's sign-in window (auth.html), opened only when someone clicks "Sign in".
  let tok = null, tokExp = 0, mode = "";
  class NeedSignIn extends Error {}

  function naaSupported() {
    try { return Office.context.requirements.isSetSupported("NestedAppAuth", "1.1"); } catch (e) { return false; }
  }

  function dialogSignIn() {
    return new Promise((resolve, reject) => {
      const url = location.origin + location.pathname.replace(/taskpane\.html$/, "auth.html");
      Office.context.ui.displayDialogAsync(url, { height: 60, width: 30, displayInIframe: false }, (res) => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new Error("Couldn't open the sign-in window (" + (res.error && res.error.message) + ")"));
          return;
        }
        const d = res.value;
        d.addEventHandler(Office.EventType.DialogMessageReceived, (a) => {
          d.close();
          let m = {};
          try { m = JSON.parse(a.message); } catch (e) { m = { ok: false, error: "unreadable reply" }; }
          if (m.ok) resolve(m); else reject(new Error("Sign-in failed: " + m.error));
        });
        d.addEventHandler(Office.EventType.DialogEventReceived, () => reject(new Error("Sign-in window was closed")));
      });
    });
  }

  async function token(interactive) {
    if (tok && Date.now() < tokExp - 120000) return tok;
    if (mode === "naa") {
      try {
        if (!pca) {
          pca = await msal.createNestablePublicClientApplication({
            auth: { clientId: CFG.clientId, authority: "https://login.microsoftonline.com/" + CFG.tenantId }
          });
        }
        // v1.1.1: silent only - if Word can't sign in by itself, use Office's sign-in window
        // (in Firefox, Word says it supports its own sign-in but MSAL then falls back to a blocked pop-up)
        const r = await pca.acquireTokenSilent({ scopes: CFG.scopes });
        tok = r.accessToken; tokExp = r.expiresOn ? r.expiresOn.getTime() : Date.now() + 3000000;
        who = (r.account && (r.account.name || r.account.username)) || who;
        return tok;
      } catch (e) {
        if (e instanceof NeedSignIn) throw e;
        mode = "dialog";          // Word's sign-in didn't work here - use the sign-in window instead
        $("mode").textContent = "Sign-in: Office sign-in window (Word's own sign-in failed: " + (e.errorCode || e.message) + ")";
      }
    }
    if (!interactive) throw new NeedSignIn("Click Sign in");
    const m = await dialogSignIn();
    tok = m.token; tokExp = m.exp; who = m.name || who;
    return tok;
  }

  let interactiveNow = false;
  async function graph(path, opts) {
    opts = opts || {};
    const t = await token(interactiveNow);
    const headers = Object.assign({ Authorization: "Bearer " + t, Accept: "application/json" }, opts.headers || {});
    const r = await fetch(path.startsWith("http") ? path : GRAPH + path, Object.assign({}, opts, { headers }));
    if (!r.ok) {
      let msg = r.status + "";
      try { const j = await r.json(); msg += " " + ((j.error && j.error.message) || ""); } catch (e) { /* ignore */ }
      throw new Error("Microsoft 365 said " + msg.trim());
    }
    return r.status === 204 ? null : r.json();
  }

  async function findList() {
    if (listId) return listId;
    const j = await graph("/sites/" + CFG.siteId + "/lists?$select=id,displayName&$top=200");
    const hit = (j.value || []).find((l) => l.displayName === CFG.listName);
    if (!hit) throw new Error('SharePoint list "' + CFG.listName + '" not found');
    listId = hit.id;
    return listId;
  }

  async function waitingItems() {
    const lid = await findList();
    const name = docName.replace(/'/g, "''");
    const url = "/sites/" + CFG.siteId + "/lists/" + lid + "/items?$expand=fields&$top=200&$filter=" +
      encodeURIComponent("fields/NoteStatus eq 'Waiting' and fields/Title eq '" + name + "'");
    const j = await graph(url, { headers: { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" } });
    return (j.value || []).map((it) => Object.assign({ id: it.id }, it.fields))
      .sort((a, b) => {
        // notes and green dates first; new rows last and bottom-up, so adding rows doesn't shift the others
        const ra = (a.RowCells || "").trim() ? 1 : 0, rb = (b.RowCells || "").trim() ? 1 : 0;
        if (ra !== rb) return ra - rb;
        if (ra) {
          // bottom-up; several rows next to the same row: after it -> latest date first, before it -> earliest first,
          // so they end up in date order (v1.2.2)
          const sa = JSON.parse(a.RowCells), sb = JSON.parse(b.RowCells);
          const byDate = (sa.date || "").localeCompare(sb.date || "");
          return (b.TableNo - a.TableNo) || (b.RowNo - a.RowNo) || (sa.before ? byDate : -byDate);
        }
        return (a.TableNo - b.TableNo) || (a.RowNo - b.RowNo) || (a.MakeGreen ? -1 : 1);
      });
  }

  async function mark(item, status, result) {
    const lid = await findList();
    await graph("/sites/" + CFG.siteId + "/lists/" + lid + "/items/" + item.id + "/fields", {
      method: "PATCH", headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ NoteStatus: status, Result: result, DoneBy: "Add-in (" + (who || "Word") + ")", DoneAt: perthNow() })
    });
  }

  // ---------- writing into Word ----------
  async function applyOne(item) {
    return Word.run(async (ctx) => {
      const tables = ctx.document.body.tables;
      tables.load("items");
      await ctx.sync();
      const parents = tables.items.map((t) => { const p = t.parentTableOrNullObject; p.load("isNullObject"); return p; });
      await ctx.sync();
      const top = tables.items.filter((t, i) => parents[i].isNullObject);   // same numbering as the server (python-docx)
      const tn = Math.round(Number(item.TableNo)), rn = Math.round(Number(item.RowNo));
      const table = top[tn - 1];
      if (!table) return ["Skipped", "Table " + tn + " not found in the doc"];
      table.load("rowCount");
      await ctx.sync();
      if (rn > table.rowCount) return ["Skipped", "Row " + rn + " not found (the table has " + table.rowCount + " rows)"];
      const body = table.getCell(rn - 1, 0).body;
      const paras = body.paragraphs;
      paras.load("items/text,items/font/strikeThrough,items/font/doubleStrikeThrough");
      body.load("text");
      await ctx.sync();
      // v1.2.3: the date line is the first one that isn't struck through (an old date kept for history)
      const first = paras.items.find((p) => p.text.trim() && p.font.strikeThrough !== true && p.font.doubleStrikeThrough !== true)
        || paras.items.find((p) => p.text.trim());
      if (item.DateLine && (!first || norm(first.text) !== norm(item.DateLine))) {
        return ["Skipped", "Row " + rn + "'s date is now \"" + (first ? first.text.trim() : "") + "\", expected \"" + item.DateLine + "\" - the app will re-check"];
      }
      if ((item.RowCells || "").trim()) return await addRow(ctx, table, rn, first, item);
      if (item.MakeGreen) {
        if (!first) return ["Skipped", "Empty date cell"];
        const rng = first.getRange("Content");
        rng.font.load("highlightColor");
        await ctx.sync();
        if ((rng.font.highlightColor || "").toUpperCase() === "#00FF00") return ["Done", "Date was already green"];
        rng.font.highlightColor = "#00FF00";     // Word's bright green highlight (Sue's 'done' colour)
        await ctx.sync();
        return ["Done", "Date highlighted green: " + first.text.trim()];
      }
      const text = (item.NoteText || "").trim();
      if (!text) return ["Skipped", "No text"];
      if (norm(body.text).includes(norm(text))) return ["Done", "Already in the doc"];
      // copy the font of the first line, re-use an empty last paragraph like the server does
      first.font.load("name,size");
      const last = paras.items[paras.items.length - 1];
      await ctx.sync();
      let target;
      if (last && !last.text.trim()) { last.insertText(text, "End"); target = last; }
      else { target = body.insertParagraph(text, "End"); }
      target.font.name = first.font.name;
      target.font.size = first.font.size;
      target.font.highlightColor = null;    // don't carry a yellow/turquoise highlight onto the note
      target.font.bold = false;
      target.font.italic = false;
      await ctx.sync();
      return ["Done", "Added: " + text];
    });
  }

  // v1.2.0: add a row for a post made in the app, next to row rn (already checked: its date matches)
  async function addRow(ctx, table, rn, anchorFirst, item) {
    const spec = JSON.parse(item.RowCells);
    const lines = spec.cells || [];
    const dateLine = (lines[0] && lines[0][0]) || "";
    const rows = table.rows;
    rows.load("items/values,items/cellCount");
    await ctx.sync();
    // already there? (a row the app added earlier for the same date)
    for (const r of rows.items) {
      const c0 = (r.values && r.values[0] && r.values[0][0]) || "";
      if (/\(auto\):\s*added in the app/i.test(c0) && norm(c0).startsWith(norm(dateLine))) return ["Done", "Row was already there: " + dateLine];
    }
    const anchor = rows.items[rn - 1];
    const ncols = anchor.cellCount;
    const firstLines = [];
    for (let i = 0; i < ncols; i++) firstLines.push((lines[i] && lines[i][0]) || "");
    anchorFirst.font.load("name,size");
    await ctx.sync();
    let target = anchor, where = spec.before ? "Before" : "After";
    if (!spec.before && spec.spacer && rows.items[rn]) target = rows.items[rn];   // after the anchor's spacer row
    const added = target.insertRows(where, 1, [firstLines]);
    added.load("items");
    await ctx.sync();
    const newRow = added.items[0];
    newRow.cells.load("items");
    await ctx.sync();
    for (let i = 0; i < newRow.cells.items.length; i++) {
      const extra = (lines[i] || []).slice(1);
      const body = newRow.cells.items[i].body;
      for (const ln of extra) body.insertParagraph(ln, "End");
    }
    newRow.font.name = anchorFirst.font.name;
    newRow.font.size = anchorFirst.font.size;
    newRow.font.highlightColor = null;      // never copy Sue's green onto the new row
    newRow.font.bold = false;
    if (spec.spacer) {
      const blanks = []; for (let i = 0; i < ncols; i++) blanks.push("");
      newRow.insertRows("After", 1, [blanks]);
    }
    await ctx.sync();
    return ["Done", "Row added: " + dateLine + " (made in the app)"];
  }

  async function tick(manual) {
    if (busy) return;
    busy = true;
    interactiveNow = !!manual;
    $("check").disabled = true;
    try {
      const items = await waitingItems();
      $("who").textContent = who ? "Signed in as " + who : "";
      if (!items.length) {
        setState("ok", "Up to date - nothing waiting for this doc. Last check " + new Date().toLocaleTimeString("en-AU", { hour: "2-digit", minute: "2-digit" }) + ".");
      } else {
        setState("wait", "Writing " + items.length + " item(s)…");
        let done = 0, skipped = 0;
        for (const it of items) {
          let res;
          try { res = await applyOne(it); } catch (e) { res = ["Skipped", "Word said: " + (e.message || e)]; }
          await mark(it, res[0], res[1]);
          if (res[0] === "Done") done++; else skipped++;
          addLog(res[1], res[0] === "Done" ? "" : "skip");
        }
        setState(skipped ? "wait" : "ok", done + " written" + (skipped ? ", " + skipped + " skipped (see below)" : "") + ". Last check " +
          new Date().toLocaleTimeString("en-AU", { hour: "2-digit", minute: "2-digit" }) + ".");
      }
    } catch (e) {
      if (e instanceof NeedSignIn) {
        setState("wait", "Sign in needed - click Sign in (once; Word may ask again about every hour if it can't sign in by itself).");
        $("check").textContent = "Sign in";
      } else {
        setState("bad", "Problem: " + (e.message || e) + " - will try again in a minute.");
      }
    } finally {
      interactiveNow = false;
      if (tok && Date.now() < tokExp) $("check").textContent = "Check now";
      busy = false;
      $("check").disabled = false;
    }
  }

  function autoOpen() {
    // ask Word to open this panel by itself whenever this schedule doc is opened (stored in the doc)
    try {
      const s = Office.context.document.settings;
      if (CFG.scheduleNamePattern.test(docName) && s.get("Office.AutoShowTaskpaneWithDocument") !== true) {
        s.set("Office.AutoShowTaskpaneWithDocument", true);
        s.saveAsync(() => addLog("This panel will now open by itself with this doc."));
      }
    } catch (e) { /* not fatal */ }
  }

  Office.onReady((info) => {
    $("ver").textContent = "v" + CFG.version;
    if (!info.host) { setState("", "This page is part of the Social Schedule Word add-in - open it from Word."); return; }
    if (info.host !== Office.HostType.Word) { setState("bad", "This add-in only works in Word."); return; }
    mode = naaSupported() ? "naa" : "dialog";
    $("mode").textContent = mode === "naa" ? "Sign-in: Word's own (no clicks needed)" : "Sign-in: Office sign-in window (click Sign in when asked)";
    if (!Office.context.requirements.isSetSupported("WordApi", "1.3")) { setState("bad", "This version of Word is too old for the add-in."); return; }
    if (/PASTE-CLIENT-ID/.test(CFG.clientId)) { setState("bad", "Not set up yet (client ID missing in config.js)."); return; }
    docName = fileName(Office.context.document.url);
    $("doc").textContent = docName || "(this doc hasn't been saved to SharePoint yet)";
    if (!docName) { setState("bad", "Open the schedule from SharePoint so the add-in knows which doc it is."); return; }
    autoOpen();
    $("check").addEventListener("click", () => tick(true));
    tick(false);
    timer = setInterval(() => tick(false), CFG.pollSeconds * 1000);
  });
})();
