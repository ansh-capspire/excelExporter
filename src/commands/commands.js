/* global Office, Excel */

// === CONFIG ===
const API_URL = "https://localhost:7054/allegro/ng-actuals";

// Associate via Office.actions (newer runtime) AND expose a global fallback
Office.onReady(() => {
  try {
    if (!window.__exportAssocDone && Office.actions && typeof Office.actions.associate === "function") {
      Office.actions.associate("exportToJsonCommand", exportToJsonCommand);
      window.__exportAssocDone = true;
    }
  } catch (e) {
    console.warn("Office.onReady/associate warning:", e);
  }
});

// Fallback for ExecuteFunction (manifest FunctionName)
if (typeof window !== "undefined") {
  window.exportToJsonCommand = exportToJsonCommand;
}

/**
 * Ribbon command entry point.
 * @param {Office.AddinCommands.Event} event
 */
async function exportToJsonCommand(event) {
  try {
    const payload = await readActiveSheetAsJson();

    console.log("Export preview:", {
      sheetName: payload.sheetName,
      rowCount: payload.rowCount,
      firstActivity: payload.data?.[0],
    });

    const { status, ok, body } = await postJson(API_URL, payload);
    console.log("API status:", status, "API body:", body);

    // Build a friendly message from the API summary if present
    const attempts =
      (body && (body.Attempts ?? body.attempts)) ?? null;
    if (ok) {
      if (attempts === 0) {
        // No SOAP calls were needed (nothing changed / nothing to send)
        await showDialog({
          ok: true,
          title: "NG Actuals",
          message: "Nothing to sync. Your sheet is already up to date."
        });
      } else {
        // Normal success
        await showDialog({
          ok: true,
          title: "NG Actuals",
          message: "All NG volumes synced with Allegro."
        });
      }
    } else {
      // Failure: show concise list of problem activities if present
      const failedActs = (body?.FailedActivities || body?.failedActivities || []);
      const list = failedActs.length ? `\nFailed activities: ${failedActs.join(", ")}` : "";
      await showDialog({
        ok: false,
        title: "Sync failed!",
        message: `One or more activities failed to sync.${list}`
      });
    }

    console.log(`Exported ${payload.rowCount} activities from "${payload.sheetName}"`);
  } catch (err) {
    console.error("Export failed:", err);
    await showDialog({ ok: false, title: "Sync failed", message: String(err?.message || err) });
  } finally {
    try { event && typeof event.completed === "function" && event.completed(); } catch (_) {}
  }
}

/* ---------------------------- Helpers ---------------------------- */

/**
 * Show a lightweight toast using Office Dialog API.
 * Expects a small notify.html hosted with the add-in that reads ?ok=&title=&msg= and then calls:
 *   Office.initialize = () => Office.context.ui.messageParent("close")
 * after ~2-3s.
 */
async function showDialog({ ok = true, title = "", message = "" } = {}) {
  const q = new URLSearchParams({ ok: ok ? "1" : "0", title, msg: message }).toString();
  const url = urlOnSameOrigin(`/notify.html?${q}`);

  return new Promise((resolve) => {
    Office.context.ui.displayDialogAsync(
      url,
      // key fix: displayInIframe:false opens a separate window (more reliable)
      {  height: 0,            // percent of window; tweak to taste
        width: 30,             // keeps the dialog compact
        displayInIframe: false
      },
      (ar) => {
        if (ar.status !== Office.AsyncResultStatus.Succeeded) return resolve();
        const dlg = ar.value;
        const close = () => { try { dlg.close(); } catch {} resolve(); };
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, close);
        setTimeout(close, 3500);
      }
    );
  });
}


/** Build a URL at the same origin as commands.html (avoids hardcoding localhost/ports). */
function urlOnSameOrigin(pathAndQuery) {
  const base = (typeof location !== "undefined" && location.origin) ? location.origin : "https://localhost:3000";
  return `${base}${pathAndQuery.startsWith("/") ? "" : "/"}${pathAndQuery}`;
}

function isExcelSerialNumber(n) {
  return typeof n === "number" && isFinite(n) && n > 0;
}

function numOrNull(v) {
  if (v === null || v === undefined || v === "") return null;
  const n = Number(v);
  return Number.isFinite(n) ? n : null;
}

function excelSerialToDate(n) {
  // Excel 1900 date system (Windows) → create a UTC midnight Date
  const epoch = new Date(Date.UTC(1899, 11, 30)); // handles Excel's 1900 leap bug convention
  const ms = Math.round(n * 24 * 60 * 60 * 1000);
  return new Date(epoch.getTime() + ms);
}

function toDate(val) {
  if (val instanceof Date) return val;
  if (isExcelSerialNumber(val)) return excelSerialToDate(val);
  const s = String(val ?? "").trim();
  if (!s) return null;
  const d = new Date(s); // handles "9/1/2025", "1-Sep", etc.
  return isNaN(d) ? null : d;
}

function canon(str) {
  return String(str || "").trim().toUpperCase();
}

/* --------------------- Core: Build JSON payload --------------------- */

/**
 * Read the Named Range "SubsetWithHeading" (first row contains headers),
 * keep Date objects for date columns, and pair REC/DEL rows per activity.
 */
async function readActiveSheetAsJson() {
  return Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");

    // Load named range that includes headers
    const namedRange = context.workbook.names.getItem("SubsetWithHeading");
    const range = namedRange.getRange();
    range.load("values, rowCount, columnCount, address");

    await context.sync();

    if (!range.rowCount || range.rowCount < 2) {
      return { sheetName: sheet.name, rowCount: 0, data: [] };
    }

    const firstRow = range.values[0];

    // Determine indices:
    // - activityIdx: column "Activity #"/variants
    // - rdIdx: column "Receipt/Delivery"/variants
    // - dateCols: array of { idx, dateObj }
    let activityIdx = -1;
    let rdIdx = -1;
    const dateCols = [];

    for (let i = 0; i < firstRow.length; i++) {
      const raw = firstRow[i];
      const asDate = toDate(raw);

      if (asDate) {
        // Treat header as a date column; keep Date object
        dateCols.push({ idx: i, dateObj: asDate });
        continue;
      }

      const label = canon(raw);
      if (activityIdx === -1 && /^(ACTIVITY\s*#|ACTIVITY#|ACTIVITY)$/.test(label)) {
        activityIdx = i;
        continue;
      }
      if (rdIdx === -1 && /^(RECEIPT\/DELIVERY|REC\/DEL|RECEIPT\s*\/\s*DELIVERY)$/.test(label)) {
        rdIdx = i;
        continue;
      }
    }

    if (activityIdx === -1 || rdIdx === -1 || dateCols.length === 0) {
      console.warn("Could not locate required columns. First row headers were:", firstRow);
      return { sheetName: sheet.name, rowCount: 0, data: [] };
    }

    // Data rows (as arrays for quick index access)
    const dataRows = range.values.slice(1);

    // Group by activity → { REC: rowArray, DEL: rowArray }
    const groups = new Map();
    for (const row of dataRows) {
      const activityVal = row[activityIdx];
      const rdVal = canon(row[rdIdx]);
      if (activityVal === null || activityVal === undefined) continue;
      if (rdVal !== "REC" && rdVal !== "DEL") continue;

      const activity = String(activityVal).trim();
      if (!groups.has(activity)) groups.set(activity, { REC: [], DEL: [] });
      const pair = groups.get(activity);
      if (rdVal === "REC") pair.REC.push(row);
      if (rdVal === "DEL") pair.DEL.push(row);
    }

    // Build output per activity
    const out = [];
    for (const [activity, pair] of groups) {
      const activityNumber = isNaN(Number(activity)) ? activity : Number(activity);
      const begVolumes = [];

      for (const { idx, dateObj } of dateCols) {
        // Sum all REC values at this date column
        let recSum = 0, haveRec = false;
        for (const r of pair.REC) {
          const n = numOrNull(r[idx]);
          if (n !== null) { recSum += n; haveRec = true; }
        }

        // Sum all DEL values at this date column
        let delSum = 0, haveDel = false;
        for (const r of pair.DEL) {
          const n = numOrNull(r[idx]);
          if (n !== null) { delSum += n; haveDel = true; }
        }

        // include this date if at least one side had a value
        if (haveRec || haveDel) {
          begVolumes.push({
            begDateTime: dateObj,                 // Date object (will serialize to ISO)
            recVolume: haveRec ? recSum : null,   // 0 stays 0 if it’s the sum
            delVolume: haveDel ? delSum : null,
          });
        }
      }

      out.push({ activityNumber, begVolumes });
    }

    return { sheetName: sheet.name, rowCount: out.length, data: out };
  });
}

/**
 * POST JSON to API (webhook.site for testing)
 * Note: Date objects in payload will serialize to ISO strings automatically.
 */
async function postJson(url, body) {
  const res = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });

  // Try to parse JSON; fall back to text if not JSON.
  let parsed = null;
  let rawText = "";
  const ct = (res.headers.get("content-type") || "").toLowerCase();
  if (ct.includes("application/json")) {
    try { parsed = await res.json(); } catch (_) { /* ignore */ }
  }
  if (!parsed) {
    rawText = await res.text().catch(() => "");
  }

  // Consider API-level failures too
  const failures =
    (parsed && (parsed.Failures ?? parsed.failures)) ?? 0;
  const failedActsLen =
    (parsed && ((parsed.FailedActivities ?? parsed.failedActivities) || [])).length;

  const ok = res.ok && failures === 0 && failedActsLen === 0;

  return { status: res.status, ok, body: parsed ?? rawText };
}