// style_tabs.js
// fetch_ebay.js creates each new month tab with its labels only. The original
// tabs (Jun-Dec 2026) were styled in the uploaded workbook, so a new tab would
// otherwise look bare (first seen with Jan 2027). This script gives the current
// and previous UK month tabs the same look as those originals, once per tab:
// a tab whose A1 title is empty is treated as unstyled. It also highlights
// today's order rows every cycle, because Graph could not create the
// conditional format the original tabs use for that (seen 1 Jan 2027).
// From 2027 it also builds the "Year <yyyy>" summary tab once per year.
// Every call is best-effort and logged; nothing here can break the order sync.

const MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
const NAVY = "#1F3864", BLUE = "#2E75B6", GRID = "#BFBFBF", TODAY = "#FFF2CC", GBP = "£#,##0.00";
const TITLE = "Suburbia — eBay (auto-updated)";

async function msToken() {
  const tenant = process.env.MS_TENANT_ID || "consumers";
  const p = { client_id: process.env.MS_CLIENT_ID, grant_type: "refresh_token", refresh_token: process.env.MS_REFRESH_TOKEN, scope: "Files.ReadWrite offline_access" };
  if (process.env.MS_CLIENT_SECRET) p.client_secret = process.env.MS_CLIENT_SECRET;
  const r = await fetch(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body: new URLSearchParams(p) });
  if (!r.ok) throw new Error(`Microsoft token refresh failed: ${r.status} ${await r.text()}`);
  return (await r.json()).access_token;
}

const WB = (ver = "v1.0") => `https://graph.microsoft.com/${ver}/me/drive/items/${process.env.ONEDRIVE_FILE_ID}/workbook`;
const ws = (tab, ver) => `${WB(ver)}/worksheets('${encodeURIComponent(tab)}')`;
const rng = (tab, addr, ver) => `${ws(tab, ver)}/range(address='${addr}')`;

async function g(token, url, method = "GET", body, attempt = 1) {
  const r = await fetch(url, { method, headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" }, body: body === undefined ? undefined : JSON.stringify(body) });
  if (!r.ok) {
    const text = (await r.text()).slice(0, 200);
    if ((r.status >= 500 || r.status === 429 || r.status === 423) && attempt < 5) {
      await new Promise((res) => setTimeout(res, 1500 * attempt));
      return g(token, url, method, body, attempt + 1);
    }
    throw new Error(`${method} ${r.status} ${text}`);
  }
  return r.status === 204 ? null : r.json();
}

// Best-effort wrapper: log and carry on.
async function step(label, fn) {
  try { await fn(); } catch (e) { console.log(`style: ${label} skipped (${e.message})`); }
}

function londonParts(date) {
  const f = new Intl.DateTimeFormat("en-GB", { timeZone: "Europe/London", year: "numeric", month: "2-digit", day: "2-digit" });
  const o = {};
  for (const p of f.formatToParts(date)) if (p.type !== "literal") o[p.type] = p.value;
  return o;
}

async function styleTab(token, tab) {
  const fmt = (addr, part, body) => step(`${addr} ${part || "format"}`, () => g(token, `${rng(tab, addr)}/format${part ? "/" + part : ""}`, "PATCH", body));
  const merge = (addr) => step(`merge ${addr}`, () => g(token, `${rng(tab, addr)}/merge`, "POST", { across: false }));
  const values = (addr, v) => step(`values ${addr}`, () => g(token, rng(tab, addr), "PATCH", { values: v }));
  const numFmt = (addr, rows, cols, f) => step(`numberFormat ${addr}`, () => g(token, rng(tab, addr), "PATCH", { numberFormat: Array.from({ length: rows }, () => Array(cols).fill(f)) }));
  const borders = async (addr) => {
    for (const side of ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideVertical", "InsideHorizontal"]) {
      await fmt(addr, `borders/${side}`, { style: "Continuous", weight: "Thin", color: GRID });
    }
  };

  // Column widths (points) and the title / band row heights.
  const widths = { A: 58, B: 105, C: 53, D: 210, E: 47, G: 53, H: 11, I: 58, J: 126, K: 68, L: 53, M: 11, N: 95, O: 63, P: 11, Q: 150, R: 63, U: 11, V: 210, W: 47, X: 58 };
  for (const [col, w] of Object.entries(widths)) await fmt(`${col}1`, "", { columnWidth: w });
  await fmt("A1", "", { rowHeight: 24 });
  await fmt("A2", "", { rowHeight: 20.1 });

  // Section bands on row 2: navy, white bold 12, merged across each section.
  await values("I2", [["OTHER EXPENDITURE  (you fill this in)"]]);
  for (const band of ["A2:G2", "I2:L2", "N2:O2", "Q2:T2", "V2:X2"]) {
    await merge(band);
    await fmt(band, "fill", { color: NAVY });
    await fmt(band, "font", { bold: true, color: "#FFFFFF", size: 12, name: "Calibri" });
    await fmt(band, "", { horizontalAlignment: "Left", verticalAlignment: "Center" });
  }

  // Column headers on row 4: blue, white bold, centred, light borders.
  for (const hdr of ["A4:G4", "I4:L4", "Q4:T4", "V4:X4"]) {
    await fmt(hdr, "fill", { color: BLUE });
    await fmt(hdr, "font", { bold: true, color: "#FFFFFF", size: 11, name: "Calibri" });
    await fmt(hdr, "", { horizontalAlignment: "Center", verticalAlignment: "Center" });
    if (hdr !== "V4:X4") await borders(hdr);
  }

  // SUMMARY box N4:O14.
  await borders("N4:O14");
  await fmt("O4:O14", "", { horizontalAlignment: "Right" });
  await step("numberFormat O4:O14", () => g(token, rng(tab, "O4:O14"), "PATCH", {
    numberFormat: [[GBP], [GBP], [GBP], [GBP], [GBP], [GBP], [GBP], [GBP], ["0.0%"], ["#,##0"], [GBP]],
  }));
  await fmt("N6:O6", "fill", { color: "#DDEBF7" });
  await fmt("N6:O6", "font", { bold: true });
  await fmt("N11:O11", "fill", { color: "#E2EFDA" });
  await fmt("N11:O11", "font", { bold: true, color: "#375623" });

  // BY ACCOUNT Q5:T10: borders, £ figures, banded rows.
  await borders("Q5:T10");
  await fmt("R5:T10", "", { horizontalAlignment: "Right" });
  await numFmt("R5:T10", 6, 3, GBP);
  for (const band of ["Q6:T6", "Q8:T8", "Q10:T10"]) await fmt(band, "fill", { color: "#F2F2F2" });

  // Data column formats (the sync writes values only, so these persist).
  await numFmt("A6:A2000", 1995, 1, "@");
  await numFmt("E6:E2000", 1995, 1, "#,##0");
  await numFmt("F6:G2000", 1995, 2, GBP);
  await numFmt("I6:I400", 395, 1, "@");
  await numFmt("L6:L400", 395, 1, GBP);
  await numFmt("W6:W100", 95, 1, "#,##0");
  await numFmt("X6:X100", 95, 1, GBP);

  // Title last: it is also the "already styled" marker, so a run that dies
  // part way through simply tries again next cycle.
  await merge("A1:G1");
  await fmt("A1:G1", "font", { bold: true, color: NAVY, size: 16, name: "Calibri" });
  await values("A1", [[TITLE]]);
  console.log(`style: ${tab} styled`);
}

// Rows are sorted newest first, so today's orders are a block at the top of
// the income area. Clear any old static highlight, then fill today's block.
// On the previous month's tab this only clears (its last day is no longer today).
async function highlightToday(token, tab, todayStr, isCurrent) {
  await step(`today highlight ${tab}`, async () => {
    await g(token, `${rng(tab, "A6:G2000")}/format/fill/clear`, "POST");
    if (!isCurrent) return;
    const col = await g(token, `${rng(tab, "A6:A400")}?$select=values`);
    const vals = (col && col.values) || [];
    let n = 0;
    while (n < vals.length && String(vals[n][0]) === todayStr) n++;
    if (n > 0) await g(token, `${rng(tab, `A6:G${5 + n}`)}/format/fill`, "PATCH", { color: TODAY });
  });
}

// Year <yyyy> summary tab, same layout as the original "Year 2026" tab: one row
// per month pulling that month's SUMMARY box (O4:O13), plus a TOTAL row.
// INDIRECT is used so months whose tab does not exist yet simply show 0 and
// fill in by themselves once the sync creates the tab.
async function ensureYearTab(token, sheets, year) {
  const tab = `Year ${year}`;
  if (!sheets.includes(tab)) {
    await g(token, `${WB()}/worksheets/add`, "POST", { name: tab });
    console.log(`style: created ${tab}`);
  } else {
    const a1 = await g(token, `${rng(tab, "A1")}?$select=values`);
    if (a1 && a1.values && a1.values[0] && a1.values[0][0]) return; // already built
  }
  const fmt = (addr, part, body) => step(`${tab} ${addr} ${part || "format"}`, () => g(token, `${rng(tab, addr)}/format${part ? "/" + part : ""}`, "PATCH", body));
  const src = ["O4", "O5", "O6", "O7", "O8", "O9", "O10", "O11", "O13"]; // sales, refunds, net income, fees, ads, postage, other, net profit, orders
  const rows = MONTHS.map((mon) => [mon, ...src.map((c) => `=IFERROR(INDIRECT("'${mon} ${year}'!${c}"),0)`)]);
  const total = ["TOTAL", ..."BCDEFGHIJ".split("").map((c) => `=SUM(${c}4:${c}15)`)];

  await step(`${tab} headers`, () => g(token, rng(tab, "A3:J3"), "PATCH", { values: [["MONTH", "ITEM SALES", "REFUNDS", "NET INCOME", "EBAY FEES", "ADS", "POSTAGE", "OTHER", "NET PROFIT", "ORDERS"]] }));
  await step(`${tab} formulas`, () => g(token, rng(tab, "A4:J16"), "PATCH", { formulas: [...rows, total] }));
  await step(`${tab} numberFormat`, () => g(token, rng(tab, "B4:J16"), "PATCH", { numberFormat: Array.from({ length: 13 }, () => [...Array(8).fill(GBP), "#,##0"]) }));

  await fmt("A1", "", { columnWidth: 70 });
  for (const c of "BCDEFGHIJ") await fmt(`${c}1`, "", { columnWidth: 80 });
  await fmt("A1", "", { rowHeight: 24 });
  await fmt("A3:J3", "fill", { color: BLUE });
  await fmt("A3:J3", "font", { bold: true, color: "#FFFFFF", size: 11, name: "Calibri" });
  await fmt("A3:J3", "", { horizontalAlignment: "Center", verticalAlignment: "Center" });
  await fmt("B4:J16", "", { horizontalAlignment: "Right" });
  for (let r = 5; r <= 15; r += 2) await fmt(`A${r}:J${r}`, "fill", { color: "#F2F2F2" });
  await fmt("A16:J16", "fill", { color: "#DDEBF7" });
  await fmt("A16:J16", "font", { bold: true });
  for (const side of ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideVertical", "InsideHorizontal"]) {
    await fmt("A3:J16", `borders/${side}`, { style: "Continuous", weight: "Thin", color: GRID });
  }
  await step(`${tab} tab colour`, () => g(token, ws(tab), "PATCH", { tabColor: NAVY }));

  // Title last: it marks the tab as finished.
  await step(`${tab} merge title`, () => g(token, `${rng(tab, "A1:J1")}/merge`, "POST", { across: false }));
  await fmt("A1:J1", "font", { bold: true, color: NAVY, size: 16, name: "Calibri" });
  await step(`${tab} title`, () => g(token, rng(tab, "A1"), "PATCH", { values: [[`YEAR-TO-DATE ${year}`]] }));
  console.log(`style: ${tab} built`);
}

async function main() {
  if (!process.env.ONEDRIVE_FILE_ID) throw new Error("ONEDRIVE_FILE_ID not set");
  const token = await msToken();
  const sheets = ((await g(token, `${WB()}/worksheets?$select=name`)).value || []).map((w) => w.name);
  const now = londonParts(new Date());
  const todayStr = `${now.day}.${now.month}.${now.year}`;
  let y = +now.year, m = +now.month;
  const current = `${MONTHS[m - 1]} ${y}`;
  m -= 1; if (m < 1) { m = 12; y -= 1; }
  const previous = `${MONTHS[m - 1]} ${y}`;
  for (const tab of [current, previous]) {
    if (!sheets.includes(tab)) continue;
    const a1 = await g(token, `${rng(tab, "A1")}?$select=values`);
    const title = a1 && a1.values && a1.values[0] && a1.values[0][0];
    if (!title) await styleTab(token, tab);
    // Only tabs this script created need the static highlight; the original
    // tabs (up to Dec 2026) carry a conditional format that does it already.
    const tabKey = (+tab.slice(4)) * 12 + MONTHS.indexOf(tab.slice(0, 3)) + 1;
    if (tabKey >= 2027 * 12 + 1) await highlightToday(token, tab, todayStr, tab === current);
  }
  if (+now.year >= 2027) await step(`Year ${now.year} tab`, () => ensureYearTab(token, sheets, +now.year));
}

main().catch((e) => { console.log(`style: skipped this cycle (${e.message})`); });
