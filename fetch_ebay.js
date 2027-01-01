// fetch_ebay.js  (rebuild-from-live, accurate net figures)
//
// Each run REBUILDS the current month tab from live eBay data, so cancelled /
// refunded orders self-correct. Layout per month tab:
//   INCOME      A:G  DATE / CUSTOMER / POSTCODE / PRODUCT / QUANTITY / UNIT £ / TOTAL £
//   MANUAL EXP  I:L  you fill in (never touched by the sync)
//   SUMMARY     N:O  item sales, refunds, net income, eBay fees, ad fees,
//                    postage, other exp, net profit, margin, orders, AOV
//   BY ACCOUNT  Q:T  per-account income + fees + ad fees
//   BEST SELLERS V:X top products by quantity + sales
// eBay fees, ad fees, postage and refunds are running totals from the ledger.

const crypto = require("crypto");
const { SCOPES, refreshTokenFor } = require("./vault");

const ACCOUNTS = [1, 2, 3, 4, 5, 6].map((i) => ({ idx: i }));
// Real eBay shop names for the BY ACCOUNT panel (slots 1-6).
const ACCOUNT_NAMES = ["superfly", "aqualightingsolutions", "autolightingsolutions", "lightingdepot", "premiumlightingsolutions", "vividlighting"];
const MONTHS = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
// SCOPES comes from vault.js so the rotate job verifies tokens against the same scopes.

// ---------------------------------------------------------------- eBay
async function ebayAccessToken(refreshToken) {
  const creds = Buffer.from(`${process.env.EBAY_APP_ID}:${process.env.EBAY_CERT_ID}`).toString("base64");
  const r = await fetch("https://api.ebay.com/identity/v1/oauth2/token", {
    method: "POST", headers: { Authorization: `Basic ${creds}`, "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({ grant_type: "refresh_token", refresh_token: refreshToken, scope: SCOPES }),
  });
  if (!r.ok) throw new Error(`eBay token refresh failed: ${r.status} ${await r.text()}`);
  return (await r.json()).access_token;
}

// eBay answers 204 No Content (an empty body) when an account has no orders or
// transactions in the window. Treat that as an empty page, not a failure:
// a quiet store used to be flagged "NOT SYNCED: re-authorise" because of it.
async function readJson(r) {
  const text = await r.text();
  return text.trim() ? JSON.parse(text) : {};
}

async function ebayFetchOrders(accessToken, sinceIso) {
  const orders = [];
  let url = `https://api.ebay.com/sell/fulfillment/v1/order?${new URLSearchParams({ filter: `creationdate:[${sinceIso}..]`, limit: "200" })}`;
  while (url) {
    const r = await fetch(url, { headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" } });
    if (!r.ok) throw new Error(`eBay order fetch failed: ${r.status} ${await r.text()}`);
    const j = await readJson(r);
    if (j.orders) orders.push(...j.orders);
    url = j.next || null;
  }
  return orders;
}

function signHeaders(method, pathOnly, authority) {
  const jwe = process.env.EBAY_SIGNING_KEY;
  const created = Math.floor(Date.now() / 1000);
  const params = `("x-ebay-signature-key" "@method" "@path" "@authority");created=${created}`;
  const base =
    `"x-ebay-signature-key": ${jwe}\n"@method": ${method}\n"@path": ${pathOnly}\n"@authority": ${authority}\n"@signature-params": ${params}`;
  const keyObj = crypto.createPrivateKey({ key: Buffer.from(process.env.EBAY_SIGNING_PRIVATE, "base64"), format: "der", type: "pkcs8" });
  const sig = crypto.sign(null, Buffer.from(base, "utf8"), keyObj);
  return { "x-ebay-signature-key": jwe, "Signature-Input": `sig1=${params}`, "Signature": `sig1=:${sig.toString("base64")}:` };
}

async function ebayFetchTransactions(accessToken, sinceIso) {
  const txns = [];
  let url = `https://apiz.ebay.com/sell/finances/v1/transaction?${new URLSearchParams({ filter: `transactionDate:[${sinceIso}..]`, limit: "200" })}`;
  while (url) {
    const u = new URL(url);
    const r = await fetch(url, { headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json", ...signHeaders("GET", u.pathname, u.host) } });
    if (!r.ok) throw new Error(`eBay finances fetch failed: ${r.status} ${await r.text()}`);
    const j = await readJson(r);
    if (j.transactions) txns.push(...j.transactions);
    url = j.next || null;
  }
  return txns;
}

function feeAmount(t) {
  if (t.totalFeeAmount && t.totalFeeAmount.value) return Math.abs(parseFloat(t.totalFeeAmount.value));
  let f = 0;
  for (const li of t.orderLineItems || []) for (const mf of li.marketplaceFees || []) f += Math.abs(parseFloat(mf.amount?.value || 0));
  return f;
}

// promoted listings / advertising fees vs ordinary selling fees
const isAdFee = (ft) => /AD[_ ]?FEE|ADVERT|PROMOT/i.test(String(ft || ""));
function splitFees(t) {
  let sell = 0, ad = 0, hadDetail = false;
  for (const li of t.orderLineItems || []) for (const mf of li.marketplaceFees || []) {
    hadDetail = true;
    const amt = Math.abs(parseFloat(mf.amount?.value || 0));
    if (isAdFee(mf.feeType)) ad += amt; else sell += amt;
  }
  if (!hadDetail) {
    const amt = Math.abs(parseFloat(t.totalFeeAmount?.value || 0));
    if (isAdFee(t.feeType)) ad += amt; else sell += amt;
  }
  return { sell, ad };
}

// ---------------------------------------------------------------- Graph
async function msToken() {
  const tenant = process.env.MS_TENANT_ID || "consumers";
  const p = { client_id: process.env.MS_CLIENT_ID, grant_type: "refresh_token", refresh_token: process.env.MS_REFRESH_TOKEN, scope: "Files.ReadWrite offline_access" };
  if (process.env.MS_CLIENT_SECRET) p.client_secret = process.env.MS_CLIENT_SECRET;
  const r = await fetch(`https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body: new URLSearchParams(p) });
  if (!r.ok) throw new Error(`Microsoft token refresh failed: ${r.status} ${await r.text()}`);
  return (await r.json()).access_token;
}
const FID = () => process.env.ONEDRIVE_FILE_ID;
const WB = () => `https://graph.microsoft.com/v1.0/me/drive/items/${FID()}/workbook`;
const wsPath = (n) => `${WB()}/worksheets('${encodeURIComponent(n)}')`;
async function gfetch(token, url, opts = {}, attempt = 1) {
  const r = await fetch(url, { ...opts, headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json", ...(opts.headers || {}) } });
  if (!r.ok) {
    const body = (await r.text()).slice(0, 200);
    // Transient Graph errors (503/500/429/locked) — back off and retry so a
    // blip between a clear and a write can't leave a section blank.
    const transient = r.status >= 500 || r.status === 429 || r.status === 423;
    if (transient && attempt < 6) {
      await new Promise((res) => setTimeout(res, 1500 * attempt));
      return gfetch(token, url, opts, attempt + 1);
    }
    throw new Error(`Graph ${opts.method || "GET"} -> ${r.status} ${body}`);
  }
  return r.status === 204 ? null : r.json();
}
const listSheets = async (token) => ((await gfetch(token, `${WB()}/worksheets?$select=name`)).value || []).map((w) => w.name);
const patch = (token, tab, addr, values) => gfetch(token, `${wsPath(tab)}/range(address='${addr}')`, { method: "PATCH", body: JSON.stringify({ values }) });
const clearRange = (token, tab, addr) => gfetch(token, `${wsPath(tab)}/range(address='${addr}')/clear`, { method: "POST", body: JSON.stringify({ applyTo: "Contents" }) });

async function ensureMonthTab(token, name, existing) {
  if (existing.includes(name)) return;
  await gfetch(token, `${WB()}/worksheets/add`, { method: "POST", body: JSON.stringify({ name }) });
  await patch(token, name, "A2", [["INCOME"]]);
  await patch(token, name, "I2", [["OTHER EXPENDITURE (you fill in)"]]);
  await patch(token, name, "N2", [["SUMMARY"]]);
  await patch(token, name, "Q2", [["BY ACCOUNT"]]);
  await patch(token, name, "V2", [["BEST SELLERS"]]);
  await patch(token, name, "A4:G4", [["DATE", "CUSTOMER", "POSTCODE", "PRODUCT", "QUANTITY", "UNIT £", "TOTAL £"]]);
  await patch(token, name, "I4:L4", [["DATE", "DESCRIPTION", "CATEGORY", "£"]]);
  await patch(token, name, "Q4:T4", [["ACCOUNT", "INCOME £", "FEES £", "AD FEES £"]]);
  await patch(token, name, "V4:X4", [["PRODUCT", "QTY", "SALES £"]]);
  await patch(token, name, "N4:O14", [
    ["Item sales", "=SUM($G$6:$G$100000)"], ["Refunds (deducted)", 0], ["Net income", "=O4-O5"],
    ["eBay fees", 0], ["Promoted/ad fees", 0], ["Postage", 0], ["Other expenditure", "=SUM($L$6:$L$100000)"],
    ["Net profit", "=O6-O7-O8-O9-O10"], ["Profit margin", "=IF(O6=0,0,O11/O6)"], ["Orders", 0], ["Avg order value", "=IF(O13=0,0,O6/O13)"],
  ]);
  await patch(token, name, "Q5:Q10", ACCOUNT_NAMES.map((n) => [n]));
  existing.push(name);
}

// All day/month bucketing uses UK local time (Europe/London) so a sale made
// just after midnight BST lands on the correct UK day/month, not the UTC one
// (the GitHub runner clock is UTC, an hour behind during British Summer Time).
const TZ = "Europe/London";
function londonParts(date) {
  if (!(date instanceof Date) || isNaN(date)) date = new Date(); // guard bad/missing dates
  const f = new Intl.DateTimeFormat("en-GB", { timeZone: TZ, hourCycle: "h23", year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", second: "2-digit" });
  const o = {};
  for (const p of f.formatToParts(date)) if (p.type !== "literal") o[p.type] = p.value;
  if (o.hour === "24") o.hour = "00";
  return o;
}
// Convert a London wall-clock time to the matching UTC ISO instant (BST/GMT aware).
function londonWallToUtcIso(y, mo, d, h, mi, s) {
  const wanted = Date.UTC(y, mo - 1, d, h, mi, s);
  const lp = londonParts(new Date(wanted));
  const shown = Date.UTC(+lp.year, +lp.month - 1, +lp.day, +lp.hour, +lp.minute, +lp.second);
  const offset = shown - wanted; // how far London is ahead of UTC at that instant
  return new Date(wanted - offset).toISOString();
}
const ddmmyyyy = (iso) => { const p = londonParts(new Date(iso)); return `${p.day}.${p.month}.${p.year}`; };
const tabFor = (iso) => { const p = londonParts(new Date(iso)); return `${MONTHS[+p.month - 1]} ${p.year}`; };
const dateKey = (s) => { const [d, m, y] = String(s).split("."); return (+y) * 10000 + (+m) * 100 + (+d); };
const round2 = (n) => Math.round(n * 100) / 100;
// Fetch from the start of the PREVIOUS UK month, so at a month boundary we
// rebuild both months correctly (current + the one just ended).
const rangeStartIso = () => { const p = londonParts(new Date()); let y = +p.year, mo = +p.month - 1; if (mo < 1) { mo = 12; y -= 1; } return londonWallToUtcIso(y, mo, 1, 0, 0, 0); };

// ---------------------------------------------------------------- main
async function main() {
  if (!FID()) throw new Error("ONEDRIVE_FILE_ID not set");
  const token = await msToken();
  const sheets = await listSheets(token);
  // Strip the legacy TOTAL row (Q11:T11 — values + formatting) from EVERY tab,
  // not just the current month, so no stale total lingers on other months.
  for (const s of sheets) {
    try { await gfetch(token, `${wsPath(s)}/range(address='Q11:T11')/clear`, { method: "POST", body: JSON.stringify({ applyTo: "All" }) }); } catch (_) {}
  }
  const since = rangeStartIso();

  // Every order / transaction is bucketed into its UK-month tab, so a run that
  // spans a month boundary rebuilds BOTH months correctly.
  const byMonth = {};
  const bucket = (tab) => (byMonth[tab] ||= { income: [], perAcc: {}, refunds: 0, fees: 0, ads: 0, feeCredits: 0, postage: 0, orderIds: new Set() });

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const failed = [];

  for (const acc of ACCOUNTS) {
    const refresh = refreshTokenFor(acc.idx); // tokens/<n>.enc if rotated, else the EBAY_REFRESH_TOKEN_<n> secret
    if (!refresh) { failed.push(acc.idx); continue; }

    let ok = false, lastErr;
    for (let attempt = 1; attempt <= 3 && !ok; attempt++) {
      try {
        const access = await ebayAccessToken(refresh);
        const orders = await ebayFetchOrders(access, since);
        const txns = await ebayFetchTransactions(access, since);

        // accumulate into a local per-month map so a retry can never double-count
        const lm = {};
        const lb = (tab) => (lm[tab] ||= { income: [], ids: new Set(), inc: 0, fees: 0, ads: 0, cred: 0, ref: 0, post: 0 });
        for (const o of orders) {
          const cs = o.cancelStatus?.cancelState;
          if (cs && cs !== "NONE_REQUESTED") continue;
          const b = lb(tabFor(o.creationDate));
          b.ids.add(o.orderId);
          const ship = o.fulfillmentStartInstructions?.[0]?.shippingStep?.shipTo;
          const customer = ship?.fullName || "";
          const postcode = ship?.contactAddress?.postalCode || "";
          for (const li of o.lineItems || []) {
            const qty = li.quantity || 1;
            const lineCost = parseFloat(li.lineItemCost?.value || 0);
            const unit = qty ? round2(lineCost / qty) : lineCost;
            const row = [ddmmyyyy(o.creationDate), customer, postcode, li.title || "", qty, unit, round2(lineCost)];
            row._ts = Date.parse(o.creationDate) || 0; // sort key only, never written to the sheet
            row._oid = o.orderId; // for the TODAY counter, never written to the sheet
            b.income.push(row);
            b.inc += lineCost;
          }
        }
        for (const t of txns) {
          const b = lb(tabFor(t.transactionDate));
          // bookingEntry CREDIT = money back to the seller (a voided label, a
          // refunded fee) so it must SUBTRACT, not add. Ignoring the sign was
          // over-stating postage and fees whenever a label/charge was reversed.
          const sgn = t.bookingEntry === "CREDIT" ? -1 : 1;
          const signed = sgn * Math.abs(parseFloat(t.amount?.value || 0));
          if (t.transactionType === "SALE") { const s = splitFees(t); b.fees += s.sell; b.ads += s.ad; }
          else if (t.transactionType === "NON_SALE_CHARGE") { if (isAdFee(t.feeType)) b.ads += signed; else b.fees += signed; }
          else if (t.transactionType === "SHIPPING_LABEL") b.post += signed;
          else if (t.transactionType === "REFUND") { b.ref += Math.abs(parseFloat(t.amount?.value || 0)); b.cred += feeAmount(t); }
        }

        // commit this account's locals into the global per-month buckets
        for (const tab of Object.keys(lm)) {
          const L = lm[tab], g = bucket(tab);
          g.income.push(...L.income);
          for (const id of L.ids) g.orderIds.add(id);
          g.perAcc[acc.idx] = { income: L.inc, fees: L.fees, ads: L.ads, feeCredits: L.cred };
          g.fees += L.fees; g.ads += L.ads; g.feeCredits += L.cred; g.refunds += L.ref; g.postage += L.post;
        }
        ok = true;
        console.log(`Account ${acc.idx}: ${orders.length} orders, ${txns.length} txns`);
      } catch (e) {
        lastErr = e;
        if (attempt < 3) await sleep(2500 * attempt);
      }
    }
    if (!ok) { console.error(`Account ${acc.idx} failed after 3 attempts: ${lastErr && lastErr.message}`); failed.push(acc.idx); }
  }

  // One dead token (e.g. after a password change on that eBay account) must
  // not freeze the whole sheet. If a single account fails, write the other
  // five and flag the failed one in BY ACCOUNT; its rows and figures are
  // simply missing until it is re-authorised. Anything wider looks like an
  // eBay outage, so abort rather than wipe good data.
  if (failed.length > 1) {
    throw new Error(`Aborting write — accounts [${failed.join(", ")}] could not be fetched this run; keeping the last complete figures.`);
  }
  if (failed.length) {
    console.warn(`Account ${failed[0]} (${ACCOUNT_NAMES[failed[0] - 1]}) not synced this run: its token needs re-authorising (update EBAY_REFRESH_TOKEN_${failed[0]}). Writing the other accounts.`);
  }

  for (const tab of Object.keys(byMonth)) {
    const M = byMonth[tab];
    M.income.sort((a, b) => (b._ts - a._ts) || (dateKey(b[0]) - dateKey(a[0]))); // newest first (top), oldest last; exact order time within a day
    const fees = round2(M.fees - M.feeCredits), ads = round2(M.ads), refunds = round2(M.refunds), postage = round2(M.postage);

    // best sellers: aggregate by product title across all accounts
    const prodMap = new Map();
    for (const r of M.income) {
      const title = r[3] || "(no title)";
      const cur = prodMap.get(title) || { qty: 0, sales: 0 };
      cur.qty += Number(r[4]) || 0;
      cur.sales += Number(r[6]) || 0;
      prodMap.set(title, cur);
    }
    const best = [...prodMap.entries()]
      .sort((a, b) => b[1].qty - a[1].qty || b[1].sales - a[1].sales)
      .slice(0, 15)
      .map(([title, v]) => [title, v.qty, round2(v.sales)]);

    await ensureMonthTab(token, tab, sheets);
    // Write rows FIRST, then clear only the rows below the new data. A failure
    // can therefore never leave a populated section blank.
    if (M.income.length) await patch(token, tab, `A6:G${5 + M.income.length}`, M.income);
    await clearRange(token, tab, `A${6 + M.income.length}:G100000`);
    await patch(token, tab, "O5", [[refunds]]);
    await patch(token, tab, "O7", [[fees]]);
    await patch(token, tab, "O8", [[ads]]);
    await patch(token, tab, "O9", [[postage]]);
    await patch(token, tab, "O13", [[M.orderIds.size]]);
    // per-account rows: [name, income, fees, adFees] — sorted by highest income
    const accCombined = [];
    for (let i = 1; i <= 6; i++) {
      const p = M.perAcc[i] || { income: 0, fees: 0, ads: 0, feeCredits: 0 };
      const label = failed.includes(i) ? `${ACCOUNT_NAMES[i - 1]} (NOT SYNCED: re-authorise)` : ACCOUNT_NAMES[i - 1];
      accCombined.push([label, round2(p.income), round2(p.fees - p.feeCredits), round2(p.ads)]);
    }
    accCombined.sort((a, b) => b[1] - a[1]);
    await patch(token, tab, "Q5:Q10", accCombined.map((r) => [r[0]]));
    await patch(token, tab, "R5:T10", accCombined.map((r) => [r[1], r[2], r[3]]));
    try {
      await gfetch(token, `${wsPath(tab)}/range(address='Q1:Q10')/format`, { method: "PATCH", body: JSON.stringify({ columnWidth: 150 }) });
      // remove the old TOTAL row entirely (values + formatting)
      await gfetch(token, `${wsPath(tab)}/range(address='Q11:T11')/clear`, { method: "POST", body: JSON.stringify({ applyTo: "All" }) });
    } catch (_) {}
    if (best.length) await patch(token, tab, `V6:X${5 + best.length}`, best);
    await clearRange(token, tab, `V${6 + best.length}:X100`);

    // TODAY panel inside the SUMMARY box (N15:O16, under Avg order value) on the
    // current UK month tab only: orders and sales value so far today, refreshed
    // every sync; cleared on other tabs. Row 1 is off limits (merged title cell).
    // Fully wrapped: a cosmetic write must never be able to break the order sync.
    try {
      const nowIso = new Date().toISOString();
      if (tab === tabFor(nowIso)) {
        const todayStr = ddmmyyyy(nowIso);
        const todayRows = M.income.filter((r) => r[0] === todayStr);
        const todayOrders = new Set(todayRows.map((r) => r._oid)).size;
        const todayValue = round2(todayRows.reduce((sum, r) => sum + (Number(r[6]) || 0), 0));
        // Row 15 stays blank as a spacer under Avg order value; the panel sits in N16:O17
        await clearRange(token, tab, "N15:O15");
        await patch(token, tab, "N16:O17", [["Today's orders", todayOrders], ["Today's sales", todayValue]]);
        await gfetch(token, `${wsPath(tab)}/range(address='O16:O17')`, { method: "PATCH", body: JSON.stringify({ numberFormat: [["0"], ["£#,##0.00"]] }) });
        await gfetch(token, `${wsPath(tab)}/range(address='N16:O17')/format/font`, { method: "PATCH", body: JSON.stringify({ bold: true }) });
        // Same fill as today's order rows: read the colour from the income area's
        // conditional format rule so the panel always matches whatever is set there
        let fill = "#FFF2CC";
        try {
          const cfs = await gfetch(token, `${wsPath(tab)}/range(address='A6')/conditionalFormats`);
          const custom = ((cfs && cfs.value) || []).find((c) => String(c.type).toLowerCase() === "custom");
          if (custom) {
            const f = await gfetch(token, `${wsPath(tab)}/range(address='A6')/conditionalFormats/${encodeURIComponent(custom.id)}/custom/format/fill`);
            if (f && f.color) fill = f.color;
          }
        } catch (_) {}
        await gfetch(token, `${wsPath(tab)}/range(address='N16:O17')/format/fill`, { method: "PATCH", body: JSON.stringify({ color: fill }) });
      } else {
        await gfetch(token, `${wsPath(tab)}/range(address='N15:O17')/clear`, { method: "POST", body: JSON.stringify({ applyTo: "All" }) });
      }
    } catch (e) {
      console.log(`today panel skipped: ${e.message}`);
    }

    console.log(`${tab}: ${M.income.length} income rows, ${M.orderIds.size} orders, fees £${fees}, ads £${ads}, postage £${postage}, refunds £${refunds}`);
  }

  // Make the workbook open on the current UK month. Excel shows whichever sheet
  // sits in the first position, so order the tabs as [current month, upcoming
  // months, past months, Year] every run. This tracks forward automatically.
  try {
    const curTab = tabFor(new Date().toISOString());
    const key = (n) => { const [mon, yr] = n.split(" "); return (+yr) * 12 + MONTHS.indexOf(mon); };
    const monthTabs = sheets.filter((n) => /^[A-Za-z]{3} \d{4}$/.test(n) && MONTHS.includes(n.slice(0, 3)));
    const yearTabs = sheets.filter((n) => /^Year /.test(n));
    const curKey = key(curTab);
    const future = monthTabs.filter((n) => key(n) > curKey).sort((a, b) => key(a) - key(b));
    const past = monthTabs.filter((n) => key(n) < curKey).sort((a, b) => key(a) - key(b));
    const cur = monthTabs.filter((n) => key(n) === curKey);
    const ordered = [...cur, ...future, ...past, ...yearTabs];
    for (let i = 0; i < ordered.length; i++) {
      await gfetch(token, wsPath(ordered[i]), { method: "PATCH", body: JSON.stringify({ position: i }) });
    }
    try { await gfetch(token, `${wsPath(curTab)}/activate`, { method: "POST" }); } catch (_) {}
  } catch (_) {}
}

main().catch((e) => { console.error(e); process.exit(1); });
