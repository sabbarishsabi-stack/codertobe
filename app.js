// =========================================================================
// Seatcount — M365 License Dashboard
// Talks directly to Microsoft Graph from the browser using MSAL.js
// (Authorization Code + PKCE, no client secret needed for an SPA).
// =========================================================================

// ---- CONFIG --------------------------------------------------------------
// Filled in from the sign-in form at runtime. You can also hardcode these
// and skip the form if you're deploying this for a single fixed tenant.
let msalConfig = null;
let msalInstance = null;
let graphAccount = null;

const GRAPH_SCOPES = ["User.Read.All", "Organization.Read.All"];
const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

// ---- STATE ----------------------------------------------------------------
let state = {
  skus: [],          // raw subscribedSku objects
  users: [],         // raw user objects with assignedLicenses, expanded
  isDemo: false,
};

// SKUs actually shown in the dashboard — only those in the VISIBLE_SKU_PART_NUMBERS
// allow-list (see sku-names.js). Edit that list to change which licenses appear.
function visibleSkus() {
  return state.skus.filter(s => isVisibleSku(s.skuPartNumber));
}

// ---- DOM refs ---------------------------------------------------------
const el = (id) => document.getElementById(id);

// =========================================================================
// AUTH
// =========================================================================

function showAuthError(msg) {
  const box = el("authError");
  box.textContent = msg;
  box.style.display = "block";
}

async function initMsal(clientId, tenantId) {
  msalConfig = {
    auth: {
      clientId: clientId,
      authority: `https://login.microsoftonline.com/${tenantId || "common"}`,
      redirectUri: window.location.origin + window.location.pathname,
    },
    cache: { cacheLocation: "sessionStorage" },
  };
  msalInstance = new msal.PublicClientApplication(msalConfig);
  await msalInstance.initialize();

  // Handle redirect response if we're coming back from Microsoft
  const response = await msalInstance.handleRedirectPromise();
  if (response) {
    graphAccount = response.account;
  } else {
    const accounts = msalInstance.getAllAccounts();
    if (accounts.length > 0) graphAccount = accounts[0];
  }
}

async function signIn() {
  const clientId = el("clientId").value.trim();
  const tenantId = el("tenantId").value.trim();
  if (!clientId) {
    showAuthError("Enter the Application (client) ID from your App Registration first.");
    return;
  }
  el("authError").style.display = "none";

  if (typeof msal === "undefined") {
    showAuthError(
      "The Microsoft sign-in library (MSAL) didn't load from Microsoft's CDN (alcdn.msauth.net / alcdn.msftauth.net).\n\n" +
      "This usually means a firewall, proxy, or ad-blocker on this network is blocking those domains. " +
      "Try a different network, disable any ad-blocker/script-blocker for this page, or check your browser's console (F12 → Console/Network tab) for the specific blocked request."
    );
    return;
  }

  if (window.location.protocol === "file:") {
    showAuthError(
      "This page is open as a local file (file://), and Microsoft sign-in can't redirect back to a file:// URL — it'll fail silently in most browsers.\n\n" +
      "Fix: serve this folder over http instead. From a terminal in this folder, run:\n" +
      "  python3 -m http.server 5500\n" +
      "then open http://localhost:5500/ and add that exact URL as the SPA redirect URI in your App Registration."
    );
    return;
  }

  try {
    await initMsal(clientId, tenantId);
    // persist so a refresh remembers the tenant config (not secrets — just IDs)
    sessionStorage.setItem("seatcount_clientId", clientId);
    sessionStorage.setItem("seatcount_tenantId", tenantId);

    if (!graphAccount) {
      await msalInstance.loginRedirect({ scopes: GRAPH_SCOPES });
      return; // page will redirect away and reload
    }
    await bootDashboard();
  } catch (err) {
    console.error(err);
    showAuthError(
      "Sign-in failed: " + (err && err.errorMessage ? err.errorMessage : String(err)) +
      "\n\nCheck that the redirect URI in your App Registration exactly matches: " +
      window.location.origin + window.location.pathname
    );
  }
}

async function getGraphToken() {
  if (state.isDemo) return null;
  const req = { scopes: GRAPH_SCOPES, account: graphAccount };
  try {
    const result = await msalInstance.acquireTokenSilent(req);
    return result.accessToken;
  } catch (e) {
    const result = await msalInstance.acquireTokenRedirect(req);
    return null; // will redirect
  }
}

function signOut() {
  sessionStorage.clear();
  if (msalInstance && graphAccount) {
    msalInstance.logoutRedirect({ account: graphAccount });
  } else {
    location.reload();
  }
}

// =========================================================================
// GRAPH CALLS
// =========================================================================

async function graphFetch(path, token) {
  const res = await fetch(`${GRAPH_BASE}${path}`, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!res.ok) {
    const body = await res.text();
    throw new Error(`Graph ${res.status} on ${path}: ${body}`);
  }
  return res.json();
}

async function fetchAllPages(path, token) {
  let results = [];
  let next = `${GRAPH_BASE}${path}`;
  while (next) {
    const res = await fetch(next, { headers: { Authorization: `Bearer ${token}` } });
    if (!res.ok) throw new Error(`Graph ${res.status} on ${next}`);
    const data = await res.json();
    results = results.concat(data.value || []);
    next = data["@odata.nextLink"] || null;
  }
  return results;
}

async function loadSkus(token) {
  const data = await graphFetch("/subscribedSkus", token);
  return data.value || [];
}

async function loadUsers(token) {
  // assignedLicenses comes back as an array of { skuId, disabledPlans }
  const path = "/users?$select=id,displayName,userPrincipalName,assignedLicenses,accountEnabled,department,jobTitle&$top=999";
  return await fetchAllPages(path, token);
}

// =========================================================================
// SKU NAME RESOLUTION (see sku-names.js)
// =========================================================================

function prettyPartNumber(partNumber) {
  // Fallback for any SKU not in our lookup tables: turn SPE_E3_FOO into
  // something readable rather than showing a raw enterprise string.
  return partNumber
    .replace(/_/g, " ")
    .replace(/\bSPE\b/, "Microsoft 365")
    .replace(/\bENTERPRISEPACK\b/, "Office 365 E3")
    .trim();
}

function skuDisplayName(sku) {
  if (SKU_NAMES[sku.skuId]) return SKU_NAMES[sku.skuId];
  if (PART_NUMBER_NAMES[sku.skuPartNumber]) return PART_NUMBER_NAMES[sku.skuPartNumber];
  return prettyPartNumber(sku.skuPartNumber);
}

// =========================================================================
// DEMO DATA — lets someone explore the UI before wiring up a real tenant
// =========================================================================

function buildDemoData() {
  const demoSkus = [
    { skuId: "06ebc4ee-1bb5-47dd-8120-11324bc54e06", skuPartNumber: "SPE_E5", consumedUnits: 0, prepaidUnits: { enabled: 150, suspended: 0, warning: 0 } },
    { skuId: "26124093-3d78-432b-b5dc-48bf992543d5", skuPartNumber: "SPE_E3", consumedUnits: 0, prepaidUnits: { enabled: 400, suspended: 0, warning: 0 } },
    { skuId: "3f9f06f5-3c31-472c-985f-62d9c10ec167", skuPartNumber: "POWER_BI_PRO", consumedUnits: 0, prepaidUnits: { enabled: 50, suspended: 0, warning: 0 } },
    { skuId: "b05e124f-c7cc-45a0-a6aa-8cf78c946968", skuPartNumber: "EMS", consumedUnits: 0, prepaidUnits: { enabled: 100, suspended: 0, warning: 0 } },
    { skuId: "53818b1b-4a27-454b-8896-0dba576410e6", skuPartNumber: "PROJECTPROFESSIONAL", consumedUnits: 0, prepaidUnits: { enabled: 25, suspended: 0, warning: 0 } },
    { skuId: "440eaaa8-b3e0-484b-a8be-62870b9ba70a", skuPartNumber: "MCOEV", consumedUnits: 0, prepaidUnits: { enabled: 40, suspended: 0, warning: 0 } },
  ];
  // index by id for quick remaining-capacity lookups while assigning
  const remaining = {};
  demoSkus.forEach(s => remaining[s.skuId] = s.prepaidUnits.enabled);

  const depts = ["Engineering", "Sales", "Marketing", "Finance", "Support", "Operations", "HR"];
  const firstNames = ["Asha","Ravi","Liam","Sofia","Noah","Mei","Diego","Priya","Omar","Hana","Lucas","Ines","Kenji","Amara","Tariq","Elin","Jonas","Yara","Felix","Nadia"];
  const lastNames = ["Patel","Garcia","Nguyen","Smith","Mueller","Kobayashi","Silva","Khan","Larsen","Costa","Ivanov","Adeyemi","Park","Rossi","Dubois"];

  // try-assign helper: only grants a license if that SKU still has capacity
  function tryAssign(pool, skuId) {
    if (remaining[skuId] > 0) {
      pool.push(skuId);
      remaining[skuId]--;
    }
  }

  const demoUsers = [];
  let uid = 0;
  // 600 candidate users; actual assignment is capped by remaining seats above,
  // so totals always stay within what was "purchased" — matching how a real
  // tenant's subscribedSkus.consumedUnits can never exceed prepaidUnits.enabled.
  for (let i = 0; i < 600; i++) {
    uid++;
    const first = firstNames[i % firstNames.length];
    const last = lastNames[(i * 3) % lastNames.length];
    const dept = depts[i % depts.length];
    const enabled = Math.random() > 0.04; // ~4% disabled accounts
    const wantsLicense = Math.random() > 0.08;
    let assignedLicenses = [];

    if (wantsLicense) {
      const pool = [];
      // baseline: most people get E3 unless they roll into the E5 bucket
      if (Math.random() > 0.65) {
        tryAssign(pool, demoSkus[0].skuId); // E5
      } else {
        tryAssign(pool, demoSkus[1].skuId); // E3
      }
      if (Math.random() > 0.85) tryAssign(pool, demoSkus[2].skuId); // Power BI add-on
      if (Math.random() > 0.7) tryAssign(pool, demoSkus[3].skuId); // EMS
      if (dept === "Engineering" && Math.random() > 0.6) tryAssign(pool, demoSkus[4].skuId); // Project
      if ((dept === "Sales" || dept === "Operations") && Math.random() > 0.7) tryAssign(pool, demoSkus[5].skuId); // Teams Phone

      assignedLicenses = [...new Set(pool)].map(skuId => ({ skuId, disabledPlans: [] }));
    }

    demoUsers.push({
      id: `demo-${uid}`,
      displayName: `${first} ${last}`,
      userPrincipalName: `${first.toLowerCase()}.${last.toLowerCase()}@contoso-demo.com`,
      accountEnabled: enabled,
      department: dept,
      jobTitle: dept === "Engineering" ? "Software Engineer" : `${dept} Specialist`,
      assignedLicenses,
    });
  }

  // consumedUnits must reflect the actual assignment count per SKU, same as
  // Graph would report it — derive it from demoUsers rather than tracking
  // it separately, so the two can never drift out of sync.
  demoSkus.forEach(sku => {
    sku.consumedUnits = demoUsers.filter(u => u.assignedLicenses.some(a => a.skuId === sku.skuId)).length;
  });

  return { skus: demoSkus, users: demoUsers };
}

// =========================================================================
// BOOT
// =========================================================================

async function bootDashboard() {
  el("gate").style.display = "none";
  el("dashboard").style.display = "block";

  if (state.isDemo) {
    el("tenantLabel").textContent = "Sample data (not a live tenant)";
    el("connDot").classList.remove("live");
    el("signOutBtn").textContent = "Exit demo";
    const demo = buildDemoData();
    state.skus = demo.skus;
    state.users = demo.users;
    renderAll();
    return;
  }

  el("tenantLabel").textContent = graphAccount ? graphAccount.username : "Connected";

  try {
    const token = await getGraphToken();
    if (!token) return; // redirecting for auth
    const [skus, users] = await Promise.all([loadSkus(token), loadUsers(token)]);
    state.skus = skus;
    state.users = users;
    renderAll();
  } catch (err) {
    console.error(err);
    el("seatGridBody").innerHTML = `<div class="empty-state">Couldn't load data: ${escapeHtml(err.message)}</div>`;
  }
}

async function refreshData() {
  if (state.isDemo) return; // demo data is static
  el("refreshBtn").disabled = true;
  el("refreshBtn").textContent = "Refreshing…";
  try {
    const token = await getGraphToken();
    if (token) {
      const [skus, users] = await Promise.all([loadSkus(token), loadUsers(token)]);
      state.skus = skus;
      state.users = users;
      renderAll();
    }
  } finally {
    el("refreshBtn").disabled = false;
    el("refreshBtn").textContent = "Refresh";
  }
}

// =========================================================================
// RENDERING
// =========================================================================

function escapeHtml(str) {
  return String(str).replace(/[&<>"']/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" }[c]));
}

function moneyFmt(n) {
  return n.toLocaleString("en-US");
}

function renderAll() {
  renderKpis();
  renderSeatGrid();
  renderMismatchPanel();
  renderStaleTable();
  renderUnlicensedTable();
  renderAllUsersTable();
}

function renderKpis() {
  const skus = visibleSkus();
  const totalSeats = skus.reduce((s, k) => s + (k.prepaidUnits?.enabled || 0), 0);
  const usedSeats = skus.reduce((s, k) => s + (k.consumedUnits || 0), 0);
  const unusedSeats = Math.max(totalSeats - usedSeats, 0);
  const disabledWithLicense = state.users.filter(u => !u.accountEnabled && (u.assignedLicenses || []).length > 0).length;
  const mismatchCount = computeMismatches().reduce((sum, group) => sum + group.missingUsers.length, 0);

  const kpis = [
    { label: "Total seats purchased", value: moneyFmt(totalSeats), tone: "" },
    { label: "Seats assigned", value: moneyFmt(usedSeats), tone: "teal" },
    { label: "Seats sitting idle", value: moneyFmt(unusedSeats), tone: "amber", note: totalSeats ? `${Math.round((unusedSeats/totalSeats)*100)}% of purchased seats` : "" },
    { label: "Disabled accounts still licensed", value: moneyFmt(disabledWithLicense), tone: disabledWithLicense > 0 ? "amber" : "" },
    { label: "License mismatches", value: moneyFmt(mismatchCount), tone: mismatchCount > 0 ? "amber" : "", note: "users missing at least one of your core licenses" },
  ];

  el("kpiRow").innerHTML = kpis.map(k => `
    <div class="panel kpi">
      <div class="num ${k.tone}">${k.value}</div>
      <div class="label">${k.label}</div>
      ${k.note ? `<div class="delta">${k.note}</div>` : ""}
    </div>
  `).join("");
}

// For each visible SKU, find users who hold at least one OTHER visible SKU
// but are missing this one — e.g. someone with E3 + Defender O365 but no
// Defender for Endpoint. This is the gap you'd otherwise only notice by
// eyeballing slightly different "Assigned" counts across SKUs in the seat
// grid (e.g. 1,716 vs 1,710 vs 1,716).
function computeMismatches() {
  const skus = visibleSkus();
  if (skus.length < 2) return [];

  // only consider users who hold at least one of the visible SKUs at all —
  // someone with zero relevant licenses isn't a "mismatch", they're just
  // unlicensed (covered by the separate Unlicensed users table).
  const relevantUsers = state.users.filter(u =>
    (u.assignedLicenses || []).some(a => skus.some(s => s.skuId === a.skuId))
  );

  return skus.map(sku => {
    const missingUsers = relevantUsers.filter(u => {
      const hasThis = (u.assignedLicenses || []).some(a => a.skuId === sku.skuId);
      const hasAnyOther = (u.assignedLicenses || []).some(a =>
        a.skuId !== sku.skuId && skus.some(s => s.skuId === a.skuId)
      );
      return !hasThis && hasAnyOther;
    });
    return { sku, missingUsers };
  }).filter(group => group.missingUsers.length > 0);
}

function renderMismatchPanel() {
  const body = el("mismatchTableBody");
  if (!body) return;

  const groups = computeMismatches();
  const skus = visibleSkus();

  if (skus.length < 2) {
    body.innerHTML = `<div class="empty-state">Add at least 2 SKUs to your allow-list in sku-names.js to compare for mismatches.</div>`;
    return;
  }

  if (!groups.length) {
    body.innerHTML = `<div class="empty-state">No mismatches found — every user holding one of your core licenses holds all of them.</div>`;
    return;
  }

  body.innerHTML = groups.map(group => `
    <div class="mismatch-group">
      <div class="mismatch-group-head">
        <span class="mismatch-sku-name">Missing: ${escapeHtml(skuDisplayName(group.sku))}</span>
        <span class="tag warn">${group.missingUsers.length} user${group.missingUsers.length === 1 ? "" : "s"}</span>
      </div>
      <table>
        <thead><tr><th>User</th><th>Status</th><th>Has instead</th></tr></thead>
        <tbody>
          ${group.missingUsers.map(u => {
            const otherLicenses = (u.assignedLicenses || [])
              .filter(a => a.skuId !== group.sku.skuId && skus.some(s => s.skuId === a.skuId))
              .map(a => skuDisplayNameById(a.skuId));
            return `
              <tr>
                <td><div class="name-cell"><span class="who">${escapeHtml(u.displayName)}</span><span class="what">${escapeHtml(u.userPrincipalName)}</span></div></td>
                <td>${u.accountEnabled ? `<span class="tag">Active</span>` : `<span class="tag warn">Disabled</span>`}</td>
                <td>${otherLicenses.map(n => `<span class="tag">${escapeHtml(n)}</span>`).join(" ")}</td>
              </tr>
            `;
          }).join("")}
        </tbody>
      </table>
    </div>
  `).join("");
}

function renderSeatGrid() {
  const skus = visibleSkus();

  if (!skus.length) {
    const msg = state.skus.length
      ? `None of the ${state.skus.length} SKUs on this tenant match your allow-list in sku-names.js (VISIBLE_SKU_PART_NUMBERS). Check that the skuPartNumbers there match what Graph actually returns for your licenses.`
      : "No subscribed SKUs found on this tenant.";
    el("seatGridBody").innerHTML = `<div class="empty-state">${escapeHtml(msg)}</div>`;
    return;
  }

  const sorted = [...skus].sort((a, b) => (b.prepaidUnits?.enabled || 0) - (a.prepaidUnits?.enabled || 0));

  const disabledLicenseHolders = new Set(
    state.users.filter(u => !u.accountEnabled).map(u => u.id)
  );

  el("seatGridBody").innerHTML = sorted.map(sku => {
    const total = sku.prepaidUnits?.enabled || 0;
    const used = sku.consumedUnits || 0;
    const disabledHolding = state.users.filter(
      u => !u.accountEnabled && (u.assignedLicenses || []).some(a => a.skuId === sku.skuId)
    ).length;
    const free = Math.max(total - used, 0);

    // cap rendered squares for very large SKU pools so the DOM stays light
    const cap = 1000;
    const scale = total > cap ? cap / total : 1;
    const renderedUsed = Math.round((used - disabledHolding) * scale);
    const renderedDisabled = Math.round(disabledHolding * scale);
    const renderedFree = Math.round(free * scale);

    let squares = "";
    squares += "<span class='seat'></span>".repeat(Math.max(renderedUsed, 0));
    squares += "<span class='seat disabled'></span>".repeat(Math.max(renderedDisabled, 0));
    squares += "<span class='seat empty'></span>".repeat(Math.max(renderedFree, 0));

    return `
      <div class="sku-block">
        <div class="sku-row-head">
          <div>
            <div class="sku-name">${escapeHtml(skuDisplayName(sku))}</div>
            <div class="sku-part">${escapeHtml(sku.skuPartNumber)}</div>
          </div>
          <div class="sku-stats">
            <div class="stat"><div class="v">${moneyFmt(total)}</div><div class="k">Seats</div></div>
            <div class="stat"><div class="v">${moneyFmt(used)}</div><div class="k">Assigned</div></div>
            <div class="stat waste"><div class="v">${moneyFmt(free)}</div><div class="k">Idle</div></div>
          </div>
        </div>
        <div class="seats">${squares}</div>
      </div>
    `;
  }).join("");
}

function renderStaleTable() {
  const rows = state.users.filter(u => !u.accountEnabled && (u.assignedLicenses || []).length > 0);
  const body = el("staleTableBody");

  function draw(filterText) {
    const filtered = filterText
      ? rows.filter(u =>
          u.displayName.toLowerCase().includes(filterText) ||
          (u.assignedLicenses || []).some(a => skuDisplayNameById(a.skuId).toLowerCase().includes(filterText))
        )
      : rows;

    if (!filtered.length) {
      body.innerHTML = `<div class="empty-state">${rows.length ? "No matches." : "No disabled accounts hold a license. Clean."}</div>`;
      return;
    }

    body.innerHTML = `
      <table>
        <thead><tr><th>User</th><th>Licenses</th></tr></thead>
        <tbody>
          ${filtered.map(u => `
            <tr>
              <td><div class="name-cell"><span class="who">${escapeHtml(u.displayName)}</span><span class="what">${escapeHtml(u.userPrincipalName)}</span></div></td>
              <td>${(u.assignedLicenses || []).map(a => `<span class="tag warn">${escapeHtml(skuDisplayNameById(a.skuId))}</span>`).join(" ")}</td>
            </tr>
          `).join("")}
        </tbody>
      </table>
    `;
  }

  draw("");
  el("staleSearch").addEventListener("input", (e) => draw(e.target.value.trim().toLowerCase()));
}

function renderUnlicensedTable() {
  const rows = state.users.filter(u => u.accountEnabled && (u.assignedLicenses || []).length === 0);
  const body = el("unlicensedTableBody");

  function draw(filterText) {
    const filtered = filterText
      ? rows.filter(u => u.displayName.toLowerCase().includes(filterText) || (u.department||"").toLowerCase().includes(filterText))
      : rows;

    if (!filtered.length) {
      body.innerHTML = `<div class="empty-state">${rows.length ? "No matches." : "Every active account has at least one license."}</div>`;
      return;
    }

    body.innerHTML = `
      <table>
        <thead><tr><th>User</th><th>Department</th></tr></thead>
        <tbody>
          ${filtered.map(u => `
            <tr>
              <td><div class="name-cell"><span class="who">${escapeHtml(u.displayName)}</span><span class="what">${escapeHtml(u.userPrincipalName)}</span></div></td>
              <td>${escapeHtml(u.department || "—")}</td>
            </tr>
          `).join("")}
        </tbody>
      </table>
    `;
  }

  draw("");
  el("unlicensedSearch").addEventListener("input", (e) => draw(e.target.value.trim().toLowerCase()));
}

function renderAllUsersTable() {
  const rows = state.users.filter(u => (u.assignedLicenses || []).length > 0);
  const body = el("allUsersTableBody");

  function draw(filterText) {
    const filtered = filterText
      ? rows.filter(u =>
          u.displayName.toLowerCase().includes(filterText) ||
          u.userPrincipalName.toLowerCase().includes(filterText) ||
          (u.assignedLicenses || []).some(a => skuDisplayNameById(a.skuId).toLowerCase().includes(filterText))
        )
      : rows;

    if (!filtered.length) {
      body.innerHTML = `<div class="empty-state">No matches.</div>`;
      return;
    }

    body.innerHTML = `
      <table>
        <thead><tr><th>User</th><th>Status</th><th>Department</th><th>Licenses</th></tr></thead>
        <tbody>
          ${filtered.map(u => `
            <tr>
              <td><div class="name-cell"><span class="who">${escapeHtml(u.displayName)}</span><span class="what">${escapeHtml(u.userPrincipalName)}</span></div></td>
              <td>${u.accountEnabled ? `<span class="tag">Active</span>` : `<span class="tag warn">Disabled</span>`}</td>
              <td>${escapeHtml(u.department || "—")}</td>
              <td>${(u.assignedLicenses || []).map(a => `<span class="tag">${escapeHtml(skuDisplayNameById(a.skuId))}</span>`).join(" ")}</td>
            </tr>
          `).join("")}
        </tbody>
      </table>
    `;
  }

  draw("");
  el("allUsersSearch").addEventListener("input", (e) => draw(e.target.value.trim().toLowerCase()));
}

function skuDisplayNameById(skuId) {
  const sku = state.skus.find(s => s.skuId === skuId);
  return sku ? skuDisplayName(sku) : skuId;
}

// =========================================================================
// CSV EXPORT
// =========================================================================

function downloadCsv(filename, rows) {
  // rows: array of arrays (first row = headers). Handles quoting/escaping
  // per RFC 4180 — any field with a comma, quote, or newline gets wrapped
  // in quotes with internal quotes doubled.
  const csv = rows.map(row =>
    row.map(cell => {
      const str = cell === null || cell === undefined ? "" : String(cell);
      if (/[",\n]/.test(str)) return `"${str.replace(/"/g, '""')}"`;
      return str;
    }).join(",")
  ).join("\r\n");

  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

function exportSkuSummaryCsv() {
  const skus = visibleSkus();
  const rows = [["License", "SKU part number", "Total seats", "Assigned", "Idle"]];
  skus.forEach(sku => {
    const total = sku.prepaidUnits?.enabled || 0;
    const used = sku.consumedUnits || 0;
    const free = Math.max(total - used, 0);
    rows.push([skuDisplayName(sku), sku.skuPartNumber, total, used, free]);
  });
  downloadCsv("seatcount-sku-summary.csv", rows);
}

function exportMismatchCsv() {
  const groups = computeMismatches();
  const rows = [["Missing license", "Display name", "User principal name", "Status", "Has instead"]];
  groups.forEach(group => {
    group.missingUsers.forEach(u => {
      const otherLicenses = (u.assignedLicenses || [])
        .filter(a => a.skuId !== group.sku.skuId)
        .map(a => skuDisplayNameById(a.skuId))
        .join("; ");
      rows.push([skuDisplayName(group.sku), u.displayName, u.userPrincipalName, u.accountEnabled ? "Active" : "Disabled", otherLicenses]);
    });
  });
  downloadCsv("seatcount-license-mismatches.csv", rows);
}

function exportStaleCsv() {
  const rows = [["Display name", "User principal name", "Licenses held"]];
  state.users
    .filter(u => !u.accountEnabled && (u.assignedLicenses || []).length > 0)
    .forEach(u => {
      const licenseNames = (u.assignedLicenses || []).map(a => skuDisplayNameById(a.skuId)).join("; ");
      rows.push([u.displayName, u.userPrincipalName, licenseNames]);
    });
  downloadCsv("seatcount-disabled-but-licensed.csv", rows);
}

function exportUnlicensedCsv() {
  const rows = [["Display name", "User principal name", "Department"]];
  state.users
    .filter(u => u.accountEnabled && (u.assignedLicenses || []).length === 0)
    .forEach(u => rows.push([u.displayName, u.userPrincipalName, u.department || ""]));
  downloadCsv("seatcount-unlicensed-active-users.csv", rows);
}

function exportAllUsersCsv() {
  const rows = [["Display name", "User principal name", "Status", "Department", "Job title", "Licenses"]];
  state.users
    .filter(u => (u.assignedLicenses || []).length > 0)
    .forEach(u => {
      const licenseNames = (u.assignedLicenses || []).map(a => skuDisplayNameById(a.skuId)).join("; ");
      rows.push([u.displayName, u.userPrincipalName, u.accountEnabled ? "Active" : "Disabled", u.department || "", u.jobTitle || "", licenseNames]);
    });
  downloadCsv("seatcount-all-licensed-users.csv", rows);
}

// =========================================================================
// WIRE UP UI
// =========================================================================

el("signInBtn").addEventListener("click", signIn);
el("signOutBtn").addEventListener("click", signOut);
el("refreshBtn").addEventListener("click", refreshData);
el("demoBtn").addEventListener("click", () => {
  state.isDemo = true;
  bootDashboard();
});

el("exportSkusBtn").addEventListener("click", exportSkuSummaryCsv);
el("exportMismatchBtn").addEventListener("click", exportMismatchCsv);
el("exportStaleBtn").addEventListener("click", exportStaleCsv);
el("exportUnlicensedBtn").addEventListener("click", exportUnlicensedCsv);
el("exportAllUsersBtn").addEventListener("click", exportAllUsersCsv);

// Restore a previously-used client/tenant ID into the form for convenience
window.addEventListener("DOMContentLoaded", () => {
  const savedClient = sessionStorage.getItem("seatcount_clientId");
  const savedTenant = sessionStorage.getItem("seatcount_tenantId");
  if (savedClient) el("clientId").value = savedClient;
  if (savedTenant) el("tenantId").value = savedTenant;
});

// If we're returning from a redirect sign-in, try to resume automatically
(async function tryResume() {
  const savedClient = sessionStorage.getItem("seatcount_clientId");
  const savedTenant = sessionStorage.getItem("seatcount_tenantId");
  if (savedClient && window.location.hash.includes("code=")) {
    try {
      await initMsal(savedClient, savedTenant);
      if (graphAccount) await bootDashboard();
    } catch (e) {
      console.error("Resume failed", e);
    }
  }
})();
