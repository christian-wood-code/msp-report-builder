"use strict";
const { requireAppAccess } = require("./lib/require-app-access");

const { sortLicences } = require("./lib/licence-prices");
const { classifySiteTemplate } = require("./lib/site-templates");
const { buildAssurance, summariseDeviceSignIns } = require("./lib/device-assurance");
const { assuranceBlocks } = require("./lib/report-assurance-text");

const CORS = {
  "Access-Control-Allow-Origin": 'https://integricitymsp.netlify.app',
  "Access-Control-Allow-Headers": "Content-Type",
  "Access-Control-Allow-Methods": "POST, OPTIONS",
  "Content-Type": "application/json",
  "X-Content-Type-Options": "nosniff",
};

const respond = (status, body) => ({ statusCode: status, headers: CORS, body: JSON.stringify(body) });
const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

// Bytes per "GB" in every storage figure this report shows. Binary (2^30), NOT
// 1e9: the SharePoint admin center and Windows both report gigabytes as 2^30
// bytes ("calculated in binary Gigabytes"), so dividing by 1e9 overstated
// every total by ~7.4% against what the client sees there (e.g. 1,757 vs the
// 1.6 TB shown in SharePoint admin).
const BYTES_PER_GB = 1024 * 1024 * 1024;

const LAPTOP_KW = ["laptop","notebook","thinkpad","latitude","elitebook","probook","inspiron",
  "xps","surface pro","surface laptop","macbook","yoga","ideapad","spectre","envy","pavilion",
  "omen","zbook","precision","vostro","gram","swift","spin","chromebook","portege","tecra",
  "aspire","nitro","folio","dragonfly"];

const SEV_ORDER = { high: 0, medium: 1, low: 2 };

const ADMIN_ROLES = new Set([
  "Global Administrator","Global Reader","Privileged Role Administrator",
  "Privileged Authentication Administrator","Security Administrator","Security Reader",
  "Exchange Administrator","SharePoint Administrator","Teams Administrator",
  "Intune Administrator","Conditional Access Administrator","User Administrator",
  "Billing Administrator","Application Administrator","Authentication Administrator",
  "Helpdesk Administrator","Password Administrator","Compliance Administrator",
]);

// Licence SKU part number → friendly name
const SKU_MAP = {
  "SHAREPOINTSTORAGE":"SharePoint Storage",
  "SPB":"Microsoft 365 Business Premium","SMB_BUSINESS_PREMIUM":"Microsoft 365 Business Premium",
  "O365_BUSINESS_PREMIUM":"Microsoft 365 Business Standard","O365_BUSINESS_ESSENTIALS":"Microsoft 365 Business Basic",
  "SMB_BUSINESS":"Microsoft 365 Apps for Business","OFFICESUBSCRIPTION":"Microsoft 365 Apps for Enterprise",
  "ENTERPRISEPACK":"Microsoft 365 E3","ENTERPRISEPREMIUM":"Microsoft 365 E5",
  "ENTERPRISEPREMIUM_NOPSTNCONF":"Microsoft 365 E5 (No Audio Conf)","STANDARDPACK":"Office 365 E1",
  "STANDARDWOFFPACK":"Office 365 E2","ENTERPRISEWITHSCAL":"Office 365 E4","DESKLESSPACK":"Office 365 F3",
  "EXCHANGESTANDARD":"Exchange Online (Plan 1)","EXCHANGEENTERPRISE":"Exchange Online (Plan 2)",
  "EXCHANGEDESKLESS":"Exchange Online Kiosk","EXCHANGEESSENTIALS":"Exchange Online Essentials",
  "EOP_ENTERPRISE":"Exchange Online Protection","AAD_PREMIUM":"Microsoft Entra ID P1",
  "AAD_PREMIUM_P2":"Microsoft Entra ID P2","AAD_BASIC":"Microsoft Entra ID Free",
  "EMS":"Enterprise Mobility + Security E3","EMSPREMIUM":"Enterprise Mobility + Security E5",
  "INTUNE_A":"Microsoft Intune Plan 1","INTUNE_A_D":"Microsoft Intune Device","INTUNE_SMB":"Microsoft Intune for SMB",
  "WIN_DEF_ATP":"Microsoft Defender for Endpoint","DEFENDER_ENDPOINT_P1":"Microsoft Defender for Endpoint P1",
  "ATP_ENTERPRISE":"Microsoft Defender for Office 365 P1","THREAT_INTELLIGENCE":"Microsoft Defender for Office 365 P2",
  "POWER_BI_STANDARD":"Power BI (Free)","POWER_BI_PRO":"Power BI Pro","POWER_BI_PREMIUM_USER":"Power BI Premium Per User",
  "PBI_PREMIUM_P1_ADDON":"Power BI Premium P1","FLOW_FREE":"Power Automate (Free)","FLOW_P1":"Power Automate Plan 1",
  "FLOW_P2":"Power Automate Plan 2","POWERFLOW_P2":"Power Automate per User","POWERAPPS_VIRAL":"Power Apps (Free)",
  "POWERAPPS_PER_USER":"Power Apps per User","POWERAPPS_DEV":"Power Apps Developer",
  "TEAMS_FREE":"Microsoft Teams (Free)","TEAMS_EXPLORATORY":"Microsoft Teams Exploratory",
  "MCOEV":"Microsoft Teams Phone Standard","MCOMEETADV":"Microsoft 365 Audio Conferencing",
  "MCOPSTN1":"Teams Domestic Calling Plan","MCOPSTN2":"Teams Domestic & International Calling Plan",
  "VISIOCLIENT":"Visio Plan 2","VISIOONLINE_PLAN1":"Visio Plan 1","PROJECTPREMIUM":"Project Plan 5",
  "PROJECTPROFESSIONAL":"Project Plan 3","PROJECTESSENTIALS":"Project Plan 1",
  "WIN10_PRO_ENT_SUB":"Windows 10/11 Enterprise E3","WIN10_VDA_E3":"Windows 10/11 Enterprise E3",
  "WIN10_VDA_E5":"Windows 10/11 Enterprise E5","INFORMATION_PROTECTION_COMPLIANCE":"Microsoft Purview E5 Compliance",
  "RIGHTSMANAGEMENT":"Azure Information Protection P1","RIGHTSMANAGEMENT_ADHOC":"Azure Rights Management (Free)",
  "SHAREPOINTENTERPRISE":"SharePoint Online (Plan 2)","SHAREPOINTSTANDARD":"SharePoint Online (Plan 1)",
  "WACONEDRIVESTANDARD":"OneDrive for Business Plan 1","WACONEDRIVEENTERPRISE":"OneDrive for Business Plan 2",
  "DEVELOPERPACK":"Microsoft 365 E3 Developer","DEVELOPERPACK_E5":"Microsoft 365 E5 Developer",
  "CRMSTANDARD":"Dynamics 365 Sales Professional","DYN365_ENTERPRISE_PLAN1":"Dynamics 365 Customer Engagement",
};

// Common licence GUIDs → friendly name fallback (for licences not in subscribedSkus)
const GUID_MAP = {
  "4b9405b0-7788-4568-add1-99614e613b69":"Exchange Online (Plan 1)",
  "cbdc14ab-d96c-4c30-b9f4-6ada7cdc1d46":"Microsoft 365 Business Premium",
  "f30db892-07e9-47e9-837c-80727f46fd3d":"Power Automate (Free)",
  "f245ecc8-75af-4f8e-b61f-27d8114de5f3":"Microsoft 365 F3",
  "19ec0d23-8335-4cbd-94ac-6050e30712fa":"Microsoft 365 Business Standard",
  "5b631642-bd26-49fe-bd20-1daaa972ef80":"Microsoft Defender for Business",
  "dcb1a3ae-b33f-4487-846a-a640262fadf4":"Power Apps Developer (Free)",
  "c5928f49-12ba-48f7-ada3-0d743a3601d5":"Microsoft Teams Exploratory",
  "639dec6b-bb19-468b-871c-c5c441c4b0cb":"Microsoft Teams (Free)",
  "eda1941c-3c4f-4995-b5eb-e85a42175ab9":"Microsoft Intune",
  "3b555118-da6a-4418-894f-7df1e2096870":"Microsoft 365 Business Basic",
  "6fd2c87f-b296-42f0-b197-1e91e994b900":"Microsoft 365 E3",
  "c7df2760-2c81-4ef7-b578-5b5392b571df":"Microsoft 365 E5",
  "b05e124f-c7cc-45a0-a6aa-8cf78c946968":"Enterprise Mobility + Security E5",
  "efccb6f7-5641-4e0e-bd10-b4976e1bf68e":"Enterprise Mobility + Security E3",
  "f8a1db68-be16-40ed-86d5-cb42ce701560":"Power BI Pro",
  "078d2b04-f1bd-4111-bbd4-b4b1b354cef4":"Microsoft Entra ID P1",
  "84a661c4-e949-4bd2-a560-ed7766fcaf2b":"Microsoft Entra ID P2",
  "e6778190-713e-4e4f-9119-8b8238de25df":"Microsoft 365 Apps for Enterprise",
  "c2273bd0-dff7-4215-9ef5-2c7bcfb06425":"Power Apps per User",
  "d3b4fe1f-9992-4930-8acb-ca6ec609365e":"Teams Domestic Calling Plan",
  "0c266dff-15dd-4b49-8397-2bb16070ed52":"Microsoft 365 Audio Conferencing",
  // Additional GUIDs identified from tenant data
  "a403ebcc-fae0-4ca2-8c8c-7a907fd6c235":"Microsoft Fabric (Free)",
  "36a0f3b3-adb5-49ea-bf66-762134cf063a":"Microsoft Teams Premium",
  "749742bf-0d37-4158-a120-33567104deeb":"Microsoft 365 Lighthouse",
  "4cde982a-ede4-4409-9ae6-b003453c8ea6":"Microsoft Teams Rooms Pro",
  "3f9f06f5-3c31-472c-985f-62d9c10ec167":"Power Pages vTrial for Makers",
  "1e615a51-59db-4807-9957-aa83c3657351":"Dynamics 365 Customer Service Trial",
  "6af4b3d6-14bb-4a2a-960c-6c902aad34f3":"Microsoft Teams Rooms Basic",
  "238e2f8d-e429-4035-94db-6926be4ffe7b":"Microsoft Defender for Office 365 P2 Trial",
  "6ec92958-3cc1-49db-95bd-bc6b3798df71":"Microsoft Defender for Endpoint P2 Trial",
  "606b54a9-78d8-4298-ad8b-df6ef4481c80":"Power Virtual Agents Trial",
  "52ea0e27-ae73-4983-a08f-13561ebdb823":"Microsoft Viva Insights",
  "bc946dac-7877-4271-b2f7-99d2db13cd2c":"Dynamics 365 Customer Voice Trial",
  "420af87e-8177-4146-a780-3786adaffbca":"Microsoft Teams Essentials",
  "beb6439c-caad-48d3-bf46-0c82871e12be":"Microsoft 365 Copilot",
  "84cd610f-a3f8-4beb-84ab-d9d2c902c6c9":"Microsoft Entra ID Governance",
  "aa2695c9-8d59-4800-9dc8-12e01f1735af":"Microsoft Entra Permissions Management",
};

// ISO 3166-1 country code → full name
const CC = {"AF":"Afghanistan","AL":"Albania","DZ":"Algeria","AD":"Andorra","AO":"Angola","AG":"Antigua and Barbuda","AR":"Argentina","AM":"Armenia","AT":"Austria","AZ":"Azerbaijan","BS":"Bahamas","BH":"Bahrain","BD":"Bangladesh","BB":"Barbados","BY":"Belarus","BE":"Belgium","BZ":"Belize","BJ":"Benin","BT":"Bhutan","BO":"Bolivia","BA":"Bosnia and Herzegovina","BW":"Botswana","BR":"Brazil","BN":"Brunei","BG":"Bulgaria","BF":"Burkina Faso","BI":"Burundi","CV":"Cabo Verde","KH":"Cambodia","CM":"Cameroon","CA":"Canada","CF":"Central African Republic","TD":"Chad","CL":"Chile","CN":"China","CO":"Colombia","KM":"Comoros","CG":"Congo","CD":"Congo (DRC)","CK":"Cook Islands","CR":"Costa Rica","HR":"Croatia","CU":"Cuba","CY":"Cyprus","CZ":"Czech Republic","DK":"Denmark","DJ":"Djibouti","DM":"Dominica","DO":"Dominican Republic","EC":"Ecuador","EG":"Egypt","SV":"El Salvador","GQ":"Equatorial Guinea","ER":"Eritrea","EE":"Estonia","SZ":"Eswatini","ET":"Ethiopia","FJ":"Fiji","FI":"Finland","FR":"France","GA":"Gabon","GM":"Gambia","GE":"Georgia","DE":"Germany","GH":"Ghana","GR":"Greece","GD":"Grenada","GT":"Guatemala","GN":"Guinea","GW":"Guinea-Bissau","GY":"Guyana","HT":"Haiti","HN":"Honduras","HU":"Hungary","IS":"Iceland","IN":"India","ID":"Indonesia","IR":"Iran","IQ":"Iraq","IE":"Ireland","IL":"Israel","IT":"Italy","JM":"Jamaica","JP":"Japan","JO":"Jordan","KZ":"Kazakhstan","KE":"Kenya","KI":"Kiribati","KW":"Kuwait","KG":"Kyrgyzstan","LA":"Laos","LV":"Latvia","LB":"Lebanon","LS":"Lesotho","LR":"Liberia","LY":"Libya","LI":"Liechtenstein","LT":"Lithuania","LU":"Luxembourg","MG":"Madagascar","MW":"Malawi","MY":"Malaysia","MV":"Maldives","ML":"Mali","MT":"Malta","MH":"Marshall Islands","MR":"Mauritania","MU":"Mauritius","MX":"Mexico","FM":"Micronesia","MD":"Moldova","MC":"Monaco","MN":"Mongolia","ME":"Montenegro","MA":"Morocco","MZ":"Mozambique","MM":"Myanmar","NA":"Namibia","NR":"Nauru","NP":"Nepal","NL":"Netherlands","NI":"Nicaragua","NE":"Niger","NG":"Nigeria","MK":"North Macedonia","NO":"Norway","OM":"Oman","PK":"Pakistan","PW":"Palau","PA":"Panama","PG":"Papua New Guinea","PY":"Paraguay","PE":"Peru","PH":"Philippines","PL":"Poland","PT":"Portugal","QA":"Qatar","RO":"Romania","RU":"Russia","RW":"Rwanda","KN":"Saint Kitts and Nevis","LC":"Saint Lucia","VC":"Saint Vincent and the Grenadines","WS":"Samoa","SM":"San Marino","ST":"Sao Tome and Principe","SA":"Saudi Arabia","SN":"Senegal","RS":"Serbia","SC":"Seychelles","SL":"Sierra Leone","SG":"Singapore","SK":"Slovakia","SI":"Slovenia","SB":"Solomon Islands","SO":"Somalia","ZA":"South Africa","SS":"South Sudan","ES":"Spain","LK":"Sri Lanka","SD":"Sudan","SR":"Suriname","SE":"Sweden","CH":"Switzerland","SY":"Syria","TW":"Taiwan","TJ":"Tajikistan","TZ":"Tanzania","TH":"Thailand","TL":"Timor-Leste","TG":"Togo","TO":"Tonga","TT":"Trinidad and Tobago","TN":"Tunisia","TR":"Turkey","TM":"Turkmenistan","TV":"Tuvalu","UG":"Uganda","UA":"Ukraine","AE":"United Arab Emirates","GB":"United Kingdom","US":"United States","UY":"Uruguay","UZ":"Uzbekistan","VU":"Vanuatu","VE":"Venezuela","VN":"Vietnam","YE":"Yemen","ZM":"Zambia","ZW":"Zimbabwe"};
const countryName = code => CC[code] || code;

function policyStatus(p) {
  if (!p) return "not found";
  if (p.state === "enabled") return "enforced";
  if (p.state === "enabledForReportingButNotEnforced") return "report-only";
  return "disabled";
}
const dn = p => (p?.displayName || "").toLowerCase();

// ── HTTP helpers ─────────────────────────────────────────────────────────────
async function getToken(tenantId, clientId, clientSecret) {
  const res = await fetch(
    `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ grant_type: "client_credentials", client_id: clientId, client_secret: clientSecret, scope: "https://graph.microsoft.com/.default" }),
    }
  );
  const d = await res.json();
  if (d.error) throw new Error(d.error_description || d.error);
  return d.access_token;
}

async function graphOne(token, path, beta = false, extraHeaders = {}) {
  const base = beta ? "https://graph.microsoft.com/beta" : "https://graph.microsoft.com/v1.0";
  try {
    const res = await fetch(base + path, { headers: { Authorization: `Bearer ${token}`, ...extraHeaders } });
    const d = await res.json();
    return d.error ? { data: null, error: d.error.message } : { data: d, error: null };
  } catch (e) {
    return { data: null, error: e.message };
  }
}

async function graphAll(token, path, beta = false, extraHeaders = {}) {
  const base = beta ? "https://graph.microsoft.com/beta" : "https://graph.microsoft.com/v1.0";
  const results = [];
  let url = base + path;
  let error = null, pages = 0;
  while (url && pages < 50) {
    try {
      const res = await fetch(url, { headers: { Authorization: `Bearer ${token}`, ...extraHeaders } });
      const d = await res.json();
      if (d.error) { error = d.error.message; break; }
      if (Array.isArray(d.value)) results.push(...d.value);
      url = d["@odata.nextLink"] || null;
      pages++;
    } catch (e) { error = e.message; break; }
  }
  return { results, error };
}

function parseCSV(text) {
  const lines = text.trim().split("\n");
  if (lines.length < 2) return [];
  const headers = lines[0].split(",").map(h => h.replace(/"/g, "").trim());
  const rows = [];
  for (let i = 1; i < lines.length; i++) {
    if (!lines[i].trim()) continue;
    const vals = [];
    let cur = "", inQ = false;
    for (const ch of lines[i]) {
      if (ch === '"') { inQ = !inQ; }
      else if (ch === "," && !inQ) { vals.push(cur.trim()); cur = ""; }
      else cur += ch;
    }
    vals.push(cur.trim());
    const row = {};
    headers.forEach((h, j) => { row[h] = (vals[j] || "").replace(/"/g, "").trim(); });
    rows.push(row);
  }
  return rows;
}

async function graphReportCSV(token, path) {
  try {
    const res = await fetch(`https://graph.microsoft.com/v1.0${path}`, {
      headers: { Authorization: `Bearer ${token}` },
      redirect: "manual",
    });
    let csvText;
    if (res.status === 302 || res.status === 301) {
      const location = res.headers.get("location");
      if (!location) return { rows: [], error: "No redirect location" };
      csvText = await (await fetch(location)).text();
    } else if (res.status === 200) {
      csvText = await res.text();
    } else {
      const body = await res.text();
      try { const j = JSON.parse(body); return { rows: [], error: j.error?.message || j.Message || body.substring(0, 150) }; }
      catch { return { rows: [], error: `HTTP ${res.status}: ${body.substring(0, 150)}` }; }
    }
    if (!csvText || csvText.trim().startsWith("<") || csvText.trim().startsWith("{")) {
      return { rows: [], error: "Unexpected response format: " + csvText.substring(0, 100) };
    }
    return { rows: parseCSV(csvText), error: null };
  } catch (e) {
    return { rows: [], error: e.message };
  }
}

function withTimeout(promise, ms, fallback) {
  return Promise.race([promise, new Promise(resolve => setTimeout(() => resolve(fallback), ms))]);
}

// ── Main handler ──────────────────────────────────────────────────────────────
// Simple in-memory rate limiter — 30 requests per IP per 5 minutes
// Note: resets on function cold start; sufficient to deter casual abuse
const rateLimitMap = new Map();
const RATE_LIMIT = 30, RATE_WINDOW_MS = 5 * 60 * 1000;

function checkRateLimit(ip) {
  const now = Date.now();
  const entry = rateLimitMap.get(ip) || { count: 0, windowStart: now };
  if (now - entry.windowStart > RATE_WINDOW_MS) {
    entry.count = 0; entry.windowStart = now;
  }
  entry.count++;
  rateLimitMap.set(ip, entry);
  // Prune old entries to prevent memory growth
  if (rateLimitMap.size > 500) {
    for (const [k, v] of rateLimitMap) {
      if (now - v.windowStart > RATE_WINDOW_MS) rateLimitMap.delete(k);
    }
  }
  return entry.count <= RATE_LIMIT;
}

// ── Why are devices non-compliant? ────────────────────────────────────────────
// Per failing device: which compliance policy it fails and (best effort) which setting inside it.
// Plus a tenant-wide list of the settings that fail most. Bounded: it stops starting new calls once
// the deadline passes and returns what it has, so it can never hold up the report.
// Plain-English names for the settings Intune reports. Unknown ones are tidied (prefix dropped, camelCase split).
const SETTING_NAMES = {
  "defaultdevicecompliancepolicy.requireremaincontact": "Device has not checked in to Intune recently",
  "defaultdevicecompliancepolicy.requiredevicecompliancepolicyassigned": "No compliance policy is assigned to the device",
};
function prettySetting(raw) {
  const s = String(raw || "").trim();
  if (!s) return "";
  const known = SETTING_NAMES[s.toLowerCase()];
  if (known) return known;
  if (!/^[A-Za-z0-9_]+(\.[A-Za-z0-9_]+)+$/.test(s)) return s; // already a readable name
  const last = s.split(".").pop().replace(/^Require/, "");
  const words = last.replace(/([a-z0-9])([A-Z])/g, "$1 $2").trim();
  return words ? words.charAt(0).toUpperCase() + words.slice(1) : s;
}

const FAIL_STATES = new Set(["nonCompliant", "error", "conflict"]);
async function collectNonCompliance(token, devices, deadlineMs) {
  const diag = { devices: 0, policyResolved: 0, settingResolved: 0, partial: false, error: null };
  const byDevice = {};
  const bySetting = {}; // device id / lower-case name -> translated failing settings (tenant-wide setting view)
  const failing = devices.filter(d => d.complianceState === "noncompliant" && d.id).slice(0, 80);
  diag.devices = failing.length;
  if (!failing.length) return { byDevice, bySetting, topSettings: [], diag };

  const summaryP = graphAll(token, "/deviceManagement/deviceCompliancePolicySettingStateSummaries?$top=200");
  const queue = failing.slice();
  const worker = async () => {
    while (queue.length) {
      if (Date.now() > deadlineMs) { diag.partial = true; return; }
      const d = queue.shift();
      const ps = await graphAll(token, `/deviceManagement/managedDevices/${encodeURIComponent(d.id)}/deviceCompliancePolicyStates`);
      if (ps.error && !ps.results.length) { diag.error = diag.error || ps.error; continue; }
      const bad = ps.results.filter(x => FAIL_STATES.has(x.state));
      if (!bad.length) continue;
      const entry = { policies: [] };
      for (const p of bad) {
        const item = { policy: p.displayName || "Compliance policy", settings: [] };
        if (Date.now() <= deadlineMs) {
          const ss = await graphAll(token, `/deviceManagement/managedDevices/${encodeURIComponent(d.id)}/deviceCompliancePolicyStates/${encodeURIComponent(p.id)}/settingStates`, true);
          for (const s of ss.results) {
            if (FAIL_STATES.has(s.state)) {
              const nm = prettySetting(s.settingName || s.setting);
              if (nm && !item.settings.includes(nm)) item.settings.push(nm);
            }
          }
        }
        if (item.settings.length) diag.settingResolved++;
        entry.policies.push(item);
      }
      diag.policyResolved++;
      byDevice[d.id] = entry;
    }
  };
  await Promise.all(Array.from({ length: 8 }, worker));

  const sum = await summaryP;
  // Per-setting device lists: catches devices whose failure is not in their own policy list (Intune's built-in
  // default policy: not checked in, no policy assigned).
  const failingSummaries = (sum.results || []).filter(s => s.id && ((s.nonCompliantDeviceCount || 0) + (s.errorDeviceCount || 0) + (s.conflictDeviceCount || 0)) > 0).slice(0, 12);
  await Promise.all(failingSummaries.map(async s => {
    if (Date.now() > deadlineMs) { diag.partial = true; return; }
    const ds = await graphAll(token, `/deviceManagement/deviceCompliancePolicySettingStateSummaries/${encodeURIComponent(s.id)}/deviceComplianceSettingStates?$top=200`);
    if (ds.error && !ds.results.length) { diag.error = diag.error || ds.error; return; }
    const nm = prettySetting(s.settingName || s.setting);
    for (const st of ds.results) {
      if (!FAIL_STATES.has(st.state)) continue;
      for (const key of [st.deviceId, String(st.deviceName || "").toLowerCase()]) {
        if (!key) continue;
        (bySetting[key] = bySetting[key] || []);
        if (!bySetting[key].includes(nm)) bySetting[key].push(nm);
      }
    }
  }));
  const topSettings = (sum.results || [])
    .filter(s => (s.nonCompliantDeviceCount || 0) + (s.errorDeviceCount || 0) + (s.conflictDeviceCount || 0) > 0)
    .map(s => ({ setting: prettySetting(s.settingName || s.setting) || "Unknown setting", devices: (s.nonCompliantDeviceCount || 0) + (s.errorDeviceCount || 0) + (s.conflictDeviceCount || 0) }))
    .sort((a, b) => b.devices - a.devices).slice(0, 15);
  if (sum.error && !topSettings.length) diag.error = diag.error || sum.error;
  return { byDevice, bySetting, topSettings, diag };
}

function reasonText(entry, extra) {
  const policies = entry ? entry.policies : [];
  const extras = (extra || []).filter(x => !policies.some(p => p.settings.includes(x)));
  const parts = policies.map(p => p.settings.length ? `${p.policy}: ${p.settings.join(", ")}` : (extras.length ? `${p.policy}: ${extras.join(", ")}` : p.policy));
  if (!policies.length && extras.length) parts.push(extras.join("; "));
  else if (policies.length && policies.every(p => p.settings.length) && extras.length) parts.push(extras.join("; "));
  return parts.join("; ");
}

function winVersionLabel(osVersion) {
  if (!osVersion) return "";
  const parts = osVersion.split(".");
  if (parts.length < 4) return osVersion;
  const build = parseInt(parts[2]);
  const rev   = parseInt(parts[3]);
  let ver = "";
  if      (build >= 26200) ver = "Win 11 25H2";
  else if (build >= 26100) ver = "Win 11 24H2";
  else if (build >= 22631) ver = "Win 11 23H2";
  else if (build >= 22621) ver = "Win 11 22H2";
  else if (build >= 22000) ver = "Win 11 21H2";
  else if (build >= 19045) ver = "Win 10 22H2";
  else if (build >= 19044) ver = "Win 10 21H2";
  else if (build >= 19041) ver = "Win 10 20H2";
  else return osVersion;
  const WIN10 = [[7184,"Apr 2026"],[6953,"Mar 2026"],[6796,"Feb 2026"],[6608,"Jan 2026"],[6452,"Dec 2025"],[6293,"Nov 2025"],[6161,"Oct 2025"],[5965,"Sep 2025"],[5830,"Aug 2025"],[5608,"Jul 2025"],[5487,"Jun 2025"],[5371,"May 2025"],[5247,"Apr 2025"],[5073,"Mar 2025"],[4953,"Feb 2025"],[4842,"Jan 2025"],[4651,"Dec 2024"],[4529,"Nov 2024"],[4355,"Oct 2024"],[4239,"Sep 2024"],[4046,"Aug 2024"],[3930,"Jul 2024"],[3803,"Jun 2024"],[3672,"May 2024"],[3570,"Apr 2024"],[3447,"Mar 2024"],[3326,"Feb 2024"],[3260,"Jan 2024"]];
  const W23H2 = [[6649,"Feb 2026"],[6459,"Jan 2026"],[6252,"Dec 2025"],[6092,"Nov 2025"],[5965,"Oct 2025"],[5854,"Sep 2025"],[5674,"Aug 2025"],[5472,"Jul 2025"],[5323,"Jun 2025"],[5073,"May 2025"],[4894,"Apr 2025"],[4651,"Mar 2025"],[4528,"Feb 2025"],[4391,"Jan 2025"],[4169,"Dec 2024"],[4037,"Nov 2024"],[3958,"Oct 2024"],[3863,"Sep 2024"],[3640,"Aug 2024"],[3527,"Jul 2024"],[3374,"Jun 2024"],[3296,"May 2024"],[3155,"Apr 2024"],[2986,"Mar 2024"],[2861,"Feb 2024"],[2792,"Jan 2024"]];
  const W24H2 = [[7840,"Feb 2026"],[7593,"Jan 2026"],[7387,"Dec 2025"],[7147,"Nov 2025"],[6952,"Oct 2025"],[6755,"Sep 2025"],[6528,"Aug 2025"],[6252,"Jul 2025"],[6036,"Jun 2025"],[5854,"May 2025"],[5680,"Apr 2025"],[5461,"Mar 2025"],[5247,"Feb 2025"],[4972,"Jan 2025"],[4651,"Dec 2024"],[4529,"Nov 2024"],[4355,"Oct 2024"],[4112,"Sep 2024"]];
  const W25H2 = [[8246,"Apr 2026"],[7840,"Feb 2026"]];
  const table = build >= 26200 ? W25H2 : build >= 26100 ? W24H2 : build >= 22631 ? W23H2 : WIN10;
  const found = table.find(([r]) => rev >= r);
  const month = found ? found[1] : "";
  return ver + (month ? ` (${month})` : "") + " — " + osVersion;
}

exports.handler = async (event) => {
  if (event.httpMethod === "OPTIONS") return { statusCode: 204, headers: CORS, body: "" };
  if (event.httpMethod !== "POST") return respond(405, { error: "Method not allowed" });

  const denied = requireAppAccess(event, CORS);
  if (denied) return denied;

  // Rate limiting — 30 requests per IP per 5 minutes
  // x-nf-client-connection-ip is set by Netlify itself. X-Forwarded-For is client-supplied and was
  // spoofable (rotating it bypassed the limit), so it is deliberately not used.
  const clientIp = event.headers?.["x-nf-client-connection-ip"] || "unknown";
  if (!checkRateLimit(clientIp)) {
    return respond(429, { error: "Too many requests — please wait a few minutes before trying again." });
  }

  let body;
  try { body = JSON.parse(event.body); }
  catch { return respond(400, { error: "Invalid JSON" }); }

  const { tenantId, clientId, clientSecret, reportFrom, reportTo, retainMetrics, skipOverseas } = body;
  // Default true (existing clients / report-hub calls that don't send this
  // field keep today's behaviour). false = one-off engagement: don't save
  // this run's metrics, and wipe any prior history for this tenant too --
  // see the "Month-on-month commentary" block near the end of this handler.
  const shouldRetainMetrics = retainMetrics !== false;
  if (!tenantId || !clientId || !clientSecret) return respond(400, { error: "Missing credentials" });
  if (!GUID_RE.test(tenantId) || !GUID_RE.test(clientId)) return respond(400, { error: "Invalid credential format" });
  if (typeof clientSecret !== "string" || clientSecret.length < 8 || clientSecret.length > 256) return respond(400, { error: "Invalid credential format" });

  let token;
  try { token = await getToken(tenantId, clientId, clientSecret); }
  catch (e) { return respond(401, { error: "Authentication failed: " + e.message }); }

  try {
    const now_ms = Date.now();
    const MS_DAY = 86400000;
    const thirtyDaysAgo = new Date(now_ms - 30 * MS_DAY).toISOString().split(".")[0] + "Z";
    // Use report period if provided, otherwise fall back to rolling 30 days
    const siPeriodStart = reportFrom
      ? new Date(reportFrom).toISOString().split(".")[0] + "Z"
      : thirtyDaysAgo;
    const siPeriodEnd = reportTo
      ? new Date(new Date(reportTo).getTime() + 86400000).toISOString().split(".")[0] + "Z"
      : null;  // null = no end cap needed
    // Sign-in filter: date + country only (simplest possible OData filter).
    // errorCode filtered client-side — combining it server-side causes timeouts.
    // ConsistencyLevel: eventual header required for ne filters on sign-in logs.
    // Single ne filter on NZ only — minimises server-side complexity.
    // AU and blank country filtered client-side along with failed sign-ins.


    // ── Sign-in query — maximally optimised ──────────────────────────────────
    // Optimisations:
    // 1. Uses report period dates (not rolling 30d) so early-month logins aren't missed
    // 2. Includes interactiveUser + nonInteractiveUser — catches PRT/device logins
    // 3. Single page fetch, no pagination — one HTTP request
    // 4. Minimal $select — smallest payload
    // 5. Falls back to 14-day window in parallel
    // ── Sign-in log (unexpected overseas sign-ins) ───────────────────────────
    // The report period is split into SI_SLICES date slices that are fetched in parallel. Each
    // slice is paged (@odata.nextLink) until it is complete or the shared deadline passes, so the
    // whole period is read instead of only the newest 500 sign-ins. Only slices that finished are
    // counted as "checked", which lets the report say exactly how many days it really covered.
    // Date range only: no event-type lambda filter (very slow on Graph's side) - the v1.0 sign-in
    // log already returns only interactive sign-ins.
    const SI_SLICES = 4;
    const SI_MS = 9000;
    const siDeadline = Date.now() + SI_MS;
    const periodStartMs = new Date(siPeriodStart).getTime();
    const periodEndMs = siPeriodEnd ? new Date(siPeriodEnd).getTime() : now_ms;
    // isInteractive lets us count only real (interactive) sign-ins client-side - the log also holds
    // huge numbers of background token refreshes. ipAddress/appDisplayName are for diagnostics only.
    const siSelRich = "$select=userPrincipalName,location,status,isInteractive,ipAddress,appDisplayName";
    const siSelMin = "$select=userPrincipalName,location,status";
    const siHdr = { Authorization: `Bearer ${token}` };
    const isoZ = ms => new Date(ms).toISOString().split(".")[0] + "Z";

    // excl=true also asks Graph to leave out the expected countries (AU/NZ/MY) so far fewer rows come back;
    // if Graph rejects that filter the slice is retried without it (see fetchSlice below).
    // Switch: set to false to stop asking Graph to filter countries (the client-side filtering stays either way).
    const SI_COUNTRY_FILTER = true;
    const COUNTRY_EXCL = ["AU", "NZ", "MY"].map(c => ` and location/countryOrRegion ne '${c}'`).join("");
    async function fetchSliceOnce(startMs, endMs, excl, rich = true) {
      const t0 = Date.now();
      const filter = encodeURIComponent(`createdDateTime ge ${isoZ(startMs)} and createdDateTime lt ${isoZ(endMs)}${excl ? COUNTRY_EXCL : ""}`);
      let url = `https://graph.microsoft.com/v1.0/auditLogs/signIns?$top=${rich ? 1000 : 500}&${rich ? siSelRich : siSelMin}&$filter=${filter}`;
      const results = [];
      let error = null, pages = 0, throttled = 0;
      while (url) {
        const left = siDeadline - Date.now();
        if (left < 300) { error = "timeout"; break; }
        const ac = new AbortController();
        const timer = setTimeout(() => ac.abort(), left);
        try {
          const resp = await withTimeout((async () => {
            const r = await fetch(url, { headers: excl ? { ...siHdr, ConsistencyLevel: "eventual" } : siHdr, signal: ac.signal });
            const body = await r.json().catch(() => ({}));
            return { j: body, status: r.status, retry: r.headers && r.headers.get ? r.headers.get("retry-after") : null };
          })(), left, { j: { error: { message: "timeout" } }, status: 0 });
          clearTimeout(timer);
          const j = resp.j || {};
          // Graph is throttling us (5 requests / 10 s on the sign-in log): wait Retry-After and try this page again.
          if (resp.status === 429 || /too many requests/i.test((j.error && j.error.message) || "")) {
            const waitMs = Math.min(5, Number(resp.retry) || 2) * 1000;
            if (throttled < 4 && siDeadline - Date.now() > waitMs + 1500) { throttled++; await new Promise(r => setTimeout(r, waitMs)); continue; }
            error = "Too Many Requests"; break;
          }
          if (j.error) { error = j.error.message; break; }
          results.push(...(j.value || [])); pages++;
          url = j["@odata.nextLink"] || null;
          if (url && results.length >= 20000) { error = "too many sign-ins to read"; break; }   // safety cap
        } catch (e) { clearTimeout(timer); error = e.name === "AbortError" ? "timeout" : e.message; break; }
      }
      return { startMs, endMs, results, complete: !error && !url, error, pages, ms: Date.now() - t0, filtered: excl, rich, throttled };
    }
    async function fetchSlice(startMs, endMs) {
      const rejected = r => r.error && r.error !== "timeout" && r.pages === 0 && siDeadline - Date.now() > 2000;
      let r = await fetchSliceOnce(startMs, endMs, SI_COUNTRY_FILTER, true);
      let filterError = null, selectError = null;
      // Rejected by Graph (not a timeout): first drop the country filter, then the extra fields.
      if (r.filtered && rejected(r)) { filterError = r.error; r = await fetchSliceOnce(startMs, endMs, false, true); }
      if (r.rich && rejected(r)) { selectError = r.error; r = await fetchSliceOnce(startMs, endMs, false, false); }
      return { ...r, filterError, selectError };
    }

    // Start the slices NOW, in parallel with the main batch of Graph calls below.
    const sliceMs = (periodEndMs - periodStartMs) / SI_SLICES;
    // skipOverseas (a per-client setting): do not query the sign-in log at all
    const signInSkipped = skipOverseas === true;
    const siPromise = signInSkipped ? Promise.resolve([]) : Promise.all(Array.from({ length: SI_SLICES }, (_, i) =>
      fetchSlice(Math.round(periodStartMs + i * sliceMs), i === SI_SLICES - 1 ? periodEndMs : Math.round(periodStartMs + (i + 1) * sliceMs))));

    const FAST = 8500, SLOW = 8000;
    const emptyAll = { results: [], error: "timeout" };
    const emptyOne = { data: null, error: "timeout" };
    const emptyCSV = { rows: [], error: "timeout" };

    const devP = withTimeout(graphAll(token, "/deviceManagement/managedDevices?$top=200&$expand=windowsProtectionState", true), SLOW, emptyAll);
    // Same compliance policy list with assignments, to show whether each policy is assigned. A separate call, so a
    // failure here cannot hide the policies themselves.
    const compAssignP = withTimeout(graphAll(token, "/deviceManagement/deviceCompliancePolicies?$top=200&$expand=assignments"), FAST, emptyAll);
    const ncDeadline = Date.now() + FAST - 500;
    const [
      devR, ncR, scoreR, riskyR, caR, secDefaultsR, authMethodsR, compPoliciesR, appProtR,
      usersR, rolesR, _signInsPlaceholder, spUsageR, skusR, roleDefsR, secGroupsR, subsR,
    ] = await Promise.all([
      devP,
      devP.then(r => collectNonCompliance(token, r.results, ncDeadline)).catch(e => ({ byDevice: {}, bySetting: {}, topSettings: [], diag: { devices: 0, policyResolved: 0, settingResolved: 0, partial: false, error: e.message } })),
      withTimeout(graphOne(token, "/security/secureScores?$top=1"), FAST, emptyOne),
      withTimeout(graphAll(token, "/identityProtection/riskyUsers?$top=500&$filter=riskState eq 'atRisk'"), FAST, emptyAll),
      withTimeout(graphAll(token, "/identity/conditionalAccess/policies?$top=200"), FAST, emptyAll),
      withTimeout(graphOne(token, "/policies/identitySecurityDefaultsEnforcementPolicy"), FAST, emptyOne),
      withTimeout(graphOne(token, "/policies/authenticationMethodsPolicy"), FAST, emptyOne),
      withTimeout(graphAll(token, "/deviceManagement/deviceCompliancePolicies?$top=200"), FAST, emptyAll),
      withTimeout(graphOne(token, "/deviceAppManagement/managedAppPolicies?$top=200", true), FAST, emptyOne),
      withTimeout(graphAll(token, "/users?$top=500&$select=id,displayName,userPrincipalName,userType,accountEnabled,assignedLicenses,signInActivity,createdDateTime,mail", true), SLOW, emptyAll),
      withTimeout(graphAll(token, "/roleManagement/directory/roleAssignments?$expand=principal($select=id,displayName,userPrincipalName)&$top=200"), SLOW, emptyAll),
      Promise.resolve(emptyAll), // sign-in query runs separately after Promise.all
      withTimeout(graphReportCSV(token, "/reports/getSharePointSiteUsageDetail(period='D180')"), SLOW, emptyCSV),
      withTimeout(graphAll(token, "/subscribedSkus"), FAST, emptyAll),
      withTimeout(graphAll(token, "/roleManagement/directory/roleDefinitions?$select=id,displayName&$top=200"), FAST, emptyAll),
      withTimeout(graphOne(token, "/groups?$filter=securityEnabled+eq+true+and+mailEnabled+eq+false&$count=true&$top=1&$select=id", false, {"ConsistencyLevel":"eventual"}), FAST, emptyOne),
      // Commercial subscriptions (not the same as /subscribedSkus) -- used only
      // for upcoming renewal dates via nextLifecycleDateTime. Same
      // Organization.Read.All permission as the licence-count call above.
      withTimeout(graphAll(token, "/directory/subscriptions"), FAST, emptyAll),
    ]);

    // Combine the slices. Events from every slice are used, but only slices that finished count
    // as "checked" days, so a partial result is reported as partial.
    const siRes = await siPromise;
    // Devices that signed in to Microsoft 365 in the last 7 days of the period, and whether Intune manages them.
    // Best effort with a 5 second budget; a failure only removes this one figure from the report.
    let devSignIn = null;
    if (!signInSkipped) {
      try {
        const dsEnd = Math.min(periodEndMs, now_ms), dsStart = dsEnd - 7 * MS_DAY;
        const dsDeadline = Date.now() + 5000;
        const rows = []; let dsErr = null, capped = false;
        let url = `https://graph.microsoft.com/v1.0/auditLogs/signIns?$top=1000&$select=userPrincipalName,deviceDetail,status&$filter=${encodeURIComponent(`createdDateTime ge ${isoZ(dsStart)} and createdDateTime lt ${isoZ(dsEnd)}`)}`;
        for (let page = 0; url; page++) {
          const left = dsDeadline - Date.now();
          if (left < 500) { dsErr = "timeout"; break; }
          if (page >= 5) { capped = true; break; }
          const r = await withTimeout((async () => { const rr = await fetch(url, { headers: siHdr }); return { j: await rr.json().catch(() => ({})) }; })(), left, { j: { error: { message: "timeout" } } });
          if (r.j.error) { dsErr = r.j.error.message === "timeout" ? "timeout" : r.j.error.message; break; }
          for (const x of r.j.value || []) if (x.status && x.status.errorCode === 0) rows.push(x);
          url = r.j["@odata.nextLink"] || null;
        }
        devSignIn = dsErr && !rows.length ? { error: dsErr } : { ...summariseDeviceSignIns(rows), days: 7, to: new Date(dsEnd).toISOString(), partial: !!(dsErr || capped), error: null };
      } catch (e) { devSignIn = { error: e.message }; }
    }
    const periodDays = Math.max(1, Math.round((periodEndMs - periodStartMs) / MS_DAY));
    const okSlices = siRes.filter(x => x.complete);
    const signInWindow = okSlices.length
      ? Math.min(periodDays, Math.round(okSlices.reduce((acc, x) => acc + (x.endMs - x.startMs), 0) / MS_DAY))
      : 0;
    const signInPartial = okSlices.length > 0 && okSlices.length < siRes.length;
    // Which dates were NOT fully read, and whether the period is older than Microsoft keeps sign-in
    // logs (30 days on Entra ID P1/P2, 7 on free) - older sign-ins return nothing, with no error.
    const fmtDay = ms => new Date(ms).toLocaleDateString("en-NZ", { day: "numeric", month: "short", timeZone: "UTC" });
    const signInMissing = siRes.filter(x => !x.complete).map(x => `${fmtDay(x.startMs)} - ${fmtDay(x.endMs - 1)}`);
    const retentionCutoffMs = now_ms - 30 * MS_DAY;
    const signInRetentionFrom = periodStartMs < retentionCutoffMs ? fmtDay(retentionCutoffMs) : null;
    const signInsRFinal = { results: siRes.flatMap(x => x.results), error: okSlices.length ? null : "timeout" };

    // ── Devices ───────────────────────────────────────────────────────────────
    const comp  = { compliant: 0, noncompliant: 0, unknown: 0 };
    let mobileCount = 0, iosCount = 0, androidCount = 0;  // track mobile to exclude from other metrics
    const encryption = { encrypted: 0, notEncrypted: 0 };
    const notCompliantList = [], notEncryptedList = [], patchOver90Devices = [], lowDisk = [];
    const avNotActive = [], avOutOfDate = [];   // AV state lists
    let avActiveCount = 0, avNotActiveCount = 0, avOutOfDateCount = 0;
    const patchStatus = { current: 0, over30: 0, over90: 0 };
    let staleCount = 0;
    const win10List = [];
    let win10 = 0, win11 = 0, win24h2 = 0, win25h2 = 0, macOS = 0, linux = 0;

    for (const d of devR.results) {
      const os    = (d.operatingSystem || "").toLowerCase();
      const model = `${d.model || ""} ${d.manufacturer || ""}`.toLowerCase();

      // Mobile — count only, exclude from all other metrics
      const isMobile = os.includes("android") || os.includes("ios");
      if (os.includes("android")) { mobileCount++; androidCount++; }
      else if (os.includes("ios")) { mobileCount++; iosCount++; }

      // Compliance — include mobile
      const cs = d.complianceState in comp ? d.complianceState : "unknown";
      comp[cs]++;
      if (cs === "noncompliant") {
        notCompliantList.push({
          _id: d.id,
          name: d.deviceName || "Unknown",
          user: d.userPrincipalName || d.emailAddress || "Unknown",
          os:   /windows/i.test(d.operatingSystem || "") && d.osVersion ? winVersionLabel(d.osVersion) : `${d.operatingSystem || ""}${d.osVersion ? " " + d.osVersion : ""}`,
          lastSync: d.lastSyncDateTime || null,
        });
      }

      // Skip remaining metrics for mobile
      if (isMobile) continue;

      // Staleness & patch
      const lastSync = d.lastSyncDateTime ? new Date(d.lastSyncDateTime).getTime() : 0;
      const ageDays  = lastSync ? (now_ms - lastSync) / MS_DAY : Infinity;
      if (ageDays > 90) staleCount++;
      if (ageDays > 90) {
        patchStatus.over90++;
        patchOver90Devices.push({ name: d.deviceName, user: d.userPrincipalName || d.emailAddress || "Unknown", lastSeen: d.lastSyncDateTime || null, os: winVersionLabel(d.osVersion || "") });
      } else if (ageDays > 30) {
        patchStatus.over30++;
      } else {
        patchStatus.current++;
      }

      // Disk
      if (d.freeStorageSpaceInBytes > 0 && d.totalStorageSpaceInBytes > 0) {
        const pct = Math.round((d.freeStorageSpaceInBytes / d.totalStorageSpaceInBytes) * 100);
        if (pct < 15) lowDisk.push({ name: d.deviceName, user: d.userPrincipalName || d.emailAddress || "Unassigned", pct, gb: Math.round(d.freeStorageSpaceInBytes / BYTES_PER_GB) });
      }

      // OS version
      const ver = d.osVersion || "";
      if      (os.includes("mac"))         macOS++;
      else if (os.includes("linux"))        linux++;
      else if (ver.includes("26200"))       win25h2++;
      else if (ver.includes("26100"))       win24h2++;
      else if (ver.startsWith("10.0.2"))   win11++;
      else if (ver.startsWith("10.0.1")) {
        win10++;
        win10List.push({ name: d.deviceName || "Unknown", user: d.userPrincipalName || d.emailAddress || "Unknown", version: ver, label: winVersionLabel(ver).split(" \u2014 ")[0], lastSync: d.lastSyncDateTime || null });
      }

      // Antivirus state (Windows only, from the windowsProtectionState expand).
      // Microsoft's fields are malwareProtectionEnabled, realTimeProtectionEnabled and signatureUpdateOverdue. They
      // describe Microsoft Defender. When another antivirus product (for example Norton or ESET) is the main one,
      // Defender can run in passive mode and report "off" although the device is protected. So "not active" here
      // means "Defender is not active", not "the device has no antivirus".
      if (os.includes("windows")) {
        const avState = d.windowsProtectionState || null;
        if (avState) {
          const isProtected = avState.malwareProtectionEnabled === true || avState.realTimeProtectionEnabled === true;
          const avStale     = avState.signatureUpdateOverdue === true;
          if (!isProtected) {
            avNotActiveCount++;
            avNotActive.push({ name: d.deviceName, user: d.userPrincipalName || d.emailAddress || "Unknown" });
          } else if (avStale) {
            avOutOfDateCount++;
            avOutOfDate.push({ name: d.deviceName, user: d.userPrincipalName || d.emailAddress || "Unknown", signatureVersion: avState.signatureVersion || null, lastReported: avState.lastReportedDateTime || null });
          } else {
            avActiveCount++;
          }
        }
      }

      // Encryption
      // macOS excluded — Intune does not reliably report FileVault state via isEncrypted
      const isMacOS = (d.operatingSystem || "").toLowerCase().includes("mac");
      if (d.isEncrypted === true) {
        encryption.encrypted++;
      } else if (d.isEncrypted === false && !isMacOS) {
        encryption.notEncrypted++;
        notEncryptedList.push({ name: d.deviceName, user: d.userPrincipalName || d.emailAddress || "Unknown", os: `${d.operatingSystem || ""}${d.osVersion ? " " + d.osVersion : ""}` });
      }
    }

    // ── Conditional Access ────────────────────────────────────────────────────
    const caPolicies   = caR.results;
    const caEnabled    = caPolicies.filter(p => p.state === "enabled").length;
    const caReportOnly = caPolicies.filter(p => p.state === "enabledForReportingButNotEnforced").length;
    const legacyAuthPolicy  = caPolicies.find(p => dn(p).includes("legacy"));
    const mfaAllUsersPolicy = caPolicies.find(p => dn(p).includes("require") && dn(p).includes("multifactor") && !dn(p).includes("admin"));
    const adminMfaPolicy    = caPolicies.find(p => (dn(p).includes("admin") || dn(p).includes("phishing")) && dn(p).includes("multifactor"));
    const geoBlockPolicy    = caPolicies.find(p => dn(p).includes("block") && (dn(p).includes("countr") || dn(p).includes("location")));

    // ── Auth methods ──────────────────────────────────────────────────────────
    const authConfigs = authMethodsR.data?.authenticationMethodConfigurations || [];
    const getAuth = id => authConfigs.find(m => m.id === id);
    const tapConfig = getAuth("TemporaryAccessPass");
    const authMethods = {
      authAppEnabled: getAuth("MicrosoftAuthenticator")?.state === "enabled",
      fido2Enabled:   getAuth("Fido2")?.state === "enabled",
      smsEnabled:     getAuth("Sms")?.state === "enabled",
      tapEnabled:     tapConfig?.state === "enabled",
      tapReusable:    tapConfig?.isUsableOnce === false,
    };

    // ── Compliance policies & app protection ──────────────────────────────────
    const compPolicies    = compPoliciesR.results;
    const appProtPolicies = appProtR.data?.value || [];
    // Compliance policies the tenant has set, scored against the Integricity baseline (shown on one-off reports only)
    const compAssignR = await compAssignP;
    const assurance = buildAssurance({
      policiesR: compPoliciesR, assignR: compAssignR, caPolicies, appProtCount: appProtPolicies.length, appProtKnown: !appProtR.error,
      counts: { total: devR.results.length, windows: win10 + win11 + win24h2 + win25h2, ios: iosCount, android: androidCount },
    });
    const countType = (arr, kw) => arr.filter(p => (p["@odata.type"] || "").toLowerCase().includes(kw)).length;

    // ── Users & sign-ins ──────────────────────────────────────────────────────
    const allUsers = usersR.results;
    const guestCount = allUsers.filter(u => u.userType === "Guest").length;
    // Shared mailboxes: enabled, non-guest, no assigned licences, has a mail address
    const sharedMailboxCount = allUsers.filter(u =>
      u.userType !== "Guest" &&
      u.accountEnabled !== false &&
      u.mail &&
      (!u.assignedLicenses || u.assignedLicenses.length === 0)
    ).length;
    // Licensed users: enabled, non-guest, has at least one licence assigned
    const licensedUserCount = allUsers.filter(u =>
      u.userType !== "Guest" &&
      u.accountEnabled !== false &&
      u.assignedLicenses && u.assignedLicenses.length > 0
    ).length;

    // Primary user licence SKU part numbers — only these are flagged for 90d inactivity
    const PRIMARY_SKUS = new Set([
      "SPB","SMB_BUSINESS_PREMIUM","O365_BUSINESS_PREMIUM","O365_BUSINESS_ESSENTIALS",
      "SMB_BUSINESS","OFFICESUBSCRIPTION","ENTERPRISEPACK","ENTERPRISEPREMIUM",
      "STANDARDPACK","STANDARDWOFFPACK","ENTERPRISEWITHSCAL","DESKLESSPACK","DESKLESS",
    ]);
    // Build a quick skuId → skuPartNumber lookup from the subscribed SKUs
    const skuIdToPartNum = {};
    for (const s of skusR.results) { if (s.skuId) skuIdToPartNum[s.skuId] = s.skuPartNumber || ""; }

    const notSignedIn90Licensed = [], notSignedIn90Guest = [], inactiveSignInDiag = [];
    const NEW_ACCOUNT_DAYS = 14; // an account created in the last 14 days that has never signed in is not stale
    for (const u of allUsers) {
      if (u.accountEnabled === false) continue;
      const isGuest = u.userType === "Guest";
      // Latest of all three timestamps. lastSignInDateTime is interactive only, so a user who stays signed in
      // (token refresh) can look inactive if only that field is read.
      const sia = u.signInActivity || {};
      const stamps = [sia.lastSignInDateTime, sia.lastNonInteractiveSignInDateTime, sia.lastSuccessfulSignInDateTime]
        .map(t => (t ? new Date(t).getTime() : NaN)).filter(Number.isFinite);
      const lastMs     = stamps.length ? Math.max(...stamps) : null;
      const lastSignIn = lastMs === null ? null : new Date(lastMs).toISOString();
      const daysSince  = lastMs === null ? Infinity : (now_ms - lastMs) / MS_DAY;
      if (daysSince <= 90) continue; // catches both active users and never-signed-in (Infinity > 90)
      const createdMs = u.createdDateTime ? new Date(u.createdDateTime).getTime() : NaN;
      if (lastMs === null && Number.isFinite(createdMs) && (now_ms - createdMs) / MS_DAY < NEW_ACCOUNT_DAYS) continue;
      const row = { name: u.displayName, upn: u.userPrincipalName, lastSignIn, daysSince: isFinite(daysSince) ? Math.round(daysSince) : null };
      const raw = { name: u.displayName, upn: u.userPrincipalName, interactive: sia.lastSignInDateTime || null, nonInteractive: sia.lastNonInteractiveSignInDateTime || null, successful: sia.lastSuccessfulSignInDateTime || null, created: u.createdDateTime || null };
      if (isGuest) {
        notSignedIn90Guest.push(row);
        inactiveSignInDiag.push({ kind: "Guest", ...raw });
      } else {
        // Only flag users with a primary user licence (Business Basic/Standard/Premium, E1/E3/E5, F3)
        const hasPrimary = (u.assignedLicenses || []).some(lic => PRIMARY_SKUS.has(skuIdToPartNum[lic.skuId] || ""));
        if (hasPrimary) {
          notSignedIn90Licensed.push(row);
          inactiveSignInDiag.push({ kind: "Licensed", ...raw });
        }
      }
    }
    notSignedIn90Licensed.sort((a, b) => b.daysSince - a.daysSince);
    notSignedIn90Guest.sort((a, b) => b.daysSince - a.daysSince);

    // ── Licences ──────────────────────────────────────────────────────────────
    const skuNames = { ...GUID_MAP };
    for (const sku of skusR.results) {
      if (sku.skuId && sku.skuPartNumber) {
        skuNames[sku.skuId] = SKU_MAP[sku.skuPartNumber]
          || GUID_MAP[sku.skuId]
          || sku.skuPartNumber.split("_").map(w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join(" ");
      }
    }
    // Build licence summary from subscribedSkus (preferred — includes available count)
    let licenceSummary = skusR.results
      .filter(s => s.skuId && s.skuPartNumber && (s.consumedUnits || 0) > 0)
      .map(s => {
        const name = skuNames[s.skuId] || s.skuPartNumber;
        // Free/viral SKUs (Power Automate/Power Apps/Power BI Free, etc.) and anything with "trial" in the
        // name are listed after the paid ones
        const free = /(^|_)(FREE|VIRAL)(_|$)|^POWER_BI_STANDARD$/i.test(s.skuPartNumber) || /\(free\)/i.test(name) || /trial/i.test(name) || /trial/i.test(s.skuPartNumber);
        // A licence with no purchased units (e.g. Microsoft Intune included with another plan) shows as n / n
        // like the others, instead of a special "assigned / none purchased" row.
        const consumed = s.consumedUnits || 0;
        return { name, count: consumed, available: s.prepaidUnits?.enabled || consumed, free };
      });
    licenceSummary = sortLicences(licenceSummary);

    // Fallback: if subscribedSkus returned nothing, count from user assignedLicenses
    if (licenceSummary.length === 0 && usersR.results.length > 0) {
      const licCounts = {};
      for (const u of usersR.results) {
        for (const lic of (u.assignedLicenses || [])) {
          if (!lic.skuId) continue;
          const name = skuNames[lic.skuId] || lic.skuId;
          licCounts[name] = (licCounts[name] || 0) + 1;
        }
      }
      licenceSummary = Object.entries(licCounts)
        .sort((a, b) => b[1] - a[1])
        .map(([name, count]) => ({ name, count, available: 0 }));
    }

    // ── Upcoming licence renewals ────────────────────────────────────────────
    // /directory/subscriptions (companySubscription) is a different resource
    // from /subscribedSkus above -- it carries nextLifecycleDateTime, the date
    // a subscription moves to its next state if not renewed. That field alone
    // doesn't say monthly vs annual billing (no such field exists on this
    // resource). The billing term is worked out from the length of the current
    // term instead: createdDateTime (when this subscription record started)
    // to nextLifecycleDateTime. About a month = Monthly, a whole number of
    // years = Annual/Multi-year, anything else (or no start date) = "Not
    // confirmed" rather than a guess. NOTE: the old test (renewal <=35 days
    // away = Monthly) mislabelled every yearly subscription that was within
    // a month of its anniversary as Monthly.
    //
    // Note: Microsoft creates a NEW subscription record each renewal and
    // leaves the prior one behind as status "Suspended"/"LockedOut" with a
    // stale nextLifecycleDateTime, rather than updating one record in place
    // -- filtering to status "Enabled" is what keeps this to the live,
    // still-current subscription per SKU, not a superseded leftover.
    const licenceRenewalsError = subsR.error === "timeout" ? "timeout" : null;
    const licenceRenewals = (subsR.results || [])
      .filter(s => s.nextLifecycleDateTime && s.status === "Enabled" && !s.isTrial)
      .map(s => {
        const daysAway = Math.round((new Date(s.nextLifecycleDateTime).getTime() - now_ms) / MS_DAY);
        const created = s.createdDateTime ? Date.parse(s.createdDateTime) : NaN;
        const termDays = Number.isNaN(created) ? null : Math.round((Date.parse(s.nextLifecycleDateTime) - created) / MS_DAY);
        // Default is Monthly: when the term can't be read (the usual case for a subscription that has
        // renewed in place) the row shows Monthly, per Integricity's decision. `assumed` records that.
        let cycle = "Monthly", assumed = true;
        if (termDays !== null && termDays > 0) {
          const months = Math.round(termDays / 30.4375);
          if (termDays <= 35) assumed = false;
          else if (months >= 12 && months % 12 === 0) { cycle = "Annual/Multi-year"; assumed = false; }
        }
        return {
          name: skuNames[s.skuId] || s.skuPartNumber || "Unknown licence",
          seats: s.totalLicenses || 0,
          renewalDate: s.nextLifecycleDateTime,
          daysAway,
          cycle,
          assumed,
          termDays,
        };
      })
      .filter(r => r.daysAway >= 0 && r.daysAway <= 90)
      .sort((a, b) => a.daysAway - b.daysAway);

    // ── Admin roles ───────────────────────────────────────────────────────────
    const roleDefMap = {};
    for (const rd of roleDefsR.results) { if (rd.id) roleDefMap[rd.id] = rd.displayName || rd.id; }

    // Partner access (Microsoft 365 Lighthouse / GDAP) is granted to the partner's own security groups, which
    // appear here as groups from another tenant (unresolved, or named like AdminAgents / GDAP). That is the
    // service provider's access, not the client's own administrators, so it is left out of this list.
    const PARTNER_NAME = /gdap|lighthouse|delegated admin|adminagents|helpdeskagents|foreign/i;
    let partnerAssignmentsIgnored = 0;
    const isPartnerPrincipal = p => !p || !(p.displayName || p.userPrincipalName) || /foreign/i.test(String(p["@odata.type"] || "")) || (!p.userPrincipalName && PARTNER_NAME.test(p.displayName || ""));
    const adminByUser = {};
    for (const a of rolesR.results) {
      const roleName = roleDefMap[a.roleDefinitionId] || a.roleDefinitionId;
      if (!ADMIN_ROLES.has(roleName)) continue;
      if (isPartnerPrincipal(a.principal)) { partnerAssignmentsIgnored++; continue; }
      const p = a.principal || {};
      const uid = p.id || p.userPrincipalName;
      if (!uid) continue;
      if (!adminByUser[uid]) adminByUser[uid] = { name: p.displayName || "Unknown", upn: p.userPrincipalName || "", roles: [] };
      if (!adminByUser[uid].roles.includes(roleName)) adminByUser[uid].roles.push(roleName);
    }
    const adminRoleMembers = Object.values(adminByUser)
      .map(u => ({ ...u, roles: u.roles.sort() }))
      .sort((a, b) => a.name.localeCompare(b.name));

    // ── Overseas sign-ins — expected countries excluded, full names resolved ────
    // Build UPN->name lookup from the users we already fetched
    const upnNameMap = new Map();
    for (const u of (usersR.results || [])) {
      if (u.userPrincipalName && u.displayName) upnNameMap.set(u.userPrincipalName.toLowerCase(), u.displayName);
    }
    const SKIP_CC = new Set(["AU", "NZ", "MY", ""]);  // AU, NZ, Malaysia = expected
    const extMap = new Map();
    let totalOverseasLogins = 0;
    // Diagnostics: what the overseas traffic actually is (interactive or background, which IPs/apps)
    const ovStat = { read: 0, overseas: 0, interactive: 0, nonInteractive: 0, sharedGateway: 0 };
    const ovIps = new Map(), ovApps = new Map();
    const bump = (m, k) => m.set(k, (m.get(k) || 0) + 1);
    const ovEvents = [];
    for (const s of (signInsRFinal.results || [])) {
      const upn = s.userPrincipalName;
      const cc  = s.location?.countryOrRegion || "";
      ovStat.read++;
      if (!upn) continue;
      if (SKIP_CC.has(cc)) continue;                    // expected countries
      if ((s.status?.errorCode ?? 1) !== 0) continue;  // successful only
      ovStat.overseas++;
      bump(ovIps, s.ipAddress || "(unknown)"); bump(ovApps, s.appDisplayName || "(unknown)");
      // Count real (interactive) sign-ins only; background token refreshes are not "logins".
      // If Graph did not return the flag, the sign-in is treated as interactive.
      if (s.isInteractive === false) { ovStat.nonInteractive++; continue; }
      ovStat.interactive++;
      ovEvents.push({ upn, cc, ip: s.ipAddress || "" });
    }
    // Shared gateway filter: a company VPN / web gateway puts many different people on the same
    // overseas IP address. Any IP used by SHARED_IP_MIN_USERS or more different users is treated as
    // shared infrastructure and left out of the metric (it is reported separately, never hidden).
    const SHARED_IP_MIN_USERS = 5;
    const ipUsers = new Map();
    for (const e of ovEvents) { if (!e.ip) continue; if (!ipUsers.has(e.ip)) ipUsers.set(e.ip, new Set()); ipUsers.get(e.ip).add(e.upn); }
    const sharedIps = new Map();   // ip -> { users, events }
    for (const [ip, users] of ipUsers) if (users.size >= SHARED_IP_MIN_USERS) sharedIps.set(ip, { users: users.size, events: 0 });
    for (const e of ovEvents) {
      if (e.ip && sharedIps.has(e.ip)) { sharedIps.get(e.ip).events++; ovStat.sharedGateway++; continue; }
      totalOverseasLogins++;
      const key = e.upn + "|" + e.cc;
      if (!extMap.has(key)) extMap.set(key, { upn: e.upn, cc: e.cc, countryFull: countryName(e.cc), eventCount: 0 });
      extMap.get(key).eventCount++;
    }
    const sharedGatewaySummary = {
      events: ovStat.sharedGateway, minUsers: SHARED_IP_MIN_USERS,
      ips: [...sharedIps].map(([ip, v]) => ({ ip, users: v.users, events: v.events })).sort((x, y) => y.events - x.events).slice(0, 10),
    };
    // Group by user — collect all countries and total events
    const userMap = new Map();
    for (const row of extMap.values()) {
      if (!userMap.has(row.upn)) userMap.set(row.upn, { upn: row.upn, name: upnNameMap.get(row.upn.toLowerCase()) || '', eventCount: 0, countries: [] });
      const u = userMap.get(row.upn);
      u.eventCount += row.eventCount;
      u.countries.push(`${row.countryFull} (${row.eventCount})`);
    }
    const externalByUser = [...userMap.values()].sort((a, b) => b.eventCount - a.eventCount);

    // ── SharePoint ────────────────────────────────────────────────────────────
    const spRows = spUsageR.rows || [];
    const spFirstRow = spRows[0] || {};
    const spKeys = Object.keys(spFirstRow);
    const siteUrlKey     = spKeys.find(k => k.toLowerCase().includes("site url"))       || "Site URL";
    const lastActivityKey= spKeys.find(k => k.toLowerCase().includes("last activity"))  || "Last Activity Date";
    const storageUsedKey = spKeys.find(k => k.toLowerCase().includes("storage used"))   || "Storage Used (Byte)";
    const siteTypeKey    = spKeys.find(k => k.toLowerCase().includes("site type") || k.toLowerCase().includes("template type")) || "";
    const isDeletedKey   = spKeys.find(k => k.toLowerCase().includes("is deleted"))     || "";

    const cutoff180 = now_ms - 180 * MS_DAY;
    let spSiteCount = 0, spGroupCount = 0, spCommCount = 0, spChannelCount = 0, spClassicCount = 0, spOtherCount = 0, spTotalUsedGB = 0;
    const inactiveSites = [];
    let spExcludedBlank = 0; // blank-template, no-activity, 0 GB entries left out of all counts
    const otherSitesList = []; // diagnostics only: every site counted under Other
    const spTemplates = new Map(); // raw Root Web Template value -> { template, kind, count, gb }

    // Additional column keys confirmed from live API
    const ownerNameKey      = spKeys.find(k => k.toLowerCase().includes("owner display"))       || "";
    const ownerPrincipalKey = spKeys.find(k => k.toLowerCase().includes("owner principal"))     || "";
    const rootTemplateKey   = spKeys.find(k => k.toLowerCase().includes("root web template") || k.toLowerCase().includes("template")) || "";

    // Derive the tenant's SharePoint base URL from any onmicrosoft.com UPN in the data
    // e.g. Finance@TPS1.onmicrosoft.com → https://TPS1.sharepoint.com
    let spBaseUrl = "";
    for (const row of spRows) {
      const upn = (ownerPrincipalKey && row[ownerPrincipalKey]) || "";
      const m = upn.match(/@([^.]+)\.onmicrosoft\.com$/i);
      if (m) { spBaseUrl = `https://${m[1]}.sharepoint.com`; break; }
    }

    for (const row of spRows) {
      if (isDeletedKey && (row[isDeletedKey] || "").toLowerCase() === "true") continue;

      const siteUrl    = row[siteUrlKey] || "";
      const ownerName  = (ownerNameKey      && row[ownerNameKey])      || "";
      const ownerUpn   = (ownerPrincipalKey && row[ownerPrincipalKey]) || "";
      const template   = (rootTemplateKey   && row[rootTemplateKey])   || "";

      // Skip personal OneDrive sites
      if (siteUrl.toLowerCase().includes("/personal/")) continue;
      if (siteTypeKey && (row[siteTypeKey] || "").toLowerCase().includes("onedrive")) continue;
      const kind = classifySiteTemplate(template);
      if (kind === "personal") continue;

      // Bucketing is done by lib/site-templates.js, which matches both raw
      // template codes ("GROUP#0", "STS#3", "TEAMCHANNEL#1" - an exact-match
      // check on the bare word used to miss these, dumping every site into one
      // catch-all) and friendlier names. Buckets: Group, Communication,
      // Teams sites (STS#3 - modern team site not connected to an M365 Group),
      // Teams channels (the hidden site behind a private/shared channel),
      // Classic (STS#0) and Other (system sites such as App Catalog / Search
      // Center / My Site host, or any unrecognised value).
      //
      // "Total sites" and "Storage used" include every site regardless of
      // type - each bucket is its own breakdown figure and all of them count
      // toward both headline totals, so the buckets always sum to the total.
      const siteGB = (parseInt(row[storageUsedKey] || "0", 10) || 0) / BYTES_PER_GB;
      // Placeholder entries: no template, no recorded activity and no storage.
      // They don't appear as sites in the SharePoint admin center,
      // so they are left out of every count; the number is kept for the
      // diagnostics panel only.
      if (!template.trim() && !row[lastActivityKey] && siteGB < 0.05) { spExcludedBlank++; continue; } // < 0.05 GB shows as 0.0 GB
      spSiteCount++;
      if      (kind === "group")         spGroupCount++;
      else if (kind === "communication") spCommCount++;
      else if (kind === "teams")         spOtherCount++; // STS#3 no-group team site: rare, folded into Other
      else if (kind === "channel")       spChannelCount++;
      else if (kind === "classic")       spClassicCount++;
      else                               spOtherCount++;
      spTotalUsedGB += siteGB;
      if ((kind === "other" || kind === "teams") && otherSitesList.length < 500) {
        otherSitesList.push({
          url: siteUrl || null,
          template: template.trim() || "(blank)",
          owner: ownerName || ownerUpn || null,
          lastActivity: row[lastActivityKey] || null,
          gb: Math.round(siteGB * 100) / 100,
        });
      }

      // Raw template values actually seen, so the review step can show what
      // Microsoft returned instead of us guessing at it.
      const tplKey = template.trim() || "(blank)";
      if (!spTemplates.has(tplKey)) spTemplates.set(tplKey, { template: tplKey, kind, count: 0, gb: 0 });
      const tplEntry = spTemplates.get(tplKey);
      tplEntry.count++;
      tplEntry.gb += siteGB;

      const lastActivity = row[lastActivityKey] || null;
      // Only flag sites with a known last activity date older than 180 days.
      // Sites with no last activity date are excluded — Microsoft reports D180 only,
      // so a blank date means no file activity in the window but the site may still be in use.
      if (lastActivity && new Date(lastActivity).getTime() < cutoff180) {
        // Clean site name from Owner Display Name (strip " Owners" / " Members" etc.)
        const siteName = ownerName
          .replace(/ Owners$/i, "").replace(/ Members$/i, "").replace(/ Visitors$/i, "").trim()
          || ownerUpn.split("@")[0]
          || "Unknown site";

        // Construct URL: use CSV value if present, otherwise build from ownerUpn alias + tenant domain
        // e.g. Finance@TPS1.onmicrosoft.com → https://TPS1.sharepoint.com/sites/Finance
        let resolvedUrl = siteUrl;
        if (!resolvedUrl && ownerUpn && spBaseUrl) {
          const alias = ownerUpn.split("@")[0];
          if (alias) resolvedUrl = `${spBaseUrl}/sites/${alias}`;
        }

        inactiveSites.push({ name: siteName, url: resolvedUrl || null, lastActivity: lastActivity || null });
      }
    }
    spTotalUsedGB = Math.round(spTotalUsedGB * 10) / 10;

    // NOTE: spTotalUsedGB is always the per-site sum computed above. The tenant-wide
    // getSharePointSiteUsageStorage trend report is no longer requested: it has no
    // per-site breakdown, so it could not exclude the placeholder / system sites.

    // ── Risk register ─────────────────────────────────────────────────────────
    const risks = [];
    const risk = (sev, area, finding, action) => risks.push({ severity: sev, area, finding, action });
    const p = (n, s, pl) => `${n} ${n === 1 ? s : pl}`;

    if (!legacyAuthPolicy) risk("high","Conditional Access","The tenant has no policy that blocks legacy authentication.","Create a CA policy that blocks legacy authentication. Enforce the policy.");
    else if (policyStatus(legacyAuthPolicy) === "report-only") risk("high","Conditional Access","The block of legacy authentication is in report-only mode. It is not enforced.","Switch the policy to enforced after you check the exceptions.");
    if (adminMfaPolicy && policyStatus(adminMfaPolicy) === "report-only") risk("high","Conditional Access","The phishing-resistant MFA policy for admins is in report-only mode.","Switch the policy to enforced when the admins are ready.");
    if (avNotActiveCount > 0) risk("medium","Intune / Antivirus",`Microsoft Defender is not active on ${p(avNotActiveCount,"device","devices")}. The device can use another antivirus product.`,"Check each device. Make sure that an antivirus product is active. If none is active, turn on Defender.");
    if (avOutOfDateCount > 0) risk("medium","Intune / Antivirus",`Microsoft Defender definitions are out of date on ${p(avOutOfDateCount,"device","devices")}.`,"Start a definition update in Intune. Or find the cause of a connection problem.");
    if (encryption.notEncrypted > 0) risk("high","Intune / Device Security",`${p(encryption.notEncrypted,"device is","devices are")} not encrypted.`,"Turn on BitLocker with an Intune encryption policy.");
    if (comp.noncompliant > 0) risk("high","Intune / Compliance",`${p(comp.noncompliant,"device is","devices are")} non-compliant.`,"Check the non-compliant devices. Correct the problems.");
    if (secDefaultsR.data?.isEnabled === false && caEnabled < 3) risk("high","Entra ID","Security Defaults is off and the tenant has fewer than 3 enforced CA policies.","Make sure that the CA policies give the same protection as Security Defaults.");
    if (riskyR.results.length > 0) risk("high","Entra ID Protection",`${p(riskyR.results.length,"user account is","user accounts are")} flagged as at-risk.`,"Check the accounts. Reset the passwords now.");
    if (patchStatus.over90 > 0) risk("high","Intune / Patch Management",`${p(patchStatus.over90,"device","devices")} did not check in for more than 90 days (3 or more patch cycles).`,"Find the cause. The devices can be offline, lost or not managed.");
    if (patchStatus.over30 > 0) risk("medium","Intune / Patch Management",`${p(patchStatus.over30,"device","devices")} did not check in for 30 to 90 days (1 or 2 patch cycles behind).`,"Check the devices. Put them under management again.");
    if (externalByUser.length > 0) risk("medium","Entra ID / Sign-ins",`${p(externalByUser.length,"user","users")} signed in from outside AU/NZ/MY in the report period.`,"Check for unexpected access. Make sure that MFA and CA policies are enforced.");
    if (countType(compPolicies,"windows") === 0) risk("medium","Intune / Compliance","The tenant has no Windows compliance policy.","Create a Windows compliance policy.");
    if (appProtPolicies.length === 0) risk("medium","Intune / App Protection","The tenant has no app protection (MAM) policies.","Add MAM policies if users can use personal devices (BYOD).");
    if (authMethods.smsEnabled) risk("medium","Authentication Methods","SMS sign-in is on. It gives less protection than phishing-resistant MFA.","Review whether SMS should remain available tenant-wide");
    if (authMethods.tapEnabled && authMethods.tapReusable) risk("medium","Authentication Methods","Temporary Access Pass (TAP) is reusable.","Change TAP to one-time use.");
    if (!geoBlockPolicy) risk("medium","Conditional Access","The tenant has no geographic restriction policy.","Consider blocking sign-ins from outside AU/NZ/MY");
    if (win10 > 0) risk("medium","Intune / Patch Management",`${p(win10,"device uses","devices use")} Windows 10. Microsoft ended support in October 2025.`,"Plan the upgrade to Windows 11. Do the upgrade.");
    const totalInactive = notSignedIn90Licensed.length + notSignedIn90Guest.length;
    if (totalInactive > 0) risk("low","Entra ID / Users",`${p(totalInactive,"user","users")} did not sign in for 90 or more days (${notSignedIn90Licensed.length} licensed, ${notSignedIn90Guest.length} guest).`,"Review for stale or unused accounts — disable licensed users, remove guest access");
    if (inactiveSites.length > 0) risk("low","SharePoint",`${p(inactiveSites.length,"SharePoint site","SharePoint sites")} had no activity for 180 or more days.`,"Check the sites for archive or deletion.");
    // Unencrypted devices: alphabetical by machine name (case-insensitive, numbers in natural order) - every output uses this order
    // Devices over 90 days: longest since last check-in first (a device that never checked in counts as longest)
    patchOver90Devices.sort((a, b) => (a.lastSeen ? new Date(a.lastSeen).getTime() : -Infinity) - (b.lastSeen ? new Date(b.lastSeen).getTime() : -Infinity) || String(a.name || "").localeCompare(String(b.name || "")));
    // Non-compliant devices: alphabetical by machine name too
    for (const x of notCompliantList) { x.reason = reasonText(ncR.byDevice[x._id], ncR.bySetting[x._id] || ncR.bySetting[String(x.name || "").toLowerCase()]); delete x._id; }
    win10List.sort((a, b) => String(b.version).localeCompare(String(a.version), "en", { numeric: true }) || String(a.name).localeCompare(String(b.name), "en", { sensitivity: "base", numeric: true }));
    notCompliantList.sort((a, b) => String(a.name || "").localeCompare(String(b.name || ""), "en", { sensitivity: "base", numeric: true }));
    notEncryptedList.sort((a, b) => String(a.name || "").localeCompare(String(b.name || ""), "en", { sensitivity: "base", numeric: true }));
    // Lowest free space first (percent free, then GB free) - every output uses this order
    lowDisk.sort((a, b) => (a.pct - b.pct) || (a.gb - b.gb));
    if (lowDisk.length > 0) risk("low","Intune / Device Health",`${p(lowDisk.length,"device has","devices have")} less than 15% free disk space.`,"Remove files to make free disk space, or add storage.");
    risks.sort((a, b) => SEV_ORDER[a.severity] - SEV_ORDER[b.severity]);

    const scoreRaw = scoreR.data?.value?.[0] ?? null;

    const report = {
      total: devR.results.length,
      comp, staleCount, lowDisk, mobileCount, iosCount, androidCount, win10, win11, win24h2, win25h2, macOS, linux,
      encryption, notEncryptedList, notCompliantList, nonComplianceReasons: ncR.topSettings, nonComplianceDiag: ncR.diag, win10List, patchStatus, patchOver90: patchOver90Devices, // full list — no cap
      assurance, deviceSignIns: devSignIn,
      av: { active: avActiveCount, notActive: avNotActiveCount, outOfDate: avOutOfDateCount, notActiveList: avNotActive.slice(0,50), outOfDateList: avOutOfDate.slice(0,50) },
      score: scoreRaw ? { pct: Math.round((scoreRaw.currentScore/scoreRaw.maxScore)*100), cur: Math.round(scoreRaw.currentScore), max: Math.round(scoreRaw.maxScore) } : null,
      risky: riskyR.results.length,
      // Set when Microsoft refused or could not return the risky-user list (e.g. no Entra ID P2): the count above is then NOT a real zero
      riskyError: riskyR.error || null,
      // At-risk accounts for the on-screen diagnostics panel only (names are NOT used in any report or export)
      riskyList: riskyR.results.slice(0, 50).map(r => ({
        name: r.userDisplayName || "", upn: r.userPrincipalName || "", level: r.riskLevel || "",
        detail: r.riskDetail || "", updated: r.riskLastUpdatedDateTime || null,
      })),
      securityDefaults: secDefaultsR.data?.isEnabled ?? null,
      conditionalAccess: { total: caPolicies.length, enabled: caEnabled, reportOnly: caReportOnly },
      keyPolicies: {
        legacyAuthBlock: { name: legacyAuthPolicy?.displayName || null,  status: policyStatus(legacyAuthPolicy) },
        mfaAllUsers:     { name: mfaAllUsersPolicy?.displayName || null, status: policyStatus(mfaAllUsersPolicy) },
        adminMfa:        { name: adminMfaPolicy?.displayName || null,    status: policyStatus(adminMfaPolicy) },
        geoBlock:        { name: geoBlockPolicy?.displayName || null,    status: policyStatus(geoBlockPolicy) },
      },
      authMethods,
      compliancePolicies: { total: compPolicies.length, windows: countType(compPolicies,"windows"), android: countType(compPolicies,"android") },
      appProtection:      { total: appProtPolicies.length, windows: countType(appProtPolicies,"windows"), ios: countType(appProtPolicies,"ios"), android: countType(appProtPolicies,"android") },
      users: {
        total: licensedUserCount,
        sharedMailboxes: sharedMailboxCount,
        guests: guestCount,
        notSignedIn90Licensed: notSignedIn90Licensed.length,
        notSignedIn90LicensedList: notSignedIn90Licensed.slice(0, 50),
        notSignedIn90Guest: notSignedIn90Guest.length,
        notSignedIn90GuestList: notSignedIn90Guest.slice(0, 50),
        inactiveSignInDiag: inactiveSignInDiag.slice(0, 100), // Diagnostics panel only: the raw timestamps behind each listed user
        licenceSummary,
        licenceRenewals,
        licenceRenewalsError,
        licenceCycleDiag: { total: licenceRenewals.length, monthly: licenceRenewals.filter(r => r.cycle === "Monthly" && !r.assumed).length, annual: licenceRenewals.filter(r => r.cycle === "Annual/Multi-year").length, unconfirmed: licenceRenewals.filter(r => r.assumed).length, terms: licenceRenewals.map(r => r.name + ": " + (r.termDays === null ? "no start date" : r.termDays + " days")) },
        adminRoles: adminRoleMembers,
        adminRolesPartnerIgnored: partnerAssignmentsIgnored,
        externalSignIns: { total: totalOverseasLogins, uniqueUsers: externalByUser.length, byUser: externalByUser.slice(0, 30), timedOut: !signInSkipped && !!signInsRFinal.error, skipped: signInSkipped, windowDays: signInWindow, periodDays, partial: signInPartial, missing: signInMissing, retentionFrom: signInSkipped ? null : signInRetentionFrom, sharedGateway: sharedGatewaySummary, debug: { overseas: { ...ovStat, topIps: [...ovIps].sort((a, b) => b[1] - a[1]).slice(0, 5), topApps: [...ovApps].sort((a, b) => b[1] - a[1]).slice(0, 5) }, slices: siRes.map(x => ({ range: `${fmtDay(x.startMs)} - ${fmtDay(x.endMs - 1)}`, days: Math.round((x.endMs - x.startMs) / MS_DAY * 10) / 10, ok: x.complete, pages: x.pages, events: x.results.length, ms: x.ms, error: x.error || null, filtered: !!x.filtered, filterError: x.filterError || null, selectError: x.selectError || null, throttled: x.throttled || 0 })) } },
      },
      sharepoint: {
        siteCount: spSiteCount,
        groupCount: spGroupCount,
        commCount: spCommCount,
        channelCount: spChannelCount,
        classicCount: spClassicCount,
        otherCount: spOtherCount,
        // Raw Root Web Template values seen, most common first (top 30) - shown
        // on the review step only, to make the bucketing above verifiable.
        templateBreakdown: [...spTemplates.values()]
          .sort((a, b) => b.count - a.count)
          .slice(0, 30)
          .map(t => ({ template: t.template, kind: t.kind, count: t.count, gb: Math.round(t.gb * 10) / 10 })),
        excludedBlankCount: spExcludedBlank,
        otherSites: otherSitesList, // diagnostics panel only (capped at 500)
        securityGroupCount: secGroupsR.data?.["@odata.count"] ?? null,
        totalUsedGB: spTotalUsedGB,
        allocatedGB: null,
        inactiveSiteCount: inactiveSites.length,
        error: spUsageR.error || null,
      },
      risks,
    };

    // ── Month-on-month commentary ────────────────────────────────────────────
    // Reads/writes a small metrics-only snapshot (see lib/metrics-commentary.js)
    // to Netlify Blobs, scoped to this site -- no separate credentials, see
    // lib/report-archive.js -- so the report can note what changed since last
    // month. Soft-fail throughout: any problem here (an outage, a bad key)
    // leaves report.commentary as null rather than breaking report generation.
    // report.metricsRetained records whether THIS run's snapshot was actually
    // saved, so the report cover can disclose retention truthfully per run
    // (true only if the save succeeded -- never merely "we tried").
    report.metricsRetained = false;
    // Authoritative one-off flag (the wizard's One-off report box). The cover disclaimer is shown only for one-off reports.
    report.oneOff = !shouldRetainMetrics;
    // Wording for the coverage / compliance-policy / baseline blocks, written once so the page, PDF and Word show the same text
    report.assuranceText = assuranceBlocks(report);
    try {
      const { snapshot, buildCommentary } = require("./lib/metrics-commentary");
      const { getLastMetrics, saveMetrics, deleteAllMetrics, prevPeriod } = require("./lib/report-archive");
      if (!shouldRetainMetrics) {
        // One-off engagement: don't save this run, and wipe any history that
        // may already exist for this tenant from an earlier run -- ticking
        // this box means "get rid of everything", not just "don't add more".
        report.commentary = null;
        await deleteAllMetrics(tenantId);
      } else {
        const reportPeriod = (reportTo ? new Date(reportTo) : new Date(now_ms)).toISOString().slice(0, 7); // "YYYY-MM"
        const currentMetrics = snapshot(report);
        const prevMetrics = await getLastMetrics(tenantId, prevPeriod(reportPeriod));
        report.commentary = buildCommentary(currentMetrics, prevMetrics);
        report.metricsRetained = (await saveMetrics(tenantId, reportPeriod, currentMetrics)) === true;
      }
    } catch (e) {
      report.commentary = null;
    }

    return respond(200, report);
  } catch (e) {
    return respond(500, { error: "Internal error: " + e.message });
  }
};
