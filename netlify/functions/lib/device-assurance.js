// What the device figures do and do not cover:
//  - the compliance policies the tenant has set, and a 10-control Integricity baseline scored against them
//  - how many devices signed in to Microsoft 365 that Intune does not manage (from the sign-in log)
//  - whether Conditional Access requires a compliant device
// Pure functions (no network) so they can be tested with sample data.

const PLATFORM_BY_TYPE = [
  [/windows10compliancepolicy$/i, "Windows"],
  [/windows(81|phone81)compliancepolicy$/i, "Windows (older)"],
  [/(android|aosp).*compliancepolicy$/i, "Android"],
  [/ioscompliancepolicy$/i, "iOS / iPadOS"],
  [/macoscompliancepolicy$/i, "macOS"],
];

function platformOf(p) {
  const t = String((p && p["@odata.type"]) || "");
  for (const [re, name] of PLATFORM_BY_TYPE) if (re.test(t)) return name;
  return "Other";
}

// One policy -> what it enforces. Only settings that Graph returns on the policy itself are read;
// newer settings-catalogue policies do not carry them, so `readable` is false for those.
function describePolicy(p, assignmentCount) {
  const platform = platformOf(p);
  const f = { encryption: false, av: false, firewall: false, minOs: false, password: false, health: false, jailbreak: false };
  const labels = [];
  const on = (flag, label) => { f[flag] = true; labels.push(label); };
  if (platform === "Windows") {
    if (p.bitLockerEnabled === true || p.storageRequireEncryption === true) on("encryption", "Disk encryption");
    if (p.antivirusRequired === true || p.rtpEnabled === true || p.defenderEnabled === true) on("av", "Antivirus");
    if (p.activeFirewallRequired === true) on("firewall", "Firewall");
    if (p.osMinimumVersion) on("minOs", "Minimum Windows version");
    if (p.passwordRequired === true) on("password", "Password");
    if (p.secureBootEnabled === true || p.tpmRequired === true || p.codeIntegrityEnabled === true) on("health", "Device health (Secure Boot / TPM)");
  } else if (platform === "iOS / iPadOS") {
    if (p.passcodeRequired === true) on("password", "Passcode");
    if (p.securityBlockJailbrokenDevices === true) on("jailbreak", "Blocks jailbroken devices");
    if (p.osMinimumVersion) on("minOs", "Minimum iOS version");
  } else if (platform === "Android") {
    if (p.passwordRequired === true) on("password", "Password");
    if (p.securityBlockJailbrokenDevices === true) on("jailbreak", "Blocks rooted devices");
    if (p.storageRequireEncryption === true) on("encryption", "Device encryption");
    if (p.osMinimumVersion) on("minOs", "Minimum Android version");
  } else if (platform === "macOS") {
    if (p.storageRequireEncryption === true) on("encryption", "Disk encryption (FileVault)");
    if (p.firewallEnabled === true) on("firewall", "Firewall");
    if (p.passwordRequired === true) on("password", "Password");
    if (p.osMinimumVersion) on("minOs", "Minimum macOS version");
  }
  return {
    name: p.displayName || "Compliance policy",
    platform,
    settings: labels,
    readable: labels.length > 0 || platform === "Windows" || platform === "iOS / iPadOS" || platform === "Android" || platform === "macOS",
    assigned: assignmentCount === null || assignmentCount === undefined ? null : assignmentCount > 0,
    flags: f,
  };
}

// policiesR: compliance policy list. assignR: same list with $expand=assignments (may have failed).
// caPolicies / appProtCount / device counts come from the main report data.
function buildAssurance({ policiesR, assignR, caPolicies, appProtCount, appProtKnown, counts }) {
  const policiesKnown = !policiesR.error || (policiesR.results || []).length > 0;
  const assignKnown = !!assignR && !assignR.error && Array.isArray(assignR.results);
  const assignById = {};
  if (assignKnown) for (const a of assignR.results) assignById[a.id] = Array.isArray(a.assignments) ? a.assignments.length : 0;
  const policies = (policiesR.results || []).map(p => describePolicy(p, assignKnown ? (assignById[p.id] ?? 0) : null));

  const hasWinDevices = (counts.windows || 0) > 0;
  const hasAnyDevices = (counts.total || 0) > 0;
  const win = policies.filter(p => p.platform === "Windows");
  const anyWin = flag => win.some(p => p.flags[flag]);
  const winApplicable = hasWinDevices || win.length > 0;

  const ca = caPolicies || [];
  const needsCompliant = p => (p.grantControls?.builtInControls || []).includes("compliantDevice");
  const caEnforced = ca.some(p => p.state === "enabled" && needsCompliant(p));
  const caReportOnly = !caEnforced && ca.some(p => p.state === "enabledForReportingButNotEnforced" && needsCompliant(p));
  const caStatus = caEnforced ? "enforced" : caReportOnly ? "reportOnly" : "none";

  const mobileNeeded = [];
  if ((counts.ios || 0) > 0) mobileNeeded.push("iOS / iPadOS");
  if ((counts.android || 0) > 0) mobileNeeded.push("Android");
  const mobileOk = mobileNeeded.every(pl => policies.some(p => p.platform === pl && p.flags.jailbreak));

  // status: met | missing | na | unknown
  const pol = ok => (!policiesKnown ? "unknown" : ok ? "met" : "missing");
  const winPol = ok => (!winApplicable ? "na" : pol(ok));
  const items = [
    { label: "A Windows compliance policy is set and assigned", status: winPol(win.some(p => p.assigned !== false)) },
    { label: "Disk encryption (BitLocker) is required", status: winPol(anyWin("encryption")) },
    { label: "Antivirus and real-time protection are required", status: winPol(anyWin("av")) },
    { label: "A firewall is required", status: winPol(anyWin("firewall")) },
    { label: "A minimum Windows version is set", status: winPol(anyWin("minOs")) },
    { label: "A password or PIN is required", status: !hasAnyDevices && policies.length === 0 ? "na" : pol(policies.some(p => p.flags.password)) },
    { label: "Mobile devices (iOS and Android) have compliance policies that block jailbroken or rooted devices", status: mobileNeeded.length === 0 ? "na" : pol(mobileOk) },
    { label: "Device health is required (Secure Boot, TPM or code integrity)", status: winPol(anyWin("health")) },
    { label: "Conditional Access requires a compliant device for Microsoft 365", status: caStatus === "enforced" ? "met" : "missing", note: caStatus === "reportOnly" ? "Report-only: not enforced" : "" },
    { label: "App protection (MAM) policies cover personal and mobile devices", status: appProtKnown === false ? "unknown" : appProtCount > 0 ? "met" : "missing" },
  ];
  const scored = items.filter(i => i.status === "met" || i.status === "missing");
  const met = items.filter(i => i.status === "met").length;
  const unknownN = items.filter(i => i.status === "unknown").length;
  return {
    policiesKnown,
    assignmentsKnown: assignKnown,
    noPolicies: policiesKnown && policies.length === 0,
    policies: policies.map(({ flags, ...rest }) => rest),
    baseline: { items, met, total: scored.length, unknown: unknownN, pct: scored.length ? Math.round(met / scored.length * 100) : null },
    caCompliantDevice: caStatus,
  };
}

// Sign-in log rows (interactive, successful) -> distinct devices and how many are not managed by Intune.
function osBucket(os) {
  const s = String(os || "").toLowerCase();
  if (s.includes("windows")) return "Windows";
  if (s.includes("mac")) return "macOS";
  if (s.includes("ios") || s.includes("iphone") || s.includes("ipad")) return "iOS / iPadOS";
  if (s.includes("android")) return "Android";
  if (s.includes("linux")) return "Linux";
  return "Unknown";
}
function summariseDeviceSignIns(rows) {
  const seen = new Map();
  for (const r of rows || []) {
    const dd = r.deviceDetail || {};
    const key = dd.deviceId ? "id:" + dd.deviceId : "anon:" + String(r.userPrincipalName || "").toLowerCase() + "|" + (dd.operatingSystem || "") + "|" + (dd.browser || "");
    const managed = dd.isManaged === true;
    const prev = seen.get(key);
    // A device that was seen as managed at least once counts as managed
    if (!prev) seen.set(key, { managed, os: osBucket(dd.operatingSystem), registered: !!dd.deviceId });
    else if (managed) prev.managed = true;
  }
  const all = [...seen.values()];
  const unmanaged = all.filter(d => !d.managed);
  const byOs = {};
  for (const d of unmanaged) byOs[d.os] = (byOs[d.os] || 0) + 1;
  return {
    devices: all.length,
    unmanaged: unmanaged.length,
    unmanagedUnregistered: unmanaged.filter(d => !d.registered).length,
    unmanagedByOs: Object.entries(byOs).sort((a, b) => b[1] - a[1]).map(([os, n]) => ({ os, n })),
  };
}

module.exports = { buildAssurance, describePolicy, summariseDeviceSignIns, platformOf };
