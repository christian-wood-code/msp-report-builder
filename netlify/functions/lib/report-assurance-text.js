// Wording for the "what this report covers" part of the Device section. One copy, used by the PDF and Word
// exports. The on-screen report (public/index.html) holds a copy of the same sentences: keep them in step.
// Written in Simplified Technical English (short sentences, one meaning for each word).

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
function shortDate(iso) {
  const t = new Date(iso);
  return isNaN(t) ? "" : `${t.getUTCDate()} ${MONTHS[t.getUTCMonth()]} ${t.getUTCFullYear()}`;
}
const plural = (n, one, many) => `${n} ${n === 1 ? one : many}`;

const RESULT = { met: ["Met", "good"], missing: ["Not met", "bad"], na: ["Not applicable", "neu"], unknown: ["Not confirmed", "neu"] };

function assuranceBlocks(d) {
  const a = d.assurance || null;
  const total = d.total ?? 0;
  const out = {};

  out.scope = `This report covers the ${plural(total, "device", "devices")} that Intune manages. It does not cover devices that Intune does not manage, for example personal (BYOD) and mobile devices that use Microsoft 365. These devices can be unpatched, not encrypted or without antivirus. The health figures in this report do not show their state.`;

  const ds = d.deviceSignIns;
  out.signIns = null;
  if (ds && !ds.error && ds.devices > 0) {
    const where = ds.unmanagedByOs && ds.unmanagedByOs.length ? ` (${ds.unmanagedByOs.map(x => `${x.n} ${x.os}`).join(", ")})` : "";
    const head = `${plural(ds.devices, "device", "devices")} signed in to Microsoft 365 in the 7 days to ${shortDate(ds.to)}.`;
    out.signIns = ds.unmanaged > 0
      ? { tone: "warn", text: `${head} ${ds.unmanaged} of them ${ds.unmanaged === 1 ? "is" : "are"} not managed by Intune${where}.${ds.partial ? " The count comes from part of the sign-in log." : ""}` }
      : { tone: "good", text: `${head} Intune manages all of them.${ds.partial ? " The count comes from part of the sign-in log." : ""}` };
  }

  out.complianceLead = "The compliance figure shows how many devices meet the compliance policies that are set in your own tenant. It does not show how secure the devices are.";
  out.noPolicies = a && a.noPolicies
    ? "Your tenant has no compliance policy. Intune does not check devices against any rules, so the compliance figure has no meaning."
    : null;
  out.policiesTable = a && a.policies && a.policies.length ? {
    headers: ["Compliance policy", "Platform", "What it requires", "Assigned"],
    rows: a.policies.map(p => [
      p.name, p.platform,
      p.settings.length ? p.settings.join(", ") : "No settings shown (newer policy type)",
      p.assigned === null ? "Not known" : p.assigned ? "Yes" : "No",
    ]),
  } : null;

  const ca = a ? a.caCompliantDevice : null;
  out.ca = ca === "enforced" ? { tone: "good", text: "Conditional Access requires a compliant device." }
    : ca === "reportOnly" ? { tone: "warn", text: "A Conditional Access policy asks for a compliant device, but it is in report-only mode. Microsoft does not enforce it." }
    : ca === "none" ? { tone: "warn", text: "No Conditional Access policy requires a compliant device. A device that Intune does not manage can use Microsoft 365 data." }
    : null;

  // Integricity baseline: one-off (new-client) reports only
  out.baseline = null;
  if (d.oneOff && a && a.baseline && a.baseline.total > 0) {
    const b = a.baseline;
    const cc = d.comp || {}, ev = (cc.compliant || 0) + (cc.noncompliant || 0);
    const ownPct = ev > 0 ? Math.round((cc.compliant || 0) / ev * 100) + "%" : "N/A";
    out.baseline = {
      headline: `${a.noPolicies ? "No compliance policy is set in your tenant." : `Compliance shows ${ownPct} against your own policies.`} Against the Integricity baseline, your tenant meets ${b.met} of ${b.total} controls (${b.pct}%).${b.unknown ? ` ${plural(b.unknown, "control", "controls")} could not be confirmed.` : ""}`,
      tone: b.pct >= 80 ? "good" : b.pct >= 50 ? "warn" : "bad",
      headers: ["Baseline control", "Result"],
      rows: b.items.map(i => [i.label + (i.note ? ` (${i.note})` : ""), ...RESULT[i.status]]),   // [label, resultText, tone]
    };
  }
  return out;
}

module.exports = { assuranceBlocks, shortDate, RESULT };
