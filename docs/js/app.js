import { calculateDeadline, daysFromToday, todayISO, formatLong, parseDate } from "./deadlines.js?b=mx7k5am8";
import { callTool, testConnection, MODELS, AIError } from "./claude.js?b=mx7k5am8";
import * as ai from "./claude.js?b=mx7k5am8";
import { DIGEST_TOOL, DIGEST_TOOL_NO_SUMMARIES, digestSystemPrompt, ASSESS_TOOL, assessSystemPrompt, digestForPrompt } from "./prompts.js?b=mx7k5am8";
import { readFileText } from "./extract.js?b=mx7k5am8";
import * as store from "./store.js?b=mx7k5am8";

const FORMS = [
  "NEC4 ECC", "NEC4 ECS (subcontract)", "NEC3 ECC", "NEC3 ECS (subcontract)",
  "JCT Design and Build 2016", "JCT Design and Build 2024", "JCT DBSub 2016", "JCT DBSub 2024",
  "JCT Standard Building Contract 2016", "JCT Standard Building Contract 2024", "JCT SBCSub 2016", "JCT SBCSub 2024",
  "FIDIC Red Book 2017", "FIDIC Yellow Book 2017", "FIDIC Silver Book 2017", "Bespoke / other",
];
const SIDES = ["Employer / Client", "Contractor", "Subcontractor", "Sub-subcontractor", "Consultant"];
const ROLES = { head: "Head contract", main: "Main contract (we are a subcontractor)", sub: "Subcontract" };

const state = {
  view: "assess",
  inOutlook: false,
  item: null,
  itemError: null,
  busy: null,
  error: null,
  notice: null,
  result: null,
  selectedContractId: null,
  addingContract: false,
  settingsDraft: null,
  newProject: false,
  copyText: null,
};

const $app = () => document.getElementById("app");

function esc(s) {
  return String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

// ---------- Outlook item ----------

function localISO(date) {
  const d = new Date(date);
  if (Number.isNaN(d.getTime())) return todayISO();
  const p = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}

function readBody(item) {
  return new Promise((resolve) => {
    try {
      item.body.getAsync(window.Office.CoercionType.Text, (r) => resolve(r.status === "succeeded" ? r.value : ""));
    } catch { resolve(""); }
  });
}

async function loadItem() {
  state.result = null;
  state.error = null;
  state.notice = null;
  state.copyText = null;
  const item = state.inOutlook ? window.Office.context.mailbox.item : demoItem();
  if (!item) { state.item = null; render(); return; }
  try {
    const body = state.inOutlook ? await readBody(item) : item.bodyText;
    const fmt = (a) => (a ? `${a.displayName || ""}${a.emailAddress ? ` <${a.emailAddress}>` : ""}`.trim() : "");
    state.item = {
      key: item.itemId || item.internetMessageId || `${item.subject}|${item.dateTimeCreated}`,
      subject: item.subject || "(no subject)",
      from: fmt(item.from),
      to: (item.to || []).map(fmt),
      cc: (item.cc || []).map(fmt),
      received: localISO(item.dateTimeCreated),
      receivedFull: new Date(item.dateTimeCreated).toLocaleString("en-GB"),
      attachments: (item.attachments || []).map((a) => a.name),
      body: (body || "").slice(0, 60000),
      raw: item,
    };
    const cached = store.getCachedAssessment(state.item.key);
    if (cached) state.result = cached;
    render();
    const s = store.getSettings();
    const project = store.getActiveProject();
    if (!cached && s.autoAssess && s.apiKey && project && approvedContracts(project).length) await assess();
  } catch (e) {
    state.itemError = e.message;
    render();
  }
}

function demoItem() {
  return {
    itemId: "demo-1",
    subject: "Notice of delay — Level 2 access",
    from: { displayName: "Sample Subcontractor", emailAddress: "contracts@example.com" },
    to: [{ displayName: "You", emailAddress: "you@example.com" }],
    dateTimeCreated: new Date().toISOString(),
    attachments: [],
    bodyText: "This is preview mode. Open the add-in inside Outlook to assess real emails.",
  };
}

// ---------- Helpers ----------

function approvedContracts(project) {
  return (project?.contracts || []).filter((c) => c.digest && c.approvedAt);
}

function contractById(project, id) {
  return (project?.contracts || []).find((c) => c.id === id) || null;
}

function mechanism(project, contractId, mechId) {
  const c = contractById(project, contractId);
  return c?.digest?.mechanisms?.find((m) => m.id === mechId) || null;
}

function badge(days, status) {
  if (status === "asap") return `<span class="badge red">As soon as possible</span>`;
  if (status !== "date" || days == null) return `<span class="badge grey">No fixed date</span>`;
  if (days < 0) return `<span class="badge grey">Passed ${-days} day${days === -1 ? "" : "s"} ago</span>`;
  if (days === 0) return `<span class="badge red">Today</span>`;
  const cls = days <= 3 ? "red" : days <= 10 ? "amber" : "green";
  return `<span class="badge ${cls}">${days} day${days === 1 ? "" : "s"} left</span>`;
}

function cap(s) { s = String(s || ""); return s.charAt(0).toUpperCase() + s.slice(1); }
function longDate(iso) { const t = parseDate(iso); return t == null ? iso : formatLong(t); }

function ratingClass(r) {
  return { sound: "green", arguable: "amber", weak: "red" }[r] || "grey";
}

function deadlineFor(effect, project) {
  const m = mechanism(project, effect.contractId, effect.mechanismId);
  if (!m) return { status: "error", steps: ["This step is not in the approved digest, so no deadline can be calculated."] };
  const trigger = effect.triggerOverride || effect.triggerDate;
  return calculateDeadline({ triggerDate: trigger, period: m.period, holidays: store.getSettings().holidays });
}

function setBusy(msg) { state.busy = msg; state.error = null; state.notice = null; render(); }
function done() { state.busy = null; render(); }
function fail(e) {
  state.busy = null;
  state.error = e instanceof AIError ? e.message : (e?.message || String(e));
  render();
}

// ---------- AI actions ----------

async function assess() {
  const s = store.getSettings();
  const project = store.getActiveProject();
  if (!state.item) return;
  if (!s.apiKey) return fail(new Error("Add your AI key in Settings first."));
  if (!project || !approvedContracts(project).length) return fail(new Error("Set up a project and approve at least one contract digest first."));
  setBusy("Assessing this email against your contracts…");
  try {
    const email = {
      subject: state.item.subject, from: state.item.from, to: state.item.to, cc: state.item.cc,
      receivedDate: state.item.received, receivedAt: state.item.receivedFull, attachments: state.item.attachments, body: state.item.body,
    };
    const userContent = `PROJECT: ${project.name}\n\nAPPROVED CONTRACT DIGESTS (JSON):\n${JSON.stringify(digestForPrompt(project))}\n\nEMAIL TO ASSESS (JSON):\n${JSON.stringify(email)}`;
    const out = await callTool({
      apiKey: s.apiKey, model: s.model, tool: ASSESS_TOOL, maxTokens: 6000,
      system: assessSystemPrompt({ today: todayISO(), userName: s.userName }),
      userContent,
    });
    out.clockEffects = (out.clockEffects || []).filter((e) => e && e.contractId);
    const versions = Object.fromEntries(approvedContracts(project).map((c) => [c.id, { v: c.digestVersion, by: c.approvedBy, at: c.approvedAt }]));
    const answered = ai.lastAnswer?.model || s.model;
    state.result = { ...out, at: new Date().toISOString(), projectId: project.id, digestVersions: versions, model: answered + (ai.lastAnswer?.fallbackFrom ? ` (fallback from ${ai.lastAnswer.fallbackFrom})` : "") };
    store.cacheAssessment(state.item.key, state.result);
    done();
  } catch (e) { fail(e); }
}

async function readContract(form) {
  const s = store.getSettings();
  const project = store.getActiveProject();
  if (!s.apiKey) return fail(new Error("Add your AI key in Settings first."));
  const files = Array.from(form.files.files || []);
  const pasted = form.pasted.value.trim();
  if (!files.length && !pasted) return fail(new Error("Choose the contract files, or paste the contract text."));
  const contract = {
    id: store.uid("c"),
    name: form.name.value.trim() || "Untitled contract",
    role: form.role.value,
    parentId: form.parentId?.value || null,
    form: form.form.value,
    ourSide: form.ourSide.value,
    otherParty: form.otherParty.value.trim(),
    sourceFiles: files.map((f) => f.name),
    digest: null, digestVersion: 0, approvedAt: null, approvedBy: null,
  };
  try {
    setBusy(`Reading ${files.length ? files.length + " file" + (files.length > 1 ? "s" : "") : "the pasted text"}…`);
    const parts = [];
    for (const f of files) parts.push(`=== DOCUMENT: ${f.name} ===\n${await readFileText(f)}`);
    if (pasted) parts.push(`=== PASTED TEXT ===\n${pasted}`);
    const text = parts.join("\n\n");
    if (text.length > 900000) throw new Error("These documents are too long to read in one go. Leave out appendices that have no contract terms (drawings, specifications) and try again.");
    setBusy("The AI is reading the contract and building its digest. A long contract can take two or three minutes…");
    const ask = (tool) => callTool({
      apiKey: s.apiKey, model: s.model, tool, maxTokens: 32000,
      system: digestSystemPrompt({ ourSide: contract.ourSide, otherParty: contract.otherParty, role: ROLES[contract.role], today: todayISO() }),
      userContent: `Contract name: ${contract.name}\nForm stated by the user: ${contract.form}\n\nCONTRACT DOCUMENTS:\n${text}`,
    });
    let digest;
    try { digest = await ask(DIGEST_TOOL); }
    catch (e) {
      if (!(e instanceof AIError) || !e.declined) throw e;
      setBusy("The AI declined the first attempt. Trying again without clause summaries…");
      digest = await ask(DIGEST_TOOL_NO_SUMMARIES);
    }
    const seen = new Set();
    digest.mechanisms = (digest.mechanisms || []).map((m, i) => {
      let id = String(m.id || `m${i + 1}`).toLowerCase().replace(/[^a-z0-9-]+/g, "-");
      while (seen.has(id)) id += "-x";
      seen.add(id);
      return { ...m, id, period: m.period || { type: "none" } };
    });
    contract.digest = digest;
    contract.readAt = new Date().toISOString();
    contract.readBy = (ai.lastAnswer?.model || s.model) + (ai.lastAnswer?.fallbackFrom ? ` (fallback from ${ai.lastAnswer.fallbackFrom})` : "");
    project.contracts.push(contract);
    store.upsertProject(project);
    state.addingContract = false;
    state.selectedContractId = contract.id;
    state.notice = "Digest ready. Check every item below, correct anything wrong, then approve it.";
    done();
  } catch (e) { fail(e); }
}

// ---------- Outlook actions ----------

function addToCalendar(effectIndex) {
  const project = store.getActiveProject();
  const eff = state.result.clockEffects[effectIndex];
  const m = mechanism(project, eff.contractId, eff.mechanismId);
  const c = contractById(project, eff.contractId);
  const dl = deadlineFor(eff, project);
  if (dl.status !== "date") return fail(new Error("There is no fixed date to put in the calendar for this step."));
  const s = store.getSettings();
  const [y, mo, d] = dl.date.split("-").map(Number);
  const start = new Date(y, mo - 1, d, 9, 0);
  const end = new Date(y, mo - 1, d, 9, 30);
  const body = [
    `${m.name} (${m.clauseRef}) — ${c?.name || ""}`,
    `Email: ${state.item.subject} (received ${state.item.receivedFull})`,
    "", "How the deadline was calculated:", ...dl.steps,
    "", m.timeBar ? "TIME BAR: entitlement may be lost if this is missed." : `If missed: ${m.consequence}`,
    "", "Set by Project Control Hub. Check the working before relying on it.",
  ].join("\n");
  const attendees = [s.deputyEmail].filter(Boolean);
  try {
    window.Office.context.mailbox.displayNewAppointmentForm({
      requiredAttendees: attendees, start, end,
      subject: `DEADLINE: ${m.name} (${m.clauseRef}) — ${c?.name || ""}`, location: "", body,
    });
    state.notice = "A calendar entry has opened. Set the reminder (for example 2 days), then save it.";
    render();
  } catch (e) { fail(new Error("Outlook could not open a calendar entry here.")); }
}

function openReply() {
  const text = document.getElementById("draftReply")?.value || state.result?.draftReply || "";
  const html = text.split(/\n{2,}/).map((p) => `<p>${esc(p).replace(/\n/g, "<br>")}</p>`).join("");
  try { state.item.raw.displayReplyForm(html); }
  catch { fail(new Error("Outlook could not open a reply here. Copy the draft instead.")); }
}

async function tagInOutlook() {
  const r = state.result;
  if (!r) return;
  const supported = window.Office?.context?.requirements?.isSetSupported?.("Mailbox", "1.8");
  if (!supported) return fail(new Error("This version of Outlook does not let add-ins set categories."));
  const project = store.getActiveProject();
  const names = [`PCH · ${r.category}`];
  const clock = (r.clockEffects || []).find((e) => e.effect === "starts");
  if (clock) {
    const m = mechanism(project, clock.contractId, clock.mechanismId);
    names.push(`PCH · Clock running`);
    if (m) names.push(`PCH · ${m.clauseRef}`.slice(0, 255));
  }
  const mb = window.Office.context.mailbox;
  const call = (fn, arg) => new Promise((res) => fn(arg, (x) => res(x)));
  try {
    const master = await new Promise((res) => mb.masterCategories.getAsync((x) => res(x.status === "succeeded" ? x.value : [])));
    const missing = names.filter((n) => !master.some((m) => m.displayName === n));
    if (missing.length) {
      await call(mb.masterCategories.addAsync.bind(mb.masterCategories), missing.map((n, i) => ({
        displayName: n, color: n.includes("Clock") ? window.Office.MailboxEnums.CategoryColor.Preset0 : window.Office.MailboxEnums.CategoryColor.Preset7,
      })));
    }
    const out = await call(state.item.raw.categories.addAsync.bind(state.item.raw.categories), names);
    if (out.status !== "succeeded") throw new Error(out.error?.message || "Outlook refused the change.");
    state.notice = `Tagged in Outlook: ${names.join(", ")}.`;
    render();
  } catch (e) { fail(new Error(`Could not tag this email: ${e.message}`)); }
}

function saveToRegister(effectIndex) {
  const project = store.getActiveProject();
  const eff = state.result.clockEffects[effectIndex];
  const m = mechanism(project, eff.contractId, eff.mechanismId);
  const c = contractById(project, eff.contractId);
  const dl = deadlineFor(eff, project);
  store.addToRegister({
    key: `${state.item.key}|${eff.contractId}|${eff.mechanismId}`,
    projectId: project.id,
    contract: c?.name || "",
    mechanism: m?.name || eff.mechanismId,
    clauseRef: m?.clauseRef || "",
    whoMustAct: eff.whoMustAct,
    effect: eff.effect,
    timeBar: !!m?.timeBar,
    trigger: eff.triggerOverride || eff.triggerDate,
    deadline: dl.status === "date" ? dl.date : (dl.status === "asap" ? "ASAP" : ""),
    emailSubject: state.item.subject,
    emailFrom: state.item.from,
    emailReceived: state.item.receivedFull,
    savedAt: new Date().toISOString(),
    savedBy: store.getSettings().userName || "",
  });
  state.notice = "Saved to the register.";
  render();
}

// ---------- Rendering ----------

function render() {
  const s = store.getSettings();
  const project = store.getActiveProject();
  const tabs = [["assess", "This email"], ["register", "Register"], ["contracts", "Contracts"], ["settings", "Settings"]];
  const needsSetup = !s.apiKey ? "settings" : (!project || !approvedContracts(project).length) ? "contracts" : null;
  $app().innerHTML = `
    <header class="top">
      <div class="brand">Project Control Hub</div>
      <div class="project">${project ? esc(project.name) : "No project yet"}</div>
    </header>
    <nav class="tabs" role="tablist">
      ${tabs.map(([id, label]) => `<button role="tab" aria-selected="${state.view === id}" data-action="view" data-view="${id}" class="${state.view === id ? "on" : ""}">${label}${needsSetup === id ? ' <span class="dot" aria-label="needs set-up"></span>' : ""}</button>`).join("")}
    </nav>
    ${!state.inOutlook ? `<div class="msg info">Preview mode: not running inside Outlook.</div>` : ""}
    ${state.busy ? `<div class="msg busy"><span class="spinner" aria-hidden="true"></span>${esc(state.busy)}</div>` : ""}
    ${state.error ? `<div class="msg error" role="alert">${esc(state.error)}</div>` : ""}
    ${state.notice ? `<div class="msg ok">${esc(state.notice)}</div>` : ""}
    <main>${{ assess: renderAssess, register: renderRegister, contracts: renderContracts, settings: renderSettings }[state.view](s, project)}</main>`;
}

function renderAssess(s, project) {
  if (!state.item) return `<p class="muted">Select an email to assess it.</p>`;
  const it = state.item;
  let html = `
    <section class="card email">
      <div class="subject">${esc(it.subject)}</div>
      <div class="meta">From ${esc(it.from)}<br>Received ${esc(it.receivedFull)}${it.attachments.length ? `<br>Attachments: ${esc(it.attachments.join(", "))}` : ""}</div>
    </section>`;
  if (!s.apiKey) return html + `<p>Start in <a href="#" data-action="view" data-view="settings">Settings</a>: add your AI key and your name.</p>`;
  if (!project || !approvedContracts(project).length) return html + `<p>Next, go to <a href="#" data-action="view" data-view="contracts">Contracts</a> to set up the project and approve at least one contract digest.</p>`;
  const r = state.result;
  if (!r) return html + `<button class="primary block" data-action="assess" ${state.busy ? "disabled" : ""}>Assess this email</button>`;

  const c = contractById(project, r.contractId);
  const effects = (r.clockEffects || []).map((e, i) => ({ ...e, i }));
  const clocks = effects.filter((e) => e.effect !== "informs");
  const informs = effects.filter((e) => e.effect === "informs");
  html += `
    <section class="card">
      <div class="row"><span class="chip">${esc(cap(r.category))}</span><span class="muted small">confidence: ${esc(r.confidence)}</span></div>
      <div class="contract">${c ? esc(c.name) : "Not linked to a contract in this project"}</div>
      <p>${esc(r.summary)}</p>
    </section>`;

  html += `<h2>Clocks</h2>`;
  if (!clocks.length) html += `<p class="muted">No contractual clock is started or answered by this email.</p>`;
  for (const e of clocks) {
    const m = mechanism(project, e.contractId, e.mechanismId);
    const ec = contractById(project, e.contractId);
    const dl = deadlineFor(e, project);
    const days = dl.status === "date" ? daysFromToday(dl.date, todayISO()) : null;
    const effectWords = { starts: "Starts a clock", satisfies: "Answers a clock", misses: "Late or defective" }[e.effect] || e.effect;
    html += `
      <section class="card clock ${m?.timeBar ? "timebar" : ""}">
        <div class="row between"><strong>${esc(m?.name || e.mechanismId)}</strong>${e.effect === "misses" ? `<span class="badge amber">Given late or defective</span>` : e.effect === "satisfies" ? `<span class="badge green">Step taken</span>` : badge(days, dl.status)}</div>
        <div class="muted small">${esc(ec?.name || "")} · ${esc(m?.clauseRef || "")} · ${effectWords} · ${e.whoMustAct === "us" ? "<b>you</b> must act" : "the other side must act"}</div>
        ${dl.status === "date" && e.effect === "starts" ? `<div class="deadline">${esc(dl.long)}</div>` : dl.status === "date" ? `<div class="small">Time allowed ran to ${esc(dl.long)}.</div>` : ""}
        ${m?.timeBar ? `<div class="warn">Time bar: entitlement may be lost if missed.</div>` : m ? `<div class="small">If missed: ${esc(m.consequence)}</div>` : ""}
        <label class="small">Clock starts (${esc(e.triggerBasis)})
          <input type="date" value="${esc(e.triggerOverride || e.triggerDate)}" data-action="trigger" data-i="${e.i}">
        </label>
        ${e.triggerOverride ? `<div class="small muted">Changed by you from ${esc(e.triggerDate)}.</div>` : ""}
        <details><summary>Show working</summary><ol class="steps">${dl.steps.map((x) => `<li>${esc(x)}</li>`).join("")}</ol></details>
        ${e.note ? `<p class="small">${esc(e.note)}</p>` : ""}
        <div class="row gap">
          ${state.inOutlook && dl.status === "date" ? `<button data-action="calendar" data-i="${e.i}">Add to calendar</button>` : ""}
          <button data-action="register" data-i="${e.i}">Save to register</button>
        </div>
      </section>`;
  }
  if (informs.length) {
    html += `<p class="small muted">Also relevant as evidence to: ${informs.map((e) => esc(mechanism(project, e.contractId, e.mechanismId)?.name || e.mechanismId)).join("; ")}.</p>`;
  }

  const mv = r.merits || {};
  const dv = r.digestVersions?.[r.contractId];
  html += `
    <h2>Outline merits</h2>
    <section class="card">
      <div class="row between"><strong>Validity</strong><span class="badge ${ratingClass(mv.validity?.rating)}">${esc(cap(mv.validity?.rating))}</span></div>
      <ul>${(mv.validity?.points || []).map((p) => `<li>${esc(p)}</li>`).join("")}</ul>
      <div class="row between"><strong>Entitlement</strong><span class="badge ${ratingClass(mv.entitlement?.rating)}">${esc(cap(mv.entitlement?.rating))}</span></div>
      <ul>${(mv.entitlement?.points || []).map((p) => `<li>${esc(p)}</li>`).join("")}</ul>
      ${(mv.gaps || []).length ? `<strong>Gaps to fill</strong><ul>${mv.gaps.map((p) => `<li>${esc(p)}</li>`).join("")}</ul>` : ""}
      <p class="small muted">Ratings describe the strength of the position taken in the email. Outline view for professional review, not legal advice.${dv ? ` Based on digest v${dv.v}, approved by ${esc(dv.by)} on ${esc(longDate(dv.at))}.` : ""}</p>
    </section>`;

  if ((r.chain || []).length) {
    html += `<h2>Other contracts affected</h2><section class="card"><ul>${r.chain.map((x) => `<li><b>${esc(contractById(project, x.contractId)?.name || x.contractId)}:</b> ${esc(x.note)}</li>`).join("")}</ul></section>`;
  }
  html += `
    <h2>Next step</h2>
    <section class="card"><p>${esc(r.recommendedAction)}</p>
      ${r.draftReply ? `<label class="small">Draft reply (edit before use)<textarea id="draftReply" rows="9">${esc(r.draftReply)}</textarea></label>
      <div class="row gap">${state.inOutlook ? `<button class="primary" data-action="reply">Open as reply</button>` : ""}<button data-action="copy">Copy</button></div>` : ""}
    </section>
    <div class="row gap footer-actions">
      ${state.inOutlook ? `<button data-action="tag">Tag in Outlook</button>` : ""}
      <button data-action="reassess" ${state.busy ? "disabled" : ""}>Assess again</button>
    </div>
    <p class="small muted">Assessed ${esc(new Date(r.at).toLocaleString("en-GB"))} with ${esc(r.model || "")}.</p>`;
  return html;
}

function renderRegister(s, project) {
  const all = store.getRegister().filter((e) => !project || e.projectId === project.id);
  const today = todayISO();
  const sorted = all.sort((a, b) => (a.deadline || "9999").localeCompare(b.deadline || "9999"));
  let html = `<p class="small muted">Deadlines you saved from emails in this project, earliest first. Kept on this computer.</p>`;
  if (!sorted.length) return html + `<p class="muted">Nothing saved yet. Use "Save to register" on a clock.</p>`;
  for (const e of sorted) {
    const days = parseDate(e.deadline) != null ? daysFromToday(e.deadline, today) : null;
    html += `
      <section class="card">
        <div class="row between"><strong>${esc(e.mechanism)}</strong>${e.deadline === "ASAP" ? badge(null, "asap") : badge(days, days == null ? "none" : "date")}</div>
        <div class="small">${esc(e.contract)} · ${esc(e.clauseRef)} · ${e.whoMustAct === "us" ? "you act" : "they act"}${e.timeBar ? " · <b>time bar</b>" : ""}</div>
        ${parseDate(e.deadline) != null ? `<div class="deadline">${esc(formatLong(parseDate(e.deadline)))}</div>` : ""}
        <div class="small muted">${esc(e.emailSubject)} — ${esc(e.emailFrom)}</div>
        <button class="link" data-action="unregister" data-key="${esc(e.key)}">Remove</button>
      </section>`;
  }
  html += `<button class="block" data-action="copyRegister">Copy register for Excel</button>`;
  if (state.copyText) html += `<label class="small">If copying did not work, select this text and copy it:<textarea rows="6" readonly>${esc(state.copyText)}</textarea></label>`;
  return html;
}

function renderContracts(s, project) {
  const projects = store.getProjects();
  let html = `
    <section class="card">
      <label class="small">Project
        <select data-action="pickProject">
          ${projects.map((p) => `<option value="${esc(p.id)}" ${project?.id === p.id ? "selected" : ""}>${esc(p.name)}</option>`).join("")}
          <option value="__new">+ New project…</option>
        </select>
      </label>
      <div class="row gap">
        ${project ? `<button data-action="exportProject">Share project file</button>` : ""}
        <label class="button">Open project file<input type="file" accept=".json,application/json" data-action="importProject" hidden></label>
        ${project ? `<button class="link danger" data-action="deleteProject">Delete project</button>` : ""}
      </div>
      ${state.copyText && state.view === "contracts" ? `<label class="small">If the download did not start, copy this text into a file ending .json:<textarea rows="5" readonly>${esc(state.copyText)}</textarea></label>` : ""}
    </section>`;
  if (state.newProject || !project) {
    html += `
    <form class="card" id="newProjectForm">
      <label>New project name<input name="pname" required placeholder="e.g. Riverside Health Centre"></label>
      <p class="small muted">A project holds the head contract and its subcontracts.</p>
      <div class="row gap"><button type="submit" class="primary">Create project</button>${project ? `<button type="button" data-action="cancelNewProject">Cancel</button>` : ""}</div>
    </form>`;
    if (!project) return html;
  }

  const contracts = project.contracts;
  const roots = contracts.filter((c) => !c.parentId);
  const kids = (id) => contracts.filter((c) => c.parentId === id);
  const item = (c, depth) => `
    <li style="margin-left:${depth * 14}px">
      <button class="contract-item ${state.selectedContractId === c.id ? "sel" : ""}" data-action="selectContract" data-id="${esc(c.id)}">
        <span>${esc(c.name)}</span>
        <span class="small muted">${esc(c.form)} · we are ${esc(c.ourSide)}</span>
        <span class="small ${c.approvedAt ? "ok-text" : "warn-text"}">${c.approvedAt ? `Digest v${c.digestVersion} approved` : "Digest needs checking and approval"}</span>
      </button>
    </li>${kids(c.id).map((k) => item(k, depth + 1)).join("")}`;
  html += `<h2>Contracts</h2>${contracts.length ? `<ul class="tree">${roots.map((c) => item(c, 0)).join("")}</ul>` : `<p class="muted">No contracts yet.</p>`}`;

  if (state.addingContract) html += renderAddContract(project);
  else html += `<button class="primary block" data-action="addContract" ${state.busy ? "disabled" : ""}>+ Add a contract</button>`;

  const sel = contractById(project, state.selectedContractId);
  if (sel && !state.addingContract) html += renderDigest(sel, s);
  return html;
}

function renderAddContract(project) {
  return `
    <form class="card" id="addContractForm">
      <h3>Add a contract</h3>
      <label>Name<input name="name" required placeholder="e.g. Head contract with Client"></label>
      <label>Place in the project<select name="role">${Object.entries(ROLES).map(([k, v]) => `<option value="${k}">${v}</option>`).join("")}</select></label>
      ${project.contracts.length ? `<label>Sits under<select name="parentId"><option value="">(top of the tree)</option>${project.contracts.map((c) => `<option value="${esc(c.id)}">${esc(c.name)}</option>`).join("")}</select></label>` : ""}
      <label>Form<select name="form">${FORMS.map((f) => `<option>${esc(f)}</option>`).join("")}</select></label>
      <label>Our side<select name="ourSide">${SIDES.map((f) => `<option>${esc(f)}</option>`).join("")}</select></label>
      <label>Other party<input name="otherParty" placeholder="Company name"></label>
      <label>Contract documents (PDF, Word or text)<input type="file" name="files" multiple accept=".pdf,.docx,.txt,.md"></label>
      <p class="small muted">Include the signed agreement, schedule of amendments or Z clauses, and Contract Data or Particulars. The standard conditions help if you hold a licensed copy.</p>
      <label>Or paste text<textarea name="pasted" rows="4"></textarea></label>
      <div class="row gap"><button type="submit" class="primary" ${state.busy ? "disabled" : ""}>Read contract</button><button type="button" data-action="cancelAdd">Cancel</button></div>
    </form>`;
}

function periodEditor(m, i) {
  const p = m.period || { type: "none" };
  const opt = (vals, cur) => vals.map(([v, l]) => `<option value="${v}" ${cur === v ? "selected" : ""}>${l}</option>`).join("");
  return `
    <div class="period">
      <select data-action="mech" data-i="${i}" data-field="period.type" aria-label="Period type">${opt([["fixed", "Fixed period"], ["asap", "As soon as possible"], ["none", "No period"]], p.type)}</select>
      ${p.type === "fixed" ? `
        <input type="number" min="0" step="1" value="${esc(p.value ?? "")}" data-action="mech" data-i="${i}" data-field="period.value" aria-label="Length" class="num">
        <select data-action="mech" data-i="${i}" data-field="period.unit" aria-label="Unit">${opt([["days", "days"], ["weeks", "weeks"], ["months", "months"]], p.unit || "days")}</select>
        ${(p.unit || "days") === "days" ? `<select data-action="mech" data-i="${i}" data-field="period.dayCount" aria-label="Day counting">${opt([["calendar", "calendar days"], ["excluding_bank_holidays", "excl. bank holidays"], ["working", "working days"]], p.dayCount || "calendar")}</select>` : ""}
        <select data-action="mech" data-i="${i}" data-field="period.direction" aria-label="Direction">${opt([["after", "after trigger"], ["before", "before date"]], p.direction || "after")}</select>` : ""}
    </div>`;
}

function renderDigest(c, s) {
  const d = c.digest;
  if (!d) return "";
  return `
    <section class="card digest">
      <h3>${esc(c.name)}</h3>
      <div class="small muted">${esc(d.form)} · read ${esc((c.readAt || "").slice(0, 10))} from ${esc((c.sourceFiles || []).join(", ") || "pasted text")}${c.readBy ? ` by ${esc(c.readBy)}` : ""}</div>
      ${c.approvedAt ? `<div class="msg ok">Approved v${c.digestVersion} by ${esc(c.approvedBy)} on ${esc(longDate(c.approvedAt))}. Any change needs approving again.</div>` : `<div class="msg warn">Not yet approved. It will not be used until you approve it.</div>`}
      ${(d.warnings || []).length ? `<strong>Check these</strong><ul class="warnlist">${d.warnings.map((w) => `<li>${esc(w)}</li>`).join("")}</ul>` : ""}
      <strong>Parties</strong><ul>${(d.parties || []).map((p) => `<li>${esc(p.role)}: ${esc(p.name)}</li>`).join("")}</ul>
      <strong>Notices</strong><p class="small">${esc(d.communications?.summary)} ${d.communications?.clauseRef ? `(${esc(d.communications.clauseRef)})` : ""}</p>
      ${(d.communications?.addresses || []).length ? `<ul class="small">${d.communications.addresses.map((a) => `<li>${esc(a.party)}: ${esc(a.address)}</li>`).join("")}</ul>` : ""}
      <strong>Payment</strong><p class="small">${esc(d.payment?.summary)}${d.payment?.schemeApplies ? " <b>The Scheme applies in part.</b>" : ""}</p>
      ${(d.amendments || []).length ? `<strong>Amendments</strong><ul class="small">${d.amendments.map((a) => `<li>${esc(a.clauseRef)}: ${esc(a.summary)}</li>`).join("")}</ul>` : ""}
      <strong>Time limits (${(d.mechanisms || []).length})</strong>
      ${(d.mechanisms || []).map((m, i) => `
        <div class="mech ${m.timeBar ? "timebar" : ""}">
          <div class="row between"><b>${esc(m.name)}</b><span class="small">${esc(m.clauseRef)}${m.amended ? " · amended" : ""}</span></div>
          <div class="small">${esc(m.trigger)}${m.runsFrom ? ` — runs from ${esc(m.runsFrom)}` : ""}</div>
          ${periodEditor(m, i)}
          <div class="row gap small">
            <label>Who acts <select data-action="mech" data-i="${i}" data-field="actor">${[["us", "us"], ["them", "them"], ["either", "either"]].map(([v, l]) => `<option value="${v}" ${m.actor === v ? "selected" : ""}>${l}</option>`).join("")}</select></label>
            <label><input type="checkbox" data-action="mech" data-i="${i}" data-field="timeBar" ${m.timeBar ? "checked" : ""}> time bar</label>
          </div>
          <div class="small">If missed: ${esc(m.consequence)}</div>
          ${m.amendmentNote ? `<div class="small"><i>${esc(m.amendmentNote)}</i></div>` : ""}
          ${(m.clauseSummary || m.clauseText) ? `<div class="small"><i>Clause in short:</i> ${esc(m.clauseSummary || m.clauseText)}</div>` : ""}
          <button class="link danger small" data-action="removeMech" data-i="${i}">Remove this item</button>
        </div>`).join("")}
      <div class="row gap">
        <button class="primary" data-action="approve" ${c.approvedAt ? "disabled" : ""}>Approve digest${s.userName ? ` as ${esc(s.userName)}` : ""}</button>
        <button class="link danger" data-action="removeContract">Remove contract</button>
      </div>
    </section>`;
}

function renderSettings(s) {
  const d = state.settingsDraft || s;
  return `
    <form class="card" id="settingsForm">
      <label>Your name (recorded when you approve a digest)<input name="userName" value="${esc(d.userName)}"></label>
      <label>AI key<input name="apiKey" type="password" value="${esc(d.apiKey)}" autocomplete="off" placeholder="sk-ant-…"></label>
      <p class="small muted">Your firm's own Anthropic API key. It is stored in your Outlook mailbox settings and sent only to the AI service.</p>
      <label>AI model<select name="model">${MODELS.map((m) => `<option value="${m.id}" ${d.model === m.id ? "selected" : ""}>${m.label}</option>`).join("")}</select></label>
      <label>Deputy's email (added to calendar entries)<input name="deputyEmail" type="email" value="${esc(d.deputyEmail)}"></label>
      <label class="check"><input type="checkbox" name="autoAssess" ${d.autoAssess ? "checked" : ""}> Assess each email automatically when I open it</label>
      <label>Bank holidays (one date per line, YYYY-MM-DD)<textarea name="holidays" rows="6">${esc((d.holidays || []).join("\n"))}</textarea></label>
      <div class="row gap"><button type="submit" class="primary">Save</button><button type="button" data-action="testKey">Test AI key</button></div>
    </form>
    <section class="card">
      <strong>Data on this computer</strong>
      <p class="small">Projects, digests, the register and cached assessments are stored on this computer only. Use "Share project file" on the Contracts tab to give a project to a colleague.</p>
      <button class="link danger" data-action="clearAll">Delete all add-in data on this computer</button>
    </section>
    <p class="small muted">Project Control Hub test version 0.1 (release ${esc(window.PCH_BUILD || "dev")}). Outline views are for professional review and are not legal advice. Deadlines are calculated without AI from the approved digest; check the working before relying on them.</p>`;
}

// ---------- Events ----------

function download(name, text) {
  try {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([text], { type: "application/json" }));
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
  } catch { /* text box fallback shown */ }
}

async function copy(text) {
  try { await navigator.clipboard.writeText(text); return true; } catch { return false; }
}

function updateProjectContract(fn) {
  const project = store.getActiveProject();
  const c = contractById(project, state.selectedContractId);
  if (!c) return;
  fn(c, project);
  store.upsertProject(project);
}

function onClick(ev) {
  const el = ev.target.closest("[data-action]");
  if (!el || el.tagName === "SELECT" || el.tagName === "INPUT") return;
  const a = el.dataset.action;
  if (el.tagName === "A") ev.preventDefault();
  state.error = null;
  if (a === "view") { state.settingsDraft = null; state.view = el.dataset.view; state.notice = null; state.copyText = null; return render(); }
  if (a === "assess" || a === "reassess") {
    if (a === "reassess") { store.clearCachedAssessment(state.item.key); state.result = null; }
    return assess();
  }
  if (a === "calendar") return addToCalendar(Number(el.dataset.i));
  if (a === "register") return saveToRegister(Number(el.dataset.i));
  if (a === "reply") return openReply();
  if (a === "tag") return tagInOutlook();
  if (a === "copy") {
    const t = document.getElementById("draftReply")?.value || "";
    return copy(t).then((ok) => { state.notice = ok ? "Draft copied." : "Select the draft text and copy it."; render(); });
  }
  if (a === "unregister") { store.saveRegister(store.getRegister().filter((e) => e.key !== el.dataset.key)); return render(); }
  if (a === "copyRegister") {
    const project = store.getActiveProject();
    const rows = store.getRegister().filter((e) => !project || e.projectId === project.id);
    const head = ["Deadline", "Step", "Clause", "Contract", "Who acts", "Time bar", "Clock start", "Email subject", "From", "Received", "Saved by"];
    const tsv = [head, ...rows.map((e) => [e.deadline, e.mechanism, e.clauseRef, e.contract, e.whoMustAct === "us" ? "Us" : "Them", e.timeBar ? "Yes" : "No", e.trigger, e.emailSubject, e.emailFrom, e.emailReceived, e.savedBy])]
      .map((r) => r.map((x) => String(x ?? "").replace(/\t|\n/g, " ")).join("\t")).join("\n");
    return copy(tsv).then((ok) => { state.copyText = ok ? null : tsv; state.notice = ok ? "Copied. Paste into Excel." : null; render(); });
  }
  if (a === "cancelNewProject") { state.newProject = false; return render(); }
  if (a === "addContract") { state.addingContract = true; state.selectedContractId = null; return render(); }
  if (a === "cancelAdd") { state.addingContract = false; return render(); }
  if (a === "selectContract") { state.selectedContractId = el.dataset.id; state.notice = null; return render(); }
  if (a === "approve") {
    const s = store.getSettings();
    if (!s.userName) { state.error = "Add your name in Settings before approving."; return render(); }
    updateProjectContract((c) => { c.digestVersion = (c.digestVersion || 0) + 1; c.approvedAt = todayISO(); c.approvedBy = s.userName; });
    state.notice = "Digest approved. Emails will now be assessed against it.";
    return render();
  }
  if (a === "removeMech") {
    if (!confirmInline(el, "Remove?")) return;
    updateProjectContract((c) => { c.digest.mechanisms.splice(Number(el.dataset.i), 1); c.approvedAt = null; });
    return render();
  }
  if (a === "removeContract") {
    if (!confirmInline(el, "Click again to remove")) return;
    const project = store.getActiveProject();
    project.contracts = project.contracts.filter((c) => c.id !== state.selectedContractId).map((c) => (c.parentId === state.selectedContractId ? { ...c, parentId: null } : c));
    store.upsertProject(project);
    state.selectedContractId = null;
    return render();
  }
  if (a === "exportProject") {
    const project = store.getActiveProject();
    const text = store.exportProject(project);
    download(`${project.name.replace(/[^\w -]+/g, "").trim() || "project"}.json`, text);
    state.copyText = text;
    state.notice = "Project file created. Send it to colleagues; they open it with \"Open project file\".";
    return render();
  }
  if (a === "deleteProject") {
    if (!confirmInline(el, "Click again to delete")) return;
    store.deleteProject(store.getActiveProject().id);
    state.selectedContractId = null;
    return render();
  }
  if (a === "testKey") {
    const f = document.getElementById("settingsForm");
    state.settingsDraft = readSettingsForm(f);
    setBusy("Testing the AI key…");
    return testConnection({ apiKey: f.apiKey.value.trim(), model: f.model.value })
      .then(() => { state.busy = null; state.notice = "The AI key works."; render(); })
      .catch(fail);
  }
  if (a === "clearAll") {
    if (!confirmInline(el, "Click again: this cannot be undone")) return;
    store.clearAll();
    state.result = null;
    state.notice = "All add-in data on this computer was deleted.";
    return render();
  }
}

// Two-step confirmation without browser dialogs (which Outlook blocks).
function confirmInline(el, text) {
  if (el.dataset.armed === "1") return true;
  el.dataset.armed = "1";
  el.dataset.label = el.textContent;
  el.textContent = text;
  setTimeout(() => { if (el.isConnected) { el.dataset.armed = ""; el.textContent = el.dataset.label; } }, 4000);
  return false;
}

function onChange(ev) {
  const el = ev.target;
  const a = el.dataset.action;
  if (a === "trigger") {
    const i = Number(el.dataset.i);
    const eff = state.result.clockEffects[i];
    if (parseDate(el.value) == null) return;
    eff.triggerOverride = el.value === eff.triggerDate ? undefined : el.value;
    store.cacheAssessment(state.item.key, state.result);
    return render();
  }
  if (a === "pickProject") {
    if (el.value === "__new") {
      state.newProject = true;
    } else store.setActiveProjectId(el.value);
    if (el.value !== "__new") state.newProject = false;
    state.selectedContractId = null;
    state.result = null;
    return render();
  }
  if (a === "importProject") {
    const f = el.files?.[0];
    if (!f) return;
    return f.text().then((t) => { const p = store.importProject(t); state.notice = `Opened project "${p.name}". Its digests keep their approvals.`; render(); }).catch(fail);
  }
  if (a === "mech") {
    const i = Number(el.dataset.i);
    const field = el.dataset.field;
    updateProjectContract((c) => {
      const m = c.digest.mechanisms[i];
      const val = el.type === "checkbox" ? el.checked : el.type === "number" ? Number(el.value) : el.value;
      if (field.startsWith("period.")) { m.period = { ...(m.period || {}), [field.slice(7)]: val }; }
      else m[field] = val;
      if (c.approvedAt) { c.approvedAt = null; state.notice = "Changed. Approve the digest again to use it."; }
    });
    return render();
  }
}

function readSettingsForm(f) {
  const holidays = f.holidays.value.split(/\s+/).map((x) => x.trim()).filter((x) => parseDate(x) != null);
  return { ...store.getSettings(), userName: f.userName.value.trim(), apiKey: f.apiKey.value.trim(), model: f.model.value, deputyEmail: f.deputyEmail.value.trim(), autoAssess: f.autoAssess.checked, holidays };
}

function onSubmit(ev) {
  ev.preventDefault();
  const f = ev.target;
  if (f.id === "settingsForm") {
    const s = readSettingsForm(f);
    store.saveSettings(s).then(() => { state.notice = "Settings saved."; state.settingsDraft = null; render(); });
    return;
  }
  if (f.id === "newProjectForm") {
    const name = f.pname.value.trim();
    if (!name) return;
    const p = { id: store.uid("p"), name, contracts: [], createdAt: new Date().toISOString() };
    store.upsertProject(p);
    store.setActiveProjectId(p.id);
    state.newProject = false;
    state.notice = `Project "${name}" created. Now add its contracts.`;
    return render();
  }
  if (f.id === "addContractForm") readContract(f);
}

// ---------- Start ----------

function start(inOutlook) {
  state.inOutlook = inOutlook;
  const app = $app();
  app.addEventListener("click", onClick);
  app.addEventListener("change", onChange);
  app.addEventListener("submit", onSubmit);
  if (inOutlook && window.Office.context.mailbox.addHandlerAsync) {
    try { window.Office.context.mailbox.addHandlerAsync(window.Office.EventType.ItemChanged, () => loadItem()); } catch { /* pinning not supported */ }
  }
  loadItem();
}

if (window.Office && typeof window.Office.onReady === "function") {
  let started = false;
  window.Office.onReady((info) => { started = true; start(info?.host === window.Office.HostType.Outlook && !!window.Office.context?.mailbox); });
  setTimeout(() => { if (!started) start(false); }, 4000);
} else {
  start(false);
}
