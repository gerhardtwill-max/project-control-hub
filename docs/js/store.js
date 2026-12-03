// Local storage for the add-in. Settings that should follow the user between computers are kept in
// Outlook's roaming settings (stored in the user's own mailbox). Contracts, digests and the register are
// kept on this computer and can be exported to a file to share with colleagues.

import { DEFAULT_BANK_HOLIDAYS } from "./deadlines.js?b=mx7jhj6w";

const NS = "pch.v1.";
const ROAMING_KEYS = ["apiKey", "model", "userName", "deputyEmail", "autoAssess"];

function lsGet(key, fallback) {
  try {
    const raw = localStorage.getItem(NS + key);
    return raw == null ? fallback : JSON.parse(raw);
  } catch { return fallback; }
}
function lsSet(key, value) {
  try { localStorage.setItem(NS + key, JSON.stringify(value)); }
  catch (e) { throw new Error("This computer's storage for the add-in is full. Export and remove an old project."); }
}

function roaming() {
  try { return window.Office?.context?.roamingSettings || null; } catch { return null; }
}

export function getSettings() {
  const rs = roaming();
  const local = lsGet("settings", {});
  const s = { model: "claude-sonnet-5-5", autoAssess: true, userName: "", deputyEmail: "", apiKey: "", ...local };
  if (rs) for (const k of ROAMING_KEYS) { const v = rs.get(k); if (v !== undefined && v !== null) s[k] = v; }
  s.holidays = lsGet("holidays", DEFAULT_BANK_HOLIDAYS);
  return s;
}

export function saveSettings(s) {
  const { holidays, ...rest } = s;
  lsSet("settings", rest);
  if (holidays) lsSet("holidays", holidays);
  const rs = roaming();
  if (!rs) return Promise.resolve();
  for (const k of ROAMING_KEYS) rs.set(k, rest[k]);
  return new Promise((resolve) => rs.saveAsync(() => resolve()));
}

export function uid(prefix) {
  return `${prefix}-${Math.random().toString(36).slice(2, 8)}${Date.now().toString(36).slice(-4)}`;
}

export function getProjects() { return lsGet("projects", []); }
export function saveProjects(p) { lsSet("projects", p); }
export function getActiveProjectId() { return lsGet("activeProject", null); }
export function setActiveProjectId(id) { lsSet("activeProject", id); }

export function getActiveProject() {
  const projects = getProjects();
  const id = getActiveProjectId();
  return projects.find((p) => p.id === id) || projects[0] || null;
}

export function upsertProject(project) {
  const projects = getProjects();
  const i = projects.findIndex((p) => p.id === project.id);
  if (i >= 0) projects[i] = project; else projects.push(project);
  saveProjects(projects);
}

export function deleteProject(id) {
  saveProjects(getProjects().filter((p) => p.id !== id));
  if (getActiveProjectId() === id) setActiveProjectId(null);
}

// Cached assessments, keyed by the email's Outlook id, so reopening an email costs nothing.
export function getCachedAssessment(itemKey) { return lsGet("cache", {})[itemKey] || null; }
export function cacheAssessment(itemKey, value) {
  const cache = lsGet("cache", {});
  cache[itemKey] = value;
  const keys = Object.keys(cache);
  if (keys.length > 300) keys.sort((a, b) => (cache[a].at || "").localeCompare(cache[b].at || "")).slice(0, keys.length - 300).forEach((k) => delete cache[k]);
  lsSet("cache", cache);
}
export function clearCachedAssessment(itemKey) {
  const cache = lsGet("cache", {});
  delete cache[itemKey];
  lsSet("cache", cache);
}

// The register: deadlines and notices the user chose to keep.
export function getRegister() { return lsGet("register", []); }
export function saveRegister(r) { lsSet("register", r); }
export function addToRegister(entry) {
  const r = getRegister().filter((e) => e.key !== entry.key);
  r.push(entry);
  saveRegister(r);
}

export function exportProject(project) {
  return JSON.stringify({ format: "project-control-hub-project", version: 1, exportedAt: new Date().toISOString(), project }, null, 2);
}

export function importProject(text) {
  let data;
  try { data = JSON.parse(text); } catch { throw new Error("That file is not a Project Control Hub export."); }
  if (data?.format !== "project-control-hub-project" || !data.project?.id) throw new Error("That file is not a Project Control Hub export.");
  upsertProject(data.project);
  setActiveProjectId(data.project.id);
  return data.project;
}

export function clearAll() {
  Object.keys(localStorage).filter((k) => k.startsWith(NS)).forEach((k) => localStorage.removeItem(k));
}
