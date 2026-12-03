// End-to-end test of the panel with a simulated Outlook and a simulated AI service.
// Run: node tests/ui.test.mjs (after node tools/build.mjs http://localhost:8765)
import { chromium } from "../tools/node_modules/playwright-core/index.mjs";
import { readFileSync, mkdirSync } from "node:fs";
import { spawn } from "node:child_process";
import assert from "node:assert/strict";

const root = new URL("..", import.meta.url).pathname;
const shots = `${root}tests/screens`;
mkdirSync(shots, { recursive: true });
const server = spawn("python3", ["-m", "http.server", "8765", "--directory", `${root}dist`], { stdio: "ignore" });
await new Promise((r) => setTimeout(r, 800));

const aiRequests = [];
const browser = await chromium.launch({ executablePath: "/usr/bin/google-chrome" });
const page = await browser.newPage({ viewport: { width: 380, height: 900 }, deviceScaleFactor: 2 });
const pageErrors = [];
page.on("pageerror", (e) => pageErrors.push(e.message));
page.on("console", (m) => { if (m.type() === "error") pageErrors.push(m.text()); });

await page.route("https://appsforoffice.microsoft.com/**", (route) =>
  route.fulfill({ contentType: "application/javascript", body: readFileSync(`${root}tests/office-stub.js`, "utf8") }));

await page.route("https://api.anthropic.com/v1/messages", async (route) => {
  const req = route.request();
  const body = JSON.parse(req.postData());
  aiRequests.push({ headers: req.headers(), body });
  // Behave like Claude Sonnet 5.5: refuse a forced tool choice; answer structured-output requests with JSON text.
  if (body.tool_choice?.type === "tool" || body.tool_choice?.type === "any") {
    return route.fulfill({ status: 400, contentType: "application/json", body: JSON.stringify({ type: "error", error: { type: "invalid_request_error", message: 'tool_choice: type "tool" and "any" are not supported for this model.' } }) });
  }
  assert.ok(body.output_config?.format?.type === "json_schema", "structured outputs used");
  assert.equal(body.fallbacks, "default", "refusal fallback requested");
  assert.equal(req.headers()["anthropic-beta"], "server-side-fallback-2026-07-01");
  const props = body.output_config.format.schema.properties;
  const tool = props.mechanisms ? "record_contract_digest" : props.clockEffects ? "record_email_assessment" : "ok";
  assert.ok(!/verbatim/i.test(body.system), "no request to copy contract text");
  if (props.mechanisms && props.mechanisms.items.properties.clauseSummary && !globalThis.__refusedOnce) {
    globalThis.__refusedOnce = true;
    return route.fulfill({ contentType: "application/json", body: JSON.stringify({ id: "m", type: "message", role: "assistant", stop_reason: "refusal", content: [] }) });
  }
  let input;
  if (tool === "ok") input = { ok: true };
  if (tool === "record_contract_digest") {
    input = {
      contractTitle: "M&E Sub-Contract", form: "JCT DBSub 2016 (amended)",
      parties: [{ role: "Contractor", name: "Northgate Build Ltd" }, { role: "Sub-Contractor", name: "Aldmore M&E Services Ltd" }],
      representatives: [],
      communications: { clauseRef: "1.7", summary: "Notices in writing to the address in the Sub-Contract Particulars, item 9.", addresses: [{ party: "Contractor", address: "Contracts Dept, 1 High Street" }] },
      mechanisms: [
        { id: "notice-delay", name: "Sub-Contractor's notice of delay", clauseRef: "2.17", actor: "them", trigger: "Delay becomes reasonably apparent", period: { type: "asap" }, runsFrom: "when delay becomes reasonably apparent", consequence: "Taken into account when fixing the period; not a condition precedent", timeBar: false },
        { id: "fix-period", name: "Fix revised period for completion", clauseRef: "2.18", actor: "us", trigger: "Receipt of the required particulars", period: { type: "fixed", value: 16, unit: "weeks" }, runsFrom: "receipt of required particulars", consequence: "Sub-Contractor may refer the matter to adjudication", timeBar: false },
        { id: "pay-less", name: "Pay less notice", clauseRef: "4.10", actor: "us", trigger: "Final date for payment", period: { type: "fixed", value: 5, unit: "days", dayCount: "excluding_bank_holidays", direction: "before" }, runsFrom: "final date for payment", consequence: "The notified sum becomes payable", timeBar: true, clauseText: "not later than 5 days before the final date for payment" },
      ],
      payment: { summary: "Monthly interim payments; payment notice within 5 days of due date; final date 30 days after due date.", schemeApplies: false },
      amendments: [{ clauseRef: "4.10", summary: "Final date extended from 21 to 30 days." }],
      warnings: ["The Sub-Contract Particulars were not supplied; notice addresses should be checked."],
    };
  }
  if (tool === "record_email_assessment") {
    const content = body.messages[0].content;
    const cid = content.match(/"contractId":"(c-[^"]+)"/)[1];
    input = {
      contractId: cid, confidence: "high", category: "notice",
      summary: "Aldmore gives notice of delay under cl. 2.17, claiming 21 days for late access to Level 2.",
      clockEffects: [
        { contractId: cid, mechanismId: "fix-period", effect: "starts", whoMustAct: "us", triggerDate: "2026-11-26", triggerBasis: "date the notice was received", note: "Particulars may be incomplete; the period runs from receipt of the required particulars." },
        { contractId: cid, mechanismId: "notice-delay", effect: "misses", whoMustAct: "them", triggerDate: "2026-10-19", triggerBasis: "delay said to start 19 October" },
      ],
      merits: {
        validity: { rating: "arguable", points: ["Given about five weeks after the delay began, not forthwith (cl. 2.17).", "Sent to the site manager, not the notice address (cl. 1.7)."] },
        entitlement: { rating: "weak", points: ["No evidence yet that access was refused after 22 October."] },
        gaps: ["Site diary entries for 19–21 October.", "Programme fragnet showing the effect."],
      },
      chain: [],
      recommendedAction: "Acknowledge, reserve position on late notice and service, and request particulars and a fragnet.",
      draftReply: "Dear Sirs\n\nWe acknowledge your email of 26 November 2026. Your notice was not given forthwith under clause 2.17, nor to the address for notices. We reserve our position.\n\nPlease provide the particulars required by clause 2.17 within 14 days.\n\nYours faithfully",
    };
  }
  await new Promise((r) => setTimeout(r, 150));
  route.fulfill({ contentType: "application/json", body: JSON.stringify({ id: "msg_test", type: "message", role: "assistant", stop_reason: "end_turn", content: [{ type: "text", text: JSON.stringify(input) }] }) });
});

const base = "http://localhost:8765/taskpane.html";
await page.goto(base);
await page.waitForSelector(".tabs");
await page.screenshot({ path: `${shots}/01-first-open.png`, fullPage: true });

// Settings
await page.click('button[data-view="settings"]');
await page.fill('input[name="userName"]', "Gerhardt Will");
await page.fill('input[name="apiKey"]', "sk-ant-test");
await page.click('button[data-action="testKey"]');
await page.waitForSelector(".msg.ok");
await page.click('#settingsForm button[type="submit"]');
await page.waitForSelector("text=Settings saved.");

// Project and contract
await page.click('button[data-view="contracts"]');
await page.fill('input[name="pname"]', "Riverside Health Centre");
await page.click('#newProjectForm button[type="submit"]');
await page.click('button[data-action="addContract"]');
await page.fill('#addContractForm input[name="name"]', "M&E Sub-Contract (Aldmore)");
await page.selectOption('#addContractForm select[name="role"]', "sub");
await page.selectOption('#addContractForm select[name="form"]', "JCT DBSub 2016");
await page.selectOption('#addContractForm select[name="ourSide"]', "Contractor");
await page.fill('#addContractForm input[name="otherParty"]', "Aldmore M&E Services Ltd");
await page.setInputFiles('#addContractForm input[name="files"]', `${root}tests/sample-subcontract.pdf`);
await page.click('#addContractForm button[type="submit"]');
await page.waitForSelector(".digest", { timeout: 20000 });
const digestReqs = aiRequests.filter((r) => r.body.output_config?.format.schema.properties.mechanisms);
assert.equal(digestReqs.length, 2, "declined once, then retried without summaries");
assert.ok(!digestReqs[1].body.output_config.format.schema.properties.mechanisms.items.properties.clauseSummary);
const digestReq = digestReqs[1];
assert.ok(digestReq.body.messages[0].content.includes("TEST MARKER PAGE TWO"), "PDF text (page 2) reached the AI");
assert.equal(digestReq.headers["anthropic-dangerous-direct-browser-access"], "true");
await page.screenshot({ path: `${shots}/02-digest-review.png`, fullPage: true });

// Edit a period then approve
await page.locator('.mech').nth(1).locator('input[type="number"]').fill("12");
await page.locator('.mech').nth(1).locator('input[type="number"]').dispatchEvent("change");
await page.click('button[data-action="approve"]');
await page.waitForSelector("text=Digest approved");

// Assess the email
await page.click('button[data-view="assess"]');
await page.click('button[data-action="assess"]');
await page.waitForSelector(".clock", { timeout: 10000 });
const firstDeadline = await page.locator(".clock .deadline").first().textContent();
assert.equal(firstDeadline.trim(), "Thursday 18 February 2027", "12 weeks from 26 Nov 2026");
await page.screenshot({ path: `${shots}/03-assessment.png`, fullPage: true });

// Change trigger date: deadline must recalculate without AI
const before = aiRequests.length;
await page.locator('input[data-action="trigger"]').first().fill("2026-11-30");
await page.locator('input[data-action="trigger"]').first().dispatchEvent("change");
assert.equal((await page.locator(".clock .deadline").first().textContent()).trim(), "Monday 22 February 2027");
assert.equal(aiRequests.length, before, "no AI call when the date changes");

// Calendar, register, reply, tag
await page.locator('button[data-action="calendar"]').first().click();
await page.locator('button[data-action="register"]').first().click();
await page.click('button[data-action="reply"]');
await page.click('button[data-action="tag"]');
await page.waitForSelector("text=Tagged in Outlook");
const calls = await page.evaluate(() => window.__officeCalls);
const appt = calls.find((c) => c[0] === "appointment");
assert.ok(appt && appt[1].subject.includes("Fix revised period"), "calendar entry opened");
assert.ok(appt[1].body.includes("How the deadline was calculated"));
assert.ok(calls.find((c) => c[0] === "reply")[1].includes("clause 2.17"));
assert.ok(calls.find((c) => c[0] === "categories.add")[1].includes("PCH · Clock running"));

// Cached: reopening costs nothing
await page.reload();
await page.waitForSelector(".clock");
assert.equal(aiRequests.filter((r) => r.body.output_config?.format.schema.properties.clockEffects).length, 1, "assessment cached");

await page.click('button[data-view="register"]');
await page.waitForSelector(".card .deadline");
await page.screenshot({ path: `${shots}/04-register.png`, fullPage: true });
await page.click('button[data-view="contracts"]');
await page.screenshot({ path: `${shots}/05-contracts.png`, fullPage: true });
await page.click('button[data-view="settings"]');
await page.screenshot({ path: `${shots}/06-settings.png`, fullPage: true });
const built = JSON.parse(readFileSync(`${root}dist/version.json`, "utf8")).build;
assert.ok((await page.locator("main").innerText()).includes(`release ${built}`), "the panel runs the current release");
const loaded = await page.evaluate(() => performance.getEntriesByType("resource").map((e) => e.name).filter((n) => n.includes("/js/")));
assert.ok(loaded.length >= 5 && loaded.every((n) => n.includes(`?b=${built}`)), "every script loaded at this release's address");

assert.deepEqual(pageErrors.filter((e) => !e.includes("status of 400")), [], "no errors in the page");
assert.equal(aiRequests.filter((r) => r.body.tool_choice).length, 0, "no forced tool calls sent to Sonnet 5.5");
console.log("UI test passed. AI calls:", aiRequests.map((r) => Object.keys(r.body.output_config?.format.schema.properties || {}).slice(0, 2).join("/")).join(", "));
await browser.close();
server.kill();
