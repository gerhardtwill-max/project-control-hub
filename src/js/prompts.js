// Instructions and response formats for the AI. The AI never calculates a deadline:
// it identifies mechanisms, periods and trigger dates; deadlines.js does the arithmetic.

const PERIOD_SCHEMA = {
  type: "object",
  description: "The time allowed. Use type 'asap' for 'forthwith', 'as soon as practicable' or similar; 'none' if no period applies.",
  properties: {
    type: { type: "string", enum: ["fixed", "asap", "none"] },
    value: { type: "integer", description: "Number of units, for type 'fixed'." },
    unit: { type: "string", enum: ["days", "weeks", "months"] },
    dayCount: {
      type: "string",
      enum: ["calendar", "excluding_bank_holidays", "working"],
      description: "How days are counted. Use 'excluding_bank_holidays' where the contract or the Construction Act excludes Christmas Day, Good Friday and bank holidays from periods of days; 'working' where the contract says working or business days.",
    },
    direction: { type: "string", enum: ["after", "before"], description: "'before' for steps due a number of days before a date (e.g. a pay less notice before the final date for payment)." },
  },
  required: ["type"],
};

export const DIGEST_TOOL = {
  name: "record_contract_digest",
  description: "Record the structured digest of one construction contract.",
  input_schema: {
    type: "object",
    properties: {
      contractTitle: { type: "string" },
      form: { type: "string", description: "Standard form and edition, e.g. 'NEC4 ECC June 2017 (amended January 2023), Option C'; or 'bespoke'." },
      parties: { type: "array", items: { type: "object", properties: { role: { type: "string" }, name: { type: "string" } }, required: ["role", "name"] } },
      representatives: { type: "array", items: { type: "object", properties: { role: { type: "string" }, name: { type: "string" } }, required: ["role", "name"] } },
      communications: {
        type: "object",
        properties: {
          clauseRef: { type: "string" },
          summary: { type: "string", description: "How notices must be given: in writing, by what system or method, labelling requirements, separation from other communications." },
          addresses: { type: "array", items: { type: "object", properties: { party: { type: "string" }, address: { type: "string" } }, required: ["party", "address"] } },
        },
        required: ["summary"],
      },
      mechanisms: {
        type: "array",
        description: "Every notice, reply, submission, payment or other time-limited mechanism in the contract, including amended ones.",
        items: {
          type: "object",
          properties: {
            id: { type: "string", description: "Short unique slug, e.g. 'ce-notify', 'pay-less'." },
            name: { type: "string" },
            clauseRef: { type: "string" },
            actor: { type: "string", enum: ["us", "them", "either"], description: "Who must act, from the user's side of this contract." },
            trigger: { type: "string", description: "The event that starts the period." },
            period: PERIOD_SCHEMA,
            runsFrom: { type: "string", description: "Precisely what the period runs from, e.g. 'when the Contractor became aware of the event'." },
            consequence: { type: "string", description: "What happens if the step is not taken in time." },
            timeBar: { type: "boolean", description: "True if missing the period loses the entitlement." },
            amended: { type: "boolean" },
            amendmentNote: { type: "string" },
            clauseSummary: { type: "string", description: "The operative requirement in your own words (one or two sentences). Do not copy the clause text." },
          },
          required: ["id", "name", "clauseRef", "actor", "trigger", "period", "consequence", "timeBar"],
        },
      },
      payment: {
        type: "object",
        properties: {
          summary: { type: "string", description: "Due dates, payment notice, pay less notice, final date for payment, and whether the Scheme for Construction Contracts applies to any part." },
          schemeApplies: { type: "boolean" },
        },
        required: ["summary"],
      },
      amendments: { type: "array", items: { type: "object", properties: { clauseRef: { type: "string" }, summary: { type: "string" } }, required: ["clauseRef", "summary"] } },
      warnings: { type: "array", items: { type: "string" }, description: "Anything unclear, missing or inconsistent that the reviewer should check." },
    },
    required: ["contractTitle", "form", "parties", "communications", "mechanisms", "payment", "amendments", "warnings"],
  },
};

export const DIGEST_TOOL_NO_SUMMARIES = JSON.parse(JSON.stringify(DIGEST_TOOL));
delete DIGEST_TOOL_NO_SUMMARIES.input_schema.properties.mechanisms.items.properties.clauseSummary;

export function digestSystemPrompt({ ourSide, otherParty, role, today }) {
  return [
    "You are assisting a UK construction lawyer or contract manager who is a party's adviser on this project and holds these contract documents. Read them and produce a structured digest of the time limits for contract administration.",
    `The user's organisation is the ${ourSide} under this contract. The other party is ${otherParty || "named in the documents"}. This contract's place in the project is: ${role}.`,
    `Today's date is ${today}.`,
    "Rules:",
    "- Record every time-limited mechanism, including early warnings, notices of delay or claims, replies, quotations, programme submissions, payment applications, payment notices, pay less notices, final date for payment, dispute notices and any deemed-acceptance provisions.",
    "- Where the documents amend a standard clause, record the amended position and set amended=true with a note. Read schedules of amendments, Z clauses, particular conditions and contract data carefully.",
    "- Where a period is in days, decide whether bank holidays are excluded (the Construction Act 1996 s.116 and most JCT and NEC UK forms exclude Christmas Day, Good Friday and bank holidays from periods of days). Weeks are calendar weeks.",
    "- 'actor' is from the user's side: 'us' if the user's organisation must act, 'them' if the other party must.",
    "- Summarise clauses in your own words; do not reproduce the text of the contract or of any standard form. Give clause numbers exactly as they appear. Never invent clause numbers. If something is unclear, say so in warnings.",
    "- Use British English.",
  ].join("\n");
}

export const ASSESS_TOOL = {
  name: "record_email_assessment",
  description: "Record the contractual assessment of one email.",
  input_schema: {
    type: "object",
    properties: {
      contractId: { type: "string", description: "The id of the contract the email mainly concerns, or 'none'." },
      confidence: { type: "string", enum: ["high", "medium", "low"] },
      category: { type: "string", enum: ["notice", "instruction", "early warning", "claim", "quotation", "payment", "programme", "request for information", "dispute", "general"] },
      summary: { type: "string", description: "One or two sentences: what the email is and why it matters contractually." },
      clockEffects: {
        type: "array",
        items: {
          type: "object",
          properties: {
            contractId: { type: "string" },
            mechanismId: { type: "string", description: "The id of a mechanism in that contract's digest." },
            effect: { type: "string", enum: ["starts", "satisfies", "misses", "informs"], description: "'starts' if the email starts a period; 'satisfies' if it is the step required; 'misses' if it is late or defective; 'informs' if it is relevant evidence only." },
            whoMustAct: { type: "string", enum: ["us", "them"] },
            triggerDate: { type: "string", description: "YYYY-MM-DD: the date the period runs from (or counts back from). Use the email's received date if the email itself is the trigger." },
            triggerBasis: { type: "string", description: "Why that date: e.g. 'date this notice was received' or 'the email says the obstruction was found on 8 October'." },
            note: { type: "string" },
          },
          required: ["contractId", "mechanismId", "effect", "whoMustAct", "triggerDate", "triggerBasis"],
        },
      },
      merits: {
        type: "object",
        description: "An outline view of the position taken in the email, for professional review.",
        properties: {
          validity: { type: "object", properties: { rating: { type: "string", enum: ["sound", "arguable", "weak", "not applicable"] }, points: { type: "array", items: { type: "string" } } }, required: ["rating", "points"] },
          entitlement: { type: "object", properties: { rating: { type: "string", enum: ["sound", "arguable", "weak", "not applicable"] }, points: { type: "array", items: { type: "string" } } }, required: ["rating", "points"] },
          gaps: { type: "array", items: { type: "string" }, description: "Facts or documents needed before a firm view can be taken." },
        },
        required: ["validity", "entitlement", "gaps"],
      },
      chain: {
        type: "array",
        description: "Other contracts in the project this email affects (e.g. a client instruction to pass down, or a subcontractor notice requiring a matching head-contract notice).",
        items: { type: "object", properties: { contractId: { type: "string" }, note: { type: "string" } }, required: ["contractId", "note"] },
      },
      recommendedAction: { type: "string" },
      draftReply: { type: "string", description: "A short draft reply or notice in plain text for the user to edit, or empty if none is needed." },
    },
    required: ["contractId", "confidence", "category", "summary", "clockEffects", "merits", "chain", "recommendedAction", "draftReply"],
  },
};

export function assessSystemPrompt({ today, userName }) {
  return [
    "You are assisting a UK construction lawyer or contract manager. Assess one email against the approved contract digests supplied, using the tool.",
    `Today's date is ${today}.${userName ? ` The user is ${userName}.` : ""}`,
    "Rules:",
    "- Identify which contract the email concerns from the parties, people, project references and subject.",
    "- For every mechanism the email starts, satisfies or misses, give the mechanism id from the digest and the trigger date. Do NOT calculate deadlines: the add-in does that from the digest.",
    "- 'whoMustAct' is from the user's side of that contract.",
    "- Merits: rate the strength of the position the email takes (its validity as a notice, and the entitlement claimed). Cite clause numbers from the digests. Keep each point to one sentence. List gaps rather than guessing facts.",
    "- Check the contract chain: does this email require a matching notice up the chain, or a step to be passed down?",
    "- Never invent clause numbers or contract wording that is not in the digests.",
    "- The draft reply must be short, formal, in British English, and must state the clause relied on. Leave it empty if no reply is needed.",
    "- This is an outline view for professional review, not legal advice.",
  ].join("\n");
}

export function digestForPrompt(project) {
  return project.contracts
    .filter((c) => c.digest && c.approvedAt)
    .map((c) => {
      const parent = project.contracts.find((p) => p.id === c.parentId);
      return {
        contractId: c.id,
        name: c.name,
        placeInProject: c.role + (parent ? ` (under ${parent.name})` : ""),
        ourSide: c.ourSide,
        otherParty: c.otherParty,
        digestVersion: c.digestVersion,
        form: c.digest.form,
        parties: c.digest.parties,
        representatives: c.digest.representatives,
        communications: c.digest.communications,
        payment: c.digest.payment,
        mechanisms: c.digest.mechanisms.map((m) => ({
          id: m.id, name: m.name, clauseRef: m.clauseRef, actor: m.actor, trigger: m.trigger,
          period: m.period, runsFrom: m.runsFrom, consequence: m.consequence, timeBar: m.timeBar, clauseSummary: m.clauseSummary || m.clauseText,
        })),
      };
    });
}
