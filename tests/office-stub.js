// Simulated Outlook for automated testing only.
(function () {
  const roaming = {};
  const calls = (window.__officeCalls = []);
  const item = {
    itemId: "AAMk-test-1",
    internetMessageId: "<test1@example.com>",
    subject: "Notice of delay - Level 2 first fix (Sub-Contract cl. 2.17)",
    from: { displayName: "Aldmore M&E Services", emailAddress: "contracts@aldmore.example" },
    to: [{ displayName: "Site Manager", emailAddress: "site@contractor.example" }],
    cc: [],
    dateTimeCreated: new Date("2026-11-26T09:14:00Z"),
    attachments: [{ name: "Notice of delay 26-11-26.pdf" }],
    body: { getAsync: (type, cb) => cb({ status: "succeeded", value: "We give notice under clause 2.17 that progress of the Sub-Contract Works has been delayed since 19 October 2026 by late access to Level 2. We estimate 21 days' delay and reserve our position on loss and expense." }) },
    categories: { addAsync: (names, cb) => { calls.push(["categories.add", names]); cb({ status: "succeeded" }); } },
    displayReplyForm: (html) => calls.push(["reply", html]),
  };
  window.Office = {
    HostType: { Outlook: "Outlook" },
    EventType: { ItemChanged: "olkItemSelectedChanged" },
    CoercionType: { Text: "text" },
    MailboxEnums: { CategoryColor: { Preset0: "Preset0", Preset7: "Preset7" } },
    onReady: (cb) => setTimeout(() => cb({ host: "Outlook" }), 10),
    context: {
      requirements: { isSetSupported: () => true },
      roamingSettings: { get: (k) => roaming[k], set: (k, v) => { roaming[k] = v; }, saveAsync: (cb) => cb && cb({ status: "succeeded" }) },
      mailbox: {
        item,
        addHandlerAsync: () => {},
        displayNewAppointmentForm: (p) => calls.push(["appointment", { ...p, start: p.start.toString() }]),
        masterCategories: { getAsync: (cb) => cb({ status: "succeeded", value: [] }), addAsync: (c, cb) => { calls.push(["master.add", c]); cb({ status: "succeeded" }); } },
      },
    },
  };
})();
