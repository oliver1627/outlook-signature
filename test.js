const assert = require("assert");
let html, completed = 0;
global.Office = { actions: { associate() {} }, context: { mailbox: {
  userProfile: { displayName: 'Jane <Doe>', emailAddress: "Jane.Doe@contoso.com" },
  item: { disableClientSignatureAsync: cb => cb({ status: "succeeded" }),
          body: { setSignatureAsync: (h, o, cb) => { html = h; cb({ status: "succeeded" }); } } } } } };
const m = require("./launchevent.js");
m.onCompose({ completed: () => completed++ });
assert(html.includes("Jane &lt;Doe&gt;"), "escaping");
assert(html.includes("Senior Developer"), "case-insensitive lookup");
assert.strictEqual(completed, 1);
assert(!m.buildSignature({ displayName: "Bob", emailAddress: "bob@x.com" }).includes("undefined"));
Office.context.mailbox.item.disableClientSignatureAsync = () => { throw new Error("unsupported"); };
m.onCompose({ completed: () => completed++ });
assert.strictEqual(completed, 2);
console.log("ALL TESTS PASSED");
