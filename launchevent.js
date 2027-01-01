/* Plain callbacks, no modules: classic Outlook on Windows runs this file in a JS-only runtime. */
var COMPANY = { name: "Contoso Ltd", website: "https://www.contoso.com", color: "#14532D" };
/* Extra details per sender (lowercase email). */
var PEOPLE = {
  "jane.doe@contoso.com": { title: "Senior Developer", phone: "+1 604 555 0100" }
};

function esc(s) {
  return String(s || "").replace(/[&<>"']/g, function (c) {
    return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
  });
}

function buildSignature(user) {
  var email = user.emailAddress || "";
  var extra = PEOPLE[email.toLowerCase()] || {};
  var rows = ['<b style="font-size:12pt;color:' + COMPANY.color + '">' + esc(user.displayName) + "</b>"];
  if (extra.title) rows.push(esc(extra.title));
  rows.push(esc(COMPANY.name));
  if (extra.phone) rows.push(esc(extra.phone));
  rows.push('<a href="mailto:' + esc(email) + '">' + esc(email) + "</a>");
  rows.push('<a href="' + COMPANY.website + '">' + COMPANY.website.replace("https://", "") + "</a>");
  return '<table cellpadding="0" cellspacing="0" border="0" style="font-family:Segoe UI,Arial,sans-serif;font-size:10pt;color:#222222">' +
    '<tr><td style="border-left:3px solid ' + COMPANY.color + ';padding-left:10px;line-height:1.5">' +
    rows.join("<br>") + "</td></tr></table>";
}

function onCompose(event) {
  var item = Office.context.mailbox.item;
  function done(result) {
    if (result && result.status === "failed") console.error(result.error.message);
    event.completed();
  }
  function insert() {
    item.body.setSignatureAsync(buildSignature(Office.context.mailbox.userProfile),
      { coercionType: "html" }, done);
  }
  try {
    /* Turn off the user's own Outlook signature to avoid two signatures. */
    item.disableClientSignatureAsync(function (r) {
      if (r.status === "failed") console.error(r.error.message);
      insert();
    });
  } catch (e) {
    console.error(e.message);
    event.completed();
  }
}

Office.actions.associate("onCompose", onCompose);
if (typeof module !== "undefined") module.exports = { buildSignature: buildSignature, onCompose: onCompose };
