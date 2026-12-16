/* global Office */
// Classic Outlook runs this file on its own: no page, no imports, so keep everything here
// and avoid async/await.

// ---------- The design: edit this to change everyone's signature ----------
const ASSETS = "https://cdn.jsdelivr.net/gh/mnsltd/mns-public@develop";

const TEMPLATE = `
<img src="${ASSETS}/email/Gradient%20blue.png" style="max-width:648px" alt="">
<table width="675" border="0" cellspacing="0" cellpadding="0" style="width:506pt;background:white;font-family:Montserrat,Arial,sans-serif">
 <tr>
  <td width="338" valign="top" style="padding:15pt 0">
   <p style="margin:0;font-size:21pt;color:#09202E">{{firstName}}</p>
   <p style="margin:0;font-size:27pt;color:#09202E"><b>{{lastName}}</b></p>
   <p style="margin:11pt 0 26pt 0;font-size:12pt;color:#22D081"><b>{{title}}</b></p>
   <img src="${ASSETS}/email/Gradient%20green.png" style="width:100%" alt="">
  </td>
  <td width="338" valign="top" align="right" style="padding:15pt 0;font-size:10.5pt;color:black">
   <p style="margin:0;font-size:12pt"><b>Mauritius Network Services Ltd</b></p>
   <p style="margin:0">Silicon Avenue, Cybercity,<br>Ebene 72201, Mauritius<br>t. (230) 401 6800<br>
   <a href="mailto:{{email}}" style="color:#3838FE"><span style="color:#3838FE">{{email}}</span></a><br>
   <a href="https://mns.mu/" style="color:#3838FE"><span style="color:#3838FE">mns.mu</span></a></p>
   <p style="margin:7.5pt 0 0 0"><a href="https://mns.mu/"><img src="${ASSETS}/logo.png" width="130" border="0" alt="MNS"></a>&nbsp;&nbsp;<img src="${ASSETS}/email/iso.png" width="60" border="0" alt="BSI"></p>
  </td>
 </tr>
</table>
<a href="https://mns.mu/banner/"><img src="${ASSETS}/email/banner.gif" border="0" alt="MNS banner"></a>
<p style="font-size:8.5pt;font-family:Montserrat,Arial,sans-serif;color:#888888">The information in this message and any attachment is privileged, confidential and protected by legal rules and laws. If you are not the intended recipient, please do not copy, use or disclose the information to others. Please notify the sender by replying to this message, and then delete it from your system. E-mail transmission cannot be guaranteed to be secure, error and virus free. The sender therefore accepts no liability for any errors or omissions in the contents of this message, which arise as a result of e-mail transmission.</p>`;

const TEXT_TEMPLATE = `{{firstName}} {{lastName}}
{{title}}

Mauritius Network Services Ltd
Silicon Avenue, Cybercity, Ebene 72201, Mauritius
t. (230) 401 6800
{{email}}
mns.mu`;

// ---------- The signed-in person ----------
// Uses what they saved under "My signature", otherwise their Outlook display name.
function getPerson() {
  const profile = Office.context.mailbox.userProfile;
  const saved = Office.context.roamingSettings.get("person");
  const words = (profile.displayName || "").trim().split(/\s+/);
  const person = saved || { firstName: words[0], lastName: words.slice(1).join(" "), title: "" };
  return {
    firstName: person.firstName,
    lastName: person.lastName.toUpperCase(),
    title: person.title,
    email: profile.emailAddress
  };
}

function escapeHtml(value) {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function fill(template, person, escape) {
  return template.replace(/{{(\w+)}}/g, (match, key) => escape(person[key] || ""));
}

// ---------- Insert it into the open email ----------
function insertSignature(person, done) {
  const body = Office.context.mailbox.item.body;
  body.getTypeAsync((type) => {
    const isText = type.value === "text";
    const signature = isText
      ? fill(TEXT_TEMPLATE, person, (value) => value)
      : fill(TEMPLATE, person, escapeHtml);
    body.setSignatureAsync(signature, { coercionType: isText ? "text" : "html" }, done);
  });
}

function onNewMessageCompose(event) {
  try {
    insertSignature(getPerson(), () => event.completed());
  } catch (error) {
    // Never hold up the user's email because of the signature.
    event.completed();
  }
}

Office.actions.associate("onNewMessageCompose", onNewMessageCompose);
