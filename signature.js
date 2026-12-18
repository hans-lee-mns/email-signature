/* global Office, refreshPerson */
// Classic Outlook runs this file on its own: no page, no imports, so keep everything here
// and avoid async/await.

// ---------- The design: edit this to change everyone's signature ----------
const IMAGES = "https://hans-lee-mns.github.io/email-signature/images";

// Tables and exact image sizes, because classic Outlook ignores float, div heights and % widths.
const TEMPLATE = `
<table width="675" border="0" cellspacing="0" cellpadding="0" style="width:675px;background-color:#ffffff;color:#000000;font-family:Montserrat,Arial,sans-serif">
 <tr>
  <td colspan="2"><img src="${IMAGES}/gradient-blue.png" width="675" height="11" border="0" alt="" style="display:block"></td>
 </tr>
 <tr>
  <td width="338" valign="top" style="width:338px;padding:20px 0">
   <p style="margin:0;font-size:28px;font-weight:400;color:#09202e">{{firstName}}</p>
   <p style="margin:0;font-size:36px;font-weight:700;color:#09202e">{{lastName}}</p>
   <p style="margin:15px 0 35px 0;font-size:16px;font-weight:600;color:#22d081">{{title}}</p>
   <img src="${IMAGES}/gradient-green.png" width="338" height="27" border="0" alt="" style="display:block">
  </td>
  <td width="337" valign="top" align="right" style="width:337px;padding:20px 0;text-align:right">
   <p style="margin:0;font-size:16px;font-weight:700">Mauritius Network Services Ltd</p>
   <p style="margin:5px 0;font-size:14px;line-height:1.5">
    Silicon Avenue, Cybercity,<br>
    Ebene 72201, Mauritius<br>
    t. (230) 401 6800<br>
    <a href="mailto:{{email}}" style="color:#3838FE;text-decoration:underline"><span style="color:#3838FE">{{email}}</span></a><br>
    <a href="https://mns.mu" target="_blank" style="color:#3838FE;text-decoration:underline"><span style="color:#3838FE">mns.mu</span></a>
   </p>
   <div align="right">
    <table border="0" cellspacing="0" cellpadding="0">
     <tr>
      <td style="padding:10px 10px 0 0"><a href="https://mns.mu/" target="_blank"><img src="${IMAGES}/logo.png" width="130" height="34" border="0" alt="MNS Logo"></a></td>
      <td style="padding:10px 0 0 0"><img src="${IMAGES}/iso.png" width="60" height="30" border="0" alt="BSI Logo"></td>
     </tr>
    </table>
   </div>
  </td>
 </tr>
 <tr>
  <td colspan="2"><a href="https://mns.mu/banner/" target="_blank" style="text-decoration:none"><img src="${IMAGES}/banner-christmas-full.jpg" width="675" height="169" border="0" alt="MNS banner" style="display:block;border:0"></a></td>
 </tr>
 <tr>
  <td colspan="2" style="padding:11px 0 20px 0"><p style="margin:0;font-size:11px;color:#888888">The information in this message and any attachment is privileged, confidential and protected by legal rules and laws. If you are not the intended recipient, please do not copy, use or disclose the information to others. Please notify the sender by replying to this message, and then delete it from your system. E-mail transmission cannot be guaranteed to be secure, error and virus free. The sender therefore accepts no liability for any errors or omissions in the contents of this message, which arise as a result of e-mail transmission.</p></td>
 </tr>
</table>`;

const TEXT_TEMPLATE = `{{firstName}} {{lastName}}
{{title}}

Mauritius Network Services Ltd
Silicon Avenue, Cybercity, Ebene 72201, Mauritius
t. (230) 401 6800
{{email}}
mns.mu`;

// ---------- The signed-in person ----------
// Uses the details last read from Microsoft 365, otherwise their Outlook display name.
function getPerson() {
  const profile = Office.context.mailbox.userProfile;
  const saved = Office.context.roamingSettings.get("microsoft365") || {};
  const hasName = saved.firstName || saved.lastName;
  const words = (profile.displayName || "").trim().split(/\s+/);
  return {
    firstName: hasName ? saved.firstName : words[0],
    lastName: (hasName ? saved.lastName : words.slice(1).join(" ")).toUpperCase(),
    title: saved.title || "",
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

// Checks Microsoft 365 after the signature is in, and inserts it again if the details changed.
function updateFromMicrosoft365(done) {
  // Classic Outlook runs this file alone, so it keeps the saved details.
  if (typeof refreshPerson === "undefined") {
    done();
    return;
  }
  const timeout = new Promise((resolve) => setTimeout(() => resolve(false), 15000));
  Promise.race([refreshPerson(false), timeout])
    .then((changed) => changed && new Promise((resolve) => insertSignature(getPerson(), resolve)))
    .catch((error) => console.warn("MNS Signature: Microsoft 365 details not read:", error.message))
    .then(done);
}

// Turns off the person's own Outlook signature. If that fails, ours is still added.
function turnOffOwnSignature(done) {
  const item = Office.context.mailbox.item;
  item.isClientSignatureEnabledAsync((enabled) => {
    if (!enabled.value) {
      done();
      return;
    }
    item.disableClientSignatureAsync(() => done());
  });
}

function onNewMessageCompose(event) {
  // Off first, so that turning theirs off can't remove ours.
  turnOffOwnSignature(() => {
    try {
      insertSignature(getPerson(), () => updateFromMicrosoft365(() => event.completed()));
    } catch (error) {
      // Never hold up the user's email because of the signature.
      event.completed();
    }
  });
}

Office.actions.associate("onNewMessageCompose", onNewMessageCompose);
