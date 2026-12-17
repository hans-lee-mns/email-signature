/* global Office, msal */
// Reads the signed-in person's name and job title from Microsoft 365.
// Classic Outlook doesn't load this file on a new email; it uses the details saved here.

// From the "MNS Signature" app registration. Both are public IDs: never put a client secret here.
const CLIENT_ID = "52203b49-0fd7-44b3-8f8e-54831a51ee32";
const TENANT_ID = "02bb0a1e-7218-405c-8ac0-0ebd9dbaf991";

let signIn;

async function getAccessToken(allowPopup) {
  signIn = signIn || await msal.createNestablePublicClientApplication({
    auth: { clientId: CLIENT_ID, authority: `https://login.microsoftonline.com/${TENANT_ID}` }
  });
  const request = { scopes: ["User.Read"] };
  try {
    return (await signIn.acquireTokenSilent(request)).accessToken;
  } catch (error) {
    if (!allowPopup) throw error;
    return (await signIn.acquireTokenPopup(request)).accessToken;
  }
}

async function readMicrosoft365(allowPopup) {
  if (!CLIENT_ID || !TENANT_ID) throw new Error("the connection is not set up yet.");
  const token = await getAccessToken(allowPopup);
  const response = await fetch("https://graph.microsoft.com/v1.0/me?$select=givenName,surname,jobTitle", {
    headers: { Authorization: `Bearer ${token}` }
  });
  if (!response.ok) throw new Error(`Microsoft 365 answered with error ${response.status}.`);
  const me = await response.json();
  return { firstName: me.givenName || "", lastName: me.surname || "", title: me.jobTitle || "" };
}

// Saves the latest details and resolves to true when they changed.
async function refreshPerson(allowPopup) {
  const latest = await readMicrosoft365(allowPopup);
  const settings = Office.context.roamingSettings;
  if (JSON.stringify(latest) === JSON.stringify(settings.get("microsoft365"))) return false;

  settings.set("microsoft365", latest);
  settings.remove("person"); // details people typed in the earlier version
  await new Promise((resolve, reject) => {
    settings.saveAsync((saved) => saved.status === "succeeded" ? resolve() : reject(new Error(saved.error.message)));
  });
  return true;
}
