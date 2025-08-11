Office.onReady(() => {
  document.getElementById("insertSigBtn").onclick = insertSignature;
  insertSignature();
});

const msalConfig = {
  auth: {
    clientId: "YOUR_ADDIN_CLIENT_ID",
    authority: "https://login.microsoftonline.com/YOUR_TENANT_ID"
  }
};
const msalInstance = new msal.PublicClientApplication(msalConfig);

async function insertSignature() {
  try {
    const accounts = msalInstance.getAllAccounts();
    let account = accounts[0];
    if (!account) {
      const loginResponse = await msalInstance.loginPopup({ scopes: ["User.Read"] });
      account = loginResponse.account;
    }

    const tokenResponse = await msalInstance.acquireTokenSilent({
      scopes: ["api://YOUR_API_CLIENT_ID/.default"],
      account
    });

    const userEmail = account.username;

    const response = await fetch(`http://localhost:4000/signature/${encodeURIComponent(userEmail)}`, {
      headers: { Authorization: `Bearer ${tokenResponse.accessToken}` }
    });
    const signature = await response.text();

    Office.context.mailbox.item.body.getAsync("html", result => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        const currentBody = result.value;
        if (!currentBody.includes(signature)) {
          Office.context.mailbox.item.body.setAsync(currentBody + "<br>" + signature, { coercionType: Office.CoercionType.Html });
        }
      }
    });
  } catch (e) {
    console.error(e);
  }
}
