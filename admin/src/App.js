import React, { useState, useEffect } from "react";
import { PublicClientApplication } from "@azure/msal-browser";
import { MsalProvider, useMsal, useAccount } from "@azure/msal-react";
import { Editor } from "@tinymce/tinymce-react";

const msalConfig = {
  auth: {
    clientId: "YOUR_ADMIN_CLIENT_ID",
    authority: "https://login.microsoftonline.com/YOUR_TENANT_ID"
  }
};

const msalInstance = new PublicClientApplication(msalConfig);

function SignInButton() {
  const { instance } = useMsal();
  return (
    <button onClick={() => instance.loginPopup({ scopes: ["User.Read"] })}>
      Sign In
    </button>
  );
}

function AdminPanel() {
  const { instance, accounts } = useMsal();
  const account = accounts[0];
  const [email, setEmail] = useState(account?.username || "");
  const [signature, setSignature] = useState("<p>Your signature here</p>");
  const [message, setMessage] = useState("");
  const [loading, setLoading] = useState(false);

  useEffect(() => {
    if (account) setEmail(account.username);
  }, [account]);

  async function saveSignature() {
    if (!account) return;
    setLoading(true);
    const tokenResponse = await instance.acquireTokenSilent({
      scopes: ["api://YOUR_API_CLIENT_ID/.default"],
      account
    });

    await fetch("http://localhost:4000/signature", {
      method: "POST",
      headers: {
        Authorization: `Bearer ${tokenResponse.accessToken}`,
        "Content-Type": "application/json"
      },
      body: JSON.stringify({ email, signatureHtml: signature })
    });
    setMessage("Signature saved!");
    setLoading(false);
  }

  if (!account) return <SignInButton />;

  return (
    <div style={{ maxWidth: 700, margin: 'auto' }}>
      <h1>Admin Signature Console</h1>
      <label>User Email:</label><br />
      <input
        type="email"
        value={email}
        onChange={e => setEmail(e.target.value)}
        style={{ width: "100%", marginBottom: 20, padding: 8 }}
      />
      <Editor
        apiKey="YOUR_TINYMCE_API_KEY"
        initialValue={signature}
        init={{ height: 300, menubar: false }}
        onEditorChange={(content) => setSignature(content)}
      />
      <button onClick={saveSignature} disabled={loading} style={{ marginTop: 20 }}>
        {loading ? "Saving..." : "Save Signature"}
      </button>
      <p>{message}</p>
    </div>
  );
}

export default function App() {
  return (
    <MsalProvider instance={msalInstance}>
      <AdminPanel />
    </MsalProvider>
  );
}
