# Outlook Signature Injector Starter Project

This project contains three parts:
1. Backend API server (Node.js + Express) that serves personalized signatures
2. Admin Console (React + MSAL + TinyMCE) to manage signatures
3. Outlook Add-in frontend (Office.js + MSAL) to insert signatures when composing emails

## Setup Instructions

### Prerequisites
- Node.js and npm installed
- Azure AD tenant and app registrations (see below)
- Outlook desktop or Outlook on the web for testing the add-in

### Azure AD App Registrations

You will need to create three app registrations in your Azure AD tenant:

1. **Backend API App**  
   - Expose an API scope, e.g. `api://YOUR_API_CLIENT_ID/.default`
   - Configure app roles or scopes as needed

2. **Admin Console SPA App**  
   - Redirect URI: `http://localhost:3000` (or your dev URL)
   - API permissions: delegated permission to call Backend API (`api://YOUR_API_CLIENT_ID/.default`) and Microsoft Graph (`User.Read`)

3. **Outlook Add-in App**  
   - Redirect URI: `https://login.microsoftonline.com/common/oauth2/nativeclient` (or suitable for Office Add-ins)
   - API permissions: delegated permissions to Backend API and Microsoft Graph (`User.Read`)

### Backend API Setup

1. Navigate to `/backend`
2. Run `npm install`
3. Replace `YOUR_TENANT_ID` and `YOUR_API_CLIENT_ID` in `index.js`
4. Run `node index.js`
5. The API will be running on http://localhost:4000

### Admin Console Setup

1. Navigate to `/admin`
2. Run `npm install`
3. Replace `YOUR_TENANT_ID`, `YOUR_ADMIN_CLIENT_ID`, and `YOUR_API_CLIENT_ID` in `src/App.js`
4. Obtain a TinyMCE API key from https://www.tiny.cloud and replace `YOUR_TINYMCE_API_KEY`
5. Run `npm start` to launch admin console on http://localhost:3000

### Outlook Add-in Setup

1. Serve the `/addin` folder via a local web server on port 3001 (e.g., `http-server` npm package)
2. Replace `YOUR_TENANT_ID`, `YOUR_ADDIN_CLIENT_ID`, and `YOUR_API_CLIENT_ID` in `taskpane.js`
3. Update `manifest.xml` with your own app ID (GUID) and URLs
4. Sideload the add-in in Outlook desktop or web (see Microsoft docs)
5. The add-in will insert the signature fetched from backend into new or reply emails

---

Feel free to extend and customize the project as needed.

---

### Notes
- This starter project does NOT include production-ready security (e.g., admin endpoint lacks auth)
- Proper token validation, error handling, and HTTPS should be added for production
- You can extend user data with Microsoft Graph API calls as needed
- Use placeholder syntax like `{{name}}`, `{{jobTitle}}` in signature templates

