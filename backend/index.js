const express = require("express");
const cors = require("cors");
const { expressjwt: jwt } = require("express-jwt");
const jwksRsa = require("jwks-rsa");
const axios = require("axios");

// Config from your Azure AD app registration
const tenantId = "YOUR_TENANT_ID";
const audience = "api://YOUR_API_CLIENT_ID";

const app = express();
app.use(cors());
app.use(express.json());

// Middleware to validate JWT token from Azure AD
app.use(
  jwt({
    secret: jwksRsa.expressJwtSecret({
      cache: true,
      rateLimit: true,
      jwksUri: `https://login.microsoftonline.com/${tenantId}/discovery/v2.0/keys`
    }),
    audience: audience,
    issuer: `https://login.microsoftonline.com/${tenantId}/v2.0`,
    algorithms: ["RS256"]
  }).unless({ path: ["/health"] })
);

// Health check endpoint
app.get("/health", (req, res) => {
  res.send("OK");
});

// Mock signature templates stored in memory
const userSignatures = {
  "user1@example.com": "<div><strong>{{name}}</strong><br/>{{jobTitle}} at Company X</div>",
  "user2@example.com": "<div><strong>{{name}}</strong><br/>{{jobTitle}} at Company X</div>"
};

async function getUserProfile(accessToken) {
  const response = await axios.get("https://graph.microsoft.com/v1.0/me", {
    headers: { Authorization: `Bearer ${accessToken}` }
  });
  return response.data;
}

function fillPlaceholders(template, user) {
  return template
    .replace(/{{name}}/g, user.displayName || "")
    .replace(/{{email}}/g, user.mail || user.userPrincipalName || "")
    .replace(/{{jobTitle}}/g, user.jobTitle || "")
    .replace(/{{department}}/g, user.department || "")
    .replace(/{{phone}}/g, user.mobilePhone || "");
}

// Get signature for user with placeholder replaced
app.get("/signature/:email", async (req, res) => {
  const userEmail = req.params.email.toLowerCase();

  const authHeader = req.headers.authorization;
  if (!authHeader) return res.status(401).send("Missing token");
  const accessToken = authHeader.split(" ")[1];
  if (!accessToken) return res.status(401).send("Missing token");

  try {
    const user = await getUserProfile(accessToken);
    const template = userSignatures[userEmail] || "<div><strong>{{name}}</strong><br/>{{jobTitle}} at Company X</div>";
    const finalHtml = fillPlaceholders(template, user);
    res.send(finalHtml);
  } catch (err) {
    console.error(err);
    res.status(500).send("Error fetching user profile");
  }
});

// Admin endpoint to update signature (simple, no auth in this starter)
app.post("/signature", (req, res) => {
  const { email, signatureHtml } = req.body;
  userSignatures[email.toLowerCase()] = signatureHtml;
  res.json({ message: "Signature updated" });
});

const PORT = 4000;
app.listen(PORT, () => {
  console.log(`Backend API running on http://localhost:${PORT}`);
});
