const express = require("express");
const cors = require("cors");

const app = express();
app.use(cors());
app.use(express.json());

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function getToken(tenantId, clientId, clientSecret) {
  const resp = await fetch(
    `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        grant_type: "client_credentials",
        client_id: clientId,
        client_secret: clientSecret,
        scope: "https://graph.microsoft.com/.default",
      }),
    }
  );
  const data = await resp.json();
  if (!data.access_token)
    throw new Error(data.error_description || data.error || "Token error");
  return data.access_token;
}

async function graph(token, method, path, reqBody, extraHeaders = {}) {
  const opts = {
    method,
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json",
      ...extraHeaders,
    },
  };
  if (reqBody) opts.body = JSON.stringify(reqBody);

  for (let attempt = 0; attempt < 6; attempt++) {
    const resp = await fetch(`https://graph.microsoft.com/v1.0${path}`, opts);
    if (resp.status === 429) {
      const wait =
        (parseInt(resp.headers.get("Retry-After") || "15") + 3) * 1000;
      await sleep(wait);
      continue;
    }
    if (resp.status === 204 || resp.status === 404)
      return { status: resp.status };
    const json = await resp.json();
    if (!resp.ok) throw new Error(json.error?.message || `HTTP ${resp.status}`);
    return json;
  }
  throw new Error("Throttled by Microsoft — will retry on next run.");
}

app.post("/graph", async (req, res) => {
  const { action, tenantId, clientId, clientSecret, domain, userId, accessToken } = req.body;

  try {
    // ── Auth ──────────────────────────────────────────
    if (action === "auth") {
      const token = await getToken(tenantId, clientId, clientSecret);
      const org = await graph(token, "GET", "/organization");
      const tenantName = org.value?.[0]?.displayName || "Unknown Tenant";
      return res.json({ token, tenantName });
    }

    // ── Check domain exists ───────────────────────────
    if (action === "checkDomain") {
      try {
        const d = await graph(accessToken, "GET", `/domains/${domain}`);
        if (!d || !d.id) return res.json({ exists: false, reason: "No domain record returned" });
        return res.json({ exists: true });
      } catch (e) {
        if (
          e.message.includes("404") ||
          /not found|does not exist|resource.*not.*found|inexistent|invalid domain/i.test(e.message) ||
          e.message.includes("Request_ResourceNotFound") ||
          e.message.includes("Request_BadRequest")
        ) {
          return res.json({ exists: false, reason: e.message });
        }
        throw e;
      }
    }

    // ── List users on domain ──────────────────────────
    if (action === "listUsers") {
      try {
        const filter = encodeURIComponent(`endsWith(userPrincipalName,'@${domain}')`);
        const data = await graph(
          accessToken,
          "GET",
          `/users?$filter=${filter}&$select=id,displayName,userPrincipalName&$count=true`,
          null,
          { ConsistencyLevel: "eventual" }
        );
        return res.json({ users: data.value || [] });
      } catch {
        try {
          let users = [],
            url = `/users?$select=id,displayName,userPrincipalName&$top=999`;
          while (url) {
            const data = await graph(accessToken, "GET", url);
            users = users.concat(
              (data.value || []).filter((u) =>
                u.userPrincipalName
                  ?.toLowerCase()
                  .endsWith(`@${domain.toLowerCase()}`)
              )
            );
            url =
              data["@odata.nextLink"]?.replace(
                "https://graph.microsoft.com/v1.0",
                ""
              ) || null;
          }
          return res.json({ users });
        } catch {
          return res.json({ users: [] });
        }
      }
    }

    // ── Check admin role ──────────────────────────────
    if (action === "checkAdmin") {
      try {
        const data = await graph(
          accessToken,
          "GET",
          `/users/${userId}/memberOf/microsoft.graph.directoryRole`
        );
        const isAdmin = (data.value || []).some((r) =>
          /admin|global|company/i.test(r.displayName || "")
        );
        return res.json({ isAdmin });
      } catch {
        return res.json({ isAdmin: false });
      }
    }

    // ── Delete user ───────────────────────────────────
    if (action === "deleteUser") {
      await graph(accessToken, "DELETE", `/users/${userId}`);
      return res.json({ deleted: true });
    }

    // ── Delete domain ─────────────────────────────────
    if (action === "deleteDomain") {
      await graph(accessToken, "DELETE", `/domains/${domain}`);
      return res.json({ deleted: true });
    }

    return res.status(400).json({ error: "Unknown action" });
  } catch (e) {
    return res.status(500).json({ error: e.message });
  }
});

// Health check
app.get("/", (req, res) => res.json({ status: "ok", service: "M365 Domain Cleanup API" }));

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server running on port ${PORT}`));
