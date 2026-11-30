/**
 * Vercel Serverless Function: /api/sharepoint
 * Connects the Vercel Web App directly to https://kpsugar.sharepoint.com/sites/SafetySection
 *
 * Supported Authentication Modes (via Vercel Environment Variables):
 * 1. SHAREPOINT_FLOW_WEBHOOK_URL : Power Automate HTTP Trigger URL (Zero Azure AD admin consent needed)
 * 2. AZURE_TENANT_ID + AZURE_CLIENT_ID + AZURE_CLIENT_SECRET : Microsoft Graph / SharePoint App-Only OAuth2
 * 3. Authorization Bearer token forwarded from client MSAL sign-in
 */

const SITE_URL = process.env.SHAREPOINT_SITE_URL || 'https://kpsugar.sharepoint.com/sites/SafetySection';
const TENANT_ID = process.env.AZURE_TENANT_ID || '347ca76b-9b40-4ac0-a875-96431e138901';

let cachedAppToken = null;
let cachedTokenExpiry = 0;

async function getAppOnlyAccessToken() {
    const clientId = process.env.AZURE_CLIENT_ID;
    const clientSecret = process.env.AZURE_CLIENT_SECRET;
    if (!clientId || !clientSecret) return null;

    if (cachedAppToken && Date.now() < cachedTokenExpiry - 60000) {
        return cachedAppToken;
    }

    // Request Microsoft Graph or SharePoint token
    const scope = process.env.AZURE_SCOPE || 'https://kpsugar.sharepoint.com/.default';
    const tokenUrl = `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`;
    const params = new URLSearchParams({
        client_id: clientId,
        client_secret: clientSecret,
        scope,
        grant_type: 'client_credentials'
    });

    const res = await fetch(tokenUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: params.toString()
    });

    if (!res.ok) {
        const errText = await res.text();
        throw new Error(`OAuth2 Token Error (${res.status}): ${errText}`);
    }

    const data = await res.json();
    cachedAppToken = data.access_token;
    cachedTokenExpiry = Date.now() + (Number(data.expires_in) || 3600) * 1000;
    return cachedAppToken;
}

module.exports = async function handler(req, res) {
    // Enable CORS
    res.setHeader('Access-Control-Allow-Origin', '*');
    res.setHeader('Access-Control-Allow-Methods', 'GET, POST, PATCH, DELETE, OPTIONS');
    res.setHeader('Access-Control-Allow-Headers', 'Content-Type, Authorization');

    if (req.method === 'OPTIONS') {
        return res.status(200).end();
    }

    try {
        const action = req.query.action || req.body?.action || 'status';
        const listId = req.query.listId || req.body?.listId;
        const itemId = req.query.itemId || req.body?.itemId;

        // 1. Check connection configuration status
        if (action === 'status') {
            const hasFlowWebhook = Boolean(process.env.SHAREPOINT_FLOW_WEBHOOK_URL);
            const hasClientSecret = Boolean(process.env.AZURE_CLIENT_ID && process.env.AZURE_CLIENT_SECRET);
            return res.status(200).json({
                ok: true,
                siteUrl: SITE_URL,
                tenantId: TENANT_ID,
                configuredMode: hasFlowWebhook
                    ? 'POWER_AUTOMATE_WEBHOOK'
                    : (hasClientSecret ? 'AZURE_APP_ONLY' : 'CLIENT_MSAL_OR_DEMO'),
                clientId: process.env.AZURE_CLIENT_ID || null
            });
        }

        // 2. If Power Automate HTTP Webhook URL is configured, forward action to Power Automate
        if (process.env.SHAREPOINT_FLOW_WEBHOOK_URL) {
            const flowRes = await fetch(process.env.SHAREPOINT_FLOW_WEBHOOK_URL, {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({
                    action,
                    siteUrl: SITE_URL,
                    listId,
                    itemId,
                    payload: req.body?.payload || null
                })
            });
            const flowData = await flowRes.json().catch(() => ({}));
            return res.status(flowRes.status).json(flowData);
        }

        // 3. Determine Bearer token (Client MSAL header or Server App-Only)
        let bearerToken = null;
        const authHeader = req.headers.authorization;
        if (authHeader && authHeader.startsWith('Bearer ')) {
            bearerToken = authHeader.substring(7);
        } else {
            bearerToken = await getAppOnlyAccessToken();
        }

        if (!bearerToken) {
            return res.status(401).json({
                ok: false,
                error: 'NO_AUTH_TOKEN',
                message: 'กรุณาเข้าสู่ระบบด้วย Microsoft 365 (MSAL) หรือตั้งค่า AZURE_CLIENT_ID / SHAREPOINT_FLOW_WEBHOOK_URL บน Vercel'
            });
        }

        // 4. Execute SharePoint REST API call
        if (action === 'getItems' && listId) {
            const spUrl = `${SITE_URL}/_api/web/lists(guid'${listId}')/items?$top=200&$orderby=Id desc&$expand=AttachmentFiles`;
            const spRes = await fetch(spUrl, {
                headers: {
                    'Authorization': `Bearer ${bearerToken}`,
                    'Accept': 'application/json;odata=nometadata'
                }
            });
            const data = await spRes.json();
            return res.status(spRes.status).json(data);
        }

        if (action === 'createItem' && listId) {
            const spUrl = `${SITE_URL}/_api/web/lists(guid'${listId}')/items`;
            const spRes = await fetch(spUrl, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${bearerToken}`,
                    'Accept': 'application/json;odata=nometadata',
                    'Content-Type': 'application/json;odata=nometadata'
                },
                body: JSON.stringify(req.body.payload || {})
            });
            const data = await spRes.json();
            return res.status(spRes.status).json(data);
        }

        if (action === 'updateItem' && listId && itemId) {
            const spUrl = `${SITE_URL}/_api/web/lists(guid'${listId}')/items(${itemId})`;
            const spRes = await fetch(spUrl, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${bearerToken}`,
                    'Accept': 'application/json;odata=nometadata',
                    'Content-Type': 'application/json;odata=nometadata',
                    'IF-MATCH': '*',
                    'X-HTTP-Method': 'MERGE'
                },
                body: JSON.stringify(req.body.payload || {})
            });
            return res.status(spRes.status).json({ ok: spRes.ok });
        }

        if (action === 'deleteItem' && listId && itemId) {
            const spUrl = `${SITE_URL}/_api/web/lists(guid'${listId}')/items(${itemId})`;
            const spRes = await fetch(spUrl, {
                method: 'POST',
                headers: {
                    'Authorization': `Bearer ${bearerToken}`,
                    'IF-MATCH': '*',
                    'X-HTTP-Method': 'DELETE'
                }
            });
            return res.status(spRes.status).json({ ok: spRes.ok });
        }

        return res.status(400).json({ ok: false, error: 'INVALID_ACTION' });
    } catch (err) {
        return res.status(500).json({ ok: false, error: err.message });
    }
};
