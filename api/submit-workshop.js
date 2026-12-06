module.exports = async function handler(req, res) {
  // Only allow POST
  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  // Check secret key
  if (req.headers['x-xampli-key'] !== process.env.XAMPLI_API_KEY) {
    return res.status(401).json({ error: 'Unauthorized' });
  }

  const body = req.body;

  try {
    // Get access token from Microsoft
    const tokenRes = await fetch(
      `https://login.microsoftonline.com/${process.env.AZURE_TENANT_ID}/oauth2/v2.0/token`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({
          grant_type: 'client_credentials',
          client_id: process.env.AZURE_CLIENT_ID,
          client_secret: process.env.AZURE_CLIENT_SECRET,
          scope: 'https://graph.microsoft.com/.default'
        })
      }
    );

    const { access_token } = await tokenRes.json();
    const siteId = process.env.SHAREPOINT_SITE_ID;
    const graphBase = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists`;

    // Generate submission ID
    const submissionId = require('crypto').randomUUID();

    // Write to
