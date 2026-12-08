module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type, x-xampli-key');

  if (req.method === 'OPTIONS') {
    return res.status(200).end();
  }

  if (req.method !== 'POST') {
    return res.status(405).json({ error: 'Method not allowed' });
  }

  if (req.headers['x-xampli-key'] !== process.env.XAMPLI_API_KEY) {
    return res.status(401).json({ error: 'Unauthorized' });
  }

  const body = req.body;
  const crypto = require('crypto');

  try {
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

    const tokenData = await tokenRes.json();
    if (!tokenData.access_token) {
      return res.status(500).json({ error: 'Token fetch failed', detail: tokenData });
    }

    const access_token = tokenData.access_token;
    const siteId = process.env.SHAREPOINT_SITE_ID;
    const graphBase = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists`;
    const submissionId = crypto.randomUUID();

    // Core fields — these columns must exist in SharePoint
    const coreFields = {
      Title: submissionId,
      SubmissionId: submissionId,
      CohortId: body.cohortId,
      TenantId: body.tenantId,
      FirstName: body.firstName,
      LastName: body.lastName,
      JobTitle: body.jobTitle,
      Organisation: body.organisation,
      Email: body.email,
      ConsentGiven: body.consent,
      SubmittedAt: new Date().toISOString()
    };

    // Extended fields — written separately so a missing column doesn't block submission
    // Column names must match SharePoint exactly (case-sensitive)
    const toNum = v => { const n = parseFloat(v); return isNaN(n) ? null : n; };
    const extendedFields = {
      Sector: body.sector,
      OrgSize: body.orgSize,
      AIStage: body.aiStage,
      AIConfidence: toNum(body.aiConfidence),
      AIExistingUse: body.aiExistingUse,
      ChallengeDescription: body.challengeDescription,
      ChallengeWhyItMatters: body.challengeWhyItMatters,
      OutcomeCategory: body.outcomeCategory,
      Metric: body.metric,
      BaselineKnown: body.baselineKnown,
      Baseline: body.baseline,
      Target: body.target,
      WorkshopQuestion: body.workshopQuestion,
      WorkshopContext: body.workshopContext
    };

    const subRes = await fetch(`${graphBase}/XampliSubmissions/items`, {
      method: 'POST',
      headers: {
        'Authorization': `Bearer ${access_token}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ fields: coreFields })
    });

    if (!subRes.ok) {
      const err = await subRes.json();
      return res.status(500).json({ error: 'Submission write failed', detail: err });
    }

    // Try to patch extended fields — log failures but don't block the submission
    const subData = await subRes.json();
    const itemId = subData.id;
    if (itemId) {
      try {
        const patchRes = await fetch(`${graphBase}/XampliSubmissions/items/${itemId}/fields`, {
          method: 'PATCH',
          headers: {
            'Authorization': `Bearer ${access_token}`,
            'Content-Type': 'application/json'
          },
          body: JSON.stringify(extendedFields)
        });
        if (!patchRes.ok) {
          const patchErr = await patchRes.json();
          const msg = patchErr?.error?.message || '';
          const inner = patchErr?.error?.innerError?.message || '';
          console.error('Extended fields patch failed:', patchErr?.error?.code, '|', msg, '|', inner);
        }
      } catch (patchEx) {
        console.error('Extended fields patch exception:', patchEx.message);
      }
    }

    for (const [code, value] of Object.entries(body.readiness || {})) {
      await fetch(`${graphBase}/XampliReadinessResponses/items`, {
        method: 'POST',
        headers: {
          'Authorization': `Bearer ${access_token}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify({
          fields: {
            Title: `${submissionId}-${code}`,
            SubmissionId: submissionId,
            CohortId: body.cohortId,
            TenantId: body.tenantId,
            QuestionCode: code,
            Score: value === null ? null : value,
            NotSure: value === null
          }
        })
      });
    }

    return res.status(200).json({ success: true, submissionId });

  } catch (err) {
    return res.status(500).json({ error: 'Submission failed', detail: err.message });
  }
};
