const crypto = require('crypto');
const { checkPass } = require('./_pass');

const COHORTS = ['EO-KE-2027-001'];
const TENANT_ID = 'XAMPLI';

const text = (v, max) => (typeof v === 'string' ? v.trim().slice(0, max) : '');

// Returns { clean } or { field } naming the first invalid field.
function validate(body) {
  if (!body || typeof body !== 'object') return { field: 'body' };
  if (!COHORTS.includes(body.cohortId)) return { field: 'cohortId' };
  if (body.consent !== true) return { field: 'consent' };
  if (body.consentFollowUp !== true) return { field: 'consentFollowUp' };

  const email = text(body.email, 254);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { field: 'email' };
  const firstName = text(body.firstName, 100);
  if (!firstName) return { field: 'firstName' };

  const aiConfidence = body.aiConfidence;
  if (!Number.isInteger(aiConfidence) || aiConfidence < 1 || aiConfidence > 5) return { field: 'aiConfidence' };

  const readiness = {};
  const entries = Object.entries(body.readiness && typeof body.readiness === 'object' ? body.readiness : {});
  if (entries.length > 16) return { field: 'readiness' };
  for (const [k, v] of entries) {
    if (!/^[A-Z]{2}[1-9]$/.test(k)) return { field: 'readiness' };
    if (v !== null && !(Number.isInteger(v) && v >= 1 && v <= 5)) return { field: 'readiness' };
    readiness[k] = v;
  }

  return {
    clean: {
      cohortId: body.cohortId,
      firstName,
      lastName: text(body.lastName, 150),
      jobTitle: text(body.jobTitle, 150),
      organisation: text(body.organisation, 200),
      email,
      sector: text(body.sector, 100),
      orgSize: text(body.orgSize, 50),
      aiStage: text(body.aiStage, 50),
      aiConfidence,
      aiExistingUse: text(body.aiExistingUse, 2000),
      challengeDescription: text(body.challengeDescription, 3000),
      challengeWhyItMatters: text(body.challengeWhyItMatters, 3000),
      outcomeCategory: text(body.outcomeCategory, 100),
      metric: text(body.metric, 300),
      baselineKnown: text(body.baselineKnown, 50),
      baseline: text(body.baseline, 200),
      target: text(body.target, 300),
      workshopQuestion: text(body.workshopQuestion, 3000),
      workshopContext: text(body.workshopContext, 3000),
      consentFollowUp: true, // validated above: submission is rejected unless this was true
      consentQuoting: body.consentQuoting === true,
      readiness
    }
  };
}

module.exports = async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store');
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });

  // The access pass is issued by /api/verify-code after the shared code is entered.
  if (!process.env.WORKSHOP_TOKEN_SECRET) {
    console.error('submit-workshop: WORKSHOP_TOKEN_SECRET is not set');
    return res.status(500).json({ error: 'Submission is not set up yet' });
  }
  if (!checkPass(req.headers['x-workshop-pass'], process.env.WORKSHOP_TOKEN_SECRET)) {
    return res.status(401).json({ error: 'Unauthorized' });
  }

  const checked = validate(req.body);
  if (!checked.clean) return res.status(400).json({ error: 'Invalid submission', field: checked.field });
  const body = checked.clean;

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
      console.error('Token fetch failed:', tokenData.error, tokenData.error_description);
      return res.status(500).json({ error: 'Token fetch failed' });
    }

    const access_token = tokenData.access_token;
    const siteId = process.env.SHAREPOINT_SITE_ID;
    const graphBase = `https://graph.microsoft.com/v1.0/sites/${siteId}/lists`;
    const authHeaders = { 'Authorization': `Bearer ${access_token}`, 'Content-Type': 'application/json' };
    const submissionId = crypto.randomUUID();

    // Core fields: these columns must exist in SharePoint.
    const coreFields = {
      Title: submissionId,
      SubmissionId: submissionId,
      CohortId: body.cohortId,
      TenantId: TENANT_ID,
      FirstName: body.firstName,
      LastName: body.lastName,
      JobTitle: body.jobTitle,
      Organisation: body.organisation,
      Email: body.email,
      ConsentGiven: true,
      SubmittedAt: new Date().toISOString()
    };

    // Extended fields: patched separately so a column problem never blocks a submission.
    // Names are SharePoint internal names (case-sensitive). AIConfidence is a Number column.
    const extendedFields = {
      Sector: body.sector,
      OrgSize: body.orgSize,
      AIStage: body.aiStage,
      AIConfidence: body.aiConfidence,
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

    // Consent flags: Single line of text columns, kept in their own PATCH so a missing
    // column here cannot take the extended fields down with it, and vice versa.
    const consentFields = {
      ConsentFollowUp: body.consentFollowUp ? 'Yes' : 'No',
      ConsentQuoting: body.consentQuoting ? 'Yes' : 'No'
    };

    const subRes = await fetch(`${graphBase}/XampliSubmissions/items`, {
      method: 'POST',
      headers: authHeaders,
      body: JSON.stringify({ fields: coreFields })
    });

    if (!subRes.ok) {
      const err = await subRes.json().catch(() => ({}));
      console.error('Submission write failed:', err?.error?.code, '|', err?.error?.message);
      return res.status(500).json({ error: 'Submission write failed' });
    }

    const subData = await subRes.json();
    const itemId = subData.id;
    if (itemId) {
      for (const [label, fields] of [['Extended fields', extendedFields], ['Consent fields', consentFields]]) {
        try {
          const patchRes = await fetch(`${graphBase}/XampliSubmissions/items/${itemId}/fields`, {
            method: 'PATCH',
            headers: authHeaders,
            body: JSON.stringify(fields)
          });
          if (!patchRes.ok) {
            const patchErr = await patchRes.json().catch(() => ({}));
            console.error(`${label} patch failed:`, patchErr?.error?.code, '|', patchErr?.error?.message);
          }
        } catch (patchEx) {
          console.error(`${label} patch exception:`, patchEx.message);
        }
      }
    }

    // Readiness rows: one Graph $batch call (max 20 per batch) instead of 16 sequential calls.
    // Any row the batch rejects is retried once on its own, and failures are logged.
    const rows = Object.entries(body.readiness).map(([code, value]) => ({
      fields: {
        Title: `${submissionId}-${code}`,
        SubmissionId: submissionId,
        CohortId: body.cohortId,
        TenantId: TENANT_ID,
        QuestionCode: code,
        Score: value === null ? null : value,
        NotSure: value === null
      }
    }));
    const postRow = async (row) => {
      const r = await fetch(`${graphBase}/XampliReadinessResponses/items`, {
        method: 'POST', headers: authHeaders, body: JSON.stringify(row)
      });
      return r.ok;
    };
    let retry = rows;
    try {
      const batchRes = await fetch('https://graph.microsoft.com/v1.0/$batch', {
        method: 'POST',
        headers: authHeaders,
        body: JSON.stringify({
          requests: rows.map((row, n) => ({
            id: String(n + 1),
            method: 'POST',
            url: `/sites/${siteId}/lists/XampliReadinessResponses/items`,
            headers: { 'Content-Type': 'application/json' },
            body: row
          }))
        })
      });
      if (batchRes.ok) {
        const bd = await batchRes.json();
        const okIds = new Set((bd.responses || []).filter(x => x.status >= 200 && x.status < 300).map(x => x.id));
        retry = rows.filter((_, n) => !okIds.has(String(n + 1)));
      } else {
        console.error('Readiness batch failed:', batchRes.status);
      }
    } catch (batchEx) {
      console.error('Readiness batch exception:', batchEx.message);
    }
    for (const row of retry) {
      try {
        if (!(await postRow(row))) console.error('Readiness row failed:', row.fields.QuestionCode);
      } catch (rowEx) {
        console.error('Readiness row exception:', row.fields.QuestionCode, rowEx.message);
      }
    }

    return res.status(200).json({ success: true, submissionId });

  } catch (err) {
    console.error('Submission failed:', err.message);
    return res.status(500).json({ error: 'Submission failed' });
  }
};
