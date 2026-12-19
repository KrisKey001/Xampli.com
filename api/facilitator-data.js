const { safeEqual, isBlocked, recordFailure, clientIp } = require('./_pass');

module.exports = async function handler(req, res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') return res.status(200).end();
  if (req.method !== 'POST') return res.status(405).end();

  const { action, cohortId, password } = req.body || {};

  // Password check: only FACILITATOR_PASSWORD from Vercel is accepted, and access
  // fails closed if it is not set.
  const expected = process.env.FACILITATOR_PASSWORD;
  if (!expected) return res.status(500).json({ error: 'Facilitator access is not configured' });

  const limitKey = 'facilitator:' + clientIp(req);
  if (isBlocked(limitKey, 10)) {
    return res.status(429).json({ error: 'Too many attempts. Please wait a few minutes and try again.' });
  }
  if (typeof password !== 'string' || !safeEqual(password, expected)) {
    recordFailure(limitKey);
    return res.status(401).json({ error: 'Unauthorised' });
  }

  // Used by the login screen to check the password without loading any data.
  if (action === 'login') return res.status(200).json({ success: true });

  if (!cohortId) return res.status(400).json({ error: 'cohortId required' });

  try {
    // --- Get Microsoft Graph token ---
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
    const token = tokenData.access_token;
    if (!token) return res.status(500).json({ error: 'Failed to get Graph token', detail: tokenData });

    const siteId = process.env.SHAREPOINT_SITE_ID;
    const headers = { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' };

    // --- Fetch submissions for cohort ---
    // Fetch all items and filter in JS (avoids Graph filter issues with custom columns)
    const subsRes = await fetch(
      `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/XampliSubmissions/items?$expand=fields&$top=200`,
      { headers }
    );
    const subsData = await subsRes.json();
    const allSubmissions = (subsData.value || []).map(i => i.fields);
    const submissions = allSubmissions.filter(s => s.CohortId === cohortId);

    if (action === 'data') {
      // Return raw structured data for dashboard
      return res.status(200).json({ success: true, submissions });
    }

    if (action === 'analyse') {
      if (submissions.length === 0) {
        return res.status(200).json({ success: true, briefing: 'No submissions found for this cohort yet.' });
      }

      // --- Fetch readiness responses ---
      const readinessRes = await fetch(
        `https://graph.microsoft.com/v1.0/sites/${siteId}/lists/XampliReadinessResponses/items?$expand=fields&$top=500`,
        { headers }
      );
      const readinessData = await readinessRes.json();
      const readinessItems = (readinessData.value || []).map(i => i.fields).filter(r => r.CohortId === cohortId);

      // Dimension label map
      const DIM_NAMES = {
        SA: 'Strategy Alignment', LO: 'Leadership Ownership', DF: 'Data Foundations',
        TE: 'Technology Enablement', WC: 'Workforce Capability', ES: 'Execution Structure',
        GA: 'Governance Awareness', VR: 'Value Realisation Discipline'
      };
      function dimLabel(code) {
        const prefix = code ? code.replace(/\d+$/, '') : '';
        return DIM_NAMES[prefix] ? `${DIM_NAMES[prefix]} (${code})` : code || 'Unknown';
      }

      // Build prompt
      const participantSummaries = submissions.map((s, idx) => {
        const readiness = readinessItems.filter(r => r.SubmissionId === s.SubmissionId);
        const scores = readiness.map(r => `${dimLabel(r.QuestionCode)}: ${r.Score ?? 'Not sure'}`).join(', ');
        return `Participant ${idx + 1}: ${s.FirstName} ${s.LastName}, ${s.JobTitle} at ${s.Organisation} (${s.Sector}, ${s.OrgSize})
AI Stage: ${s.AIStage} | Confidence: ${s.AIConfidence}/5
Existing AI use: ${s.AIExistingUse || 'None stated'}
Business challenge: ${s.ChallengeDescription || 'Not provided'}
Why it matters: ${s.ChallengeWhyItMatters || 'Not provided'}
Workshop question: ${s.WorkshopQuestion || 'Not provided'}
Readiness scores: ${scores || 'No scores'}`;
      }).join('\n\n---\n\n');

      const prompt = `You are preparing a facilitator briefing for an AI Leadership Workshop.

Cohort: ${cohortId}
Submissions: ${submissions.length}

Here are the participant responses:

${participantSummaries}

Please produce a concise facilitator briefing with the following sections:

## Cohort overview
A 2-3 sentence portrait of this group — sectors, experience levels, where they are on their AI journey.

## Top themes from business challenges
The 3-4 most common challenge types across the group. For each, name the theme and list which participants share it (by first name only).

## Readiness gaps to address
Which Xampli dimensions show the lowest scores across the cohort? What does this suggest about where to focus the session?

## Standout workshop questions
3-4 of the most interesting or representative workshop questions submitted, with a note on why each is worth addressing.

## Facilitator recommendations
3-5 specific suggestions for how to shape the workshop based on this cohort — what to emphasise, what to skip, what tensions or diversity in the room to be aware of.

## Individual flags
Any participants whose profile suggests they may need particular attention — either because they're significantly ahead/behind the group, or because their challenge is unusually specific or sensitive.

Keep the tone practical and direct. This is for an experienced facilitator, not a general audience.`;

      const claudeRes = await fetch('https://api.anthropic.com/v1/messages', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'x-api-key': process.env.ANTHROPIC_API_KEY,
          'anthropic-version': '2023-06-01'
        },
        body: JSON.stringify({
          model: 'claude-opus-4-5',
          max_tokens: 2000,
          messages: [{ role: 'user', content: prompt }]
        })
      });

      const claudeData = await claudeRes.json();
      const briefing = claudeData.content?.[0]?.text || 'Analysis failed — no response from AI.';

      return res.status(200).json({ success: true, briefing, participantCount: submissions.length });
    }

    return res.status(400).json({ error: 'Unknown action' });

  } catch (err) {
    console.error('Facilitator API error:', err);
    return res.status(500).json({ error: err.message });
  }
}
