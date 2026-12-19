const { safeEqual, issuePass, isBlocked, recordFailure, clientIp } = require('./_pass');

// Checks the shared workshop access code and, if correct, returns a signed
// pass that submit-workshop.js requires. The code itself never reaches the browser.
module.exports = async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store');
  if (req.method !== 'POST') return res.status(405).json({ error: 'Method not allowed' });

  const expected = process.env.WORKSHOP_ACCESS_CODE;
  const secret = process.env.WORKSHOP_TOKEN_SECRET;
  if (!expected || !secret) {
    console.error('verify-code: WORKSHOP_ACCESS_CODE or WORKSHOP_TOKEN_SECRET is not set');
    return res.status(500).json({ error: 'Access is not set up yet. Please contact hello@xampli.com.' });
  }

  const key = 'verify:' + clientIp(req);
  if (isBlocked(key, 10)) {
    return res.status(429).json({ error: 'Too many attempts. Please wait a few minutes and try again.' });
  }

  const body = req.body && typeof req.body === 'object' ? req.body : {};
  const code = typeof body.code === 'string' ? body.code.trim() : '';

  // Ignore spaces and stray quote marks around the saved value (easy to add by accident in a dashboard).
  const expectedClean = expected.trim().replace(/^["']+|["']+$/g, '').trim();

  if (!code || code.length > 100 || !safeEqual(code.toLowerCase(), expectedClean.toLowerCase())) {
    recordFailure(key);
    // Lengths only, never the code itself: shows a stray space or a typo without exposing the value.
    console.error(`verify-code mismatch: typed ${code.length} characters, saved code is ${expectedClean.length} characters`);
    return res.status(401).json({ error: 'That code is not right. Please check your invitation and try again.' });
  }

  const { token, exp } = issuePass(secret);
  return res.status(200).json({ success: true, token, exp });
};
