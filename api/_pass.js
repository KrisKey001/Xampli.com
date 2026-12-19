// Shared helpers for the workshop access pass and failed-attempt limiting.
// The leading underscore keeps Vercel from exposing this file as an API route.
const crypto = require('crypto');

const PASS_TTL_MS = 12 * 60 * 60 * 1000; // pass is valid for 12 hours

function hmac(secret, msg) {
  return crypto.createHmac('sha256', secret).update(msg).digest('hex');
}

// Constant-time comparison that does not leak length.
function safeEqual(a, b) {
  const ha = crypto.createHash('sha256').update(String(a)).digest();
  const hb = crypto.createHash('sha256').update(String(b)).digest();
  return crypto.timingSafeEqual(ha, hb);
}

function issuePass(secret) {
  const exp = Date.now() + PASS_TTL_MS;
  return { token: `${exp}.${hmac(secret, String(exp))}`, exp };
}

function checkPass(token, secret) {
  if (!secret || typeof token !== 'string') return false;
  const [expStr, sig] = token.split('.');
  const exp = Number(expStr);
  if (!sig || !Number.isFinite(exp) || exp < Date.now()) return false;
  return safeEqual(sig, hmac(secret, expStr));
}

// Failed-attempt limiter. In-memory, so it is per serverless instance:
// good against casual guessing, not a substitute for a Vercel Firewall rate-limit rule.
const failures = new Map();
const WINDOW_MS = 10 * 60 * 1000;

function isBlocked(key, max) {
  const rec = failures.get(key);
  if (!rec) return false;
  if (Date.now() - rec.start > WINDOW_MS) { failures.delete(key); return false; }
  return rec.n >= max;
}

function recordFailure(key) {
  const now = Date.now();
  const rec = failures.get(key);
  if (!rec || now - rec.start > WINDOW_MS) failures.set(key, { n: 1, start: now });
  else rec.n += 1;
  if (failures.size > 5000) {
    for (const [k, v] of failures) if (now - v.start > WINDOW_MS) failures.delete(k);
  }
}

function clientIp(req) {
  const fwd = String(req.headers['x-forwarded-for'] || '').split(',')[0].trim();
  return fwd || (req.socket && req.socket.remoteAddress) || 'unknown';
}

module.exports = { safeEqual, issuePass, checkPass, isBlocked, recordFailure, clientIp };
