import { gunzipSync } from 'node:zlib';
import { verifyGoogleUser, allowedEmails, GoogleError } from '../lib/google.js';

let data;

export default async function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store, private');
  try {
    const m = /^Bearer\s+(.+)$/i.exec(req.headers.authorization || '');
    if (!m) throw new GoogleError(401, 'Sign in with Google first.');
    const email = await verifyGoogleUser(m[1], process.env.GOOGLE_CLIENT_ID);
    const list = allowedEmails();
    if (!list.length) throw new GoogleError(403, 'ALLOWED_EMAILS is not set on the server.');
    if (!list.includes(email.toLowerCase())) throw new GoogleError(403, `${email} is not allowed to see these figures.`);
  } catch (e) {
    res.statusCode = e.status || 401;
    return res.json({ error: e.message });
  }
  data ??= unpack();
  res.json(data);
}

// Defaults were stripped to keep the bundle small; put them back.
export function unpack() {
  // APP_DATA: gzip + base64 of the figures, made by build_vercel.py and kept
  // only in Vercel's environment variables (never in the repository).
  const d = JSON.parse(gunzipSync(Buffer.from((process.env.APP_DATA || '').trim(), 'base64')).toString('utf8'));
  d.items = d.items.map((it) => {
    const x = { approx: false, note: '', ref: '', claim: false, include: true, vat: 0, ...it };
    x.net = Math.round((x.gross - x.vat) * 100) / 100;
    return x;
  });
  return d;
}
