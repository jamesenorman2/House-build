// Check a Google access token and return the signed-in email.
// Same pattern as the other private apps: the browser signs in with Google
// Identity Services and sends the token; the server asks Google who it is.
export class GoogleError extends Error {
  constructor(status, message) { super(message); this.status = status; }
}

const cache = new Map();

export async function verifyGoogleUser(token, clientId) {
  const hit = cache.get(token);
  if (hit && hit.exp > Date.now()) return hit.email;
  const res = await fetch(`https://www.googleapis.com/oauth2/v3/tokeninfo?access_token=${encodeURIComponent(token)}`);
  if (!res.ok) throw new GoogleError(401, 'Google sign-in has expired. Sign in again.');
  const info = await res.json();
  if (clientId && info.aud !== clientId && info.azp !== clientId) throw new GoogleError(401, 'Token was not issued for this app.');
  if (!info.email || info.email_verified === 'false' || info.email_verified === false) throw new GoogleError(401, 'No verified email on this Google account.');
  cache.set(token, { email: info.email, exp: Date.now() + Math.min(Number(info.expires_in || 300), 300) * 1000 });
  return info.email;
}

export const allowedEmails = () =>
  (process.env.ALLOWED_EMAILS || '').split(',').map((s) => s.trim().toLowerCase()).filter(Boolean);
