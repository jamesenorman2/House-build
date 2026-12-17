import { createHash } from 'node:crypto';
import { unpack } from './data.js';

// Says whether the bundled figures decode, without showing any of them.
export default function handler(req, res) {
  res.setHeader('Cache-Control', 'no-store');
  try {
    const d = unpack();
    res.json({ ok: true, items: d.items.length, sha1: createHash('sha1').update((process.env.APP_DATA || '').trim()).digest('hex') });
  } catch (e) {
    res.statusCode = 500;
    res.json({ ok: false, error: 'Bundled data did not decode.' });
  }
}
