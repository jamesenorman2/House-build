// Vercel build: copy the app template into public/ with no figures in it.
// The figures live in the APP_DATA environment variable and are only sent
// by /api/data after a Google sign-in check.
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
const html = readFileSync(new URL('../app/index.html', import.meta.url), 'utf8').replace('/*DATA*/', '');
mkdirSync(new URL('./public/', import.meta.url), { recursive: true });
writeFileSync(new URL('./public/index.html', import.meta.url), html);
console.log(`public/index.html: ${html.length} bytes`);
