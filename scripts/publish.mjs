// Sends this release to the Sqiril apps list, run by the release workflow after the GitHub release exists. GitHub Actions gives the run
// a signed token that names this repo and tag (OIDC, audience "sqiril-apps"); the list checks it, downloads the zip from the release and
// compares it with release/index-entry.json, so no secret is stored here. The site is the public Sqiril site unless SQIRIL_CLOUD_API names another.
import fs from 'node:fs';

const api = (process.env.SQIRIL_CLOUD_API || 'https://sqiril-copilot-site.akshara-sms.workers.dev').replace(/\/+$/, '');
const { ACTIONS_ID_TOKEN_REQUEST_URL: tokenUrl, ACTIONS_ID_TOKEN_REQUEST_TOKEN: tokenAuth } = process.env;
if (!tokenUrl || !tokenAuth) { console.error('No GitHub Actions token: the workflow needs "permissions: id-token: write".'); process.exit(1); }

const t = await fetch(`${tokenUrl}&audience=sqiril-apps`, { headers: { authorization: `bearer ${tokenAuth}` } });
if (!t.ok) { console.error(`Could not get a GitHub Actions token (${t.status}).`); process.exit(1); }
const { value: token } = await t.json();

const entry = fs.readFileSync(new URL('../release/index-entry.json', import.meta.url), 'utf8');
for (let attempt = 1; ; attempt++) {
  const res = await fetch(`${api}/api/publish`, { method: 'POST', headers: { authorization: `Bearer ${token}`, 'content-type': 'application/json' }, body: entry });
  const body = await res.json().catch(() => ({}));
  if (res.ok) { console.log(body.unchanged ? `${body.id} ${body.version} was already on the apps list.` : `${body.id} ${body.version} is on the apps list (latest: ${body.latest}).`); break; }
  // The release's zip can take a moment to be downloadable; try a few times before giving up.
  if (res.status >= 500 || (res.status === 422 && /could not be downloaded/.test(body.error || ''))) {
    if (attempt < 4) { console.log(`The apps list said: ${body.error || res.status}. Trying again in ${attempt * 10} seconds.`); await new Promise((r) => setTimeout(r, attempt * 10000)); continue; }
  }
  console.error(`The apps list refused this release (${res.status}): ${body.error || 'no reason given'}`);
  process.exit(1);
}
