// Cloudflare Worker: bracket API backed by an Excel workbook in OneDrive (Microsoft Graph).
// Excel file needs a table named "Entries" with headers: Team | PinHash | Picks | Updated
// Worker variables/secrets: CLIENT_ID, REFRESH_TOKEN (secret), FILE_PATH, LOCK_TIME, SALT (secret), TENANT (optional)
const H = { 'content-type': 'application/json', 'access-control-allow-origin': '*',
  'access-control-allow-headers': 'content-type', 'access-control-allow-methods': 'GET,POST,OPTIONS' };
const out = (o, s = 200) => new Response(JSON.stringify(o), { status: s, headers: H });

async function accessToken(env) {
  const r = await fetch(`https://login.microsoftonline.com/${env.TENANT || 'consumers'}/oauth2/v2.0/token`, {
    method: 'POST', headers: { 'content-type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: env.CLIENT_ID, grant_type: 'refresh_token',
      refresh_token: env.REFRESH_TOKEN, scope: 'Files.ReadWrite offline_access' }) });
  const j = await r.json();
  if (!j.access_token) throw new Error('Microsoft sign-in failed: ' + (j.error_description || j.error));
  return j.access_token;
}
const sha = async s => [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)))]
  .map(b => b.toString(16).padStart(2, '0')).join('');

export default {
  async fetch(req, env) {
    if (req.method === 'OPTIONS') return out({});
    try {
      const tok = await accessToken(env);
      const base = `https://graph.microsoft.com/v1.0/me/drive/root:/${env.FILE_PATH}:/workbook/tables/Entries/rows`;
      const g = async (u, o = {}) => {
        const r = await fetch(u, { ...o, headers: { authorization: 'Bearer ' + tok, 'content-type': 'application/json' } });
        if (!r.ok) throw new Error(`Excel error ${r.status}: ${(await r.text()).slice(0, 200)}`);
        return r.status === 204 ? {} : r.json();
      };
      const rows = (await g(base + '?$top=2000')).value.map(r => ({ i: r.index, v: r.values[0] }));
      const locked = Date.now() >= Date.parse(env.LOCK_TIME);

      if (req.method === 'GET') return out({
        locked, lockTime: env.LOCK_TIME, submitted: rows.map(r => String(r.v[0])),
        entries: locked ? rows.map(r => ({ team: String(r.v[0]), picks: JSON.parse(r.v[2] || '{}') })) : undefined });

      const b = await req.json(), team = String(b.team), pin = String(b.pin || '');
      if (pin.length < 4) return out({ error: 'PIN must be at least 4 characters.' });
      const h = 'h' + await sha(env.SALT + team + pin);
      const ex = rows.find(r => String(r.v[0]) === team);
      if (ex && ex.v[1] !== h) return out({ error: 'Wrong PIN for this team.' });
      if (b.action === 'load') return out({ picks: ex ? JSON.parse(ex.v[2] || '{}') : null });
      if (locked) return out({ error: 'Brackets are locked.' });

      const vals = [[team, h, JSON.stringify(b.picks || {}), new Date().toISOString()]];
      if (ex) await g(`${base}/itemAt(index=${ex.i})`, { method: 'PATCH', body: JSON.stringify({ values: vals }) });
      else await g(base + '/add', { method: 'POST', body: JSON.stringify({ values: vals }) });
      return out({ ok: true });
    } catch (e) { return out({ error: String(e.message || e) }, 500); }
  },
};
