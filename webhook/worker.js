/**
 * Shahan WhatsApp webhook relay (Cloudflare Worker).
 * Meta cannot call the Apps Script web app directly (it answers with a redirect), so this small relay:
 *  - answers Meta's verification request (GET with hub.challenge),
 *  - checks Meta's signature on each POST,
 *  - forwards the body to the Apps Script web app as {a:"wa_in", key, body} and answers Meta with 200 at once.
 *
 * Worker settings > Variables and secrets:
 *   VERIFY_TOKEN  any text; type the same text in Meta's webhook settings ("Verify token")
 *   APP_SECRET    the Meta app's App secret (App settings > Basic), used to check the signature
 *   GAS_URL       the Apps Script web app URL (…/exec)
 *   WH_KEY        the WH_KEY value from the Apps Script project's Script Properties (made by setupChat)
 */
export default {
  async fetch(req, env, ctx) {
    const url = new URL(req.url);
    if (req.method === 'GET') {
      const ok = url.searchParams.get('hub.mode') === 'subscribe' && url.searchParams.get('hub.verify_token') === env.VERIFY_TOKEN;
      return new Response(ok ? url.searchParams.get('hub.challenge') : 'forbidden', { status: ok ? 200 : 403 });
    }
    if (req.method !== 'POST') return new Response('method', { status: 405 });
    const raw = await req.text();
    if (env.APP_SECRET && !(await signed(raw, req.headers.get('x-hub-signature-256') || '', env.APP_SECRET))) return new Response('signature', { status: 401 });
    let body; try { body = JSON.parse(raw); } catch (e) { return new Response('ok'); }
    ctx.waitUntil(fetch(env.GAS_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ a: 'wa_in', key: env.WH_KEY, body }), redirect: 'follow' }));
    return new Response('ok');
  }
};
async function signed(raw, header, secret) {
  const key = await crypto.subtle.importKey('raw', new TextEncoder().encode(secret), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
  const mac = await crypto.subtle.sign('HMAC', key, new TextEncoder().encode(raw));
  const hex = 'sha256=' + [...new Uint8Array(mac)].map(b => b.toString(16).padStart(2, '0')).join('');
  if (hex.length !== header.length) return false;
  let d = 0; for (let i = 0; i < hex.length; i++) d |= hex.charCodeAt(i) ^ header.charCodeAt(i);
  return d === 0;
}
