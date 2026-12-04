const {newDb} = require('pg-mem');
const assert = require('assert');
const http = require('http');
process.env.ADMIN_EMAIL = 'admin@example.com'; process.env.ADMIN_PASSWORD = 'correct horse battery';
const {makeApp, migrate} = require('./server');
(async () => {
  const {Pool} = newDb().adapters.createPg();
  const pool = new Pool(); await migrate(pool);
  const srv = makeApp(pool).listen(0); const port = srv.address().port;
  const jar = {}; 
  const call = (who, method, path, body, hdr = {}) => new Promise((ok, bad) => {
    const data = body ? new URLSearchParams(body).toString() : null;
    const r = http.request({port, method, path, headers: Object.assign({Host: 'localhost:' + port, Cookie: jar[who] || '', ...(data ? {'Content-Type': 'application/x-www-form-urlencoded', 'Content-Length': Buffer.byteLength(data)} : {})}, hdr)}, res => {
      let b = ''; res.on('data', d => b += d); res.on('end', () => { (res.headers['set-cookie'] || []).forEach(c => { const [kv] = c.split(';'); jar[who] = ((jar[who] || '').split('; ').filter(x => x && x.split('=')[0] !== kv.split('=')[0]).concat(kv)).join('; '); }); ok({s: res.statusCode, loc: res.headers.location, b, h: res.headers}); });
    }); r.on('error', bad); if (data) r.write(data); r.end();
  });
  const json = (who, path, obj, hdr = {}) => new Promise(ok => { const d = JSON.stringify(obj); const r = http.request({port, method: 'POST', path, headers: {Host: 'localhost:' + port, 'Content-Type': 'application/json', 'Content-Length': Buffer.byteLength(d), Cookie: jar[who] || '', ...hdr}}, res => { res.resume(); res.on('end', () => ok(res.statusCode)); }); r.write(d); r.end(); });
  const t = (n, f) => f().then(() => console.log('ok  ', n)).catch(e => { console.log('FAIL', n, e.message); process.exitCode = 1; });

  await t('anonymous is sent to login', async () => { const r = await call('a', 'GET', '/'); assert.equal(r.s, 302); assert.equal(r.loc, '/login'); });
  await t('wrong password rejected', async () => { const r = await call('a', 'POST', '/login', {email: 'admin@example.com', password: 'nope nope nope'}); assert.match(r.loc, /e=bad/); });
  await t('admin signs in, must accept terms first', async () => { let r = await call('adm', 'POST', '/login', {email: 'admin@example.com', password: 'correct horse battery'}); assert.equal(r.loc, '/'); r = await call('adm', 'GET', '/'); assert.equal(r.loc, '/terms'); r = await call('adm', 'POST', '/terms', {agree: '1'}); r = await call('adm', 'GET', '/'); assert.equal(r.s, 200); assert.match(r.b, /window\.HOSTED/); assert.match(r.b, /Wine Auction Search/); assert.equal(r.h['cache-control'], 'no-store'); });
  let link;
  await t('admin invites a user', async () => { await call('adm', 'POST', '/admin/invite', {email: 'Friend@Example.com'}); const r = await call('adm', 'GET', '/admin'); const m = r.b.match(/\/invite\/([\w-]+)/); assert.ok(m, 'no link'); link = '/invite/' + m[1]; assert.match(r.b, /friend@example\.com/); assert.match(r.b, /mailto:friend%40example\.com\?subject=/); assert.match(r.b, /Pending/); assert.match(decodeURIComponent(r.b.match(/body=([^"]+)/)[1]), /strict rules about the use of its content/); });
  await t('invited person shows Pending until they sign in', async () => { const r = await call('adm', 'GET', '/admin'); assert.match(r.b, /Pending/); assert.match(r.b, /link not used yet/); });
  await t('non-admin blocked from /admin', async () => { await call('fr', 'GET', link); await call('fr', 'POST', link, {password: 'my long password', again: 'my long password'}); await call('fr', 'POST', '/login', {email: 'friend@example.com', password: 'my long password'}); await call('fr', 'POST', '/terms', {agree: '1'}); const r = await call('fr', 'GET', '/admin'); assert.equal(r.s, 403); });
  await t('invite link is single use', async () => { const r = await call('x', 'GET', link); assert.equal(r.s, 404); });
  await t('short or mismatched password refused', async () => { await call('adm', 'POST', '/admin/invite', {email: 'b@example.com'}); const r = await call('adm', 'GET', '/admin'); const l = r.b.match(/\/invite\/([\w-]+)/)[0]; const x = await call('y', 'POST', l, {password: 'short', again: 'short'}); assert.equal(x.s, 400); });
  await t('user can use the app and event is logged (counts only)', async () => { const r = await call('fr', 'GET', '/'); assert.equal(r.s, 200); const s = await json('fr', '/api/event', {kind: 'catalogue_loaded', detail: {code: 'F27FR024', lots: 550, matched: true, lotsData: 'SECRET'}}, {Origin: 'http://localhost:' + port}); assert.equal(s, 204); const a = await call('adm', 'GET', '/admin'); assert.match(a.b, /Active/); assert.match(a.b, /F27FR024/); assert.ok(!/SECRET/.test(a.b)); });
  await t('cross-site event refused, unknown kind refused', async () => { assert.equal(await json('fr', '/api/event', {kind: 'catalogue_loaded', detail: {}}, {Origin: 'http://evil.example'}), 403); assert.equal(await json('fr', '/api/event', {kind: 'upload_lots', detail: {}}, {Origin: 'http://localhost:' + port}), 400); });
  await t('disabling a user locks them out at once', async () => { const a = await call('adm', 'GET', '/admin'); const id = a.b.match(/name="id" value="(\d+)"/)[1]; await call('adm', 'POST', '/admin/status', {id, to: 'disabled'}); const r = await call('fr', 'GET', '/'); assert.match(r.loc, /login/); const l = await call('fr2', 'POST', '/login', {email: 'friend@example.com', password: 'my long password'}); assert.match(l.loc, /e=disabled/); });
  await t('five bad attempts lock sign-in', async () => { for (let i = 0; i < 5; i++) await call('z', 'POST', '/login', {email: 'admin@example.com', password: 'wrong wrong wrong'}); const r = await call('z', 'POST', '/login', {email: 'admin@example.com', password: 'correct horse battery'}); assert.match(r.loc, /e=lock/); });
  srv.close(); setTimeout(() => process.exit(), 100);
})();
