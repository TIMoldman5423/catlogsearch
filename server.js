// Hosted wrapper for the catalogue search page.
// What this server does: login, terms acceptance, serves the page, counts catalogue loads.
// What it never does: receive, store or serve any catalogue (PDF or lot data). Parsing happens in the user's browser.
const express = require('express');
const cookieSession = require('cookie-session');
const bcrypt = require('bcryptjs');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');

const readOpt = f => { try { return fs.readFileSync(path.join(__dirname, f), 'utf8').trim(); } catch (e) { return ''; } };
const CUSTOM_TERMS = readOpt('terms.html');      // optional: replaces the default terms list (HTML <ol>)
const TERMS_INTRO = readOpt('terms-intro.txt');  // optional: replaces the sentence above the terms
const INVITE_TAIL = readOpt('invite.txt');       // optional: replaces the closing paragraphs of the invitation email
const TERMS_VERSION = CUSTOM_TERMS ? require('crypto').createHash('sha1').update(CUSTOM_TERMS + TERMS_INTRO).digest('hex').slice(0, 10) : '2026-12-03';
const SCHEMA = (process.env.DB_SCHEMA || 'public').trim();
if (!/^[a-z_][a-z0-9_]*$/.test(SCHEMA)) throw new Error('DB_SCHEMA must be lower-case letters, digits and underscores');
const APP_VERSION = '1.0.0';
const NAME = process.env.APP_NAME || 'Wine Auction Search';
const PROD = process.env.NODE_ENV === 'production';

// ── Word document for "Invite a list" ───────────────────────────────────────
// A .docx is a zip of a few XML files; built here so no extra package is needed.
const SERVER_VERSION = '2026-12-08 invite-list-v1';
const CRC = Array.from({length: 256}, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
const crc32 = b => { let c = 0xffffffff; for (const x of b) c = CRC[(c ^ x) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
function zip(files) {
  const parts = [], dir = []; let at = 0;
  for (const [name, text] of files) {
    const n = Buffer.from(name), d = Buffer.from(text, 'utf8'), crc = crc32(d);
    const h = Buffer.alloc(30); h.writeUInt32LE(0x04034b50, 0); h.writeUInt16LE(20, 4); h.writeUInt16LE(0x21, 12); h.writeUInt32LE(crc, 14); h.writeUInt32LE(d.length, 18); h.writeUInt32LE(d.length, 22); h.writeUInt16LE(n.length, 26);
    const c = Buffer.alloc(46); c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(20, 4); c.writeUInt16LE(20, 6); c.writeUInt16LE(0x21, 14); c.writeUInt32LE(crc, 16); c.writeUInt32LE(d.length, 20); c.writeUInt32LE(d.length, 24); c.writeUInt16LE(n.length, 28); c.writeUInt32LE(at, 42);
    parts.push(h, n, d); dir.push(c, n); at += 30 + n.length + d.length;
  }
  const cd = Buffer.concat(dir), end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(files.length, 8); end.writeUInt16LE(files.length, 10); end.writeUInt32LE(cd.length, 12); end.writeUInt32LE(at, 16);
  return Buffer.concat([...parts, cd, end]);
}
const xml = s => String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
function invitationDocx(title, intro, people) {
  const links = [];
  const run = (t, extra) => `<w:r><w:rPr>${extra || ''}</w:rPr><w:t xml:space="preserve">${xml(t)}</w:t></w:r>`;
  const para = (inner, after) => `<w:p><w:pPr><w:spacing w:after="${after == null ? 120 : after}"/></w:pPr>${inner}</w:p>`;
  const body = [para(run(title, '<w:b/><w:sz w:val="32"/>')), ...intro.map(t => para(run(t)))];
  for (const p of people) {
    if (p.name) body.push(para(run(p.name, '<w:b/>'), 0));
    body.push(para(run(p.email, p.name ? '' : '<w:b/>'), 0));
    if (p.url) { links.push(p.url); body.push(para(`<w:hyperlink r:id="rId${links.length}">${run(p.url, '<w:color w:val="0563C1"/><w:u w:val="single"/>')}</w:hyperlink>`, 240)); }
    else body.push(para(run(p.note, '<w:i/>'), 240));
  }
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  return zip([
    ['[Content_Types].xml', head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'],
    ['_rels/.rels', `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="word/document.xml"/></Relationships>`],
    ['word/_rels/document.xml.rels', `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${links.map((u, i) => `<Relationship Id="rId${i + 1}" Type="${rel}/hyperlink" Target="${xml(u)}" TargetMode="External"/>`).join('')}</Relationships>`],
    ['word/document.xml', `${head}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${rel}"><w:body>${body.join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>`]
  ]);
}
// Takes "Name <a@b.com>, c@d.com" or one per line
function parseList(text) {
  const out = new Map(), re = /(?:"?([^<>,;\n"]*?)"?\s*<\s*([^<>\s,;]+@[^<>\s,;]+\.[^<>\s,;]+)\s*>)|([^<>\s,;]+@[^<>\s,;]+\.[^<>\s,;]+)/g;
  let m; while ((m = re.exec(String(text || '')))) { const email = (m[2] || m[3]).toLowerCase(); if (!out.has(email)) out.set(email, {email, name: (m[1] || '').trim()}); }
  return [...out.values()];
}

// What app file is this deployment serving? Printed in the deploy log and shown on the admin page.
function appInfo() {
  try {
    const t = fs.readFileSync(path.join(__dirname, 'app', 'index.html'), 'utf8');
    const m = t.match(/Version ([^<"]{3,60})</);
    return {version: m ? m[1].trim() : '(no version line in file)', bytes: Buffer.byteLength(t), sha: require('crypto').createHash('sha1').update(t).digest('hex').slice(0, 8)};
  } catch (e) { return {version: '(app/index.html not found)', bytes: 0, sha: '-'}; }
}
const STARTED = new Date();

function makeApp(pool) {
  const app = express();
  // Express 4 never answers when an async handler throws (the browser shows a blank page), so catch and report it
  ['get', 'post'].forEach(m => { const orig = app[m].bind(app); app[m] = (path, ...hs) => orig(path, ...hs.map(h => (h.length > 3 || typeof h !== 'function') ? h : (req, res, next) => { try { const r = h(req, res, next); if (r && r.catch) r.catch(next); } catch (e) { next(e); } })); });
  app.set('trust proxy', 1);
  app.disable('x-powered-by');
  app.use(express.urlencoded({extended: false, limit: '20kb'}));
  app.use(express.json({limit: '4kb'}));
  if (PROD && !process.env.SESSION_SECRET) throw new Error('SESSION_SECRET is required in production');
  app.use(cookieSession({name: 'ws', keys: [process.env.SESSION_SECRET || 'dev-only-secret'], maxAge: 14 * 864e5, httpOnly: true, sameSite: 'lax', secure: PROD}));
  app.use((req, res, next) => {
    res.set({'X-Content-Type-Options': 'nosniff', 'X-Frame-Options': 'DENY', 'Referrer-Policy': 'same-origin', 'Cache-Control': 'no-store', 'X-Robots-Tag': 'noindex, nofollow'});
    next();
  });

  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]));
  const q = (sql, p) => pool.query(sql, p).then(r => r.rows);
  const log = (uid, kind, detail) => q('insert into events (user_id, kind, detail) values ($1,$2,$3)', [uid, kind, JSON.stringify(detail || {})]).catch(e => console.error('log failed', e.message));

  // ── page shell ──────────────────────────────────────────────────────────────
  const page = (title, body, wide) => `<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex"><title>${esc(title)}</title><style>
  body{margin:0;background:#0b0a08;color:#e8e2d4;font:14px/1.6 Georgia,serif;display:flex;justify-content:center;padding:40px 16px}
  .box{width:100%;max-width:${wide ? '920px' : '420px'}}h1{font-weight:400;color:#c9a84c;font-size:22px;margin:0 0 4px}h2{font-weight:400;color:#c9a84c;font-size:16px;margin:28px 0 8px}
  .sub{color:#8a8372;font-size:12px;letter-spacing:.12em;text-transform:uppercase;margin-bottom:24px}
  label{display:block;font-size:11px;letter-spacing:.1em;text-transform:uppercase;color:#8a8372;margin:14px 0 4px}
  input[type=email],input[type=password],input[type=text]{width:100%;box-sizing:border-box;background:#14120e;border:1px solid #3a3426;color:#e8e2d4;padding:10px;font:inherit}
  button,.btn{background:#c9a84c;color:#0b0a08;border:0;padding:10px 18px;font:inherit;cursor:pointer;margin-top:18px;text-decoration:none;display:inline-block}
  button.sec{background:none;border:1px solid #3a3426;color:#c9a84c;margin:0;padding:4px 10px;font-size:12px}
  .err{background:#3a1a1a;border:1px solid #7a2c2c;padding:8px 12px;margin:12px 0}.ok{background:#1b2a1b;border:1px solid #2f5a2f;padding:8px 12px;margin:12px 0;word-break:break-all}
  table{width:100%;border-collapse:collapse;font-size:12px}th{text-align:left;color:#8a8372;font-weight:400;border-bottom:1px solid #3a3426;padding:6px}td{padding:6px;border-bottom:1px solid #221f17}
  .terms{background:#14120e;border:1px solid #3a3426;padding:6px 20px;margin:12px 0}.terms li{margin:8px 0}a{color:#c9a84c}.muted{color:#8a8372;font-size:12px}form.inl{display:inline}
  </style></head><body><div class="box">${body}</div></body></html>`;

  // ── auth helpers ────────────────────────────────────────────────────────────
  const fails = new Map(); // ip|email -> {n, until}
  const lockKey = (req, email) => req.ip + '|' + String(email).toLowerCase();
  const locked = k => { const f = fails.get(k); return f && f.n >= 5 && f.until > Date.now(); };
  const noteFail = k => { const f = fails.get(k); if (!f || f.until < Date.now()) fails.set(k, {n: 1, until: Date.now() + 15 * 60e3}); else f.n++; };

  const needLogin = async (req, res, next) => {
    if (!req.session.uid) return res.redirect('/login');
    const u = (await q('select * from users where id=$1', [req.session.uid]))[0];
    if (!u || u.status !== 'active') { req.session = null; return res.redirect('/login?e=disabled'); }
    req.user = u; next();
  };
  const needTerms = (req, res, next) => (req.user.terms_version === TERMS_VERSION ? next() : res.redirect('/terms'));
  const needAdmin = (req, res, next) => (req.user.role === 'admin' ? next() : res.status(403).send(page('Not allowed', '<h1>Not allowed</h1>')));
  const sameOrigin = (req, res, next) => {
    const o = req.get('origin'), site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') return res.status(403).end();
    if (o && o !== 'null') { let h; try { h = new URL(o).host; } catch (e) { return res.status(403).end(); } if (h !== req.get('host')) return res.status(403).end(); }
    next();
  };
  const passOk = p => typeof p === 'string' && p.length >= 10 && p.length <= 200;

  // ── login / logout ──────────────────────────────────────────────────────────
  app.get('/login', (req, res) => {
    const msg = {disabled: 'This account is not active.', bad: 'Email or password not recognised.', lock: 'Too many attempts. Try again in 15 minutes.', done: 'Password set. Please sign in.'}[req.query.e];
    res.send(page('Sign in', `<h1>${esc(NAME)}</h1><div class="sub">Sign in</div>${msg ? `<div class="${req.query.e === 'done' ? 'ok' : 'err'}">${msg}</div>` : ''}
      <form method="post" action="/login"><label>Email</label><input type="email" name="email" required autofocus><label>Password</label><input type="password" name="password" required><button>Sign in</button></form>
      <p class="muted" style="margin-top:28px">Access is by invitation only.</p>`));
  });
  app.post('/login', sameOrigin, async (req, res) => {
    const email = String(req.body.email || '').trim().toLowerCase(), k = lockKey(req, email);
    if (locked(k)) return res.redirect('/login?e=lock');
    const u = (await q('select * from users where email=$1', [email]))[0];
    const good = u && u.pw_hash && await bcrypt.compare(String(req.body.password || ''), u.pw_hash);
    if (!good || u.status !== 'active') { noteFail(k); await log(u && u.id, 'login_failed', {email}); return res.redirect('/login?e=' + (good ? 'disabled' : 'bad')); }
    fails.delete(k);
    req.session = {uid: u.id};
    await q('update users set last_login=now() where id=$1', [u.id]);
    await log(u.id, 'login', {});
    res.redirect('/');
  });
  app.post('/logout', sameOrigin, (req, res) => { req.session = null; res.redirect('/login'); });

  // ── invitation: set a password from a one-time link ─────────────────────────
  const findInvite = async t => (await q("select * from users where invite_hash=$1 and invite_expires > now()", [crypto.createHash('sha256').update(String(t)).digest('hex')]))[0];
  app.get('/invite/:t', async (req, res) => {
    const u = await findInvite(req.params.t);
    if (!u) return res.status(404).send(page('Invitation', '<h1>Invitation not valid</h1><p>This link has expired or was already used. Ask for a new one.</p>'));
    res.send(page('Set password', `<h1>${esc(NAME)}</h1><div class="sub">Welcome</div><p>Choose a password for <b>${esc(u.email)}</b> (10 characters or more).</p>
      <form method="post"><label>Password</label><input type="password" name="password" minlength="10" required autofocus><label>Repeat password</label><input type="password" name="again" minlength="10" required><button>Save password</button></form>`));
  });
  app.post('/invite/:t', sameOrigin, async (req, res) => {
    const u = await findInvite(req.params.t);
    if (!u) return res.status(404).send(page('Invitation', '<h1>Invitation not valid</h1>'));
    if (!passOk(req.body.password) || req.body.password !== req.body.again) return res.status(400).send(page('Set password', '<h1>Passwords</h1><div class="err">They must match and be at least 10 characters.</div><a href="">Try again</a>'));
    await q('update users set pw_hash=$1, invite_hash=null, invite_expires=null where id=$2', [await bcrypt.hash(req.body.password, 11), u.id]);
    await log(u.id, 'password_set', {});
    res.redirect('/login?e=done');
  });

  // ── terms ───────────────────────────────────────────────────────────────────
  const termsHtml = CUSTOM_TERMS || `<ol>
    <li>I have my own account with the auction house and I download each catalogue myself from my own account.</li>
    <li>This tool does not connect to, copy from or collect anything from the auction house's website. It only reads the catalogue file I give it, on my own computer.</li>
    <li>Catalogue contents stay in my browser. They are not sent to this service and are not stored on it.</li>
    <li>I will use the catalogues for my own bidding decisions only and will not share, republish or sell catalogue contents or any list made from them.</li>
    <li>This tool is independent. It is not affiliated with, endorsed by or connected to any auction house. Guide prices are the catalogue's, not current bids, and I check everything on the auction house's own site before bidding.</li>
    <li>I accept that access can be withdrawn at any time, and that this service records my sign-ins and how many lots each catalogue I load contains, but not the lots themselves.</li></ol>`;
  app.get('/terms', needLogin, (req, res) => res.send(page('Terms of use', `<h1>Terms of use</h1><div class="sub">Please read and accept</div><p>${esc(TERMS_INTRO || 'This tool works with catalogues from an auction house that has strict rules about the use of its content. These terms are here so that we respect all of them. You cannot continue until you accept.')}</p><div class="terms">${termsHtml}</div>
    <form method="post" action="/terms"><label style="text-transform:none;letter-spacing:0;font-size:14px;color:#e8e2d4"><input type="checkbox" name="agree" value="1" required> I have read and accept these terms</label><button>Continue</button></form>`)));
  app.post('/terms', sameOrigin, needLogin, async (req, res) => {
    if (req.body.agree !== '1') return res.redirect('/terms');
    await q('update users set terms_version=$1, terms_at=now() where id=$2', [TERMS_VERSION, req.user.id]);
    await log(req.user.id, 'terms_accepted', {version: TERMS_VERSION});
    res.redirect('/');
  });

  // ── the app ─────────────────────────────────────────────────────────────────
  const APP_FILE = path.join(__dirname, 'app', 'index.html');
  // PDF.js worker served as a real same-origin file (Safari can refuse a worker built from a blob: address)
  app.get('/pdf.worker.js', needLogin, (req, res) => {
    const m = fs.readFileSync(APP_FILE, 'utf8').match(/<script id="pdfjs-worker" type="text\/plain">([\s\S]*?)<\/script>/);
    if (!m) return res.status(404).end();
    res.type('text/javascript').send(m[1]);
  });
  app.get('/', needLogin, needTerms, (req, res) => {
    const inject = `<script>window.HOSTED=${JSON.stringify({email: req.user.email, version: APP_VERSION}).replace(/</g, '\\u003c')};</script>`;
    res.type('html').send(fs.readFileSync(APP_FILE, 'utf8').replace('</head>', inject + '</head>'));
  });
  const KINDS = new Set(['catalogue_loaded']);
  app.post('/api/event', sameOrigin, needLogin, needTerms, async (req, res) => {
    const {kind, detail} = req.body || {};
    if (!KINDS.has(kind)) return res.status(400).end();
    const d = detail || {};
    await log(req.user.id, kind, {code: String(d.code || '').slice(0, 60), lots: Math.min(Math.max(+d.lots || 0, 0), 100000), matched: !!d.matched});
    res.status(204).end();
  });
  app.get('/healthz', (req, res) => res.send('ok'));

  // ── admin ───────────────────────────────────────────────────────────────────
  app.get('/admin', needLogin, needTerms, needAdmin, async (req, res) => {
    const users = await q('select * from users order by created_at, id');
    const cnt = {}; (await q("select user_id from events where kind='catalogue_loaded'")).forEach(r => cnt[r.user_id] = (cnt[r.user_id] || 0) + 1);
    users.forEach(u => u.loads = cnt[u.id] || 0);
    const ev = await q(`select e.at, u.email, e.kind, e.detail from events e left join users u on u.id=e.user_id order by e.id desc limit 80`);
    const fmtD = d => new Date(d).toLocaleDateString('en-AU', {timeZone: 'Australia/Melbourne', day: 'numeric', month: 'short'});
    const statusOf = u => {
      if (u.status === 'disabled') return '<b style="color:#c46">Disabled</b>';
      if (u.last_login) return '<b style="color:#6c6">Active</b>';
      if (!u.pw_hash) return u.invite_expires && new Date(u.invite_expires) > new Date()
        ? `<b style="color:#c9a84c">Pending</b><div class="muted">invited${u.invited_at ? ' ' + fmtD(u.invited_at) : ''}, link not used yet, expires ${fmtD(u.invite_expires)}</div>`
        : '<b style="color:#c46">Invite expired</b><div class="muted">press New link</div>';
      return '<b style="color:#c9a84c">Pending</b><div class="muted">password set, not signed in yet</div>';
    };
    const fmt = d => d ? new Date(d).toLocaleString('en-AU', {timeZone: 'Australia/Melbourne'}) : '—';
    const flash = req.session.flash; req.session.flash = null;
    res.send(page('Admin', `<h1>Admin</h1><div class="sub"><a href="/">Open the app</a></div>${flash ? `<div class="ok">${flash}</div>` : ''}
      <h2>Invite someone</h2><form method="post" action="/admin/invite"><label>Email</label><input type="email" name="email" required><button>Create invitation link</button></form>
      <p class="muted">You send the link yourself. It works once and expires in 7 days.</p>
      <h2>Invite a list</h2><form method="post" action="/admin/invite-list"><label>Email addresses (commas or one per line; "Name &lt;email&gt;" is fine)</label><textarea name="list" rows="6" style="width:100%;box-sizing:border-box;background:#14120e;color:#e8e2d0;border:1px solid #2c281f;padding:10px;font:inherit" required></textarea><button>Create invitations (Word document)</button></form>
      <p class="muted">Downloads a Word file with each person's link. People who already have a password are listed without one. Anyone still pending gets a new link, which cancels their earlier one. Reload this page afterwards to update the list below.</p>
      <h2>People</h2><table><tr><th>Email</th><th>Role</th><th>Status</th><th>Terms</th><th>Last sign-in</th><th>Catalogues loaded</th><th></th></tr>
      ${users.map(u => `<tr><td>${esc(u.email)}</td><td>${u.role}</td><td>${statusOf(u)}</td><td>${u.terms_at ? fmt(u.terms_at) : '—'}</td><td>${fmt(u.last_login)}</td><td>${u.loads}</td><td>
        ${u.id === req.user.id ? '' : `<form class="inl" method="post" action="/admin/status"><input type="hidden" name="id" value="${u.id}"><input type="hidden" name="to" value="${u.status === 'active' ? 'disabled' : 'active'}"><button class="sec">${u.status === 'active' ? 'Disable' : 'Enable'}</button></form>
        <form class="inl" method="post" action="/admin/invite"><input type="hidden" name="email" value="${esc(u.email)}"><button class="sec">New link</button></form>`}</td></tr>`).join('')}</table>
      <h2>Deployment</h2><p class="muted">App file: <b>${esc(appInfo().version)}</b> · ${appInfo().bytes.toLocaleString()} bytes · fingerprint ${esc(appInfo().sha)} · server started ${fmt(STARTED)} · terms ${esc(TERMS_VERSION)} · server file ${esc(SERVER_VERSION)}</p>
      <h2>Recent activity</h2><table><tr><th>When</th><th>Who</th><th>What</th><th>Detail</th></tr>
      ${ev.map(e => `<tr><td>${fmt(e.at)}</td><td>${esc(e.email || '—')}</td><td>${esc(e.kind)}</td><td>${esc(typeof e.detail === 'string' ? e.detail : JSON.stringify(e.detail))}</td></tr>`).join('')}</table>`, true));
  });
  app.post('/admin/invite', sameOrigin, needLogin, needTerms, needAdmin, async (req, res) => {
    const email = String(req.body.email || '').trim().toLowerCase();
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) { req.session.flash = 'That does not look like an email address.'; return res.redirect('/admin'); }
    const tok = crypto.randomBytes(24).toString('base64url');
    const h = crypto.createHash('sha256').update(tok).digest('hex');
    const ex = (await q('select id from users where email=$1', [email]))[0];
    if (ex) await q("update users set invite_hash=$1, invite_expires=now()+interval '7 days', invited_at=now() where id=$2", [h, ex.id]);
    else await q("insert into users (email, role, status, invite_hash, invite_expires, invited_at) values ($1,'user','active',$2, now()+interval '7 days', now())", [email, h]);
    await log(req.user.id, 'invited', {email});
    const base = process.env.PUBLIC_URL || (req.protocol + '://' + req.get('host'));
    const url = base + '/invite/' + tok;
    const subject = `Your invitation to ${NAME}`;
    const mail = `Hello,\n\nYou are invited to use ${NAME}.\n\n1. Open this link and choose a password (10 characters or more). The link works once and expires in 7 days:\n${url}\n\n2. Then sign in at ${base} with this email address and your password.\n\n${INVITE_TAIL || `The first time you sign in you will be asked to read and accept our terms of use. This tool works with catalogues from an auction house that has strict rules about the use of its content, and we want to make sure we respect all of them. Please read the terms carefully; you cannot use the tool until you accept them.\n\nYou will need to download your own catalogues from the auction house and drag them onto the page. Nothing from the catalogues is sent to or stored on the server.`}\n`;
    req.session.flash = `Invitation created for ${esc(email)}. <a class="btn" style="margin:8px 0" href="mailto:${esc(encodeURIComponent(email))}?subject=${esc(encodeURIComponent(subject))}&body=${esc(encodeURIComponent(mail))}">Email the invitation</a><br>Or copy the link (shown once): ${esc(url)}`;
    res.redirect('/admin');
  });
  app.post('/admin/invite-list', sameOrigin, needLogin, needTerms, needAdmin, async (req, res) => {
    const list = parseList(req.body.list).slice(0, 100);
    if (!list.length) { req.session.flash = 'No email addresses found in that list.'; return res.redirect('/admin'); }
    const base = process.env.PUBLIC_URL || (req.protocol + '://' + req.get('host'));
    for (const p of list) {
      const ex = (await q('select id, pw_hash, status from users where email=$1', [p.email]))[0];
      if (ex && (ex.pw_hash || ex.status !== 'active')) { p.note = ex.status !== 'active' ? 'Disabled. No link created.' : 'Already registered. No link created.'; continue; }
      const tok = crypto.randomBytes(24).toString('base64url');
      const h = crypto.createHash('sha256').update(tok).digest('hex');
      if (ex) await q("update users set invite_hash=$1, invite_expires=now()+interval '7 days', invited_at=now() where id=$2", [h, ex.id]);
      else await q("insert into users (email, role, status, invite_hash, invite_expires, invited_at) values ($1,'user','active',$2, now()+interval '7 days', now())", [p.email, h]);
      await log(req.user.id, 'invited', {email: p.email});
      p.url = base + '/invite/' + tok;
    }
    const day = new Date(Date.now() + 7 * 864e5).toLocaleDateString('en-AU', {timeZone: 'Australia/Melbourne', day: 'numeric', month: 'long', year: 'numeric'});
    const doc = invitationDocx(`${NAME}: invitations`, [
      `Each link works once and expires on ${day}. The person opens it, chooses a password of 10 characters or more, then signs in at ${base} with their email address.`,
      'Send each person only their own link, and delete this document once they are sent.'], list);
    res.set({'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      'Content-Disposition': `attachment; filename="Invitations - ${NAME.replace(/[^A-Za-z0-9 _-]/g, '')}.docx"`, 'Cache-Control': 'no-store'});
    res.send(doc);
  });
  app.post('/admin/status', sameOrigin, needLogin, needTerms, needAdmin, async (req, res) => {
    const id = +req.body.id, to = req.body.to === 'disabled' ? 'disabled' : 'active';
    if (id === req.user.id) return res.redirect('/admin');
    await q('update users set status=$1 where id=$2', [to, id]);
    await log(req.user.id, 'status_changed', {user: id, to});
    res.redirect('/admin');
  });

  app.use((req, res) => res.status(404).send(page('Not found', '<h1>Not found</h1>')));
  app.use((err, req, res, next) => { console.error('[error]', req.method, req.path, err && err.stack || err); res.status(500).send(page('Error', '<h1>Something went wrong</h1>')); });
  return app;
}

async function migrate(pool) {
  if (SCHEMA !== 'public') {
    // the pool is created with search_path set to this schema (see below), so two apps can share one database
    await pool.query(`create schema if not exists "${SCHEMA}"`);
  }
  await pool.query(`create table if not exists users (
    id serial primary key, email text unique not null, pw_hash text, role text not null default 'user', status text not null default 'active',
    invite_hash text, invite_expires timestamptz, terms_version text, terms_at timestamptz, last_login timestamptz, created_at timestamptz not null default now())`);
  await pool.query('alter table users add column if not exists invited_at timestamptz');
  await pool.query(`create table if not exists events (id serial primary key, user_id int, kind text not null, detail text, at timestamptz not null default now())`);
  const email = (process.env.ADMIN_EMAIL || '').trim().toLowerCase(), pw = process.env.ADMIN_PASSWORD || '';
  if (email) {
    const r = await pool.query('select id from users where email=$1', [email]);
    if (!r.rows.length) {
      if (pw.length < 10) throw new Error('ADMIN_PASSWORD must be at least 10 characters');
      await pool.query("insert into users (email, pw_hash, role) values ($1,$2,'admin')", [email, await bcrypt.hash(pw, 11)]);
      console.log('Created admin', email);
    }
  }
}

module.exports = {makeApp, migrate};

if (require.main === module) {
  const {Pool} = require('pg');
  const pool = new Pool({connectionString: process.env.DATABASE_URL, options: SCHEMA !== 'public' ? `-c search_path=${SCHEMA},public` : undefined, ssl: /railway\.internal|localhost/.test(process.env.DATABASE_URL || '') ? false : {rejectUnauthorized: false}});
  migrate(pool).then(() => makeApp(pool).listen(process.env.PORT || 3000, () => { const i = appInfo(); console.log(`[deploy] app/index.html version="${i.version}" bytes=${i.bytes} fingerprint=${i.sha} schema=${SCHEMA} server="${SERVER_VERSION}" started=${STARTED.toISOString()}`); console.log('listening'); })).catch(e => { console.error(e); process.exit(1); });
}
