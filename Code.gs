// Anisha Collection – Google Apps Script backend (Sheets + Drive). Tabs are created automatically.
// After editing: Deploy > Manage deployments > pencil > Version: New version > Deploy.
const TOKEN = 'Anisha-Customer-786';          // customers' browsers (public)
const ADMIN_TOKEN = 'Anisha-Admin-Panel-786'; // admin only; also the admin login password
const FOLDER = 'Anisha Collection';
const GOOGLE_CLIENT_ID = '220950717669-10utd1aojm2e07nkhi57i8fo8648ius6.apps.googleusercontent.com'; // for 'Continue with Google'
const ADMIN_TYPES = ['site', 'ping', 'allorders', 'status', 'getimg', 'allcustomers', 'allsubs', 'notify', 'allnotifs', 'ad_bl_list', 'ad_bl_save', 'ad_bl_del', 'ad_bl_st', 'ad_cm_list', 'ad_cm_del', 'ad_bl_img', 'ad_au_save'];
const SITE = 'https://anishacollection.atmumbai.workers.dev';

function doGet() { return ContentService.createTextOutput(readSite()).setMimeType(ContentService.MimeType.JSON); }
function doPost(e) { // any error is returned as text (err:...) so the website can show it instead of failing silently
  try { return doPostMain(e); } catch (err) { return out('err:' + err.message); }
}
function doPostMain(e) {
  const r = JSON.parse(e.postData.contents);
  if (r.token !== (ADMIN_TYPES.indexOf(r.type) >= 0 ? ADMIN_TOKEN : TOKEN)) return out('denied');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet(), d = r.data || {};
    if (r.type === 'ping') return out('ok');
    if (r.type === 'site') {
      syncImages(d);
      writeSite(d);
      rows(ss, 'Products', d.products.map(p => [p.id, p.name, p.cat, p.unit, p.price, p.stock, p.desc, p.setInfo || '', (p.imgs || []).join(' '), p.sku || '', p.mrp || '', p.badge || '', p.hidden ? 'hidden' : 'active', (p.colorLinks || []).map(c => c.name).join(', ')]));
      rows(ss, 'Categories', d.cats.map(c => [c]));
      rows(ss, 'Coupons', d.coupons.map(c => [c.code, c.type, c.val, c.min, c.off ? 'off' : 'on']));
      rows(ss, 'Website Settings', [['banner', d.banner]].concat(d.bimgs.map(u => ['bannerImage', u])));
      return out('ok');
    }
    if (r.type === 'register') {
      if (findUser(ss, d.phone)) return out('exists');
      if (d.email && findUserBy(ss, d.email)) return out('emailexists');
      tab(ss, 'Customers').appendRow([d.phone, d.name, d.email, '', '', d.pw, new Date(), '']);
      return json({ user: { phone: String(d.phone), name: d.name, email: d.email, address: '', pin: '' } });
    }
    if (r.type === 'google') { // customer signs in with Google: verify the ID token with Google, then find or create the account
      try {
      const rs = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(d.cred), { muteHttpExceptions: true });
      if (rs.getResponseCode() !== 200) return out('badtoken');
      const t = JSON.parse(rs.getContentText());
      if (t.aud !== GOOGLE_CLIENT_ID || String(t.email_verified) !== 'true') return out('badtoken');
      const email = String(t.email).toLowerCase(), nm = t.name || '', f = findUserBy(ss, email);
      if (f) return json({ user: userOf(f.row), pw: String(f.row[5]) });
      if (!d.phone) return json({ needPhone: true, name: nm, email: email });
      if (!/^\d{10}$/.test(String(d.phone))) return out('badphone');
      if (findUser(ss, d.phone)) return out('phoneexists');
      const secret = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
      tab(ss, 'Customers').appendRow([d.phone, nm, email, '', '', secret, new Date(), '']);
      return json({ user: { phone: String(d.phone), name: nm, email: email, address: '', pin: '', city: '' }, pw: secret });
      } catch (err) { return out('err:' + err.message); }
    }
    if (r.type === 'forgot') { // emails a 6-digit code (valid 10 minutes) to the account's email
      try {
        const f = findUserBy(ss, String(d.id || '').trim());
        if (!f) return json({ sent: true, to: '' }); // do not reveal whether the account exists
        const email = String(f.row[2] || '').trim();
        if (!email) return out('noemail');
        const cache = CacheService.getScriptCache(), key = String(f.row[0]), cnt = Number(cache.get('otpc:' + key) || 0);
        if (cnt >= 3) return out('toomany'); // 3 codes per hour per account
        cache.put('otpc:' + key, String(cnt + 1), 3600);
        const otp = String(Math.floor(100000 + Math.random() * 900000));
        cache.put('otp:' + key, JSON.stringify({ h: sha(otp + ':' + key), t: 0 }), 600);
        MailApp.sendEmail({ to: email, name: 'Anisha Collection', subject: 'Your Anisha Collection password reset code',
          body: 'Hello ' + (f.row[1] || '') + ',\n\nYour password reset code is: ' + otp + '\n\nIt is valid for 10 minutes. If you did not ask for this, you can ignore this email and your password will stay the same.\n\nAnisha Collection' });
        return json({ sent: true, to: maskEmail(email) });
      } catch (err) { return out('err:' + err.message); }
    }
    if (r.type === 'reset') {
      const f = findUserBy(ss, String(d.id || '').trim());
      if (!f) return out('badotp');
      const cache = CacheService.getScriptCache(), key = String(f.row[0]), raw = cache.get('otp:' + key);
      if (!raw) return out('expired');
      const o = JSON.parse(raw);
      if (o.t >= 5) { cache.remove('otp:' + key); return out('locked'); }
      if (o.h !== sha(String(d.otp) + ':' + key)) { o.t++; cache.put('otp:' + key, JSON.stringify(o), 600); return out('badotp'); }
      if (!d.npw || String(d.npw).length !== 64) return out('badpw');
      tab(ss, 'Customers').getRange(f.i + 1, 6).setValue(d.npw);
      cache.remove('otp:' + key);
      return out('ok');
    }
    if (r.type === 'subscribe') { // newsletter sign-up (public)
      const em = String(d.email || '').trim().toLowerCase();
      if (!/^\S+@\S+\.\S+$/.test(em)) return out('bademail');
      const sh = tab(ss, 'Subscribers'), v = sh.getDataRange().getValues();
      for (let i = 0; i < v.length; i++) if (String(v[i][0]).toLowerCase() === em) { sh.getRange(i + 1, 4).setValue('active'); return out('ok'); }
      sh.appendRow([em, d.name || '', new Date(), 'active', Utilities.getUuid().replace(/-/g, '')]);
      return out('ok');
    }
    if (r.type === 'unsub') {
      const sh = tab(ss, 'Subscribers'), v = sh.getDataRange().getValues();
      for (let i = 0; i < v.length; i++) if (String(v[i][4]) === String(d.t) && d.t) { sh.getRange(i + 1, 4).setValue('unsubscribed'); return out('ok'); }
      return out('badlink');
    }
    if (r.type === 'allsubs') return json(tab(ss, 'Subscribers').getDataRange().getValues().filter(x => x[0] !== '').map(x => ({ email: x[0], name: x[1], date: x[2] ? new Date(x[2]).toISOString() : '', status: x[3] })));
    if (r.type === 'allnotifs') return json(tab(ss, 'Notifications').getDataRange().getValues().filter(x => x[0] !== '').map(x => ({ id: x[0], date: x[1], title: x[2], body: x[3], pid: x[4], aud: x[5], count: x[7], pname: x[8] })).reverse().slice(0, 50));
    if (r.type === 'mynotifs') {
      const f = findUser(ss, d.phone);
      if (!f || String(f.row[5]) !== d.pw) return out('wrong');
      const ph = String(d.phone);
      return json(tab(ss, 'Notifications').getDataRange().getValues().filter(x => x[0] !== '').filter(x => {
        if (x[5] === 'all') return true;
        try { return JSON.parse(x[6]).map(String).indexOf(ph) >= 0; } catch (e) { return false; }
      }).map(x => ({ id: x[0], date: x[1], title: x[2], body: x[3], pid: x[4] })).reverse().slice(0, 30));
    }
    if (r.type === 'notify') { // admin sends an email and/or in-app notification
      const cust = tab(ss, 'Customers').getDataRange().getValues().filter(x => x[0] !== ''), subv = tab(ss, 'Subscribers').getDataRange().getValues().filter(x => x[0] !== '');
      const subBy = {}; subv.forEach(x => { subBy[String(x[0]).toLowerCase()] = { status: x[3], token: x[4], name: x[1] }; });
      let list = [];
      if (d.aud === 'subs') list = subv.filter(x => x[3] === 'active').map(x => ({ email: String(x[0]).toLowerCase(), name: x[1] }));
      else {
        const ph = (d.phones || []).map(String);
        list = cust.filter(x => d.aud === 'all' || ph.indexOf(String(x[0])) >= 0).map(x => ({ email: String(x[2] || '').trim().toLowerCase(), name: x[1] }));
      }
      const seen = {}; let sent = 0, failed = 0, skipped = 0;
      if (d.email) {
        let quota = MailApp.getRemainingDailyQuota();
        list.forEach(p => {
          if (!p.email || seen[p.email]) return; seen[p.email] = 1;
          const s = subBy[p.email];
          if (s && s.status === 'unsubscribed') return; // respect opt-out
          if (quota <= 0) { skipped++; return; }
          try {
            MailApp.sendEmail({ to: p.email, name: 'Anisha Collection', subject: d.title, htmlBody: mailHtml(p.name, d, s ? s.token : '', d.aud), body: d.title + '\n\n' + d.body + '\n\n' + SITE });
            sent++; quota--;
          } catch (e) { failed++; }
        });
      }
      if (d.app && d.aud !== 'subs') {
        tab(ss, 'Notifications').appendRow([Utilities.getUuid().replace(/-/g, '').slice(0, 10), new Date().toISOString(), d.title, d.body, d.pid || '', d.aud === 'all' ? 'all' : 'sel', JSON.stringify(d.phones || []), sent, d.pname || '', d.pprice || '']);
      } else if (d.aud === 'subs') {
        tab(ss, 'Notifications').appendRow([Utilities.getUuid().replace(/-/g, '').slice(0, 10), new Date().toISOString(), d.title, d.body, d.pid || '', 'subs', '[]', sent, d.pname || '', d.pprice || '']);
      }
      return json({ ok: true, sent: sent, failed: failed, skipped: skipped });
    }
    if (r.type.indexOf('bl_') === 0 || r.type.indexOf('ad_') === 0 || r.type === 'au_save') { try { return blogApi(ss, r.type, d); } catch (err) { return out('err:' + err.message); } }
    if (r.type === 'login') {
      const f = findUserBy(ss, d.id); // mobile number or email
      if (!f) return out('nouser');
      if (String(f.row[5]) !== d.pw) return out('wrong');
      return json({ user: userOf(f.row) });
    }
    if (r.type === 'profile') {
      const f = findUser(ss, d.phone);
      if (!f || String(f.row[5]) !== d.pw) return out('wrong');
      tab(ss, 'Customers').getRange(f.i + 1, 1, 1, 5).setValues([[d.phone, d.name, d.email, d.address, d.pin]]);
      tab(ss, 'Customers').getRange(f.i + 1, 8).setValue(d.city || '');
      return out('ok');
    }
    if (r.type === 'order') {
      saveOrderRow(ss, d);
      const s = JSON.parse(readSite());
      d.items.forEach(i => {
        tab(ss, 'Order Items').appendRow([d.id, i.name, i.unit, i.price, i.qty, i.sub, i.setInfo]);
        tab(ss, 'Inventory').appendRow([new Date(), i.id, i.name, i.unit, -i.qty, d.id]);
        const p = (s.products || []).find(x => x.id == i.id);
        if (p) {
          const r = x => Math.round(x * 100) / 100;
          const cv = i.col && p.colors ? p.colors.find(z => z.name === i.col) : null;
          if (cv) { cv.stock = r(cv.stock - i.qty); p.stock = p.colors.reduce((a, z) => a + (+z.stock || 0), 0); } // colour option
          else p.stock = r(p.stock - i.qty);
        }
      });
      if (s.products) writeSite(s);
      return out('ok');
    }
    if (r.type === 'myorders') {
      const f = findUser(ss, d.phone);
      if (!f || String(f.row[5]) !== d.pw) return out('wrong');
      return json(allOrders(ss).filter(o => String(o.cust.phone) === String(d.phone)));
    }
    if (r.type === 'allorders') return json(allOrders(ss));
    if (r.type === 'payment') {
      const url = d.img ? saveImage(d.img, d.order) : '';
      tab(ss, 'Payments').appendRow([new Date(), d.order, d.tx, d.state, url]);
      const fix = o => { o.status = d.status; o.pay = { tx: d.tx, state: d.state, img: url, history: ((o.pay && o.pay.history) || []).concat('Submitted ' + d.tx) }; };
      if (!patchOrder(ss, d.order, fix)) { if (!d.ord) return out('noorder'); saveOrderRow(ss, d.ord); patchOrder(ss, d.order, fix); }
      return out('ok');
    }
    if (r.type === 'passwd') {
      const f = findUser(ss, d.phone);
      if (!f || String(f.row[5]) !== d.pw) return out('wrong');
      tab(ss, 'Customers').getRange(f.i + 1, 6).setValue(d.npw);
      return out('ok');
    }
    if (r.type === 'allcustomers') return json(tab(ss, 'Customers').getDataRange().getValues().filter(x => x[0] !== '').map(x => ({ phone: String(x[0]), name: x[1], email: x[2], address: x[3], pin: String(x[4] || ''), city: x[7] || '', joined: x[6] ? new Date(x[6]).toISOString() : '' })));
    if (r.type === 'getimg') { const b = DriveApp.getFileById(d.id).getBlob(); return out('data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes())); }
    if (r.type === 'status') {
      patchOrder(ss, d.id, o => {
        o.status = d.status;
        if (d.state && o.pay) { o.pay.state = d.state; o.pay.history = (o.pay.history || []).concat((d.state === 'approved' ? 'Approved ' : 'Rejected ') + new Date().toLocaleString('en-IN')); }
      });
      return out('ok');
    }
    return out('unknown');
  } finally { lock.releaseLock(); }
}
function findUser(ss, phone) {
  const v = tab(ss, 'Customers').getDataRange().getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === String(phone)) return { i: i, row: v[i] };
  return null;
}
function findUserBy(ss, id) {
  id = String(id).trim().toLowerCase();
  const v = tab(ss, 'Customers').getDataRange().getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).toLowerCase() === id || (v[i][2] && String(v[i][2]).trim().toLowerCase() === id)) return { i: i, row: v[i] };
  return null;
}
function sha(x) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, x).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function maskEmail(e) { const p = e.split('@'); return p[0].slice(0, 1) + '***@' + (p[1] || ''); }
// ================= BLOG & COMMUNITY =================
const BCOLS = ['id', 'slug', 'title', 'excerpt', 'content', 'cover', 'cat', 'tags', 'aid', 'an', 'st', 'date', 'upd', 'pids', 'sT', 'sD', 'feat', 'note'];
const ACOLS = ['aid', 'name', 'photo', 'bio', 'ig', 'yt', 'fb', 'tw', 'web', 'phone', 'upd'];
function slugify(t) { return String(t || 'post').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 70) || 'post'; }
function bRows(ss) {
  return tab(ss, 'Blogs').getDataRange().getValues().filter(x => x[0] !== '').map(r => { const o = {}; BCOLS.forEach((k, i) => o[k] = r[i]); try { o.pids = JSON.parse(o.pids || '[]'); } catch (e) { o.pids = []; } o.feat = Number(o.feat) ? 1 : 0; return o; });
}
function bPut(ss, o) {
  const sh = tab(ss, 'Blogs'), v = sh.getDataRange().getValues(), row = BCOLS.map(k => k === 'pids' ? JSON.stringify(o.pids || []) : (o[k] == null ? '' : o[k]));
  for (let i = 0; i < v.length; i++) if (v[i][0] === o.id) { sh.getRange(i + 1, 1, 1, row.length).setValues([row]); return; }
  sh.appendRow(row);
}
function aRows(ss) { return tab(ss, 'Authors').getDataRange().getValues().filter(x => x[0] !== '').map(r => { const o = {}; ACOLS.forEach((k, i) => o[k] = r[i]); return o; }); }
function aPut(ss, o) {
  const sh = tab(ss, 'Authors'), v = sh.getDataRange().getValues(), row = ACOLS.map(k => o[k] == null ? '' : o[k]);
  for (let i = 0; i < v.length; i++) if (v[i][0] === o.aid) { sh.getRange(i + 1, 1, 1, row.length).setValues([row]); return; }
  sh.appendRow(row);
}
function aPub(a) { return { aid: a.aid, name: a.name, photo: a.photo, bio: a.bio, ig: a.ig, yt: a.yt, fb: a.fb, tw: a.tw, web: a.web }; }
function authorFor(ss, f) { // the public author profile of a logged-in customer (phone is never exposed)
  const ph = String(f.row[0]); let a = aRows(ss).filter(x => String(x.phone) === ph)[0];
  if (!a) { a = { aid: Utilities.getUuid().replace(/-/g, '').slice(0, 8), name: f.row[1] || 'Anisha reader', photo: '', bio: '', ig: '', yt: '', fb: '', tw: '', web: '', phone: ph, upd: new Date().toISOString() }; aPut(ss, a); }
  return a;
}
function bCounts(ss) {
  const lk = {}, cm = {};
  tab(ss, 'BlogLikes').getDataRange().getValues().forEach(x => { if (x[0] !== '') lk[x[0]] = (lk[x[0]] || 0) + 1; });
  tab(ss, 'BlogComments').getDataRange().getValues().forEach(x => { if (x[1] !== '') cm[x[1]] = (cm[x[1]] || 0) + 1; });
  return { lk: lk, cm: cm };
}
function bPublic(o, c, withContent) {
  const words = String(o.content || '').split(/\s+/).length, p = { id: o.id, slug: o.slug, title: o.title, excerpt: o.excerpt, cover: o.cover, cat: o.cat, tags: o.tags, aid: o.aid, an: o.an, date: o.date, upd: o.upd, pids: o.pids, feat: o.feat, st: o.st, lk: c.lk[o.id] || 0, cm: c.cm[o.id] || 0, rt: Math.max(1, Math.round(words / 200)) };
  if (withContent) { p.content = o.content; p.sT = o.sT; p.sD = o.sD; p.note = o.note; }
  return p;
}
function blogImage(v, base) { if (!v || String(v).indexOf('data:') !== 0) return v || ''; if (v.length > 2200000) throw new Error('Image is too large'); return putImage(v, sub(folder(), 'Blog'), base); }
function cleanLink(u) { u = String(u || '').trim(); if (!u) return ''; return /^https?:\/\//i.test(u) ? u.slice(0, 300) : 'https://' + u.slice(0, 300); }
function uniqSlug(rows, title, id) { const b = slugify(title); let s = b, n = 2; while (rows.some(r => r.slug === s && r.id !== id)) s = b + '-' + n++; return s; }
function blogAuth(ss, d) { const f = findUser(ss, d.phone); return (f && String(f.row[5]) === d.pw) ? f : null; }
function dropBlogData(ss, id) {
  ['Blogs', 'BlogLikes', 'BlogComments'].forEach(n => { const sh = tab(ss, n), v = sh.getDataRange().getValues(), col = n === 'BlogComments' ? 1 : 0; for (let i = v.length - 1; i >= 0; i--) if (v[i][col] === id) sh.deleteRow(i + 1); });
}
function mailTo(to, subj, body) { try { if (to) MailApp.sendEmail({ to: to, name: 'Anisha Collection', subject: subj, body: body }); } catch (e) {} }
function blogApi(ss, t, d) {
  const rows = bRows(ss), cnt = bCounts(ss), now = new Date().toISOString();
  const isAdmin = t.indexOf('ad_') === 0;
  if (t === 'bl_list') {
    const pub = rows.filter(x => x.st === 'published').sort((a, b) => String(b.date).localeCompare(String(a.date)));
    const ids = {}; pub.forEach(x => ids[x.aid] = 1);
    return json({ posts: pub.map(x => bPublic(x, cnt, false)), authors: aRows(ss).filter(a => ids[a.aid]).map(aPub) });
  }
  if (t === 'bl_get') {
    const o = rows.filter(x => x.slug === d.slug)[0], f = d.phone ? blogAuth(ss, d) : null;
    if (!o) return out('notfound');
    const au = f ? aRows(ss).filter(a => String(a.phone) === String(f.row[0]))[0] : null;
    if (o.st !== 'published' && !(au && au.aid === o.aid)) return out('notfound');
    const key = f ? String(f.row[0]) : '', liked = !!(key && tab(ss, 'BlogLikes').getDataRange().getValues().some(x => x[0] === o.id && String(x[1]) === key));
    const cms = tab(ss, 'BlogComments').getDataRange().getValues().filter(x => x[1] === o.id).map(x => ({ cid: x[0], name: x[3], text: x[4], date: x[5], mine: !!key && String(x[2]) === key })).slice(-100);
    return json({ post: bPublic(o, cnt, true), comments: cms, liked: liked, author: aRows(ss).filter(a => a.aid === o.aid).map(aPub)[0] || null });
  }
  if (t === 'bl_like') {
    const f = blogAuth(ss, d); if (!f) return out('wrong');
    const sh = tab(ss, 'BlogLikes'), v = sh.getDataRange().getValues(), key = String(f.row[0]);
    for (let i = 0; i < v.length; i++) if (v[i][0] === d.id && String(v[i][1]) === key) { sh.deleteRow(i + 1); return json({ liked: false, lk: (cnt.lk[d.id] || 1) - 1 }); }
    if (!rows.some(x => x.id === d.id && x.st === 'published')) return out('notfound');
    sh.appendRow([d.id, key, now]); return json({ liked: true, lk: (cnt.lk[d.id] || 0) + 1 });
  }
  if (t === 'bl_cmt') {
    const f = blogAuth(ss, d); if (!f) return out('wrong');
    const text = String(d.text || '').trim().slice(0, 1000); if (text.length < 2) return out('short');
    if (!rows.some(x => x.id === d.id && x.st === 'published')) return out('notfound');
    const cache = CacheService.getScriptCache(), ck = 'bc:' + f.row[0]; if (cache.get(ck)) return out('toofast'); cache.put(ck, '1', 15);
    const first = String(f.row[1] || 'Reader').split(' '), nm = first[0] + (first[1] ? ' ' + first[1].slice(0, 1) + '.' : ''), cid = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    tab(ss, 'BlogComments').appendRow([cid, d.id, String(f.row[0]), nm, text, now]);
    return json({ cid: cid, name: nm, text: text, date: now, mine: true });
  }
  if (t === 'bl_cdel') {
    const f = blogAuth(ss, d); if (!f) return out('wrong');
    const sh = tab(ss, 'BlogComments'), v = sh.getDataRange().getValues();
    for (let i = 0; i < v.length; i++) if (v[i][0] === d.cid && String(v[i][2]) === String(f.row[0])) { sh.deleteRow(i + 1); return out('ok'); }
    return out('notfound');
  }
  if (t === 'bl_mine') {
    const f = blogAuth(ss, d); if (!f) return out('wrong');
    const a = authorFor(ss, f);
    return json({ author: aPub(a), posts: rows.filter(x => x.aid === a.aid).sort((x, y) => String(y.upd).localeCompare(String(x.upd))).map(x => bPublic(x, cnt, true)) });
  }
  if (t === 'au_save' || t === 'ad_au_save') {
    let a;
    if (t === 'au_save') { const f = blogAuth(ss, d); if (!f) return out('wrong'); a = authorFor(ss, f); }
    else { a = aRows(ss).filter(x => x.aid === d.aid)[0] || { aid: d.aid || 'team', name: 'Anisha Collection Team', phone: '' }; }
    const p = d.p || {};
    a.name = String(p.name || a.name || '').trim().slice(0, 60) || a.name; a.bio = String(p.bio || '').slice(0, 600);
    ['ig', 'yt', 'fb', 'tw', 'web'].forEach(k => { a[k] = cleanLink(p[k]); });
    if (p.photo !== undefined) a.photo = (String(p.photo).indexOf('data:') === 0) ? putImage(p.photo, sub(folder(), 'Authors'), 'author-' + a.aid) : (p.photo || '');
    a.upd = now; aPut(ss, a);
    rows.filter(x => x.aid === a.aid).forEach(x => { x.an = a.name; bPut(ss, x); });
    return json({ author: aPub(a) });
  }
  if (t === 'bl_img' || t === 'ad_bl_img') {
    if (t === 'bl_img' && !blogAuth(ss, d)) return out('wrong');
    return json({ url: blogImage(d.data, 'blog') });
  }
  if (t === 'bl_save' || t === 'ad_bl_save') {
    const p = d.post || {};
    let a = null, f = null;
    if (t === 'bl_save') { f = blogAuth(ss, d); if (!f) return out('wrong'); a = authorFor(ss, f); }
    const title = String(p.title || '').trim().slice(0, 120), content = String(p.content || '').slice(0, 45000);
    if (title.length < 5) return out('shorttitle'); if (content.length < (t === 'bl_save' && !p.draft ? 150 : 20)) return out('shortbody');
    let o = p.id ? rows.filter(x => x.id === p.id)[0] : null;
    if (t === 'bl_save') {
      if (o && o.aid !== a.aid) return out('forbidden');
      const cache = CacheService.getScriptCache(), ck = 'bs:' + f.row[0], n = Number(cache.get(ck) || 0);
      if (!p.draft && n >= 5) return out('toomany'); if (!p.draft) cache.put(ck, String(n + 1), 21600);
    }
    const isNew = !o;
    if (!o) o = { id: Utilities.getUuid().replace(/-/g, '').slice(0, 10), date: '', feat: 0, note: '', sT: '', sD: '' };
    o.title = title; o.excerpt = String(p.excerpt || '').slice(0, 300); o.content = content; o.cat = String(p.cat || 'General').slice(0, 40); o.tags = String(p.tags || '').slice(0, 150);
    o.pids = (p.pids || []).slice(0, 12); o.cover = blogImage(p.cover, 'blog-cover'); o.upd = now;
    if (!o.slug) o.slug = uniqSlug(rows, title, o.id);
    if (t === 'bl_save') {
      o.aid = a.aid; o.an = a.name; o.st = p.draft ? 'draft' : 'pending'; o.note = '';
      if (!p.draft) mailTo(Session.getEffectiveUser().getEmail(), 'New blog waiting for approval: ' + title, 'A customer submitted a blog post "' + title + '" for review. Open Admin > Blog to approve or reject it.');
    } else {
      o.sT = String(p.sT || '').slice(0, 70); o.sD = String(p.sD || '').slice(0, 160); o.feat = p.feat ? 1 : 0;
      o.aid = p.aid || o.aid || 'team'; const au = aRows(ss).filter(x => x.aid === o.aid)[0]; o.an = (au && au.name) || (o.aid === 'team' ? 'Anisha Collection Team' : o.an || '');
      const was = o.st; o.st = ['published', 'pending', 'draft', 'rejected'].indexOf(p.st) >= 0 ? p.st : 'draft';
      if (o.st === 'published' && (!o.date || was !== 'published')) o.date = o.date || now;
      if (o.aid === 'team' && !aRows(ss).some(x => x.aid === 'team')) aPut(ss, { aid: 'team', name: 'Anisha Collection Team', photo: '', bio: 'Fabric guides, styling ideas and stories from the Anisha Collection team.', ig: '', yt: '', fb: '', tw: '', web: '', phone: '', upd: now });
    }
    bPut(ss, o);
    return json({ post: bPublic(o, cnt, true) });
  }
  if (t === 'bl_del') {
    const f = blogAuth(ss, d); if (!f) return out('wrong'); const a = authorFor(ss, f), o = rows.filter(x => x.id === d.id)[0];
    if (!o || o.aid !== a.aid) return out('forbidden'); dropBlogData(ss, d.id); return out('ok');
  }
  if (t === 'ad_bl_list') {
    return json({ posts: rows.sort((a, b) => String(b.upd).localeCompare(String(a.upd))).map(x => bPublic(x, cnt, true)), authors: aRows(ss).map(aPub) });
  }
  if (t === 'ad_bl_del') { dropBlogData(ss, d.id); return out('ok'); }
  if (t === 'ad_bl_st') {
    const o = rows.filter(x => x.id === d.id)[0]; if (!o) return out('notfound');
    o.st = d.st === 'published' ? 'published' : 'rejected'; o.note = String(d.note || '').slice(0, 300); o.upd = now;
    if (o.st === 'published' && !o.date) o.date = now;
    bPut(ss, o);
    const au = aRows(ss).filter(x => x.aid === o.aid)[0], u = au && au.phone ? findUser(ss, au.phone) : null, em = u ? String(u.row[2] || '') : '';
    if (em) mailTo(em, o.st === 'published' ? 'Your blog is live on Anisha Collection!' : 'About your blog "' + o.title + '"', o.st === 'published' ? 'Good news! Your blog "' + o.title + '" has been approved and is now published: ' + SITE + '/#blog-' + o.slug : 'Thank you for writing "' + o.title + '". We could not publish it yet.' + (o.note ? '\n\nNote from our team: ' + o.note : '') + '\n\nYou can edit it and submit it again from My blogs.');
    return json({ post: bPublic(o, cnt, true) });
  }
  if (t === 'ad_cm_list') {
    const titles = {}; rows.forEach(x => titles[x.id] = x.title);
    return json(tab(ss, 'BlogComments').getDataRange().getValues().filter(x => x[0] !== '').map(x => ({ cid: x[0], pid: x[1], post: titles[x[1]] || '', name: x[3], text: x[4], date: x[5] })).reverse().slice(0, 60));
  }
  if (t === 'ad_cm_del') {
    const sh = tab(ss, 'BlogComments'), v = sh.getDataRange().getValues();
    for (let i = 0; i < v.length; i++) if (v[i][0] === d.cid) { sh.deleteRow(i + 1); return out('ok'); }
    return out('notfound');
  }
  return out('unknown');
}
function escH(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function mailHtml(name, d, token, aud) {
  const btn = 'display:inline-block;background:#8b1230;color:#fff;text-decoration:none;padding:10px 22px;border-radius:99px;font-weight:bold';
  const prod = d.pid ? '<table style="width:100%;border:1px solid #eadfd6;border-radius:12px;margin:16px 0;background:#fff"><tr>' + (/^https?:/.test(d.pimg || '') ? '<td style="width:110px;padding:10px"><img src="' + escH(d.pimg) + '" width="100" style="border-radius:8px;display:block"></td>' : '') + '<td style="padding:10px"><b style="font-size:17px">' + escH(d.pname) + '</b><br><span style="color:#8b1230">' + escH(d.pprice) + '</span><br><br><a href="' + SITE + '/#p-' + escH(d.pid) + '" style="' + btn + '">View product</a></td></tr></table>' : '';
  const foot = token ? 'You are receiving this because you subscribed to our newsletter. <a href="' + SITE + '/#unsub-' + token + '" style="color:#8b1230">Unsubscribe</a>' : 'You are receiving this because you have an account at Anisha Collection.';
  return '<div style="max-width:560px;margin:auto;font-family:Georgia,serif;color:#2a1e1a;border:1px solid #eadfd6"><div style="background:#8b1230;color:#fff;padding:16px 20px;font-size:22px;font-weight:bold">Anisha Collection</div><div style="padding:20px;background:#fffaf5"><p>Hello ' + escH(name || 'there') + ',</p><h2 style="color:#8b1230;margin:8px 0">' + escH(d.title) + '</h2><p style="line-height:1.6">' + escH(d.body).replace(/\n/g, '<br>') + '</p>' + prod + '<p style="margin-top:22px"><a href="' + SITE + '/" style="' + btn + '">Visit our shop</a></p></div><div style="padding:14px 20px;font-size:12px;color:#7a6a62">' + foot + '</div></div>';
}
function userOf(r) { return { phone: String(r[0]), name: r[1], email: r[2], address: r[3], pin: String(r[4] || ''), city: r[7] || '' }; }
function allOrders(ss) {
  return tab(ss, 'Orders').getDataRange().getValues().map(r => { try { return JSON.parse(r[12]); } catch (e) { return null; } }).filter(Boolean);
}
function patchOrder(ss, id, fn) {
  const sh = tab(ss, 'Orders'), v = sh.getDataRange().getValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === id) {
    let o; try { o = JSON.parse(v[i][12]); } catch (e) { return false; } fn(o);
    sh.getRange(i + 1, 12, 1, 2).setValues([[o.status, JSON.stringify(o)]]);
    return true;
  }
  return false;
}
function saveOrderRow(ss, d) { upsert(ss, 'Orders', [d.id, d.date, d.cust.name, d.cust.phone, d.cust.address, d.cust.pin, d.s, d.d, d.sh, d.t, d.coupon, d.status, JSON.stringify(d)]); }
function readSite() { const f = siteFile(); return f ? f.getBlob().getDataAsString() : '{}'; }
function writeSite(o) { const s = JSON.stringify(o), f = siteFile(); f ? f.setContent(s) : folder().createFile('site-data.json', s, 'application/json'); }
function siteFile() { const f = folder().getFilesByName('site-data.json'); return f.hasNext() ? f.next() : null; }
function parseData(v) { const c = v.indexOf(','); return { mime: v.slice(5, v.indexOf(';')), bytes: Utilities.base64Decode(v.slice(c + 1)) }; }
// ---------- organised image storage ----------
// Anisha Collection/Products/<id> - <name>/ , Banners/ , Payment Screenshots/ , site-data.json
function sub(parent, name) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function prodDir(parent, id, name) {
  const want = id + ' - ' + String(name).replace(/[\/\\]/g, '').slice(0, 60), it = parent.getFolders();
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf(id + ' - ') === 0) { if (f.getName() !== want) f.setName(want); return f; } }
  return parent.createFolder(want);
}
function slug(n) { return String(n).replace(/[^\w\- ]+/g, '').trim().replace(/\s+/g, '-').slice(0, 40) || 'item'; }
function idOf(u) { const m = String(u).match(/\/d\/([^\/?]+)/) || String(u).match(/[?&]id=([^&]+)/); return m ? m[1] : ''; }
function md5(bytes) { return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, bytes).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('').slice(0, 10); }
function parseData(v) { const c = v.indexOf(','); return { mime: v.slice(5, v.indexOf(';')), bytes: Utilities.base64Decode(v.slice(c + 1)) }; }
// Saves a new image once only: same picture = same file name (content hash), so it is never duplicated.
function putImage(v, dir, base) {
  if (v.indexOf('data:') !== 0) return v;
  const x = parseData(v), name = base + '-' + md5(x.bytes) + '.' + (x.mime.split('/')[1] || 'jpg'), it = dir.getFilesByName(name);
  const f = it.hasNext() ? it.next() : dir.createFile(Utilities.newBlob(x.bytes, x.mime, name));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://lh3.googleusercontent.com/d/' + f.getId();
}
// Deletes from Drive for good when the Drive advanced service is switched on; otherwise moves to Drive trash.
function kill(f) { try { Drive.Files.remove(f.getId()); } catch (e) { f.setTrashed(true); } }
// Keeps only the images the site still uses in this folder; removed ones go to Drive trash.
function keepOnly(dir, urls) {
  const u = urls.filter((x, i) => x && urls.indexOf(x) === i), keep = u.map(idOf), it = dir.getFiles();
  while (it.hasNext()) { const f = it.next(); if (keep.indexOf(f.getId()) < 0) kill(f); }
  return u;
}
function syncImages(d) {
  const prod = sub(folder(), 'Products'), ids = [];
  d.products.forEach(p => {
    const dir = prodDir(prod, p.id, p.name); ids.push(String(p.id));
    p.imgs = keepOnly(dir, (p.imgs || []).map(s => putImage(s, dir, slug(p.name))));
  });
  const pf = prod.getFolders();
  while (pf.hasNext()) { const f = pf.next(), m = f.getName().match(/^(\d+) - /); if (m && ids.length && ids.indexOf(m[1]) < 0) kill(f); }
  const bdir = sub(folder(), 'Banners');
  if (d.banners) { // banner slides: picture + title, text, button, link
    const bl = d.banners.map(b => Object.assign({}, b, { img: putImage(b.img, bdir, 'banner') }));
    keepOnly(bdir, bl.map(b => b.img)); d.banners = bl; d.bimgs = bl.map(b => b.img);
  } else d.bimgs = keepOnly(bdir, (d.bimgs || []).map(s => putImage(s, bdir, 'banner')));
  if (d.tgimg) { // tailor guide photos
    const td = sub(folder(), 'Tailor Guide'), o = {};
    Object.keys(d.tgimg).forEach(k => { o[k] = putImage(d.tgimg[k], td, k); });
    keepOnly(td, Object.keys(o).map(k => o[k])); d.tgimg = o;
  }
}
function saveImage(dataUrl, order) {
  const dir = sub(folder(), 'Payment Screenshots'), x = parseData(dataUrl);
  const name = 'payment-' + order + '-' + md5(x.bytes) + '.' + (x.mime.split('/')[1] || 'jpg'), it = dir.getFilesByName(name);
  return (it.hasNext() ? it.next() : dir.createFile(Utilities.newBlob(x.bytes, x.mime, name))).getUrl();
}
// RUN ONCE from the Apps Script editor (select organizeDrive > Run) to tidy existing messy images:
// moves them into Products/Banners folders, removes duplicate copies, trashes unused leftovers.
function organizeDrive() {
  const s = JSON.parse(readSite());
  if (!s.products) return 'No site data yet';
  const prod = sub(folder(), 'Products'), bdir = sub(folder(), 'Banners');
  const mv = (u, dir, base, seen) => {
    const id = idOf(u); if (!id) return u;
    let f; try { f = DriveApp.getFileById(id); } catch (e) { return ''; }
    const b = f.getBlob(), h = md5(b.getBytes());
    if (seen[h]) return '';
    f.moveTo(dir); f.setName(base + '-' + h + '.' + (b.getContentType().split('/')[1] || 'jpg'));
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    seen[h] = 1; return 'https://lh3.googleusercontent.com/d/' + id;
  };
  s.products.forEach(p => { const dir = prodDir(prod, p.id, p.name), seen = {}; p.imgs = (p.imgs || []).map(u => mv(u, dir, slug(p.name), seen)).filter(Boolean); });
  const seenB = {}; s.bimgs = (s.bimgs || []).map(u => mv(u, bdir, 'banner', seenB)).filter(Boolean);
  writeSite(s);
  const pay = sub(folder(), 'Payment Screenshots'), it = folder().getFiles();
  while (it.hasNext()) { const f = it.next(), n = f.getName(); if (/^(product|banner)-/.test(n)) f.setTrashed(true); else if (/^payment-/.test(n)) f.moveTo(pay); }
  return 'Done';
}
function rows(ss, name, data) { const sh = tab(ss, name); sh.clear(); if (data.length) sh.getRange(1, 1, data.length, data[0].length).setValues(data); }
function upsert(ss, name, row) {
  const sh = tab(ss, name), ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().flat(), i = ids.indexOf(row[0]);
  i >= 0 ? sh.getRange(i + 1, 1, 1, row.length).setValues([row]) : sh.appendRow(row);
}
function tab(ss, name) { return ss.getSheetByName(name) || ss.insertSheet(name); }
function folder() { const f = DriveApp.getFoldersByName(FOLDER); return f.hasNext() ? f.next() : DriveApp.createFolder(FOLDER); }
function setupBackup() { ScriptApp.newTrigger('backup').timeBased().everyDays(1).create(); }
function backup() { DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).makeCopy('Backup ' + new Date().toISOString().slice(0, 10), folder()); }
function out(s) { return ContentService.createTextOutput(s); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Run this ONCE from the Apps Script editor (choose authorizeAll in the function list, then Run) to approve every permission the script needs.
function authorizeAll() {
  UrlFetchApp.fetch('https://www.google.com');
  DriveApp.getRootFolder();
  MailApp.getRemainingDailyQuota(); // approves the permission to send password-reset emails
  SpreadsheetApp.getActiveSpreadsheet();
  return 'Permissions OK';
}
