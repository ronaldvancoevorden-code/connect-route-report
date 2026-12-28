/* Connects to Trimble Connect, reads topics, views and annotations, and builds the report.
   The access token is kept in memory only and is sent only to *.connect.trimble.com. */
(() => {
  'use strict';
  const $ = id => document.getElementById(id);
  const say = t => { $('status').textContent = t; };
  const log = t => { $('log').textContent += t + '\n'; };
  const REGIONS = 'https://app.connect.trimble.com/tc/api/2.0/regions';
  let api, project, region, token = null, tokenWaiter = null, items = [];

  const slash = u => u.replace(/\/?$/, '/');
  const trusted = u => { const x = new URL(u); return x.protocol === 'https:' && x.hostname.endsWith('.connect.trimble.com'); };

  async function call(url, { binary = false } = {}) {
    const headers = trusted(url) ? { Authorization: 'Bearer ' + token } : {};
    const short = url.replace(/^https:\/\//, '').split('?')[0];
    let r;
    try { r = await fetch(url, { headers }); }
    catch (e) { log(`BLOCKED ${short} (network or CORS)`); throw new Error('Request blocked: ' + short); }
    log(`${r.status} ${short}`);
    if (!r.ok) throw new Error(`${r.status} from ${short}`);
    return binary ? r.blob() : r.json();
  }

  async function getToken() {
    if (token) return token;
    const wait = new Promise((res, rej) => {
      tokenWaiter = res;
      setTimeout(() => rej(new Error('No access granted. Allow access in the Connect prompt or in the extension settings.')), 120000);
    });
    const r = await api.extension.requestPermission('accesstoken');
    if (r === 'denied') throw new Error('Access was denied. Change this in the extension settings.');
    if (r !== 'pending') token = r; else { say('Please allow access in the Connect prompt…'); token = await wait; }
    return token;
  }

  async function findRegion() {
    const list = await (await fetch(REGIONS)).json();
    const key = s => String(s || '').toLowerCase().replace(/[^a-z]/g, '');
    const hit = list.find(x => [x.location, x.region, x.serviceRegion].some(v => key(v) === key(project.location)));
    if (!hit) throw new Error('Unknown project region: ' + project.location);
    log(`Project region: ${hit.location}`);
    return hit;
  }

  const core = () => slash(region['tc-api']);

  // BCF Topics: try 3.0, then 2.1. Reads in pages of 100.
  async function bcfList(path) {
    let error;
    for (const v of ['3.0', '2.1']) {
      const base = `${slash(region['topic-api'])}bcf/${v}/projects/${project.id}/${path}`;
      try {
        const all = [], seen = new Set();
        for (let skip = 0; skip < 5000; skip += 100) {
          let page;
          try { page = await call(`${base}?$top=100&$skip=${skip}`); }
          catch (e) { if (skip) throw e; return await call(base); }
          const fresh = page.filter(x => !seen.has(x.guid));
          fresh.forEach(x => { seen.add(x.guid); all.push(x); });
          if (page.length < 100 || !fresh.length) break;
        }
        return all;
      } catch (e) { error = e; }
    }
    throw error;
  }

  const num = t => Number((String(t.server_assigned_id || '').match(/(\d+)$/) || [])[1] || t.index || 0);

  async function loadTopics() {
    await getToken();
    say('Reading topics…');
    const topics = await bcfList('topics');
    topics.sort((a, b) => num(a) - num(b) || String(a.creation_date).localeCompare(String(b.creation_date)));
    items = topics.map(t => ({ kind: 'topic', topic: t, label: `${t.server_assigned_id || ''} ${t.title || '(no title)'}`.trim() }));
    if ($('unlinked').checked) {
      const views = await call(`${core()}views?projectId=${project.id}`);
      views.filter(v => !v.issueId).forEach(v => items.push({ kind: 'view', view: v, label: 'View: ' + v.name }));
    }
    const list = $('list');
    list.textContent = '';
    items.forEach((it, i) => {
      const l = document.createElement('label'), c = document.createElement('input');
      c.type = 'checkbox'; c.checked = true; c.dataset.i = i;
      l.append(c, ' ' + it.label); list.append(l);
    });
    $('make').disabled = !items.length;
    say(`${items.length} item(s) found. Untick what you do not need, then create the report.`);
  }

  // box = [x, y, width, height] as fractions of the source picture.
  async function toJpeg(bmp, box) {
    const [x, y, w, h] = box;
    const sw = Math.floor(bmp.width * w), sh = Math.floor(bmp.height * h);
    const k = Math.min(1, 1800 / sw);
    const c = document.createElement('canvas');
    c.width = Math.round(sw * k); c.height = Math.round(sh * k);
    const g = c.getContext('2d');
    g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
    g.drawImage(bmp, Math.round(bmp.width * x), Math.round(bmp.height * y), sw, sh, 0, 0, c.width, c.height);
    const out = await new Promise(r => c.toBlob(r, 'image/jpeg', 0.9));
    return { data: new Uint8Array(await out.arrayBuffer()), width: c.width, height: c.height };
  }

  // Multi-pane layout: 3D on the top half, panorama bottom left, map bottom right.
  async function toPictures(blob, small) {
    const bmp = await createImageBitmap(blob);
    const boxes = $('nomap').checked ? [[0, 0, 1, 0.498], [0, 0.502, 0.498, 0.498]] : [[0, 0, 1, 1]];
    const out = [];
    for (const box of boxes) out.push(Object.assign(await toJpeg(bmp, box), { small }));
    return out;
  }

  async function viewPictures(view) {
    try { return await toPictures(await call(`${core()}views/${view.id}/image`, { binary: true }), false); }
    catch (e) {
      log('Full image not available: ' + e.message);
      if (!view.thumbnail) return [];
      try { return await toPictures(await call(view.thumbnail, { binary: true }), true); }
      catch (e2) { log('Thumbnail not available: ' + e2.message); return []; }
    }
  }

  async function readView(id, withPictures = true) {
    const view = await call(`${core()}views/${id}`);
    const markups = view.markups || [];
    return { view, markups, fresh: markups, pictures: withPictures ? await viewPictures(view) : [] };
  }

  async function topicViews(topic) {
    const ctx = `trn:2:tc:${region.region}:projects:${project.id}`;
    const q = new URLSearchParams({ projectId: project.id, issueId: topic.guid, contextId: ctx, filter: 'true', detail: 'false' });
    return call(`${core()}views?${q}`);
  }

  // A saved view also contains the annotations drawn for earlier topics. Identify each
  // annotation by its shape, position and text, ignoring its id and colour.
  const signature = m => JSON.stringify(m, (k, v) =>
    ['markupId', 'id', 'color'].includes(k) ? undefined : typeof v === 'number' ? Math.round(v) : v);

  // Walks all topics in creation order (also unticked ones) and keeps only new annotations.
  async function removeCarriedOver(data) {
    const order = items.filter(i => i.kind === 'topic').map(i => i.topic)
      .sort((a, b) => String(a.creation_date).localeCompare(String(b.creation_date)));
    const chosen = new Map(data.filter(d => d.topic).map(d => [d.topic.guid, d]));
    const seen = new Set();
    let left = chosen.size, gap = false;
    for (const t of order) {
      if (!left) break;
      const entry = chosen.get(t.guid);
      let views = entry ? entry.views : [];
      if (!entry) {
        say(`Checking earlier topic ${t.server_assigned_id || t.title}…`);
        try { views = []; for (const v of await topicViews(t)) views.push(await readView(v.id, false)); }
        catch (e) { gap = true; }
      } else {
        left--;
        if (gap) entry.problems.push('Een eerder topic kon niet worden gelezen; controleer de meetwaarden');
      }
      for (const x of views) {
        x.fresh = x.markups.filter(m => { const s = signature(m); if (seen.has(s)) return false; seen.add(s); return true; });
        if (entry) log(`${t.server_assigned_id || t.title}: ${x.markups.length} annotations in view, ${x.fresh.length} new`);
      }
    }
  }

  async function collect(it) {
    const out = { title: it.label, views: [], comments: [], problems: [] };
    if (it.kind === 'view') { out.views.push(await readView(it.view.id)); return out; }
    const t = out.topic = it.topic;
    out.title = t.title || '(no title)';
    try { out.comments = await bcfList(`topics/${t.guid}/comments`); }
    catch (e) { out.problems.push('Comments could not be read'); }
    try {
      for (const v of await topicViews(t)) out.views.push(await readView(v.id));
    } catch (e) { out.problems.push('Saved view or annotations could not be read'); }
    return out;
  }

  async function makeReport() {
    const chosen = [...$('list').querySelectorAll('input:checked')].map(c => items[c.dataset.i]);
    if (!chosen.length) return say('Tick at least one item.');
    await getToken();
    const data = [];
    for (const [i, it] of chosen.entries()) {
      say(`Reading ${i + 1} of ${chosen.length}: ${it.label}`);
      data.push(await collect(it));
    }
    await removeCarriedOver(data);
    say('Building the Word document…');
    const logo = new Uint8Array(await (await fetch('logo.png')).arrayBuffer());
    const fields = Object.fromEntries(new FormData($('form')));
    const blob = await window.buildReport({ project, fields, items: data, logo, concept: $('concept').checked });
    const a = $('download');
    if (a.href) URL.revokeObjectURL(a.href);
    a.href = URL.createObjectURL(blob);
    a.hidden = false;
    a.download = `Routeverkenning ${String(project.name || 'project').replace(/[^\p{L}\p{N} _.-]/gu, '')} ${new Date().toISOString().slice(0, 10)}.docx`;
    a.click();
    const missing = data.filter(d => d.problems.length || !d.views.length || d.views.some(v => !v.pictures.length || v.pictures[0].small)).length;
    say(`Report ready (${data.length} items).` + (missing ? ` Check ${missing} item(s): missing or low-resolution data.` : ''));
  }

  const run = fn => async () => {
    $('load').disabled = $('make').disabled = true;
    try { await fn(); }
    catch (e) { say(e.message); log(e.stack || e.message); }
    finally { $('load').disabled = false; $('make').disabled = !items.length; }
  };

  async function start() {
    api = await TrimbleConnectWorkspace.connect(window.parent, (event, args) => {
      if (event !== 'extension.accessToken') return;
      const value = args && args.data;
      if (value && value !== 'pending' && value !== 'denied') {
        token = value;
        if (tokenWaiter) { tokenWaiter(value); tokenWaiter = null; }
      }
    }, 30000);
    // Connect only shows a project extension in the left menu after it registers one.
    await api.ui.setMenu({ title: 'Route Report', icon: new URL('icon.png', location.href).href, command: 'route_report' });
    project = await (api.project.getProject || api.project.getCurrentProject).call(api.project);
    region = await findRegion();
    const key = 'routeReport.' + project.id;
    try { const saved = JSON.parse(localStorage.getItem(key) || '{}'); for (const [k, v] of Object.entries(saved)) if ($('form').elements[k]) $('form').elements[k].value = v; } catch (e) {}
    $('form').addEventListener('input', () => { try { localStorage.setItem(key, JSON.stringify(Object.fromEntries(new FormData($('form'))))); } catch (e) {} });
    $('form').addEventListener('submit', e => e.preventDefault());
    $('load').onclick = run(loadTopics);
    $('make').onclick = run(makeReport);
    $('load').disabled = false;
    say(`Ready. Project: ${project.name}`);
  }

  start().catch(e => { say('Open this page as an extension inside Trimble Connect. ' + e.message); log(e.stack || e.message); });
})();
