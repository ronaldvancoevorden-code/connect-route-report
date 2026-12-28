/* Builds the Word report (Dutch) in the Trimble layout. */
(() => {
  'use strict';
  const d = window.docx;
  const TBD = '[in te vullen]';
  const R = (t, o = {}) => new d.TextRun({ text: String(t), ...o });
  const P = (t, o = {}, p = {}) => new d.Paragraph({ children: [R(t, o)], ...p });
  const centre = child => new d.Paragraph({ alignment: 'center', children: [child] });
  const img = (data, width, height, type) => new d.ImageRun({ type, data, transformation: { width, height } });
  const line = { style: 'single', size: 4, color: '000000' }, none = { style: 'none', size: 0, color: 'FFFFFF' };
  const boxed = { top: line, bottom: line, left: line, right: line }, bare = { top: none, bottom: none, left: none, right: none };
  const cell = (w, children, o = {}) => new d.TableCell({ width: { size: w, type: 'dxa' }, borders: boxed, margins: { left: 100, right: 100 }, children, ...o });
  const table = (w, rows) => new d.Table({ width: { size: w.reduce((a, c) => a + c), type: 'dxa' }, columnWidths: w, rows });
  const date = s => { const x = new Date(s); return isNaN(x) ? '' : x.toLocaleDateString('nl-NL', { day: '2-digit', month: '2-digit', year: 'numeric' }); };

  const at = (m, p = '') => m && Number.isFinite(m[`position${p}X`]) ? [m[`position${p}X`], m[`position${p}Y`], m[`position${p}Z`]] : null;
  const metres = (a, b) => Math.hypot(a[0] - b[0], a[1] - b[1], a[2] - b[2]) / 1000; // Connect stores mm

  // One line of text per annotation. Values are only given for plain distance measurements.
  function describe(markups) {
    const out = [];
    let n = 0, arrows = 0, other = {};
    for (const m of markups) {
      const type = String(m.type || 'unknown');
      const text = m.text || m.label;
      const a = at(m.start), b = at(m.end);
      if (/^measure/i.test(type) && !/angle|slope|area|radius/i.test(type) && a && b) {
        const vertical = Math.abs(a[2] - b[2]) / 1000, total = metres(a, b);
        const kind = total && vertical / total > 0.95 ? ' (verticaal)' : total && vertical / total < 0.1 ? ' (horizontaal)' : '';
        out.push(`Meting ${++n}: ${total.toFixed(2).replace('.', ',')} m${kind}`);
      } else if (text) out.push(`Notitie: ${text}`);
      else if (/arrow/i.test(type)) arrows++;
      else other[type] = (other[type] || 0) + 1;
    }
    if (arrows) out.push(`Pijlen: ${arrows} (zie foto)`);
    for (const [k, v] of Object.entries(other)) out.push(`Overige annotatie "${k}": ${v} (zie foto)`);
    return out;
  }

  // Schematic overview: numbered positions of the saved views. Not a map.
  async function sketch(items) {
    const pts = items.map((it, i) => {
      const c = it.views[0] && it.views[0].view.camera;
      return c && Number.isFinite(c.targetX) ? { n: i + 1, x: c.targetX, y: c.targetY } : null;
    }).filter(Boolean);
    if (!pts.length) return null;
    const c = document.createElement('canvas'); c.width = 1320; c.height = 960;
    const g = c.getContext('2d');
    g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
    const xs = pts.map(p => p.x), ys = pts.map(p => p.y);
    const minX = Math.min(...xs), maxX = Math.max(...xs), minY = Math.min(...ys), maxY = Math.max(...ys);
    const k = Math.min(1160 / Math.max(maxX - minX, 1), 800 / Math.max(maxY - minY, 1));
    const X = x => 660 + (x - (minX + maxX) / 2) * k, Y = y => 480 - (y - (minY + maxY) / 2) * k;
    g.strokeStyle = '#0063a3'; g.lineWidth = 4; g.setLineDash([12, 10]); g.beginPath();
    pts.forEach((p, i) => i ? g.lineTo(X(p.x), Y(p.y)) : g.moveTo(X(p.x), Y(p.y))); g.stroke(); g.setLineDash([]);
    g.font = 'bold 24px Arial'; g.textAlign = 'center'; g.textBaseline = 'middle';
    for (const p of pts) {
      g.fillStyle = '#0063a3'; g.beginPath(); g.arc(X(p.x), Y(p.y), 24, 0, 7); g.fill();
      g.fillStyle = '#fff'; g.fillText(p.n, X(p.x), Y(p.y));
    }
    g.fillStyle = '#000'; g.fillText('N ↑', 1280, 30);
    const blob = await new Promise(r => c.toBlob(r, 'image/png'));
    return new Uint8Array(await blob.arrayBuffer());
  }

  window.buildReport = async ({ project, fields: f, items, logo, concept }) => {
    const v = k => (f[k] || '').trim() || TBD;
    const hc = (w, children) => new d.TableCell({ width: { size: w, type: 'dxa' }, borders: bare, verticalAlign: 'center', children });
    const head = table([5100, 2700, 2700], [new d.TableRow({ children: [
      hc(5100, [new d.Paragraph({ children: [img(logo, 170, 40, 'png')] })]),
      hc(2700, [P('Trimble Europe B.V.', { bold: true }), P('Industrieweg 187A'), P('5683 CC Best')]),
      hc(2700, [P('Tel: +31 497 532 421'), P(''), new d.Paragraph({ children: [new d.ExternalHyperlink({ link: 'https://www.trimble.com', children: [R('www.trimble.com', { style: 'Hyperlink' })] })] })])] })]);
    const title = table([10500], [new d.TableRow({ children: [cell(10500, [P('ROUTEVERKENNING / STRECKENERKUNDUNG', { bold: true }, { alignment: 'center' })])] })]);
    const full = c => new d.TableRow({ children: [cell(10500, c, { columnSpan: 2 })] });
    const row = (k, val, o = {}) => new d.TableRow({ cantSplit: true, children: [cell(1770, [P(k, o)]), cell(8730, Array.isArray(val) ? val : [P(val)])] });
    const gap = () => full([P('')]);
    const size = n => [row('Lengte (m)', v('l' + n)), row('Breedte (m)', v('w' + n)), row('Hoogte (m)', v('h' + n)), row('Totale massa (tn)', v('m' + n))];
    const data = table([1770, 8730], [
      full([P('Transportgegevens:', { bold: true })]), row('Opdrachtgever', v('client')), row('Transporteur', v('carrier')), gap(),
      row('Transport van', v('from')), row('Via', (f.via || '').trim() || '-'), row('Transport naar', v('to')), gap(),
      row('Beladen', '', { italics: true }), ...size(1), gap(), row('Onbeladen', '', { italics: true }), ...size(0), gap(),
      row('Extra informatie', 'Lading: ' + v('load')), gap(),
      row('Datum routeverkenning', v('date')), row('Route', `${v('from')} – ${v('to')}`), gap(),
      row('Advies', v('advice'), { bold: true })]);
    const br = () => new d.Paragraph({ children: [new d.PageBreak()] });
    const children = [head, title];
    if (concept) children.push(P('CONCEPT – niet geverifieerd; niet gebruiken voor transport.', { bold: true, color: 'C00000' }, { alignment: 'center', spacing: { before: 60, after: 60 } }));
    children.push(data);
    const map = await sketch(items);
    if (map) children.push(br(), P('Overzicht (schematisch, geen kaart)', { bold: true }), centre(img(map, 660, 480, 'png')));
    children.push(br());

    const rows = [new d.TableRow({ tableHeader: true, children: [cell(505, [P('')]), cell(3240, [P('Beschrijving', { bold: true })]), cell(6755, [P('Foto', { bold: true })])] })];
    items.forEach((it, i) => {
      const t = it.topic, left = [P(it.title, { bold: true }), P('')], right = [];
      if (t && t.description) left.push(P(t.description), P(''));
      const notes = describe(it.views.flatMap(x => x.fresh));
      notes.forEach(s => left.push(P(s)));
      if (!notes.length && !it.problems.length) left.push(P(it.views.some(x => x.markups.length) ? 'Geen nieuwe annotaties bij dit topic.' : 'Geen annotaties opgeslagen.', { italics: true }));
      for (const c of it.comments) left.push(P(''), P(`Opmerking (${date(c.date)}):`, { size: 18 }), P(c.comment || '', { size: 18 }));
      if (t) {
        left.push(P(''));
        [t.server_assigned_id, t.topic_type, t.topic_status && 'Status: ' + t.topic_status, t.priority && 'Prioriteit: ' + t.priority, date(t.creation_date)]
          .filter(Boolean).forEach(s => left.push(P(s, { size: 16, color: '595959' })));
      }
      it.problems.forEach(s => left.push(P('LET OP: ' + s, { color: 'C00000', size: 18 })));
      for (const x of it.views) {
        if (!x.pictures.length) { right.push(P('LET OP: geen foto beschikbaar', { color: 'C00000' })); continue; }
        for (const pic of x.pictures) {
          const k = Math.min(430 / pic.width, 620 / pic.height);
          right.push(centre(img(pic.data, Math.round(pic.width * k), Math.round(pic.height * k), 'jpg')), P(''));
        }
        if (x.pictures[0].small) right.push(P('Alleen een lage resolutie beschikbaar.', { size: 16, color: 'C00000' }));
      }
      if (!right.length) right.push(P('Geen opgeslagen view.', { italics: true }));
      rows.push(new d.TableRow({ cantSplit: true, children: [cell(505, [P(i + 1 + '.', { bold: true })]), cell(3240, left), cell(6755, right)] }));
    });
    children.push(table([505, 3240, 6755], rows), P('Meetwaarden zijn berekend uit de opgeslagen meetpunten in Trimble Connect.', { size: 16, color: '595959' }));

    const footer = new d.Footer({ children: [new d.Paragraph({ children: [R(`Routeverkenning Trimble Europe B.V.${concept ? ' (concept)' : ''}   - `), new d.TextRun({ children: [d.PageNumber.CURRENT] }), R(' -')] })] });
    const doc = new d.Document({
      styles: { default: { document: { run: { font: 'Calibri', size: 22 }, paragraph: { spacing: { after: 0, line: 240, lineRule: 'auto' } } } } },
      sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 850, bottom: 850, left: 720, right: 680 } } }, footers: { default: footer }, children }] });
    return d.Packer.toBlob(doc);
  };
})();
