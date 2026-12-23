// Leest en schrijft een lijstje als markdown, in de notatie van de Obsidian-plugin Tasks:
//
//   - [ ] Tandarts bellen (09:30) ➕ 2026-12-23 ⏳ 2026-12-28
//       Omschrijving, ingesprongen onder de taak
//
// ➕ gemaakt, ⏳ gepland, ✅ afgevinkt. In het archief staat de lijst tussen haakjes achter de taak.
// Alles wat geen taak is (koppen, losse tekst, andere symbolen) blijft staan zoals het in het bestand stond.
(function (root) {
  'use strict';

  const TASK = /^ {0,3}([-*+]|\d{1,9}[.)])[ \t]+\[([ xX])\](?:[ \t]+(.*))?$/;
  const MARKER = /^( {0,3})(?:[-*+]|\d{1,9}[.)])(?=[ \t])/;
  const INDENTED = /^(?: {2,}| ?\t)/;
  const DATE = '(\\d{4}-\\d{2}-\\d{2})';
  const FIELDS = [
    ['created', new RegExp('\\s*➕\\uFE0F?\\s*' + DATE, 'gu')],
    ['planned', new RegExp('\\s*[⏳⌛]\\uFE0F?\\s*' + DATE, 'gu')],
    ['completed', new RegExp('\\s*✅\\uFE0F?\\s*' + DATE, 'gu')]
  ];

  // ---------- één taak ----------
  function parseContent(content, inArchive) {
    const t = { title: content, created: null, planned: null, time: null, completed: null, list: null };
    for (const [key, re] of FIELDS) {
      t.title = t.title.replace(re, (_, date) => { if (!t[key]) t[key] = date; return ' '; });
    }
    t.title = t.title.replace(/\s+/g, ' ').trim();
    if (inArchive) {
      const m = /^(.*\S)\s*\(((?:[^()]|\([^()]*\))+)\)$/.exec(t.title);
      if (m) { t.title = m[1]; t.list = m[2]; }
    }
    if (t.planned) {
      const m = /^(.*\S)\s*\(((?:[01]?\d|2[0-3]):[0-5]\d)\)$/.exec(t.title);
      if (m) { t.title = m[1]; t.time = m[2].padStart(5, '0'); }
    }
    return t;
  }

  // De tekst achter het vinkje. Dit is ook het kenmerk waarmee een taak wordt teruggevonden.
  function content(t) {
    return [
      t.title,
      t.planned && t.time ? '(' + t.time + ')' : '',
      t.list ? '(' + t.list + ')' : '',
      t.created ? '➕ ' + t.created : '',
      t.planned ? '⏳ ' + t.planned : '',
      t.completed ? '✅ ' + t.completed : ''
    ].filter(Boolean).join(' ');
  }

  function dedent(lines) {
    const flat = lines.map((l) => l.replace(/^[ \t]+/, (w) => w.replace(/\t/g, '    ')));
    const depth = Math.min(...flat.filter((l) => l.trim()).map((l) => /^ */.exec(l)[0].length));
    return flat.map((l) => l.slice(depth).trimEnd()).join('\n').trim();
  }

  function makeBlock(t) {
    const note = (t.note || '').replace(/\r\n?/g, '\n').trimEnd();
    const lines = ['- [' + (t.done ? 'x' : ' ') + '] ' + content(t)];
    if (note.trim()) for (const l of note.split('\n')) lines.push(l.trim() ? '    ' + l.trimEnd() : '');
    return Object.assign({}, t, { task: true, note: note.trim(), key: content(t), lines });
  }

  // ---------- heel bestand ----------
  function parse(text, inArchive) {
    text = (text || '').replace(/^\uFEFF/, '');
    const doc = { eol: text.includes('\r\n') ? '\r\n' : '\n', front: [], blocks: [], ordered: false };
    const lines = text.split(/\r?\n/);
    if (lines[lines.length - 1] === '') lines.pop();
    let i = 0;
    if (lines[0] === '---') {
      const end = lines.indexOf('---', 1);
      if (end > 0) { doc.front = lines.slice(0, end + 1); i = end + 1; }
    }
    let fence = false;
    let firstMarker = '';
    while (i < lines.length) {
      const line = lines[i];
      if (/^ {0,3}(```|~~~)/.test(line)) fence = !fence;
      const m = fence ? null : TASK.exec(line);
      if (!m) { doc.blocks.push({ line }); i++; continue; }
      let end = i + 1;
      for (let j = end; j < lines.length; j++) {
        if (INDENTED.test(lines[j]) && lines[j].trim()) end = j + 1;
        else if (lines[j].trim()) break;
      }
      const key = (m[3] || '').trim();
      const own = lines.slice(i, end);
      firstMarker = firstMarker || m[1];
      doc.blocks.push(Object.assign(parseContent(key, inArchive), {
        task: true, done: m[2] !== ' ', key, lines: own,
        note: own.length > 1 ? dedent(own.slice(1)) : ''
      }));
      i = end;
    }
    const setting = doc.front.map((l) => /^genummerd:\s*(\S+)\s*$/i.exec(l)).find(Boolean);
    doc.ordered = setting ? /^(true|ja)$/i.test(setting[1]) : /^\d/.test(firstMarker);
    return doc;
  }

  function serialize(doc) {
    const out = doc.front.slice();
    let n = 0;
    for (const b of doc.blocks) {
      if (!b.task) { out.push(b.line); continue; }
      n++;
      const first = b.lines[0].replace(MARKER, (all, lead) =>
        doc.ordered ? lead + n + '.' : /\d/.test(all) ? lead + '-' : all);
      out.push(first, ...b.lines.slice(1));
    }
    return out.join(doc.eol) + doc.eol;
  }

  const tasks = (doc) => doc.blocks.filter((b) => b.task);

  // Verwijzing naar een taak. Bij taken met precies dezelfde tekst telt de hoeveelste het is.
  function ref(doc, block) {
    return { key: block.key, nth: tasks(doc).filter((b) => b.key === block.key).indexOf(block) };
  }

  function find(doc, r) {
    const same = tasks(doc).filter((b) => b.key === r.key);
    return same[r.nth] || same[same.length - 1] || null;
  }

  // Bestaat het bestand alleen uit taken, koppen en witregels? Alleen dan ruimt de app er zelf in op.
  const isPureList = (doc) => doc.blocks.every((b) => b.task || !b.line.trim() || /^#{1,6} /.test(b.line));

  // ---------- wijzigingen ----------
  function insert(doc, blocks, position) {
    const existing = tasks(doc);
    if (position != null && position < existing.length) {
      doc.blocks.splice(doc.blocks.indexOf(existing[position]), 0, ...blocks);
    } else if (existing.length) {
      doc.blocks.splice(doc.blocks.indexOf(existing[existing.length - 1]) + 1, 0, ...blocks);
    } else {
      while (doc.blocks.length && !doc.blocks[doc.blocks.length - 1].line.trim()) doc.blocks.pop();
      if (doc.blocks.length) doc.blocks.push({ line: '' });
      doc.blocks.push(...blocks);
    }
  }

  function setOrdered(doc, ordered) {
    doc.ordered = ordered;
    let front = doc.front.filter((l) => !/^genummerd:/i.test(l));
    if (ordered) front = front.length ? [...front.slice(0, -1), 'genummerd: true', '---'] : ['---', 'genummerd: true', '---'];
    else if (front.length === 2) front = [];
    doc.front = front;
  }

  // Voert één wijziging uit. Geeft false als de taak er niet (meer) is.
  function apply(doc, op) {
    if (op.type === 'add') { insert(doc, op.tasks.map(makeBlock), op.position); return true; }
    if (op.type === 'list') {
      if (op.ordered != null && op.ordered !== doc.ordered) setOrdered(doc, op.ordered);
      if (op.rename) {
        const head = doc.blocks.find((b) => !b.task && b.line.trim());
        if (head && head.line.trim() === '# ' + op.rename.from) head.line = '# ' + op.rename.to;
      }
      return true;
    }
    const block = find(doc, op.ref);
    if (!block) return false;
    const at = doc.blocks.indexOf(block);
    if (op.type === 'remove') { doc.blocks.splice(at, 1); return true; }
    if (op.type === 'edit') { doc.blocks[at] = makeBlock(Object.assign({}, block, op.set)); return true; }
    if (op.type === 'move') {
      const target = op.before ? find(doc, op.before) : null;
      if (op.before && !target) return false;
      if (target === block) return true;
      const order = tasks(doc).filter((b) => b !== block);
      order.splice(target ? order.indexOf(target) : order.length, 0, block);
      let n = 0;
      doc.blocks = doc.blocks.map((b) => (b.task ? order[n++] : b)); // andere regels blijven op hun plek
      return true;
    }
    return false;
  }

  function newList(name, ordered) {
    const doc = parse('# ' + name + '\n');
    if (ordered) setOrdered(doc, true);
    return serialize(doc);
  }

  // Tekst met meerdere taken splitsen: op regels, en desgewenst op komma's en "en".
  function split(text, commas) {
    const bullet = /^\s*(?:[-*•–]|\d{1,3}[.)])\s+(?:\[[ xX]\]\s+)?/;
    let parts = text.split(/\n+/).filter((s) => s.trim());
    if (commas && parts.length === 1) {
      parts = parts[0].replace(bullet, '').split(/;\s*|,(?!\d)\s*|(?<=[^\d\s]{3})[.!?]\s+(?=\S)/).filter((s) => s.trim());
      if (parts.length > 1) parts.push(...parts.pop().replace(/^\s*en\s+/i, '').split(/\s+en\s+/i));
    }
    return parts.map((s) => s.replace(bullet, '').replace(/[.,;]+\s*$/, '').replace(/\s+/g, ' ').trim())
      .filter(Boolean).map((s) => s[0].toUpperCase() + s.slice(1, 500));
  }

  const api = { parse, serialize, tasks, ref, find, apply, content, newList, isPureList, split };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.LijstMd = api;
})(typeof window !== 'undefined' ? window : globalThis);
