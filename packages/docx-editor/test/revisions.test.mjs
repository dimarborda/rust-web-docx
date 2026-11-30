// Tracked changes: the engine bindings DocxEditor calls (revisions_json, resolve_revision,
// resolve_all_revisions, set_show_revisions). The fixture has two authors, an insertion, a
// deletion and a formatting change.
// Run after `npm run build:wasm` with: npm test -w packages/docx-editor
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { initSync, DocxSession } from '../wasm/docx_engine.js';

initSync({ module: readFileSync(new URL('../wasm/docx_engine_bg.wasm', import.meta.url)) });

const fixture = readFileSync(new URL('./fixtures/revisiones.docx', import.meta.url));
const open = () => new DocxSession(fixture);
const revisions = s => JSON.parse(s.revisions_json());
const texts = s => JSON.parse(s.get_paragraphs_json()).map(p => p.text);
const reopen = s => new DocxSession(s.export_bytes());

/** Text items drawn on page 0: [{ text, caret }] where caret tells a caret line from drawn-only text */
const drawn = s => {
  // No watermark, the engine's built-in text measurement, every page
  const layout = JSON.parse(s.compute_canvas_layout_json(undefined, 0, undefined, false));
  const page = layout.pages[0];
  return page.items.filter(it => it.type === 'text').map(it => ({ text: it.text, caret: !!it.line }));
};

test('revisions() lists each change with author, kind and place', () => {
  const list = revisions(open());
  assert.deepEqual(list.map(r => [r.id, r.kind, r.author]), [
    ['0:1', 'delete', 'Ana'],
    ['0:2', 'insert', 'Luis'],
    ['1:3', 'insert', 'Ana'],
    ['2:4', 'format', 'Luis'],
  ]);
  assert.equal(list[0].text, 'treinta');
  assert.equal(list[0].length, 0);
  assert.equal(list[1].text, 'sesenta');
  assert.equal(list[1].offset, 'El plazo de entrega es de '.length);
});

test('deleted text is drawn but is not part of the paragraph text', () => {
  const s = open();
  assert.equal(texts(s)[0], 'El plazo de entrega es de sesenta días calendario.');
  const items = drawn(s);
  assert.ok(items.some(it => it.text === 'treinta' && !it.caret), 'struck-through text outside the caret lines');
  assert.ok(!items.some(it => it.caret && it.text.includes('treinta')));

  s.set_show_revisions(false);
  assert.ok(!drawn(s).some(it => it.text === 'treinta'), 'the final view hides it');
});

test('accepting and rejecting are undo steps and survive a save', () => {
  const s = open();
  const result = JSON.parse(s.resolve_revision('0:2', false, undefined));
  assert.equal(result.caret.paragraph, 0);
  s.resolve_revision('0:1', false, undefined);
  assert.equal(texts(s)[0], 'El plazo de entrega es de treinta días calendario.');
  assert.equal(texts(reopen(s))[0], 'El plazo de entrega es de treinta días calendario.');
  s.undo();
  s.undo();
  assert.equal(revisions(s).length, 4);
  assert.throws(() => s.resolve_revision('0:99', true, undefined), /No existe el cambio/);
});

test('accept all, or only one author', () => {
  const s = open();
  const { count } = JSON.parse(s.resolve_all_revisions(true, 'Ana', undefined));
  assert.equal(count, 2);
  assert.deepEqual(revisions(s).map(r => r.author), ['Luis', 'Luis']);
  JSON.parse(s.resolve_all_revisions(false, undefined, undefined));
  assert.deepEqual(revisions(s), []);
  assert.deepEqual(texts(reopen(s)), [
    'El plazo de entrega es de  días calendario.',
    'El pago se hará en dos cuotas contra entrega.',
    'Cláusula en negrita.',
  ]);
});

// ---------- Track changes mode (set_track_changes, track_changes_json) ----------

const tracked = (author = 'Marta') => {
  const s = DocxSession.new_blank(undefined);
  s.set_track_changes(author, '2026-11-30T12:00:00Z', false);
  return s;
};
const edit = (s, p1, o1, p2, o2, text) => JSON.parse(s.edit(p1, o1, p2, o2, text, undefined, false));

test('typing and deleting with track changes on record changes of the author', () => {
  const s = tracked();
  assert.deepEqual(JSON.parse(s.track_changes_json()), { enabled: true, author: 'Marta', document: false });
  edit(s, 0, 0, 0, 0, 'Plazo de treinta días');
  // Typing on extends the same insertion
  edit(s, 0, 21, 0, 21, '.');
  assert.deepEqual(revisions(s).map(r => [r.kind, r.author, r.text]), [['insert', 'Marta', 'Plazo de treinta días.']]);

  // Accepted, then edited again: the deletion stays in the document, not in the text
  s.resolve_all_revisions(true, undefined, undefined);
  const caret = edit(s, 0, 9, 0, 16, 'sesenta');
  assert.deepEqual(caret, { paragraph: 0, offset: 16 });
  assert.equal(texts(s)[0], 'Plazo de sesenta días.');
  assert.deepEqual(revisions(s).map(r => [r.kind, r.text]), [['delete', 'treinta'], ['insert', 'sesenta']]);
  assert.equal(texts(reopen(s))[0], 'Plazo de sesenta días.');

  // One undo step per edit
  s.undo();
  assert.equal(texts(s)[0], 'Plazo de treinta días.');
});

test('the code API is tracked and turning it off edits the text again', () => {
  const s = tracked();
  s.set_track_changes(undefined, undefined, false);
  edit(s, 0, 0, 0, 0, 'Firma {{nombre}}');
  s.set_track_changes('Marta', undefined, false);
  s.batch_replace(JSON.stringify([{ key: '{{nombre}}', value: 'Ana Pérez' }]));
  assert.equal(texts(s)[0], 'Firma Ana Pérez');
  const list = revisions(s);
  assert.deepEqual(list.map(r => [r.kind, r.text]), [['delete', '{{nombre}}'], ['insert', 'Ana Pérez']]);
  assert.match(list[0].date, /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ$/, 'the current time, as Word writes it');

  s.resolve_all_revisions(false, 'Marta', undefined);
  assert.equal(texts(s)[0], 'Firma {{nombre}}');
  s.set_track_changes(undefined, undefined, false);
  assert.equal(JSON.parse(s.track_changes_json()).enabled, false);
  edit(s, 0, 0, 0, 5, 'Sello');
  assert.equal(revisions(s).length, 0);
});
