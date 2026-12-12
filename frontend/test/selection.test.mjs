import { test, after } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';
import { Schema } from '@tiptap/pm/model';
import { EditorState, TextSelection } from '@tiptap/pm/state';

const server = await createServer({ server: { middlewareMode: true, hmr: false }, optimizeDeps: { noDiscovery: true } });
after(() => server.close());
const { applySuggestionHunks, rejectAllChanges, acceptAllChanges } =
  await server.ssrLoadModule('/src/trackChanges.ts');

const change = { attrs: { changeId: {}, author: {}, date: {} } };
const schema = new Schema({
  nodes: {
    doc: { content: 'paragraph+' },
    paragraph: { content: 'text*' },
    text: { inline: true },
  },
  marks: { bold: {}, insertion: change, deletion: change },
});

function editorForSelection(from = 6, to = 15) {
  const para = text => schema.node('paragraph', null, [schema.text(text, [schema.mark('bold')])]);
  const doc = schema.node('doc', null, [para('Keep old'), para('word here')]);
  const editor = {
    state: EditorState.create({ doc, selection: TextSelection.create(doc, from, to) }),
    view: { dispatch(tr) { editor.state = editor.state.apply(tr); } },
  };
  return editor;
}

const hunks = [
  { op: 'delete', text: 'old' }, { op: 'insert', text: 'new' },
  { op: 'equal', text: '\n' }, { op: 'equal', text: 'word' },
];

test('multi-paragraph acceptance preserves surrounding text and bold marks', () => {
  const editor = editorForSelection();
  assert.ok(applySuggestionHunks(editor, hunks));
  assert.ok(acceptAllChanges(editor));
  assert.equal(editor.state.doc.child(0).textContent, 'Keep new');
  assert.equal(editor.state.doc.child(1).textContent, 'word here');
  editor.state.doc.descendants(node => {
    if (node.isText) assert.deepEqual(node.marks.map(mark => mark.type.name), ['bold']);
  });
});

test('reject restores the original document exactly', () => {
  const editor = editorForSelection();
  const original = editor.state.doc;
  assert.ok(applySuggestionHunks(editor, hunks));
  assert.ok(rejectAllChanges(editor));
  assert.ok(editor.state.doc.eq(original));
});

test('a collapsed or stale selection cannot trigger document replacement', () => {
  for (const editor of [editorForSelection(6, 6), editorForSelection(5, 15)]) {
    const original = editor.state.doc;
    assert.equal(applySuggestionHunks(editor, hunks), false);
    assert.ok(editor.state.doc.eq(original));
  }
});
