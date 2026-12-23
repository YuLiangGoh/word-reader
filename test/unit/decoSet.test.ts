import { readFileSync } from 'node:fs';
import { EditorState } from 'prosemirror-state';
import { Decoration, DecorationSet } from 'prosemirror-view';
import { describe, expect, it } from 'vitest';
import { DocxFile } from '../../src/model/DocxFile';
import { StyleSheet } from '../../src/shared/styles';
import { setStyles } from '../../webview/context';
import { createSet, quick } from '../../webview/decoSet';
import { commentsPlugin, layoutKey, layoutPlugin } from '../../webview/layout';

/** The set as plain data, visiting children through forChild the way the view does. */
function dump(set: any, node: any): unknown {
  const kids: unknown[] = [];
  node.forEach((child: any, offset: number) => {
    if (!child.isLeaf) kids.push(dump(set.forChild(offset, child), child));
  });
  return [set.local.map((d: any) => [d.from, d.to, d.type.attrs ?? d.type.side]), kids];
}

describe('layout decorations', () => {
  it('match what ProseMirror builds itself, before and after an edit', async () => {
    const file = await DocxFile.load(new Uint8Array(readFileSync('test/fixtures/sample.docx')));
    setStyles(new StyleSheet(file.payload(file.doc).parts));
    let state = EditorState.create({ doc: file.doc, plugins: [layoutPlugin(), commentsPlugin()] });
    const check = () => {
      const mine = layoutKey.getState(state)!.decos;
      const all = mine.find();
      expect(all.length).toBeGreaterThan(5);
      expect(dump(mine, state.doc)).toEqual(dump(DecorationSet.create(state.doc, [...all]), state.doc));
      expect(all.every((d) => !(d as any).inline)).toBe(true);
    };
    check();
    state = state.apply(state.tr.insertText('typed ', 3));
    check();
    state = state.apply(state.tr.split(5));
    check();
  });

  it('handles no decorations and widgets at the edges', async () => {
    const { doc } = await DocxFile.load(new Uint8Array(readFileSync('test/fixtures/simple.docx')));
    expect(createSet(doc, []).find()).toEqual([]);
    const w = (pos: number) => Decoration.widget(pos, () => null as any);
    const set = quick(createSet(doc, [w(doc.content.size), w(0), w(1)]));
    expect(set.find().map((d) => d.from).sort((a, b) => a - b)).toEqual([0, 1, doc.content.size]);
  });
});
