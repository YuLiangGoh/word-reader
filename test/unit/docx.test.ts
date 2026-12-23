import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import type { Node as PMNode } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { DocxFile } from '../../src/model/DocxFile';
import { balance, writeBody } from '../../src/model/docxWrite';
import { schema } from '../../src/shared/schema';
import { findAll, normalizeNamespaces, parseNodes, parseXml, nodesToXml, toXml } from '../../src/shared/xml';

const fixture = (n: string) => new Uint8Array(readFileSync(new URL(`../fixtures/${n}`, import.meta.url)));
const load = (n: string) => DocxFile.load(fixture(n));
const part = async (data: Uint8Array, path: string) => (await JSZip.loadAsync(data)).file(path)!.async('string');
const bodyXml = async (data: Uint8Array) => part(data, 'word/document.xml');
/** Replaces the first occurrence of some text. */
function edit(doc: PMNode, find: string, text: string): PMNode {
  let at = -1;
  doc.descendants((n, pos) => {
    if (at < 0 && n.isText && n.text!.includes(find)) at = pos + n.text!.indexOf(find);
    return at < 0;
  });
  expect(at).toBeGreaterThan(0);
  return EditorState.create({ doc }).tr.insertText(text, at, at + find.length).doc;
}

describe('loading and saving', () => {
  it('returns the original bytes when nothing changed', async () => {
    const data = fixture('sample.docx');
    const f = await DocxFile.load(data);
    expect(await f.serialize(f.doc)).toBe(data);
  });

  it('changes only the edited paragraph', async () => {
    const f = await load('sample.docx');
    const out = await f.serialize(edit(f.doc, 'Centred paragraph', 'Edited'));
    const [before, after] = [await bodyXml(fixture('sample.docx')), await bodyXml(out)];
    expect(after).toBe(before.replace('<w:t xml:space="preserve">Centred paragraph', '<w:t>Edited').replaceAll('<w:p></w:p>', '<w:p/>'));
  });

  it('leaves every other part of the file alone', async () => {
    for (const n of ['sample.docx', 'macros.docm']) {
      const f = await load(n);
      const a = await JSZip.loadAsync(fixture(n));
      const b = await JSZip.loadAsync(await f.serialize(edit(f.doc, 'a', 'b')));
      expect(Object.keys(b.files)).toEqual(Object.keys(a.files));
      for (const p of Object.keys(a.files)) {
        if (p === 'word/document.xml' || p === 'docProps/core.xml') continue;
        expect(await b.file(p)!.async('base64'), p).toBe(await a.file(p)!.async('base64'));
      }
    }
  });

  it('rebuilds the whole body from its attributes without losing content', async () => {
    const f = await load('sample.docx');
    const xml = nodesToXml(writeBody(f.doc, { originals: [], linkRel: () => 'x', imageRel: () => 'x', numUsed() {}, nextDrawingId: () => 1 }));
    const orig = await bodyXml(fixture('sample.docx'));
    for (const tag of ['w:p', 'w:tc', 'w:drawing', 'w:fldChar', 'w:bookmarkStart', 'w:hyperlink', 'w:sdt', 'w:ins', 'w:delText', 'w:footnoteReference', 'm:oMath', 'w:vMerge', 'w:gridBefore', 'w:sectPr']) {
      const count = (s: string) => s.match(new RegExp(`<${tag}[ />]`, 'g'))?.length;
      expect(count(xml), tag).toBe(count(orig));
    }
  });

  it('survives the trip to the editor and back', async () => {
    const f = await load('sample.docx');
    expect(schema.nodeFromJSON(JSON.parse(JSON.stringify(f.payload(f.doc).doc))).eq(f.doc)).toBe(true);
  });

  it('starts a new document from an empty file', async () => {
    const f = await load('empty.docx');
    const again = await DocxFile.load(await f.serialize(f.doc));
    expect(again.doc.textContent).toBe('');
  });

  it('explains files it cannot open', async () => {
    await expect(DocxFile.load(new TextEncoder().encode('not a zip'))).rejects.toThrow(/not a valid Word document/);
    await expect(DocxFile.load(new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0, 0]))).rejects.toThrow(/\.doc/);
  });

  it('opens restricted documents read-only', async () => {
    expect((await load('protected.docx')).isProtected).toBe(true);
    expect((await load('sample.docx')).isProtected).toBe(false);
  });
});

describe('paired markers', () => {
  const fix = (xml: string) => nodesToXml(balance(parseNodes(xml)));
  it('drops halves of bookmarks and fields', () => {
    expect(fix('<w:p><w:bookmarkEnd w:id="1"/><w:r><w:t>x</w:t></w:r><w:bookmarkStart w:id="2" w:name="b"/></w:p>')).toBe('<w:p><w:r><w:t>x</w:t></w:r></w:p>');
    expect(fix('<w:p><w:r><w:rPr><w:b/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:t>1</w:t></w:r></w:p>')).toBe('<w:p><w:r><w:t>1</w:t></w:r></w:p>');
  });
  it('keeps the first of a duplicated bookmark', () => {
    const b = '<w:p><w:bookmarkStart w:id="1" w:name="a"/><w:bookmarkEnd w:id="1"/></w:p>';
    expect(fix(b + b)).toBe(`${b}<w:p/>`);
  });
});

describe('xml', () => {
  it('round-trips entities and whitespace', () => {
    const s = '<a b="1 &amp; &quot;2&quot;">x &lt; y &amp; z<c/> </a>';
    expect(toXml(parseXml(s))).toBe(s);
  });
  it('drops characters XML cannot hold', () => {
    expect(toXml({ n: 'a', a: {}, c: ['x\u0001y\ud800z'] })).toBe('<a>xyz</a>');
  });
  it('gives unusual prefixes their usual names', () => {
    const r = normalizeNamespaces(parseXml('<ns0:document xmlns:ns0="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><ns0:p ns0:x="1"/></ns0:document>'));
    expect(findAll(r, 'w:p')[0].a).toEqual({ 'w:x': '1' });
  });
  it('rejects broken input', () => {
    expect(() => parseXml('<a><b></a>')).toThrow(/Invalid XML/);
  });
});

describe('content controls', () => {
  it('stay editable when a bookmark ends after their last paragraph', async () => {
    const zip = await JSZip.loadAsync(readFileSync('test/fixtures/simple.docx'));
    const xml = await zip.file('word/document.xml')!.async('string');
    const sdt = '<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:p><w:bookmarkStart w:id="900" w:name="x"/><w:r><w:t>inside</w:t></w:r></w:p><w:bookmarkEnd w:id="900"/></w:sdtContent></w:sdt>';
    zip.file('word/document.xml', xml.replace('<w:body>', `<w:body>${sdt}`));
    const file = await DocxFile.load(await zip.generateAsync({ type: 'uint8array' }));
    expect(file.doc.firstChild!.type.name).toBe('sdt');
    const edited = EditorState.create({ doc: file.doc }).tr.insertText('new ', 2).doc;
    const out = await (await JSZip.loadAsync(await file.serialize(edited))).file('word/document.xml')!.async('string');
    expect(out).toContain('new ');
    expect(out).toMatch(/<\/w:p><w:bookmarkEnd w:id="900"\/><\/w:sdtContent>/);
  });
});
