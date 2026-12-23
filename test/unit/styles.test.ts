import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocxFile } from '../../src/model/DocxFile';
import { formatNumber, ListCounter } from '../../src/shared/numbering';
import { setProp, setPropAttrs } from '../../src/shared/props';
import { StyleSheet } from '../../src/shared/styles';
import { el } from '../../src/shared/xml';

const f = await DocxFile.load(new Uint8Array(readFileSync(new URL('../fixtures/sample.docx', import.meta.url))));
const s = new StyleSheet(f.payload(f.doc).parts);

describe('styles', () => {
  it('inherits through basedOn and theme fonts', () => {
    const look = s.look('<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>', '');
    expect(look).toMatchObject({ font: 'Calibri Light', size: 16, color: '2F5496', b: false });
  });
  it('knows heading levels, and that a contents heading is not one', () => {
    expect(s.outlineLevel('<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>')).toBe(2);
    expect(s.outlineLevel('<w:pPr><w:pStyle w:val="TOCHeading"/></w:pPr>')).toBe(0);
    expect(s.outlineLevel('')).toBe(0);
  });
  it('keeps properties in schema order', () => {
    let r = setProp('', 'w:rPr', 'w:sz', el('w:sz', { 'w:val': 24 }));
    r = setProp(r, 'w:rPr', 'w:b', el('w:b'));
    expect(r).toBe('<w:rPr><w:b/><w:sz w:val="24"/></w:rPr>');
    expect(setProp(setProp(r, 'w:rPr', 'w:b', null), 'w:rPr', 'w:sz', null)).toBe('');
    expect(setPropAttrs('<w:pPr><w:ind w:left="720"/></w:pPr>', 'w:pPr', 'w:ind', { 'w:left': undefined })).toBe('');
  });
});

describe('numbering', () => {
  it('formats numbers', () => {
    expect(formatNumber(14, 'lowerRoman')).toBe('xiv');
    expect(formatNumber(28, 'upperLetter')).toBe('BB');
    expect(formatNumber(22, 'ordinal')).toBe('22nd');
    expect(formatNumber(21, 'chineseCounting')).toBe('二十一');
  });
  it('counts levels and restarts', () => {
    const c = new ListCounter(s.numbering);
    const seq: [string, number][] = [['2', 0], ['2', 1], ['2', 1], ['2', 0], ['2', 1], ['3', 0], ['2', 0]];
    expect(seq.map(([n, l]) => c.next(n, l)!.text)).toEqual(['1.', '1.1.', '1.2.', '2.', '2.1.', '1.', '2.']);
  });
  it('gives each new numbered list its own count', () => {
    const c = new ListCounter(s.numbering);
    const base = s.numbering.base;
    expect(s.numbering.isBullet(String(base + 1))).toBe(true);
    expect([base + 2, base + 2, base + 3].map((n) => c.next(String(n), 0)!.text)).toEqual(['1.', '2.', '1.']);
  });
});
