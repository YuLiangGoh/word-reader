// What rendering needs to know about the open document. One per page load.
import type { Rel } from '../src/shared/docxParse';
import { mergeProps, propsOf } from '../src/shared/props';
import { hooks } from '../src/shared/schema';
import { StyleSheet, visible } from '../src/shared/styles';
import { frag1, kids, kidVal } from '../src/shared/xml';

export const ctx = {
  styles: new StyleSheet({ styles: '', theme: '', numbering: '', settings: '' }),
  media: {} as Record<string, string>,
  rels: {} as Record<string, Rel>,
  /** Page geometry in px. */
  page: { w: 794, h: 1123, top: 96, right: 96, bottom: 96, left: 96 },
};

const runCache = new Map<string, { cls: string; css: string }>();
const paraCache = new Map<string, { cls: string; css: string; tag: string }>();

export function setStyles(s: StyleSheet) {
  ctx.styles = s;
  runCache.clear();
  paraCache.clear();
}

hooks.run = (m) => {
  const rpr: string = m.attrs.rpr;
  let v = runCache.get(rpr);
  if (!v) {
    const id = kidVal(frag1(rpr), 'w:rStyle');
    v = { cls: id && ctx.styles.styles.has(id) ? ctx.styles.cls(id) : '', css: ctx.styles.runCss(propsOf(rpr)) };
    runCache.set(rpr, v);
  }
  return v;
};
hooks.para = (n) => {
  const ppr: string = n.attrs.ppr;
  let v = paraCache.get(ppr);
  if (!v) {
    const s = ctx.styles;
    const eff = s.paraProps(ppr);
    const boxed = kids(eff['w:pBdr']).some(visible) || !!s.shade(eff['w:shd']);
    const level = s.outlineLevel(ppr);
    v = {
      cls: `${s.cls(s.paraStyleId(ppr))}${boxed ? ' bx' : ''}`,
      css: s.paraCss(mergeProps({}, frag1(ppr)), eff),
      tag: level >= 1 && level <= 6 ? `h${level}` : 'p',
    };
    paraCache.set(ppr, v);
  }
  return v;
};
hooks.media = (ref) => (ref.startsWith('data:') ? ref : ctx.media[ref] ?? '');
