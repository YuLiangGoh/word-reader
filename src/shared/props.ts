// Reading and changing w:rPr / w:pPr / w:tcPr fragments. Property order matters
// to strict readers, so changes always go through setProp.
import { el, frag1, kid, kids, toXml, type XEl } from './xml';

const ORDER: Record<string, string[]> = {
  'w:rPr': 'ins del moveFrom moveTo rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split(' '),
  'w:pPr': 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split(' '),
  'w:tcPr': 'cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange'.split(' '),
  'w:tblPr': 'tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription tblPrChange'.split(' '),
};
const rank = (container: string, name: string) => {
  const o = ORDER[container];
  const i = o ? o.indexOf(name.slice(2)) : -1;
  return i < 0 ? (name.startsWith('w:') ? 900 : 1000) : i; // w14:* effects go last
};

/** Returns a copy of a property container with one property replaced, added or (null) removed. */
export function setPropEl(props: XEl, name: string, value: XEl | null): XEl {
  const c = props.c.filter((x) => typeof x === 'string' || x.n !== name);
  if (value) {
    const r = rank(props.n, name);
    let at = c.findIndex((x) => typeof x !== 'string' && rank(props.n, x.n) > r);
    if (at < 0) at = c.length;
    c.splice(at, 0, value);
  }
  return { n: props.n, a: props.a, c };
}

/** Same on the string form kept in document attributes; '' means "no properties". */
export function setProp(src: string, container: string, name: string, value: XEl | null): string {
  const out = setPropEl(frag1(src) ?? el(container), name, value);
  return out.c.some((x) => typeof x !== 'string') || Object.keys(out.a).length ? toXml(out) : '';
}

/** Merges attributes into one property (undefined deletes an attribute). */
export function setPropAttrs(src: string, container: string, name: string, attrs: Record<string, string | undefined>): string {
  const old = kid(frag1(src), name);
  const a: Record<string, string> = { ...old?.a };
  for (const k in attrs) {
    const v = attrs[k];
    if (v === undefined) delete a[k];
    else a[k] = v;
  }
  return setProp(src, container, name, Object.keys(a).length ? { n: name, a, c: old?.c ?? [] } : null);
}

export const isOn = (e: XEl | undefined): boolean => {
  if (!e) return false;
  const v = e.a['w:val'];
  return v === undefined || !(v === '0' || v === 'false' || v === 'off');
};

export type Props = Record<string, XEl>;
const ATTR_MERGE = new Set(['w:spacing', 'w:ind', 'w:rFonts', 'w:lang']);

/** Layers a property container over already merged properties (style inheritance). */
export function mergeProps(base: Props, over: XEl | undefined): Props {
  if (!over) return base;
  const out: Props = { ...base };
  for (const p of kids(over)) {
    const b = out[p.n];
    if (b && ATTR_MERGE.has(p.n)) {
      const a = { ...b.a };
      if (p.n === 'w:ind') {
        // hanging and firstLine are alternatives; so are left/start and right/end.
        if (p.a['w:firstLine'] !== undefined) delete a['w:hanging'];
        if (p.a['w:hanging'] !== undefined) delete a['w:firstLine'];
        if (p.a['w:left'] !== undefined) delete a['w:start'];
        if (p.a['w:start'] !== undefined) delete a['w:left'];
      } else if (p.n === 'w:rFonts') {
        for (const k of ['ascii', 'hAnsi', 'eastAsia', 'cs']) {
          if (p.a[`w:${k}`] !== undefined) delete a[`w:${k}Theme`];
        }
      }
      out[p.n] = { n: p.n, a: Object.assign(a, p.a), c: [] };
    } else if (b && p.n === 'w:tabs') {
      const pos = new Set(kids(p).map((t) => t.a['w:pos']));
      out[p.n] = { n: p.n, a: {}, c: [...kids(b).filter((t) => !pos.has(t.a['w:pos'])), ...kids(p)] };
    } else out[p.n] = p;
  }
  return out;
}
export const propsOf = (src: string): Props => mergeProps({}, frag1(src));

/** A length in twentieths of a point; also accepts "12pt"-style universal measures. */
export function twips(v: string | undefined): number | undefined {
  if (v === undefined || v === '') return undefined;
  const m = /^(-?[\d.]+)(mm|cm|in|pt|pc|pi)?$/.exec(v);
  if (!m) return undefined;
  const n = Number(m[1]);
  const unit = { mm: 56.6929, cm: 566.929, in: 1440, pt: 20, pc: 240, pi: 240 }[m[2] ?? ''] ?? 1;
  return n * unit;
}
export const pt = (tw: number) => `${Math.round((tw / 20) * 100) / 100}pt`;
