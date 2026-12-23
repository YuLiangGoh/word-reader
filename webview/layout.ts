// Everything about how the document looks that depends on more than one node:
// list numbers, table styles, joined borders, page breaks and comment ranges.
// Kept as decorations, so it never touches the document.
import type { Node as PMNode } from 'prosemirror-model';
import { Plugin, PluginKey, type EditorState, type Transaction } from 'prosemirror-state';
import { TableMap } from 'prosemirror-tables';
import { Decoration, DecorationSet } from 'prosemirror-view';
import { ListCounter } from '../src/shared/numbering';
import { isOn, mergeProps, pt, twips, type Props } from '../src/shared/props';
import { fontStack, indentCss, isDark, visible } from '../src/shared/styles';
import { isSymbolFont } from '../src/shared/symbols';
import { frag, frag1, kid, kids, kidVal, toXml, type XEl } from '../src/shared/xml';
import { ctx } from './context';
import { createSet, quick } from './decoSet';

export interface Heading {
  pos: number;
  level: number;
  text: string;
}
interface Layout {
  /** Whole nodes and widgets only; see decoSet.ts. */
  decos: DecorationSet;
  comments: DecorationSet;
}
export const layoutKey = new PluginKey<Layout>('layout');

export function layoutPlugin(opts: { onHeadings?: (h: Heading[]) => void } = {}): Plugin<Layout> {
  return new Plugin<Layout>({
    key: layoutKey,
    state: {
      init: (_, state) => compute(state.doc),
      apply(tr, value, _old, state) {
        if (!tr.docChanged) return value;
        // Typing inside a paragraph can't change any of this: just move it along.
        if (onlyInline(tr)) return { decos: quick(value.decos.map(tr.mapping, tr.doc)), comments: value.comments.map(tr.mapping, tr.doc) };
        return compute(state.doc);
      },
    },
    props: {
      decorations(state: EditorState) {
        return layoutKey.getState(state)?.decos;
      },
    },
    view: opts.onHeadings
      ? (view) => {
          let timer = 0;
          const report = () => opts.onHeadings!(headings(view.state.doc));
          report();
          return {
            update(v, prev) {
              if (v.state.doc === prev.doc) return;
              clearTimeout(timer);
              timer = window.setTimeout(report, 250);
            },
            destroy: () => clearTimeout(timer),
          };
        }
      : undefined,
  });
}

/** Comment ranges, kept apart because they are the only decorations inside text. */
export const commentsPlugin = () => new Plugin({ props: { decorations: (state) => layoutKey.getState(state)?.comments } });

function onlyInline(tr: Transaction): boolean {
  for (let i = 0; i < tr.steps.length; i++) {
    let ok = true;
    const before = tr.docs[i];
    const after = tr.docs[i + 1] ?? tr.doc;
    const json = tr.steps[i].toJSON() as { stepType: string; slice?: { content?: { type: string; attrs?: { kind?: string } }[] } };
    if (json.stepType !== 'replace' && json.stepType !== 'addMark' && json.stepType !== 'removeMark') return false;
    if (json.slice?.content?.some((c) => c.type === 'atom')) return false;
    tr.steps[i].getMap().forEach((a, b, c, d) => {
      const s = before.resolve(a);
      const t = after.resolve(c);
      if (!s.sameParent(before.resolve(b)) || !s.parent.isTextblock || !t.sameParent(after.resolve(d)) || !t.parent.isTextblock) ok = false;
      // Deleting an anchor changes comment ranges.
      else before.nodesBetween(a, b, (n) => { if (n.type.name === 'atom') ok = false; });
    });
    if (!ok) return false;
  }
  return true;
}

export function headings(doc: PMNode): Heading[] {
  const out: Heading[] = [];
  doc.descendants((n, pos) => {
    if (n.type.name !== 'paragraph') return true;
    const level = ctx.styles.outlineLevel(n.attrs.ppr);
    const text = level ? n.textContent.trim() : '';
    if (text) out.push({ pos, level, text });
    return false;
  });
  return out;
}

const labelCache = new WeakMap<object, Map<string, string>>();

function compute(doc: PMNode): Layout {
  const decos: Decoration[] = [];
  const ranges: Decoration[] = [];
  const counter = new ListCounter(ctx.styles.numbering);
  const comments = new Map<string, number>();
  const anchors = (xml: string, pos: number) => {
    if (!xml.includes('w:commentRange')) return;
    for (const m of xml.matchAll(/<w:commentRange(Start|End)\b[^>]*?w:id="([^"]*)"/g)) {
      if (m[1] === 'Start') comments.set(m[2], pos);
      else {
        const from = comments.get(m[2]);
        if (from !== undefined && from < pos) ranges.push(Decoration.inline(from, pos, { class: 'commented', 'data-comment': m[2] }, { comment: m[2] }));
        comments.delete(m[2]);
      }
    }
  };

  doc.descendants((n, pos, parent, index) => {
    if (n.attrs.before) anchors(n.attrs.before, pos);
    if (n.attrs.tail) anchorsLater.push([n.attrs.tail, pos + n.nodeSize - 1]);
    if (n.type.name === 'table') {
      tableDecos(n, pos, decos);
      return true;
    }
    if (n.type.name === 'atom') {
      if (n.attrs.kind === 'marker') anchors(n.attrs.xml, pos);
      return false;
    }
    if (n.type.name !== 'paragraph') return true;
    anchors(n.attrs.lead, pos + 1);
    if (n.attrs.trail) anchorsLater.push([n.attrs.trail, pos + n.nodeSize - 1]);

    const ppr: string = n.attrs.ppr;
    const props = ctx.styles.paraProps(ppr);
    const cls: string[] = [];
    let style = '';
    const attrs: Record<string, string> = {};

    const list = ctx.styles.listOf(ppr);
    const label = list && counter.next(list.numId, list.ilvl);
    if (list && label) {
      attrs['data-label'] = label.text;
      cls.push('li');
      if (label.level.suff !== 'tab') cls.push('snug');
      let cache = labelCache.get(ctx.styles);
      if (!cache) labelCache.set(ctx.styles, (cache = new Map()));
      const key = `${list.numId}/${list.ilvl}/${ppr}`;
      let css = cache.get(key);
      if (css === undefined) cache.set(key, (css = `${indentCss(listIndent(ppr, list, label.level.el))};${labelCss(ppr, label.level.el)}`));
      style += css;
    }

    // Neighbours: contextual spacing and borders that run together
    const prev = parent && index > 0 ? parent.child(index - 1) : undefined;
    const next = parent && index + 1 < parent.childCount ? parent.child(index + 1) : undefined;
    const sameStyle = (o: PMNode | undefined) => o?.type.name === 'paragraph' && ctx.styles.paraStyleId(o.attrs.ppr) === ctx.styles.paraStyleId(ppr);
    if (isOn(props['w:contextualSpacing'])) {
      if (sameStyle(prev)) cls.push('no-sb');
      if (sameStyle(next)) cls.push('no-sa');
    }
    const box = boxKey(ppr);
    if (box) {
      if (prev?.type.name === 'paragraph' && boxKey(prev.attrs.ppr) === box) cls.push('join-up');
      if (next?.type.name === 'paragraph' && boxKey(next.attrs.ppr) === box) cls.push('join-down');
    }
    // The empty paragraph Word requires after a nested table or at the end of a cell takes almost no room.
    if (!n.childCount && !next && prev?.type.name === 'table' && parent?.type.name === 'table_cell') cls.push('tiny');

    if (cls.length || style) decos.push(Decoration.node(pos, pos + n.nodeSize, { class: cls.join(' '), ...(style ? { style } : {}), ...attrs }));

    if (isOn(props['w:pageBreakBefore']) && pos > 0 && parent === doc) decos.push(breakWidget(pos, 'Page break'));
    const sect = kid(frag1(ppr), 'w:sectPr');
    if (sect) decos.push(breakWidget(pos + n.nodeSize, kidVal(sect, 'w:type') === 'continuous' ? 'Section break (continuous)' : 'Section break', 1));
    return true;
  });
  for (const [xml, pos] of anchorsLater) anchors(xml, pos);
  anchorsLater.length = 0;
  return { decos: quick(createSet(doc, decos)), comments: DecorationSet.create(doc, ranges) };
}
const anchorsLater: [string, number][] = [];

function breakWidget(pos: number, label: string, side = -1): Decoration {
  return Decoration.widget(
    pos,
    () => {
      const d = document.createElement('div');
      d.className = `page-break${label.includes('continuous') ? ' thin' : ''}`;
      d.dataset.label = label;
      d.contentEditable = 'false';
      return d;
    },
    { side, key: label, ignoreSelection: true },
  );
}

function boxKey(ppr: string): string {
  const p = ctx.styles.paraProps(ppr);
  if (!p['w:pBdr'] && !p['w:shd']) return '';
  const ind = p['w:ind']?.a ?? {};
  return [p['w:pBdr'], p['w:shd']].map((x) => (x ? toXml(x) : '')).join('') + JSON.stringify([ind['w:left'], ind['w:right']]);
}

/** Indents: list level over style when the list is applied directly; the style wins when it owns the list. */
function listIndent(ppr: string, list: { direct: boolean }, lvl: XEl): Record<string, string> {
  const s = ctx.styles;
  let p: Props = {};
  const lvlPpr = kid(lvl, 'w:pPr');
  const onlyInd = (e: XEl | undefined): XEl | undefined => {
    const i = kid(e, 'w:ind');
    return i && { n: 'w:pPr', a: {}, c: [i] };
  };
  if (list.direct) p = mergeProps(s.chainProps(s.paraStyleId(ppr), 'w:pPr'), onlyInd(lvlPpr));
  else {
    for (const st of s.chain(s.paraStyleId(ppr))) {
      const sp = kid(st.el, 'w:pPr');
      if (kid(sp, 'w:numPr')) p = mergeProps(p, onlyInd(lvlPpr));
      p = mergeProps(p, onlyInd(sp));
    }
  }
  return mergeProps(p, onlyInd(frag1(ppr)))['w:ind']?.a ?? {};
}

function labelCss(ppr: string, lvl: XEl): string {
  const s = ctx.styles;
  const mark = kid(frag1(ppr), 'w:rPr');
  const p = mergeProps(s.runProps(ppr, mark ? toXml(mark) : ''), kid(lvl, 'w:rPr'));
  const out: string[] = [`--lb:${isOn(p['w:b']) ? 'bold' : 'normal'}`, `--li:${isOn(p['w:i']) ? 'italic' : 'normal'}`];
  const f = s.font(p['w:rFonts']);
  if (f && !isSymbolFont(f) && f !== 'Courier New') out.push(`--lf:${fontStack(f)}`);
  const c = s.color(p['w:color']);
  if (c) out.push(`--lc:#${c}`);
  const sz = Number(p['w:sz']?.a['w:val']);
  if (sz) out.push(`--ls:${sz / 2}pt`);
  return out.join(';');
}

// ---------------------------------------------------------------------------
// Tables

const SIDES = ['top', 'right', 'bottom', 'left'] as const;
type Side = (typeof SIDES)[number];
const sideEl = (e: XEl | undefined, side: string) =>
  kid(e, `w:${side}`) ?? (side === 'left' ? kid(e, 'w:start') : side === 'right' ? kid(e, 'w:end') : undefined);

function lookFlags(tblPr: XEl | undefined) {
  const l = kid(tblPr, 'w:tblLook');
  const bits = parseInt(l?.a['w:val'] ?? '04A0', 16);
  const f = (attr: string, bit: number) => {
    const v = l?.a[`w:${attr}`];
    return v !== undefined ? v === '1' || v === 'true' || v === 'on' : (bits & bit) !== 0;
  };
  return { firstRow: f('firstRow', 0x20), lastRow: f('lastRow', 0x40), firstCol: f('firstColumn', 0x80), lastCol: f('lastColumn', 0x100), hBand: !f('noHBand', 0x200), vBand: !f('noVBand', 0x400) };
}

function tableDecos(table: PMNode, pos: number, out: Decoration[]) {
  const s = ctx.styles;
  const tblPr = frag1(table.attrs.tblpr);
  const styleId = kidVal(tblPr, 'w:tblStyle') ?? s.defaultTable;
  const chain = s.chain(styleId);
  const stylePr = s.chainProps(styleId, 'w:tblPr');
  const direct = mergeProps({}, tblPr);
  const look = lookFlags(tblPr);
  const rowBand = Number(stylePr['w:tblStyleRowBandSize']?.a['w:val'] ?? 1) || 1;
  const colBand = Number(stylePr['w:tblStyleColBandSize']?.a['w:val'] ?? 1) || 1;
  const cond = (type: string) =>
    chain.flatMap((st) => kids(st.el).filter((e) => e.n === 'w:tblStylePr' && e.a['w:type'] === type));

  const border = (side: string) => sideEl(direct['w:tblBorders'], side) ?? sideEl(stylePr['w:tblBorders'], side);
  const baseR = s.chainProps(styleId, 'w:rPr');
  const baseP = s.chainProps(styleId, 'w:pPr');
  const baseTc = s.chainProps(styleId, 'w:tcPr');
  const margin = (side: Side) => twips((sideEl(direct['w:tblCellMar'], side) ?? sideEl(stylePr['w:tblCellMar'], side))?.a['w:w']);

  const map = TableMap.get(table);
  const { width: cols, height: rows } = map;
  const condCache = new Map<string, XEl[]>();
  const condEls = (t: string) => {
    let c = condCache.get(t);
    if (!c) condCache.set(t, (c = cond(t)));
    return c;
  };

  let rowPos = pos + 1;
  table.forEach((row) => {
    const pre = frag(row.attrs.pre);
    const trPr = pre.find((e) => e.n === 'w:trPr');
    const h = twips(kidVal(trPr, 'w:trHeight'));
    if (h) out.push(Decoration.node(rowPos, rowPos + row.nodeSize, { style: `height:${pt(h)}` }));
    row.forEach((cell, off) => {
      const at = rowPos + 1 + off;
      if (cell.attrs.ghost) return;
      const rect = map.findCell(at - pos - 1);
      const css: string[] = [];
      const edge: Record<Side, XEl | undefined> = {
        top: rect.top === 0 ? border('top') : border('insideH'),
        bottom: rect.bottom === rows ? border('bottom') : border('insideH'),
        left: rect.left === 0 ? border('left') : border('insideV'),
        right: rect.right === cols ? border('right') : border('insideV'),
      };
      let shd = baseTc['w:shd'];
      let vAlign = baseTc['w:vAlign'];
      let rp = baseR;
      let pp = baseP;
      // Conditional formats, weakest first, each with the block of cells it covers.
      const apply = (type: string, top: number, bottom: number, left: number, right: number) => {
        for (const c of condEls(type)) {
          const tc = kid(c, 'w:tcPr');
          shd = kid(tc, 'w:shd') ?? shd;
          vAlign = kid(tc, 'w:vAlign') ?? vAlign;
          rp = mergeProps(rp, kid(c, 'w:rPr'));
          pp = mergeProps(pp, kid(c, 'w:pPr'));
          for (const b of [kid(kid(c, 'w:tblPr'), 'w:tblBorders'), kid(tc, 'w:tcBorders')]) {
            if (!b) continue;
            edge.top = sideEl(b, rect.top <= top ? 'top' : 'insideH') ?? edge.top;
            edge.bottom = sideEl(b, rect.bottom >= bottom ? 'bottom' : 'insideH') ?? edge.bottom;
            edge.left = sideEl(b, rect.left <= left ? 'left' : 'insideV') ?? edge.left;
            edge.right = sideEl(b, rect.right >= right ? 'right' : 'insideV') ?? edge.right;
          }
        }
      };
      const isFirstRow = look.firstRow && rect.top === 0;
      const isLastRow = look.lastRow && rect.bottom === rows && rows > 1;
      const isFirstCol = look.firstCol && rect.left === 0;
      const isLastCol = look.lastCol && rect.right === cols;
      const r0 = look.firstRow ? 1 : 0;
      const c0 = look.firstCol ? 1 : 0;
      apply('wholeTable', 0, rows, 0, cols);
      if (look.vBand && !isFirstCol && !isLastCol) {
        const b = Math.floor((rect.left - c0) / colBand);
        apply(b % 2 ? 'band2Vert' : 'band1Vert', 0, rows, c0 + b * colBand, c0 + (b + 1) * colBand);
      }
      if (look.hBand && !isFirstRow && !isLastRow) {
        const b = Math.floor((rect.top - r0) / rowBand);
        apply(b % 2 ? 'band2Horz' : 'band1Horz', r0 + b * rowBand, r0 + (b + 1) * rowBand, 0, cols);
      }
      if (isFirstCol) apply('firstCol', 0, rows, 0, 1);
      if (isLastCol) apply('lastCol', 0, rows, cols - 1, cols);
      if (isFirstRow) apply('firstRow', 0, 1, 0, cols);
      if (isLastRow) apply('lastRow', rows - 1, rows, 0, cols);
      if (isFirstRow && isFirstCol) apply('nwCell', 0, 1, 0, 1);
      if (isFirstRow && isLastCol) apply('neCell', 0, 1, cols - 1, cols);
      if (isLastRow && isFirstCol) apply('swCell', rows - 1, rows, 0, 1);
      if (isLastRow && isLastCol) apply('seCell', rows - 1, rows, cols - 1, cols);

      const tcPr = frag1(cell.attrs.tcpr);
      const own = kid(tcPr, 'w:tcBorders');
      let bordered = false;
      for (const side of SIDES) {
        const b = sideEl(own, side) ?? edge[side];
        if (visible(b)) bordered = true;
        if (b) css.push(`border-${side}:${s.borderCss(b)}`);
      }
      const fill = s.shade(kid(tcPr, 'w:shd') ?? shd ?? direct['w:shd']);
      if (fill) css.push(`background-color:#${fill}${isDark(fill) ? ';--auto:#fff;color:#fff' : ''}`);
      const va = kidVal(tcPr, 'w:vAlign') ?? vAlign?.a['w:val'];
      if (va && va !== 'top') css.push(`vertical-align:${va === 'center' ? 'middle' : 'bottom'}`);
      const mar = kid(tcPr, 'w:tcMar');
      css.push(`padding:${SIDES.map((sd) => pt(twips(sideEl(mar, sd)?.a['w:w']) ?? margin(sd) ?? (sd === 'left' || sd === 'right' ? 108 : 0))).join(' ')}`);
      const dir = kidVal(tcPr, 'w:textDirection');
      if (dir === 'btLr') css.push('writing-mode:sideways-lr');
      else if (dir === 'tbRl' || dir === 'tbRlV') css.push('writing-mode:vertical-rl');
      css.push(s.runCss(rp), s.paraCss(pp));
      out.push(Decoration.node(at, at + cell.nodeSize, { style: css.filter(Boolean).join(';'), ...(bordered ? {} : { class: 'guide' }) }));
    });
    rowPos += row.nodeSize;
  });
}

