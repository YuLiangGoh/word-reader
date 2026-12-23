// Editor document → WordprocessingML. Blocks that didn't change are written back
// from their original XML; the rest is rebuilt from the XML kept in attributes.
import type { Mark, Node as PMNode } from 'prosemirror-model';
import { setPropEl } from '../shared/props';
import { el, frag as cachedFrag, isEl, kid, kids, type XEl, type XNode } from '../shared/xml';

// Parsed fragments are shared; balance() tells elements apart by identity, so each use needs its own copy.
const copy = (e: XEl): XEl => ({ n: e.n, a: e.a, c: e.c.map((c) => (isEl(c) ? copy(c) : c)) });
const frag = (s: string) => cachedFrag(s).map(copy);
const frag1 = (s: string): XEl | undefined => frag(s)[0];

export interface WriteContext {
  originals: { el: XEl; node: PMNode }[];
  /** Relationship id for a hyperlink target. */
  linkRel(href: string): string;
  /** Stores a picture (data: URI) and returns its relationship id. */
  imageRel(dataUri: string): string;
  numUsed(numId: string): void;
  nextDrawingId(): number;
}

export function writeBody(doc: PMNode, ctx: WriteContext): XNode[] {
  const w = new Writer(ctx);
  const out = w.blocks(doc);
  out.push(...frag(doc.attrs.tail));
  if (doc.attrs.sect) out.push(frag1(doc.attrs.sect)!);
  return balance(out);
}

class Writer {
  private readonly used = new Set<number>();
  constructor(private readonly ctx: WriteContext) {}

  blocks(parent: PMNode): XNode[] {
    const out: XNode[] = [];
    parent.forEach((n) => {
      if (n.attrs.before) out.push(...frag(n.attrs.before));
      out.push(this.block(n));
    });
    return out;
  }

  private block(n: PMNode): XEl {
    const src: number | null = n.attrs.src;
    const orig = src !== null ? this.ctx.originals[src] : undefined;
    const first = src !== null && !this.used.has(src);
    if (src !== null) this.used.add(src);
    if (orig && first && orig.node.eq(n)) return orig.el;
    switch (n.type.name) {
      case 'paragraph':
        return this.paragraph(n, first);
      case 'table':
        return this.table(n);
      case 'sdt':
        return fillWrap(frag1(n.attrs.xml)!, [...this.blocks(n), ...frag(n.attrs.tail)]);
      default:
        return frag1(n.attrs.xml) ?? el('w:p');
    }
  }

  private paragraph(n: PMNode, keepIds: boolean): XEl {
    const a: Record<string, string> = n.attrs.attrs ? { ...JSON.parse(n.attrs.attrs) } : {};
    if (!keepIds) {
      // A copy of a paragraph must not repeat its id.
      delete a['w14:paraId'];
      delete a['w14:textId'];
    }
    const c: XNode[] = [];
    const ppr = frag1(n.attrs.ppr);
    if (ppr) {
      c.push(ppr);
      const num = kid(kid(ppr, 'w:numPr'), 'w:numId')?.a['w:val'];
      if (num) this.ctx.numUsed(num);
    }
    c.push(...frag(n.attrs.lead));
    const items: PMNode[] = [];
    n.forEach((i) => items.push(i));
    c.push(...this.inline(items, 0, false));
    c.push(...frag(n.attrs.trail));
    return { n: 'w:p', a, c };
  }

  private inline(items: PMNode[], level: number, deleted: boolean): XNode[] {
    const out: XNode[] = [];
    let i = 0;
    while (i < items.length) {
      const wrap = wrapsOf(items[i])[level];
      let j = i + 1;
      if (wrap) {
        while (j < items.length && wrapsOf(items[j])[level]?.attrs.key === wrap.attrs.key) j++;
        const shell = this.wrapEl(wrap);
        const inner = this.inline(items.slice(i, j), level + 1, deleted || shell?.n === 'w:del');
        if (shell) out.push(fillWrap(shell, inner));
        else out.push(...inner);
      } else {
        const run = isRunContent(items[i]);
        const rpr = rprOf(items[i]);
        while (run && j < items.length && isRunContent(items[j]) && !wrapsOf(items[j])[level] && rprOf(items[j]) === rpr) j++;
        if (run) out.push(this.run(items.slice(i, j), rpr, deleted));
        else out.push(...this.object(items[i]));
      }
      i = j;
    }
    return out;
  }

  private wrapEl(m: Mark): XEl | undefined {
    if (m.attrs.xml) return frag1(m.attrs.xml);
    const href: string = m.attrs.href;
    if (!href) return undefined;
    if (href.startsWith('#')) return el('w:hyperlink', { 'w:anchor': href.slice(1), 'w:history': 1 });
    return el('w:hyperlink', { 'r:id': this.ctx.linkRel(href), 'w:history': 1 });
  }

  private run(items: PMNode[], rpr: string, deleted: boolean): XEl {
    const c: XNode[] = [];
    if (rpr) c.push(frag1(rpr)!);
    for (const n of items) {
      if (n.type.name === 'tab') c.push(el('w:tab'));
      else if (n.type.name === 'br') c.push(el('w:br', { 'w:type': n.attrs.type || undefined, 'w:clear': n.attrs.clear || undefined }));
      else {
        for (const part of n.text!.split(/([\u2011\u00ad\t\n])/)) {
          if (!part) continue;
          if (part === '\u2011') c.push(el('w:noBreakHyphen'));
          else if (part === '\u00ad') c.push(el('w:softHyphen'));
          else if (part === '\t') c.push(el('w:tab'));
          else if (part === '\n') c.push(el('w:br'));
          else c.push(el(deleted ? 'w:delText' : 'w:t', /^\s|\s$|\s\s/.test(part) ? { 'xml:space': 'preserve' } : {}, [part]));
        }
      }
    }
    return { n: 'w:r', a: {}, c };
  }

  private object(n: PMNode): XNode[] {
    if (n.attrs.xml) return frag(n.attrs.xml);
    if (n.type.name === 'image' && n.attrs.media.startsWith('data:')) return [this.newImage(n)];
    return n.attrs.text ? [el('w:r', {}, [el('w:t', { 'xml:space': 'preserve' }, [n.attrs.text])])] : [];
  }

  private newImage(n: PMNode): XEl {
    const rid = this.ctx.imageRel(n.attrs.media);
    const id = this.ctx.nextDrawingId();
    const cx = Math.max(1, Math.round((n.attrs.w || 100) * 9525));
    const cy = Math.max(1, Math.round((n.attrs.h || 100) * 9525));
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
    const pic = el('pic:pic', { 'xmlns:pic': PIC }, [
      el('pic:nvPicPr', {}, [el('pic:cNvPr', { id, name: `Picture ${id}` }), el('pic:cNvPicPr')]),
      el('pic:blipFill', {}, [
        el('a:blip', { 'r:embed': rid, 'xmlns:r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships' }),
        el('a:stretch', {}, [el('a:fillRect')]),
      ]),
      el('pic:spPr', {}, [
        el('a:xfrm', {}, [el('a:off', { x: 0, y: 0 }), el('a:ext', { cx, cy })]),
        el('a:prstGeom', { prst: 'rect' }, [el('a:avLst')]),
      ]),
    ]);
    const inline = el('wp:inline', { distT: 0, distB: 0, distL: 0, distR: 0, 'xmlns:wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing' }, [
      el('wp:extent', { cx, cy }),
      el('wp:docPr', { id, name: `Picture ${id}`, descr: n.attrs.alt || undefined }),
      el('a:graphic', { 'xmlns:a': A }, [el('a:graphicData', { uri: PIC }, [pic])]),
    ]);
    return el('w:r', {}, [el('w:drawing', {}, [inline])]);
  }

  // -------------------------------------------------------------------------

  private table(n: PMNode): XEl {
    const cols = tableGrid(n);
    const rows: { nodes: XNode[]; wrap: string }[] = [];
    // Continuation cells still owed to the rows below: grid column → cell.
    let open: { col: number; cell: PMNode; left: number }[] = [];
    n.forEach((row) => {
      const slots: { col: number; nodes: XNode[]; wrap: string; ghost: number }[] = [];
      const taken = new Set<number>();
      for (const o of open) {
        for (let k = 0; k < o.cell.attrs.colspan; k++) taken.add(o.col + k);
        const i = o.cell.attrs.rowspan - 2 - o.left;
        slots.push({ col: o.col, nodes: [continuation(o.cell, i, cols, o.col)], wrap: '', ghost: 0 });
      }
      const next = open.map((o) => ({ ...o, left: o.left - 1 }));
      let col = 0;
      row.forEach((cell) => {
        while (taken.has(col)) col++;
        const { colspan, rowspan } = cell.attrs;
        // A filler cell that got content becomes a real one.
        const ghost = cell.attrs.ghost && !(cell.childCount > 1 || cell.firstChild?.childCount);
        if (ghost) slots.push({ col, nodes: [], wrap: '', ghost: colspan });
        else slots.push({ col, nodes: [...frag(cell.attrs.before), this.cell(cell, cols, col)], wrap: cell.attrs.wrap, ghost: 0 });
        if (rowspan > 1) next.push({ col, cell, left: rowspan - 2 });
        col += colspan;
      });
      open = next.filter((o) => o.left >= 0);
      slots.sort((a, b) => a.col - b.col);
      const lead = slots.findIndex((s) => !s.ghost);
      const sum = (xs: typeof slots) => xs.reduce((t, s) => t + s.ghost, 0);
      const before = lead < 0 ? 0 : sum(slots.slice(0, lead));
      let end = slots.length;
      while (end > 0 && slots[end - 1].ghost) end--;
      const real = slots.filter((s, i) => !s.ghost || (i > lead && i < end));
      const cells = group(real.map((s) => (s.ghost ? { nodes: [emptyCell(s.ghost, cols, s.col)], wrap: '' } : s)));
      if (!cells.length) return;
      const pre = frag(row.attrs.pre).map((e) => (e.n === 'w:trPr' ? gridGap(e, before, sum(slots.slice(end))) : e)).filter((e) => e.c.length || e.n !== 'w:trPr');
      if (!pre.some((e) => e.n === 'w:trPr')) {
        const pr = gridGap(el('w:trPr'), before, sum(slots.slice(end)));
        if (pr.c.length) pre.push(pr);
      }
      const attrs = row.attrs.attrs ? { ...JSON.parse(row.attrs.attrs) } : {};
      const seen = `${attrs['w14:paraId'] ?? ''}`;
      if (seen && this.rowIds.has(seen)) {
        delete attrs['w14:paraId'];
        delete attrs['w14:textId'];
      } else if (seen) this.rowIds.add(seen);
      rows.push({ nodes: [...frag(row.attrs.before), { n: 'w:tr', a: attrs, c: [...pre, ...cells] }], wrap: row.attrs.wrap });
    });
    return el('w:tbl', {}, [
      frag1(n.attrs.tblpr) ?? el('w:tblPr', {}, [el('w:tblW', { 'w:w': 0, 'w:type': 'auto' })]),
      el('w:tblGrid', {}, cols.map((c) => el('w:gridCol', { 'w:w': c || undefined }))),
      ...group(rows),
    ]);
  }
  private readonly rowIds = new Set<string>();

  private cell(cell: PMNode, cols: number[], col: number): XEl {
    const c = this.blocks(cell);
    c.push(...frag(cell.attrs.tail));
    // A cell must end with a paragraph.
    const lastBlock = cell.lastChild;
    if (lastBlock && lastBlock.type.name !== 'paragraph' && !(lastBlock.type.name === 'sdt')) c.push(el('w:p'));
    return { n: 'w:tc', a: {}, c: [cellPr(cell, cols, col, cell.attrs.rowspan > 1 ? 'restart' : undefined), ...c] };
  }
}

function cellPr(cell: PMNode, cols: number[], col: number, merge: 'restart' | 'continue' | undefined): XEl {
  let pr = frag1(cell.attrs.tcpr) ?? el('w:tcPr');
  const span: number = cell.attrs.colspan;
  const w = cols.slice(col, col + span).reduce((a, b) => a + b, 0);
  const old = kid(pr, 'w:tcW');
  if (w && (!old || old.a['w:type'] === 'dxa' || old.a['w:type'] === undefined)) pr = setPropEl(pr, 'w:tcW', el('w:tcW', { 'w:w': w, 'w:type': 'dxa' }));
  if (span > 1) pr = setPropEl(pr, 'w:gridSpan', el('w:gridSpan', { 'w:val': span }));
  if (merge) pr = setPropEl(pr, 'w:vMerge', el('w:vMerge', merge === 'restart' ? { 'w:val': 'restart' } : {}));
  return pr;
}

function continuation(cell: PMNode, i: number, cols: number[], col: number): XEl {
  const orig = (cell.attrs.cont as string[] | null)?.[i];
  if (orig) {
    const tc = frag1(orig)!;
    const old = kid(tc, 'w:tcPr') ?? el('w:tcPr');
    let pr = setPropEl(old, 'w:gridSpan', cell.attrs.colspan > 1 ? el('w:gridSpan', { 'w:val': cell.attrs.colspan }) : null);
    const w = cols.slice(col, col + cell.attrs.colspan).reduce((a, b) => a + b, 0);
    if (w && kid(old, 'w:tcW')?.a['w:type'] === 'dxa') pr = setPropEl(pr, 'w:tcW', el('w:tcW', { 'w:w': w, 'w:type': 'dxa' }));
    if (!kid(pr, 'w:vMerge')) pr = setPropEl(pr, 'w:vMerge', el('w:vMerge'));
    return { ...tc, c: [pr, ...tc.c.filter((x) => !isEl(x) || x.n !== 'w:tcPr')] };
  }
  return el('w:tc', {}, [cellPr(cell, cols, col, 'continue'), el('w:p')]);
}

const emptyCell = (span: number, cols: number[], col: number) =>
  el('w:tc', {}, [
    el('w:tcPr', {}, [
      el('w:tcW', { 'w:w': cols.slice(col, col + span).reduce((a, b) => a + b, 0), 'w:type': 'dxa' }),
      ...(span > 1 ? [el('w:gridSpan', { 'w:val': span })] : []),
    ]),
    el('w:p'),
  ]);

/** Writes w:gridBefore / w:gridAfter; they sit near the front of w:trPr. */
function gridGap(pr: XEl, before: number, after: number): XEl {
  const c = kids(pr).filter((e) => {
    if (e.n === 'w:gridBefore' || (e.n === 'w:wBefore' && !before)) return false;
    return !(e.n === 'w:gridAfter' || (e.n === 'w:wAfter' && !after));
  });
  const add: XEl[] = [];
  if (before) add.push(el('w:gridBefore', { 'w:val': before }));
  if (after) add.push(el('w:gridAfter', { 'w:val': after }));
  let at = 0;
  while (at < c.length && /^w:(cnfStyle|divId)$/.test(c[at].n)) at++;
  c.splice(at, 0, ...add);
  return { ...pr, c };
}

/** Column widths in twips, from the cells. */
export function tableGrid(table: PMNode): number[] {
  const cols: number[] = [];
  let rowspans: number[] = [];
  table.forEach((row) => {
    let col = 0;
    const next: number[] = [];
    row.forEach((cell) => {
      while (rowspans[col] > 0) col++;
      const { colspan, rowspan, colwidth } = cell.attrs;
      for (let k = 0; k < colspan; k++) {
        const w = colwidth?.[k];
        if (w && !cols[col + k]) cols[col + k] = Math.round(w * 15);
        else cols[col + k] ??= 0;
        next[col + k] = rowspan;
      }
      col += colspan;
    });
    rowspans = Array.from({ length: Math.max(rowspans.length, next.length) }, (_, i) => Math.max(0, (next[i] ?? rowspans[i] ?? 0) - 1));
  });
  return Array.from(cols, (c) => c ?? 0);
}

/** Puts neighbours that share a content control back into one. */
function group(items: { nodes: XNode[]; wrap: string }[]): XNode[] {
  const out: XNode[] = [];
  for (let i = 0; i < items.length; ) {
    const { wrap } = items[i];
    let j = i;
    const inner: XNode[] = [];
    while (j < items.length && items[j].wrap === wrap) inner.push(...items[j++].nodes);
    if (wrap) out.push(fillWrap(frag1(JSON.parse(wrap).xml)!, inner));
    else out.push(...inner);
    i = j;
  }
  return out;
}

export function fillWrap(shell: XEl, content: XNode[]): XEl {
  if (shell.n === 'w:sdt') {
    if (!kid(shell, 'w:sdtContent')) return { ...shell, c: [...shell.c, el('w:sdtContent', {}, content)] };
    return { ...shell, c: shell.c.map((c) => (isEl(c) && c.n === 'w:sdtContent' ? { ...c, c: content } : c)) };
  }
  return { ...shell, c: [...shell.c, ...content] };
}

const isRunContent = (n: PMNode) => n.isText || n.type.name === 'tab' || n.type.name === 'br';
const rprOf = (n: PMNode): string => n.marks.find((m) => m.type.name === 'run')?.attrs.rpr ?? '';
const wrapsOf = (n: PMNode): Mark[] => n.marks.filter((m) => m.type.name === 'wrap').sort((a, b) => a.attrs.depth - b.attrs.depth);

// ---------------------------------------------------------------------------
// Paired markers

const PAIRS: [string, string][] = [
  ['w:bookmarkStart', 'w:bookmarkEnd'],
  ['w:commentRangeStart', 'w:commentRangeEnd'],
  ['w:permStart', 'w:permEnd'],
  ['w:moveFromRangeStart', 'w:moveFromRangeEnd'],
  ['w:moveToRangeStart', 'w:moveToRangeEnd'],
];

/**
 * Editing can delete one half of a pair (a bookmark's end, a field's closing
 * mark) or duplicate it. Removes what is left over, so Word sees a sound file.
 */
export function balance(nodes: XNode[]): XNode[] {
  const drop = new Set<XEl>();
  const open = PAIRS.map(() => new Map<string, XEl>());
  const done = PAIRS.map(() => new Set<string>());
  const names = new Set<string>();
  type Field = { parts: XEl[] };
  const fields: Field[] = [];
  const visit = (e: XEl) => {
    for (let i = 0; i < PAIRS.length; i++) {
      const id = e.a['w:id'] ?? '';
      if (e.n === PAIRS[i][0]) {
        const name = i === 0 ? e.a['w:name'] : undefined;
        if (open[i].has(id) || done[i].has(id) || (name && names.has(name))) drop.add(e);
        else open[i].set(id, e);
        if (name) names.add(name);
        return;
      }
      if (e.n === PAIRS[i][1]) {
        if (open[i].delete(id)) done[i].add(id);
        else drop.add(e);
        return;
      }
    }
    if (e.n === 'w:fldChar') {
      const t = e.a['w:fldCharType'];
      if (t === 'begin') fields.push({ parts: [e] });
      else if (!fields.length) drop.add(e);
      else {
        fields.at(-1)!.parts.push(e);
        if (t === 'end') fields.pop();
      }
      return;
    }
    if (e.n === 'w:instrText' || e.n === 'w:delInstrText') {
      if (fields.length) fields.at(-1)!.parts.push(e);
      else drop.add(e);
      return;
    }
    // Text boxes hold their own fields.
    if (e.n === 'w:txbxContent') return;
    for (const c of kids(e)) visit(c);
  };
  for (const n of nodes) if (isEl(n)) visit(n);
  for (const m of open) for (const e of m.values()) drop.add(e);
  for (const f of fields) for (const e of f.parts) drop.add(e);
  if (!drop.size) return nodes;
  const strip = (ns: XNode[]): XNode[] => {
    let changed = false;
    const out: XNode[] = [];
    for (const n of ns) {
      if (!isEl(n)) out.push(n);
      else if (drop.has(n)) changed = true;
      else {
        const c = strip(n.c);
        // A run left with nothing but its formatting goes too.
        if (c !== n.c && n.n === 'w:r' && !kids({ ...n, c }).some((k) => k.n !== 'w:rPr')) changed = true;
        else {
          out.push(c === n.c ? n : { ...n, c });
          if (c !== n.c) changed = true;
        }
      }
    }
    return changed ? out : ns;
  };
  return strip(nodes);
}
