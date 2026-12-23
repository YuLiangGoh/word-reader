import type { Node as PMNode } from 'prosemirror-model';
import { EditorState } from 'prosemirror-state';
import { EditorView, type NodeView, type NodeViewConstructor } from 'prosemirror-view';
import { DocxParser, placement, type Rel } from '../src/shared/docxParse';
import { twips, pt } from '../src/shared/props';
import type { Placement } from '../src/shared/schema';
import { find, findAll, frag, frag1, kid, kidVal, kids, toXml, type XEl } from '../src/shared/xml';
import { ctx } from './context';
import { layoutPlugin } from './layout';
import { mathml } from './omml';
import { queueTabs } from './tabs';

const h = <K extends keyof HTMLElementTagNameMap>(tag: K, cls = '', text = '') => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text) e.textContent = text;
  return e;
};

/** Shows blocks of WordprocessingML that can't be edited here (headers, notes, text boxes). */
export function staticView(host: HTMLElement, container: XEl, rels: Record<string, Rel>): EditorView {
  const doc = new DocxParser({ rels, keyPrefix: 'p', notes: { foot: [], end: [] } }).body(container);
  const view = new EditorView(host, {
    state: EditorState.create({ doc, plugins: [layoutPlugin()] }),
    editable: () => false,
    nodeViews: nodeViews(),
    attributes: { class: 'static', tabindex: '-1' },
  });
  queueTabs(view.dom, true);
  return view;
}

function place(dom: HTMLElement, p: Placement | null, w: number) {
  dom.classList.remove('float-left', 'float-right', 'float-block', 'float-abs', 'behind');
  dom.style.left = dom.style.top = dom.style.marginLeft = '';
  if (!p) return;
  dom.classList.add(`float-${p.mode}`);
  const text = ctx.page.w - ctx.page.left - ctx.page.right;
  const span = p.page ? ctx.page.w : text;
  let x = p.align === 'center' ? (span - w) / 2 : p.align === 'right' ? span - w : p.x ?? 0;
  if (p.page) x -= ctx.page.left;
  if (p.mode === 'abs') {
    dom.style.left = `${x}px`;
    dom.style.top = `${p.y ?? 0}px`;
    if (p.behind) dom.classList.add('behind');
  } else if (p.mode === 'block') dom.style.marginLeft = `${Math.max(-ctx.page.left, x)}px`;
}

class TabView implements NodeView {
  dom = h('span', 'tab', '\u200b');
  constructor() {
    queueTabs(this.dom);
  }
  ignoreMutation() {
    return true;
  }
}

class ImageView implements NodeView {
  dom = h('span', 'pic');
  private img: HTMLElement;
  constructor(private node: PMNode, private view: EditorView, private getPos: () => number | undefined) {
    this.dom.contentEditable = 'false';
    this.img = this.build();
    if (view.editable) {
      const grip = h('span', 'grip');
      grip.title = 'Drag to resize';
      grip.addEventListener('pointerdown', (e) => this.resize(e, grip));
      this.dom.append(grip);
    }
  }
  private build(): HTMLElement {
    const { media, w, h: ht, alt, place: p, crop, rot } = this.node.attrs;
    const src = media.startsWith('data:') ? media : ctx.media[media];
    let inner: HTMLElement;
    if (src) {
      const img = h('img');
      img.src = src;
      img.alt = alt;
      img.draggable = false;
      img.addEventListener('error', () => {
        const box = this.missing();
        inner.replaceWith(box);
        this.img = box;
      }, { once: true });
      inner = img;
      if (crop) {
        const [l, t, r, b] = crop as number[];
        inner = h('span', 'crop');
        inner.append(img);
        const [fw, fh] = [1 / Math.max(0.01, 1 - l - r), 1 / Math.max(0.01, 1 - t - b)];
        Object.assign(img.style, { position: 'absolute', maxWidth: 'none', width: `${fw * 100}%`, height: `${fh * 100}%`, left: `${-l * fw * 100}%`, top: `${-t * fh * 100}%` });
      }
    } else inner = this.missing();
    this.dom.prepend(inner);
    this.dom.title = alt;
    this.img = inner;
    this.size(w, ht);
    if (rot) inner.style.transform = `rotate(${rot}deg)`;
    place(this.dom, p, w);
    return inner;
  }
  private missing() {
    const m = this.node.attrs.media as string;
    const ext = m.startsWith('data:') ? '' : m.split('.').pop()?.toUpperCase();
    return h('span', 'no-pic', this.node.attrs.alt || (ext ? `Picture (${ext} can't be shown here)` : 'Picture not available'));
  }
  private size(w: number, ht: number) {
    if (w) this.img.style.width = `${w}px`;
    if (ht) this.img.style.height = `${ht}px`;
  }
  private resize(e: PointerEvent, grip: HTMLElement) {
    e.preventDefault();
    e.stopPropagation();
    const box = this.img.getBoundingClientRect();
    const w0 = this.node.attrs.w || this.img.offsetWidth;
    const h0 = this.node.attrs.h || this.img.offsetHeight;
    const zoom = box.width / w0 || 1;
    let w = w0;
    grip.setPointerCapture(e.pointerId);
    const move = (m: PointerEvent) => {
      w = Math.max(12, w0 + (m.clientX - e.clientX) / zoom);
      this.size(w, (w / w0) * h0);
    };
    const up = () => {
      grip.removeEventListener('pointermove', move);
      grip.removeEventListener('pointerup', up);
      const pos = this.getPos();
      if (pos === undefined || Math.abs(w - w0) < 1) return;
      const nh = (w / w0) * h0;
      const { xml } = this.node.attrs;
      this.view.dispatch(this.view.state.tr.setNodeMarkup(pos, null, { ...this.node.attrs, w, h: nh, xml: xml && resizeXml(xml, w, nh) }));
    };
    grip.addEventListener('pointermove', move);
    grip.addEventListener('pointerup', up);
  }
  update(node: PMNode): boolean {
    if (node.type !== this.node.type) return false;
    if (node === this.node) return true;
    if (node.attrs.media !== this.node.attrs.media || node.attrs.crop !== this.node.attrs.crop) return false;
    this.node = node;
    this.size(node.attrs.w, node.attrs.h);
    place(this.dom, node.attrs.place, node.attrs.w);
    return true;
  }
  stopEvent(e: Event) {
    return (e.target as HTMLElement).classList?.contains('grip') ?? false;
  }
  ignoreMutation() {
    return true;
  }
}

/** New size for a picture's XML: the extent, and the shape's own size where they agreed. */
function resizeXml(xml: string, w: number, ht: number): string {
  const [cx, cy] = [Math.round(w * 9525), Math.round(ht * 9525)].map(String);
  const old = find({ n: '', a: {}, c: frag(xml) }, 'wp:extent')?.a;
  const visit = (e: XEl): XEl => {
    let a = e.a;
    if (e.n === 'wp:extent' || (e.n === 'a:ext' && a.cx !== undefined && old && near(a.cx, old.cx) && near(a.cy, old.cy))) a = { ...a, cx, cy };
    if (/^v:(shape|rect)$/.test(e.n) && a.style) {
      a = { ...a, style: a.style.replace(/(^|;)(\s*)width:[^;]+/, `$1$2width:${pt(w * 15)}`).replace(/(^|;)(\s*)height:[^;]+/, `$1$2height:${pt(ht * 15)}`) };
    }
    return { n: e.n, a, c: e.c.map((c) => (typeof c === 'string' ? c : visit(c))) };
  };
  return frag(xml).map((e) => toXml(visit(e))).join('');
}
const near = (a: string, b: string) => Math.abs(Number(a) - Number(b)) < 20000;

class AtomView implements NodeView {
  dom: HTMLElement;
  constructor(node: PMNode) {
    const { kind, text, xml, rpr } = node.attrs;
    this.dom = h('span', `atom ${kind}`);
    this.dom.contentEditable = 'false';
    if (kind === 'marker') {
      const names = [...(xml as string).matchAll(/<w:bookmarkStart\b[^>]*?w:name="([^"]*)"/g)].map((m) => m[1]);
      if (names.length) this.dom.dataset.names = names.join(' ');
      return;
    }
    if (rpr) {
      const { cls, css } = runLook(rpr);
      if (cls) this.dom.classList.add(cls);
      this.dom.style.cssText = css;
    }
    if (kind === 'math') {
      try {
        this.dom.append(mathml(frag1(xml)!));
        return;
      } catch {
        /* fall through to the plain text */
      }
    }
    if (kind === 'box' && this.shape(xml)) return;
    if (kind === 'note') {
      this.dom.dataset.note = `${/w:endnoteReference/.test(xml) ? 'end' : 'foot'}-${text}`;
      this.dom.title = 'Go to note';
    }
    this.dom.textContent = text || (kind === 'box' ? 'Shape' : 'Embedded content');
  }

  /** A text box or drawn shape. */
  private shape(xml: string): boolean {
    const root: XEl = { n: '', a: {}, c: frag(xml) };
    const pick = find(root, 'mc:Choice') ?? root;
    const holder = find(pick, 'wp:anchor') ?? find(pick, 'wp:inline');
    const texts = findAll(pick, 'w:txbxContent');
    const ext = kid(holder, 'wp:extent');
    const w = (Number(ext?.a.cx) || 0) / 9525;
    const ht = (Number(ext?.a.cy) || 0) / 9525;
    const box = h('span', 'shape');
    if (w) box.style.width = `${w}px`;
    if (holder) box.style.minHeight = `${ht}px`;
    const sp = find(pick, 'wps:spPr');
    const grouped = findAll(pick, 'wps:wsp').length > 1;
    if (sp && !grouped) {
      const fill = dmlColor(kid(sp, 'a:solidFill'));
      if (fill) box.style.backgroundColor = `#${fill}`;
      const ln = kid(sp, 'a:ln');
      const lc = dmlColor(kid(ln, 'a:solidFill'));
      if (lc) box.style.border = `${Math.max(1, (Number(ln?.a.w) || 9525) / 9525)}px solid #${lc}`;
      const geom = kid(sp, 'a:prstGeom')?.a.prst;
      if (geom === 'ellipse') box.style.borderRadius = '50%';
      if (geom === 'roundRect') box.style.borderRadius = '10px';
    }
    for (const t of texts) {
      const host = h('div', 'wr shape-text');
      staticView(host, t, ctx.rels);
      box.append(host);
    }
    if (!texts.length && !holder) return false;
    this.dom.append(box);
    place(this.dom, holder?.n === 'wp:anchor' ? placement(holder) : null, w);
    return true;
  }
  ignoreMutation() {
    return true;
  }
}

function runLook(rpr: string) {
  const id = kidVal(frag1(rpr), 'w:rStyle');
  const css = ctx.styles.runCss(Object.fromEntries(kids(frag1(rpr)).map((e) => [e.n, e])));
  return { cls: id && ctx.styles.styles.has(id) ? ctx.styles.cls(id) : '', css };
}

function dmlColor(fill: XEl | undefined): string | undefined {
  const c = kids(fill)[0];
  if (!c) return undefined;
  if (c.n === 'a:srgbClr') return /^[0-9a-f]{6}$/i.test(c.a.val) ? c.a.val : undefined;
  if (c.n !== 'a:schemeClr') return undefined;
  const mod = Number(kid(c, 'a:lumMod')?.a.val ?? 100000) / 100000;
  const off = Number(kid(c, 'a:lumOff')?.a.val ?? 0) / 100000;
  const hex = (n: number) => Math.round(Math.min(1, Math.max(0, n)) * 255).toString(16).padStart(2, '0').toUpperCase();
  const base = ctx.styles.themeColor(c.a.val);
  if (!base || (mod === 1 && !off)) return base;
  // Close enough for display: scale towards black, then lift towards white.
  if (off) return ctx.styles.themeColor(c.a.val, hex(1 - off));
  return ctx.styles.themeColor(c.a.val, undefined, hex(mod));
}

/** Same DOM shape as prosemirror-tables' own view, which its column resizing relies on. */
export class DocTableView implements NodeView {
  dom = h('div', 'table-wrap');
  table = this.dom.appendChild(h('table'));
  colgroup = this.table.appendChild(h('colgroup'));
  contentDOM = this.table.appendChild(h('tbody'));
  constructor(public node: PMNode) {
    this.layout();
  }
  update(node: PMNode): boolean {
    if (node.type !== this.node.type) return false;
    this.node = node;
    this.layout();
    return true;
  }
  private layout() {
    const widths = columnWidths(this.node);
    while (this.colgroup.childElementCount > widths.length) this.colgroup.lastChild!.remove();
    while (this.colgroup.childElementCount < widths.length) this.colgroup.append(h('col'));
    const known = widths.every((w) => w > 0);
    widths.forEach((w, i) => ((this.colgroup.children[i] as HTMLElement).style.width = w ? `${w}px` : ''));
    const s = ctx.styles;
    const pr = frag1(this.node.attrs.tblpr);
    const stylePr = s.chainProps(kidVal(pr, 'w:tblStyle') ?? s.defaultTable, 'w:tblPr');
    const get = (n: string) => kid(pr, n) ?? stylePr[n];
    const t = this.table.style;
    const tw = get('w:tblW');
    const total = widths.reduce((a, b) => a + b, 0);
    const pct = tw?.a['w:type'] === 'pct' ? (/%$/.test(tw.a['w:w']) ? parseFloat(tw.a['w:w']) : Number(tw.a['w:w']) / 50) : 0;
    t.tableLayout = known ? 'fixed' : 'auto';
    t.width = pct ? `${pct}%` : known ? `${total}px` : '';
    const jc = get('w:jc')?.a['w:val'];
    t.marginLeft = jc === 'center' || jc === 'right' || jc === 'end' ? 'auto' : '';
    t.marginRight = jc === 'center' ? 'auto' : '';
    if (!t.marginLeft) {
      const ind = get('w:tblInd');
      let left = ind && ind.a['w:type'] !== 'pct' ? twips(ind.a['w:w']) ?? 0 : 0;
      // Before Word 2013, cell text (not the border) lines up with the margin.
      if (s.compat < 15) left -= twips(kid(get('w:tblCellMar'), 'w:left')?.a['w:w']) ?? 108;
      t.marginLeft = pt(left);
    }
    const gap = twips(get('w:tblCellSpacing')?.a['w:w']);
    t.borderCollapse = gap ? 'separate' : 'collapse';
    t.borderSpacing = gap ? pt(gap * 2) : '';
  }
  ignoreMutation(m: MutationRecord | { type: 'selection'; target: Node }) {
    return m.type === 'attributes' && (m.target === this.table || this.colgroup.contains(m.target) || m.target === this.dom);
  }
}

function columnWidths(table: PMNode): number[] {
  const cols: number[] = [];
  let left: number[] = [];
  table.forEach((row) => {
    let c = 0;
    const next: number[] = [];
    row.forEach((cell) => {
      while (left[c] > 0) c++;
      for (let k = 0; k < cell.attrs.colspan; k++, c++) {
        cols[c] = cols[c] || cell.attrs.colwidth?.[k] || 0;
        next[c] = cell.attrs.rowspan;
      }
    });
    left = Array.from({ length: Math.max(left.length, next.length) }, (_, i) => Math.max(0, (next[i] ?? left[i] ?? 0) - 1));
  });
  return Array.from(cols, (w) => w ?? 0);
}

export const nodeViews = (): Record<string, NodeViewConstructor> => ({
  tab: () => new TabView(),
  image: (node, view, getPos) => new ImageView(node, view, getPos),
  atom: (node) => new AtomView(node),
  table: (node) => new DocTableView(node),
});
