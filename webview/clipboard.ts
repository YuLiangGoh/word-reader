import { DOMSerializer, Fragment, Slice, type Node as PMNode } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import { setProp } from '../src/shared/props';
import { M, N, isSafeHref, schema } from '../src/shared/schema';
import { el, frag1, kid, kidVal, toXml, type XEl } from '../src/shared/xml';
import { columnWidth, freshNumId } from './commands';
import { ctx } from './context';

// ---------------------------------------------------------------------------
// Copy: other programs don't know our classes, so spell the formatting out.

export class ClipboardSerializer extends DOMSerializer {
  static make() {
    return new ClipboardSerializer(DOMSerializer.nodesFromSchema(schema), DOMSerializer.marksFromSchema(schema));
  }
  serializeFragment(fragment: Fragment, options?: { document?: Document }, target?: HTMLElement | DocumentFragment) {
    const out = super.serializeFragment(fragment, options, target) as HTMLElement | DocumentFragment;
    const s = ctx.styles;
    out.querySelectorAll<HTMLElement>('[data-ppr]').forEach((p) => {
      const ppr = p.dataset.ppr!.trim();
      const props = s.paraProps(ppr);
      const jc = props['w:jc']?.a['w:val'];
      p.style.cssText = `${s.runCss(s.runProps(ppr, ''))};margin:0 0 8pt${jc === 'center' || jc === 'right' ? `;text-align:${jc}` : ''}`;
    });
    out.querySelectorAll<HTMLElement>('a.link').forEach((a) => {
      const href = a.dataset.href;
      if (href && isSafeHref(href)) a.setAttribute('href', href);
    });
    out.querySelectorAll<HTMLElement>('table').forEach((t) => (t.style.borderCollapse = 'collapse'));
    out.querySelectorAll<HTMLElement>('td').forEach((t) => {
      const fill = s.shade(kid(frag1(t.dataset.tcpr ?? ''), 'w:shd'));
      t.style.cssText = `border:1px solid #999;padding:2pt 5pt${fill ? `;background-color:#${fill}` : ''}`;
    });
    out.querySelectorAll('.del, .atom.marker, .ghost').forEach((e) => e.remove());
    return out;
  }
}

// ---------------------------------------------------------------------------
// Paste: rewrite foreign HTML into ours, keeping meaning (headings, lists, bold,
// links, tables, pictures) and leaving fonts and sizes to the document.

const BLOCK = /^(P|DIV|H[1-6]|LI|UL|OL|DL|DT|DD|BLOCKQUOTE|PRE|TABLE|SECTION|ARTICLE|HEADER|FOOTER|MAIN|ASIDE|NAV|FIGURE|FIGCAPTION|HR|ADDRESS|FORM|FIELDSET|DETAILS|SUMMARY)$/;
const DROP = /^(STYLE|SCRIPT|META|LINK|TITLE|HEAD|TEMPLATE|NOSCRIPT|IFRAME|OBJECT|BUTTON|INPUT|SELECT|TEXTAREA|SVG)$/i;

export function transformPastedHTML(html: string, view: EditorView): string {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  if (doc.querySelector('[data-ppr]')) return html;
  const out = document.createElement('div');
  new Importer(out, view).blocks(doc.body, {}, []);
  return out.innerHTML || html;
}

type Fmt = Partial<Record<'b' | 'i' | 'u' | 's' | 'sup' | 'sub' | 'code', boolean>> & { href?: string };
interface ListCtx { numId: string; ilvl: number }

class Importer {
  private para: HTMLElement | undefined;
  private nextNum: number;
  constructor(private readonly root: HTMLElement, view: EditorView) {
    this.nextNum = Number(freshNumId(view.state.doc));
  }

  blocks(node: Node, fmt: Fmt, lists: ListCtx[], ppr = '', into: HTMLElement = this.root) {
    for (const c of Array.from(node.childNodes)) {
      if (c.nodeType === 3) {
        const pre = !!(c.parentElement?.closest('pre') || /pre/.test(c.parentElement?.style.whiteSpace ?? ''));
        const text = pre ? c.textContent! : c.textContent!.replace(/[ \t\r\n\f]+/g, ' ');
        if (!this.para && !text.trim()) continue;
        const lines = pre ? text.split(/\r?\n/) : [text];
        lines.forEach((line, i) => {
          if (i) {
            this.para = undefined;
            this.open(into, ppr);
          }
          this.text(line, fmt, into, ppr);
        });
        continue;
      }
      if (!(c instanceof HTMLElement) || DROP.test(c.tagName) || c.style.display === 'none') continue;
      const tag = c.tagName;
      const f = this.format(c, fmt);
      if (tag === 'BR') {
        if (this.para) this.para.append(document.createElement('br'));
        else this.open(into, ppr);
      } else if (tag === 'IMG') {
        const src = c.getAttribute('src') ?? '';
        if (/^data:image\//i.test(src)) this.open(into, ppr).append(c.cloneNode());
        else if ((c as HTMLImageElement).alt) this.text((c as HTMLImageElement).alt, fmt, into, ppr);
      } else if (tag === 'TABLE') {
        this.para = undefined;
        this.table(c as HTMLTableElement, f, into);
        this.para = undefined;
      } else if (tag === 'UL' || tag === 'OL') {
        const top = lists.at(-1);
        const numId = tag === 'UL' ? ctx.styles.numbering.bulletId : String(this.nextNum++);
        this.para = undefined;
        this.blocks(c, f, [...lists, { numId, ilvl: Math.min(8, top ? top.ilvl + 1 : 0) }], ppr, into);
        this.para = undefined;
      } else if (tag === 'HR') this.para = undefined;
      else if (BLOCK.test(tag)) {
        const h = /^H([1-6])$/.exec(tag);
        const list = tag === 'LI' ? lists.at(-1) : undefined;
        // <li><p>…</p></li>: the paragraph inside is the item.
        const inner = h ? headingPpr(Number(h[1])) : list ? listPpr(list) : ppr;
        if (tag !== 'P' || !this.para || this.para.textContent) this.para = undefined;
        if (list) this.open(into, inner);
        this.blocks(c, f, lists, list ? '' : inner, into);
        this.para = undefined;
      } else this.blocks(c, f, lists, ppr, into);
    }
  }

  private open(into: HTMLElement, ppr: string): HTMLElement {
    if (!this.para) {
      this.para = document.createElement('p');
      this.para.dataset.ppr = ppr || ' ';
      into.append(this.para);
    }
    return this.para;
  }

  private text(s: string, f: Fmt, into: HTMLElement, ppr: string) {
    const p = this.open(into, ppr);
    if (!p.textContent) s = s.replace(/^[ \n]+/, '');
    if (!s) return;
    let props = el('w:rPr');
    const c: XEl[] = [];
    if (f.href && linkStyleId()) c.push(el('w:rStyle', { 'w:val': linkStyleId() }));
    if (f.code) c.push(el('w:rFonts', { 'w:ascii': 'Courier New', 'w:hAnsi': 'Courier New', 'w:cs': 'Courier New' }));
    if (f.b) c.push(el('w:b'), el('w:bCs'));
    if (f.i) c.push(el('w:i'), el('w:iCs'));
    if (f.s) c.push(el('w:strike'));
    if (f.u && !f.href) c.push(el('w:u', { 'w:val': 'single' }));
    if (f.sup || f.sub) c.push(el('w:vertAlign', { 'w:val': f.sup ? 'superscript' : 'subscript' }));
    props = { ...props, c };
    let node: Node = document.createTextNode(s);
    if (c.length) {
      const span = document.createElement('span');
      span.dataset.rpr = toXml(props);
      span.append(node);
      node = span;
    }
    if (f.href) {
      const last = p.lastElementChild;
      if (last instanceof HTMLAnchorElement && last.getAttribute('href') === f.href && last === p.lastChild) {
        last.append(node);
        return;
      }
      const a = document.createElement('a');
      a.setAttribute('href', f.href);
      a.append(node);
      node = a;
    }
    p.append(node);
  }

  private format(e: HTMLElement, f: Fmt): Fmt {
    const n: Fmt = { ...f };
    const st = e.style;
    if (/^(B|STRONG|TH)$/.test(e.tagName)) n.b = true;
    if (/^(I|EM|CITE|VAR)$/.test(e.tagName)) n.i = true;
    if (/^(U|INS)$/.test(e.tagName)) n.u = true;
    if (/^(S|STRIKE|DEL)$/.test(e.tagName)) n.s = true;
    if (e.tagName === 'SUP') n.sup = true;
    if (e.tagName === 'SUB') n.sub = true;
    if (/^(CODE|KBD|SAMP|TT|PRE)$/.test(e.tagName)) n.code = true;
    // Google Docs wraps everything in <b style="font-weight:normal">.
    if (st.fontWeight) n.b = st.fontWeight === 'bold' || Number(st.fontWeight) >= 600;
    if (st.fontStyle) n.i = st.fontStyle === 'italic';
    const deco = st.textDecorationLine || st.textDecoration;
    if (/underline/.test(deco)) n.u = true;
    if (/line-through/.test(deco)) n.s = true;
    if (st.verticalAlign === 'super') n.sup = true;
    if (st.verticalAlign === 'sub') n.sub = true;
    if (/^H[1-6]$/.test(e.tagName)) n.b = undefined; // the style takes care of it
    if (e.tagName === 'A') {
      const href = e.getAttribute('href') ?? '';
      if (isSafeHref(href) && !href.startsWith('#')) n.href = href;
    }
    return n;
  }

  private table(t: HTMLTableElement, f: Fmt, into: HTMLElement) {
    const table = document.createElement('table');
    const style = [...ctx.styles.styles.values()].find((s) => s.type === 'table' && s.name.toLowerCase() === 'table grid')?.id;
    if (style) table.dataset.tblpr = toXml(el('w:tblPr', {}, [el('w:tblStyle', { 'w:val': style }), el('w:tblW', { 'w:w': 0, 'w:type': 'auto' }), el('w:tblLook', { 'w:val': '04A0' })]));
    const body = table.appendChild(document.createElement('tbody'));
    for (const r of Array.from(t.rows)) {
      const tr = body.appendChild(document.createElement('tr'));
      for (const c of Array.from(r.cells)) {
        const td = tr.appendChild(document.createElement('td'));
        if (c.colSpan > 1) td.colSpan = Math.min(63, c.colSpan);
        if (c.rowSpan > 1) td.rowSpan = c.rowSpan;
        this.para = undefined;
        this.blocks(c, this.format(c, f), [], '', td);
        this.para = undefined;
        if (!td.childNodes.length) td.append(document.createElement('p'));
      }
      if (!tr.childNodes.length) tr.remove();
    }
    if (body.childNodes.length) into.append(table);
  }
}

const linkStyleId = () => [...ctx.styles.styles.values()].find((s) => s.type === 'character' && s.name.toLowerCase() === 'hyperlink')?.id;
export const headingId = (n: number) => [...ctx.styles.styles.values()].find((s) => s.type === 'paragraph' && s.name.toLowerCase() === `heading ${n}`)?.id;
const headingPpr = (n: number) => {
  const id = headingId(n) ?? headingId(3);
  return id ? toXml(el('w:pPr', {}, [el('w:pStyle', { 'w:val': id })])) : '';
};
const listPpr = (l: ListCtx) => {
  const style = [...ctx.styles.styles.values()].find((s) => s.type === 'paragraph' && s.name.toLowerCase() === 'list paragraph')?.id;
  return toXml(el('w:pPr', {}, [
    ...(style ? [el('w:pStyle', { 'w:val': style })] : []),
    el('w:numPr', {}, [el('w:ilvl', { 'w:val': l.ilvl }), el('w:numId', { 'w:val': l.numId })]),
  ]));
};

/** Makes pasted content fit this document: only styles and lists it has, sensible table widths. */
export function transformPasted(slice: Slice, view: EditorView, plain = false): Slice {
  const s = ctx.styles;
  const width = columnWidth(view.state);
  const fixRpr = (rpr: string) => {
    const id = kidVal(frag1(rpr), 'w:rStyle');
    return id && !s.styles.has(id) ? setProp(rpr, 'w:rPr', 'w:rStyle', null) : rpr;
  };
  const fix = (n: PMNode): PMNode | null => {
    if (n.isText || n.isInline) {
      let marks = n.marks.map((m) => {
        if (m.type === M.run) {
          const rpr = fixRpr(m.attrs.rpr);
          return rpr === m.attrs.rpr ? m : rpr ? M.run.create({ rpr }) : null;
        }
        return m;
      });
      if (marks.some((m) => !m)) marks = marks.filter(Boolean);
      if (n.type === N.image) {
        const { w, h } = n.attrs;
        // Pictures larger than the column shrink to fit.
        if (w > width) return n.type.create({ ...n.attrs, w: width, h: (h * width) / w, xml: '' }, null, marks as never);
      }
      return n.mark(marks as never);
    }
    const content: PMNode[] = [];
    n.forEach((c) => {
      const f = fix(c);
      if (f) content.push(f);
    });
    if (n.type === N.paragraph) {
      let { ppr } = n.attrs;
      ppr = ppr.trim();
      if (ppr) {
        const id = kidVal(frag1(ppr), 'w:pStyle');
        if (id && !s.styles.has(id)) ppr = setProp(ppr, 'w:pPr', 'w:pStyle', null);
        const num = kidVal(kid(frag1(ppr), 'w:numPr'), 'w:numId');
        if (num && num !== '0' && !s.numbering.has(num)) ppr = setProp(ppr, 'w:pPr', 'w:numPr', null);
        ppr = setProp(setProp(ppr, 'w:pPr', 'w:sectPr', null), 'w:pPr', 'w:pPrChange', null);
      }
      return n.type.create({ ...n.attrs, ppr }, content);
    }
    if (n.type === N.table) {
      const cols = Math.max(1, content[0]?.children.reduce((a, c) => a + c.attrs.colspan, 0) ?? 1);
      const need = content.some((r) => r.children.some((c) => !c.attrs.colwidth));
      const w = Math.floor(width / cols);
      const rows = need
        ? content.map((r) => r.type.create(r.attrs, r.children.map((c) => c.type.create({ ...c.attrs, colwidth: Array(c.attrs.colspan).fill(w) }, c.content))))
        : content;
      const style = kidVal(frag1(n.attrs.tblpr), 'w:tblStyle');
      const tblpr = style && !s.styles.has(style) ? setProp(n.attrs.tblpr, 'w:tblPr', 'w:tblStyle', null) : n.attrs.tblpr;
      return n.type.create({ ...n.attrs, tblpr }, rows);
    }
    return n.copy(Fragment.from(content));
  };
  const out: PMNode[] = [];
  slice.content.forEach((n) => {
    const f = fix(n);
    if (f) out.push(f);
  });
  // Text without formatting of its own takes that of the paragraph it lands in, so
  // pasting a word (or plain lines) into an empty list item keeps the bullet.
  const here = view.state.selection.$from.parent;
  if (here.type === N.paragraph && slice.openStart > 0) {
    const ppr = setProp(setProp(here.attrs.ppr, 'w:pPr', 'w:sectPr', null), 'w:pPr', 'w:pageBreakBefore', null);
    const fragment = out.length === 1 && slice.openEnd > 0;
    out.forEach((n, i) => {
      if (n.type !== N.paragraph) return;
      if (plain || (i === 0 && (fragment || !n.attrs.ppr))) out[i] = n.type.create({ ...n.attrs, ppr: i === 0 ? here.attrs.ppr : ppr }, n.content);
    });
  }
  return new Slice(Fragment.from(out), slice.openStart, slice.openEnd);
}

/** Reads a picture file and inserts it, scaled to fit the column. */
export async function insertImageFile(view: EditorView, file: File, pos?: number): Promise<void> {
  const uri = await new Promise<string>((res, rej) => {
    const r = new FileReader();
    r.onload = () => res(r.result as string);
    r.onerror = () => rej(r.error);
    r.readAsDataURL(file);
  });
  await insertImage(view, uri, file.name, pos);
}
export async function insertImage(view: EditorView, uri: string, name: string, pos?: number): Promise<void> {
  if (!/^data:image\/(png|jpe?g|gif|bmp)[;,]/i.test(uri)) return;
  const img = new Image();
  img.src = uri;
  await img.decode();
  const max = columnWidth(view.state);
  const k = Math.min(1, max / img.naturalWidth);
  const node = N.image.create({ media: uri, w: Math.round(img.naturalWidth * k), h: Math.round(img.naturalHeight * k), alt: name.replace(/\.\w+$/, '') });
  const tr = view.state.tr;
  if (pos !== undefined) tr.insert(pos, node);
  else tr.replaceSelectionWith(node, false);
  view.dispatch(tr.scrollIntoView());
}
