// The document model. Every node and mark keeps the OOXML it came from (as a
// string attribute), so nothing the editor doesn't understand is lost on save.
import { Schema, type DOMOutputSpec, type Mark, type Node as PMNode } from 'prosemirror-model';

export type WrapKind = 'link' | 'ins' | 'del' | 'sdt' | 'field' | 'other';
export type AtomKind =
  | 'marker' // zero width: bookmarks, comment anchors, field codes
  | 'note' // footnote/endnote reference
  | 'text' // symbols, checkboxes and other things shown as plain characters
  | 'math'
  | 'box' // text boxes and shapes
  | 'other';

/** How a picture sits on the page (from wp:anchor). Lengths in px. */
export interface Placement {
  mode: 'left' | 'right' | 'block' | 'abs';
  x?: number;
  y?: number;
  /** x is measured from the page edge instead of the text column. */
  page?: boolean;
  behind?: boolean;
  align?: 'left' | 'center' | 'right';
}

/** Styling is supplied by the webview; the extension host never renders. */
export interface RenderHooks {
  para(node: PMNode): { cls: string; css: string; tag: string };
  run(mark: Mark): { cls: string; css: string };
  media(ref: string): string;
}
const plain = { cls: '', css: '' };
export const hooks: RenderHooks = {
  para: () => ({ ...plain, tag: 'p' }),
  run: () => plain,
  media: (r) => r,
};

const clean = (a: Record<string, string | undefined | null>) => {
  const o: Record<string, string> = {};
  for (const k in a) if (a[k]) o[k] = a[k]!;
  return o;
};

export const schema = new Schema({
  nodes: {
    // tail: XML after the last block; sect: the body's final w:sectPr.
    doc: { content: 'block+', attrs: { tail: { default: '' }, sect: { default: '' } } },
    paragraph: {
      group: 'block',
      content: 'inline*',
      definingForContent: true, // pasted into an empty paragraph, it keeps its own formatting
      attrs: {
        src: { default: null }, // index of the original element (see docxParse)
        ppr: { default: '' }, // <w:pPr>…</w:pPr>
        attrs: { default: '' }, // JSON of the w:p attributes
        lead: { default: '' }, // bookmarks etc. before the first run
        trail: { default: '' }, // …and after the last one
        before: { default: '' }, // block-level markers in front of the paragraph
      },
      parseDOM: [
        {
          tag: '[data-ppr]',
          getAttrs: (d) => ({ ppr: (d as HTMLElement).dataset.ppr ?? '' }),
        },
        { tag: 'p' },
      ],
      toDOM: (n): DOMOutputSpec => {
        const { cls, css, tag } = hooks.para(n);
        return [tag, clean({ class: cls, style: css, 'data-ppr': n.attrs.ppr || ' ' }), 0];
      },
    },
    sdt: {
      group: 'block',
      content: 'block+',
      attrs: { src: { default: null }, xml: { default: '' }, before: { default: '' }, tail: { default: '' } },
      parseDOM: [],
      toDOM: (): DOMOutputSpec => ['div', { class: 'sdt' }, 0],
    },
    raw_block: {
      group: 'block',
      atom: true,
      attrs: { src: { default: null }, xml: { default: '' }, label: { default: '' }, before: { default: '' } },
      toDOM: (n): DOMOutputSpec => ['div', { class: 'raw-block' }, n.attrs.label || 'Embedded content'],
    },
    table: {
      group: 'block',
      content: 'table_row+',
      tableRole: 'table',
      isolating: true,
      attrs: {
        src: { default: null },
        tblpr: { default: '' },
        before: { default: '' },
      },
      parseDOM: [{ tag: 'table', getAttrs: (d) => ({ tblpr: (d as HTMLElement).dataset.tblpr ?? '' }) }],
      toDOM: (n): DOMOutputSpec => ['table', clean({ 'data-tblpr': n.attrs.tblpr }), ['tbody', 0]],
    },
    table_row: {
      content: 'table_cell*',
      tableRole: 'row',
      // pre: tblPrEx + trPr; wrap: JSON {key, xml} of a content control around the row
      attrs: { pre: { default: '' }, attrs: { default: '' }, wrap: { default: '' }, before: { default: '' } },
      parseDOM: [{ tag: 'tr', getAttrs: (d) => ({ pre: (d as HTMLElement).dataset.pre ?? '' }) }],
      toDOM: (n): DOMOutputSpec => ['tr', clean({ 'data-pre': n.attrs.pre }), 0],
    },
    table_cell: {
      content: 'block+',
      tableRole: 'cell',
      isolating: true,
      attrs: {
        colspan: { default: 1 },
        rowspan: { default: 1 },
        colwidth: { default: null },
        tcpr: { default: '' },
        cont: { default: null }, // original XML of the vMerge continuation cells below
        ghost: { default: false }, // fills a gap (gridBefore/gridAfter, short rows); not in the file
        wrap: { default: '' },
        before: { default: '' },
        tail: { default: '' },
      },
      parseDOM: [
        {
          tag: 'td,th',
          getAttrs: (dom) => {
            const d = dom as HTMLElement;
            const cw = d.dataset.colwidth?.split(',').map(Number);
            const colspan = Math.max(1, Number(d.getAttribute('colspan')) || 1);
            return {
              colspan,
              rowspan: Math.max(1, Number(d.getAttribute('rowspan')) || 1),
              colwidth: cw && cw.length === colspan && cw.every((w) => w > 0) ? cw : null,
              tcpr: d.dataset.tcpr ?? '',
            };
          },
        },
      ],
      toDOM: (n): DOMOutputSpec => {
        const a = n.attrs;
        return [
          'td',
          clean({
            colspan: a.colspan !== 1 ? String(a.colspan) : '',
            rowspan: a.rowspan !== 1 ? String(a.rowspan) : '',
            'data-colwidth': a.colwidth?.join(','),
            'data-tcpr': a.tcpr,
            class: a.ghost ? 'ghost' : '',
          }),
          0,
        ];
      },
    },
    text: { group: 'inline' },
    tab: {
      group: 'inline',
      inline: true,
      selectable: false,
      leafText: () => '\t',
      parseDOM: [{ tag: 'span.tab' }],
      toDOM: (): DOMOutputSpec => ['span', { class: 'tab' }, '\u200b'],
    },
    br: {
      group: 'inline',
      inline: true,
      selectable: false,
      leafText: () => '\n',
      attrs: { type: { default: '' }, clear: { default: '' } },
      parseDOM: [
        { tag: 'span.page-break', getAttrs: () => ({ type: 'page' }) },
        { tag: 'br' },
      ],
      toDOM: (n): DOMOutputSpec =>
        n.attrs.type === 'page' || n.attrs.type === 'column'
          ? ['span', { class: 'page-break', 'data-label': n.attrs.type === 'page' ? 'Page break' : 'Column break' }]
          : ['br'],
    },
    image: {
      group: 'inline',
      inline: true,
      draggable: true,
      attrs: {
        xml: { default: '' }, // the run holding the drawing; '' for pictures added here
        media: { default: '' }, // zip path, data: URI, or '' when it can't be shown
        w: { default: 0 },
        h: { default: 0 },
        alt: { default: '' },
        place: { default: null },
        crop: { default: null }, // [l, t, r, b] as fractions
        rot: { default: 0 },
      },
      parseDOM: [
        {
          tag: 'img[src]',
          getAttrs: (dom) => {
            const d = dom as HTMLImageElement;
            const src = d.getAttribute('src') ?? '';
            if (!/^data:image\/(png|jpe?g|gif|bmp)[;,]/i.test(src)) return false;
            return {
              media: src,
              w: Number(d.dataset.w) || d.width || 0,
              h: Number(d.dataset.h) || d.height || 0,
              alt: d.alt || '',
            };
          },
        },
      ],
      toDOM: (n): DOMOutputSpec => [
        'img',
        clean({
          src: hooks.media(n.attrs.media),
          alt: n.attrs.alt,
          width: n.attrs.w ? String(Math.round(n.attrs.w)) : '',
          height: n.attrs.h ? String(Math.round(n.attrs.h)) : '',
          'data-w': String(n.attrs.w || ''),
          'data-h': String(n.attrs.h || ''),
        }),
      ],
    },
    atom: {
      group: 'inline',
      inline: true,
      selectable: true,
      attrs: {
        xml: { default: '' }, // one or more children of w:p
        kind: { default: 'other' },
        text: { default: '' },
        rpr: { default: '' }, // formatting of the run it was in, for display
      },
      leafText: (n) => (n.attrs.kind === 'marker' || n.attrs.kind === 'note' ? '' : n.attrs.text),
      // Copies outside the editor become their text; XML with ids can't travel between files.
      toDOM: (n): DOMOutputSpec => ['span', { class: `atom ${n.attrs.kind}` }, n.attrs.kind === 'marker' ? '' : n.attrs.text],
    },
  },
  marks: {
    // An element around runs: hyperlink, tracked change, content control, simple field.
    wrap: {
      excludes: '',
      inclusive: false,
      attrs: {
        kind: { default: 'other' },
        key: {}, // unique per source element, so neighbours stay separate
        depth: { default: 0 },
        xml: { default: '' }, // the element without its runs; '' for links added here
        href: { default: '' },
        title: { default: '' },
      },
      parseDOM: [
        {
          tag: 'a[href]',
          getAttrs: (dom) => {
            const href = (dom as HTMLElement).getAttribute('href') ?? '';
            if (!isSafeHref(href)) return false;
            return { kind: 'link', key: newKey(), href };
          },
        },
      ],
      toDOM: (m): DOMOutputSpec => {
        const { kind, href, title } = m.attrs;
        if (kind === 'link') return ['a', clean({ 'data-href': href, title: title || href, class: 'link' }), 0]; // no href: VS Code would open it on any click
        if (kind === 'ins' || kind === 'del') return ['span', clean({ class: kind, title }), 0];
        return ['span', clean({ class: `w-${kind}`, title }), 0];
      },
    },
    run: {
      attrs: { rpr: {} }, // <w:rPr>…</w:rPr>, never ''
      parseDOM: [
        {
          tag: 'span[data-rpr]',
          getAttrs: (d) => ({ rpr: (d as HTMLElement).dataset.rpr }),
        },
      ],
      toDOM: (m): DOMOutputSpec => {
        const { cls, css } = hooks.run(m);
        return ['span', clean({ class: cls, style: css, 'data-rpr': m.attrs.rpr }), 0];
      },
    },
  },
});

let keySeq = 0;
/** A key for wrappers created while editing; never clashes with parsed ones ("s…"). */
export const newKey = () => `n${Date.now().toString(36)}${(keySeq++).toString(36)}`;

export const isSafeHref = (h: string) => /^(https?:|mailto:|tel:|ftp:|#)/i.test(h);

export const N = schema.nodes;
export const M = schema.marks;
export const runMark = (rpr: string) => (rpr ? [M.run.create({ rpr })] : []);
