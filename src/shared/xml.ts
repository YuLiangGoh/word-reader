// A small lossless XML tree: enough for OOXML parts (no DTDs), with no DOM
// dependency so the same code runs in the extension host, the webview and tests.

export interface XEl {
  /** Qualified name, e.g. "w:p". */
  n: string;
  a: Record<string, string>;
  c: XNode[];
}
export type XNode = XEl | string;

const ENT: Record<string, string> = { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' };
const decode = (s: string) =>
  s.includes('&')
    ? s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (m, hex, dec, name) =>
        hex ? String.fromCodePoint(parseInt(hex, 16)) : dec ? String.fromCodePoint(Number(dec)) : ENT[name] ?? m,
      )
    : s;

/** Characters XML 1.0 can't hold at all; Word refuses files that contain them. */
// eslint-disable-next-line no-control-regex
const ILLEGAL = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g;
export const escText = (s: string) =>
  s.replace(ILLEGAL, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r/g, '&#13;');
export const escAttr = (s: string) =>
  escText(s).replace(/"/g, '&quot;').replace(/\n/g, '&#10;').replace(/\t/g, '&#9;');

const isSpace = (c: number) => c === 32 || c === 10 || c === 13 || c === 9;

/** Parses a sequence of elements (a document, or a fragment with several roots). */
export function parseNodes(src: string): XNode[] {
  const root: XNode[] = [];
  const stack: XEl[] = [];
  let out = root;
  let i = 0;
  const len = src.length;
  const bad = (msg: string): never => {
    throw new Error(`Invalid XML: ${msg} at offset ${i}`);
  };
  while (i < len) {
    const lt = src.indexOf('<', i);
    if (lt < 0) {
      if (i < len) out.push(decode(src.slice(i)));
      break;
    }
    if (lt > i) out.push(decode(src.slice(i, lt)));
    i = lt;
    const next = src.charCodeAt(i + 1);
    if (next === 63 /* ? */) {
      const e = src.indexOf('?>', i);
      if (e < 0) bad('unterminated processing instruction');
      i = e + 2;
    } else if (next === 33 /* ! */) {
      if (src.startsWith('<!--', i)) {
        const e = src.indexOf('-->', i);
        if (e < 0) bad('unterminated comment');
        i = e + 3;
      } else if (src.startsWith('<![CDATA[', i)) {
        const e = src.indexOf(']]>', i);
        if (e < 0) bad('unterminated CDATA');
        out.push(src.slice(i + 9, e));
        i = e + 3;
      } else {
        const e = src.indexOf('>', i);
        if (e < 0) bad('unterminated declaration');
        i = e + 1;
      }
    } else if (next === 47 /* / */) {
      const e = src.indexOf('>', i);
      const el = stack.pop();
      if (e < 0 || !el || src.slice(i + 2, e).trim() !== el.n) bad('mismatched closing tag');
      out = stack.length ? stack[stack.length - 1].c : root;
      i = e + 1;
    } else {
      let j = i + 1;
      let ch = 0;
      while (j < len && !isSpace((ch = src.charCodeAt(j))) && ch !== 62 && ch !== 47) j++;
      const el: XEl = { n: src.slice(i + 1, j), a: {}, c: [] };
      if (!el.n) bad('empty tag name');
      for (;;) {
        while (j < len && isSpace(src.charCodeAt(j))) j++;
        if (j >= len) bad('unterminated tag');
        ch = src.charCodeAt(j);
        if (ch === 62) {
          out.push(el);
          stack.push(el);
          out = el.c;
          j++;
          break;
        }
        if (ch === 47) {
          if (src.charCodeAt(j + 1) !== 62) bad('stray "/"');
          out.push(el);
          j += 2;
          break;
        }
        const eq = src.indexOf('=', j);
        if (eq < 0) bad('attribute without a value');
        const name = src.slice(j, eq).trim();
        j = eq + 1;
        while (isSpace(src.charCodeAt(j))) j++;
        const q = src[j];
        if (q !== '"' && q !== "'") bad('unquoted attribute');
        const e = src.indexOf(q, j + 1);
        if (e < 0) bad('unterminated attribute');
        el.a[name] = decode(src.slice(j + 1, e));
        j = e + 1;
      }
      i = j;
    }
  }
  if (stack.length) bad(`<${stack[stack.length - 1].n}> is never closed`);
  return root;
}

export const isEl = (n: XNode): n is XEl => typeof n !== 'string';

export function parseXml(src: string): XEl {
  const el = parseNodes(src.charCodeAt(0) === 0xfeff ? src.slice(1) : src).find(isEl);
  if (!el) throw new Error('Invalid XML: no root element');
  return el;
}

export function toXml(n: XNode): string {
  if (typeof n === 'string') return escText(n);
  let s = '<' + n.n;
  for (const k in n.a) s += ` ${k}="${escAttr(n.a[k])}"`;
  if (!n.c.length) return s + '/>';
  s += '>';
  for (const c of n.c) s += toXml(c);
  return `${s}</${n.n}>`;
}
export const nodesToXml = (ns: XNode[]) => ns.map(toXml).join('');

const cache = new Map<string, XEl[]>();
/** Parses a fragment kept in a document attribute. Cached: treat the result as read-only. */
export function frag(src: string): XEl[] {
  if (!src) return [];
  let v = cache.get(src);
  if (!v) {
    if (cache.size > 20000) cache.clear();
    cache.set(src, (v = parseNodes(src).filter(isEl)));
  }
  return v;
}
export const frag1 = (src: string): XEl | undefined => frag(src)[0];

export const el = (n: string, a: Record<string, string | number | undefined> = {}, c: XNode[] = []): XEl => {
  const attrs: Record<string, string> = {};
  for (const k in a) if (a[k] !== undefined) attrs[k] = String(a[k]);
  return { n, a: attrs, c };
};
export const kids = (e: XEl | undefined): XEl[] => (e ? e.c.filter(isEl) : []);
export const kid = (e: XEl | undefined, name: string): XEl | undefined =>
  e?.c.find((c): c is XEl => typeof c !== 'string' && c.n === name);
export const val = (e: XEl | undefined, attr = 'w:val'): string | undefined => e?.a[attr];
export const kidVal = (e: XEl | undefined, name: string, attr = 'w:val') => kid(e, name)?.a[attr];

/** First descendant with a name, in document order. */
export function find(e: XEl | undefined, name: string): XEl | undefined {
  if (!e) return undefined;
  for (const c of e.c) {
    if (typeof c === 'string') continue;
    if (c.n === name) return c;
    const r = find(c, name);
    if (r) return r;
  }
  return undefined;
}
export function findAll(e: XEl | undefined, name: string, out: XEl[] = []): XEl[] {
  for (const c of kids(e)) {
    if (c.n === name) out.push(c);
    findAll(c, name, out);
  }
  return out;
}
export const textOf = (n: XNode): string => (typeof n === 'string' ? n : n.c.map(textOf).join(''));

// ---------------------------------------------------------------------------
// Namespaces

const CANON: [RegExp, string][] = [
  [/^http:\/\/(schemas\.openxmlformats\.org|purl\.oclc\.org\/ooxml)\/wordprocessingml(\/2006)?\/main$/, 'w'],
  [/^http:\/\/(schemas\.openxmlformats\.org|purl\.oclc\.org\/ooxml)\/officeDocument(\/2006)?\/relationships$/, 'r'],
  [/^http:\/\/(schemas\.openxmlformats\.org|purl\.oclc\.org\/ooxml)\/officeDocument(\/2006)?\/math$/, 'm'],
  [/^http:\/\/(schemas\.openxmlformats\.org|purl\.oclc\.org\/ooxml)\/drawingml(\/2006)?\/wordprocessingDrawing$/, 'wp'],
  [/^http:\/\/(schemas\.openxmlformats\.org|purl\.oclc\.org\/ooxml)\/drawingml(\/2006)?\/main$/, 'a'],
  [/^http:\/\/(schemas\.openxmlformats\.org|purl\.oclc\.org\/ooxml)\/drawingml(\/2006)?\/picture$/, 'pic'],
  [/^http:\/\/schemas\.openxmlformats\.org\/markup-compatibility\/2006$/, 'mc'],
  [/^http:\/\/schemas\.microsoft\.com\/office\/word\/2010\/wordml$/, 'w14'],
];
const canon = (uri: string) => CANON.find(([re]) => re.test(uri))?.[1];

/**
 * Gives the well-known namespaces their usual prefixes and declares every
 * namespace on the root, so any subtree can be moved around on its own.
 */
export function normalizeNamespaces(root: XEl): XEl {
  const top: Record<string, string> = {}; // prefix → uri declared on the output root
  const visit = (e: XEl, scope: Record<string, string>): XEl => {
    let map = scope; // source prefix → output prefix
    const a: Record<string, string> = {};
    for (const k in e.a) {
      if (k !== 'xmlns' && !k.startsWith('xmlns:')) continue;
      if (map === scope) map = { ...scope };
      const src = k === 'xmlns' ? '' : k.slice(6);
      const uri = e.a[k];
      let out = canon(uri) ?? src;
      if (out !== '' && top[out] !== undefined && top[out] !== uri) {
        // Same prefix, different namespace elsewhere in the part: pick a free one.
        const base = out;
        for (let i = 1; top[out] !== undefined && top[out] !== uri; i++) out = `${base}_${i}`;
      }
      map[src] = out;
      if (out === '') a.xmlns = uri; // unknown default namespace: stays local
      else top[out] = uri;
    }
    const rename = (q: string, isAttr: boolean) => {
      const c = q.indexOf(':');
      if (c < 0) return isAttr || !map[''] ? q : `${map['']}:${q}`;
      const p = q.slice(0, c);
      return map[p] !== undefined && map[p] !== p ? `${map[p]}:${q.slice(c + 1)}` : q;
    };
    for (const k in e.a) {
      if (k === 'xmlns' || k.startsWith('xmlns:')) continue;
      let v = e.a[k];
      const name = rename(k, true);
      if (name === 'mc:Ignorable' || (k === 'Requires' && e.n.endsWith(':Choice'))) {
        v = v.split(/\s+/).filter(Boolean).map((p) => map[p] ?? p).join(' ');
      }
      a[name] = v;
    }
    return { n: rename(e.n, false), a, c: e.c.map((c) => (typeof c === 'string' ? c : visit(c, map))) };
  };
  const out = visit(root, {});
  const decl: Record<string, string> = {};
  for (const p in top) decl[`xmlns:${p}`] = top[p];
  out.a = { ...decl, ...out.a };
  return out;
}
