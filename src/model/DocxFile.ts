// A .docx/.docm/.dotx package: loads it into the editor document and writes the
// document back into a copy of the original file, leaving every other part alone.
import JSZip from 'jszip';
import type { Node as PMNode } from 'prosemirror-model';
import type { Comment, DocPayload, Part } from '../shared/messages';
import { DocxParser, type ParseContext, type Rel } from '../shared/docxParse';
import { virtualLevelEl } from '../shared/numbering';
import { isOn } from '../shared/props';
import { StyleSheet, type StyleParts } from '../shared/styles';
import { el, findAll, frag, kid, kids, normalizeNamespaces, parseXml, textOf, toXml, type XEl } from '../shared/xml';
import { writeBody } from './docxWrite';
import { blankDocx, EXTRA_STYLES } from './template';

/** A problem worth showing to the user as it is. */
export class UserError extends Error {}

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MIME: Record<string, string> = {
  png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jfif: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp',
};
const EXT: Record<string, string> = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/jpg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/svg+xml': 'svg', 'image/webp': 'webp' };
/** Refuse to unpack absurd parts (zip bombs). */
const MAX_PART = 512 * 1024 * 1024;

const relsPath = (part: string) => {
  const i = part.lastIndexOf('/') + 1;
  return `${part.slice(0, i)}_rels/${part.slice(i)}.rels`;
};
function resolve(part: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const out = part.split('/').slice(0, -1);
  for (const s of target.split('/')) {
    if (s === '..') out.pop();
    else if (s !== '.' && s) out.push(s);
  }
  return out.join('/');
}

async function readText(zip: JSZip, path: string): Promise<string> {
  const f = zip.file(path) ?? zip.file(decodeURIComponent(path));
  if (!f) return '';
  const size = (f as unknown as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize ?? 0;
  if (size > MAX_PART) throw new UserError('This document is too large to open.');
  const b = await f.async('uint8array');
  if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(b);
  if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(b);
  return new TextDecoder().decode(b);
}

async function readRels(zip: JSZip, part: string): Promise<Record<string, Rel>> {
  const out: Record<string, Rel> = {};
  const xml = await readText(zip, relsPath(part));
  if (!xml) return out;
  for (const r of kids(parseXml(xml))) {
    const external = r.a.TargetMode === 'External';
    const target = r.a.Target ?? '';
    out[r.a.Id] = { type: (r.a.Type ?? '').split('/').pop()!, target: external ? target : resolve(part, target), external };
  }
  return out;
}

export class DocxFile {
  private constructor(
    /** The file as it was opened; every save starts from it. */
    private readonly data: Uint8Array,
    private readonly mainPath: string,
    private readonly root: XEl,
    private readonly rels: Record<string, Rel>,
    private readonly ctx: ParseContext,
    readonly doc: PMNode,
    readonly styles: StyleSheet,
    private readonly view: Omit<DocPayload, 'doc'>,
    /** The document asks not to be edited (Word's "Restrict Editing"). */
    readonly isProtected: boolean,
    private readonly isNew: boolean,
    private readonly stylesXml: string,
    private readonly extras: { id: string; xml: string }[],
  ) {}

  static async load(input: Uint8Array): Promise<DocxFile> {
    const isNew = input.length === 0;
    const data = isNew ? await blankDocx() : input;
    if (data[0] === 0xd0 && data[1] === 0xcf) {
      throw new UserError(
        hasUtf16(data, 'EncryptedPackage')
          ? 'This document is protected with a password. Remove the password in Word to open it here.'
          : 'This is an old-format Word document (.doc). Save it as .docx in Word to open it here.',
      );
    }
    let zip: JSZip;
    try {
      zip = await JSZip.loadAsync(data);
    } catch {
      throw new UserError('This file is not a valid Word document (it may be damaged or incomplete).');
    }
    const top = await readRels(zip, '');
    const mainPath = Object.values(top).find((r) => r.type === 'officeDocument')?.target ?? 'word/document.xml';
    const xml = await readText(zip, mainPath);
    if (!xml) throw new UserError('This file is not a Word document: it has no document body.');
    let root: XEl;
    try {
      root = normalizeNamespaces(parseXml(xml));
    } catch (e) {
      throw new UserError(`The document is damaged and can't be read (${(e as Error).message}).`);
    }
    const body = kid(root, 'w:body');
    if (!body) throw new UserError('This file is not a Word document: it has no document body.');

    const rels = await readRels(zip, mainPath);
    const byType = (t: string) => Object.values(rels).find((r) => r.type === t && !r.external)?.target;
    const partXml = async (t: string) => {
      const p = byType(t);
      if (!p) return '';
      const s = await readText(zip, p);
      try {
        return s && toXml(normalizeNamespaces(parseXml(s)));
      } catch {
        return ''; // a broken side part shouldn't stop the document from opening
      }
    };
    const parts: StyleParts = {
      styles: await partXml('styles'),
      theme: await partXml('theme'),
      numbering: await partXml('numbering'),
      settings: await partXml('settings'),
    };
    const styles = new StyleSheet(parts);
    const stylesXml = parts.styles;
    const extras = stylesXml ? missingStyles(styles) : [];
    // The editor sees the extra styles as if the file had them.
    if (extras.length) parts.styles = stylesXml.replace(/<\/w:styles>\s*$/, () => `${extras.map((e) => e.xml).join('')}</w:styles>`);

    const ctx: ParseContext = { rels, originals: [], notes: { foot: [], end: [] } };
    const doc = new DocxParser(ctx).body(body);

    // Read-only parts
    const load = async (path: string | undefined): Promise<Part | undefined> => {
      if (!path) return undefined;
      const s = await readText(zip, path);
      if (!s) return undefined;
      try {
        return { xml: toXml(normalizeNamespaces(parseXml(s))), rels: await readRels(zip, path) };
      } catch {
        return undefined;
      }
    };
    const { header, footer } = headerFooter(root, rels);
    const view: Omit<DocPayload, 'doc'> = {
      parts, rels, media: {},
      header: await load(header),
      footer: await load(footer),
      footnotes: ctx.notes!.foot.length ? await load(byType('footnotes')) : undefined,
      endnotes: ctx.notes!.end.length ? await load(byType('endnotes')) : undefined,
      notes: ctx.notes!,
      comments: await readComments(zip, byType('comments'), byType('commentsExtended')),
      warnings: [],
    };

    // Pictures
    const wanted = new Set<string>();
    for (const r of [rels, view.header?.rels, view.footer?.rels, view.footnotes?.rels, view.endnotes?.rels]) {
      for (const x of Object.values(r ?? {})) if (x.type === 'image' && !x.external) wanted.add(x.target);
    }
    for (const p of wanted) {
      const mime = MIME[p.split('.').pop()!.toLowerCase()];
      const f = mime && zip.file(p);
      if (f) view.media[p] = `data:${mime};base64,${await f.async('base64')}`;
    }

    const settings = parts.settings ? parseXml(parts.settings) : undefined;
    const prot = kid(settings, 'w:documentProtection');
    const enforced = !!prot && isOn({ ...prot, a: { 'w:val': prot.a['w:enforcement'] ?? '0' } }) && prot.a['w:edit'] !== 'none' && prot.a['w:edit'] !== 'trackedChanges';
    if (enforced) view.warnings.push('Editing is restricted in this document, so it opens read-only.');
    else if (isOn(kid(settings, 'w:trackRevisions')) || prot?.a['w:edit'] === 'trackedChanges') {
      view.warnings.push('Track Changes is on in this document, but edits made here are not tracked.');
    }
    if (zip.file(/^_xmlsignatures\//).length && !enforced) view.warnings.push('This document is digitally signed. Saving changes will invalidate the signature.');

    return new DocxFile(data, mainPath, root, rels, ctx, doc, styles, view, enforced, isNew, stylesXml, extras);
  }

  payload(doc: PMNode): DocPayload {
    return { ...this.view, doc: doc.toJSON() };
  }

  /** The file with this document's content. */
  async serialize(doc: PMNode): Promise<Uint8Array> {
    if (doc.eq(this.doc) && !this.isNew) return this.data;
    const zip = await JSZip.loadAsync(this.data);
    for (const name of Object.keys(zip.files)) if (zip.files[name].dir) delete zip.files[name];
    const put = (path: string, content: string | Uint8Array) => zip.file(path, content, { createFolders: false });

    const newRels: { id: string; type: string; target: string; external: boolean }[] = [];
    const links = new Map<string, string>();
    const images = new Map<string, string>();
    const usedNums = new Set<string>();
    const types = new Map<string, string>(); // extension → content type
    const overrides: [string, string][] = [];
    const taken = new Set(Object.keys(this.rels));
    const addRel = (type: string, target: string, external = false) => {
      let n = newRels.length + 1;
      while (taken.has(`rIdWr${n}`)) n++;
      const id = `rIdWr${n}`;
      taken.add(id);
      newRels.push({ id, type: `${REL_NS}/${type}`, target, external });
      return id;
    };
    const dir = this.mainPath.slice(0, this.mainPath.lastIndexOf('/') + 1);
    let drawingId = Math.max(0, ...findAll(this.root, 'wp:docPr').map((e) => Number(e.a.id) || 0).filter((n) => n < 2 ** 31 - 1e6));

    const content = writeBody(doc, {
      originals: this.ctx.originals!,
      linkRel: (href) => {
        const known = Object.entries(this.rels).find(([, r]) => r.type === 'hyperlink' && r.external && r.target === href)?.[0];
        const id = known ?? links.get(href) ?? addRel('hyperlink', href, true);
        links.set(href, id);
        return id;
      },
      imageRel: (uri) => {
        let id = images.get(uri);
        if (id) return id;
        const m = /^data:([^;,]+)[^,]*?(;base64)?,(.*)$/s.exec(uri);
        if (!m) throw new UserError('A picture in the document could not be saved.');
        const ext = EXT[m[1].toLowerCase()] ?? 'png';
        let n = images.size + 1;
        while (zip.file(`${dir}media/wrImage${n}.${ext}`)) n++;
        put(`${dir}media/wrImage${n}.${ext}`, m[2] ? Buffer.from(m[3], 'base64') : Buffer.from(decodeURIComponent(m[3]), 'utf8'));
        types.set(ext, MIME[ext]);
        id = addRel('image', `media/wrImage${n}.${ext}`);
        images.set(uri, id);
        return id;
      },
      numUsed: (id) => usedNums.add(id),
      nextDrawingId: () => ++drawingId,
    });
    const body = { ...kid(this.root, 'w:body')!, c: content };
    const root = { ...this.root, c: this.root.c.map((c) => (typeof c !== 'string' && c.n === 'w:body' ? body : c)) };
    if (!root.a['xmlns:r']) root.a = { ...root.a, 'xmlns:r': REL_NS };
    const xml = toXml(root);
    put(this.mainPath, HEAD + xml);

    // Lists and styles the edits rely on
    const base = this.styles.numbering.base;
    const fresh = [...usedNums].map(Number).filter((n) => n > base).sort((a, b) => a - b);
    if (fresh.length) {
      const known = Object.values(this.rels).find((r) => r.type === 'numbering')?.target;
      const path = known ?? `${dir}numbering.xml`;
      const old = this.view.parts.numbering;
      put(path, HEAD + addNumbering(old, base, fresh));
      if (!known || !old) {
        if (!known) addRel('numbering', 'numbering.xml');
        overrides.push([`/${path}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml']);
      }
    }
    const stylesPath = Object.values(this.rels).find((r) => r.type === 'styles')?.target;
    if (stylesPath && this.stylesXml) {
      const add = this.extras.filter((e) => xml.includes(`Style w:val="${e.id}"/>`)).map((e) => e.xml);
      if (add.length) {
        const s = parseXml(this.stylesXml);
        s.c.push(...add.flatMap(frag));
        put(stylesPath, HEAD + toXml(s));
      }
    }

    if (newRels.length) {
      const path = relsPath(this.mainPath);
      const old = await readText(zip, path);
      const r = old ? parseXml(old) : el('Relationships', { xmlns: 'http://schemas.openxmlformats.org/package/2006/relationships' });
      const pre = r.n.includes(':') ? `${r.n.split(':')[0]}:` : '';
      for (const n of newRels) r.c.push(el(`${pre}Relationship`, { Id: n.id, Type: n.type, Target: n.target, TargetMode: n.external ? 'External' : undefined }));
      put(path, HEAD + toXml(r));
    }
    if (types.size || overrides.length) {
      const r = parseXml(await readText(zip, '[Content_Types].xml'));
      const pre = r.n.includes(':') ? `${r.n.split(':')[0]}:` : '';
      for (const [ext, type] of types) {
        if (!kids(r).some((d) => d.a.Extension?.toLowerCase() === ext)) r.c.unshift(el(`${pre}Default`, { Extension: ext, ContentType: type }));
      }
      for (const [part, type] of overrides) {
        if (!kids(r).some((d) => d.a.PartName === part)) r.c.push(el(`${pre}Override`, { PartName: part, ContentType: type }));
      }
      put('[Content_Types].xml', HEAD + toXml(r));
    }
    const core = await readText(zip, 'docProps/core.xml');
    if (core) {
      const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
      put('docProps/core.xml', core.replace(/(<dcterms:modified\b[^>]*>)[^<]*(<\/dcterms:modified>)/, `$1${now}$2`));
    }
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  }
}

/** The EXTRA_STYLES a style sheet lacks, adapted to its default styles. */
function missingStyles(sheet: StyleSheet): { id: string; xml: string }[] {
  const names = new Set([...sheet.styles.values()].map((s) => s.name.toLowerCase()));
  const base = (xml: string, id: string, def: string) => (def ? xml.replaceAll(`"${id}"`, `"${def}"`) : xml.replace(new RegExp(`<w:(basedOn|next) w:val="${id}"/>`, 'g'), ''));
  return EXTRA_STYLES.filter((e) => !sheet.styles.has(e.id) && !names.has(e.name)).map((e) => ({
    id: e.id,
    xml: base(base(e.xml, 'Normal', sheet.defaultPara), 'TableNormal', sheet.defaultTable),
  }));
}

function addNumbering(xml: string, base: number, ids: number[]): string {
  const root = xml ? parseXml(xml) : el('w:numbering', { 'xmlns:w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main' });
  const abs = kids(root).filter((k) => k.n === 'w:abstractNum');
  let absId = Math.max(-1, ...abs.map((a) => Number(a.a['w:abstractNumId']) || 0));
  const newAbs: XEl[] = [];
  const newNums: XEl[] = [];
  let decimalAbs = -1;
  for (const id of ids) {
    const bullet = id === base + 1;
    if (bullet || decimalAbs < 0) {
      absId++;
      if (!bullet) decimalAbs = absId;
      newAbs.push(
        el('w:abstractNum', { 'w:abstractNumId': absId }, [
          el('w:multiLevelType', { 'w:val': 'hybridMultilevel' }),
          ...Array.from({ length: 9 }, (_, i) => virtualLevelEl(bullet, i)),
        ]),
      );
    }
    newNums.push(
      el('w:num', { 'w:numId': id }, [
        el('w:abstractNumId', { 'w:val': bullet ? absId : decimalAbs }),
        // Numbered lists share a definition; the override makes each start at 1.
        ...(bullet ? [] : Array.from({ length: 9 }, (_, i) => el('w:lvlOverride', { 'w:ilvl': i }, [el('w:startOverride', { 'w:val': 1 })]))),
      ]),
    );
  }
  // Order in the part: picture bullets, abstractNum*, num*, numIdMacAtCleanup.
  const c = kids(root);
  const lastAbs = c.reduce((p, k, i) => (k.n === 'w:abstractNum' || k.n === 'w:numPicBullet' ? i + 1 : p), 0);
  c.splice(lastAbs, 0, ...newAbs);
  const lastNum = c.reduce((p, k, i) => (k.n === 'w:num' ? i + 1 : p), lastAbs + newAbs.length);
  c.splice(lastNum, 0, ...newNums);
  return toXml({ ...root, c });
}

/** The header and footer to show: the first section's normal ones, else its first-page ones. */
function headerFooter(root: XEl, rels: Record<string, Rel>): { header?: string; footer?: string } {
  const pick = (name: string) => {
    for (const s of findAll(root, 'w:sectPr')) {
      const refs = kids(s).filter((k) => k.n === name);
      const first = isOn(kid(s, 'w:titlePg')) ? refs.find((r) => r.a['w:type'] === 'first') : undefined;
      const ref = first ?? refs.find((r) => r.a['w:type'] === 'default') ?? refs[0];
      if (ref) return rels[ref.a['r:id']]?.target;
    }
    return undefined;
  };
  return { header: pick('w:headerReference'), footer: pick('w:footerReference') };
}

async function readComments(zip: JSZip, path: string | undefined, extPath: string | undefined): Promise<Comment[]> {
  if (!path) return [];
  try {
    const root = normalizeNamespaces(parseXml(await readText(zip, path)));
    const byPara = new Map<string, string>(); // last paragraph id → comment id
    const out = kids(root)
      .filter((c) => c.n === 'w:comment')
      .map((c): Comment => {
        const paras = findAll(c, 'w:p');
        const last = paras.at(-1)?.a['w14:paraId'];
        const id = c.a['w:id'] ?? '';
        if (last) byPara.set(last, id);
        return {
          id, author: c.a['w:author'] ?? '', date: (c.a['w:date'] ?? '').slice(0, 10),
          text: paras.map((p) => findAll(p, 'w:t').map(textOf).join('')).join('\n').trim(),
        };
      });
    const ext = extPath && (await readText(zip, extPath));
    if (ext) {
      for (const e of kids(parseXml(ext))) {
        const get = (n: string) => Object.entries(e.a).find(([k]) => k.endsWith(`:${n}`))?.[1];
        const c = out.find((x) => x.id === byPara.get(get('paraId') ?? ''));
        if (!c) continue;
        c.done = get('done') === '1' || undefined;
        c.parent = byPara.get(get('paraIdParent') ?? '');
      }
    }
    return out;
  } catch {
    return [];
  }
}

function hasUtf16(data: Uint8Array, s: string): boolean {
  return Buffer.from(data.buffer, data.byteOffset, data.byteLength).includes(Buffer.from(s, 'utf16le'));
}

