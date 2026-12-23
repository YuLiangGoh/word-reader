// List definitions (numbering.xml), including the ones this editor adds.
import { isSymbolFont, symbolText } from './symbols';
import { el, kid, kids, kidVal, parseXml, type XEl } from './xml';

export interface Level {
  el: XEl;
  start: number;
  fmt: string;
  text: string;
  suff: string;
  legal: boolean;
  /** Restart after this (1-based) level; 0 = never. undefined = any higher level. */
  restart?: number;
  pStyle?: string;
}
interface Num {
  abs: string;
  over: Map<number, { start?: number; lvl?: Level }>;
}

function readLevel(e: XEl): Level {
  const font = kid(kid(e, 'w:rPr'), 'w:rFonts')?.a;
  const f = font?.['w:ascii'] ?? font?.['w:hAnsi'];
  const fmt = kidVal(e, 'w:numFmt') ?? kidVal(find2(e), 'w:numFmt') ?? 'decimal';
  let text = kidVal(e, 'w:lvlText') ?? '';
  if (fmt === 'bullet') text = kid(e, 'w:lvlPicBulletId') ? '•' : symbolText(text, isSymbolFont(f) ? f : undefined);
  const restart = kidVal(e, 'w:lvlRestart');
  return {
    el: e,
    start: Number(kidVal(e, 'w:start') ?? 0),
    fmt,
    text,
    suff: kidVal(e, 'w:suff') ?? 'tab',
    legal: !!kid(e, 'w:isLgl') && kidVal(e, 'w:isLgl') !== '0',
    restart: restart === undefined ? undefined : Number(restart),
    pStyle: kidVal(e, 'w:pStyle'),
  };
}
/** Newer number formats sit in mc:AlternateContent; use the fallback Word writes for us. */
const find2 = (e: XEl) => kid(kid(e, 'mc:AlternateContent'), 'mc:Fallback');

export class Numbering {
  private abstracts = new Map<string, Map<number, Level>>();
  private nums = new Map<string, Num>();
  /** Lists created here get ids above every id in the file; see virtualLevel. */
  readonly base: number;

  constructor(xml: string, styleNum?: (styleId: string) => string | undefined) {
    const linked = new Map<string, string>();
    let max = 0;
    if (xml) {
      const root = parseXml(xml);
      for (const e of kids(root)) {
        if (e.n === 'w:abstractNum') {
          const id = e.a['w:abstractNumId'];
          const lvls = new Map<number, Level>();
          for (const l of kids(e)) if (l.n === 'w:lvl') lvls.set(Number(l.a['w:ilvl']), readLevel(l));
          this.abstracts.set(id, lvls);
          const link = kidVal(e, 'w:numStyleLink');
          if (link) linked.set(id, link);
        } else if (e.n === 'w:num') {
          const over: Num['over'] = new Map();
          for (const o of kids(e)) {
            if (o.n !== 'w:lvlOverride') continue;
            const lvl = kid(o, 'w:lvl');
            const start = kidVal(o, 'w:startOverride');
            over.set(Number(o.a['w:ilvl']), {
              lvl: lvl && readLevel(lvl),
              start: start === undefined ? undefined : Number(start),
            });
          }
          const id = e.a['w:numId'];
          max = Math.max(max, Number(id) || 0);
          this.nums.set(id, { abs: kidVal(e, 'w:abstractNumId') ?? '', over });
        }
      }
    }
    for (const [abs, style] of linked) {
      const target = this.nums.get(styleNum?.(style) ?? '');
      const lvls = target && this.abstracts.get(target.abs);
      if (lvls?.size) this.abstracts.set(abs, lvls);
    }
    this.base = max;
  }

  has(numId: string): boolean {
    return this.nums.has(numId) || Number(numId) > this.base;
  }

  level(numId: string, ilvl: number): Level | undefined {
    const n = this.nums.get(numId);
    if (!n) return Number(numId) > this.base ? virtualLevel(Number(numId) === this.base + 1, ilvl) : undefined;
    return n.over.get(ilvl)?.lvl ?? this.abstracts.get(n.abs)?.get(ilvl);
  }

  /** Lists sharing this key count together. */
  listKey(numId: string): string {
    return this.nums.get(numId)?.abs ?? `v${numId}`;
  }
  startOverride(numId: string, ilvl: number): number | undefined {
    return this.nums.get(numId)?.over.get(ilvl)?.start;
  }
  /** The level a paragraph style is tied to in its list. */
  levelOfStyle(numId: string, styleId: string): number | undefined {
    for (let i = 0; i < 9; i++) if (this.level(numId, i)?.pStyle === styleId) return i;
    return undefined;
  }

  get bulletId(): string {
    return String(this.base + 1);
  }
  isBullet(numId: string): boolean {
    return this.level(numId, 0)?.fmt === 'bullet';
  }
}

// Lists made in the editor: base+1 is the bullet list, anything above it a numbered
// list of its own. Nothing is stored until save, which writes the ones in use.
const BULLETS: [string, string][] = [['\uf0b7', 'Symbol'], ['o', 'Courier New'], ['\uf0a7', 'Wingdings']];
const FORMATS = ['decimal', 'lowerLetter', 'lowerRoman'];

export function virtualLevelEl(bullet: boolean, i: number): XEl {
  const c = [
    el('w:start', { 'w:val': 1 }),
    el('w:numFmt', { 'w:val': bullet ? 'bullet' : FORMATS[i % 3] }),
    el('w:lvlText', { 'w:val': bullet ? BULLETS[i % 3][0] : `%${i + 1}.` }),
    el('w:lvlJc', { 'w:val': 'left' }),
    el('w:pPr', {}, [el('w:ind', { 'w:left': 720 * (i + 1), 'w:hanging': 360 })]),
  ];
  if (bullet) {
    const f = BULLETS[i % 3][1];
    c.push(el('w:rPr', {}, [el('w:rFonts', { 'w:ascii': f, 'w:hAnsi': f, 'w:cs': f, 'w:hint': 'default' })]));
  }
  return el('w:lvl', { 'w:ilvl': i }, c);
}
const virtual = new Map<string, Level>();
function virtualLevel(bullet: boolean, i: number): Level {
  const k = `${bullet}${i}`;
  let l = virtual.get(k);
  if (!l) virtual.set(k, (l = readLevel(virtualLevelEl(bullet, i))));
  return l;
}

const ROMAN: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
export function formatNumber(n: number, fmt: string): string {
  switch (fmt) {
    case 'none':
      return '';
    case 'lowerRoman':
    case 'upperRoman': {
      if (n < 1 || n > 32767) return String(n);
      let s = '';
      for (const [v, r] of ROMAN) while (n >= v) (s += r), (n -= v);
      return fmt === 'upperRoman' ? s.toUpperCase() : s;
    }
    case 'lowerLetter':
    case 'upperLetter': {
      if (n < 1) return String(n);
      const s = String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.min(20, Math.floor((n - 1) / 26) + 1));
      return fmt === 'upperLetter' ? s.toUpperCase() : s;
    }
    case 'decimalZero':
      return n < 10 ? `0${n}` : String(n);
    case 'ordinal': {
      const t = n % 100;
      return n + (t > 10 && t < 14 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] ?? 'th');
    }
    case 'decimalEnclosedCircle':
    case 'decimalEnclosedCircleChinese':
      return n >= 1 && n <= 20 ? String.fromCodePoint(0x245f + n) : String(n);
    case 'chineseCounting':
    case 'chineseCountingThousand':
    case 'ideographDigital':
    case 'japaneseCounting':
    case 'taiwaneseCountingThousand':
    case 'chineseLegalSimplified': {
      const d = '零一二三四五六七八九';
      if (n < 1 || n > 99) return String(n);
      if (n < 10) return d[n];
      return `${n < 20 ? '' : d[Math.floor(n / 10)]}十${n % 10 ? d[n % 10] : ''}`;
    }
    case 'bullet':
      return '•';
    default:
      return String(n);
  }
}

/** Running counters for one pass over the document. */
export class ListCounter {
  private counts = new Map<string, number[]>();
  private seen = new Set<string>();
  constructor(private readonly numbering: Numbering) {}

  /** The label for the next paragraph of a list, e.g. "2.1". */
  next(numId: string, ilvl: number): { text: string; level: Level } | undefined {
    const level = this.numbering.level(numId, ilvl);
    if (!level) return undefined;
    const key = this.numbering.listKey(numId);
    let c = this.counts.get(key);
    if (!c) this.counts.set(key, (c = []));
    for (let i = 0; i <= ilvl; i++) {
      const tag = `${numId}/${i}`;
      if (this.seen.has(tag)) continue;
      this.seen.add(tag);
      const start = this.numbering.startOverride(numId, i);
      if (start !== undefined) {
        c[i] = start - 1;
        if (i < ilvl) c[i] = start;
      }
    }
    c[ilvl] = c[ilvl] === undefined ? level.start : c[ilvl] + 1;
    for (let i = 0; i < ilvl; i++) c[i] ??= this.numbering.level(numId, i)?.start ?? 1;
    for (let i = ilvl + 1; i < 9; i++) {
      if (c[i] === undefined) continue;
      const r = this.numbering.level(numId, i)?.restart;
      if (r === undefined || (r !== 0 && ilvl < r)) delete c[i];
    }
    if (level.fmt === 'bullet') return { text: level.text, level };
    const text = level.text.replace(/%(\d)/g, (_, d) => {
      const i = Number(d) - 1;
      const l = this.numbering.level(numId, i);
      return l && c[i] !== undefined ? formatNumber(c[i], level.legal ? 'decimal' : l.fmt) : '';
    });
    return { text, level };
  }
}
