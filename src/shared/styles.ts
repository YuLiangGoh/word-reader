// Style resolution: styles.xml + theme + settings → effective properties and CSS.
import { Numbering } from './numbering';
import { isOn, mergeProps, pt, twips, type Props } from './props';
import { isSymbolFont } from './symbols';
import { find, frag1, kid, kids, kidVal, parseXml, type XEl } from './xml';

export interface Style {
  id: string;
  type: string;
  name: string;
  basedOn?: string;
  next?: string;
  el: XEl;
  hidden: boolean;
  quick: boolean;
}

/** What the toolbar shows for the text at the cursor. */
export interface RunLook {
  b: boolean;
  i: boolean;
  u: boolean;
  strike: boolean;
  sub: boolean;
  sup: boolean;
  font: string;
  /** Points. */
  size: number;
  color?: string;
  highlight?: string;
}

const DEFAULT_THEME: Record<string, string> = {
  dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5',
  accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72',
};
const THEME_ALIAS: Record<string, string> = {
  text1: 'dk1', dark1: 'dk1', background1: 'lt1', light1: 'lt1', text2: 'dk2', dark2: 'dk2', background2: 'lt2', light2: 'lt2',
  hyperlink: 'hlink', followedHyperlink: 'folHlink', tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2',
};
export const HIGHLIGHTS: Record<string, string> = {
  yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', blue: '0000FF', red: 'FF0000', darkBlue: '000080',
  darkCyan: '008080', darkGreen: '008000', darkMagenta: '800080', darkRed: '800000', darkYellow: '808000', darkGray: '808080',
  lightGray: 'C0C0C0', black: '000000', white: 'FFFFFF',
};
/** Metric-compatible or similar fonts for Office fonts that may not be installed. */
const FALLBACK: Record<string, string> = {
  calibri: 'Carlito, "Helvetica Neue", Arial, sans-serif', 'calibri light': 'Carlito, "Helvetica Neue", Arial, sans-serif',
  aptos: 'Carlito, "Helvetica Neue", Arial, sans-serif', 'aptos display': 'Carlito, "Helvetica Neue", Arial, sans-serif',
  cambria: 'Caladea, Georgia, serif', 'cambria math': 'Caladea, "STIX Two Math", Georgia, serif',
  consolas: 'Menlo, "Courier New", monospace', 'courier new': 'Courier, monospace', courier: '"Courier New", monospace',
  'times new roman': 'Tinos, "Liberation Serif", Times, serif', arial: 'Arimo, "Liberation Sans", Helvetica, sans-serif',
  georgia: 'serif', garamond: '"EB Garamond", Georgia, serif', 'book antiqua': 'Palatino, Georgia, serif',
};
export function fontStack(f: string): string {
  const q = `"${f.replace(/["\\;{}<>\n]/g, '')}"`;
  return `${q}, ${FALLBACK[f.toLowerCase()] ?? (/mono|code|console/i.test(f) ? 'monospace' : /serif|roman|times|song|ming|mincho/i.test(f) && !/sans/i.test(f) ? 'serif' : 'sans-serif')}`;
}

const HEX = /^[0-9a-f]{6}$/i;
export const isDark = (hex: string) => {
  const n = parseInt(hex, 16);
  return ((n >> 16) & 255) * 0.299 + ((n >> 8) & 255) * 0.587 + (n & 255) * 0.114 < 90;
};
const mixHex = (hex: string, to: number, f: number) => {
  const n = parseInt(hex, 16);
  return [16, 8, 0].map((s) => Math.round(((n >> s) & 255) * f + to * (1 - f)).toString(16).padStart(2, '0')).join('').toUpperCase();
};

export interface StyleParts {
  styles: string;
  theme: string;
  numbering: string;
  settings: string;
}

export class StyleSheet {
  readonly styles = new Map<string, Style>();
  readonly defaultPara: string = '';
  readonly defaultTable: string = '';
  readonly numbering: Numbering;
  /** Word compatibility mode (15 = Word 2013+). */
  readonly compat: number;
  readonly defaultTab: number;
  private readonly colors: Record<string, string> = { ...DEFAULT_THEME };
  private readonly fonts: Record<string, string> = {};
  private readonly docR: XEl | undefined;
  private readonly docP: XEl | undefined;
  private readonly chains = new Map<string, Style[]>();

  constructor(parts: StyleParts) {
    if (parts.theme) {
      try {
        const t = parseXml(parts.theme);
        for (const c of kids(find(t, 'a:clrScheme'))) {
          const v = kids(c)[0];
          const hex = v?.a.lastClr ?? v?.a.val;
          if (hex && HEX.test(hex)) this.colors[c.n.slice(2)] = hex.toUpperCase();
        }
        const fs = find(t, 'a:fontScheme');
        for (const [k, n] of [['major', 'a:majorFont'], ['minor', 'a:minorFont']]) {
          const f = kid(fs, n);
          this.fonts[k] = kidVal(f, 'a:latin', 'typeface') ?? '';
          this.fonts[k + 'EastAsia'] = kidVal(f, 'a:ea', 'typeface') ?? '';
        }
      } catch {
        /* keep the default theme */
      }
    }
    if (parts.styles) {
      const root = parseXml(parts.styles);
      const dd = kid(root, 'w:docDefaults');
      this.docR = kid(kid(dd, 'w:rPrDefault'), 'w:rPr');
      this.docP = kid(kid(dd, 'w:pPrDefault'), 'w:pPr');
      for (const e of kids(root)) {
        if (e.n !== 'w:style') continue;
        const id = e.a['w:styleId'];
        if (!id) continue;
        const type = e.a['w:type'] ?? 'paragraph';
        this.styles.set(id, {
          id, type, el: e,
          name: kidVal(e, 'w:name') ?? id,
          basedOn: kidVal(e, 'w:basedOn'),
          next: kidVal(e, 'w:next'),
          hidden: isOn(kid(e, 'w:semiHidden')),
          quick: isOn(kid(e, 'w:qFormat')),
        });
        if (isOn2(e.a['w:default'])) {
          if (type === 'paragraph') this.defaultPara = id;
          if (type === 'table') this.defaultTable = id;
        }
      }
    }
    const settings = parts.settings ? parseXml(parts.settings) : undefined;
    this.defaultTab = twips(kidVal(settings, 'w:defaultTabStop')) || 720;
    const mode = kids(kid(settings, 'w:compat')).find((c) => c.a['w:name'] === 'compatibilityMode');
    this.compat = Number(mode?.a['w:val'] ?? 12);
    this.numbering = new Numbering(parts.numbering, (id) => kidVal(kid(kid(this.styles.get(id)?.el, 'w:pPr'), 'w:numPr'), 'w:numId'));
  }

  /** A style and its ancestors, base first. */
  chain(id: string | undefined): Style[] {
    if (!id) return [];
    let c = this.chains.get(id);
    if (!c) {
      c = [];
      const seen = new Set<string>();
      for (let s = this.styles.get(id); s && !seen.has(s.id); s = s.basedOn ? this.styles.get(s.basedOn) : undefined) {
        seen.add(s.id);
        c.unshift(s);
      }
      this.chains.set(id, c);
    }
    return c;
  }
  chainProps(id: string | undefined, name: string, base: Props = {}): Props {
    return this.chain(id).reduce((p, s) => mergeProps(p, kid(s.el, name)), base);
  }

  paraStyleId(ppr: string): string {
    const id = kidVal(frag1(ppr), 'w:pStyle');
    return id && this.styles.has(id) ? id : this.defaultPara;
  }
  private pCache = new Map<string, Props>();
  /** Effective paragraph properties (without numbering or table styles). */
  paraProps(ppr: string): Props {
    let p = this.pCache.get(ppr);
    if (!p) {
      p = mergeProps(this.chainProps(this.paraStyleId(ppr), 'w:pPr', mergeProps({}, this.docP)), frag1(ppr));
      this.pCache.set(ppr, p);
    }
    return p;
  }
  /** Effective character properties of a run in a paragraph. */
  runProps(ppr: string, rpr: string): Props {
    const r = frag1(rpr);
    let p = this.chainProps(this.paraStyleId(ppr), 'w:rPr', mergeProps({}, this.docR));
    p = this.chainProps(kidVal(r, 'w:rStyle'), 'w:rPr', p);
    return mergeProps(p, r);
  }

  /** The list a paragraph belongs to, directly or through its style. */
  listOf(ppr: string): { numId: string; ilvl: number; direct: boolean } | undefined {
    const direct = kid(frag1(ppr), 'w:numPr');
    const num = this.paraProps(ppr)['w:numPr'];
    if (!num) return undefined;
    const styleId = this.paraStyleId(ppr);
    let numId = kidVal(direct, 'w:numId');
    let ilvl = kidVal(direct, 'w:ilvl');
    const isDirect = numId !== undefined;
    if (numId === undefined) {
      for (const s of this.chain(styleId)) {
        const n = kid(kid(s.el, 'w:pPr'), 'w:numPr');
        if (!n) continue;
        numId = kidVal(n, 'w:numId') ?? numId;
        const l = numId ? this.numbering.levelOfStyle(numId, styleId) ?? this.numbering.levelOfStyle(numId, s.id) : undefined;
        if (kidVal(direct, 'w:ilvl') === undefined) ilvl = l !== undefined ? String(l) : kidVal(n, 'w:ilvl') ?? ilvl;
      }
    }
    if (!numId || numId === '0') return undefined;
    return { numId, ilvl: Math.min(8, Math.max(0, Number(ilvl ?? 0) || 0)), direct: isDirect };
  }

  /** Heading level 1–9, or 0. */
  outlineLevel(ppr: string): number {
    const p = this.paraProps(ppr)['w:outlineLvl'];
    if (p) {
      const v = Number(p.a['w:val']);
      return v >= 0 && v < 9 ? v + 1 : 0;
    }
    for (const s of this.chain(this.paraStyleId(ppr))) {
      const m = /^heading ([1-9])$/i.exec(s.name);
      if (m) return Number(m[1]);
    }
    return 0;
  }

  // -------------------------------------------------------------------------
  // Colours and fonts

  themeColor(name: string | undefined, tint?: string, shade?: string): string | undefined {
    if (!name) return undefined;
    const hex = this.colors[THEME_ALIAS[name] ?? name];
    if (!hex) return undefined;
    if (tint) return mixHex(hex, 255, parseInt(tint, 16) / 255);
    if (shade) return mixHex(hex, 0, parseInt(shade, 16) / 255);
    return hex;
  }
  /** Colour of w:color / a border: hex, or undefined for automatic. */
  color(e: XEl | undefined, attr = 'w:val'): string | undefined {
    const v = e?.a[attr];
    if (v && HEX.test(v)) return v.toUpperCase();
    if (attr === 'w:val' || attr === 'w:color') return this.themeColor(e?.a['w:themeColor'], e?.a['w:themeTint'], e?.a['w:themeShade']);
    return undefined;
  }
  /** Background of w:shd: hex, or undefined for none. */
  shade(e: XEl | undefined): string | undefined {
    if (!e) return undefined;
    const pat = e.a['w:val'];
    const fillV = e.a['w:fill'];
    const fill = fillV && HEX.test(fillV) ? fillV.toUpperCase() : this.themeColor(e.a['w:themeFill'], e.a['w:themeFillTint'], e.a['w:themeFillShade']);
    if (!pat || pat === 'clear' || pat === 'nil') return pat === 'nil' ? undefined : fill;
    const fg = this.color(e, 'w:color') ?? '000000';
    if (pat === 'solid') return fg;
    const m = /^pct(\d+)$/.exec(pat);
    if (!m) return fill;
    const f = Number(m[1]) / 100;
    const [a, b] = [parseInt(fg, 16), parseInt(fill ?? 'FFFFFF', 16)];
    return [16, 8, 0].map((s) => Math.round(((a >> s) & 255) * f + ((b >> s) & 255) * (1 - f)).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  font(e: XEl | undefined): string | undefined {
    if (!e) return undefined;
    const theme = e.a['w:asciiTheme'] ?? e.a['w:hAnsiTheme'];
    if (theme) return this.fonts[theme.startsWith('major') ? 'major' : 'minor'] || undefined;
    return e.a['w:ascii'] ?? e.a['w:hAnsi'];
  }
  private eastAsia(e: XEl): string | undefined {
    const t = e.a['w:eastAsiaTheme'];
    if (t) return this.fonts[t.startsWith('major') ? 'majorEastAsia' : 'minorEastAsia'] || undefined;
    return e.a['w:eastAsia'];
  }

  // -------------------------------------------------------------------------
  // CSS

  runCss(p: Props): string {
    const s: string[] = [];
    const f = p['w:rFonts'];
    if (f) {
      const main = this.font(f);
      const ea = this.eastAsia(f);
      const names = [main && !isSymbolFont(main) ? main : undefined, ea].filter((x): x is string => !!x);
      if (names.length) s.push(`font-family:${names.length > 1 ? `"${names[0].replace(/["\\;]/g, '')}", ${fontStack(names[1]).replace(/, [\w-]+$/, '')}, ${fontStack(names[0])}` : fontStack(names[0])}`);
    }
    const on = (n: string) => (p[n] ? isOn(p[n]) : undefined);
    const b = on('w:b');
    if (b !== undefined) s.push(`font-weight:${b ? 'bold' : 'normal'}`);
    const i = on('w:i');
    if (i !== undefined) s.push(`font-style:${i ? 'italic' : 'normal'}`);
    const sz = Number(p['w:sz']?.a['w:val']);
    const va = p['w:vertAlign']?.a['w:val'];
    const raised = va === 'superscript' || va === 'subscript';
    if (sz > 0) s.push(`font-size:${(sz / 2) * (raised ? 0.65 : 1)}pt`);
    else if (raised) s.push('font-size:.65em');
    if (raised) s.push(`vertical-align:${va === 'superscript' ? 'super' : 'sub'};line-height:0`);
    const pos = Number(p['w:position']?.a['w:val']);
    if (pos) s.push(`position:relative;top:${-pos / 2}pt`);
    const strike = on('w:strike') || on('w:dstrike');
    const u = p['w:u']?.a['w:val'];
    const lines: string[] = [];
    if (u && u !== 'none') lines.push('underline');
    if (strike) lines.push('line-through');
    if (lines.length) {
      const st = on('w:dstrike') || /double/i.test(u ?? '') ? 'double' : /wav/i.test(u ?? '') ? 'wavy' : /dash/i.test(u ?? '') ? 'dashed' : /dot/i.test(u ?? '') ? 'dotted' : 'solid';
      s.push(`text-decoration:${lines.join(' ')} ${st}`);
      const uc = this.color(p['w:u'], 'w:color');
      if (uc) s.push(`text-decoration-color:#${uc}`);
    } else if (u === 'none' || strike === false) s.push('text-decoration:none');
    if (p['w:color']) {
      const c = this.color(p['w:color']);
      s.push(`color:${c ? `#${c}` : 'var(--auto,#000)'}`);
    }
    const hl = p['w:highlight']?.a['w:val'];
    const bg = hl && hl !== 'none' ? HIGHLIGHTS[hl] : this.shade(p['w:shd']);
    if (bg) s.push(`background-color:#${bg}${!p['w:color'] && isDark(bg) ? ';color:#fff' : ''}`);
    if (on('w:caps')) s.push('text-transform:uppercase');
    else if (on('w:caps') === false) s.push('text-transform:none');
    if (on('w:smallCaps')) s.push('font-variant-caps:small-caps');
    const sp = twips(p['w:spacing']?.a['w:val']);
    if (sp) s.push(`letter-spacing:${pt(sp)}`);
    if (on('w:vanish')) s.push('display:none');
    if (on('w:outline')) s.push('-webkit-text-stroke:.5px currentColor;-webkit-text-fill-color:transparent');
    if (on('w:shadow')) s.push('text-shadow:1px 1px 2px rgba(0,0,0,.4)');
    const bd = p['w:bdr'];
    if (bd) s.push(`border:${this.borderCss(bd)}`);
    return s.join(';');
  }

  /** Spacing and indents become inherited variables, so table styles can supply defaults (see styles.css). */
  paraCss(p: Props, inherited: Props = p): string {
    const s: string[] = [];
    const sp = p['w:spacing']?.a;
    if (sp) {
      const auto = (v: string | undefined) => v === '1' || v === 'true' || v === 'on';
      const before = auto(sp['w:beforeAutospacing']) ? 280 : twips(sp['w:before']);
      const after = auto(sp['w:afterAutospacing']) ? 280 : twips(sp['w:after']);
      if (before !== undefined) s.push(`--sb:${pt(before)}`);
      if (after !== undefined) s.push(`--sa:${pt(after)}`);
      const line = twips(sp['w:line']);
      if (line) {
        const rule = sp['w:lineRule'] ?? inherited['w:spacing']?.a['w:lineRule'] ?? 'auto';
        if (rule === 'auto') s.push(`--lh:${line === 240 ? 'normal' : Math.round((line / 240) * 1.2 * 1000) / 1000}`);
        else s.push(`--lh:${pt(line)}`);
      }
    }
    const ind = p['w:ind']?.a;
    if (ind) s.push(indentCss(ind));
    const jc = p['w:jc']?.a['w:val'];
    if (jc) {
      const rtl = isOn(inherited['w:bidi']);
      const m: Record<string, string> = { left: rtl ? 'right' : 'left', start: 'start', right: rtl ? 'left' : 'right', end: 'end', center: 'center', both: 'justify', distribute: 'justify' };
      s.push(`text-align:${m[jc] ?? 'left'}`);
    }
    if (p['w:bidi']) s.push(`direction:${isOn(p['w:bidi']) ? 'rtl' : 'ltr'}`);
    const bg = this.shade(p['w:shd']);
    if (bg) s.push(`background-color:#${bg}${isDark(bg) ? ';--auto:#fff;color:#fff' : ''}`);
    for (const b of kids(p['w:pBdr'])) {
      const side = { 'w:top': 'top', 'w:bottom': 'bottom', 'w:left': 'left', 'w:right': 'right' }[b.n];
      if (!side || !visible(b)) continue;
      s.push(`border-${side}:${this.borderCss(b)};--p${side[0]}:${Number(b.a['w:space'] ?? 0)}pt`);
    }
    return s.filter(Boolean).join(';');
  }

  borderCss(b: XEl): string {
    const v = b.a['w:val'] ?? 'single';
    if (v === 'nil' || v === 'none') return 'none';
    const w = Math.max(0.5, Number(b.a['w:sz'] ?? 4) / 8);
    const style = /double|triple|thinThick|thickThin/i.test(v) ? 'double' : /dot/i.test(v) && !/dash/i.test(v) ? 'dotted' : /dash/i.test(v) ? 'dashed' : v === 'inset' || v === 'outset' ? v : 'solid';
    return `${style === 'double' ? Math.max(2.25, w * 3) : w}pt ${style} ${this.color(b, 'w:color') ? `#${this.color(b, 'w:color')}` : 'var(--auto,#000)'}`;
  }

  private ids = new Map<string, number>();
  /** CSS class for a style. */
  cls(id: string): string {
    let n = this.ids.get(id);
    if (n === undefined) this.ids.set(id, (n = this.ids.size));
    return `ws${n}`;
  }
  /** Rules for every paragraph and character style, plus the document defaults. */
  css(): string {
    const dr = mergeProps({}, this.docR);
    const dp = mergeProps({}, this.docP);
    const out = [`.wr{font-family:${fontStack('Times New Roman')};font-size:10pt;${this.runCss(dr)};${this.paraCss(dp)}}`];
    for (const st of this.styles.values()) {
      if (st.type === 'paragraph') {
        const p = this.chainProps(st.id, 'w:pPr');
        out.push(`.wr .${this.cls(st.id)}{${this.runCss(this.chainProps(st.id, 'w:rPr'))};${this.paraCss(p)}}`);
      } else if (st.type === 'character') {
        out.push(`.wr .${this.cls(st.id)}{${this.runCss(this.chainProps(st.id, 'w:rPr'))}}`);
      }
    }
    return out.join('\n');
  }

  look(ppr: string, rpr: string): RunLook {
    const p = this.runProps(ppr, rpr);
    const u = p['w:u']?.a['w:val'];
    const hl = p['w:highlight']?.a['w:val'];
    const va = p['w:vertAlign']?.a['w:val'];
    return {
      b: isOn(p['w:b']), i: isOn(p['w:i']), u: !!u && u !== 'none',
      strike: isOn(p['w:strike']) || isOn(p['w:dstrike']),
      sub: va === 'subscript', sup: va === 'superscript',
      font: this.font(p['w:rFonts']) ?? 'Times New Roman',
      size: Number(p['w:sz']?.a['w:val'] ?? 20) / 2,
      color: this.color(p['w:color']),
      highlight: hl && hl !== 'none' ? HIGHLIGHTS[hl] : undefined,
    };
  }
}

const isOn2 = (v: string | undefined) => v === '1' || v === 'true' || v === 'on';
export const visible = (b: XEl | undefined) => !!b && b.a['w:val'] !== 'nil' && b.a['w:val'] !== 'none';

export function indentCss(ind: Record<string, string>): string {
  const s: string[] = [];
  const left = twips(ind['w:left'] ?? ind['w:start']);
  const right = twips(ind['w:right'] ?? ind['w:end']);
  const hang = twips(ind['w:hanging']);
  const first = twips(ind['w:firstLine']);
  if (left !== undefined) s.push(`--il:${pt(left)}`);
  if (right !== undefined) s.push(`--ir:${pt(right)}`);
  if (hang !== undefined) s.push(`--fi:${pt(-hang)}`);
  else if (first !== undefined) s.push(`--fi:${pt(first)}`);
  return s.join(';');
}
