// Office math (OMML) → MathML, for display only.
import { isEl, kid, kids, kidVal, textOf, type XEl } from '../src/shared/xml';

const NS = 'http://www.w3.org/1998/Math/MathML';
const mk = (n: string, c: Element[] = [], a: Record<string, string> = {}) => {
  const e = document.createElementNS(NS, n);
  for (const k in a) e.setAttribute(k, a[k]);
  e.append(...c);
  return e;
};
const token = (n: string, s: string, a?: Record<string, string>) => {
  const e = mk(n, [], a);
  e.textContent = s;
  return e;
};

export function mathml(root: XEl): Element {
  const block = root.n === 'm:oMathPara';
  const parts = block ? kids(root).filter((k) => k.n === 'm:oMath') : [root];
  return mk('math', parts.map((p) => row(p)), block ? { display: 'block' } : {});
}

const row = (e: XEl | undefined): Element => {
  const c = e ? e.c.filter(isEl).flatMap(conv) : [];
  return c.length === 1 ? c[0] : mk('mrow', c);
};

/** Inside an equation array, & marks alignment points instead of being text. */
let inArray = 0;
function run(e: XEl): Element[] {
  let text = kids(e).filter((k) => k.n === 'm:t' || k.n === 'w:t').map(textOf).join('');
  if (inArray) text = text.replace(/&/g, '');
  const plain = kidVal(kid(e, 'm:rPr'), 'm:sty', 'm:val') === 'p' || !!kid(kid(e, 'm:rPr'), 'm:nor');
  return (text.match(/\d+(?:[.,]\d+)*|\s+|\p{L}|[^\p{L}\d\s]/gu) ?? []).map((t) => {
    if (/^\d/.test(t)) return token('mn', t);
    if (/^\s/.test(t)) return token('mtext', '\u00a0');
    if (/^\p{L}/u.test(t)) return token('mi', t, plain ? { mathvariant: 'normal' } : undefined);
    return token('mo', t);
  });
}

function conv(e: XEl): Element[] {
  const pr = (name: string, prop: string) => kidVal(kid(e, name), prop, 'm:val');
  const k = (n: string) => row(kid(e, n));
  switch (e.n) {
    case 'm:r':
      return run(e);
    case 'm:f': {
      const type = pr('m:fPr', 'm:type');
      if (type === 'lin') return [mk('mrow', [k('m:num'), token('mo', '/'), k('m:den')])];
      return [mk('mfrac', [k('m:num'), k('m:den')], type === 'noBar' ? { linethickness: '0' } : {})];
    }
    case 'm:sSup':
      return [mk('msup', [k('m:e'), k('m:sup')])];
    case 'm:sSub':
      return [mk('msub', [k('m:e'), k('m:sub')])];
    case 'm:sSubSup':
      return [mk('msubsup', [k('m:e'), k('m:sub'), k('m:sup')])];
    case 'm:sPre':
      return [mk('mmultiscripts', [k('m:e'), mk('mprescripts'), k('m:sub'), k('m:sup')])];
    case 'm:rad': {
      const hide = kid(kid(e, 'm:radPr'), 'm:degHide');
      const noDeg = (hide && !/^(0|off|false)$/.test(hide.a['m:val'] ?? '1')) || !kids(kid(e, 'm:deg')).length;
      return [noDeg ? mk('msqrt', [k('m:e')]) : mk('mroot', [k('m:e'), k('m:deg')])];
    }
    case 'm:nary': {
      const chr = pr('m:naryPr', 'm:chr') ?? '∫';
      const loc = pr('m:naryPr', 'm:limLoc') ?? (/[∫∬∭∮]/.test(chr) ? 'subSup' : 'undOvr');
      const has = (n: string) => kids(kid(e, n)).some((x) => x.n !== 'm:ctrlPr');
      const op = token('mo', chr, { largeop: 'true' });
      const [sub, sup] = [has('m:sub'), has('m:sup')];
      const u = loc === 'undOvr';
      const base = sub && sup ? mk(u ? 'munderover' : 'msubsup', [op, k('m:sub'), k('m:sup')])
        : sub ? mk(u ? 'munder' : 'msub', [op, k('m:sub')])
        : sup ? mk(u ? 'mover' : 'msup', [op, k('m:sup')]) : op;
      return [base, k('m:e')];
    }
    case 'm:d': {
      const [b, s, c] = [pr('m:dPr', 'm:begChr') ?? '(', pr('m:dPr', 'm:sepChr') ?? '|', pr('m:dPr', 'm:endChr') ?? ')'];
      const es = kids(e).filter((x) => x.n === 'm:e');
      const inner = es.flatMap((x, i) => (i ? [token('mo', s), row(x)] : [row(x)]));
      return [mk('mrow', [...(b ? [token('mo', b, { stretchy: 'true' })] : []), ...inner, ...(c ? [token('mo', c, { stretchy: 'true' })] : [])])];
    }
    case 'm:m':
      return [mk('mtable', kids(e).filter((x) => x.n === 'm:mr').map((r) => mk('mtr', kids(r).filter((x) => x.n === 'm:e').map((c) => mk('mtd', [row(c)])))))];
    case 'm:eqArr': {
      inArray++;
      const rows = kids(e).filter((x) => x.n === 'm:e').map((c) => mk('mtr', [mk('mtd', [row(c)])]));
      inArray--;
      return [mk('mtable', rows)];
    }
    case 'm:func':
      return [k('m:fName'), token('mo', '\u2061'), k('m:e')];
    case 'm:limLow':
      return [mk('munder', [k('m:e'), k('m:lim')])];
    case 'm:limUpp':
      return [mk('mover', [k('m:e'), k('m:lim')])];
    case 'm:acc':
      return [mk('mover', [k('m:e'), token('mo', pr('m:accPr', 'm:chr') ?? '\u0302')], { accent: 'true' })];
    case 'm:bar': {
      const top = pr('m:barPr', 'm:pos') === 'top';
      return [mk(top ? 'mover' : 'munder', [k('m:e'), token('mo', '\u00af', { stretchy: 'true' })])];
    }
    case 'm:groupChr': {
      const top = pr('m:groupChrPr', 'm:pos') === 'top';
      return [mk(top ? 'mover' : 'munder', [k('m:e'), token('mo', pr('m:groupChrPr', 'm:chr') ?? '\u23df', { stretchy: 'true' })])];
    }
    case 'm:box':
    case 'm:borderBox':
    case 'm:phant':
    case 'm:oMath':
      return [row(e.n === 'm:oMath' ? e : kid(e, 'm:e'))];
    default:
      return /Pr$/.test(e.n) ? [] : e.c.filter(isEl).flatMap(conv);
  }
}
