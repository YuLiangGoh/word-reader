// Symbol-font characters (private use area) → Unicode look-alikes, for bullets and w:sym.
const SYMBOL: Record<number, string> = {
  0xb7: '•', 0xa7: '▪', 0xd8: '➢', 0xfc: '✓', 0x6f: '○', 0xae: '→', 0xb0: '°', 0xb1: '±', 0xb3: '≥', 0xa3: '≤',
  0xb4: '×', 0xb8: '÷', 0xb9: '≠', 0xa5: '∞', 0xd6: '√', 0xe5: '∑', 0xf2: '∫', 0xac: '←', 0xad: '↑', 0xaf: '↓',
  0xde: '⇒', 0xdb: '⇔', 0x61: 'α', 0x62: 'β', 0x67: 'γ', 0x64: 'δ', 0x65: 'ε', 0x70: 'π', 0x6d: 'μ', 0x73: 'σ',
  0x77: 'ω', 0x57: 'Ω', 0x44: 'Δ', 0x53: 'Σ', 0x71: 'θ', 0x6c: 'λ', 0x66: 'φ', 0x2d: '−', 0xd2: '®', 0xd3: '©', 0xd4: '™',
};
const WINGDINGS: Record<number, string> = {
  0xa7: '▪', 0xa8: '◻', 0x6e: '■', 0x6f: '□', 0x71: '❑', 0x72: '❒', 0x75: '◆', 0x76: '❖', 0x77: '⬥', 0x6c: '●',
  0xd8: '➢', 0xe0: '→', 0xdf: '←', 0xe1: '↑', 0xe2: '↓', 0xe8: '➔', 0xf0: '⇨', 0xfc: '✔', 0xfb: '✘', 0xfd: '☒', 0xfe: '☑',
  0x4a: '☺', 0x4b: '😐', 0x4c: '☹', 0x28: '☎', 0x2a: '✉', 0x21: '✏', 0x46: '☞', 0x45: '☜', 0xab: '★', 0xb6: '☆',
  0x9f: '•', 0x9e: '·', 0xa1: '○', 0xa4: '◉', 0x6d: '❍', 0x73: '⬧', 0xb7: '🕐',
};
const WINGDINGS2: Record<number, string> = { 0x50: '✓', 0x4f: '✗', 0x52: '☑', 0x54: '☒', 0xa3: '□', 0x97: '●', 0x98: '•', 0xa2: '■' };

/** Maps text in a symbol font to normal characters; other fonts pass through. */
export function symbolText(text: string, font: string | undefined): string {
  const f = (font ?? '').toLowerCase();
  const table = f === 'wingdings 2' ? WINGDINGS2 : f.startsWith('wingdings') ? WINGDINGS : f === 'symbol' ? SYMBOL : undefined;
  return [...text]
    .map((ch) => {
      const cp = ch.codePointAt(0)!;
      const pua = cp >= 0xf000 && cp <= 0xf0ff;
      if (!table && !pua) return ch;
      return (table ?? SYMBOL)[cp & 0xff] ?? (pua ? '•' : ch);
    })
    .join('');
}
export const isSymbolFont = (font: string | undefined) => /^(symbol|wingdings( \d)?|webdings)$/i.test(font ?? '');
