// Toolbar building blocks: buttons, popups, menus, colour palettes.

export const h = <K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string, text?: string) => {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined) e.textContent = text;
  return e;
};

const svg = (d: string, extra = '') => `<svg viewBox="0 0 16 16" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round">${d ? `<path d="${d}"/>` : ''}${extra}</svg>`;
export const ICONS = {
  save: svg('M3 2.5h8L13.5 5v8a.5.5 0 0 1-.5.5H3a.5.5 0 0 1-.5-.5V3a.5.5 0 0 1 .5-.5zM5 2.5v3.5h5V2.5M4.5 13.5V9h7v4.5'),
  left: svg('M2 3.5h12M2 6.5h8M2 9.5h12M2 12.5h8'),
  center: svg('M2 3.5h12M4 6.5h8M2 9.5h12M4 12.5h8'),
  right: svg('M2 3.5h12M6 6.5h8M2 9.5h12M6 12.5h8'),
  both: svg('M2 3.5h12M2 6.5h12M2 9.5h12M2 12.5h12'),
  bullet: svg('M6 4h8M6 8h8M6 12h8', '<g fill="currentColor" stroke="none"><circle cx="2.8" cy="4" r="1.1"/><circle cx="2.8" cy="8" r="1.1"/><circle cx="2.8" cy="12" r="1.1"/></g>'),
  number: svg('M7 4h7M7 8h7M7 12h7M2.2 3.2 3.3 2.5v3M2.2 7.2c.3-.7 1.8-.7 1.7.2 0 .6-1.7 1.4-1.7 1.9h1.8M2.2 11.3c.5-.6 1.7-.3 1.6.4 0 .5-.6.6-.9.6.4 0 1 .2 1 .8 0 .8-1.3.9-1.8.3'),
  outdent: svg('M2 3h12M7.5 6.3H14M7.5 9.7H14M2 13h12M4.8 6 2.5 8l2.3 2'),
  indent: svg('M2 3h12M7.5 6.3H14M7.5 9.7H14M2 13h12M2.5 6l2.3 2-2.3 2'),
  link: svg('M6.8 9.2a2.6 2.6 0 0 0 3.7 0l2.3-2.3a2.6 2.6 0 0 0-3.7-3.7L8 4.3M9.2 6.8a2.6 2.6 0 0 0-3.7 0L3.2 9.1a2.6 2.6 0 0 0 3.7 3.7L8 11.7'),
  table: svg('M2.5 3h11v10h-11zM2.5 6.3h11M2.5 9.7h11M6.2 3v10M9.8 3v10'),
  image: svg('M2.5 3h11v10h-11zM2.8 11.5 6 8l2.3 2.4L10 8.8l3.3 3', '<circle cx="10.3" cy="5.8" r="1"/>'),
  highlight: svg('M9.8 2.6 13.4 6.2 7.4 12.2H4.8L3.6 11V8.8zM8 4.4l3.6 3.6'),
  clear: svg('M4 3h8M8 3 6.8 9M10.5 10.5l3 3M13.5 10.5l-3 3M4.5 13h3.5'),
  outline: svg('M2.5 3.5h7M4.5 6.5h7M4.5 9.5h7M2.5 12.5h7'),
  comment: svg('M2.5 3h11v7.5H8L5 13v-2.5H2.5z'),
  find: svg('M10.2 10.2 13.5 13.5', '<circle cx="6.8" cy="6.8" r="4"/>'),
  page: svg('M4 2h5.5L12.5 5v9H4zM9.5 2v3h3'),
  spacing: svg('M7 3.5h7M7 8h7M7 12.5h7M3.5 3v10M1.8 4.8 3.5 3l1.7 1.8M1.8 11.2 3.5 13l1.7-1.8'),
};

export function button(content: string, title: string, onClick: (e: MouseEvent) => void, cls = ''): HTMLButtonElement {
  const b = h('button', `tool ${cls}`.trim());
  if (content.startsWith('<')) b.innerHTML = content;
  else b.textContent = content;
  b.title = title;
  b.setAttribute('aria-label', title);
  b.addEventListener('mousedown', (e) => e.preventDefault()); // keep the text selection
  b.addEventListener('click', onClick);
  return b;
}

let popup: HTMLElement | null = null;
let popupClosed: (() => void) | undefined;
export function closePopup() {
  const cb = popupClosed;
  popup?.remove();
  popup = null;
  popupClosed = undefined;
  cb?.();
}
export function openPopup(e: HTMLElement, x: number, y: number, onClose?: () => void) {
  closePopup();
  popup = e;
  popupClosed = onClose;
  document.body.append(e);
  const r = e.getBoundingClientRect();
  e.style.left = `${Math.max(4, Math.min(x, innerWidth - r.width - 4))}px`;
  e.style.top = `${Math.max(4, y + r.height > innerHeight - 4 ? Math.max(4, innerHeight - r.height - 4) : y)}px`;
}
export const popupOpen = () => !!popup;
window.addEventListener('mousedown', (e) => {
  if (popup && !popup.contains(e.target as Node)) closePopup();
}, true);
window.addEventListener('blur', () => closePopup());
window.addEventListener('keydown', (e) => {
  if (popup && e.key === 'Escape') {
    e.stopPropagation();
    e.preventDefault();
    closePopup();
  }
}, true);

export interface MenuItem {
  label: string;
  action: () => void;
  disabled?: boolean;
  checked?: boolean;
}
export function menu(items: (MenuItem | '-')[], x: number, y: number) {
  const m = h('div', 'menu');
  m.setAttribute('role', 'menu');
  for (const i of items) {
    if (i === '-') {
      m.append(h('div', 'sep'));
      continue;
    }
    const b = h('button', `item${i.checked ? ' checked' : ''}`, i.label);
    b.setAttribute('role', 'menuitem');
    b.disabled = !!i.disabled;
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', () => {
      closePopup();
      i.action();
    });
    m.append(b);
  }
  openPopup(m, x, y);
}
export const below = (e: HTMLElement): [number, number] => {
  const r = e.getBoundingClientRect();
  return [r.left, r.bottom + 2];
};

const PALETTE = [
  ['C00000', 'FF0000', 'FFC000', 'FFFF00', '92D050', '00B050', '00B0F0', '0070C0', '002060', '7030A0'],
  ['FFC7CE', 'FCE4D6', 'FFF2CC', 'FFEB9C', 'E2EFDA', 'C6EFCE', 'DDEBF7', 'D9E1F2', 'EDEDED', 'D9D9D9'],
  ['FFFFFF', 'BFBFBF', '808080', '595959', '262626', '000000', '833C0C', '806000', '375623', '1F3864'],
];
const HIGHLIGHTER = [
  ['FFFF00', '00FF00', '00FFFF', 'FF00FF', '0000FF', 'FF0000', '000080', '008080'],
  ['008000', '800080', '800000', '808000', '808080', 'C0C0C0', '000000', 'FFFFFF'],
];

// One persistent native picker: opening it blurs the window, which closes popups.
const picker = h('input', 'hidden-picker');
picker.type = 'color';
picker.tabIndex = -1;
document.body.append(picker);
let onPick: ((hex: string) => void) | null = null;
picker.addEventListener('change', () => {
  onPick?.(picker.value.slice(1).toUpperCase());
  onPick = null;
});

export function palette(at: [number, number], clearLabel: string, pick: (hex: string | null) => void, highlighter = false) {
  const pop = h('div', 'palette');
  pop.addEventListener('mousedown', (e) => e.preventDefault());
  const choose = (v: string | null) => {
    closePopup();
    pick(v);
  };
  const clear = h('button', 'palette-clear', clearLabel);
  clear.addEventListener('click', () => choose(null));
  pop.append(clear);
  for (const row of highlighter ? HIGHLIGHTER : PALETTE) {
    const line = h('div', 'palette-row');
    for (const hex of row) {
      const b = h('button', 'palette-swatch');
      b.style.background = `#${hex}`;
      b.title = `#${hex}`;
      b.addEventListener('click', () => choose(hex));
      line.append(b);
    }
    pop.append(line);
  }
  if (!highlighter) {
    const more = h('button', 'palette-more', 'More colours…');
    more.addEventListener('click', () => {
      closePopup();
      onPick = pick;
      picker.click();
    });
    pop.append(more);
  }
  openPopup(pop, ...at);
}

/** A button that applies the last colour, with an arrow for the palette. */
export function colorButton(icon: string, title: string, clearLabel: string, initial: string, apply: (hex: string | null) => void, highlighter = false) {
  let last = initial;
  const wrap = h('div', 'split');
  const swatch = h('span', 'swatch');
  const set = (hex: string) => {
    last = hex;
    swatch.style.background = `#${hex}`;
  };
  set(initial);
  const main = button(icon, title, () => apply(last), 'color');
  main.append(swatch);
  const arrow = button('▾', `${title} options`, () => palette(below(wrap), clearLabel, (hex) => {
    if (hex) set(hex);
    apply(hex);
  }, highlighter), 'arrow');
  wrap.append(main, arrow);
  return { el: wrap, buttons: [main, arrow] };
}

/** Rows × columns picker for a new table. */
export function gridPicker(at: [number, number], pick: (rows: number, cols: number) => void) {
  const pop = h('div', 'palette grid-picker');
  pop.addEventListener('mousedown', (e) => e.preventDefault());
  const label = h('div', 'grid-label', 'Insert table');
  const grid = h('div', 'grid-cells');
  const cells: HTMLElement[] = [];
  for (let r = 1; r <= 8; r++) {
    for (let c = 1; c <= 10; c++) {
      const b = h('button', 'grid-cell');
      b.setAttribute('aria-label', `${r} by ${c} table`);
      b.addEventListener('mouseenter', () => {
        label.textContent = `${r} × ${c} table`;
        cells.forEach((x, i) => x.classList.toggle('on', i % 10 < c && Math.floor(i / 10) < r));
      });
      b.addEventListener('click', () => {
        closePopup();
        pick(r, c);
      });
      cells.push(b);
      grid.append(b);
    }
  }
  pop.append(label, grid);
  openPopup(pop, ...at);
}
