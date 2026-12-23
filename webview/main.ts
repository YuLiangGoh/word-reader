import { baseKeymap } from 'prosemirror-commands';
import { dropCursor } from 'prosemirror-dropcursor';
import { gapCursor } from 'prosemirror-gapcursor';
import { closeHistory, history, isHistoryTransaction, redo, undo, undoDepth } from 'prosemirror-history';
import { InputRule, inputRules } from 'prosemirror-inputrules';
import { keydownHandler, keymap } from 'prosemirror-keymap';
import type { Node as PMNode } from 'prosemirror-model';
import { EditorState, NodeSelection, Plugin, TextSelection, type Command, type Transaction } from 'prosemirror-state';
import { columnResizing, deleteColumn, deleteRow, isInTable, mergeCells, splitCell, tableEditing } from 'prosemirror-tables';
import { EditorView } from 'prosemirror-view';
import type { DocPayload, Part, ToHost, ToWebview } from '../src/shared/messages';
import { twips } from '../src/shared/props';
import { M, N, runMark, schema } from '../src/shared/schema';
import { StyleSheet } from '../src/shared/styles';
import { findAll, frag1, kid, kids, parseXml, toXml, type XEl } from '../src/shared/xml';
import { ClipboardSerializer, insertImage, insertImageFile, transformPasted, transformPastedHTML } from './clipboard';
import * as C from './commands';
import { ctx, setStyles } from './context';
import { FindBar, findPlugin } from './find';
import { commentsPlugin, layoutPlugin, type Heading } from './layout';
import { DocTableView, nodeViews, staticView } from './nodeviews';
import { queueTabs } from './tabs';
import { below, button, closePopup, colorButton, gridPicker, h, ICONS, menu, openPopup, palette, type MenuItem } from './ui';

interface Saved { zoom?: number; outline?: boolean; comments?: boolean; scroll?: number }
declare function acquireVsCodeApi(): { postMessage(m: ToHost): void; getState(): Saved | undefined; setState(s: Saved): void };
const vscode = acquireVsCodeApi();
const post = (m: ToHost) => vscode.postMessage(m);
const saved: Saved = vscode.getState() ?? {};
const persist = (s: Saved) => vscode.setState(Object.assign(saved, s));

const mac = /Mac/.test(navigator.platform);
const keys = (s: string) => (mac ? s.replace('Mod+Shift+', '⇧⌘').replace('Mod+', '⌘') : s.replace('Mod', 'Ctrl'));

// ---------------------------------------------------------------------------
// State and layout

let view: EditorView | undefined;
let epoch = 0;
let version = 0;
let readOnly = false;
let dirty = false;
let payload: DocPayload | undefined;
let statics: EditorView[] = [];
let heads: Heading[] = [];

const app = document.getElementById('app')!;
const banner = h('div', 'banner');
const toolbar = h('div', 'toolbar');
toolbar.setAttribute('role', 'toolbar');
const main = h('div', 'main');
const outline = h('nav', 'side outline');
const comments = h('aside', 'side comments');
const scroller = h('div', 'scroller');
const page = h('div', 'page wr');
const header = h('div', 'part header');
const body = h('div', 'body');
const notes = h('div', 'notes');
const footer = h('div', 'part footer');
const status = h('div', 'statusbar');
const styleTag = document.head.appendChild(h('style'));
page.append(header, body, notes, footer);
scroller.append(page);
main.append(outline, scroller, comments);
app.append(banner, toolbar, main, status);
outline.hidden = true;
comments.hidden = true;

const find = new FindBar(() => view, (pos) => reveal(pos));
main.append(find.el);

/** Scrolls a position into the middle third of the view. */
function reveal(pos: number) {
  if (!view) return;
  const c = view.coordsAtPos(Math.min(pos, view.state.doc.content.size));
  const box = scroller.getBoundingClientRect();
  if (c.top < box.top + 40 || c.bottom > box.bottom - 40) scroller.scrollTop += c.top - box.top - box.height / 3;
}

// ---------------------------------------------------------------------------
// Editor

const run = (cmd: Command) => {
  if (!view || readOnly) return;
  cmd(view.state, view.dispatch, view);
  view.focus();
};

/** Undo goes through VS Code, which owns the undo stack and the unsaved marker. */
const hostUndo = (type: 'undo' | 'redo'): Command => () => {
  post({ type });
  return true;
};

const shortcuts: Record<string, Command> = {
  'Mod-z': hostUndo('undo'),
  'Mod-y': hostUndo('redo'),
  'Shift-Mod-z': hostUndo('redo'),
  'Mod-b': C.toggleRun('b'),
  'Mod-i': C.toggleRun('i'),
  'Mod-u': C.toggleUnderline,
  'Mod-Shift-x': C.toggleRun('strike'),
  'Mod-Shift-=': C.toggleVert('superscript'),
  'Mod-=': C.toggleVert('subscript'),
  'Mod-\\': C.clearFormatting,
  'Mod-k': () => (linkDialog(), true),
  'Mod-Shift-l': C.setAlign('left'),
  'Mod-Shift-e': C.setAlign('center'),
  'Mod-Shift-r': C.setAlign('right'),
  'Mod-Shift-j': C.setAlign('both'),
  'Mod-Shift-8': C.toggleList('bullet'),
  'Mod-Shift-7': C.toggleList('number'),
  'Mod-Alt-0': C.setParaStyle(''),
  ...Object.fromEntries([1, 2, 3, 4, 5, 6].map((n) => [`Mod-Alt-${n}`, ((s, d, v) => {
    const id = styleByName(`heading ${n}`);
    return id ? C.setParaStyle(id)(s, d, v) : false;
  }) as Command])),
  Tab: (s, d, v) => (isInTable(s) ? C.nextCell(1)(s, d) || C.addRow(true, true)(s, d, v) : C.tabKey(s, d, v)),
  'Shift-Tab': (s, d, v) => (isInTable(s) ? C.nextCell(-1)(s, d) || true : C.shiftTabKey(s, d, v) || true),
  Enter: C.enterKey,
  'Shift-Enter': C.lineBreak(''),
  'Mod-Enter': C.lineBreak('page'),
  Backspace: C.backspaceKey,
  'Shift-Backspace': C.backspaceKey,
  Delete: C.deleteKey,
};

const styleByName = (name: string) => [...ctx.styles.styles.values()].find((s) => s.type === 'paragraph' && s.name.toLowerCase() === name)?.id;

/** "* " and "1. " at the start of a paragraph begin a list, as in Word. */
const listRule = (re: RegExp, kind: 'bullet' | 'number') =>
  new InputRule(re, (state, _m, start, end) => {
    const { $from } = state.selection;
    if ($from.parent.type !== N.paragraph || ctx.styles.listOf($from.parent.attrs.ppr)) return null;
    const base = state.apply(state.tr.delete(start, end));
    let out: Transaction | null = null;
    C.toggleList(kind)(base, (t) => {
      const tr = state.tr.delete(start, end);
      for (const s of t.steps) tr.step(s);
      out = tr;
    });
    return out;
  });

/** Typing in an empty paragraph uses the formatting of its paragraph mark. */
const emptyParaMarks = new Plugin({
  appendTransaction(trs, _old, state) {
    if (state.storedMarks || !trs.some((t) => t.selectionSet || t.docChanged)) return null;
    const { $from, empty } = state.selection;
    if (!empty || $from.parent.type !== N.paragraph || $from.parent.childCount) return null;
    const rpr = C.paraMarkRpr($from.parent.attrs.ppr);
    return rpr ? state.tr.setStoredMarks(runMark(rpr)).setMeta('addToHistory', false) : null;
  },
});

const relayoutTabs = new Plugin({
  view: () => ({
    update(v, prev) {
      if (v.state.doc === prev.doc) return;
      const a = prev.doc.content.findDiffStart(v.state.doc.content);
      const b = prev.doc.content.findDiffEnd(v.state.doc.content);
      if (a === null || !b) return;
      v.state.doc.nodesBetween(a, Math.min(v.state.doc.content.size, Math.max(a, b.b)), (n, pos) => {
        if (n.type !== N.paragraph) return true;
        let has = false;
        n.forEach((c) => (has ||= c.type === N.tab));
        const dom = has ? v.nodeDOM(pos) : null;
        if (dom instanceof HTMLElement) queueTabs(dom, true);
        return false;
      });
    },
  }),
});

function plugins() {
  return [
    inputRules({ rules: [listRule(/^\s*[-*•]\s$/, 'bullet'), listRule(/^\s*1[.)]\s$/, 'number')] }),
    keymap(shortcuts),
    keymap(baseKeymap),
    history({ depth: 100000, newGroupDelay: 600 }),
    ...(readOnly ? [] : [columnResizing({ View: DocTableView as never, cellMinWidth: 20, handleWidth: 4 }), dropCursor({ color: 'var(--accent)', width: 2 }), gapCursor()]),
    tableEditing({ allowTableNodeSelection: false }),
    layoutPlugin({ onHeadings: (x) => ((heads = x), renderOutline()) }),
    commentsPlugin(),
    findPlugin(),
    emptyParaMarks,
    relayoutTabs,
  ];
}

function dispatch(this: EditorView, tr: Transaction) {
  const old = this.state;
  const { state, transactions } = old.applyTransaction(tr);
  this.updateState(state);
  const steps = transactions.flatMap((t) => t.steps.map((s) => s.toJSON()));
  if (steps.length) {
    const group = undoDepth(state) > undoDepth(old) && !transactions.some(isHistoryTransaction);
    post({ type: 'steps', epoch, version, steps, group });
    version += steps.length;
    scheduleCount();
  }
  if (steps.length || !old.selection.eq(state.selection) || old.storedMarks !== state.storedMarks) scheduleToolbar();
  if (steps.length) find.update();
}

function createEditor(p: DocPayload) {
  view?.destroy();
  body.replaceChildren();
  view = new EditorView(body, {
    state: EditorState.create({ doc: schema.nodeFromJSON(p.doc), plugins: plugins() }),
    dispatchTransaction: dispatch,
    editable: () => !readOnly,
    nodeViews: nodeViews(),
    clipboardSerializer: ClipboardSerializer.make(),
    clipboardTextSerializer: (slice) => slice.content.textBetween(0, slice.content.size, '\n', (n) => n.type.spec.leafText?.(n) ?? ''),
    transformPastedHTML,
    transformPasted,
    scrollMargin: 48,
    scrollThreshold: 24,
    attributes: { role: 'textbox', 'aria-multiline': 'true', 'aria-label': 'Document' },
    handlePaste(v, e) {
      const files = [...(e.clipboardData?.files ?? [])].filter((f) => f.type.startsWith('image/'));
      // Office puts a picture of the text next to the HTML: prefer the text.
      if (!files.length || e.clipboardData!.getData('text/html').replace(/<!--.*?-->/gs, '').match(/<(p|table|td|span|li)\b/i)) return false;
      void addPictures(v, files);
      return true;
    },
    handleDrop(v, e) {
      const files = [...(e.dataTransfer?.files ?? [])].filter((f) => f.type.startsWith('image/'));
      if (!files.length) return false;
      void addPictures(v, files, v.posAtCoords({ left: e.clientX, top: e.clientY })?.pos);
      return true;
    },
    handleClickOn(v, _pos, node, _nodePos, e) {
      if (node.type === N.atom && node.attrs.kind === 'note') {
        const id = (e.target as HTMLElement).closest<HTMLElement>('[data-note]')?.dataset.note;
        document.getElementById(`note-${id}`)?.scrollIntoView({ block: 'center', behavior: 'smooth' });
        return true;
      }
      return false;
    },
    handleClick(v, pos, e) {
      const a = (e.target as HTMLElement).closest<HTMLElement>('a.link');
      if (a && (readOnly || e.metaKey || e.ctrlKey)) {
        openHref(a.dataset.href ?? '');
        return true;
      }
      return !readOnly && toggleCheckbox(v, pos);
    },
  });
  if (saved.scroll) requestAnimationFrame(() => (scroller.scrollTop = saved.scroll!));
}

async function addPictures(v: EditorView, files: File[], pos?: number) {
  for (const f of files) {
    if (!/^image\/(png|jpeg|gif|bmp)$/.test(f.type)) post({ type: 'info', message: 'Only PNG, JPEG, GIF and BMP pictures can be inserted.' });
    else await insertImageFile(v, f, pos).catch(() => post({ type: 'info', message: `${f.name} could not be read as a picture.` }));
  }
}

/** Clicking a check box content control ticks it. */
function toggleCheckbox(v: EditorView, pos: number): boolean {
  const $p = v.state.doc.resolve(pos);
  for (const n of [$p.nodeAfter, $p.nodeBefore]) {
    const m = n?.marks.find((x) => x.type === M.wrap && x.attrs.kind === 'sdt' && x.attrs.xml.includes('w14:checkbox'));
    if (!m) continue;
    const sdt = frag1(m.attrs.xml)!;
    const box = findAll(sdt, 'w14:checkbox')[0];
    const on = /^(1|true|on)$/.test(kid(box, 'w14:checked')?.a['w14:val'] ?? '0');
    const st = kid(box, on ? 'w14:uncheckedState' : 'w14:checkedState');
    const glyph = String.fromCodePoint(parseInt(st?.a['w14:val'] ?? (on ? '2610' : '2612'), 16) || 0x2610);
    const edit = (e: XEl): XEl => (e.n === 'w14:checked' ? { ...e, a: { ...e.a, 'w14:val': on ? '0' : '1' } } : { ...e, c: e.c.map((c) => (typeof c === 'string' ? c : edit(c))) });
    let from = -1;
    let to = -1;
    $p.parent.forEach((c, off) => {
      if (!c.marks.some((x) => x.eq(m))) return;
      if (from < 0) from = $p.start() + off;
      to = $p.start() + off + c.nodeSize;
    });
    const marks = v.state.doc.nodeAt(from)!.marks.map((x) => (x.eq(m) ? M.wrap.create({ ...m.attrs, xml: toXml(edit(sdt)) }) : x));
    v.dispatch(v.state.tr.replaceWith(from, to, schema.text(glyph, marks)));
    return true;
  }
  return false;
}

function openHref(href: string) {
  if (!href.startsWith('#')) return post({ type: 'openLink', href });
  const name = href.slice(1);
  let target = -1;
  const has = (xml: string) => [...xml.matchAll(/<w:bookmarkStart\b[^>]*?w:name="([^"]*)"/g)].some((m) => m[1] === name);
  view!.state.doc.descendants((n, pos) => {
    if (target < 0 && ((n.attrs.before && has(n.attrs.before)) || (n.attrs.lead && has(n.attrs.lead)) || (n.attrs.kind === 'marker' && has(n.attrs.xml)))) target = pos;
    return target < 0;
  });
  if (target >= 0) goTo(target + 1);
}
function goTo(pos: number) {
  if (!view) return;
  const sel = TextSelection.near(view.state.doc.resolve(Math.min(pos, view.state.doc.content.size)));
  view.dispatch(view.state.tr.setSelection(sel));
  const c = view.coordsAtPos(sel.from);
  scroller.scrollTo({ top: scroller.scrollTop + c.top - scroller.getBoundingClientRect().top - 60, behavior: 'smooth' });
  view.focus();
}

// The editor's shortcuts must not also trigger VS Code's (Cmd+B toggles its side bar).
document.addEventListener('keydown', (e) => {
  if (e.defaultPrevented) e.stopPropagation();
});
const globalKeys = keydownHandler({
  'Mod-f': () => (find.open(), true),
  ...(mac ? {} : { 'Ctrl-h': () => (find.open(true), true) }), // Cmd+H hides the app
  'Mod-Alt-f': () => (find.open(true), true),
  'Mod-g': () => (find.go(1), true),
  'Shift-Mod-g': () => (find.go(-1), true),
  'Mod-z': hostUndo('undo'),
  'Shift-Mod-z': hostUndo('redo'),
});
document.addEventListener('keydown', (e) => {
  if (e.defaultPrevented || !view || e.target instanceof HTMLInputElement) return;
  if (globalKeys(view, e)) {
    e.preventDefault();
    e.stopPropagation();
  }
}, true);

// ---------------------------------------------------------------------------
// Page: geometry, header, footer, notes

function setupPage(p: DocPayload) {
  const doc = p.doc as { attrs?: { sect?: string } };
  let sect = frag1(doc.attrs?.sect ?? '');
  // A first section of its own (say, a cover) doesn't set the page for the rest.
  if (!kid(sect, 'w:pgSz')) sect = undefined;
  const sz = kid(sect, 'w:pgSz')?.a ?? {};
  const mar = kid(sect, 'w:pgMar')?.a ?? {};
  const px = (v: string | undefined, d: number) => Math.abs(twips(v) ?? d) / 15;
  const g = (ctx.page = {
    w: px(sz['w:w'], 12240), h: px(sz['w:h'], 15840),
    top: px(mar['w:top'], 1440), right: px(mar['w:right'], 1440), bottom: px(mar['w:bottom'], 1440), left: px(mar['w:left'], 1440) + px(mar['w:gutter'], 0),
  });
  const s = page.style;
  s.width = `${g.w}px`;
  s.minHeight = `${g.h}px`;
  s.setProperty('--mt', `${g.top}px`);
  s.setProperty('--mr', `${g.right}px`);
  s.setProperty('--mb', `${g.bottom}px`);
  s.setProperty('--ml', `${g.left}px`);
  s.setProperty('--hd', `${px(mar['w:header'], 720)}px`);
  s.setProperty('--fd', `${px(mar['w:footer'], 720)}px`);
}

function renderParts(p: DocPayload) {
  statics.forEach((v) => v.destroy());
  statics = [];
  const show = (host: HTMLElement, part: Part | undefined) => {
    host.replaceChildren();
    host.classList.add('empty');
    if (!part) return;
    try {
      const v = staticView(host, parseXml(part.xml), part.rels);
      host.classList.toggle('empty', !v.state.doc.textContent.trim() && !host.querySelector('.pic, .shape, .table-wrap'));
      statics.push(v);
    } catch (e) {
      console.error('[Word Reader] header or footer', e);
    }
  };
  show(header, p.header);
  show(footer, p.footer);
  header.title = footer.title = 'Headers and footers can be changed in Word';

  notes.replaceChildren();
  const add = (kind: 'foot' | 'end', part: Part | undefined) => {
    if (!part || !p.notes[kind].length) return;
    const root = parseXml(part.xml);
    const box = h('div', 'note-list');
    p.notes[kind].forEach((id, i) => {
      const e = kids(root).find((k) => k.a['w:id'] === id);
      if (!e) return;
      const row = h('div', 'note-row');
      row.id = `note-${kind}-${kind === 'foot' ? i + 1 : roman(i + 1)}`;
      const num = h('button', 'note-num', kind === 'foot' ? String(i + 1) : roman(i + 1));
      num.title = 'Back to the text';
      num.addEventListener('click', () => view?.dom.querySelector(`[data-note="${row.id.slice(5)}"]`)?.scrollIntoView({ block: 'center', behavior: 'smooth' }));
      const host = h('div', 'note-text');
      row.append(num, host);
      statics.push(staticView(host, e, part.rels));
      box.append(row);
    });
    if (box.childElementCount) notes.append(box);
  };
  add('foot', p.footnotes);
  add('end', p.endnotes);
  notes.hidden = !notes.childElementCount;
}
const roman = (n: number) => {
  let s = '';
  for (const [v, r] of [[50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']] as [number, string][]) while (n >= v) (s += r), (n -= v);
  return s;
};

// ---------------------------------------------------------------------------
// Toolbar

const FONTS = ['Aptos', 'Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Helvetica', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 72];
const group = (...e: HTMLElement[]) => {
  const g = h('div', 'group');
  g.append(...e);
  return g;
};
const select = (title: string, cls: string, pick: (v: string) => void) => {
  const s = h('select', cls);
  s.title = title;
  s.setAttribute('aria-label', title);
  s.addEventListener('change', () => pick(s.value));
  return s;
};
const options = (s: HTMLSelectElement, items: [string, string][], value: string) => {
  const sig = JSON.stringify(items);
  if (s.dataset.sig !== sig) {
    s.dataset.sig = sig;
    s.replaceChildren(...items.map(([v, t]) => new Option(t, v)));
  }
  s.value = value;
};

const saveBtn = button(`${ICONS.save}<span>Save</span>`, `Save (${keys('Mod+S')})`, () => post({ type: 'save' }), 'save-btn');
const styleSel = select('Paragraph style', 'style-select', (v) => run(C.setParaStyle(v)));
const fontSel = select('Font', 'font-select', (v) => run(C.setFont(v)));
const sizeSel = select('Font size', 'size-select', (v) => run(C.setSize(Number(v))));
const B = button('B', `Bold (${keys('Mod+B')})`, () => run(C.toggleRun('b')), 'bold');
const I = button('I', `Italic (${keys('Mod+I')})`, () => run(C.toggleRun('i')), 'italic');
const U = button('U', `Underline (${keys('Mod+U')})`, () => run(C.toggleUnderline), 'under');
const S = button('S', `Strikethrough (${keys('Mod+Shift+X')})`, () => run(C.toggleRun('strike')), 'strike');
const more = button('⋯', 'More formatting', () => {
  const l = view && C.currentLook(view.state);
  menu([
    { label: 'Superscript', checked: l?.sup, action: () => run(C.toggleVert('superscript')) },
    { label: 'Subscript', checked: l?.sub, action: () => run(C.toggleVert('subscript')) },
    '-',
    { label: 'Clear Formatting', action: () => run(C.clearFormatting) },
  ], ...below(more));
});
const color = colorButton('<b class="a">A</b>', 'Text colour', 'Automatic', 'FF0000', (c) => run(C.setColor(c)));
const highlight = colorButton(ICONS.highlight, 'Highlight', 'No highlight', 'FFFF00', (c) => run(C.setHighlight(c)), true);
const aligns = (['left', 'center', 'right', 'both'] as const).map((a) => button(ICONS[a], { left: 'Align left', center: 'Centre', right: 'Align right', both: 'Justify' }[a], () => run(C.setAlign(a))));
const bullets = button(ICONS.bullet, 'Bulleted list', () => run(C.toggleList('bullet')));
const numbers = button(ICONS.number, 'Numbered list', () => run(C.toggleList('number')));
const outdentBtn = button(ICONS.outdent, 'Decrease indent', () => run(C.indent(-1)));
const indentBtn = button(ICONS.indent, 'Increase indent', () => run(C.indent(1)));
const spacingBtn = button(ICONS.spacing, 'Line and paragraph spacing', () => {
  const item = (label: string, cmd: Command): MenuItem => ({ label, action: () => run(cmd) });
  menu([
    ...[1, 1.15, 1.5, 2].map((n) => item(`Line spacing ${n}`, C.setLineSpacing(n))), '-',
    item('No space after paragraph', C.setSpaceAfter(0)), item('Small space after (6 pt)', C.setSpaceAfter(6)), item('Large space after (12 pt)', C.setSpaceAfter(12)),
  ], ...below(spacingBtn));
});
const linkBtn = button(ICONS.link, `Link (${keys('Mod+K')})`, () => linkDialog());
const tableBtn = button(ICONS.table, 'Table', () => {
  if (view && isInTable(view.state)) menu(tableMenu(), ...below(tableBtn));
  else gridPicker(below(tableBtn), (r, c) => run(C.insertTable(r, c)));
});
const imageBtn = button(ICONS.image, 'Insert picture', () => post({ type: 'pickImage' }));
const outlineBtn = button(ICONS.outline, 'Outline', () => toggleSide('outline'));
const commentsBtn = button(ICONS.comment, 'Comments', () => toggleSide('comments'));
const findBtn = button(ICONS.find, `Find and replace (${keys('Mod+F')})`, () => find.open());
const paperBtn = button(ICONS.page, 'Paper mode: show the page on white', () => {
  const on = !document.body.classList.contains('paper');
  document.body.classList.toggle('paper', on);
  updatePaper();
  post({ type: 'setPaper', on });
});
const editButtons = [B, I, U, S, more, ...color.buttons, ...highlight.buttons, ...aligns, bullets, numbers, outdentBtn, indentBtn, spacingBtn, linkBtn, tableBtn, imageBtn];
toolbar.append(
  group(outlineBtn), group(styleSel, fontSel, sizeSel), group(B, I, U, S, color.el, highlight.el, more), group(...aligns, spacingBtn),
  group(bullets, numbers, outdentBtn, indentBtn), group(linkBtn, tableBtn, imageBtn), h('div', 'space'), group(findBtn, commentsBtn, paperBtn), saveBtn,
);
const updatePaper = () => paperBtn.classList.toggle('pressed', document.body.classList.contains('paper'));

let toolbarTimer = 0;
function scheduleToolbar() {
  if (!toolbarTimer) toolbarTimer = requestAnimationFrame(updateToolbar);
}
let styleItems: [string, string][] = [];
function updateToolbar() {
  toolbarTimer = 0;
  if (!view) return;
  const { state } = view;
  const look = C.currentLook(state);
  const press = (b: HTMLElement, on: boolean) => {
    b.classList.toggle('pressed', on);
    b.setAttribute('aria-pressed', String(on));
  };
  press(B, look.b);
  press(I, look.i);
  press(U, look.u);
  press(S, look.strike);
  const paras = C.selectedParas(state);
  const ppr = paras[0]?.node.attrs.ppr ?? '';
  const id = ctx.styles.paraStyleId(ppr);
  const inList = styleItems.some(([v]) => v === id) ? styleItems : [...styleItems, [id, ctx.styles.styles.get(id)?.name ?? 'Normal'] as [string, string]];
  options(styleSel, inList, id);
  const fonts = [...new Set([look.font, ...FONTS])].sort((a, b) => a.localeCompare(b));
  options(fontSel, fonts.map((f) => [f, f]), look.font);
  options(sizeSel, [...new Set([look.size, ...SIZES])].sort((a, b) => a - b).map((n) => [String(n), String(n)]), String(look.size));
  const jc = ctx.styles.paraProps(ppr)['w:jc']?.a['w:val'] ?? 'left';
  const a = { start: 0, left: 0, center: 1, end: 2, right: 2, both: 3, distribute: 3 }[jc] ?? 0;
  aligns.forEach((b, i) => press(b, i === a));
  const list = C.listKind(state);
  press(bullets, list === 'bullet');
  press(numbers, list === 'number');
  press(linkBtn, !!C.linkAt(state));
  press(tableBtn, isInTable(state));
  for (const b of editButtons) b.disabled = readOnly;
  for (const s of [styleSel, fontSel, sizeSel]) s.disabled = readOnly;
  saveBtn.disabled = readOnly;
  updateOutlineCurrent();
  updateCount();
}

function setupStyles() {
  const s = ctx.styles;
  const rank = (name: string) => {
    const n = name.toLowerCase();
    if (n === 'normal') return 0;
    if (n === 'title') return 1;
    if (n === 'subtitle') return 2;
    const m = /^heading (\d)$/.exec(n);
    return m ? 2 + Number(m[1]) : 50;
  };
  styleItems = [...s.styles.values()]
    .filter((x) => x.type === 'paragraph' && (x.quick || rank(x.name) < 6) && (!x.hidden || rank(x.name) < 6))
    .sort((a, b) => rank(a.name) - rank(b.name) || a.name.localeCompare(b.name))
    .map((x) => [x.id, x.name.replace(/^heading (\d)$/, 'Heading $1')]);
  if (!s.defaultPara) styleItems.unshift(['', 'Normal']);
}

// ---------------------------------------------------------------------------
// Links and context menu

function linkDialog() {
  if (!view || readOnly) return;
  const { state } = view;
  const at = C.linkAt(state);
  const { from, to } = at ?? state.selection;
  if (!state.doc.resolve(from).sameParent(state.doc.resolve(to))) return;
  const text = state.doc.textBetween(from, to);
  const box = h('div', 'dialog');
  const field = (label: string, value: string, placeholder = '') => {
    const l = h('label', '', label);
    const i = h('input');
    i.value = value;
    i.placeholder = placeholder;
    i.spellcheck = false;
    l.append(i);
    box.append(l);
    return i;
  };
  const t = field('Text', text);
  const u = field('Address', at?.mark.attrs.href ?? (/^(https?:\/\/|www\.)\S+$/i.test(text) ? text : ''), 'https://');
  const row = h('div', 'dialog-row');
  const apply = () => {
    let href = u.value.trim();
    if (!href) return u.focus();
    if (/^[^\s@/]+@[^\s@/]+\.\w+$/.test(href)) href = `mailto:${href}`;
    else if (!/^(https?:|mailto:|tel:|ftp:|#)/i.test(href)) href = `https://${href}`;
    closePopup();
    run(C.setLink(href, t.value === text ? undefined : t.value || href));
  };
  if (at) {
    row.append(
      button('Open', 'Open the link', () => (closePopup(), openHref(at.mark.attrs.href)), 'text-tool'),
      button('Remove', 'Remove the link', () => (closePopup(), run(C.removeLink)), 'text-tool'),
    );
  }
  row.append(h('div', 'space'), button('Apply', 'Apply', apply, 'text-tool primary'));
  box.append(row);
  box.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Enter') {
      e.preventDefault();
      apply();
    }
  });
  const c = view.coordsAtPos(from);
  openPopup(box, c.left, c.bottom + 6, () => view?.focus());
  (text ? u : t).focus();
  u.select();
}

function tableMenu(): (MenuItem | '-')[] {
  const s = view!.state;
  const item = (label: string, cmd: Command): MenuItem => ({ label, disabled: !cmd(s), action: () => run(cmd) });
  return [
    item('Insert Row Above', C.addRow(false)), item('Insert Row Below', C.addRow(true)),
    item('Insert Column Left', C.addColumn(false)), item('Insert Column Right', C.addColumn(true)), '-',
    item('Merge Cells', mergeCells), item('Split Cell', splitCell),
    { label: 'Cell Background…', action: () => palette(lastMenuPos, 'No fill', (c) => run(C.shadeCells(c))) }, '-',
    item('Delete Row', wholeTable('row') ? C.deleteTable : C.stayInTable(deleteRow)), item('Delete Column', wholeTable('col') ? C.deleteTable : C.stayInTable(deleteColumn)), item('Delete Table', C.deleteTable),
  ];
}
/** Deleting every row or column means deleting the table. */
function wholeTable(axis: 'row' | 'col'): boolean {
  const { $from } = view!.state.selection;
  for (let d = $from.depth; d > 0; d--) {
    if ($from.node(d).type !== N.table) continue;
    const t = $from.node(d);
    return axis === 'row' ? t.childCount === 1 : t.firstChild!.childCount === 1 && t.firstChild!.firstChild!.attrs.colspan === 1;
  }
  return false;
}

let lastMenuPos: [number, number] = [100, 100];
body.addEventListener('contextmenu', (e) => {
  if (!view) return;
  e.preventDefault();
  e.stopPropagation();
  lastMenuPos = [e.clientX, e.clientY];
  const pos = view.posAtCoords({ left: e.clientX, top: e.clientY });
  const { selection } = view.state;
  if (pos && (selection.empty || pos.pos < selection.from || pos.pos > selection.to) && !(selection instanceof NodeSelection)) {
    const inside = pos.inside >= 0 ? view.state.doc.nodeAt(pos.inside) : null;
    const sel = inside?.type === N.image ? NodeSelection.create(view.state.doc, pos.inside) : TextSelection.near(view.state.doc.resolve(pos.pos));
    view.dispatch(view.state.tr.setSelection(sel));
  }
  view.focus();
  const link = C.linkAt(view.state);
  const has = !view.state.selection.empty;
  const items: (MenuItem | '-')[] = [
    { label: 'Cut', disabled: readOnly || !has, action: () => document.execCommand('cut') },
    { label: 'Copy', disabled: !has, action: () => document.execCommand('copy') },
    { label: 'Paste', disabled: readOnly, action: () => document.execCommand('paste') },
  ];
  if (link) {
    items.push('-', { label: 'Open Link', action: () => openHref(link.mark.attrs.href) });
    if (!readOnly) items.push({ label: 'Edit Link…', action: linkDialog }, { label: 'Remove Link', action: () => run(C.removeLink) });
  }
  if (!readOnly && isInTable(view.state)) items.push('-', ...tableMenu());
  menu(items, e.clientX, e.clientY);
});

// ---------------------------------------------------------------------------
// Side panels

function toggleSide(which: 'outline' | 'comments', on?: boolean, remember = true) {
  const e = which === 'outline' ? outline : comments;
  e.hidden = on === undefined ? !e.hidden : !on;
  if (remember) persist({ [which]: !e.hidden });
  (which === 'outline' ? outlineBtn : commentsBtn).classList.toggle('pressed', !e.hidden);
  if (which === 'outline') renderOutline();
}

function renderOutline() {
  if (outline.hidden) return;
  const min = Math.min(...heads.map((x) => x.level));
  outline.replaceChildren(
    h('div', 'side-title', 'Outline'),
    ...(heads.length
      ? heads.map((x) => {
          const b = h('button', 'outline-item', x.text);
          b.style.paddingLeft = `${10 + (x.level - min) * 12}px`;
          b.title = x.text;
          b.addEventListener('click', () => goTo(x.pos + 1));
          return b;
        })
      : [h('div', 'side-empty', 'No headings. Paragraphs in a Heading style show up here.')]),
  );
  updateOutlineCurrent();
}
function updateOutlineCurrent() {
  if (outline.hidden || !view) return;
  const pos = view.state.selection.from;
  let cur = -1;
  heads.forEach((x, i) => { if (x.pos <= pos) cur = i; });
  outline.querySelectorAll('.outline-item').forEach((e, i) => e.classList.toggle('on', i === cur));
}

function renderComments(p: DocPayload) {
  commentsBtn.hidden = !p.comments.length;
  comments.replaceChildren(h('div', 'side-title', `Comments (${p.comments.length})`));
  const byId = new Map(p.comments.map((c) => [c.id, c]));
  const card = (c: DocPayload['comments'][number]) => {
    const e = h('button', `comment${c.parent ? ' reply' : ''}${c.done ? ' done' : ''}`);
    e.dataset.id = c.id;
    const who = h('div', 'comment-who');
    who.append(h('b', '', c.author || 'Unknown'), h('span', '', `${c.date}${c.done ? ' · resolved' : ''}`));
    e.append(who, h('div', 'comment-text', c.text));
    e.addEventListener('click', () => {
      let root = c;
      while (root.parent && byId.has(root.parent)) root = byId.get(root.parent)!;
      const t = view?.dom.querySelector<HTMLElement>(`[data-comment="${CSS.escape(root.id)}"]`);
      if (!t) return;
      t.scrollIntoView({ block: 'center', behavior: 'smooth' });
      flashComment(root.id);
    });
    return e;
  };
  const roots = p.comments.filter((c) => !c.parent || !byId.has(c.parent));
  for (const r of roots) {
    comments.append(card(r), ...p.comments.filter((c) => c.parent === r.id).map(card));
  }
}
function flashComment(id: string) {
  document.querySelectorAll('.comment-on').forEach((e) => e.classList.remove('comment-on'));
  comments.querySelectorAll<HTMLElement>('.comment').forEach((e) => e.classList.toggle('comment-on', e.dataset.id === id));
}
body.addEventListener('click', (e) => {
  const id = (e.target as HTMLElement).closest<HTMLElement>('[data-comment]')?.dataset.comment;
  if (!id || comments.hidden) return;
  flashComment(id);
  comments.querySelector(`.comment[data-id="${CSS.escape(id)}"]`)?.scrollIntoView({ block: 'nearest' });
});
body.addEventListener('mouseover', (e) => {
  const t = (e.target as HTMLElement).closest<HTMLElement>('[data-comment]');
  if (!t || t.title) return;
  const c = payload?.comments.find((x) => x.id === t.dataset.comment);
  if (c) t.title = `${c.author}: ${c.text}`;
});

// ---------------------------------------------------------------------------
// Status bar: word count and zoom

const words = h('span', 'words');
const state = h('span', 'state');
const zoomLabel = button('100%', 'Reset zoom', () => setZoom(1), 'zoom-label');
status.append(words, state, h('div', 'space'), button('−', 'Zoom out', () => setZoom(zoom - 0.1)), zoomLabel, button('+', 'Zoom in', () => setZoom(zoom + 0.1)));

const countWords = (s: string) => {
  // Chinese and Japanese characters count one each, like Word does.
  const cjk = s.match(/[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/g)?.length ?? 0;
  return cjk + (s.replace(/[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]/g, ' ').match(/[^\s\u00a0]*[\p{L}\p{N}][^\s\u00a0]*/gu)?.length ?? 0);
};
let total = 0;
let countTimer = 0;
const textOfDoc = (d: PMNode, from = 0, to = d.content.size) => d.textBetween(from, to, '\n', (n) => n.type.spec.leafText?.(n) || (n.attrs.kind === 'marker' || n.attrs.kind === 'note' ? '' : ' '));
function scheduleCount() {
  clearTimeout(countTimer);
  countTimer = window.setTimeout(() => {
    if (view) total = countWords(textOfDoc(view.state.doc));
    updateCount();
  }, 300);
}
function updateCount() {
  if (!view) return;
  const { from, to, empty } = view.state.selection;
  const n = (x: number) => `${x.toLocaleString()} ${x === 1 ? 'word' : 'words'}`;
  words.textContent = empty ? n(total) : `${countWords(textOfDoc(view.state.doc, from, to)).toLocaleString()} of ${n(total)}`;
  state.textContent = readOnly ? 'Read-only' : '';
}

let zoom = saved.zoom ?? 1;
/** Until the user picks a zoom, a page wider than the editor shrinks to fit. */
let autoZoom = saved.zoom === undefined;
const fitZoom = (width = scroller.getBoundingClientRect().width) => Math.min(1, (width - 56) / ((page.getBoundingClientRect().width / zoom) || 1));
function fitPage() {
  if (autoZoom && scroller.clientWidth > 100) setZoom(Math.max(0.5, fitZoom()), undefined, true);
}
new ResizeObserver(fitPage).observe(scroller);
function setZoom(z: number, anchor?: { x: number; y: number }, auto = false) {
  const next = Math.min(4, Math.max(0.3, Math.round(z * 100) / 100));
  const box = scroller.getBoundingClientRect();
  const ay = (anchor?.y ?? box.top + box.height / 2) - box.top;
  const k = next / zoom;
  const top = scroller.scrollTop;
  zoom = next;
  page.style.zoom = String(zoom);
  zoomLabel.textContent = `${Math.round(zoom * 100)}%`;
  scroller.scrollTop = (top + ay) * k - ay;
  if (auto) return;
  autoZoom = false;
  persist({ zoom });
}
scroller.addEventListener('wheel', (e) => {
  if (!e.ctrlKey && !e.metaKey) return;
  e.preventDefault();
  setZoom(zoom * Math.exp(-Math.max(-50, Math.min(50, e.deltaY)) / 200), { x: e.clientX, y: e.clientY });
}, { passive: false });
let scrollTimer = 0;
scroller.addEventListener('scroll', () => {
  clearTimeout(scrollTimer);
  scrollTimer = window.setTimeout(() => persist({ scroll: scroller.scrollTop }), 300);
});
// Clicking the page below the text puts the cursor at the end.
page.addEventListener('mousedown', (e) => {
  if (!view || e.button !== 0 || (e.target !== page && e.target !== body)) return;
  if (e.clientY < view.dom.getBoundingClientRect().bottom) return;
  e.preventDefault();
  view.dispatch(view.state.tr.setSelection(TextSelection.atEnd(view.state.doc)));
  view.focus();
});

// ---------------------------------------------------------------------------
// Messages

function setDirty(d: boolean) {
  dirty = d;
  saveBtn.classList.toggle('dirty', dirty && !readOnly);
}
function applySettings(s: { paper: boolean; spellcheck: boolean }) {
  document.body.classList.toggle('paper', s.paper);
  updatePaper();
  body.spellcheck = s.spellcheck;
}

window.addEventListener('message', (e: MessageEvent<ToWebview>) => {
  const m = e.data;
  switch (m.type) {
    case 'init': {
      const first = !view;
      epoch = m.epoch;
      version = 0;
      readOnly = m.readOnly;
      payload = m.payload;
      ctx.media = m.payload.media;
      ctx.rels = m.payload.rels;
      setStyles(new StyleSheet(m.payload.parts));
      styleTag.textContent = ctx.styles.css();
      setupStyles();
      setupPage(m.payload);
      applySettings(m.settings);
      closePopup();
      createEditor(m.payload);
      renderParts(m.payload);
      renderComments(m.payload);
      banner.replaceChildren(...m.payload.warnings.map((w) => {
        const row = h('div', 'banner-row');
        const x = h('button', 'banner-close', '×');
        x.title = 'Dismiss';
        x.addEventListener('click', () => row.remove());
        row.append(h('span', '', w), x);
        return row;
      }));
      setDirty(m.dirty);
      setZoom(zoom, undefined, true);
      if (first) {
        toggleSide('outline', saved.outline ?? false, false);
        const room = fitZoom(scroller.getBoundingClientRect().width - 250) > 0.75;
        toggleSide('comments', (saved.comments ?? room) && m.payload.comments.length > 0, false);
        fitPage();
      } else if (!m.payload.comments.length) comments.hidden = true;
      queueTabs(view!.dom, true);
      void document.fonts.ready.then(() => queueTabs(page, true));
      total = countWords(textOfDoc(view!.state.doc));
      updateToolbar();
      if (first) view!.focus();
      document.body.classList.add('ready');
      break;
    }
    case 'settings':
      applySettings(m.settings);
      break;
    case 'dirty':
      setDirty(m.dirty);
      break;
    case 'flush':
      // Later typing starts a new undo step, so it marks the document unsaved again.
      if (view) view.dispatch(closeHistory(view.state.tr));
      post({ type: 'flushed', id: m.id });
      break;
    case 'resync':
      if (view) post({ type: 'doc', epoch, doc: view.state.doc.toJSON() });
      break;
    case 'history':
      if (view) (m.op === 'undo' ? undo : redo)(view.state, view.dispatch, view);
      post({ type: 'flushed', id: m.id });
      break;
    case 'image':
      if (view && !readOnly) void insertImage(view, m.dataUri, m.name).then(() => view?.focus());
      break;
    case 'command':
      if (m.name === 'find') find.open();
      else if (m.name === 'replace') find.open(true);
      else if (m.name === 'type' && view && !readOnly) view.dispatch(view.state.tr.insertText(m.arg ?? '')); // end-to-end tests
      else if (m.name === 'outline' || m.name === 'comments') toggleSide(m.name);
      break;
  }
});
window.addEventListener('focus', () => {
  if (document.activeElement === document.body) view?.focus();
});
post({ type: 'ready' });
