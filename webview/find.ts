import type { Node as PMNode } from 'prosemirror-model';
import { Plugin, PluginKey, TextSelection, type EditorState } from 'prosemirror-state';
import { Decoration, DecorationSet, type EditorView } from 'prosemirror-view';
import { N } from '../src/shared/schema';
import { button, h } from './ui';

interface Match { from: number; to: number }
interface FindState { query: string; matchCase: boolean; matches: Match[]; current: number; decos: DecorationSet }
const key = new PluginKey<FindState>('find');
const EMPTY: FindState = { query: '', matchCase: false, matches: [], current: -1, decos: DecorationSet.empty };
const MAX = 20000;

export function findMatches(doc: PMNode, query: string, matchCase: boolean): Match[] {
  const out: Match[] = [];
  if (!query) return out;
  const q = matchCase ? query : query.toLowerCase();
  doc.descendants((n, pos) => {
    if (!n.isTextblock) return true;
    // One character per document position; invisible markers are skipped via `at`.
    let text = '';
    const at: number[] = [];
    n.forEach((c, off) => {
      const s = c.isText ? c.text! : c.type === N.tab ? '\t' : c.type === N.br ? '\n' : c.type === N.atom && c.attrs.kind === 'marker' ? '' : '\ufffc';
      for (let i = 0; i < s.length; i++) at.push(pos + 1 + off + i);
      text += s;
    });
    let hay = matchCase ? text : text.toLowerCase();
    if (hay.length !== text.length) hay = [...text].map((ch) => (ch.toLowerCase().length === ch.length ? ch.toLowerCase() : ch)).join('');
    for (let i = hay.indexOf(q); i >= 0 && out.length < MAX; i = hay.indexOf(q, i + q.length)) {
      out.push({ from: at[i], to: at[i + q.length - 1] + 1 });
    }
    return false;
  });
  return out;
}

function decorate(doc: PMNode, matches: Match[], current: number) {
  return DecorationSet.create(doc, matches.map((m, i) => Decoration.inline(m.from, m.to, { class: i === current ? 'found current' : 'found' })));
}

export const findPlugin = () =>
  new Plugin<FindState>({
    key,
    state: {
      init: () => EMPTY,
      apply(tr, v) {
        const meta = tr.getMeta(key) as Partial<FindState> | undefined;
        if (!meta && !(tr.docChanged && v.query)) return v;
        const next = { ...v, ...meta };
        if (meta?.query !== undefined || meta?.matchCase !== undefined || tr.docChanged) {
          next.matches = findMatches(tr.doc, next.query, next.matchCase);
          if (next.current >= next.matches.length) next.current = next.matches.length - 1;
        }
        next.decos = decorate(tr.doc, next.matches, next.current);
        return next;
      },
    },
    props: { decorations: (s: EditorState) => key.getState(s)?.decos },
  });

export class FindBar {
  readonly el = h('div', 'find');
  private readonly input = h('input', 'find-input');
  private readonly replaceInput = h('input', 'find-input');
  private readonly count = h('span', 'find-count');
  private readonly replaceRow = h('div', 'find-row');
  private readonly caseBtn: HTMLButtonElement;
  private matchCase = false;

  constructor(private readonly view: () => EditorView | undefined, private readonly reveal: (pos: number) => void) {
    this.el.hidden = true;
    this.input.placeholder = 'Find';
    this.replaceInput.placeholder = 'Replace';
    for (const i of [this.input, this.replaceInput]) {
      i.spellcheck = false;
      i.setAttribute('aria-label', i.placeholder);
    }
    const toggle = button('›', 'Toggle Replace', () => this.showReplace(!!this.replaceRow.hidden), 'find-toggle');
    this.toggle = toggle;
    this.caseBtn = button('Aa', 'Match Case', () => {
      this.matchCase = !this.matchCase;
      this.caseBtn.classList.toggle('pressed', this.matchCase);
      this.search();
    });
    const row = h('div', 'find-row');
    row.append(toggle, this.input, this.caseBtn, this.count, button('↑', 'Previous Match (Shift+Enter)', () => this.go(-1)), button('↓', 'Next Match (Enter)', () => this.go(1)), button('×', 'Close (Escape)', () => this.close()));
    this.replaceRow.append(h('span', 'find-gap'), this.replaceInput, button('Replace', 'Replace this match (Enter)', () => this.replace(), 'text-tool'), button('All', 'Replace All', () => this.replaceAll(), 'text-tool'));
    this.replaceRow.hidden = true;
    this.el.append(row, this.replaceRow);
    this.input.addEventListener('input', () => this.search());
    this.el.addEventListener('keydown', (e) => {
      e.stopPropagation(); // typing here must not reach the document or VS Code's shortcuts
      const mod = e.ctrlKey || e.metaKey;
      if (e.key === 'Escape') this.close();
      else if (e.key === 'Enter' && e.target === this.input) this.go(e.shiftKey ? -1 : 1);
      else if (e.key === 'Enter' && e.target === this.replaceInput) this.replace();
      else if (mod && e.key.toLowerCase() === 'f') this.input.select();
      else return;
      e.preventDefault();
    });
  }
  private readonly toggle: HTMLButtonElement;

  private showReplace(on: boolean) {
    const v = this.view();
    this.replaceRow.hidden = !on || !v?.editable;
    this.toggle.classList.toggle('open', !this.replaceRow.hidden);
  }

  open(replace = false) {
    const v = this.view();
    if (!v) return;
    this.el.hidden = false;
    if (replace) this.showReplace(true);
    const { from, to } = v.state.selection;
    const sel = v.state.doc.textBetween(from, to, '\n');
    if (sel && sel.length < 200 && !sel.includes('\n')) this.input.value = sel;
    this.input.focus();
    this.input.select();
    this.search();
  }
  close() {
    this.el.hidden = true;
    const v = this.view();
    if (!v) return;
    const s = key.getState(v.state)!;
    const m = s.matches[s.current];
    const tr = v.state.tr.setMeta(key, { ...EMPTY });
    if (m) tr.setSelection(TextSelection.create(tr.doc, m.from, m.to));
    v.dispatch(tr);
    v.focus();
  }

  private search() {
    const v = this.view();
    if (!v) return;
    v.dispatch(v.state.tr.setMeta(key, { query: this.input.value, matchCase: this.matchCase, current: -1 }));
    const s = key.getState(v.state)!;
    const from = v.state.selection.from;
    const i = s.matches.findIndex((m) => m.from >= from);
    this.show(i < 0 ? 0 : i);
  }
  private show(i: number) {
    const v = this.view()!;
    const { matches } = key.getState(v.state)!;
    if (matches.length) {
      i = (i + matches.length) % matches.length;
      v.dispatch(v.state.tr.setMeta(key, { current: i }));
      this.reveal(matches[i].from);
    }
    this.update();
  }
  go(dir: 1 | -1) {
    const v = this.view();
    if (v) this.show(key.getState(v.state)!.current + dir);
  }
  update() {
    const v = this.view();
    if (!v || this.el.hidden) return;
    const { matches, current } = key.getState(v.state)!;
    this.count.textContent = !this.input.value ? '' : matches.length ? `${current + 1} of ${matches.length}${matches.length >= MAX ? '+' : ''}` : 'No results';
  }
  private replace() {
    const v = this.view();
    if (!v?.editable) return;
    const { matches, current } = key.getState(v.state)!;
    const m = matches[current];
    if (!m) return;
    v.dispatch(replaceRange(v.state, [m], this.replaceInput.value));
    // The next match is the first one past the new text (which may itself contain the query).
    const next = key.getState(v.state)!.matches.findIndex((x) => x.from >= m.from + this.replaceInput.value.length);
    this.show(next < 0 ? 0 : next);
  }
  private replaceAll() {
    const v = this.view();
    if (!v?.editable) return;
    const { matches } = key.getState(v.state)!;
    if (!matches.length) return;
    v.dispatch(replaceRange(v.state, matches, this.replaceInput.value));
    this.update();
    this.count.textContent = `${matches.length} replaced`;
  }
}

/** Replaces matches back to front, keeping the formatting of each one's first character. */
export function replaceRange(state: EditorState, matches: Match[], text: string) {
  const tr = state.tr;
  for (let i = matches.length - 1; i >= 0; i--) {
    const { from, to } = matches[i];
    const marks = state.doc.nodeAt(from)?.marks ?? [];
    if (text) tr.replaceWith(from, to, state.schema.text(text, marks));
    else tr.delete(from, to);
  }
  return tr;
}
