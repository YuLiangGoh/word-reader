import { chainCommands, createParagraphNear, joinBackward, joinForward, liftEmptyBlock, newlineInCode, selectNodeBackward, selectNodeForward } from 'prosemirror-commands';
import type { Mark, Node as PMNode } from 'prosemirror-model';
import { AllSelection, NodeSelection, TextSelection, type Command, type EditorState, type Transaction } from 'prosemirror-state';
import { TableMap, goToNextCell, isInTable, selectedRect } from 'prosemirror-tables';
import { setProp, setPropAttrs, twips } from '../src/shared/props';
import { M, N, newKey, runMark } from '../src/shared/schema';
import { HIGHLIGHTS, type RunLook } from '../src/shared/styles';
import { el, frag, frag1, kid, kids, kidVal, toXml, type XEl } from '../src/shared/xml';
import { ctx } from './context';

// ---------------------------------------------------------------------------
// Character formatting

/** Formatting of the paragraph mark: what typing in an empty paragraph uses. */
export function paraMarkRpr(ppr: string): string {
  const r = kid(frag1(ppr), 'w:rPr');
  if (!r) return '';
  const c = kids(r).filter((e) => !/^w:(ins|del|moveFrom|moveTo|rPrChange)$/.test(e.n));
  return c.length ? toXml({ ...r, c }) : '';
}
const withParaMark = (ppr: string, change: (rpr: string) => string) => {
  const r = kid(frag1(ppr), 'w:rPr');
  const next = change(r ? toXml(r) : '');
  return setProp(ppr, 'w:pPr', 'w:rPr', next ? frag1(next)! : null);
};

export const rprOf = (marks: readonly Mark[]): string => marks.find((m) => m.type === M.run)?.attrs.rpr ?? '';

/** Marks the next typed character gets. */
export function cursorMarks(state: EditorState): readonly Mark[] {
  if (state.storedMarks) return state.storedMarks;
  const { $from, empty } = state.selection;
  if (!empty) {
    // The first selected character decides what the toolbar shows.
    let found: readonly Mark[] | undefined;
    const range = state.selection.ranges[0];
    state.doc.nodesBetween(range.$from.pos, range.$to.pos, (n) => {
      if (!found && n.isText) found = n.marks;
      return !found;
    });
    if (found) return found;
  }
  if ($from.parent.isTextblock && !$from.parent.childCount) return runMark(paraMarkRpr($from.parent.attrs.ppr));
  return $from.marks();
}

export function currentLook(state: EditorState): RunLook {
  const { $from } = state.selection;
  let p: PMNode = $from.parent;
  if (!p.isTextblock) state.doc.nodesBetween(state.selection.from, state.selection.to, (n) => { if (!p.isTextblock && n.isTextblock) p = n; });
  return ctx.styles.look(p.isTextblock ? p.attrs.ppr : '', rprOf(cursorMarks(state)));
}

/** Applies a change to the run properties of everything selected (or of the next typed text). */
export function changeRuns(change: (rpr: string, ppr: string) => string): Command {
  return (state, dispatch) => {
    const { selection } = state;
    if (selection.empty) {
      if (!selection.$from.parent.isTextblock) return false;
      if (dispatch) {
        const marks = cursorMarks(state);
        const { ppr } = selection.$from.parent.attrs;
        const rpr = change(rprOf(marks), ppr);
        const tr = state.tr;
        if (!selection.$from.parent.childCount) {
          tr.setNodeAttribute(selection.$from.before(), 'ppr', withParaMark(ppr, () => rpr));
        }
        dispatch(tr.setStoredMarks([...marks.filter((m) => m.type !== M.run), ...runMark(rpr)]));
      }
      return true;
    }
    if (!dispatch) return true;
    const tr = state.tr;
    for (const { $from, $to } of selection.ranges) {
      state.doc.nodesBetween($from.pos, $to.pos, (n, pos, parent) => {
        if (n.isTextblock) {
          // The paragraph mark goes along when the whole paragraph is selected.
          if ($from.pos <= pos + 1 && $to.pos >= pos + n.nodeSize - 1) {
            const ppr = withParaMark(n.attrs.ppr, (r) => change(r, n.attrs.ppr));
            if (ppr !== n.attrs.ppr) tr.setNodeAttribute(pos, 'ppr', ppr);
          }
          return true;
        }
        if (n.isText || n.type === N.tab || n.type === N.br) {
          const from = Math.max(pos, $from.pos);
          const to = Math.min(pos + n.nodeSize, $to.pos);
          const old = rprOf(n.marks);
          const rpr = change(old, parent!.attrs.ppr);
          if (rpr === old || from >= to) return false;
          if (rpr) tr.addMark(from, to, M.run.create({ rpr }));
          else tr.removeMark(from, to, M.run);
        }
        return false;
      });
    }
    dispatch(tr);
    return true;
  };
}

type ToggleProp = 'b' | 'i' | 'strike';
export const toggleRun = (prop: ToggleProp): Command => (state, dispatch, view) => {
  const on = !currentLook(state)[prop];
  return changeRuns((rpr, ppr) => {
    for (const n of prop === 'b' ? ['w:b', 'w:bCs'] : prop === 'i' ? ['w:i', 'w:iCs'] : ['w:strike']) rpr = setProp(rpr, 'w:rPr', n, null);
    if (prop === 'strike') rpr = setProp(rpr, 'w:rPr', 'w:dstrike', null);
    if (ctx.styles.look(ppr, rpr)[prop] === on) return rpr;
    const names = prop === 'strike' ? ['w:strike'] : [`w:${prop}`, `w:${prop}Cs`];
    for (const n of names) rpr = setProp(rpr, 'w:rPr', n, el(n, on ? {} : { 'w:val': 0 }));
    return rpr;
  })(state, dispatch, view);
};
export const toggleUnderline: Command = (state, dispatch, view) => {
  const on = !currentLook(state).u;
  return changeRuns((rpr, ppr) => {
    rpr = setProp(rpr, 'w:rPr', 'w:u', null);
    return ctx.styles.look(ppr, rpr).u === on ? rpr : setProp(rpr, 'w:rPr', 'w:u', el('w:u', { 'w:val': on ? 'single' : 'none' }));
  })(state, dispatch, view);
};
export const toggleVert = (v: 'superscript' | 'subscript'): Command => (state, dispatch, view) => {
  const look = currentLook(state);
  const on = v === 'superscript' ? look.sup : look.sub;
  return changeRuns((rpr) => setProp(rpr, 'w:rPr', 'w:vertAlign', on ? null : el('w:vertAlign', { 'w:val': v })))(state, dispatch, view);
};
export const setFont = (name: string) =>
  changeRuns((rpr) => setPropAttrs(rpr, 'w:rPr', 'w:rFonts', {
    'w:ascii': name, 'w:hAnsi': name, 'w:cs': name, 'w:asciiTheme': undefined, 'w:hAnsiTheme': undefined, 'w:cstheme': undefined,
  }));
export const setSize = (points: number) =>
  changeRuns((rpr) => {
    const v = { 'w:val': Math.round(points * 2) };
    return setProp(setProp(rpr, 'w:rPr', 'w:sz', el('w:sz', v)), 'w:rPr', 'w:szCs', el('w:szCs', v));
  });
export const setColor = (hex: string | null) => changeRuns((rpr) => setProp(rpr, 'w:rPr', 'w:color', hex ? el('w:color', { 'w:val': hex }) : null));
/** Word's highlighter only knows 16 colours; anything else becomes shading. */
export const setHighlight = (hex: string | null) =>
  changeRuns((rpr) => {
    rpr = setProp(setProp(rpr, 'w:rPr', 'w:highlight', null), 'w:rPr', 'w:shd', null);
    if (!hex) return rpr;
    const name = Object.entries(HIGHLIGHTS).find(([, v]) => v === hex)?.[0];
    return name
      ? setProp(rpr, 'w:rPr', 'w:highlight', el('w:highlight', { 'w:val': name }))
      : setProp(rpr, 'w:rPr', 'w:shd', el('w:shd', { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': hex }));
  });
/** Removes direct character formatting; links keep their look. */
export const clearFormatting: Command = changeRuns((rpr) => {
  const style = kid(frag1(rpr), 'w:rStyle');
  const id = style?.a['w:val'];
  return style && /hyperlink/i.test(ctx.styles.styles.get(id ?? '')?.name ?? '') ? toXml(el('w:rPr', {}, [style])) : '';
});

// ---------------------------------------------------------------------------
// Paragraph formatting

export function selectedParas(state: EditorState): { node: PMNode; pos: number }[] {
  const out: { node: PMNode; pos: number }[] = [];
  const seen = new Set<number>();
  for (const { $from, $to } of state.selection.ranges) {
    state.doc.nodesBetween($from.pos, $to.pos, (node, pos) => {
      if (node.type !== N.paragraph) return true;
      if (!seen.has(pos)) out.push({ node, pos });
      seen.add(pos);
      return false;
    });
  }
  return out;
}

export function changeParas(change: (ppr: string, node: PMNode, pos: number) => string): Command {
  return (state, dispatch) => {
    const paras = selectedParas(state);
    if (!paras.length) return false;
    if (dispatch) {
      const tr = state.tr;
      for (const { node, pos } of paras) {
        const ppr = change(node.attrs.ppr, node, pos);
        if (ppr !== node.attrs.ppr) tr.setNodeAttribute(pos, 'ppr', ppr);
      }
      if (tr.docChanged) dispatch(tr.setStoredMarks(state.storedMarks).scrollIntoView());
    }
    return true;
  };
}

export const setParaStyle = (id: string) =>
  changeParas((ppr) => setProp(ppr, 'w:pPr', 'w:pStyle', id && id !== ctx.styles.defaultPara ? el('w:pStyle', { 'w:val': id }) : null));
export const setAlign = (jc: 'left' | 'center' | 'right' | 'both') =>
  changeParas((ppr) => {
    ppr = setProp(ppr, 'w:pPr', 'w:jc', null);
    const inherited = ctx.styles.paraProps(ppr)['w:jc']?.a['w:val'] ?? 'left';
    return inherited === jc ? ppr : setProp(ppr, 'w:pPr', 'w:jc', el('w:jc', { 'w:val': jc }));
  });
export const setLineSpacing = (lines: number) =>
  changeParas((ppr) => setPropAttrs(ppr, 'w:pPr', 'w:spacing', { 'w:line': String(Math.round(lines * 240)), 'w:lineRule': 'auto' }));
export const setSpaceAfter = (points: number) =>
  changeParas((ppr) => setPropAttrs(ppr, 'w:pPr', 'w:spacing', { 'w:after': String(points * 20), 'w:afterAutospacing': undefined }));

// Lists -----------------------------------------------------------------------

const listParaStyle = () => [...ctx.styles.styles.values()].find((s) => s.type === 'paragraph' && s.name.toLowerCase() === 'list paragraph')?.id;
const withoutIndent = (ppr: string) => setProp(ppr, 'w:pPr', 'w:ind', null);

function putInList(ppr: string, numId: string, ilvl: number): string {
  ppr = withoutIndent(ppr);
  const style = listParaStyle();
  if (style && !kid(frag1(ppr), 'w:pStyle')) ppr = setProp(ppr, 'w:pPr', 'w:pStyle', el('w:pStyle', { 'w:val': style }));
  return setProp(ppr, 'w:pPr', 'w:numPr', el('w:numPr', {}, [el('w:ilvl', { 'w:val': ilvl }), el('w:numId', { 'w:val': numId })]));
}
function takeFromList(ppr: string): string {
  if (kidVal(frag1(ppr), 'w:pStyle') === listParaStyle()) ppr = setProp(ppr, 'w:pPr', 'w:pStyle', null);
  ppr = withoutIndent(setProp(ppr, 'w:pPr', 'w:numPr', null));
  // The style itself is a list: 0 switches it off.
  return ctx.styles.listOf(ppr) ? setProp(ppr, 'w:pPr', 'w:numPr', el('w:numPr', {}, [el('w:numId', { 'w:val': 0 })])) : ppr;
}

/** An unused id for a new numbered list (see Numbering). */
export function freshNumId(doc: PMNode): string {
  let max = ctx.styles.numbering.base + 1;
  doc.descendants((n) => {
    if (n.type !== N.paragraph) return true;
    const id = Number(kidVal(kid(frag1(n.attrs.ppr), 'w:numPr'), 'w:numId') ?? 0);
    if (id > max) max = id;
    return false;
  });
  return String(max + 1);
}

export function listKind(state: EditorState): 'bullet' | 'number' | undefined {
  const paras = selectedParas(state);
  const kinds = paras.map((p) => {
    const l = ctx.styles.listOf(p.node.attrs.ppr);
    return l && (ctx.styles.numbering.level(l.numId, l.ilvl)?.fmt === 'bullet' ? 'bullet' : 'number');
  });
  return kinds.length && kinds.every((k) => k === kinds[0]) ? kinds[0] : undefined;
}

export const toggleList = (kind: 'bullet' | 'number'): Command => (state, dispatch, view) => {
  if (listKind(state) === kind) return changeParas(takeFromList)(state, dispatch, view);
  const paras = selectedParas(state);
  if (!paras.length) return false;
  // Carry on the list right above, if it is the same kind.
  const $p = state.doc.resolve(paras[0].pos);
  const above = $p.nodeBefore?.type === N.paragraph ? ctx.styles.listOf($p.nodeBefore.attrs.ppr) : undefined;
  const same = above && above.direct && (ctx.styles.numbering.level(above.numId, 0)?.fmt === 'bullet') === (kind === 'bullet');
  const numId = same ? above.numId : kind === 'bullet' ? ctx.styles.numbering.bulletId : freshNumId(state.doc);
  return changeParas((ppr) => putInList(ppr, numId, ctx.styles.listOf(ppr)?.ilvl ?? (same ? above.ilvl : 0)))(state, dispatch, view);
};

/** Moves list items a level in or out; other paragraphs by half an inch. */
export const indent = (dir: 1 | -1): Command =>
  changeParas((ppr) => {
    const l = ctx.styles.listOf(ppr);
    if (l) {
      const ilvl = l.ilvl + dir;
      if (ilvl < 0) return takeFromList(ppr);
      if (ilvl > 8 || !ctx.styles.numbering.level(l.numId, ilvl)) return ppr;
      return setProp(withoutIndent(ppr), 'w:pPr', 'w:numPr', el('w:numPr', {}, [el('w:ilvl', { 'w:val': ilvl }), el('w:numId', { 'w:val': l.numId })]));
    }
    const ind = ctx.styles.paraProps(ppr)['w:ind']?.a ?? {};
    const left = twips(ind['w:left'] ?? ind['w:start']) ?? 0;
    const next = dir > 0 ? (Math.floor(left / 720) + 1) * 720 : Math.max(0, (Math.ceil(left / 720) - 1) * 720);
    return setPropAttrs(ppr, 'w:pPr', 'w:ind', { 'w:left': String(next), 'w:start': undefined });
  });

const listTab = (dir: 1 | -1): Command => (state, dispatch, view) => {
  const { $from, empty } = state.selection;
  const paras = selectedParas(state);
  if (!paras.length || !paras.every((p) => ctx.styles.listOf(p.node.attrs.ppr))) return false;
  if (dir > 0 && empty && !atStart(state) && $from.parent.childCount) return false;
  return indent(dir)(state, dispatch, view);
};
export const insertTab: Command = (state, dispatch) => {
  if (!state.selection.$from.parent.isTextblock) return false;
  dispatch?.(state.tr.replaceSelectionWith(N.tab.create(null, null, cursorMarks(state)), false).scrollIntoView());
  return true;
};
export const tabKey = chainCommands(listTab(1), insertTab);
export const shiftTabKey = chainCommands(listTab(-1), indent(-1));

/** Next or previous cell, skipping the fillers of uneven rows, which aren't on screen. */
export const nextCell = (dir: -1 | 1): Command => (state, dispatch) => {
  let at = state;
  for (;;) {
    let tr: Transaction | undefined;
    if (!goToNextCell(dir)(at, (t) => (tr = t))) return false;
    at = at.apply(tr!);
    const { $from } = at.selection;
    let ghost = false;
    for (let d = $from.depth; d > 0; d--) if ($from.node(d).attrs.ghost) ghost = true;
    if (ghost) continue;
    dispatch?.(state.tr.setSelection(at.selection).scrollIntoView());
    return true;
  }
};

// ---------------------------------------------------------------------------
// Enter, Backspace, Delete

const isMarker = (n: PMNode | null | undefined): boolean => n?.type === N.atom && n.attrs.kind === 'marker';

/** Only invisible markers between the cursor and the start of its paragraph? */
function atStart(state: EditorState): boolean {
  const { $from, empty } = state.selection;
  if (!empty || !$from.parent.isTextblock) return false;
  let ok = true;
  $from.parent.forEach((n, off) => {
    if (off < $from.parentOffset && !isMarker(n)) ok = false;
  });
  return ok;
}

const sectOf = (ppr: string): XEl | undefined => kid(frag1(ppr), 'w:sectPr');

export const splitParagraph: Command = (state, dispatch) => {
  const { $from, $to } = state.selection;
  if (state.selection instanceof NodeSelection || !$from.parent.isTextblock || !$to.parent.isTextblock) return false;
  if (!dispatch) return true;
  const marks = cursorMarks(state);
  const tr = state.tr;
  if (!state.selection.empty) tr.deleteSelection();
  let $pos = tr.doc.resolve(tr.mapping.map($from.pos));
  // Deleting across a table's edge can leave the mapped position between blocks.
  if (!$pos.parent.isTextblock) $pos = tr.selection.$from;
  if ($pos.parent.type !== N.paragraph) {
    dispatch(tr.scrollIntoView());
    return true;
  }
  const p = $pos.parent;
  const { ppr } = p.attrs;
  const atEnd = $pos.parentOffset === p.content.size;
  const start = $pos.parentOffset === 0 && p.content.size > 0;
  const styleId = ctx.styles.paraStyleId(ppr);
  const next = ctx.styles.styles.get(styleId)?.next;

  // The section break, if any, stays with the last half.
  const first = setProp(ppr, 'w:pPr', 'w:sectPr', null);
  let second = setProp(setProp(ppr, 'w:pPr', 'w:pageBreakBefore', null), 'w:pPr', 'w:pPrChange', null);
  let changed = false;
  if (atEnd && next && next !== styleId && ctx.styles.styles.has(next)) {
    // "Next style": after a heading comes body text, without the heading's own formatting.
    const sect = sectOf(ppr);
    second = next === ctx.styles.defaultPara ? '' : toXml(el('w:pPr', {}, [el('w:pStyle', { 'w:val': next })]));
    if (sect) second = setProp(second, 'w:pPr', 'w:sectPr', sect);
    changed = true;
  } else if (atEnd) {
    // Keep typing in the same formatting.
    second = withParaMark(second, () => rprOf(marks.filter((m) => m.type === M.run)));
  }
  const { lead, trail, before, src, attrs } = p.attrs;
  const own = { ...p.attrs, ppr: first, src: start ? null : src, attrs: start ? '' : attrs, lead: start ? '' : lead, trail: '', before };
  const other = { ...p.attrs, ppr: second, src: start ? src : null, attrs: start ? attrs : '', lead: start ? lead : '', trail, before: '' };
  const pos = $pos.pos;
  tr.split(pos, 1, [{ type: N.paragraph, attrs: other }]);
  tr.setNodeMarkup($pos.before(), null, own);
  if (atEnd && !changed) tr.setStoredMarks(marks.filter((m) => m.type === M.run));
  dispatch(tr.scrollIntoView());
  return true;
};

/** Enter in an empty list item steps out of the list. */
const leaveList: Command = (state, dispatch, view) => {
  const { $from, empty } = state.selection;
  if (!empty || $from.parent.type !== N.paragraph || $from.parent.childCount) return false;
  if (!ctx.styles.listOf($from.parent.attrs.ppr)) return false;
  return indent(-1)(state, dispatch, view);
};
export const enterKey = chainCommands(newlineInCode, leaveList, splitParagraph, createParagraphNear, liftEmptyBlock);

/** Backspace at the start of a list item removes the bullet, then the indent. */
const unlistBackward: Command = (state, dispatch, view) => {
  if (!atStart(state)) return false;
  const { ppr } = state.selection.$from.parent.attrs;
  if (!ctx.styles.listOf(ppr)) return false;
  return changeParas(takeFromList)(state, dispatch, view);
};

/** Joining with an empty paragraph keeps the formatting of the one that has text. */
const dropEmpty = (dir: -1 | 1): Command => (state, dispatch) => {
  const { $from, empty } = state.selection;
  if (!empty || $from.parent.type !== N.paragraph) return false;
  const here = $from.before();
  const $here = state.doc.resolve(here);
  if (dir < 0) {
    if (!atStart(state)) return false;
    const prev = $here.nodeBefore;
    if (prev?.type !== N.paragraph || prev.childCount || !$from.parent.childCount || sectOf(prev.attrs.ppr)) return false;
    dispatch?.(state.tr.delete(here - prev.nodeSize, here).scrollIntoView());
    return true;
  }
  const next = state.doc.resolve($from.after()).nodeAfter;
  if ($from.parent.childCount || next?.type !== N.paragraph || sectOf($from.parent.attrs.ppr)) return false;
  const tr = state.tr.delete(here, $from.after());
  dispatch?.(tr.setSelection(TextSelection.create(tr.doc, here + 1)).scrollIntoView());
  return true;
};

/**
 * Deletes the character next to the cursor when an invisible marker is in
 * between; the browser would delete the marker (and break a field) instead.
 */
const skipMarkers = (dir: -1 | 1): Command => (state, dispatch) => {
  const { $from, empty } = state.selection;
  if (!empty || !$from.parent.isTextblock) return false;
  let pos = $from.pos;
  const step = () => {
    const $p = state.doc.resolve(pos);
    return dir < 0 ? $p.nodeBefore : $p.nodeAfter;
  };
  let n = step();
  if (!isMarker(n)) return false;
  while (isMarker(n)) {
    pos += dir * n!.nodeSize;
    n = step();
  }
  if (!n) {
    // Nothing but markers up to the edge: act as if the cursor were there.
    const edge = state.apply(state.tr.setSelection(TextSelection.create(state.doc, pos)));
    const cmd = dir < 0 ? chainCommands(unlistBackward, dropEmpty(-1), joinBackward) : chainCommands(dropEmpty(1), joinForward);
    return cmd(edge, dispatch && ((t) => dispatch(replay(state, t))));
  }
  let size = n.nodeSize;
  if (n.isText) {
    const g = [...new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(n.text!)];
    size = (dir < 0 ? g.at(-1)! : g[0]).segment.length;
  }
  dispatch?.(state.tr.delete(dir < 0 ? pos - size : pos, dir < 0 ? pos : pos + size).scrollIntoView());
  return true;
};
/** Re-applies a transaction made on a state that only differs in selection. */
function replay(state: EditorState, t: Transaction): Transaction {
  const tr = state.tr;
  for (const s of t.steps) tr.step(s);
  return tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(t.selection.from, tr.doc.content.size)))).scrollIntoView();
}

const deleteSelection: Command = (state, dispatch) => {
  if (state.selection.empty) return false;
  if (!dispatch) return true;
  const tr = state.tr;
  if (state.selection instanceof AllSelection) {
    tr.replaceWith(0, state.doc.content.size, N.paragraph.create());
    dispatch(tr.setSelection(TextSelection.create(tr.doc, 1)));
  } else dispatch(tr.deleteSelection().scrollIntoView());
  return true;
};
export const backspaceKey = chainCommands(deleteSelection, unlistBackward, dropEmpty(-1), skipMarkers(-1), joinBackward, selectNodeBackward);
export const deleteKey = chainCommands(deleteSelection, dropEmpty(1), skipMarkers(1), joinForward, selectNodeForward);

export const lineBreak = (type: '' | 'page'): Command => (state, dispatch) => {
  if (!state.selection.$from.parent.isTextblock) return false;
  if (type === 'page' && isInTable(state)) return false;
  dispatch?.(state.tr.replaceSelectionWith(N.br.create({ type }, null, type ? [] : cursorMarks(state)), false).scrollIntoView());
  return true;
};

// ---------------------------------------------------------------------------
// Links

/** The link at the cursor, with its full extent. */
export function linkAt(state: EditorState): { mark: Mark; from: number; to: number } | undefined {
  const { $from } = state.selection;
  if (!$from.parent.isTextblock) return undefined;
  const isLink = (m: Mark) => m.type === M.wrap && m.attrs.kind === 'link';
  const mark = ($from.nodeAfter?.marks ?? []).find(isLink) ?? ($from.nodeBefore?.marks ?? []).find(isLink);
  if (!mark) return undefined;
  let from = -1;
  let to = -1;
  $from.parent.forEach((n, off) => {
    if (!n.marks.some((m) => m.type === M.wrap && m.attrs.key === mark.attrs.key)) return;
    if (from < 0) from = $from.start() + off;
    to = $from.start() + off + n.nodeSize;
  });
  return { mark, from, to };
}

const linkStyle = () => [...ctx.styles.styles.values()].find((s) => s.type === 'character' && s.name.toLowerCase() === 'hyperlink')?.id;

export function setLink(href: string, text?: string): Command {
  return (state, dispatch) => {
    const at = linkAt(state);
    let { from, to } = at ?? state.selection;
    const $from = state.doc.resolve(from);
    if (!$from.parent.isTextblock || !$from.sameParent(state.doc.resolve(to))) return false;
    if (!dispatch) return true;
    const tr = state.tr;
    if (from === to || (text !== undefined && text !== state.doc.textBetween(from, to))) {
      const marks = from === to ? cursorMarks(state) : $from.marksAcross(state.doc.resolve(to)) ?? [];
      const t = text || href;
      tr.replaceWith(from, to, state.schema.text(t, marks));
      to = from + t.length;
    }
    // Links don't nest.
    tr.doc.nodesBetween(from, to, (n) => {
      for (const m of n.marks) if (m.type === M.wrap && m.attrs.kind === 'link') tr.removeMark(from, to, m);
    });
    // A link goes around tracked changes, never inside one.
    let depth: number = at?.mark.attrs.depth ?? 50;
    tr.doc.nodesBetween(from, to, (n) => {
      for (const m of n.marks) if (m.type === M.wrap && (m.attrs.kind === 'ins' || m.attrs.kind === 'del')) depth = Math.min(depth, m.attrs.depth - 0.5);
    });
    tr.addMark(from, to, M.wrap.create({ kind: 'link', key: newKey(), href, depth }));
    const style = linkStyle();
    if (style) restyle(tr, from, to, (r) => (kid(frag1(r), 'w:rStyle') ? r : setProp(r, 'w:rPr', 'w:rStyle', el('w:rStyle', { 'w:val': style }))));
    dispatch(tr.setSelection(TextSelection.create(tr.doc, to)).scrollIntoView());
    return true;
  };
}
export const removeLink: Command = (state, dispatch) => {
  const at = linkAt(state);
  if (!at) return false;
  if (dispatch) {
    const tr = state.tr.removeMark(at.from, at.to, at.mark);
    const style = linkStyle();
    restyle(tr, at.from, at.to, (r) => (style && kidVal(frag1(r), 'w:rStyle') === style ? setProp(r, 'w:rPr', 'w:rStyle', null) : r));
    dispatch(tr);
  }
  return true;
};
function restyle(tr: Transaction, from: number, to: number, f: (rpr: string) => string) {
  tr.doc.nodesBetween(from, to, (n, pos) => {
    if (!n.isText) return true;
    const [a, b] = [Math.max(pos, from), Math.min(pos + n.nodeSize, to)];
    const rpr = f(rprOf(n.marks));
    if (rpr) tr.addMark(a, b, M.run.create({ rpr }));
    else tr.removeMark(a, b, M.run);
    return false;
  });
}

// ---------------------------------------------------------------------------
// Tables

/** Width available for content at the cursor, in px. */
export function columnWidth(state: EditorState): number {
  const { $from } = state.selection;
  for (let d = $from.depth; d > 0; d--) {
    const n = $from.node(d);
    if (n.type === N.table_cell && n.attrs.colwidth) return Math.max(60, n.attrs.colwidth.reduce((a: number, b: number) => a + b, 0) - 15);
  }
  return ctx.page.w - ctx.page.left - ctx.page.right;
}

export const insertTable = (rows: number, cols: number): Command => (state, dispatch) => {
  const { $from } = state.selection;
  if (!$from.parent.isTextblock) return false;
  if (!dispatch) return true;
  const w = Math.floor(columnWidth(state) / cols);
  const style = [...ctx.styles.styles.values()].find((s) => s.type === 'table' && s.name.toLowerCase() === 'table grid')?.id;
  const cell = () => N.table_cell.create({ colwidth: [w] }, N.paragraph.create());
  const row = () => N.table_row.create(null, Array.from({ length: cols }, cell));
  const borders = el('w:tblBorders', {}, ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => el(`w:${s}`, { 'w:val': 'single', 'w:sz': 4, 'w:space': 0, 'w:color': 'auto' })));
  const tblpr = toXml(el('w:tblPr', {}, [
    ...(style ? [el('w:tblStyle', { 'w:val': style })] : []),
    el('w:tblW', { 'w:w': w * cols * 15, 'w:type': 'dxa' }),
    ...(style ? [] : [borders]),
    el('w:tblLook', { 'w:val': '04A0', 'w:firstRow': 1, 'w:lastRow': 0, 'w:firstColumn': 1, 'w:lastColumn': 0, 'w:noHBand': 0, 'w:noVBand': 1 }),
  ]));
  const table = N.table.create({ tblpr }, Array.from({ length: rows }, row));
  const tr = state.tr;
  let pos: number;
  if (!$from.parent.childCount) {
    // Goes in front of the empty paragraph, which stays as the line after the table.
    pos = $from.before();
  } else {
    pos = $from.after();
    const next = tr.doc.resolve(pos).nodeAfter;
    if (next?.type !== N.paragraph) tr.insert(pos, N.paragraph.create());
  }
  tr.insert(pos, table);
  dispatch(tr.setSelection(TextSelection.create(tr.doc, pos + 4)).scrollIntoView());
  return true;
};

interface Slot { cell: PMNode; row: number; col: number }
const slotsOf = (table: PMNode): Slot[] => {
  const map = TableMap.get(table);
  const out: Slot[] = [];
  let pos = 0;
  table.forEach((row, _o, r) => {
    row.forEach((cell, off) => out.push({ cell, row: r, col: map.findCell(pos + 1 + off).left }));
    pos += row.nodeSize;
  });
  return out;
};
const rebuild = (table: PMNode, rows: { attrs: PMNode['attrs']; slots: Slot[] }[]) =>
  table.type.create(table.attrs, rows.map((r) => N.table_row.create(r.attrs, r.slots.sort((a, b) => a.col - b.col).map((s) => s.cell))));

function blankCell(like: PMNode, attrs: Record<string, unknown>): PMNode {
  const p = like.firstChild?.type === N.paragraph ? setProp(setProp(like.firstChild.attrs.ppr, 'w:pPr', 'w:sectPr', null), 'w:pPr', 'w:pageBreakBefore', null) : '';
  return N.table_cell.create({ ...like.attrs, cont: null, wrap: '', before: '', tail: '', rowspan: 1, ...attrs }, N.paragraph.create({ ppr: p }));
}
function swapTable(state: EditorState, dispatch: (tr: Transaction) => void, table: PMNode, tablePos: number, next: PMNode, row: number, col: number) {
  const tr = state.tr.replaceWith(tablePos, tablePos + table.nodeSize, next);
  const map = TableMap.get(next);
  const cell = map.map[Math.min(row, map.height - 1) * map.width + Math.min(col, map.width - 1)];
  dispatch(tr.setSelection(TextSelection.near(tr.doc.resolve(tablePos + 1 + cell + 1))).scrollIntoView());
}

export const addRow = (after: boolean, toFirstCell = false): Command => (state, dispatch) => {
  if (!isInTable(state)) return false;
  if (!dispatch) return true;
  const { table, tableStart, top, bottom, left } = selectedRect(state);
  const at = after ? bottom : top; // index of the new row
  const ref = after ? bottom - 1 : top;
  const slots = slotsOf(table);
  const fresh: Slot[] = [];
  const out = slots.map((s) => {
    const end = s.row + s.cell.attrs.rowspan;
    if (s.row > ref || end <= ref) return s;
    if (s.row < at && end > at) {
      const cont = [...(s.cell.attrs.cont ?? [])];
      cont.splice(at - s.row - 1, 0, null);
      return { ...s, cell: s.cell.type.create({ ...s.cell.attrs, rowspan: s.cell.attrs.rowspan + 1, cont }, s.cell.content) };
    }
    fresh.push({ cell: blankCell(s.cell, {}), row: at, col: s.col });
    return s;
  });
  const rows: { attrs: PMNode['attrs']; slots: Slot[] }[] = [];
  table.forEach((r, _o, i) => rows.push({ attrs: r.attrs, slots: out.filter((s) => s.row === i) }));
  const refRow = table.child(ref).attrs;
  const pre = frag(refRow.pre)
    .map((e) => (e.n === 'w:trPr' ? { ...e, c: kids(e).filter((c) => !/^w:(tblHeader|cnfStyle|ins|del|trPrChange)$/.test(c.n)) } : e))
    .filter((e) => e.c.length);
  rows.splice(at, 0, { attrs: { ...refRow, pre: pre.map(toXml).join(''), attrs: '', wrap: '', before: '' }, slots: fresh });
  swapTable(state, dispatch, table, tableStart - 1, rebuild(table, rows), at, toFirstCell ? 0 : left);
  return true;
};

export const addColumn = (after: boolean): Command => (state, dispatch) => {
  if (!isInTable(state)) return false;
  if (!dispatch) return true;
  const { table, tableStart, left, right, top } = selectedRect(state);
  const at = after ? right : left;
  const ref = after ? right - 1 : left;
  const slots = slotsOf(table);
  const width = (s: Slot, c: number): number => s.cell.attrs.colwidth?.[c - s.col] ?? 0;
  const refW = slots.map((s) => (s.col <= ref && s.col + s.cell.attrs.colspan > ref ? width(s, ref) : 0)).find((w) => w > 0) ?? 0;
  const map = TableMap.get(table);
  const widths = Array.from({ length: map.width }, (_, c) => slots.map((s) => (s.col <= c && s.col + s.cell.attrs.colspan > c ? width(s, c) : 0)).find((w) => w > 0) ?? 0);
  const total = widths.reduce((a, b) => a + b, 0);
  const scale = total && refW ? total / (total + refW) : 1; // the table keeps its width
  const fresh: Slot[] = [];
  const out = slots.map((s): Slot => {
    const end = s.col + s.cell.attrs.colspan;
    let { colspan, colwidth } = s.cell.attrs;
    if (s.col <= ref && end > ref && !(s.col < at && end > at)) {
      fresh.push({ cell: blankCell(s.cell, { colspan: 1, rowspan: s.cell.attrs.rowspan, colwidth: refW ? [refW * scale] : null }), row: s.row, col: at });
    }
    if (s.col < at && end > at) {
      colspan++;
      if (colwidth) (colwidth = [...colwidth]).splice(at - s.col, 0, refW);
    }
    if (colwidth) colwidth = colwidth.map((w: number) => w * scale);
    return { ...s, col: s.col >= at ? s.col + 1 : s.col, cell: s.cell.type.create({ ...s.cell.attrs, colspan, colwidth }, s.cell.content) };
  });
  const all = [...out, ...fresh];
  const rows: { attrs: PMNode['attrs']; slots: Slot[] }[] = [];
  table.forEach((r, _o, i) => rows.push({ attrs: r.attrs, slots: all.filter((s) => s.row === i) }));
  swapTable(state, dispatch, table, tableStart - 1, rebuild(table, rows), top, at);
  return true;
};

/** Runs a row/column deletion and leaves the cursor in the nearest remaining cell. */
export const stayInTable = (cmd: Command): Command => (state, dispatch, view) => {
  if (!isInTable(state)) return false;
  const { tableStart, top, left } = selectedRect(state);
  return cmd(state, dispatch && ((tr) => {
    const table = tr.doc.nodeAt(tableStart - 1);
    if (table?.type === N.table) {
      const map = TableMap.get(table);
      const cell = map.map[Math.min(top, map.height - 1) * map.width + Math.min(left, map.width - 1)];
      tr.setSelection(TextSelection.near(tr.doc.resolve(tableStart + cell + 1)));
    }
    dispatch(tr);
  }), view);
};

export const deleteTable: Command = (state, dispatch) => {
  if (!isInTable(state)) return false;
  const { table, tableStart } = selectedRect(state);
  if (dispatch) {
    const tr = state.tr;
    const [from, to] = [tableStart - 1, tableStart - 1 + table.nodeSize];
    if (tr.doc.resolve(from).parent.childCount === 1) tr.replaceWith(from, to, N.paragraph.create());
    else tr.delete(from, to);
    dispatch(tr.setSelection(TextSelection.near(tr.doc.resolve(Math.min(from, tr.doc.content.size)))).scrollIntoView());
  }
  return true;
};

/** Background colour of the selected cells. */
export const shadeCells = (hex: string | null): Command => (state, dispatch) => {
  if (!isInTable(state)) return false;
  if (dispatch) {
    const tr = state.tr;
    const { map, table, tableStart, top, bottom, left, right } = selectedRect(state);
    for (const pos of map.cellsInRect({ top, bottom, left, right })) {
      const cell = table.nodeAt(pos)!;
      tr.setNodeAttribute(tableStart + pos, 'tcpr', setProp(cell.attrs.tcpr, 'w:tcPr', 'w:shd', hex ? el('w:shd', { 'w:val': 'clear', 'w:color': 'auto', 'w:fill': hex }) : null));
    }
    dispatch(tr);
  }
  return true;
};
