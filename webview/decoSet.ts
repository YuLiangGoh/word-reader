// ProseMirror looks through every decoration of a parent once per child, which
// makes typing in a document with thousands of paragraphs slow. The layout has
// one decoration per paragraph at most, always covering whole nodes, so both
// building the set and finding a child's part of it can be done in order.
import type { Node as PMNode } from 'prosemirror-model';
import { DecorationSet, type Decoration } from 'prosemirror-view';

/** The parts of DecorationSet that its type declarations leave out. */
interface RawSet {
  local: Decoration[];
  children: (number | RawSet)[];
  forChild(offset: number, node: PMNode): RawSet;
}
type RawDeco = Decoration & { copy(from: number, to: number): Decoration };
const RawDecorationSet = DecorationSet as unknown as { new (local: Decoration[], children: (number | RawSet)[]): RawSet; empty: RawSet };

const byPos = (a: Decoration, b: Decoration) => a.from - b.from || a.to - b.to;

/** Same result as `DecorationSet.create`, for node and widget decorations. */
export function createSet(doc: PMNode, decos: Decoration[]): DecorationSet {
  const sorted = [...decos].sort(byPos);
  const local: Decoration[] = [];
  const children: (number | RawSet)[] = [];
  let i = 0;
  doc.forEach((child, start) => {
    const end = start + child.nodeSize;
    const inside: Decoration[] = [];
    for (; i < sorted.length && sorted[i].from < end; i++) {
      const d = sorted[i];
      if (d.from > start && d.to < end) inside.push((d as RawDeco).copy(d.from - start - 1, d.to - start - 1));
      else local.push(d);
    }
    if (inside.length) children.push(start, end, DecorationSet.create(child, inside) as unknown as RawSet);
  });
  local.push(...sorted.slice(i));
  return new RawDecorationSet(local, children) as unknown as DecorationSet;
}

/** Makes `forChild` a binary search. Only for sets without inline decorations. */
export function quick(set: DecorationSet): DecorationSet {
  const raw = set as unknown as RawSet;
  if (raw === RawDecorationSet.empty || Object.hasOwn(raw, 'forChild')) return set;
  raw.forChild = (offset, node) => {
    if (node.isLeaf) return RawDecorationSet.empty;
    const c = raw.children;
    let lo = 0;
    let hi = c.length / 3;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((c[mid * 3] as number) < offset) lo = mid + 1;
      else hi = mid;
    }
    return c[lo * 3] === offset ? (quick(c[lo * 3 + 2] as unknown as DecorationSet) as unknown as RawSet) : RawDecorationSet.empty;
  };
  return set;
}
