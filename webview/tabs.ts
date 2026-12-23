// Tab stops. A tab is an inline box whose width depends on where it starts, so
// widths are measured and set after each change to a paragraph that has tabs.
import { twips } from '../src/shared/props';
import { kids } from '../src/shared/xml';
import { ctx } from './context';

const queue = new Set<HTMLElement>();
let scheduled = 0;

/** Lays out the paragraph around `el`, or with `all`, every paragraph inside it. */
export function queueTabs(el: HTMLElement, all = false) {
  if (all) el.querySelectorAll<HTMLElement>('.tab').forEach((t) => queue.add(t));
  else queue.add(el);
  if (!scheduled) scheduled = requestAnimationFrame(run);
}

function run() {
  scheduled = 0;
  const paras = new Set<HTMLElement>();
  for (const el of queue) {
    const p = el.closest<HTMLElement>('[data-ppr]');
    if (p?.isConnected) paras.add(p);
  }
  queue.clear();
  for (const p of paras) layout(p);
}

const TW = 1 / 15; // twips → px

function layout(p: HTMLElement) {
  const tabs = [...p.querySelectorAll<HTMLElement>('.tab')].filter((t) => t.closest('[data-ppr]') === p);
  if (!tabs.length) return;
  const ppr = p.dataset.ppr!.trim();
  const box = p.getBoundingClientRect();
  if (!box.width) return;
  const zoom = box.width / p.offsetWidth || 1;
  const cs = getComputedStyle(p);
  const il = parseFloat(cs.marginLeft) || 0;
  const pad = parseFloat(cs.paddingLeft) || 0;
  const origin = box.left / zoom - il + pad;
  const right = box.right / zoom - origin;
  const stops = kids(ctx.styles.paraProps(ppr)['w:tabs'])
    .filter((t) => t.a['w:val'] !== 'clear' && t.a['w:val'] !== 'bar')
    .map((t) => ({ x: (twips(t.a['w:pos']) ?? 0) * TW, kind: t.a['w:val'] ?? 'left', leader: t.a['w:leader'] ?? '' }));
  if (parseFloat(cs.textIndent) < 0) stops.push({ x: il, kind: 'left', leader: '' });
  stops.sort((a, b) => a.x - b.x);
  const step = Math.max(8, ctx.styles.defaultTab * TW);

  for (const t of tabs) t.style.width = '0px';
  tabs.forEach((tab, i) => {
    const x = tab.getBoundingClientRect().left / zoom - origin;
    const stop = stops.find((s) => s.x > x + 0.5) ?? { x: (Math.floor((x + 0.5) / step) + 1) * step, kind: 'left', leader: '' };
    let w = stop.x - x;
    if (stop.kind !== 'left' && stop.kind !== 'num' && stop.kind !== 'start') {
      const after = widthAfter(p, tab, tabs[i + 1], stop.kind === 'decimal') / zoom;
      w -= stop.kind === 'center' ? after / 2 : after;
      // A right tab at (or past) the margin must not push its text onto the next line.
      w = Math.min(w, right - x - after - 0.75);
    }
    tab.style.width = `${Math.max(1, Math.min(w, Math.max(1, right - x)))}px`;
    tab.className = `tab${stop.leader && stop.leader !== 'none' ? ` leader-${stop.leader}` : ''}`;
  });
}

function widthAfter(p: HTMLElement, tab: HTMLElement, next: HTMLElement | undefined, decimal: boolean): number {
  const r = document.createRange();
  r.setStartAfter(tab);
  if (next) r.setEndBefore(next);
  else r.setEndAfter(p.lastChild!);
  if (decimal) {
    const s = r.toString();
    const dot = s.search(/[.,]\d*\D*$/);
    if (dot >= 0) {
      let left = dot;
      const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      for (let n = walk.nextNode(); n; n = walk.nextNode()) {
        if (!r.intersectsNode(n) || tab.contains(n)) continue;
        if (left <= n.textContent!.length) {
          r.setEnd(n, left);
          break;
        }
        left -= n.textContent!.length;
      }
    }
  }
  const rects = [...r.getClientRects()].filter((q) => q.width > 0);
  if (!rects.length) return 0;
  const line = rects.filter((q) => Math.abs(q.bottom - rects[0].bottom) < rects[0].height);
  return Math.max(...line.map((q) => q.right)) - Math.min(...line.map((q) => q.left));
}
