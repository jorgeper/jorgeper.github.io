// Turns the road ahead into pace notes: icons for the screen and calls for the co-driver.
import { lerp } from '../core/util.js';

export const COLOR = { 1: '#ff4b3a', 2: '#ff6a35', 3: '#ffa22e', 4: '#ffd23c', 5: '#a9dd5b', 6: '#63d38a' };
const R = { 1: 9, 2: 14, 3: 20, 4: 28, 5: 42, 6: 64 }, A = { 1: 175, 2: 122, 3: 88, 4: 60, 5: 40, 6: 24 };

export function arrow(grade, dir) {
  const pts = [[0, 0], [0, -26]]; let x = 0, y = -26, h = 0; const n = 24, th = (A[grade] * Math.PI) / 180, r = R[grade] * (grade < 3 ? 1.15 : 1), len = Math.min(th * r, 44), st = th / n; for (let i = 0; i < n; i++) { h += st; const d = len / n; x += Math.sin(h) * d; y -= Math.cos(h) * d; pts.push([x, y]); } const end = grade <= 1 ? 13 : 8; x += Math.sin(h) * end; y -= Math.cos(h) * end; pts.push([x, y]);
  const w = 11, hx = Math.sin(h), hy = -Math.cos(h), tip = [x + hx * 14, y + hy * 14], a = [x - hy * w, y + hx * w], b = [x + hy * w, y - hx * w], all = [...pts, tip, a, b], xs = all.map((p) => p[0]), ys = all.map((p) => p[1]), x0 = Math.min(...xs), x1 = Math.max(...xs), y0 = Math.min(...ys), y1 = Math.max(...ys), s = 76 / Math.max(x1 - x0, y1 - y0, 50), cx = (x0 + x1) / 2, cy = (y0 + y1) / 2, m = (p) => `${(50 - dir * (p[0] - cx) * s).toFixed(1)},${(50 + (p[1] - cy) * s).toFixed(1)}`;
  return `<svg viewBox="0 0 100 100" aria-hidden="true"><polyline points="${pts.map(m).join(' ')}" fill="none" stroke="currentColor" stroke-width="${(9.5 * s).toFixed(1)}" stroke-linejoin="round"/><polygon points="${[tip, a, b].map(m).join(' ')}" fill="currentColor"/></svg>`;
}
const GLYPH = {
  jump: '<svg viewBox="0 0 100 100"><path d="M8 78 L46 52 L46 78 Z" fill="currentColor"/><path d="M50 40 Q70 22 90 46" fill="none" stroke="currentColor" stroke-width="8"/><path d="M96 34 L92 58 L74 46 Z" fill="currentColor"/></svg>',
  crest: '<svg viewBox="0 0 100 100"><path d="M6 72 Q50 14 94 72" fill="none" stroke="currentColor" stroke-width="10"/></svg>',
  mud: '<svg viewBox="0 0 100 100"><path d="M8 74 Q28 56 50 68 T92 70 L92 84 L8 84 Z" fill="currentColor"/><circle cx="30" cy="42" r="7" fill="currentColor"/><circle cx="52" cy="26" r="9" fill="currentColor"/><circle cx="73" cy="44" r="6" fill="currentColor"/></svg>',
  bumps: '<svg viewBox="0 0 100 100"><path d="M4 68 Q16 34 28 68 Q40 34 52 68 Q64 34 76 68 Q86 40 96 66" fill="none" stroke="currentColor" stroke-width="9" stroke-linejoin="round"/></svg>',
  ford: '<svg viewBox="0 0 100 100"><g fill="none" stroke="currentColor" stroke-width="8"><path d="M8 48 Q22 34 36 48 T64 48 T92 48"/><path d="M8 72 Q22 58 36 72 T64 72 T92 72"/></g></svg>',
};

export class Notes {
  constructor(land) { this.land = land; this.list = []; this.seen = -1; this.called = new Set(); }
  reset(s) { this.list = []; this.seen = s; this.called.clear(); }
  update(s, speed) {
    const road = this.land.road, add = [];
    for (const c of road.corners) if (c.s > this.seen && c.s < s + 900 && c.grade <= 6 && c.angle > 0.16) add.push({ s: c.s, end: c.end, type: 'corner', grade: c.grade, dir: c.dir, mod: c.long ? 'long' : /tight/.test(c.mod) ? 'tight' : /open/.test(c.mod) ? 'open' : '' });
    for (const f of road.features) if (f.s > this.seen && f.s < s + 900) add.push({ s: f.s - (f.w || 8), end: f.s + (f.w || 8), type: f.type, big: f.amp > 1 });
    if (add.length) { add.sort((a, b) => a.s - b.s); this.list.push(...add); this.list.sort((a, b) => a.s - b.s); this.seen = s + 900; } else this.seen = Math.max(this.seen, s + 899);
    while (this.list.length && this.list[0].end < s + 1) this.list.shift();
    const lead = lerp(34, 40, 0) + speed * 3.1; let say = null;
    for (let i = 0; i < this.list.length && i < 4; i++) { const n = this.list[i]; if (this.called.has(n) || n.s - s > lead || n.s < s - 4) continue; this.called.add(n); const k = [this.key(n)], nx = this.list[i + 1]; if (nx && !this.called.has(nx)) { const gap = nx.s - n.end; if (gap < 32) { k.push('into', this.key(nx)); this.called.add(nx); } else { const d = [50, 80, 100, 150, 200, 300].reduce((a, b) => (Math.abs(b - gap) < Math.abs(a - gap) ? b : a)); if (gap > 44) k.push('d' + d); } } say = k; break; }
    return say;
  }
  key(n) { return n.type === 'corner' ? (n.dir > 0 ? 'L' : 'R') + n.grade + n.mod : n.type === 'jump' ? (n.big ? 'bigjump' : 'jump') : n.type; }
  static icon(n) { return n.type === 'corner' ? { svg: arrow(n.grade, n.dir), col: COLOR[n.grade], txt: n.grade === 1 ? 'Hairpin' : String(n.grade), sub: { long: 'long', tight: 'tightens', open: 'opens', '': '' }[n.mod] } : { svg: GLYPH[n.type], col: n.type === 'ford' ? '#7cc7f2' : n.type === 'mud' ? '#d9a066' : '#fff', txt: { jump: 'Jump', crest: 'Crest', ford: 'Water', mud: 'Mud', bumps: 'Bumps' }[n.type], sub: '' }; }
}
