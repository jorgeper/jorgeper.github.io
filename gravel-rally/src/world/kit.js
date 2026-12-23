// Building blocks for everything that is made rather than grown: boards, beams, walls, roofs, towers and rough rock,
// gathered into one mesh per landmark. uv runs in metres; every corner has a colour, a texture layer and a light of its own.
import * as THREE from 'three';

export const L = { DARK: 0, BOARD: 1, SHINGLE: 2, STONE: 3, IRON: 4, BLOCK: 5, PLAIN: 9, ROCK: 15, SAND: 19 };       // from 10 up: rock, taken from the ground scans
const V = (x, y, z) => new THREE.Vector3(x, y, z);

export class Kit {
  constructor() { this.P = []; this.N = []; this.UV = []; this.C = []; this.L = []; this.I = []; this.M = new THREE.Matrix4(); this.Q = new THREE.Matrix3(); this.ao = null; this.glow = 0; this.dark = 0; }
  /** Everything after this is placed by m. */
  at(m) { this.M.copy(m); this.Q.setFromMatrix4(m); return this; }
  place(x, y, z, yaw = 0, pitch = 0, roll = 0) { return this.at(new THREE.Matrix4().makeRotationFromEuler(new THREE.Euler(pitch, yaw, roll, 'YXZ')).setPosition(x, y, z)); }
  v(p, n, u, w, c, layer, glow = this.glow, dark = this.dark) {
    const k = this.ao ? this.ao(p) : 1, q = p.clone().applyMatrix4(this.M), m = n.clone().applyMatrix3(this.Q).normalize(); this.P.push(q.x, q.y, q.z); this.N.push(m.x, m.y, m.z); this.UV.push(u, w); this.C.push(c[0] * k, c[1] * k, c[2] * k); this.L.push(layer, glow, dark); return this.P.length / 3 - 1;
  }
  /** Four corners, anticlockwise seen from outside. u runs from a to b. */
  quad(a, b, c, d, layer, col, { u0 = 0, v0 = 0, turn = false } = {}) {
    const n = b.clone().sub(a).cross(d.clone().sub(a)); if (n.lengthSq() < 1e-12) n.copy(c).sub(b).cross(a.clone().sub(b)); n.normalize(); const w = b.distanceTo(a), h = d.distanceTo(a), w2 = c.distanceTo(d), uv = [[0, 0], [w, 0], [w2 + (w - w2) / 2, h], [(w - w2) / 2, h]], i = this.P.length / 3;
    [a, b, c, d].forEach((p, k) => { const [x, y] = uv[k]; turn ? this.v(p, n, y + v0, x + u0, col, layer) : this.v(p, n, x + u0, y + v0, col, layer); }); this.I.push(i, i + 1, i + 2, i, i + 2, i + 3);
  }
  tri(a, b, c, layer, col) { const n = b.clone().sub(a).cross(c.clone().sub(a)).normalize(), e = b.clone().sub(a).normalize(), f = n.clone().cross(e), i = this.P.length / 3; for (const p of [a, b, c]) { const d = p.clone().sub(a); this.v(p, n, d.dot(e), d.dot(f), col, layer); } this.I.push(i, i + 1, i + 2); }
  /** A box by its middle. turn: grain runs along the longest side when that is upright. */
  box(x, y, z, w, h, d, layer, col, { turn = false, skip = '', shift = 0 } = {}) {
    const a = x - w / 2, b = x + w / 2, c = y - h / 2, e = y + h / 2, f = z - d / 2, g = z + d / 2, o = { turn, u0: shift, v0: shift * 0.37 }, q = (n, ...p) => { if (!skip.includes(n)) this.quad(...p, layer, col, o); };
    q('f', V(a, c, g), V(b, c, g), V(b, e, g), V(a, e, g)); q('b', V(b, c, f), V(a, c, f), V(a, e, f), V(b, e, f)); q('r', V(b, c, g), V(b, c, f), V(b, e, f), V(b, e, g)); q('l', V(a, c, f), V(a, c, g), V(a, e, g), V(a, e, f)); q('t', V(a, e, g), V(b, e, g), V(b, e, f), V(a, e, f)); q('u', V(a, c, f), V(b, c, f), V(b, c, g), V(a, c, g));
  }
  /** A squared beam from p to q, t thick (and w wide). */
  beam(p, q, t, layer, col, w = t) {
    const d = q.clone().sub(p), l = d.length(), M0 = this.M.clone(), z = d.normalize(), x = Math.abs(z.y) > 0.98 ? V(1, 0, 0) : V(0, 1, 0).cross(z).normalize(), y = z.clone().cross(x); const m = new THREE.Matrix4().makeBasis(x, y, z).setPosition((p.x + q.x) / 2, (p.y + q.y) / 2, (p.z + q.z) / 2), ao = this.ao; this.ao = ao ? (r) => ao(r.clone().applyMatrix4(m)) : null; this.at(M0.clone().multiply(m)); this.box(0, 0, 0, w, t, l, layer, col, { turn: true, shift: (p.x * 3.1 + p.z * 1.7) % 7 }); this.at(M0); this.ao = ao;
  }
  /** A round post, column or tower from y0 to y1. rows: how many bands, bump: (angle, y) -> push outwards. */
  tube(x, z, y0, y1, r0, r1, seg, layer, col, { cap = true, rows = 1, bump = null, inward = false } = {}) {
    const i0 = this.P.length / 3; for (let j = 0; j <= rows; j++) for (let i = 0; i <= seg; i++) { const a = (i / seg) * Math.PI * 2, y = y0 + ((y1 - y0) * j) / rows, r = r0 + ((r1 - r0) * j) / rows + (bump ? bump(a, y) : 0), s = inward ? -1 : 1; this.v(V(x + Math.sin(a) * r, y, z + Math.cos(a) * r), V(Math.sin(a) * s, ((r0 - r1) / (y1 - y0)) * s, Math.cos(a) * s), (i / seg) * Math.PI * 2 * Math.max(r0, 0.3), y - y0, col, layer); }
    for (let j = 0; j < rows; j++) for (let i = 0; i < seg; i++) { const a = i0 + j * (seg + 1) + i, b = a + 1, c = a + seg + 1, d = c + 1; inward ? this.I.push(a, c, b, b, c, d) : this.I.push(a, b, c, b, d, c); }
    if (cap) { const n = V(0, 1, 0), c = this.v(V(x, y1, z), n, 0, 0, col, layer), s = this.P.length / 3; for (let i = 0; i <= seg; i++) { const a = (i / seg) * Math.PI * 2; this.v(V(x + Math.sin(a) * r1, y1, z + Math.cos(a) * r1), n, Math.sin(a) * r1, Math.cos(a) * r1, col, layer); } for (let i = 0; i < seg; i++) this.I.push(c, s + i, s + i + 1); }
  }
  /** A sheet of rows x cols points: f(i, j) gives {p, c, glow, dark}. Its normals come from its shape. flip turns it inside out. */
  sheet(cols, rows, f, layer, col, flip = false) {
    const pts = []; for (let j = 0; j <= rows; j++) for (let i = 0; i <= cols; i++) pts.push(f(i, j)); const w = cols + 1, i0 = this.P.length / 3, X = V(0, 0, 0), Y = V(0, 0, 0);
    for (let j = 0; j <= rows; j++) for (let i = 0; i <= cols; i++) { const at = (a, b) => pts[Math.min(rows, Math.max(0, b)) * w + Math.min(cols, Math.max(0, a))].p, o = pts[j * w + i]; X.copy(at(i + 1, j)).sub(at(i - 1, j)); Y.copy(at(i, j + 1)).sub(at(i, j - 1)); const n = X.clone().cross(Y); if (flip) n.negate(); n.normalize(); this.v(o.p, n, o.u ?? i, o.v ?? j, o.c || col, layer, o.glow ?? this.glow, o.dark ?? this.dark); }
    for (let j = 0; j < rows; j++) for (let i = 0; i < cols; i++) { const a = i0 + j * w + i, b = a + 1, c = a + w, d = c + 1; flip ? this.I.push(a, c, b, b, c, d) : this.I.push(a, b, c, b, d, c); }
  }
  geometry() {
    const g = new THREE.BufferGeometry(), F = (a) => new Float32Array(a); g.setAttribute('position', new THREE.BufferAttribute(F(this.P), 3)); g.setAttribute('normal', new THREE.BufferAttribute(F(this.N), 3)); g.setAttribute('uv', new THREE.BufferAttribute(F(this.UV), 2)); g.setAttribute('color', new THREE.BufferAttribute(F(this.C), 3)); g.setAttribute('aLay', new THREE.BufferAttribute(F(this.L), 3));
    g.setIndex(this.P.length / 3 > 65535 ? new THREE.BufferAttribute(new Uint32Array(this.I), 1) : new THREE.BufferAttribute(new Uint16Array(this.I), 1)); g.computeBoundingSphere(); return g;
  }
}
