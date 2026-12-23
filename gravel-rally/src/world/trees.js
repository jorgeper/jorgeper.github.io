// Trees that are grown rather than scanned: birches, tall pines, umbrella acacias and dead snags. They are built when the game
// loads, from a sheet of painted twigs, and photographed from eight sides for the distance like all the others.
import * as THREE from 'three';
import { clamp, lerp, rng, smoothstep } from '../core/util.js';

const V = (x = 0, y = 0, z = 0) => new THREE.Vector3(x, y, z), S = 1024, H = S / 2;
export const TWIGS = 20;      // the texture layer the painted twigs go to
/** half width, height, top and height in the sheet, scale, trunk radius: worked out when they are built. */
export const GROWN = [['birch0', 0, 512, 0.16], ['birch1', 512, 448, 0.13], ['pine0', 960, 512, 0.24], ['pine1', 1472, 384, 0.18], ['snag', 1856, 256, 0.20], ['acacia', 2112, 192, 0.24]], SHEET = [2048, 2304];

/** Four sprays on one sheet: birch, birch, pine needles, acacia. leaf: the scanned leaves they are made from. */
export function paintTwigs(leaf) {
  const c = new OffscreenCanvas(S, S), g = c.getContext('2d', { willReadFrequently: true }), src = new OffscreenCanvas(S, S), sg = src.getContext('2d'), R = rng(77); sg.putImageData(new ImageData(new Uint8ClampedArray(leaf), S, S), 0, 0); g.lineCap = 'round';
  // Three leaves in eight shades each, tinted once: a filter for every leaf would take seconds.
  const LEAF = [[51, 324, 265, 333], [70, 40, 200, 255], [327, 125, 180, 230]], tin = Array.from({ length: 24 }, (_, i) => { const q = LEAF[i % 3], h = 96, w = Math.round(q[2] * h / q[3]), t = new OffscreenCanvas(w, h), y = t.getContext('2d'); y.filter = `brightness(${(0.62 + 0.5 * R()).toFixed(2)}) hue-rotate(${(R() * 16 + 4) | 0}deg)`; y.imageSmoothingQuality = 'high'; y.drawImage(src, q[0], q[1], q[2], q[3], 0, 0, w, h); return t; });
  const one = (x, y, a, s) => { const t = tin[(R() * 24) | 0], k = s / t.height; g.save(); g.translate(x, y); g.rotate(a); g.drawImage(t, -t.width * k / 2, -s, t.width * k, s); g.restore(); };
  for (const ox of [0, H]) { // hanging twigs, tied on at the top
    const twig = (x, y, a, n, l) => { g.strokeStyle = '#3a2a20'; for (let i = 0; i < n; i++) { const w = 5 * (1 - i / n) + 1.5, x1 = x + Math.sin(a) * l, y1 = y + Math.cos(a) * l; g.lineWidth = w; g.beginPath(); g.moveTo(x, y); g.lineTo(x1, y1); g.stroke(); x = x1; y = y1; a += (R() - 0.5) * 0.3 - a * 0.12; const e = i / n; for (const s of [-1, 1]) if (R() < 0.94) one(clamp(x, ox + 44, ox + H - 44), Math.min(y, H - 74), Math.PI + s * (0.55 + R() * 0.85), 47 * (1.15 - 0.35 * e) * (0.7 + 0.5 * R())); } one(clamp(x, ox + 44, ox + H - 44), Math.min(y, H - 60), Math.PI + (R() - 0.5) * 0.4, 46); };
    twig(ox + H / 2, 6, 0.05, 17, 27); twig(ox + H / 2, 40, 0.8, 11, 25); twig(ox + H / 2, 55, -0.85, 11, 25); twig(ox + H / 2, 120, 0.7, 10, 24); twig(ox + H / 2, 150, -0.65, 10, 24); twig(ox + H / 2, 230, 0.55, 7, 24); twig(ox + H / 2, 250, -0.5, 7, 24);
  }
  { const x0 = H / 2; g.filter = 'none'; g.lineWidth = 9; g.strokeStyle = '#4a3524'; g.beginPath(); g.moveTo(x0, S - 4); g.lineTo(x0 + 6, H + 120); g.stroke(); // needles, all round the end of a twig
    for (let i = 0; i < 250; i++) { const u = R(), y = lerp(S - 40, H + 185, u), s = R() < 0.5 ? -1 : 1, a = s * (0.15 + R() * 1.0) * (1.05 - 0.45 * u), l = 96 + 74 * R(), k = R(); g.strokeStyle = `rgb(${(40 + 50 * k) | 0},${(54 + 50 * k) | 0},${(34 + 30 * k) | 0})`; g.lineWidth = 2.2 + 1.5 * R(); const X = clamp(x0 + Math.sin(a) * l, 6, H - 6); g.beginPath(); g.moveTo(x0 + 3, y); g.quadraticCurveTo(x0 + Math.sin(a) * l * 0.5, y - Math.cos(a) * l * 0.42, X, Math.max(H + 6, y - Math.cos(a) * l)); g.stroke(); } }
  { const x0 = H + H / 2, rib = (x, y, a, l, d) => { g.strokeStyle = '#5a4630'; g.lineWidth = d ? 2 : 5; g.beginPath(); g.moveTo(x, y); g.lineTo(x + Math.sin(a) * l, y - Math.cos(a) * l); g.stroke(); const n = d ? 11 : 7; for (let i = 1; i <= n; i++) { const u = i / n, px = x + Math.sin(a) * l * u, py = y - Math.cos(a) * l * u; for (const s of [-1, 1]) if (d) { const k = R(); g.fillStyle = `rgb(${(66 + 50 * k) | 0},${(84 + 52 * k) | 0},${(36 + 24 * k) | 0})`; g.beginPath(); g.ellipse(clamp(px + Math.sin(a + s * 1.1) * 10, H + 8, S - 8), clamp(py - Math.cos(a + s * 1.1) * 10, H + 8, S - 8), 6.2, 12.5, a + s * 1.0, 0, 7); g.fill(); } else rib(px, py, a + s * (1.05 - 0.4 * u), 150 * (1.1 - 0.5 * u) * (0.8 + 0.3 * R()), 1); } }; rib(x0, S - 6, 0.02, 400, 0); rib(x0, S - 60, 0.6, 210, 0); rib(x0, S - 60, -0.6, 210, 0); }
  return g.getImageData(0, 0, S, S).data;
}

/** Collects one tree: bark tubes and flat sprays. top, crown: used to shade it from the inside out. */
class Grow {
  constructor(seed) { this.R = rng(seed); this.P = []; this.N = []; this.UV = []; this.M = []; this.I = []; this.B = []; }
  r(a, b) { return a + (b - a) * this.R(); }
  v(p, n, ao, u, w, layer, flex, kind, ph) { this.P.push(p.x, p.y, p.z); const l = n.length() || 1; this.N.push((n.x / l) * 127, (n.y / l) * 127, (n.z / l) * 127, clamp(ao, 0, 1) * 127); this.UV.push(u, w); this.M.push(layer, clamp(flex, 0, 1) * 255, kind, ph * 255); return this.P.length / 3 - 1; }
  flex(p) { return clamp((p.y / this.top) ** 1.6 * 0.6 + Math.hypot(p.x, p.z) / 8 * 0.3, 0, 1); }
  tube(pts, rad, seg, layer, ao = 0.8) { const n = pts.length, A = V(), B = V(), D = V(); let i0 = 0; for (let j = 0; j < n; j++) { D.copy(pts[Math.min(n - 1, j + 1)]).sub(pts[Math.max(0, j - 1)]).normalize(); A.set(1, 0, 0); if (Math.abs(D.x) > 0.9) A.set(0, 0, 1); A.crossVectors(D, A).normalize(); B.crossVectors(D, A); for (let i = 0; i <= seg; i++) { const a = (i / seg) * 6.2832, nn = A.clone().multiplyScalar(Math.cos(a)).addScaledVector(B, Math.sin(a)), k = this.v(pts[j].clone().addScaledVector(nn, rad[j]), nn, ao, (i / seg) * Math.max(1, Math.round(rad[0] * 9)) * 0.5, pts[j].y * 0.45, layer, this.flex(pts[j]), 0, 0); if (!j && !i) i0 = k; } } for (let j = 0; j < n - 1; j++) for (let i = 0; i < seg; i++) { const a = i0 + j * (seg + 1) + i, b = a + 1, c = a + seg + 1, d = c + 1; this.I.push(a, b, c, b, d, c); } }
  /** One spray: from p along d, l long and w wide, turned by roll. t: which picture (0 to 3). down: it is tied on at the top. */
  spray(p, d, l, w, t, roll) { this.B.push([p.clone(), d.clone().normalize(), l, w, t, roll]); }
  /** Hang the sprays once the shape of the whole crown is known. */
  leaves(c, rx, ry, up = 0.4) {
    const s0 = V(), n = V(), o = V(), q = V(); for (const [p, d, l, w, t, roll] of this.B) {
      s0.set(d.z, 0, -d.x); if (s0.lengthSq() < 1e-3) s0.set(1, 0, 0); s0.normalize().applyAxisAngle(d, roll); n.crossVectors(s0, d); const u0 = (t & 1) * 0.5, v0 = t < 2 ? 0 : 0.5, ph = this.R(), id = []; for (const [a, b] of [[-1, 0], [1, 0], [1, 1], [-1, 1]]) {
        q.copy(p).addScaledVector(d, b * l).addScaledVector(s0, a * w * 0.5); o.set((q.x - c.x) / rx, (q.y - c.y) / ry, (q.z - c.z) / rx); const e = o.length(); o.y += up; o.normalize(); const sg = n.dot(o) < 0 ? -1 : 1; o.multiplyScalar(0.75).addScaledVector(n, sg * 0.4); id.push(this.v(q, o, 0.26 + 0.74 * clamp(e, 0, 1) ** 1.6, u0 + (a * 0.49 + 0.5) * 0.5, v0 + 0.5 * (t < 2 ? 0.01 + b * 0.98 : 0.99 - b * 0.98), TWIGS, this.flex(q) + b * 0.22, 1, ph)); }
      this.I.push(id[0], id[1], id[2], id[0], id[2], id[3]); }
  }
  geometry() { let w = 0, h = 0; for (let i = 0; i < this.P.length; i += 3) { w = Math.max(w, Math.hypot(this.P[i], this.P[i + 2])); h = Math.max(h, this.P[i + 1]); } const g = new THREE.InstancedBufferGeometry(); g.setAttribute('position', new THREE.BufferAttribute(new Float32Array(this.P), 3)); g.setAttribute('normal', new THREE.BufferAttribute(new Int8Array(this.N), 4, true)); g.setAttribute('uv', new THREE.BufferAttribute(new Float32Array(this.UV), 2)); g.setAttribute('aMisc', new THREE.BufferAttribute(new Uint8Array(this.M), 4)); g.setIndex(new THREE.BufferAttribute(new Uint16Array(this.I), 1)); return { g, w, h }; }
}

function birch(seed, two) {
  const G = new Grow(seed), H = G.top = two ? 10.5 : 14; for (const lean of two ? [0.9, -1.1] : [0.45]) {
    const h = H * (two && lean < 0 ? 0.86 : 1), az = G.r(0, 6), at = (t) => V(Math.sin(az) * lean * t ** 1.4 * 1.5 + 0.10 * Math.sin(t * 9 + seed), t * h - 0.15, Math.cos(az) * lean * t ** 1.4 * 1.5 + 0.10 * Math.cos(t * 7 + seed)), pts = [], rad = [], r0 = two ? 0.12 : 0.155; for (let i = 0; i <= 12; i++) { pts.push(at(i / 12)); rad.push(r0 * (1 - i / 12) ** 0.85 + 0.012 + (i === 0 ? 0.05 : 0)); } G.tube(pts, rad, 9, 4);
    const n = two ? 26 : 38; for (let i = 0; i < n; i++) { const t = lerp(two ? 0.30 : 0.27, 0.985, (i / (n - 1)) ** 0.92), a = i * 2.4 + G.r(-0.4, 0.4), len = (0.35 + 3.0 * (1 - t) ** 0.8 * smoothstep(0.12, 0.45, t)) * G.r(0.75, 1.15), P = [at(t)], Q = [0.03 * (len / 3) + 0.008]; let pit = G.r(0.75, 1.05); const m = 5; for (let j = 1; j <= m; j++) { const l = len / m; P.push(P[j - 1].clone().add(V(Math.sin(a) * Math.cos(pit) * l, Math.sin(pit) * l, Math.cos(a) * Math.cos(pit) * l))); Q.push(Q[0] * (1 - j / m) + 0.004); pit -= 0.34 * G.r(0.6, 1.4); } G.tube(P, Q, 4, 5, 0.6);
      const k = Math.max(3, Math.round(len / 0.21)); for (let j = 0; j < k; j++) { const u = lerp(0.22, 1, (j + G.R()) / k) * m, e = Math.min(m - 1, Math.floor(u)), p = P[e].clone().lerp(P[e + 1], u - e); for (let q = 0; q < 2; q++) { const b = a + G.r(-1.9, 1.9), o = G.r(0.15, 0.75); G.spray(p, V(Math.sin(b) * o, -1, Math.cos(b) * o), G.r(0.7, 1.15), G.r(0.7, 0.95), q, G.r(-1.5, 1.5)); } } } }
  G.leaves(V(0, H * 0.62, 0), 2.6, H * 0.42); return G.geometry();
}
function pine(seed, young) {
  const G = new Grow(seed), H = G.top = young ? 9.5 : 17, lean = G.r(-0.4, 0.4), at = (t) => V(lean * t * t * 1.6 + 0.12 * Math.sin(t * 6 + seed), t * H - 0.15, 0.10 * Math.sin(t * 8 + seed * 2)), pts = [], rad = [], r0 = young ? 0.17 : 0.24; for (let i = 0; i <= 12; i++) { pts.push(at(i / 12)); rad.push(r0 * (1 - i / 12) ** 0.7 + 0.02 + (i === 0 ? 0.07 : 0)); } G.tube(pts, rad, 10, 5);
  for (let i = 0; i < (young ? 3 : 9); i++) { const t = G.r(0.18, 0.5), a = G.r(0, 6), l = G.r(0.3, 1.1), p = at(t); G.tube([p, p.clone().add(V(Math.sin(a) * l, -0.1 * l, Math.cos(a) * l))], [0.028, 0.008], 4, 5, 0.7); }
  const n = young ? 30 : 34, lo = young ? 0.24 : 0.52; for (let i = 0; i < n; i++) { const f = i / (n - 1), t = lerp(lo, 0.985, f), a = i * 2.4 + G.r(-0.5, 0.5), len = (young ? 2.3 * (1 - f) ** 0.7 + 0.35 : 3.1 * Math.sqrt(Math.max(0, 1 - (1.25 * f - 0.28) ** 2)) + 0.3) * G.r(0.6, 1.15), P = [at(t)], Q = [0.05 * (len / 3) + 0.012]; let pit = lerp(0.05, 0.75, f) + G.r(-0.2, 0.2); const m = 4; for (let j = 1; j <= m; j++) { const l = len / m; P.push(P[j - 1].clone().add(V(Math.sin(a) * Math.cos(pit) * l, Math.sin(pit) * l, Math.cos(a) * Math.cos(pit) * l))); Q.push(Q[0] * (1 - j / m) + 0.008); pit += 0.13 * G.r(0, 1.6); } G.tube(P, Q, 5, 5, 0.6);
    const k = Math.max(2, Math.round(len / 0.42)); for (let j = 0; j < k; j++) { const u = lerp(young ? 0.2 : 0.38, 1, (j + 0.5) / k) * m, e = Math.min(m - 1, Math.floor(u)), p = P[e].clone().lerp(P[e + 1], u - e); p.add(V(G.r(-0.25, 0.25), G.r(0, 0.2), G.r(-0.25, 0.25))); const c = j === k - 1 ? 14 : 12; for (let q = 0; q < c; q++) { const b = a + G.r(-2.0, 2.0), y = G.r(-0.12, 1.15); G.spray(p, V(Math.sin(b), y, Math.cos(b)), G.r(0.42, 0.72), G.r(0.40, 0.62), 2, G.r(-1.5, 1.5)); } } }
  G.leaves(V(lean, H * (young ? 0.6 : 0.78), 0), young ? 2.0 : 2.9, H * (young ? 0.42 : 0.26), 0.5); return G.geometry();
}
function snag(seed) {
  const G = new Grow(seed), H = G.top = 8.6, at = (t) => V(0.5 * t * t + 0.12 * Math.sin(t * 7), t * H - 0.15, 0.16 * Math.sin(t * 5 + 1)), pts = [], rad = []; for (let i = 0; i <= 10; i++) { pts.push(at(i / 10)); rad.push(0.21 * (1 - i / 10) ** 0.6 + (i === 10 ? 0.01 : 0.045) + (i === 0 ? 0.09 : 0)); } G.tube(pts, rad, 9, 11, 0.9);
  const limb = (p, a, pit, l, r, d) => { const P = [p], Q = [r], m = 5; for (let j = 1; j <= m; j++) { P.push(P[j - 1].clone().add(V(Math.sin(a) * Math.cos(pit), Math.sin(pit), Math.cos(a) * Math.cos(pit)).multiplyScalar(l / m))); Q.push(r * (1 - j / m) + 0.006); pit += G.r(-0.35, 0.4); a += G.r(-0.4, 0.4); if (d && j > 1 && G.R() < 0.75) limb(P[j], a + G.r(0.5, 1.2) * (G.R() < 0.5 ? 1 : -1), pit + G.r(-0.3, 0.5), l * G.r(0.3, 0.55), Q[j] * 0.7, d - 1); } G.tube(P, Q, d > 1 ? 5 : 4, 11, 0.85); };
  for (let i = 0; i < 11; i++) limb(at(lerp(0.28, 0.95, i / 10)), i * 2.4 + G.r(-0.4, 0.4), G.r(0.15, 0.8), G.r(0.9, 2.6) * (1 - 0.045 * i), 0.055, 2); return G.geometry();
}
function acacia(seed) {
  const G = new Grow(seed), H = G.top = 5.4, fork = V(0.15, 1.5, 0.05); G.tube([V(0, -0.2, 0), V(0.05, 0.6, 0.02), fork], [0.30, 0.22, 0.20], 10, 11, 0.8);
  for (let i = 0; i < 7; i++) { const a = i * 0.8976 + G.r(-0.25, 0.25), reach = G.r(2.0, 3.3) * (i === 6 ? 0.25 : 1), P = [fork.clone()], Q = [0.115], m = 6; for (let j = 1; j <= m; j++) { const u = j / m; P.push(V(fork.x + Math.sin(a) * reach * u ** 1.25 + G.r(-0.12, 0.12), lerp(fork.y, 4.55 + G.r(-0.1, 0.35), u ** 0.8), fork.z + Math.cos(a) * reach * u ** 1.25 + G.r(-0.12, 0.12))); Q.push(0.115 * (1 - u) + 0.014); } G.tube(P, Q, 6, 11, 0.7);
    for (let j = 3; j <= m; j++) for (let q = 0; q < 4; q++) { const b = a + G.r(-1.6, 1.6), l = G.r(0.7, 1.5), e = P[j].clone().add(V(Math.sin(b) * l, 4.75 + G.r(-0.1, 0.35) - P[j].y, Math.cos(b) * l)); G.tube([P[j], P[j].clone().lerp(e, 0.5).add(V(0, 0.12, 0)), e], [0.03, 0.02, 0.008], 4, 11, 0.6); for (let k = 0; k < 7; k++) { const c = G.r(0, 6.283), p = P[j].clone().lerp(e, G.r(0.45, 1.05)); G.spray(p, V(Math.sin(c), G.r(0.05, 0.5), Math.cos(c)), G.r(0.6, 0.95), G.r(0.6, 0.9), 3, G.r(-0.7, 0.7)); } } }
  G.leaves(V(0, 4.5, 0), 3.7, 1.0, 0.8); return G.geometry();
}

/** Build them all, and photograph each from eight sides. T: what loadPlants returned. */
export function growTrees(T, r) {
  const made = { birch0: birch(3), birch1: birch(8, true), pine0: pine(5), pine1: pine(12, true), snag: snag(4), acacia: acacia(6) }, [W, Hh] = SHEET, rt = new THREE.WebGLRenderTarget(W, Hh, { count: 2, samples: 4, depthBuffer: true }), keep = new THREE.WebGLRenderTarget(W, Hh, { count: 2, generateMipmaps: true, minFilter: THREE.LinearMipmapLinearFilter, magFilter: THREE.LinearFilter, depthBuffer: false });
  rt.textures[0].colorSpace = keep.textures[0].colorSpace = THREE.SRGBColorSpace; for (const t of keep.textures) { t.generateMipmaps = true; t.minFilter = THREE.LinearMipmapLinearFilter; t.anisotropy = 4; }
  const m = new THREE.ShaderMaterial({ glslVersion: THREE.GLSL3, side: THREE.DoubleSide, uniforms: { tPC: { value: T.col }, uA: { value: new THREE.Vector4() }, uB: { value: new THREE.Vector2() } },
    vertexShader: 'in vec4 aMisc; in float aShade; uniform vec4 uA; uniform vec2 uB; out vec3 vUv, vN; out float vK, vS; void main(){ vec3 F = vec3(uA.x,0.,uA.y), R = vec3(uA.y,0.,-uA.x); vUv = vec3(uv,floor(aMisc.x+.5)); vK = aMisc.z; vS = aShade; vN = vec3(dot(normal,R),normal.y,dot(normal,F)); gl_Position = vec4(dot(position,R)/uA.z*.985, 1.-2.*(position.y+.1)/(uA.w+.1), -dot(position,F)/uA.z*.5, 1.); }',
    fragmentShader: `precision highp sampler2DArray; uniform sampler2DArray tPC; uniform vec2 uB; in vec3 vUv, vN; in float vK, vS; layout(location=0) out vec4 o0; layout(location=1) out vec4 o1; ${BARK} void main(){ vec4 c = texture(tPC,vUv); if(vK > .5 && c.a < .35) discard; vec3 k = vK > .5 ? c.rgb : bark(c.rgb,vUv.xy,uB.x); o0 = vec4(k,1.); o1 = vec4(normalize(vN+1e-4).xy*.5+.5, vS, 1.); }` });
  const scene = new THREE.Scene(), cam = new THREE.Camera(), mesh = new THREE.Mesh(new THREE.BufferGeometry(), m); mesh.frustumCulled = false; scene.add(mesh); const old = r.getRenderTarget(), auto = r.autoClear, cc = new THREE.Color(), ca = r.getClearAlpha(); r.getClearColor(cc); r.setRenderTarget(rt); r.setClearColor(0x2c3214, 0); r.autoClear = false; r.clear(); T.info = [];
  for (const [k, y, h, rad] of GROWN) {
    const { g, w, h: tall } = made[k], n = g.attributes.normal, ao = new Float32Array(n.count); for (let i = 0; i < n.count; i++) ao[i] = Math.max(0, n.array[i * 4 + 3]) / 127; const q = new THREE.BufferGeometry(); for (const a of ['position', 'uv', 'aMisc']) q.setAttribute(a, g.attributes[a]); const nn = new Float32Array(n.count * 3); for (let i = 0; i < n.count; i++) for (let e = 0; e < 3; e++) nn[i * 3 + e] = n.array[i * 4 + e] / 127; q.setAttribute('normal', new THREE.BufferAttribute(nn, 3)); q.setAttribute('aShade', new THREE.BufferAttribute(ao, 1)); q.setIndex(g.index); mesh.geometry = q;
    m.uniforms.uB.value.x = k.startsWith('birch') ? 1 : k.startsWith('pine') ? 2 : k === 'snag' || k === 'acacia' ? 3 : 0; for (let i = 0; i < 8; i++) { const a = (i * Math.PI) / 4; m.uniforms.uA.value.set(Math.sin(a), Math.cos(a), w, tall); rt.viewport.set(i * 256, y, 256, h); rt.scissor.set(i * 256, y, 256, h); rt.scissorTest = true; r.setRenderTarget(rt); r.render(scene, cam); }
    q.dispose(); T.geo[k] = g; T.info.push([w, tall, y, h, 1, rad]);
  }
  // Keep a plain copy: the smoothed original holds five times as much memory.
  const copy = new THREE.ShaderMaterial({ glslVersion: THREE.GLSL3, depthTest: false, depthWrite: false, uniforms: { a: { value: rt.textures[0] }, b: { value: rt.textures[1] } }, vertexShader: 'out vec2 u; void main(){ u = position.xy*.5+.5; gl_Position = vec4(position.xy,0.,1.); }', fragmentShader: 'uniform sampler2D a, b; in vec2 u; layout(location=0) out vec4 o0; layout(location=1) out vec4 o1; void main(){ o0 = texture(a,u); o1 = texture(b,u); }' }), tri = new THREE.BufferGeometry(); tri.setAttribute('position', new THREE.Float32BufferAttribute([-1, -1, 0, 3, -1, 0, -1, 3, 0], 3));
  mesh.geometry = tri; mesh.material = copy; r.setRenderTarget(keep); r.clear(); r.render(scene, cam); r.setRenderTarget(old); rt.dispose(); copy.dispose(); tri.dispose(); r.setClearColor(cc, ca); r.autoClear = auto; m.dispose(); T.farC2 = keep.textures[0]; T.farN2 = keep.textures[1]; T.sheet = keep; return T;
}

/** Bark by kind of tree. kind 1: white birch with dark scars, 2: pine, orange towards the top, 3: dead and grey. uv.y is 0.45 a metre. */
export const BARK = /* glsl */`
float bh(vec2 p){ return fract(sin(dot(p,vec2(12.9898,78.233)))*43758.5453); }
float bn(vec2 p){ vec2 i = floor(p), f = fract(p); f = f*f*(3.-2.*f); return mix(mix(bh(i),bh(i+vec2(1.,0.)),f.x),mix(bh(i+vec2(0.,1.)),bh(i+vec2(1.,1.)),f.x),f.y); }
vec3 bark(vec3 c, vec2 q, float kind){
  float l = dot(c,vec3(.3,.59,.11));
  if(kind < 1.5){ float y = q.y/.45, s = smoothstep(.66,.80,bn(vec2(q.x*4.,y*13.)))*smoothstep(.30,.55,bn(vec2(q.x*9.+3.,y*2.2))), k = smoothstep(.70,.80,bn(vec2(q.x*2.5+9.,y*1.7))), low = smoothstep(1.7,.2,y+bn(vec2(q.x*5.,y*3.))*1.3); vec3 w = vec3(.66,.63,.57)*(.72+.8*l+.18*bn(vec2(q.x*30.,y*5.))); return mix(mix(w,vec3(.050,.042,.036),max(s*.9,k*.85)),vec3(.075,.062,.050)*(.6+2.*l),low); }
  if(kind < 2.5){ float y = q.y/.45; return mix(l*vec3(1.5,1.15,.92), l*vec3(3.9,1.95,1.0), smoothstep(4.2,8.5,y+bn(vec2(q.x*3.,y*1.5))*1.6)); }
  return l*vec3(2.1,1.95,1.75);
}`;
