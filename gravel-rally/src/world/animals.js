// Wild and farm animals. All of them are one body stretched into shape: deer and foxes in the woods, ibex on the pass, oryx in the
// desert, cows and sheep by the barns. They look up when they hear the car, bound away in good time, and are never hit.
import * as THREE from 'three';
import { clamp, damp, lerp, noise2, rng, sat, smoothstep, wrapPi } from '../core/util.js';
import { NOISE, patch, rep } from '../render/shared.js';

const V = (x = 0, y = 0, z = 0) => new THREE.Vector3(x, y, z);
/** size: height at the shoulder, m. leg: how long the legs are, deep and wide: the body, neck: length and how upright. col: coat, belly, legs, muzzle. */
const KINDS = {
  stag: { size: 1.25, leg: 1, deep: 1, wide: 1, neck: 1, up: 1, col: [[0.21, 0.105, 0.050], [0.30, 0.20, 0.12], [0.15, 0.085, 0.048], [0.06, 0.045, 0.035]], rump: [0.55, 0.45, 0.32], horns: 'antlers', run: 12.5 },
  doe: { size: 1.08, leg: 1.02, deep: 0.94, wide: 0.92, neck: 1, up: 1, col: [[0.24, 0.125, 0.058], [0.36, 0.25, 0.15], [0.18, 0.105, 0.058], [0.07, 0.05, 0.04]], rump: [0.60, 0.50, 0.36], run: 12.5 },
  ibex: { size: 0.86, leg: 0.84, deep: 1.18, wide: 1.2, neck: 0.8, up: 0.95, col: [[0.20, 0.155, 0.11], [0.42, 0.36, 0.29], [0.075, 0.06, 0.05], [0.16, 0.12, 0.09]], rump: [0.5, 0.45, 0.38], horns: 'ibex', run: 9.5 },
  oryx: { size: 1.2, leg: 0.97, deep: 1.08, wide: 1.05, neck: 0.95, up: 0.85, col: [[0.42, 0.34, 0.26], [0.72, 0.68, 0.60], [0.70, 0.66, 0.58], [0.70, 0.66, 0.60]], rump: [0.5, 0.42, 0.33], horns: 'spears', mask: true, tail: 'long', run: 12 },
  fox: { size: 0.40, leg: 0.86, deep: 0.80, wide: 0.78, neck: 0.55, up: 0.35, col: [[0.42, 0.155, 0.035], [0.62, 0.55, 0.46], [0.035, 0.028, 0.024], [0.55, 0.42, 0.30]], tail: 'brush', ears: 1.5, long: 1.18, run: 9 },
  cow: { size: 1.38, leg: 0.80, deep: 1.42, wide: 1.55, neck: 0.72, up: 0.12, col: [[0.62, 0.58, 0.52], [0.66, 0.60, 0.54], [0.60, 0.56, 0.50], [0.42, 0.30, 0.25]], patches: [0.030, 0.024, 0.020], horns: 'short', tail: 'long', long: 1.12, run: 4, calm: true },
  sheep: { size: 0.72, leg: 0.74, deep: 1.42, wide: 1.75, neck: 0.62, up: 0.35, col: [[0.60, 0.55, 0.46], [0.52, 0.47, 0.39], [0.030, 0.026, 0.024], [0.028, 0.024, 0.022]], wool: true, run: 5, calm: true },
};
const NAMES = Object.keys(KINDS), MAX = 8, HIP = { f: [0.80, 0.32], h: [0.80, -0.36] }, KNEE = { f: [0.42, 0.335], h: [0.40, -0.45] }, NECK = [0.93, 0.34];

/** Everything in here is for an animal one metre high at the shoulder. */
function body(K, seed) {
  const P = [], N = [], C = [], B = [], I = [], R = rng(seed), lg = K.leg, Lo = K.long || 1, tone = (c, k) => [c[0] * k, c[1] * k, c[2] * k];
  /** rings: [x, y, z, half width, half height, bone weight, bend weight]. bone: 0 body, 1 to 4 legs, 5 neck and head. */
  const loft = (rings, seg, bone, col, up = V(0, 1, 0)) => {
    const i0 = P.length / 3, D = V(), S = V(), U = V(), n = rings.length; for (let j = 0; j < n; j++) { const r = rings[j], a = rings[Math.max(0, j - 1)], b = rings[Math.min(n - 1, j + 1)]; D.set(b[0] - a[0], b[1] - a[1], b[2] - a[2]).normalize(); S.crossVectors(up, D); if (S.lengthSq() < 1e-4) S.set(1, 0, 0); S.normalize(); U.crossVectors(D, S); const slope = ((b[3] + b[4]) - (a[3] + a[4])) / 2 / Math.max(0.02, Math.hypot(b[0] - a[0], b[1] - a[1], b[2] - a[2]));
      for (let i = 0; i <= seg; i++) { const t = (i / seg) * 6.28319, s = Math.sin(t), c = Math.cos(t), px = r[0] + S.x * s * r[3] + U.x * c * r[4], py = r[1] + S.y * s * r[3] + U.y * c * r[4], pz = r[2] + S.z * s * r[3] + U.z * c * r[4], nx = S.x * s / r[3] + U.x * c / r[4], ny = S.y * s / r[3] + U.y * c / r[4], nz = S.z * s / r[3] + U.z * c / r[4], l = Math.hypot(nx, ny, nz) || 1; P.push(px, py, pz); N.push(nx / l - D.x * slope, ny / l - D.y * slope, nz / l - D.z * slope); C.push(...col(px, py, pz, c, j / (n - 1))); B.push(bone, r[5] || 0, r[6] || 0, K.wool && !bone ? 1 : 0); } }
    for (let j = 0; j < n - 1; j++) for (let i = 0; i < seg; i++) { const a = i0 + j * (seg + 1) + i, b = a + 1, c = a + seg + 1, d = c + 1; I.push(a, b, c, b, d, c); }
  };
  const [coat, belly, shank, muz] = K.col, dw = K.wide, dd = K.deep, off = R() * 50, spot = (x, y, z) => K.patches && noise2(x * 2.6 + z * 2.2 + off, y * 2.4 - z * 1.7 + off) > 0.02;
  const hide = (x, y, z, c) => { if (spot(x, y, z)) return tone(K.patches, 1); const u = smoothstep(-0.25, -0.75, c), q = K.rump ? smoothstep(-0.40, -0.47, z / Lo) * smoothstep(0.75, 0.85, y) : 0, o = coat.map((v, i) => lerp(lerp(v, belly[i], u), (K.rump || coat)[i], q)); return K.mask && c < -0.15 && c > -0.52 ? [0.030, 0.026, 0.024] : tone(o, 0.88 + 0.22 * smoothstep(-0.2, 1, c)); };
  const by = 0.86 - (dd - 1) * 0.13; loft([[-0.505, 0.93, 0.02, 0.03], [-0.485, 0.915, 0.085, 0.10], [-0.42, 0.90, 0.135, 0.155], [-0.30, 0.89, 0.150, 0.175], [-0.12, by - 0.01, 0.158, 0.185], [0.06, by - 0.015, 0.158, 0.198], [0.22, by, 0.145, 0.212], [0.34, 0.89, 0.125, 0.200], [0.43, 0.91, 0.090, 0.150], [0.485, 0.92, 0.03, 0.05]].map(([z, y, w, h]) => [0, y, z * Lo, w * dw, h * (0.4 + 0.6 * dd)]), 16, 0, hide);
  // Neck and head bend together: the further along, the more.
  const nl = 0.52 * K.neck, e = lerp(0.28, 1.05, K.up), nx = Math.cos(e), ny = Math.sin(e), z0 = 0.33 * Lo, hd = [NECK[0] + ny * nl, z0 + nx * nl], wn = 0.4 + 0.6 * dw; loft([[0, 0.88, z0 - 0.03, 0.085 * dw, 0.17 * dd, 0], [0, NECK[0] + ny * nl * 0.28, z0 + nx * nl * 0.30, 0.080 * wn, 0.125, 0.35], [0, NECK[0] + ny * nl * 0.62, z0 + nx * nl * 0.62, 0.066 * wn, 0.098, 0.75], [0, hd[0], hd[1], 0.058 * wn, 0.078, 1], [0, hd[0] + 0.03, hd[1] + 0.03, 0.03, 0.04, 1]], 12, 5, (x, y, z, c, t) => (spot(x, y, z) ? K.patches : K.wool ? tone(coat, 0.95) : tone(coat.map((v, i) => lerp(v, belly[i], 0.75 * smoothstep(-0.2, -0.8, c))), 0.96)));
  const hs = K.wool ? 0.92 : K.neck < 0.75 && K.size > 1 ? 1.28 : 1, tilt = 0.42, at = (d, u) => [hd[0] + 0.015 - Math.sin(tilt) * d * hs + Math.cos(tilt) * u, hd[1] - 0.03 + Math.cos(tilt) * d * hs + Math.sin(tilt) * u]; { const q = (d, w, h, u = 0) => { const [y, z] = at(d, u); return [0, y, z, w * hs, h * hs, 1]; }; loft([q(-0.06, 0.02, 0.03), q(-0.03, 0.058, 0.066), q(0.05, 0.070, 0.082), q(0.13, 0.058, 0.070, -0.006), q(0.21, 0.040, 0.050, -0.012), q(0.29, 0.034, 0.040, -0.016), q(0.325, 0.026, 0.030, -0.018), q(0.335, 0.006, 0.008, -0.018)], 12, 5, (x, y, z, c, t) => { if (K.mask) { const band = (t > 0.30 && t < 0.62 && Math.abs(x) < 0.050) || (Math.abs(x) > 0.030 && t > 0.24 && t < 0.52 && c < 0.55); return band ? [0.028, 0.024, 0.022] : belly; } const m = smoothstep(0.55, 0.86, t), k = coat.map((v, i) => lerp(K.wool ? shank[i] : v, muz[i], m)); return t > 0.93 ? [0.02, 0.017, 0.016] : k; }); }
  for (const s of [-1, 1]) { // eyes and ears
    const [ey, ez] = at(0.075, 0.026); loft([[s * 0.058 * hs, ey, ez, 0.004, 0.004, 1], [s * 0.066 * hs, ey, ez, 0.013 * hs, 0.013 * hs, 1], [s * 0.073 * hs, ey, ez, 0.004, 0.004, 1]], 6, 5, () => [0.006, 0.005, 0.005]);
    const [ay, az] = at(-0.015, 0.045), E = (K.ears || 1) * (K.wool ? 0.7 : 1) * hs, d = K.up < 0.3 || K.wool ? V(s * 1, 0.02, -0.1) : V(s * 0.62, 0.85, -0.25); d.normalize(); const p = (t, w) => [s * 0.045 * hs + d.x * t * E, ay + d.y * t * E, az + d.z * t * E, w * E, w * 0.45 * E, 1]; loft([p(0, 0.018), p(0.045, 0.034), p(0.09, 0.030), p(0.145, 0.004)], 7, 5, () => (K.patches ? K.patches : K.wool ? shank : tone(coat, 0.75)), V(0, 0, 1));
    if (K.horns) { const [oy, oz] = at(-0.005, 0.066), o = V(s * 0.030 * hs, oy, oz), tube = (pts, r0, r1, col) => loft(pts.map((q, i) => { const r = lerp(r0, r1, i / (pts.length - 1)); return [q.x, q.y, q.z, r, r, 1]; }), 6, 5, (x, y, z, c, t) => tone(col, 0.8 + 0.5 * t), V(0.3, 0.1, 1)); const arc = (n, f) => Array.from({ length: n + 1 }, (_, i) => o.clone().add(f(i / n)));
      if (K.horns === 'antlers') { const beam = arc(7, (t) => V(s * (0.05 + 0.30 * Math.sin(t * 2.0)) * Math.min(1, t * 3), 0.60 * t - 0.02, -0.20 * Math.sin(t * 2.4) + 0.10 * t * t)); tube(beam, 0.018, 0.007, [0.20, 0.15, 0.10]); for (const [i, l] of [[1, 0.16], [2, 0.15], [4, 0.19], [5, 0.15], [6, 0.10]]) { const q = beam[i]; tube([q, q.clone().add(V(s * 0.03, l * 0.35, l * 0.62)), q.clone().add(V(s * 0.02, l, l * 0.85))], 0.012, 0.003, [0.26, 0.21, 0.15]); } }
      if (K.horns === 'ibex') tube(arc(9, (t) => V(s * (0.02 + 0.10 * t), 0.34 * Math.sin(t * 2.3), 0.05 - 0.36 * (1 - Math.cos(t * 1.9)))), 0.030, 0.008, [0.11, 0.09, 0.07]); if (K.horns === 'spears') tube(arc(4, (t) => V(s * (0.01 + 0.09 * t), 0.80 * t, -0.34 * t)), 0.017, 0.003, [0.045, 0.040, 0.036]); if (K.horns === 'short') tube(arc(4, (t) => V(s * (0.04 + 0.13 * Math.sin(t * 1.7)), 0.02 + 0.10 * t * t, 0.03 * t)), 0.018, 0.005, [0.42, 0.38, 0.30]); } }
  // Legs: shoulder or thigh, knee or hock, hoof. w: how far each point swings, k: how far it folds at the knee.
  for (let i = 0; i < 4; i++) { const f = i < 2, s = i & 1 ? 1 : -1, x = s * (f ? 0.085 : 0.095) * (0.45 + 0.55 * dw), th = K.size > 1.3 ? 1.35 : K.wool ? 1.05 : K.size < 0.5 ? 1.1 : 1, L = f ? [[0.94, 0.30, 0.050, 0.10, 0, 0], [0.80, 0.315, 0.056, 0.098, 0.3, 0], [0.64, 0.330, 0.040, 0.058, 1, 0], [0.50, 0.335, 0.029, 0.036, 1, 0], [0.42, 0.340, 0.029, 0.033, 1, 0.5], [0.34, 0.336, 0.021, 0.025, 1, 1], [0.12, 0.330, 0.018, 0.021, 1, 1], [0.065, 0.338, 0.023, 0.027, 1, 1], [0.03, 0.352, 0.025, 0.033, 1, 1], [0.0, 0.360, 0.028, 0.040, 1, 1]] : [[0.95, -0.36, 0.060, 0.13, 0, 0], [0.80, -0.345, 0.066, 0.140, 0.3, 0], [0.64, -0.335, 0.050, 0.095, 1, 0], [0.50, -0.385, 0.032, 0.052, 1, 0.1], [0.40, -0.445, 0.026, 0.036, 1, 0.5], [0.32, -0.440, 0.021, 0.027, 1, 1], [0.12, -0.415, 0.018, 0.021, 1, 1], [0.065, -0.405, 0.023, 0.027, 1, 1], [0.03, -0.390, 0.025, 0.033, 1, 1], [0.0, -0.382, 0.028, 0.040, 1, 1]];
    loft(L.map(([y, z, w, d, a, b]) => [x * (y > 0.7 ? 1 : 0.95), y, z * Lo, w * th, d * th, a, b]), 8, i + 1, (px, y, z, c) => (y < 0.035 ? [0.022, 0.018, 0.016] : spot(px, y, z) ? K.patches : K.mask && y > 0.30 && y < 0.62 ? [0.030, 0.026, 0.024] : coat.map((v, q) => lerp(shank[q], K.wool ? shank[q] : v, smoothstep(0.40, 0.72, y)))), V(0, 0, 1)); }
  { const T = K.tail, z = -0.49 * Lo, w = (y, zz, r, l = r) => [0, y, zz, r, l, 0]; if (T === 'brush') loft([w(0.92, z + 0.03, 0.03), w(0.86, z - 0.12, 0.075), w(0.74, z - 0.34, 0.115), w(0.66, z - 0.55, 0.10), w(0.64, z - 0.70, 0.045), w(0.64, z - 0.76, 0.006)], 9, 0, (x, y, zz, c, t) => (t > 0.72 ? belly : tone(coat, 0.85))); else if (T === 'long') loft([w(0.98, z + 0.02, 0.022), w(0.88, z - 0.05, 0.018), w(0.55, z - 0.06, 0.014), w(0.44, z - 0.05, 0.030), w(0.26, z - 0.04, 0.008)], 7, 0, (x, y, zz, c, t) => (t > 0.5 ? [0.03, 0.026, 0.024] : tone(coat, 0.9)), V(0, 0, 1)); else loft([w(0.98, z + 0.03, 0.028, 0.022), w(0.92, z - 0.035, 0.030, 0.022), w(0.83, z - 0.05, 0.006)], 7, 0, () => (K.wool ? coat : K.rump ? tone(K.rump, 0.8) : coat), V(0, 0, 1)); }
  // Longer or shorter legs: what is below the belly is stretched, the rest moves up or down with it.
  const Y = (y) => (y < 0.70 ? y * lg : y - 0.70 + 0.70 * lg), top = Y(1.04); for (let i = 1; i < P.length; i += 3) P[i] = Y(P[i]); const k = K.size / top; for (let i = 0; i < P.length; i++) P[i] *= k;
  const g = new THREE.BufferGeometry(); g.setAttribute('position', new THREE.Float32BufferAttribute(P, 3)); g.setAttribute('normal', new THREE.Float32BufferAttribute(N, 3)); g.setAttribute('color', new THREE.Float32BufferAttribute(C, 3)); g.setAttribute('aBone', new THREE.Float32BufferAttribute(B, 4)); g.setIndex(I);
  const piv = ([y, z]) => new THREE.Vector2(Y(y) * k, z * Lo * k); return { g, u: { uHipF: { value: piv(HIP.f) }, uHipH: { value: piv(HIP.h) }, uKneeF: { value: piv(KNEE.f) }, uKneeH: { value: piv(KNEE.h) }, uNeckP: { value: piv(NECK) }, uDown: { value: K.wool ? 1.15 : K.up < 0.3 ? 1.05 : lerp(1.3, 1.95, K.up) }, uTall: { value: K.size } } };
}

// aAnim: phase of the stride, how long it is, how low the head hangs, how far the hooves fold up.
const MOVE = /* glsl */`
attribute vec4 aBone, aAnim; uniform vec2 uHipF, uHipH, uKneeF, uKneeH, uNeckP; uniform float uDown, uTall;
void turn(inout vec3 p, inout vec3 n, vec2 c, float a){ float s = sin(a), k = cos(a); vec2 q = p.yz-c; p.yz = c+vec2(q.x*k-q.y*s,q.x*s+q.y*k); n.yz = vec2(n.y*k-n.z*s,n.y*s+n.z*k); }
void pose(inout vec3 p, inout vec3 n){
  float id = aBone.x; if(id > 4.5){ turn(p,n,uNeckP,aAnim.z*uDown*aBone.y+.10*aAnim.y*sin(aAnim.x+1.)*aBone.y); return; } if(id < .5) return;
  bool front = id < 2.5; float gallop = smoothstep(.45,.75,aAnim.y), side = mod(id,2.), off = mix(front == (side > .5) ? 0. : 3.1416, (front ? 0. : 2.6)+side*.55, gallop), t = aAnim.x+off;
  float fold = max(0.,cos(t))*aAnim.w; turn(p,n,front ? uKneeF : uKneeH, (front ? 1. : -.75)*fold*aBone.z*1.5); turn(p,n,front ? uHipF : uHipH, -(sin(t)*aAnim.y*(front ? .80 : .88)+(front ? .10 : -.12)*gallop)*aBone.y);
}`;

export class Animals {
  constructor(scene, land, veg, audio) {
    this.land = land; this.veg = veg; this.audio = audio; this.group = new THREE.Group(); scene.add(this.group); this.kinds = {}; this.herd = []; this.next = 0; this.amount = 1; this.said = -99; this.t = 0; this.o = new THREE.Object3D(); this.tmp = {}; this.r = Math.random;
  }
  /** Built the first time one is needed. */
  _kind(name) {
    if (this.kinds[name]) return this.kinds[name]; const { g, u } = body(KINDS[name], NAMES.indexOf(name) + 3), K = KINDS[name], m = new THREE.MeshStandardMaterial({ vertexColors: true, roughness: 0.86, metalness: 0, side: THREE.DoubleSide });
    patch(m, 'beast', (sh) => { Object.assign(sh.uniforms, u); sh.vertexShader = MOVE + 'varying vec3 vBp; varying float vWool;\n' + rep(rep(sh.vertexShader, '#include <beginnormal_vertex>', 'vec3 objectNormal = normal, bp = position; pose(bp,objectNormal);'), '#include <begin_vertex>', 'vec3 transformed = bp; vBp = position/uTall; vWool = aBone.w;');
      let f = 'varying vec3 vBp; varying float vWool;\n' + NOISE + sh.fragmentShader; f = rep(f, '#include <color_fragment>', '#include <color_fragment>\n { float a = vnoise(vec2(vBp.z*34.,vBp.y*85.+vBp.x*60.)), b = fbm2(vBp.zy*7.+vBp.x*5.); diffuseColor.rgb *= (.74+.34*a+.26*b)*mix(.62,1.,smoothstep(.0,.5,vBp.y)); }');
      f = rep(f, '#include <normal_fragment_maps>', '#include <normal_fragment_maps>\n { vec2 q = vec2(vBp.z*mix(60.,22.,vWool)+vBp.x*20.,vBp.y*mix(130.,22.,vWool)+vBp.x*30.); float h = vnoise(q); normal = normalize(normal+(vec3(vnoise(q+vec2(.4,0.))-h,vnoise(q+vec2(0.,.4))-h,0.))*mix(.9,2.4,vWool)); }'); sh.fragmentShader = f; });
    const depth = new THREE.ShaderMaterial({ uniforms: u, side: THREE.DoubleSide, vertexShader: MOVE + 'void main(){ vec3 p = position, n = normal; pose(p,n); gl_Position = projectionMatrix*viewMatrix*modelMatrix*instanceMatrix*vec4(p,1.); }', fragmentShader: 'void main(){ gl_FragColor = vec4(1.); }' });
    const mesh = new THREE.InstancedMesh(g, m, MAX), a = new THREE.InstancedBufferAttribute(new Float32Array(MAX * 4), 4); a.setUsage(THREE.DynamicDrawUsage); g.setAttribute('aAnim', a); mesh.customDepthMaterial = depth; mesh.castShadow = mesh.receiveShadow = true; mesh.frustumCulled = false; mesh.count = 0; mesh.visible = false; this.group.add(mesh); return (this.kinds[name] = { mesh, a });
  }
  clear() { this.herd.length = 0; this.next = 0; this.farm = null; this._draw(V()); }

  /** Somewhere at s, lat: free of trees, water, walls and steep ground? */
  _spot(s, lat) {
    const L = this.land, r = L.road.sample(s, {}), x = r.x + Math.cos(r.th) * lat, z = r.z - Math.sin(r.th) * lat, i = {}, y = L.height(x, z, i); if (i.edge < 4 || L.taken(x, z) || (r.sg && ['bridge', 'tunnel', 'canyon', 'cliff'].includes(r.sg.type))) return null; if (Math.abs(L.height(x + 1.5, z) - y) + Math.abs(L.height(x, z + 1.5) - y) > 1.5) return null; const o = this.veg.solids(x, z, 1.8, this._s || (this._s = [])); return o.some((q) => q.kind !== 'sapling') ? null : { x, y, z };
  }
  _put(kind, n, s, lat, calm, cross) {
    const R = this.r, side = Math.sign(lat), G = { s, side, calm, cross, seen: false }; for (let i = 0, k = 0; i < n && k < 40; k++) { const p = this._spot(s + (R() - 0.5) * (calm ? 26 : 5 + n * 3), lat + side * R() * (calm ? 10 : 7)); if (!p || this.herd.some((a) => Math.hypot(a.x - p.x, a.z - p.z) < 1.7)) continue; i++; const name = Array.isArray(kind) ? (i === 1 ? kind[0] : kind[1]) : kind; this._kind(name); this.herd.push({ name, K: KINDS[name], G, ...p, h: R() * 6.283, v: 0, ph: R() * 6, graze: 1, gz: R() < 0.75 ? 1 : 0, wait: 2 + R() * 6, size: 0.9 + 0.2 * R(), to: 0, st: 'eat', hop: 0, lag: R() * 0.35, off: 0, vy: 0 }); }
  }
  _spawn(car, P) {
    const R = this.r, s = car.s + 235 + R() * 40, side = R() < 0.5 ? 1 : -1, road = this.land.road, q = road.sample(s, {}); if (s > road.end - 20) return; const lat = side * (q.hw + 6 + R() * 9), w = this.land.tour.at(q.x, q.z, this._w || (this._w = new Float32Array(4))), cross = R() < 0.34;
    if (w[3] > 0.6) this._put('oryx', 2 + Math.floor(R() * 4), s, lat, false, cross); else if (w[2] > 0.6) this._put('ibex', 2 + Math.floor(R() * 4), s, lat, false, cross); else if (R() < 0.24) this._put('fox', 1, s, side * (q.hw + 5), false, R() < 0.7); else this._put(['stag', 'doe'], 1 + Math.floor(R() * 4), s, lat, false, cross);
  }

  update(dt, car, origin, live) {
    this.t += dt; const P = this.herd, road = this.land.road, R = this.r; if (this.amount < 0.02) { if (P.length) this.clear(); return; }
    if (live && dt > 0) {
      if (!this.next || this.next < car.s - 50) this.next = car.s + 120 + 200 * R(); if (car.s > this.next && P.length < 12) { this._spawn(car); this.next = car.s + (160 + 420 * R()) / clamp(this.amount, 0.3, 2); }
      for (const g of road.sights) if ((g.type === 'barn' || g.type === 'mill') && g.s - car.s < 330 && g.s - car.s > 120 && this.farm !== g && P.length < 10) { this.farm = g; const q = road.sample(g.s, {}); this._put(g.seed % 2 ? 'cow' : 'sheep', 3 + (g.seed % 4), g.s + (g.seed % 3 ? 24 : -24), g.side * (q.hw + 9), true, false); }
    }
    const o = this.tmp; for (let i = P.length - 1; i >= 0; i--) {
      const a = P[i], K = a.K, dx = a.x - car.pos.x, dz = a.z - car.pos.z, d = Math.hypot(dx, dz), ahead = dx * car.Z.x + dz * car.Z.z; if ((ahead < -25 && d > 70) || d > 420) { P.splice(i, 1); continue; } if (dt <= 0) continue;
      const near = a.G.calm ? 13 : 17 + car.speed * 0.62, tta = a.G.s - car.s > 0 ? (a.G.s - car.s) / Math.max(car.speed, 4) : -1;
      if (live && !a.G.seen && d < 120 && ahead > 0) { a.G.seen = true; if (!a.G.calm && this.t - this.said > 45 && this.audio && this.audio.ready && this.audio.say([a.name === 'ibex' ? 'goat' : 'deer'])) this.said = this.t; }
      if (a.st === 'eat') { // graze, look about, take a step
        a.wait -= dt; if (d < near + 45) a.gz = a.G.calm && d > 25 ? a.gz : 0; else if (a.wait < 0) { a.gz = R() < 0.7 ? 1 : 0; a.wait = 2 + R() * 7; if (R() < 0.4) a.to = a.h + (R() - 0.5) * 1.6; } a.v = lerp(a.v, 0, damp(4, dt));
        if (a.G.cross && a.G.go === undefined && tta > 1.8 && tta < 2.9 && car.speed > 8) a.G.go = this.t; if (a.G.go !== undefined && this.t - a.G.go > a.lag) { a.st = 'over'; a.t = 0; } else if (d < near && (a.off += dt) > a.lag) { a.st = 'flee'; a.t = 0; }
      } else {
        a.t += dt; a.gz = 0; const q = road.projectNear(a.x, a.z, car.s + (ahead > 0 ? Math.min(ahead, 200) : 0), o), side = a.st === 'over' ? -a.G.side : a.G.calm ? Math.sign(q.lat) || 1 : Math.sign(q.lat) || a.G.side; let want = q.th + side * 1.571 - (a.st === 'over' ? 0 : side * 0.5); if (a.st === 'over' && q.lat * a.G.side < -(q.hw + 7)) a.st = 'flee';
        const g = this.land.height(a.x + Math.sin(a.h) * 3, a.z + Math.cos(a.h) * 3, this._i || (this._i = {})) - a.y; if (g > 2.6 || this.land.taken(a.x + Math.sin(a.h) * 5, a.z + Math.cos(a.h) * 5)) a.turn = (a.turn || side * (R() < 0.5 ? 1 : -1)); else if (a.t % 1 < dt) a.turn = 0; want += (a.turn || 0) * 1.3;
        if (q.dist < q.hw + 2.5 && a.st === 'flee') want = q.th + side * 1.571; for (const t of this.veg.solids(a.x + Math.sin(a.h) * 2.5, a.z + Math.cos(a.h) * 2.5, 2.4, this._s || (this._s = []))) if (t.kind !== 'sapling') { const e = wrapPi(Math.atan2(t.x - a.x, t.z - a.z) - a.h); if (Math.abs(e) < 1) want = a.h - Math.sign(e || 1) * 1.1; }
        a.to = want; const calm = a.st === 'flee' && (a.G.calm ? d > 20 : d > 85 && a.t > 3), top = calm ? 0 : K.run * (d < 18 ? 1.3 : 1); a.v += clamp(top - a.v, -7 * dt, 18 * dt); if (calm && a.v < 0.3) { a.st = 'eat'; a.off = 0; a.wait = 3; }
      }
      const run = a.v / K.run; a.h += clamp(wrapPi(a.to - a.h), -1, 1) * damp(a.v > 1 ? 6 : 1.2, dt); if (a.st === 'eat' && a.v < 0.2 && Math.abs(wrapPi(a.to - a.h)) > 0.2) a.ph += dt * 3; a.x += Math.sin(a.h) * a.v * dt; a.z += Math.cos(a.h) * a.v * dt; const y = this.land.height(a.x, a.z, this._i || (this._i = {})); a.y = lerp(a.y, y, a.v > 1 ? damp(16, dt) : 1); a.ph += a.v * dt * (2.1 / Math.max(0.45, K.size)) * lerp(1.5, 1, sat(run)); a.graze = lerp(a.graze, a.gz, damp(3.2, dt)); a.run = lerp(a.run || 0, sat(run), damp(9, dt)); a.hop = Math.max(0, Math.sin(a.ph + 0.9)) * a.run ** 2 * (K.calm ? 0.05 : 0.24) * K.size; const nh = this.land.height(a.x + Math.sin(a.h) * 0.6, a.z + Math.cos(a.h) * 0.6, this._i) - this.land.height(a.x - Math.sin(a.h) * 0.6, a.z - Math.cos(a.h) * 0.6, this._i); a.pit = lerp(a.pit || 0, clamp(-Math.atan2(nh, 1.2), -0.6, 0.6) - 0.16 * Math.cos(a.ph + 0.9) * a.run ** 2, damp(12, dt));
    }
    this._draw(origin);
  }
  _draw(origin) {
    const n = {}, o = this.o; for (const k in this.kinds) n[k] = 0; this.group.position.set(0, 0, 0);
    for (const a of this.herd) { const k = this.kinds[a.name], i = n[a.name]; if (i >= MAX) continue; n[a.name]++; o.position.set(a.x - origin.x, a.y + a.hop, a.z - origin.z); o.rotation.set(a.pit || 0, a.h, 0, 'YXZ'); o.scale.setScalar(a.size); o.updateMatrix(); k.mesh.setMatrixAt(i, o.matrix); const e = a.run || 0; k.a.setXYZW(i, a.ph, a.v > 0.3 ? lerp(0.35, 1, e) : 0, a.graze, a.v > 0.3 ? lerp(0.5, 1, e) : 0); }
    for (const k in this.kinds) { const m = this.kinds[k]; m.mesh.count = n[k]; m.mesh.visible = n[k] > 0; if (n[k]) { m.mesh.instanceMatrix.needsUpdate = true; m.a.needsUpdate = true; } }
  }
}
