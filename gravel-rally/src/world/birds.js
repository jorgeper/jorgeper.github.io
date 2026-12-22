// Birds. Flocks that feed on the road and burst up in front of the car, birds of prey riding the warm air, and now and
// then a skein of geese crossing the sky. One instanced mesh; the wings beat in the vertex shader.
import * as THREE from 'three';
import { patch, rep } from '../render/shared.js';
import { clamp, damp, lerp, smoothstep } from '../core/util.js';

const R = Math.random, rr = (a, b) => a + (b - a) * Math.random(), N = 240, TAU = Math.PI * 2;
// Who lives where, in the order of the places: size (m, wing tip to wing tip), beats a second, colours, flock.
const KINDS = {
  finch: { w: 0.42, f: 10, n: [18, 34], v: 11, c: [0x3a2c1c, 0x4c3822, 0x2e241a] }, pigeon: { w: 0.92, f: 6, n: [14, 26], v: 14, c: [0x4a525e, 0x3a424e, 0x6a727c] }, crow: { w: 1.25, f: 4, n: [7, 14], v: 11, c: [0x08090b, 0x0d0e12] },
  ptarmigan: { w: 0.90, f: 7, n: [10, 20], v: 14, c: [0x8d8478, 0xb9b4aa, 0x6e665c] }, sandgrouse: { w: 0.88, f: 7.5, n: [18, 36], v: 15, c: [0x3c2413, 0x54331b, 0x2c1a10] }, starling: { w: 0.55, f: 8.5, n: [26, 46], v: 13, c: [0x0c0c12, 0x15121a] },
};
const LOCAL = [['finch', 'crow', 'pigeon'], ['starling', 'pigeon', 'crow'], ['ptarmigan', 'crow'], ['sandgrouse', 'sandgrouse', 'crow']];

/** Beak towards +Z, wings along X, one metre from tip to tip. */
function shape() {
  const P = [], I = [], ring = [[-0.30, 0.004, 0.030, 0], [-0.20, 0.020, 0.030, 0.004], [-0.06, 0.055, 0.052, 0], [0.06, 0.058, 0.056, 0], [0.15, 0.036, 0.040, 0.012], [0.20, 0.034, 0.036, 0.022], [0.245, 0.014, 0.014, 0.018], [0.29, 0.002, 0.002, 0.010]], S = 7;
  for (const [z, ry, rx, y] of ring) for (let i = 0; i < S; i++) { const a = (i / S) * TAU; P.push(Math.cos(a) * rx, y + Math.sin(a) * ry, z); }
  for (let r = 0; r < ring.length - 1; r++) for (let i = 0; i < S; i++) { const a = r * S + i, b = r * S + ((i + 1) % S); I.push(a, a + S, b, b, a + S, b + S); }
  let o = P.length / 3; P.push(-0.02, 0.004, -0.24, 0.02, 0.004, -0.24, 0.075, 0.004, -0.40, 0, 0.004, -0.37, -0.075, 0.004, -0.40); I.push(o, o + 1, o + 3, o + 1, o + 2, o + 3, o, o + 3, o + 4);   // tail
  for (const s of [1, -1]) { o = P.length / 3; const n = 7; for (let i = 0; i <= n; i++) { const t = i / n, x = 0.03 + 0.47 * t, sweep = 0.07 * Math.sin(t * 2.2) - 0.13 * t * t, ch = 0.165 * (1 - 0.35 * t) * Math.sqrt(1 - 0.93 * t ** 3); P.push(s * x, 0.02, 0.06 + sweep + ch * 0.3, s * x, 0.02, 0.06 + sweep - ch * 0.7); } for (let i = 0; i < n; i++) { const a = o + i * 2; I.push(a, a + 1, a + 2, a + 2, a + 1, a + 3); } }
  const g = new THREE.InstancedBufferGeometry(); g.setAttribute('position', new THREE.BufferAttribute(new Float32Array(P), 3)); g.setIndex(I); g.computeVertexNormals(); return g;
}
const FLAP = /* glsl */`
  { float sd = sign(position.x), d = max(abs(position.x)-.03,0.), wing = step(.034,abs(position.x))*step(-.2,position.z)*step(.019,position.y); if(wing > .5){
    float a = aB.y*sin(aB.x)+aB.w, b = a+aB.y*.95*sin(aB.x-1.0), d1 = min(d,.19), d2 = max(d-.19,0.); vec3 q = vec3(.03+d1*cos(a)+d2*cos(b), .02+d1*sin(a)+d2*sin(b), position.z-aB.y*.05*cos(aB.x)*d);
    vec3 fold = vec3(.050-.01*d, .032+.02*(position.z+.1), position.z*.5-d*.34); q = mix(q,fold,aB.z); transformed = vec3(sd*q.x,q.y,q.z); } }`;

export class Birds {
  constructor(scene, land, audio) {
    this.land = land; this.audio = audio; const g = shape(); this.aB = new THREE.InstancedBufferAttribute(new Float32Array(N * 4), 4); this.aB.setUsage(THREE.DynamicDrawUsage); g.setAttribute('aB', this.aB);
    const m = new THREE.MeshStandardMaterial({ roughness: 0.85, side: THREE.DoubleSide }), put = (sh) => { sh.vertexShader = 'attribute vec4 aB;\n' + 'varying vec3 vBp;\n' + rep(sh.vertexShader, '#include <begin_vertex>', '#include <begin_vertex>\n vBp = position;' + FLAP); };
    // Pale underneath, with a flash of white in the wing: that is what catches the eye when they all go up.
    patch(m, 'bird', (sh) => { put(sh); sh.fragmentShader = 'varying vec3 vBp;\n' + rep(sh.fragmentShader, '#include <color_fragment>', '#include <color_fragment>\n { float x = abs(vBp.x), lum = dot(diffuseColor.rgb,vec3(.33)), pale = (gl_FrontFacing ? .10 : .55)+.55*smoothstep(.12,.15,x)*smoothstep(.31,.26,x); pale *= step(.012,lum)*step(.034,x); if(x < .034) pale = .5*smoothstep(.01,-.03,vBp.y); diffuseColor.rgb = mix(diffuseColor.rgb, vec3(.72,.68,.61), clamp(pale,0.,.85)); }'); }); const d = new THREE.MeshDepthMaterial({ side: THREE.DoubleSide }); patch(d, 'birdD', put);
    this.mesh = new THREE.InstancedMesh(g, m, N); this.mesh.customDepthMaterial = d; this.mesh.frustumCulled = false; this.mesh.castShadow = true; this.mesh.count = 0; this.mesh.instanceColor = new THREE.InstancedBufferAttribute(new Float32Array(N * 3).fill(1), 3); scene.add(this.mesh);
    this.b = []; this.wait = 6; this.gw = 40; this.M = new THREE.Matrix4(); this.X = new THREE.Vector3(); this.Y = new THREE.Vector3(); this.Z = new THREE.Vector3(); this.col = new THREE.Color();
  }
  clear() { this.b.length = 0; this.wait = 4; this.mesh.count = 0; }
  _add(o) { if (this.b.length < N) this.b.push(Object.assign({ ph: R() * TAU, amp: 0, fold: 0, bank: 0, up: 0, t: 0, x: 0, y: 0, z: 0, vx: 0, vy: 0, vz: 0 }, o)); }

  /** A flock settles on the road some way ahead. */
  settle(car, P, ahead) {
    let k = 0; const u = R(); let a = 0; for (let i = 0; i < 4; i++) { a += P[i]; if (u < a) { k = i; break; } } const name = LOCAL[k][(R() * LOCAL[k].length) | 0], K = KINDS[name], s = car.s + ahead, n = Math.round(rr(...K.n)), q = this.land.road.sample(s, {}), c = rr(-0.5, 0.5) * q.hw, info = {};
    for (let i = 0; i < n; i++) { const l = c + (R() + R() - 1) * 4, e = s + (R() + R() - 1) * 9, r = this.land.road.sample(e, {}), x = r.x + Math.cos(r.th) * l, z = r.z - Math.sin(r.th) * l, y = this.land.heightNear(x, z, e, info); if (info.depth > 0) continue; this._add({ k: K, name, s: 0, x, y: y + 0.05 * K.w / 0.4, z, h: R() * TAU, fold: 1, c: K.c[(R() * K.c.length) | 0], sz: K.w * rr(0.9, 1.1), peck: R() * 9, nerve: rr(0, 0.45), g: this.gid }); }
    this.gid = (this.gid || 0) + 1;
  }
  /** Birds of prey: they circle and never flap for long. */
  soar(car, P) {
    const des = P[3] > 0.5, n = des ? 2 + (R() * 4 | 0) : 1 + (R() * 2 | 0), a = R() * TAU, d = rr(70, 190), cx = car.pos.x + car.Z.x * 190 + Math.sin(a) * d * 0.6, cz = car.pos.z + car.Z.z * 190 + Math.cos(a) * d * 0.6, y = car.pos.y + rr(22, 40);
    for (let i = 0; i < n; i++) this._add({ s: 2, cx, cz, r: rr(18, 46), a: R() * TAU, w: rr(0.16, 0.26) * (i % 3 ? 1 : -1), y: y + i * rr(4, 10), c: des ? 0x2a211b : P[2] > 0.5 ? 0x3a2b1e : 0x4a3726, sz: des ? 2.5 : 1.9, flap: 0 });
  }
  geese(car) {
    const h = Math.atan2(car.Z.x, car.Z.z) + rr(0.9, 1.6) * (R() < 0.5 ? 1 : -1), dx = Math.sin(h), dz = Math.cos(h), x0 = car.pos.x + car.Z.x * 260 - dx * 330, z0 = car.pos.z + car.Z.z * 260 - dz * 330, y = car.pos.y + rr(42, 66);
    for (let i = 0; i < 17; i++) { const k = (i + 1) >> 1, sd = i & 1 ? 1 : -1, back = k * 2.6, out = k * 1.9 * sd; this._add({ s: 3, x: x0 - dx * back + dz * out, z: z0 - dz * back - dx * out, y: y + rr(-0.5, 0.5), vx: dx * 17, vz: dz * 17, c: 0x4b443c, sz: 1.6 }); }
    if (this.audio.ready) for (let i = 0; i < 9; i++) this.audio.play('honk', rr(0.012, 0.03), { at: 2 + i * 0.7 + R(), rate: rr(0.9, 1.12), rev: 0.9, pan: rr(-0.7, 0.7) });
  }

  update(dt, car, origin, w, P, live) {
    const night = w.night > 0.4, foul = w.rain > 0.5 || w.fall3 > 0.5, B = this.b; let perched = 0, soaring = 0;
    if (live && dt > 0) {
      for (const b of B) { if (b.s === 0) perched++; if (b.s === 2) soaring++; }
      this.wait -= dt; if (this.wait < 0 && !night && !foul && car.speed > 6 && !perched) { this.wait = rr(11, 26); this.settle(car, P, clamp(90 + car.speed * 4.2, 110, 230)); }
      if (!soaring && !night && !foul && R() < dt * 0.10) this.soar(car, P);
      this.gw -= dt; if (this.gw < 0) { this.gw = rr(70, 160); if (!night && !foul && P[3] < 0.5) this.geese(car); }
    }
    let burst = 0; const near = 9 + car.speed * 0.50;
    for (let i = B.length - 1; i >= 0; i--) {
      const b = B[i]; b.t += dt;
      if (b.s === 0) {
        const dx = b.x - car.pos.x, dz = b.z - car.pos.z, d = Math.hypot(dx, dz), on = dx * car.Z.x + dz * car.Z.z; b.peck += dt; b.pitch = 0.65 * smoothstep(0.3, 0.6, Math.sin(b.peck * 3.1) * Math.sin(b.peck * 0.9 + b.h)); if (R() < dt * 0.6) b.h += rr(-1, 1);
        if (d < near && live) b.scare = (b.scare ?? b.nerve) - dt; if (b.scare <= 0) { // up, and away from the nose of the car
          const side = Math.sign(dx * car.X.x + dz * car.X.z) || (R() < 0.5 ? 1 : -1), f = car.speed * rr(0.3, 0.55) + 2, l = side * rr(2, 7), v = b.k.v; b.s = 1; b.t = 0; b.vx = car.Z.x * f + car.X.x * l; b.vz = car.Z.z * f + car.X.z * l; b.vy = rr(3.2, 6.6); const g = Math.atan2(car.Z.x, car.Z.z) + side * rr(0.35, 1.1); b.gx = Math.sin(g) * v; b.gz = Math.cos(g) * v; b.top = rr(1.8, 4.2); burst++;
        }
        if (on < -40 || d > 420) { B.splice(i, 1); continue; }
      } else if (b.s === 1) {
        const k = damp(1.1, dt), hard = Math.exp(-b.t * 0.8); b.vx += (b.gx * (1 + 0.25 * Math.sin(b.t * 1.7 + b.ph)) - b.vx) * k; b.vz += (b.gz * (1 + 0.25 * Math.cos(b.t * 1.4 + b.ph)) - b.vz) * k; b.vy += ((b.t < 3 ? b.top : 0.3 + Math.sin(b.t + b.nerve * 9)) - b.vy) * damp(0.9, dt); b.x += b.vx * dt; b.y += b.vy * dt; b.z += b.vz * dt;
        b.fold = Math.max(0, b.fold - dt * 9); b.amp = lerp(0.62, 1.08, hard); b.ph += dt * TAU * b.k.f * lerp(0.8, 1.15, hard); b.up = 0.08; const nh = Math.atan2(b.vx, b.vz); let dh = nh - b.h; dh = Math.atan2(Math.sin(dh), Math.cos(dh)); b.h += dh * damp(9, dt); b.bank = lerp(b.bank, clamp(dh * 3, -1, 1), damp(6, dt)); b.pitch = -Math.atan2(b.vy, Math.hypot(b.vx, b.vz)) * 0.8;
        if (b.t > 16 || Math.hypot(b.x - car.pos.x, b.z - car.pos.z) > 330) { B.splice(i, 1); continue; }
      } else if (b.s === 2) {
        b.a += b.w * dt; b.x = b.cx + Math.sin(b.a) * b.r; b.z = b.cz + Math.cos(b.a) * b.r; b.h = b.a + (b.w > 0 ? Math.PI / 2 : -Math.PI / 2); b.bank = -Math.sign(b.w) * 0.38; b.y += dt * 0.25 * Math.sin(b.t * 0.3); if (R() < dt * 0.05) b.flap = 1.6; b.flap = Math.max(0, b.flap - dt); b.amp = lerp(b.amp, b.flap > 0.2 ? 0.45 : 0.025, damp(4, dt)); b.ph += dt * TAU * 2.3; b.up = 0.13; b.pitch = 0;
        if (this.audio.ready && R() < dt * 0.012) this.audio.play('hawk', rr(0.02, 0.05), { rate: rr(0.85, 1.1), rev: 0.95, pan: rr(-0.8, 0.8) });
        if (Math.hypot(b.x - car.pos.x, b.z - car.pos.z) > 620 || night) { B.splice(i, 1); continue; }
      } else { b.x += b.vx * dt; b.z += b.vz * dt; b.h = Math.atan2(b.vx, b.vz); b.amp = 0.42; b.ph += dt * TAU * 2.9; b.up = 0.05; if (b.t > 48) { B.splice(i, 1); continue; } }
    }
    if (burst && this.audio.ready) { const n = Math.min(5, burst); for (let i = 0; i < n; i++) this.audio.play('flap', rr(0.10, 0.22) * Math.min(1, 0.4 + burst / 10), { rate: rr(0.8, 1.25), at: i * rr(0.02, 0.09), pan: rr(-0.5, 0.5), rev: 0.12 }); if (this.b.find((b) => b.s === 1 && b.name === 'crow')) this.audio.play('caw', rr(0.05, 0.11), { rate: rr(0.9, 1.1), at: rr(0.1, 0.5), rev: 0.5, pan: rr(-0.5, 0.5) }); }
    this.up = burst; this._draw(origin);
  }

  _draw(o) {
    const { M, X, Y, Z } = this, A = this.aB.array, C = this.mesh.instanceColor.array; let n = 0;
    for (const b of this.b) {
      const sh = Math.sin(b.h), ch = Math.cos(b.h), p = b.pitch || 0, sp = Math.sin(p), cp = Math.cos(p), sb = Math.sin(b.bank), cb = Math.cos(b.bank), s = b.sz; Z.set(sh * cp, -sp, ch * cp); X.set(ch, 0, -sh); Y.crossVectors(Z, X); const ax = X.x, ay = X.y, az = X.z; X.set(ax * cb + Y.x * sb, ay * cb + Y.y * sb, az * cb + Y.z * sb); Y.crossVectors(Z, X);
      M.makeBasis(X.multiplyScalar(s), Y.multiplyScalar(s), Z.multiplyScalar(s)); M.setPosition(b.x - o.x, b.y - o.y, b.z - o.z); this.mesh.setMatrixAt(n, M); this.col.setHex(b.c); C[n * 3] = this.col.r; C[n * 3 + 1] = this.col.g; C[n * 3 + 2] = this.col.b; A[n * 4] = b.ph % TAU; A[n * 4 + 1] = b.amp; A[n * 4 + 2] = b.fold; A[n * 4 + 3] = b.up; n++;
    }
    this.mesh.count = n; this.mesh.visible = n > 0; if (n) { this.mesh.instanceMatrix.needsUpdate = this.mesh.instanceColor.needsUpdate = this.aB.needsUpdate = true; }
  }
}
