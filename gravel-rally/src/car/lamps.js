// Headlamps and tail lamps that really light the road: one shadow-casting beam shaped like a rally lamp pod,
// and a red glow behind. They only exist after dark, so daylight pays nothing for them.
import * as THREE from 'three';
import { U } from '../render/shared.js';
import { clamp, damp, lerp, sat } from '../core/util.js';

/** What the beam looks like on a wall: two hot spots, a wide low spread, and a soft top edge. */
function pattern() {
  const N = 256, d = new Uint8Array(N * N * 4), g = (x, y, cx, cy, sx, sy) => Math.exp(-(((x - cx) / sx) ** 2) - ((y - cy) / sy) ** 2);
  for (let j = 0; j < N; j++) for (let i = 0; i < N; i++) {
    const x = ((i + 0.5) / N) * 2 - 1, y = ((j + 0.5) / N) * 2 - 1, // the cone is 53 degrees each side: room for a soft edge
      r = Math.hypot(x, y);
    let v = 0.80 * g(x, y, -0.07, 0.02, 0.17, 0.12) + 0.80 * g(x, y, 0.07, 0.02, 0.17, 0.12) + 0.36 * g(x, y, 0, -0.04, 0.48, 0.24) + 0.085 * g(x, y, 0, -0.05, 0.62, 0.62);
    v *= 1 + 0.06 * Math.sin(x * 46) * g(x, y, 0, -0.1, 0.6, 0.3); const q = clamp((1 - r) / 0.6, 0, 1); v *= q * q * (3 - 2 * q); const u = clamp((-0.05 - y) / 0.26, 0, 1); v *= 1 - 0.80 * u * u * (3 - 2 * u);   // the road right in front is close: it needs far less
    const k = (j * N + i) * 4, w = Math.min(1, v); d[k] = 255 * w; d[k + 1] = 255 * w * (0.95 + 0.05 * w); d[k + 2] = 255 * w * (0.84 + 0.14 * w); d[k + 3] = 255;
  }
  const t = new THREE.DataTexture(d, N, N); t.minFilter = t.magFilter = THREE.LinearFilter; t.needsUpdate = true; return t;
}

export class Lamps {
  constructor(scene, Q) {
    const l = this.head = new THREE.SpotLight(0xffffff, 0, 0, 0.92, 0.35, 1.22); l.map = pattern(); l.castShadow = Q.shadow[0] > 1024; l.shadow.mapSize.setScalar(Q.shadow[0] >= 2048 && Q.reflect ? 2048 : 1024); l.shadow.camera.near = 0.4; l.shadow.camera.far = 160; l.shadow.bias = -0.0012; l.shadow.normalBias = 0.2; l.shadow.radius = 1.6; l.visible = false; scene.add(l, l.target);
    const t = this.tail = new THREE.PointLight(0xff1408, 0, 14, 1.7); t.visible = false; scene.add(t); this.k = 1; this.brake = 0; this.dead = 0;
  }
  /** m: Weather.now, every frame. The lamps come on at dusk; snow: how white the ground is. */
  set(m, model, pipe, snow) { this.on = sat((m.head - 0.3) * 4); this.snow = snow; this.head.visible = this.tail.visible = this.on > 0; if (model.nightPod) model.nightPod.visible = this.on > 0.05; model.S.uGlow.value = m.lamp; model.night = this.on; model.S.uLamp.value = this.on ? lerp(4, 9, this.on) : m.lamp > 5 ? 4 : 1; this.haze = m.haze; this.lens = m.lamp; pipe.mHalf.uniforms.uHaze.value = 0.0075 * m.haze * this.on; if (!this.on) { U.uHeadC.value.setRGB(0, 0, 0); U.uTailC.value.setRGB(0, 0, 0); } const c = this.on ? 0 : U.uCave.value; U.uCaveDay.value = c; if (c > 0.02) { model.S.uLamp.value = Math.max(model.S.uLamp.value, lerp(1, 6, c)); model.S.uGlow.value = Math.max(m.lamp, 9 * c); } }
  update(dt, car, pose, origin, spec, model) {
    const cave = U.uCaveDay.value; if (!this.on && cave < 0.02) return; const { X, Y, Z, pos } = pose, h = this.head, at = (o, x, y, z) => o.set(pos.x - origin.x + X.x * x + Y.x * y + Z.x * z, pos.y - origin.y + X.y * x + Y.y * y + Z.y * z, pos.z - origin.z + X.z * x + Y.z * y + Z.z * z), zf = spec.box.zf;
    if (!this.on) { // daytime, in a tunnel: the beams are painted on by the walls and the road themselves, which saves building every material again
      at(U.uHeadP.value, 0, 0.18, zf); U.uHeadD.value.copy(Z); U.uHeadD.value.y -= 0.05; U.uHeadD.value.normalize(); U.uHeadC.value.setRGB(11 * cave, 10.2 * cave, 8.6 * cave); at(U.uTailP.value, 0, 0.18, spec.box.zr - 0.25); const b = (0.16 + (car.input.brake > 0.05 ? 0.75 : 0)) * cave; U.uTailC.value.setRGB(b, b * 0.055, b * 0.03); return;
    }
    // A hard knock makes them flicker; a wrecked nose leaves one side working.
    this.dead = Math.max(0, this.dead - dt); const want = (this.dead > 0 && Math.random() < 0.5 ? 0.25 : 1) * Math.max(0.12, ((model.litL ?? 1) + (model.litR ?? 1)) / 2); const lit = (model.litL ?? 1) + (model.litR ?? 1), off = lit > 0.02 ? ((model.litL ?? 1) - (model.litR ?? 1)) / lit : 0; this.k = lerp(this.k, want, damp(30, dt));
    at(h.position, off * 0.42, 0.62, zf + 0.12); at(h.target.position, car.wheels[0].steer * 5 + off * 2.4, -0.75 - Math.abs(off) * 0.8, zf + 24); h.target.updateMatrixWorld(); h.intensity = lerp(1700, 820, this.snow) * this.k * this.on;       /* snow throws most of it straight back */ h.shadow.needsUpdate = true; model.S.uGlow.value = this.lens * this.k;
    at(U.uHeadP.value, 0, 0.18, zf); U.uHeadD.value.copy(h.target.position).sub(U.uHeadP.value).normalize(); U.uHeadC.value.setRGB(9 * this.k * this.on, 8.4 * this.k * this.on, 7.2 * this.k * this.on);
    this.brake = lerp(this.brake, car.input.brake > 0.05 ? 1 : 0, damp(24, dt)); at(this.tail.position, 0, 0.18, spec.box.zr - 0.25); this.tail.intensity = (0.5 + 3.6 * this.brake) * lerp(1, 0.42, this.snow);      /* snow and blown powder catch far more of it */
    U.uTailP.value.copy(this.tail.position); const b = (0.16 + 0.75 * this.brake) * lerp(1, 0.5, this.snow); U.uTailC.value.setRGB(b, b * 0.055, b * 0.03);
  }
}
