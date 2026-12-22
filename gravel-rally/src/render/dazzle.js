// Headlamps shining into the camera. How strong each one is follows from how squarely its beam meets the lens and how
// far away it is; the picture pass checks what is in the way, draws the flare, and the camera needs a moment to recover.
import * as THREE from 'three';
import { clamp, sat } from '../core/util.js';

export const MAXL = 8;
const VL = Array.from({ length: MAXL }, (_, i) => `flat varying vec4 vL${i};`).join(' ');
/** Vertex shader shared by the light meter and the final picture: finds out how much of each lamp can be seen. */
export const LAMP_VS = /* glsl */`varying vec2 vUv; uniform highp sampler2D tDepth; uniform vec2 uNF; uniform vec4 uLampS[${MAXL}]; uniform float uAsp; ${VL} flat varying float vE;
  void main(){ vUv = position.xy*.5+.5; gl_Position = vec4(position.xy,0.,1.); vE = 0.;
    vec4 L_[${MAXL}]; for(int i=0;i<${MAXL};i++){ vec4 l = uLampS[i]; if(l.w > .001){ float v = 0.; for(int k=0;k<9;k++){ float a = float(k)*2.39996, r = .0055*sqrt(float(k)/8.)*min(1.,9./l.z); vec2 q = clamp(l.xy+vec2(cos(a)*uAsp,sin(a))*r,.002,.998); float d = textureLod(tDepth,q,0.).r, z = uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x)); v += step(l.z-.5,z); } l.w *= v/9.; } L_[i] = l; vE += l.w; } float k = 1./(1.+.28*vE); for(int i=0;i<${MAXL};i++) L_[i].w *= k; vE *= k; ${Array.from({ length: MAXL }, (_, i) => `vL${i} = L_[${i}];`).join(' ')} }`;
export const LAMP_FS = /* glsl */`${VL} flat varying float vE; uniform vec4 uLampM; uniform vec3 uLampC;`;

export class Dazzle {
  constructor() { this.uS = { value: Array.from({ length: MAXL }, () => new THREE.Vector4()) }; this.uM = { value: new THREE.Vector4() }; this.uC = { value: new THREE.Color(1, 0.93, 0.80) }; this.v = new THREE.Vector3(); this.p = new THREE.Vector3(); this.on = true; this.total = 0; }

  /** pose: the car's axes. lamp: how bright they burn (Weather.now.lamp). k: knocked about, 1 is whole. */
  update(model, camera, pose, lamp, k) {
    const S = this.uS.value, M = this.uM.value, all = this._all || (this._all = new Set()); all.clear(); for (const l of [...(model.lamps || []), ...(model.spots || [])]) all.add(l); let i = 0, sum = 0, mx = 0, my = 0; const { X, Y, Z } = pose, P = this.on ? k * (lamp / 26) ** 0.42 : 0, c = camera.position;
    if (P > 0.01) for (const l of all) {
      if (i >= MAXL) break; let seen = true; for (let q = l; q && q !== model.group; q = q.parent) seen = seen && q.visible; if (!seen) continue; const w = l.getWorldPosition(this.v), x = l.position.x; w.addScaledVector(Z, 0.05); const dx = c.x - w.x, dy = c.y - w.y, dz = c.z - w.z, d = Math.hypot(dx, dy, dz); if (d > 260) continue;
      const ax = Z.x + X.x * x * 0.07 - Y.x * 0.025, ay = Z.y + X.y * x * 0.07 - Y.y * 0.025, az = Z.z + X.z * x * 0.07 - Y.z * 0.025, q = (ax * dx + ay * dy + az * dz) / (d * Math.hypot(ax, ay, az)); if (q < 0.05) continue;
      const z = -this.p.copy(w).applyMatrix4(camera.matrixWorldInverse).z; if (z < 0.2) continue; this.p.copy(w).project(camera); const u = this.p.x * 0.5 + 0.5, v = this.p.y * 0.5 + 0.5, out = Math.max(0, -u, u - 1, -v, v - 1); if (out > 0.25) continue;
      const beam = q ** 110 + 0.22 * q ** 16 + 0.035 * q ** 3, e = P * beam * 1.35 * clamp(13 / (d + 2), 0, 2.4) * (1 - out / 0.25) ** 2; if (e < 0.002) continue; S[i++].set(u, v, z, e); sum += e; mx += u * e; my += v * e;
    }
    for (; i < MAXL; i++) S[i].set(0, 0, 1, 0); if (sum > 0) M.set(mx / sum, my / sum, 0, sum); else M.set(0.5, 0.5, 0, 0); this.total = sum; void sat;
  }
}
