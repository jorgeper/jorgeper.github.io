// Mud and snow that build up on the bodywork: thick, lumpy, and heavy enough to fall off in clods.
//
// Eight patches of the car each hold a thickness from 0 to 1. The shader turns that into real relief: it moves the
// surface out, lights the lumps, and lets the paint show where the layer is thin.
import * as THREE from 'three';
import { KIND } from '../fx/particles.js';
import { clamp, lerp, sat } from '../core/util.js';

const R = Math.random, rr = (a, b) => a + (b - a) * Math.random();
// Where a lump lets go, in metres from the middle of the car: left, up from the road, forward.
const AT = [[0.80, 0.42, 0.60], [-0.80, 0.42, 0.60], [0.78, 0.45, -1.72], [-0.78, 0.45, -1.72], [0, 0.55, -2.0], [0, 0.42, 1.95], [0.82, 0.5, -0.2], [0, 1.25, -0.2]];
const WHITE = [0.80, 0.85, 0.92];

/** Shared by the vertex and fragment shaders. p: place on the undamaged body, metres. Returns 0 to about 1.3. */
export const CAKE = /* glsl */`
uniform vec4 uCkW, uCkB; uniform vec3 uCakeCol; uniform float uCakeWet;
float ckG(float x){ return exp(-x*x); }
float cakeAt(vec3 p){
  vec2 w = mix(uCkW.yw, uCkW.xz, smoothstep(-.2,.2,p.x)); float side = smoothstep(.52,.70,abs(p.x)), low = smoothstep(.92,.34,p.y);
  float h = side*low*(w.x*ckG((p.z-.60)*2.7)+w.y*ckG((p.z+1.70)*3.0));
  float rf = length(vec2(p.z-1.22,p.y-.33)), rb = length(vec2(p.z+1.22,p.y-.33)), up = smoothstep(.22,.40,p.y);
  h += side*up*.8*(w.x*ckG((rf-.40)*12.)+w.y*ckG((rb-.40)*12.));                 // packed round the arches
  h += uCkB.x*smoothstep(-1.72,-1.98,p.z)*smoothstep(1.02,.45,p.y)*(.75+.35*ckG((abs(p.x)-.62)*4.));
  h += uCkB.y*smoothstep(1.70,1.95,p.z)*smoothstep(.72,.36,p.y) + uCkB.z*side*smoothstep(.72,.26,p.y)*.6;
  return h; }
// Outwards, the same for every panel at a given spot, so that no gaps open between them.
vec3 cakeDir(vec3 p){ float x = p.x/.80, z = p.z/2.02; x = clamp(x,-1.1,1.1); z = clamp(z,-1.1,1.1); float x2 = x*x, z2 = z*z, z4 = z2*z2; return normalize(vec3(x2*x2*x, (p.y-.55)*.25, z4*z4*z)+vec3(0.,1e-4,0.)); }
float ckLump(vec3 p){ vec2 q = abs(p.z) > 1.86 ? p.xy : p.zy; return vnoise(q*9.+3.)*.60+vnoise(q*21.+p.x)*.40; }
`;

export class Cake {
  constructor(model) {
    this.t = new Float32Array(8); this.col = [0.17, 0.112, 0.066]; this.wet = 1; this.m = model; this.vy = 0; this.drop = 0;
  }
  /** Uniforms, made before the materials are. */
  static uniforms() { return { uCkW: { value: new THREE.Vector4(0, 0, 0, 0) }, uCkB: { value: new THREE.Vector4(0, 0, 0, 0) }, uCakeCol: { value: new THREE.Color(0.17, 0.112, 0.066) }, uCakeWet: { value: 1 } }; }
  clear() { this.t.fill(0); this._send(); }

  _add(i, d, col) { const t = this.t, a = d * Math.max(0, 1 - t[i]); if (a <= 0) return; const all = t[0] + t[1] + t[2] + t[3] + t[4] + t[5] + t[6] + 0.05, k = Math.min(1, (a / all) * 1.6); t[i] += a; for (let c = 0; c < 3; c++) this.col[c] = lerp(this.col[c], col[c], k); }

  /** soil: what each wheel is throwing now, [{ q, col }] from Effects. */
  update(dt, car, fx, soil, now, mudCol) {
    if (dt <= 0) return 0; const t = this.t, sp = car.speed, roll = sat(sp / 14), L = fx.level, water = L.water, murk = fx.murk || 0, rain = now.rain, cold = fx.snow > 0.5;
    for (let i = 0; i < 4; i++) { const s = soil[i]; if (s.q > 0.01) { const d = dt * s.q * roll * 0.085; this._add(i, d, s.col); if (i > 1) this._add(4, d * 0.7, s.col); else this._add(6, d * 0.35, s.col); } }
    if (L.burst > 0.3 && murk > 0.3) for (const i of [0, 1, 5, 6]) this._add(i, 0.10 * L.burst * murk, mudCol);
    if (L.snow > 0.5 && car.lat && Math.abs(car.lat) > (car.roadHw || 4)) this._add(5, dt * 0.30 * roll, WHITE);        // ploughing through the bank
    // Clean water and rain take it off again; wind clears the roof.
    const wash = dt * (water * (1 - murk) * 0.45 + Math.min(rain, 1.6) * 0.006); for (let i = 0; i < 7; i++) t[i] = Math.max(0, t[i] - wash * (0.4 + t[i]));
    t[7] = clamp(t[7] + dt * (now.fall3 * 0.028 * (1 - sat(sp / 26)) * (1 - t[7]) - (cold ? 0.0006 * sp * t[7] : 0.05) - Math.min(rain, 1) * 0.05), 0, 1);
    this.wet = clamp(this.wet + dt * (rain > 0.05 || water > 0.2 || L.mud > 0.3 ? 0.4 : cold ? 0 : -0.02), 0.15, 1);
    // Every jolt shakes something loose.
    const jolt = sat(Math.abs(car.vel.y - this.vy) / dt / 45); this.vy = car.vel.y; let fell = 0;
    for (let i = 0; i < 7; i++) if (t[i] > 0.38 && R() < dt * (0.10 + 5 * jolt) * (t[i] - 0.3) * 1.6) fell = Math.max(fell, this._shed(i, rr(0.3, 0.65), car, fx, this.col));
    const slow = (car.vF - (this.v0 ?? car.vF)) / dt; this.v0 = car.vF; if (t[7] > 0.35 && (slow < -7.5 || jolt > 0.6) && R() < dt * 7) fell = Math.max(fell, this._shed(7, 0.6, car, fx, WHITE, slow < -7.5 ? 1 : 0));
    this._send(); return fell;
  }
  /** Hit something: half of it comes off at once. */
  knock(power, car, fx) { for (let i = 0; i < 8; i++) if (this.t[i] > 0.12) this._shed(i, sat(0.35 + power), car, fx, i === 7 ? WHITE : this.col); this._send(); }

  _shed(i, k, car, fx, col, fwd = 0) {
    const d = this.t[i] * k, P = fx.p, a = AT[i], X = car.X, Y = car.Y, Z = car.Z, v = car.vel, wide = i > 3 && i < 6 ? 0.7 : i === 7 ? 0.5 : 0.12, g = car.wheels[0].py; this.t[i] -= d;
    for (let n = Math.round(5 + 26 * d); n > 0; n--) {
      const sd = i === 6 && R() < 0.5 ? -1 : 1, x = a[0] * sd + rr(-wide, wide), y = a[1] - 0.45 + rr(-0.12, 0.12), z = a[2] + rr(-0.22, 0.22), big = R() ** 2, s = lerp(0.018, 0.085, big) * (0.6 + 0.6 * d), c = rr(0.75, 1.15);
      P.emit(car.pos.x - fx.ox + X.x * x + Y.x * y + Z.x * z, car.pos.y + X.y * x + Y.y * y + Z.y * z, car.pos.z - fx.oz + X.z * x + Y.z * y + Z.z * z, v.x * rr(0.72, 0.95) + X.x * a[0] * rr(0, 1.2) + Z.x * fwd * 3, v.y * 0.5 + rr(-0.6, 0.8), v.z * rr(0.72, 0.95) + X.z * a[0] * rr(0, 1.2) + Z.z * fwd * 3, rr(0.9, 1.8), s, s * 0.85, 0.2, 9.8, [col[0] * c, col[1] * c, col[2] * c], 1, KIND.MUD, g + 0.015, 0.004);
    }
    return d;
  }
  _send() { const t = this.t, S = this.m.S; S.uCkW.value.set(t[0], t[1], t[2], t[3]); S.uCkB.value.set(t[4], t[5], t[6], t[7]); S.uCakeCol.value.setRGB(...this.col); S.uCakeWet.value = this.wet; }
}
