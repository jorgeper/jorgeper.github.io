// The windscreen, seen from inside. Same idea as the lens in lens.js, but this one is a real pane in a real place: air pushes the water up it,
// and it is the car's own two wipers that clear it.
import * as THREE from 'three';
import { Lens } from './lens.js';
import { NOISE, U } from '../render/shared.js';
import { sat, smoothstep } from '../core/util.js';

const R = Math.random, rr = (a, b) => a + (b - a) * Math.random();
/** Size of the pane: half its width, where its foot is, how much longer it is than it is high, and its length up the slope (metres). */
export const PANE = { mk2: { hx: 0.66, y0: 0.925, slope: 1.76, len: 0.78 }, wrc: { hx: 0.70, y0: 0.955, slope: 2.37, len: 1.06 } };

export class Screen extends Lens {
  constructor(renderer, cam) {
    super(renderer, cam); this.pane = PANE.mk2; this.model = null; this.was = 0; this.bolus = 0;
    const o = this.mStep; this.mStep = new THREE.ShaderMaterial({ depthTest: false, depthWrite: false, blending: THREE.NoBlending, vertexShader: o.vertexShader, uniforms: { tIn: { value: null }, uDt: { value: 0 }, uAsp: { value: 2 }, uWind: { value: 0 }, uWet: U.uWet, uFade: { value: 1 }, uTime: U.uTime, uWip: { value: new THREE.Vector4() }, uPaneS: { value: new THREE.Vector4() }, uArc: { value: new THREE.Vector4() } }, fragmentShader: `varying vec2 vUv; uniform sampler2D tIn; uniform float uDt, uAsp, uWind, uWet, uFade, uTime; uniform vec4 uWip, uPaneS, uArc; ${NOISE}
      void main(){ vec2 c = vUv-.5; vec4 o = texture2D(tIn,vUv); float cr = vnoise(vUv*vec2(uAsp*44.,3.)+vec2(0.,uTime*.22)), cr2 = vnoise(vUv*vec2(uAsp*17.,4.)+vec2(5.,uTime*.35)), big = vnoise(vUv*vec2(uAsp,1.)*5.);
        // Standing still, drops creep down. At speed the air drives them up and out in shivering threads.
        vec2 f = (vec2(0.,1.)*pow(1.-uWind,2.)*.15 + vec2(-c.x*.55+(cr2-.5)*.07,-1.)*uWind*.62)*(.30+1.1*cr)*(.7+.6*big)*smoothstep(.10,.55,o.g); vec4 p = texture2D(tIn,vUv+f*uDt); float g = p.g*exp(-uDt*(.30+.45*p.g+.55*uWind));
        float m = o.r*(1.-uDt*.010)-min(o.r,g*uDt*.22); vec4 s = vec4(m,g,o.b*exp(-uDt*(.35+.5*uWind)),0.);
        if(uArc.z > 0.){ vec2 q = vec2((.5-vUv.x)*2.*uPaneS.x,vUv.y*uPaneS.w); for(int k=0;k<2;k++){ vec2 d = q-vec2(k == 0 ? uWip.x : uWip.y,(uWip.z-uPaneS.y)*uPaneS.z); d.x *= sign(uWip.w); float r = length(d), a = atan(d.y,d.x), len = abs(uWip.w);
          float in_ = smoothstep(uArc.x-.03,uArc.x+.005,a)*smoothstep(uArc.y+.03,uArc.y-.005,a)*smoothstep(.10,.115,r)*smoothstep(len,len-.008,r); if(in_ <= 0.) continue;
          float st = smoothstep(.60,.86,vnoise(vec2(r*150.,uArc.w*3.7+float(k)*5.)))*.7+smoothstep(.72,.9,vnoise(vec2(r*420.,uArc.w*9.1)))*.4; vec4 w = vec4(s.r*(.04+.26*st),s.g*.05,clamp(s.b*.45+(s.r*.18+s.g*.06)*(.35+st),0.,.5),0.); s = mix(s,w,in_); } }
        gl_FragColor = max(s,0.)*uFade; }` });
  }
  fit(model) { this.model = model; this.pane = PANE[model.spec.id]; this.mStep.uniforms.uWip.value.copy(model.S.uWip.value); const p = this.pane; this.mStep.uniforms.uPaneS.value.set(p.hx, p.y0, p.slope, p.len); this.asp = (2 * p.hx) / p.len; }
  get gone() { const q = this.model && this.model.panes.glassF; return !q || q.u.uGone.value > 0.5; }
  /** Drops on real glass are finer than drops on a lens. */
  drop(x, y, r, amt = 0.6) { this.queue.push([x, y, r * 0.62, 0, 0, amt, R(), rr(1, 1.5)]); this.water += r * 0.8; }
  splat(size = 1) { const full = this.mess > (this.auto ? 1.8 : 2.8); let x = R(), y = R(); for (let i = 0; i < 8 && Math.hypot((x - 0.28) * 1.6, (y - 0.5) * 1.2) < (full ? 0.5 : 0.16 + 0.2 * R()); i++) { x = R(); y = R(); } const n = 1 + (R() * 3 | 0); for (let i = 0; i < n; i++) { const k = i ? 0.35 * R() : 1, r = (0.012 + 0.052 * R() ** 2.6) * size * k; this.queue.push([x + (i ? rr(-0.05, 0.05) : 0), y + (i ? rr(-0.02, 0.09) : 0), r, rr(-0.5, 0.5), 1, rr(0.7, 1.2), R(), rr(1.1, 2.1)]); this.mess += r * 1.1; } }
  wash(k, muddy) { for (let i = 0; i < 4; i++) this.queue.push([rr(0.05, 0.95), rr(0.0, 0.7), rr(0.35, 0.75), R() * 6.28, 2, k * rr(0.6, 1), R(), 1 + muddy * 0.9]); this.water += k * 0.7; this.mess += k * muddy * 0.22; }
  wipe() { const M = this.model; if (!M || M.noWipers || M.wipersOff) return; if (!M.wipe.t) { M.wipe.t = 1e-3; this.wipes++; } else this.again = true; }

  update(dt, _aspect, speed) {
    const M = this.model, r = this.r; if (!M || dt <= 0) return this.first ? null : this.out.texture; this.since += dt; const a = Math.max(0, M.S.uWipeA.value - 0.05), t = M.wipe.t, s = this.mStep.uniforms, moving = Math.abs(a - this.was) > 1e-4;
    if (this.auto && !t) { const need = this.mess + this.water * 0.35; if (need > 0.8) { this.wait += dt; if (this.wait > 0.5 && this.since > (need > 1.8 ? 1.2 : 3.4)) this.wipe(); } else this.wait = 0; }
    if (t && !this.wasT) { this.events.push('wipe'); this.wipes++; } if (t > 0.5 && this.wasT <= 0.5 && this.wasT) this.events.push('turn'); if (t && this.wasT > t) this.events.push('wipe'); if (!t && this.wasT) { this.since = 0; this.wait = 0; if (this.again || (this.auto && this.mess > 1.1)) { this.again = false; this.wipe(); } } this.wasT = t;
    if (moving) { s.uArc.value.set(Math.min(a, this.was), Math.max(a, this.was), 1, (this.wipes % 17) + (t > 0.5 ? 0.5 : 0)); this.mess *= Math.exp(-dt * 2.1); this.water *= Math.exp(-dt * 3); } else s.uArc.value.z = 0; this.was = a; this.water *= Math.exp(-dt * (0.35 + 0.6 * sat(speed / 30))); this.mess *= Math.exp(-dt * 0.010);
    const ac = r.autoClear; r.autoClear = false; s.tIn.value = this.A.texture; s.uDt.value = Math.min(dt, 0.05); s.uAsp.value = this.mOut.uniforms.uAsp.value = this.mDrop.uniforms.uAsp.value = this.asp; s.uWind.value = smoothstep(5, 24, speed); s.uFade.value = this.first ? 0 : 1; this.first = false; this._q(this.mStep, this.B); [this.A, this.B] = [this.B, this.A];
    const n = Math.min(64, this.queue.length); if (n) { for (let i = 0; i < n; i++) { const q = this.queue[i]; this.a.setXYZW(i, q[0], q[1], q[2], q[3]); this.b.setXYZW(i, q[4], q[5], q[6], q[7]); } this.queue.splice(0, n); if (this.queue.length > 128) this.queue.length = 128; this.a.needsUpdate = this.b.needsUpdate = true; this.g.instanceCount = n; r.setRenderTarget(this.A); r.render(this.ds, this.cam); }
    this.mOut.uniforms.tIn.value = this.A.texture; this._q(this.mOut, this.out); r.setRenderTarget(null); r.autoClear = ac; this.u.uBlade.y = 0; return this.out.texture;
  }
}
