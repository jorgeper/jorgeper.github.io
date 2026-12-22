// The camera's own glass. Mud and water land on it and stay: mud dries on, water runs, rain slowly washes.
// A wiper clears it, when the player asks or by itself, and leaves the streaks a wiper leaves.
import * as THREE from 'three';
import { U, NOISE } from '../render/shared.js';
import { clamp, lerp, sat, smoothstep } from '../core/util.js';

const R = Math.random, rr = (a, b) => a + (b - a) * Math.random(), MAX = 64;
const PIVOT = -0.24, R0 = 0.26, R1 = 1.24, REST = 1.86, REACH = 1.12, STROKE = 0.40;   // in picture heights and radians from upright
export class Lens {
  constructor(renderer, cam) {
    this.r = renderer; this.cam = cam; const rt = (w, h, t) => new THREE.WebGLRenderTarget(w, h, { depthBuffer: false, type: t, minFilter: THREE.LinearFilter, magFilter: THREE.LinearFilter });
    this.A = rt(1024, 512, THREE.HalfFloatType); this.B = rt(1024, 512, THREE.HalfFloatType); this.out = rt(768, 384, THREE.HalfFloatType); this.first = true;
    this.auto = true; this.mess = 0; this.water = 0; this.phase = -1; this.wait = 0; this.since = 9; this.angle = REST; this.queue = []; this.events = []; this.wipes = 0;
    this.quad = new THREE.Mesh(new THREE.PlaneGeometry(2, 2)); this.quad.frustumCulled = false; this.qs = new THREE.Scene(); this.qs.add(this.quad);
    const vs = 'varying vec2 vUv; void main(){ vUv = uv; gl_Position = vec4(position.xy,0.,1.); }', base = { depthTest: false, depthWrite: false, blending: THREE.NoBlending, vertexShader: vs };
    // r: mud, g: water, b: the greasy film a wiper leaves behind
    this.mStep = new THREE.ShaderMaterial({ ...base, uniforms: { tIn: { value: null }, uDt: { value: 0 }, uAsp: { value: 2 }, uWind: { value: 0 }, uWipe: { value: new THREE.Vector4(9, 9, 0, 0) }, uWet: U.uWet, uFade: { value: 1 } }, fragmentShader: `varying vec2 vUv; uniform sampler2D tIn; uniform float uDt, uAsp, uWind, uWet, uFade; uniform vec4 uWipe; ${NOISE}
      void main(){ vec2 c = vUv-.5; vec4 o = texture2D(tIn,vUv); float cr = vnoise(vUv*vec2(uAsp,1.)*34.);
        // Water creeps down when slow and is blown outwards when fast; thick drops go first.
        vec2 f = (vec2(0.,1.)*(1.-uWind)*.16 - c*vec2(1.,1.25)*uWind*.55)*(.25+1.4*cr)*smoothstep(.08,.6,o.g); vec4 p = texture2D(tIn,vUv+f*uDt); float g = p.g*exp(-uDt*(.42+.5*p.g+.35*uWind));
        float m = o.r*(1.-uDt*.012)-min(o.r,g*uDt*.22); vec4 s = vec4(m, g, o.b*exp(-uDt*.5), 0.);
        if(uWipe.z > 0.){ vec2 q = vec2(c.x*uAsp, vUv.y-(${PIVOT.toFixed(3)})); float r = length(q), t = atan(q.x,q.y), in_ = smoothstep(uWipe.x-.02,uWipe.x+.004,t)*smoothstep(uWipe.y+.02,uWipe.y-.004,t)*smoothstep(${R0.toFixed(2)},${(R0 + 0.02).toFixed(2)},r)*smoothstep(${R1.toFixed(2)},${(R1 - 0.012).toFixed(3)},r);
          float st = smoothstep(.60,.86,vnoise(vec2(r*70.,uWipe.w*3.7)))*.7+smoothstep(.72,.9,vnoise(vec2(r*190.,uWipe.w*9.1)))*.4; vec4 k = vec4(s.r*(.05+.30*st), s.g*.06, clamp(s.b*.5+(s.r*.20+s.g*.06)*(.35+st),0.,.5), 0.); s = mix(s,k,in_); }
        gl_FragColor = max(s,0.)*uFade; }` });
    this.mOut = new THREE.ShaderMaterial({ ...base, uniforms: { tIn: { value: null }, uAsp: { value: 2 } }, fragmentShader: `varying vec2 vUv; uniform sampler2D tIn; uniform float uAsp; float H(vec4 s){ return s.g*.9+s.r*.35+s.b*.25; }
      void main(){ vec2 e = vec2(1./(uAsp*340.),1./340.); vec4 s = texture2D(tIn,vUv), x0 = texture2D(tIn,vUv-vec2(e.x,0.)), x1 = texture2D(tIn,vUv+vec2(e.x,0.)), y0 = texture2D(tIn,vUv-vec2(0.,e.y)), y1 = texture2D(tIn,vUv+vec2(0.,e.y)); s = s*.4+(x0+x1+y0+y1)*.15;
        gl_FragColor = vec4(clamp(vec2(H(x0)-H(x1),H(y0)-H(y1))*.9,-1.,1.), s.r, s.b+smoothstep(.02,.4,s.g)*.12); }` });
    const g = new THREE.InstancedBufferGeometry(), q = new THREE.PlaneGeometry(2, 2); g.setAttribute('position', q.attributes.position); g.setIndex(q.index); this.a = new THREE.InstancedBufferAttribute(new Float32Array(MAX * 4), 4); this.b = new THREE.InstancedBufferAttribute(new Float32Array(MAX * 4), 4); g.setAttribute('aA', this.a); g.setAttribute('aB', this.b); this.g = g;
    this.mDrop = new THREE.ShaderMaterial({ depthTest: false, depthWrite: false, transparent: true, blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneFactor, blendSrcAlpha: THREE.OneFactor, blendDstAlpha: THREE.OneFactor, uniforms: { uAsp: { value: 2 } },
      vertexShader: 'attribute vec4 aA, aB; uniform float uAsp; varying vec2 vQ; varying vec4 vB; void main(){ vQ = position.xy; vB = aB; vec2 q = position.xy*aA.z*vec2(1.,aB.w); q = mat2(cos(aA.w),sin(aA.w),-sin(aA.w),cos(aA.w))*q; gl_Position = vec4((aA.xy+q/vec2(uAsp,1.))*2.-1.,0.,1.); }',
      fragmentShader: `varying vec2 vQ; varying vec4 vB; ${NOISE} void main(){ // vB: kind (0 water, 1 mud, 2 wash), amount, seed, stretch
        float r = length(vQ), t = atan(vQ.y,vQ.x), s = vB.z*91.7; if(r > 1.) discard;
        if(vB.x < .5){ float k = 1.-r*(1.05+.12*sin(t*2.+s)); gl_FragColor = vec4(0.,sqrt(max(k,0.))*vB.y,0.,0.); return; }
        if(vB.x > 1.5){ float n = fbm2(vQ*vec2(3.2,2.)+s), k = smoothstep(.30,.72,n+.25-r*.42)*smoothstep(1.,.55,r); gl_FragColor = vec4(k*vB.y*max(vB.w-1.,0.)*.5,k*vB.y,0.,0.); return; }
        // A splat: a thick middle with a ragged edge, fingers, and crumbs flung out beyond them.
        float e = .46+.22*(vnoise(vec2(t*1.6+s,s))-.5)+.30*pow(vnoise(vec2(t*3.4+s,s+4.)),3.), body = smoothstep(e,e-.13,r), bits = smoothstep(.70,.84,vnoise(vQ*8.5+s))*smoothstep(1.,.5,r)*smoothstep(e-.05,e+.15,r);
        float th = (.55+.55*vnoise(vQ*5.+s*2.))*(1.-.35*smoothstep(0.,e,e-r))+.35*exp(-pow((e-r-.05)*14.,2.)); gl_FragColor = vec4((body*th+bits*.8)*vB.y,body*.05*vB.y,0.,0.); }` });
    this.drops = new THREE.Mesh(g, this.mDrop); this.drops.frustumCulled = false; this.ds = new THREE.Scene(); this.ds.add(this.drops); this.u = { uBlade: new THREE.Vector4(REST, 0, PIVOT, R1) };
  }
  clear() { this.first = true; this.mess = this.water = 0; this.queue.length = 0; this.phase = -1; this.angle = REST; }
  drop(x, y, r, amt = 0.6) { this.queue.push([x, y, r, 0, 0, amt, R(), 1.15]); this.water += r * 1.2; }
  wash(k, muddy) { for (let i = 0; i < 3; i++) this.queue.push([rr(0.1, 0.9), rr(0.15, 0.85), rr(0.4, 0.8), R() * 6.28, 2, k * rr(0.5, 0.9), R(), 1 + muddy * 0.9]); this.water += k * 0.5; this.mess += k * muddy * 0.25; }
  /** A gob of mud. Once the picture is really dirty, new mud keeps to the sides so there is always something to steer by. */
  splat(size = 1) { const full = this.mess > (this.auto ? 1.5 : 2.4); let x = 0.5, y = 0.5; for (let i = 0; i < 8; i++) { x = R(); y = R(); const d = Math.hypot((x - 0.5) * 1.5, (y - 0.52) * 1.35); if (d > (full ? 0.62 : 0.24 + 0.22 * R())) break; } const r = (0.022 + 0.085 * R() ** 2.4) * size; this.queue.push([x, y, r, Math.atan2(y - 0.35, (x - 0.5) * 2) - 1.57 + rr(-0.4, 0.4), 1, rr(0.75, 1.25), R(), rr(1, 1.7)]); this.mess += r * r * 26 + r * 0.35; }
  wipe() { if (this.phase < 0) { this.phase = 0; this.dir = this.dir === 1 ? -1 : 1; this.events.push('wipe'); this.wipes++; } else this.again = true; }

  update(dt, aspect, speed) {
    const r = this.r; this.since += dt; if (this.queue.length === 0 && this.mess < 0.004 && this.water < 0.004 && this.phase < 0 && !this.first) { this.u.uBlade.y = 0; return null; }
    if (this.auto && this.phase < 0) { const need = this.mess + this.water * 0.30; if (need > 1.0) { this.wait += dt; if (this.wait > 0.7 && this.since > (need > 2 ? 2.2 : 4.5)) this.wipe(); } else this.wait = 0; }
    let w = this.mStep.uniforms.uWipe.value; w.z = 0;
    if (this.phase >= 0) { // out and back: -REST ... +REST, sweeping what lies between
      const old = this.angle, p = this.phase += dt / (STROKE + 0.14), a = (t) => lerp(-REST, REST, t * t * (3 - 2 * t)); this.angle = p < 1 ? a(p) : a(clamp(2.08 - p, 0, 1)); if (p >= 1 && !this.turned) { this.turned = true; this.events.push('turn'); }
      if (p <= 2.08) w.set(Math.min(old, this.angle), Math.max(old, this.angle), 1, this.wipes % 17 + (p > 1 ? 0.5 : 0)); if (Math.abs(old) > REST * 0.99 && p < 0.2) w.x = -REST;
      this.mess *= Math.exp(-dt * 1.9); this.water *= Math.exp(-dt * 3.2);
      if (p > 2.1) { this.phase = -1; this.turned = false; this.since = 0; this.wait = 0; this.angle = -REST; if (this.again || (this.auto && this.mess > 1.2)) { this.again = false; this.wipe(); } }
    }
    this.u.uBlade.set(this.angle, this.phase >= 0 ? 1 : 0, PIVOT, R1); this.water *= Math.exp(-dt * 0.55); this.mess *= Math.exp(-dt * 0.012);
    const s = this.mStep.uniforms, ac = r.autoClear; r.autoClear = false; s.tIn.value = this.A.texture; s.uDt.value = Math.min(dt, 0.05); s.uAsp.value = this.mOut.uniforms.uAsp.value = this.mDrop.uniforms.uAsp.value = aspect; s.uWind.value = smoothstep(4, 28, speed); s.uFade.value = this.first ? 0 : 1; this.first = false; this._q(this.mStep, this.B); [this.A, this.B] = [this.B, this.A];
    const n = Math.min(MAX, this.queue.length); if (n) { for (let i = 0; i < n; i++) { const q = this.queue[i]; this.a.setXYZW(i, q[0], q[1], q[2], q[3]); this.b.setXYZW(i, q[4], q[5], q[6], q[7]); } this.queue.length = 0; this.a.needsUpdate = this.b.needsUpdate = true; this.g.instanceCount = n; r.setRenderTarget(this.A); r.render(this.ds, this.cam); }
    this.mOut.uniforms.tIn.value = this.A.texture; this._q(this.mOut, this.out); r.setRenderTarget(null); r.autoClear = ac; return this.out.texture;
  }
  _q(m, to) { this.quad.material = m; this.r.setRenderTarget(to); this.r.render(this.qs, this.cam); }
}
