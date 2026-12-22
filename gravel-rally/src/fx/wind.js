// What the wind carries. The same gusts blow sand and tumbleweeds through the desert, leaves out of the autumn
// woods and loose snow over the pass. How strong it blows comes from Weather; the haze of sand itself is a pass in pipeline.js.
import * as THREE from 'three';
import { U, LAMPS, NOISE } from '../render/shared.js';
import { KIND } from './particles.js';
import { clamp, damp, lerp, sat, smoothstep } from '../core/util.js';

const R = Math.random, rr = (a, b) => a + (b - a) * R(), WD = [0.894, 0.447], WEEDS = 9, DEVILS = 3;
const PLANE = /* glsl */`uniform vec4 uPlane; uniform vec2 uPlaneAt; float plane(vec2 p){ return uPlane.x+dot(p-uPlaneAt,uPlane.yz); }`;     // the lie of the land round the car
const BLEND = { transparent: true, depthTest: false, depthWrite: false, blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneMinusSrcAlphaFactor };
const quads = (N) => { const g = new THREE.InstancedBufferGeometry(), q = new THREE.PlaneGeometry(1, 1), a = new Float32Array(N * 4); g.setAttribute('position', q.attributes.position); g.setIndex(q.index); for (let i = 0; i < N * 4; i++) a[i] = R(); g.setAttribute('aR', new THREE.InstancedBufferAttribute(a, 4)); g.instanceCount = 0; return g; };

export class Wind {
  /** detail: 0 few bits of everything, 1 High, 2 Ultra. */
  constructor(scene, land, fx, pipe, audio, detail) {
    this.scene = scene; this.land = land; this.fx = fx; this.audio = audio; this.detail = detail; const c = pipe.camU;
    this.lit = { uAmbient: U.uAmbient, uSunColor: U.uSunColor, uSunDir: U.uSunDir, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: U.uTailC, tDepth: c.tDepth, uNF: c.uNF, uRes: U.uResolution, uTime: U.uTime, uGT: U.uGT, uGust: U.uGust, uOrg: U.uOrg, uPlane: U.uPlane, uPlaneAt: U.uPlaneAt, uBlow: U.uBlow, tS1: { value: null }, uSM1: { value: new THREE.Matrix4() } };
    this._grains([1500, 9000, 20000][detail]); this._leaves([140, 420, 900][detail]); this._devils(); this._weeds();
  }

  /** Grains and ice crystals skipping along close to the ground, in sheets. */
  _grains(N) {
    const g = quads(N), m = new THREE.ShaderMaterial({ ...BLEND, uniforms: { ...this.lit, uVel: { value: new THREE.Vector3() }, uOff: { value: new THREE.Vector2() } },
      vertexShader: /* glsl */`attribute vec4 aR; uniform float uTime, uGT, uGust; uniform vec2 uOff, uOrg; uniform vec3 uVel, uSunDir, uSunColor, uAmbient; uniform vec4 uBlow; uniform highp sampler2DShadow tS1; uniform mat4 uSM1; varying vec2 vQ; varying float vA, vZ; varying vec3 vC; ${NOISE} ${LAMPS}
${PLANE}
void main(){ const vec2 W = vec2(.894,.447); float B = 52., sp = 6.5+4.5*aR.w; vec2 p = mod(aR.xz*B+W*uGT*sp+vec2(-W.y,W.x)*sin(uTime*(1.+aR.w)+aR.y*40.)*.5-uOff,B)-B*.5; vec2 wp = cameraPosition.xz+p;
  float hop = abs(sin(uTime*(3.+5.*aR.w)+aR.x*60.)), top = uBlow.w*3.2, h = top*pow(aR.y,3.)*(.35+.65*hop)+.02; vec3 w = vec3(wp.x,plane(wp)+h,wp.y); vec4 v = viewMatrix*vec4(w,1.); vZ = -v.z;
  vec2 q = wp+uOrg; float along = dot(q,W)-uGT*7., cr = dot(q,vec2(-W.y,W.x)), sheet = vnoise(vec2(along*.10,cr*.24))*.6+vnoise(vec2(along*.37,cr*.9))*.4;
  vec3 d = (viewMatrix*vec4((vec3(W.x*sp*uGust,0.,W.y*sp*uGust)-uVel)*.011,0.)).xyz; float l = length(d.xy), r = .0035+.0055*aR.w*aR.w+.00085*vZ; vec2 y = l > 1e-4 ? d.xy/l : vec2(0.,1.), x = vec2(-y.y,y.x); v.xy += x*position.x*2.*r+y*position.y*2.*(r+min(l,.6)*.5); vQ = position.xy*2.;
  float amt = max(uBlow.x,uBlow.y); vA = smoothstep(.8,3.,vZ)*smoothstep(B*.5,B*.3,length(p))*smoothstep(.66-.34*amt,.80-.22*amt,sheet)*min(1.,r/(r+l*.16))*min(amt*1.6,1.);
  vec4 c = uSM1*vec4(w,1.); vec3 s = c.xyz/c.w; float sh = max(abs(s.x-.5),abs(s.y-.5)) < .49 ? texture(tS1,vec3(s.xy,s.z-.0006)) : .8, fw = max(dot(normalize(w-cameraPosition),uSunDir),0.);
  vec3 base = mix(vec3(.80,.47,.25),vec3(.92,.95,1.),step(uBlow.x,uBlow.y)); vC = base*(uAmbient*1.5+uSunColor*sh*(.20+.55*pow(fw,6.)+.6*step(.93,aR.w))+lampsAt(w)*.5); gl_Position = vA < .01 ? vec4(2.,2.,2.,1.) : projectionMatrix*v; }`,
      fragmentShader: 'uniform sampler2D tDepth; uniform vec2 uNF, uRes; varying vec2 vQ; varying float vA, vZ; varying vec3 vC; void main(){ float r = dot(vQ,vQ); if(r > 1.) discard; float d = texture2D(tDepth,gl_FragCoord.xy/uRes).r, z = uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x)); if(z < vZ) discard; float a = vA*(1.-r); gl_FragColor = vec4(vC*a,a); }' });
    this.grains = this._add(g, m); this.grainN = N;
  }

  /** Leaves coming down off the trees and off along the road. */
  _leaves(N) {
    const g = quads(N), m = new THREE.ShaderMaterial({ ...BLEND, side: THREE.DoubleSide, uniforms: { ...this.lit, uOff: { value: new THREE.Vector2() } },
      vertexShader: /* glsl */`attribute vec4 aR; uniform float uTime, uGT, uGust; uniform vec2 uOff; uniform vec3 uSunDir, uSunColor, uAmbient; uniform highp sampler2DShadow tS1; uniform mat4 uSM1; varying vec2 vQ; varying float vA, vZ; varying vec3 vC; ${LAMPS}
${PLANE}
void main(){ const vec2 W = vec2(.894,.447); const float B = 44.; float sp = 2.6+2.6*aR.w, tt = uTime*(.075+.05*aR.w)+aR.y; vec2 sway = vec2(sin(uTime*(1.1+aR.w)+aR.x*50.),cos(uTime*(.9+aR.w)+aR.z*50.))*.7; vec2 p = mod(aR.xz*B+W*uGT*sp+sway-uOff,B)-B*.5, wp = cameraPosition.xz+p;
  float y = fract(-tt), low = smoothstep(.25,.0,y); float h = 8.5*y*y+.05+low*.35*min(uGust,2.)*abs(sin(uTime*3.+aR.w*40.)); vec3 w = vec3(wp.x,plane(wp)+h,wp.y);
  float a = uTime*(1.6+3.6*aR.w)*(1.+.4*min(uGust,2.))+aR.x*40., b = uTime*(1.2+2.4*aR.x)+aR.w*50.; vec3 X = vec3(cos(a),sin(a)*sin(b),sin(a)*cos(b)), Y = vec3(0.,cos(b),-sin(b)), N = cross(X,Y); float s = .036+.038*fract(aR.w*7.); w += (X*position.x+Y*position.y)*2.*s; vQ = position.xy*2.;
  vec4 v = viewMatrix*vec4(w,1.); vZ = -v.z; vA = smoothstep(.7,1.8,vZ)*smoothstep(B*.5,B*.34,length(p))*smoothstep(0.,.03,y)*smoothstep(1.,.9,y);
  vec4 c = uSM1*vec4(w,1.); vec3 q = c.xyz/c.w; float sh = max(abs(q.x-.5),abs(q.y-.5)) < .49 ? texture(tS1,vec3(q.xy,q.z-.0006)) : .8, nl = dot(N,uSunDir), back = step(dot(N,cameraPosition-w)*nl,0.), k = fract(aR.w*13.);
  vec3 col = k < .34 ? vec3(.62,.24,.03) : k < .62 ? vec3(.70,.42,.05) : k < .84 ? vec3(.46,.07,.025) : vec3(.26,.13,.05); vC = col*(uAmbient*1.1+uSunColor*sh*abs(nl)*mix(.32,.62,back)+lampsAt(w)*.35); gl_Position = vA < .01 ? vec4(2.,2.,2.,1.) : projectionMatrix*v; }`,
      fragmentShader: 'uniform sampler2D tDepth; uniform vec2 uNF, uRes; varying vec2 vQ; varying float vA, vZ; varying vec3 vC; void main(){ float y = vQ.y, w = .70*sqrt(max(1.-y*y,0.))*(1.-.35*y)*(.80+.20*cos(y*13.)), e = w-abs(vQ.x); if(e < 0.) discard; float d = texture2D(tDepth,gl_FragCoord.xy/uRes).r, z = uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x)); if(z < vZ) discard; float vein = 1.+.35*exp(-vQ.x*vQ.x*300.); gl_FragColor = vec4(vC*vein*vA,vA); }' });
    this.leaves = this._add(g, m); this.leafN = N;
  }

  /** Whirlwinds: a hollow, turning column of dust. */
  _devils() {
    const g = new THREE.InstancedBufferGeometry(), q = new THREE.PlaneGeometry(2, 1, 1, 1); q.translate(0, 0.5, 0); g.setAttribute('position', q.attributes.position); g.setIndex(q.index); this.dA = new THREE.InstancedBufferAttribute(new Float32Array(DEVILS * 4), 4); this.dB = new THREE.InstancedBufferAttribute(new Float32Array(DEVILS * 4), 4); g.setAttribute('aD', this.dA); g.setAttribute('aE', this.dB); g.instanceCount = 0;
    const m = new THREE.ShaderMaterial({ ...BLEND, uniforms: this.lit, vertexShader: /* glsl */`attribute vec4 aD, aE; varying vec2 vQ; varying vec4 vE; varying float vZ, vK; varying vec3 vS;
void main(){ vec3 to = aD.xyz-cameraPosition; vec2 r = normalize(vec2(-to.z,to.x)); vec3 w = aD.xyz+vec3(r.x,0.,r.y)*position.x*aE.x+vec3(0.,position.y*aE.y,0.); vQ = position.xy; vE = aE; vK = aD.w; vS = vec3(r.x,0.,r.y); vec4 v = viewMatrix*vec4(w,1.); vZ = -v.z; gl_Position = projectionMatrix*v; }`,
      fragmentShader: /* glsl */`uniform sampler2D tDepth; uniform vec2 uNF, uRes; uniform float uTime; uniform vec3 uAmbient, uSunColor, uSunDir; varying vec2 vQ; varying vec4 vE; varying float vZ, vK; varying vec3 vS; ${NOISE}
void main(){ float y = vQ.y, lean = (.20*sin(y*3.1+uTime*.7+vE.w)+.08*sin(y*8.-uTime*1.3))*y, x = vQ.x-lean, r = .10+.42*pow(y,.85)+.03*sin(y*22.-uTime*5.), X = x/r, skirt = exp(-y*13.)*smoothstep(1.,.2,abs(vQ.x));
  float a = 0.; if(abs(X) < 1.){ float th = asin(X), sp = uTime*4.2/(.5+y); float f = vnoise(vec2((th-sp)*1.9+y*7.,y*9.-uTime*1.7)+vE.w), b = vnoise(vec2((3.1416-th-sp)*1.9+y*7.,y*9.-uTime*1.7)+vE.w), fine = vnoise(vec2((th-sp)*7.+y*20.,y*30.-uTime*4.)); a = (.55*f*f+.35*b*b+.18*fine)*(.45+.75*smoothstep(.3,.95,abs(X)))*smoothstep(1.,.86,abs(X)); }
  a = a*smoothstep(1.,.45,y)*1.25+skirt*(.35+.5*vnoise(vec2(vQ.x*7.-uTime*2.5,y*20.-uTime*1.5))); float d = texture2D(tDepth,gl_FragCoord.xy/uRes).r, z = uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x)); a *= vK*clamp((z-vZ)/2.5+.5,0.,1.)*smoothstep(2.,9.,vZ)*exp(-vZ*.0035); if(a < .004) discard;
  float side = clamp(X,-1.,1.)*dot(vS,uSunDir), fw = pow(max(dot(normalize(vec3(0.,0.,-1.)),(viewMatrix*vec4(uSunDir,0.)).xyz),0.),4.); vec3 c = vec3(.78,.43,.22)*(uAmbient*1.05+uSunColor*(.17+.13*side+.35*fw)); a = min(a,.86); gl_FragColor = vec4(c*a,a); }` });
    this.devil = this._add(g, m); this.D = Array.from({ length: DEVILS }, () => ({ k: 0, life: 0, wait: rr(3, 16) }));
  }

  /** A tumbleweed is a ball of dry curved twigs. */
  _weeds() {
    const pos = [], nor = [], col = [], idx = [], v = new THREE.Vector3(), a = new THREE.Vector3(), b = new THREE.Vector3(), c = new THREE.Vector3(), t = new THREE.Vector3(), rnd = () => new THREE.Vector3(R() - 0.5, R() - 0.5, R() - 0.5).normalize();
    for (let i = 0; i < 74; i++) { a.copy(rnd()); b.copy(rnd()).cross(a).normalize(); const rad = rr(0.22, 0.34), len = rr(1.3, 3.6); c.copy(rnd()).multiplyScalar(rr(0.05, 0.22)); const wide = rr(0.005, 0.011), base = pos.length / 3, sh = rr(0.6, 1.2), S = 8;
      for (let k = 0; k <= S; k++) { const th = (k / S) * len, w = wide * (1 - 0.6 * k / S); v.copy(a).multiplyScalar(Math.cos(th)).addScaledVector(b, Math.sin(th)); t.crossVectors(a, b).multiplyScalar(k % 2 ? 0.02 : -0.02); for (const s of [-1, 1]) { pos.push(c.x + v.x * rad + t.x * 0.8 + s * w * (a.y - b.z), c.y + v.y * rad + t.y * 0.8 + s * w * (b.x + 0.4), c.z + v.z * rad + t.z * 0.8 + s * w * (a.x - b.y)); nor.push(v.x, v.y, v.z); col.push(0.50 * sh, 0.35 * sh, 0.18 * sh); } if (k < S) { const q = base + k * 2; idx.push(q, q + 1, q + 2, q + 2, q + 1, q + 3); } } }
    const g = new THREE.BufferGeometry(); g.setAttribute('position', new THREE.Float32BufferAttribute(pos, 3)); g.setAttribute('normal', new THREE.Float32BufferAttribute(nor, 3)); g.setAttribute('color', new THREE.Float32BufferAttribute(col, 3)); g.setIndex(idx);
    const mesh = this.weed = new THREE.InstancedMesh(g, new THREE.MeshStandardMaterial({ vertexColors: true, roughness: 0.95, side: THREE.DoubleSide }), WEEDS); mesh.frustumCulled = false; mesh.castShadow = mesh.receiveShadow = true; mesh.count = 0; mesh.instanceMatrix.setUsage(THREE.DynamicDrawUsage); this.scene.add(mesh);
    this.T = Array.from({ length: WEEDS }, () => ({ on: false, p: new THREE.Vector3(), v: new THREE.Vector3(), q: new THREE.Quaternion(), s: 1, wait: rr(0, 6) })); this._m = new THREE.Matrix4(); this._q = new THREE.Quaternion(); this._a = new THREE.Vector3(); this._s = new THREE.Vector3();
  }
  _add(g, m) { const o = new THREE.Mesh(g, m); o.frustumCulled = false; o.layers.enableAll(); o.visible = false; this.fx.p.scene.add(o); return o; }
  clear() { for (const t of this.T) t.on = false; for (const d of this.D) { d.life = 0; d.k = 0; } }

  update(dt, car, camera, origin, wx, shadows) {
    const L = this.land, x = car.pos.x, z = car.pos.z, ox = origin.x, oz = origin.z, B = U.uBlow.value, W = U.uGust.value; dt = Math.min(dt, 0.05);
    // The lie of the land, so that what flies follows it.
    const e = 14, y0 = L.height(x, z), sx = (L.height(x + e, z) - L.height(x - e, z)) / (2 * e), sz = (L.height(x, z + e) - L.height(x, z - e)) / (2 * e), P = U.uPlane.value, k = this.o1 === ox && this.o2 === oz ? damp(5, Math.max(dt, 1e-3)) : 1; this.o1 = ox; this.o2 = oz;
    P.set(k === 1 ? y0 : lerp(P.x, y0, Math.min(1, k * 2.5)), lerp(P.y, clamp(sx, -0.35, 0.35), k), lerp(P.z, clamp(sz, -0.35, 0.35), k), 0); U.uPlaneAt.value.set(x - ox, z - oz);
    const s = shadows.lights[1].shadow, ok = !!s.map; this.lit.tS1.value = ok ? s.map.depthTexture : null; this.lit.uSM1.value.copy(s.matrix);
    const amt = Math.max(B.x, B.y), gr = this.grains, lv = this.leaves; gr.visible = ok && amt > 0.02; if (gr.visible) { gr.geometry.instanceCount = Math.floor(this.grainN * sat(0.25 + amt)); gr.material.uniforms.uOff.value.set((camera.position.x + ox) % 52, (camera.position.z + oz) % 52); gr.material.uniforms.uVel.value.set(car.vel.x, 0, car.vel.z); }
    const leaf = wx.P[1] * (1 - wx.snowHere) * sat(W * 2) * (0.35 + 0.65 * sat(W * 0.6)); lv.visible = ok && leaf > 0.02; if (lv.visible) { lv.geometry.instanceCount = Math.floor(this.leafN * leaf); lv.material.uniforms.uOff.value.set((camera.position.x + ox) % 44, (camera.position.z + oz) % 44); }
    const dry = wx.P[3] > 0.55 && wx.now.rain < 0.1 && wx.snowHere < 0.4; this._roll(dt, car, ox, oz, dry ? W : 0); this._whirl(dt, car, ox, oz, dry && this.detail > 0 && wx.now.night < 0.5 ? W : 0);
  }

  _roll(dt, car, ox, oz, W) {
    const L = this.land, R_ = L.road; let n = 0;
    for (const t of this.T) {
      if (!t.on) { if (W < 0.25 || (t.wait -= dt * (0.4 + W)) > 0) continue; const s = car.s + rr(26, 105), p = R_.sample(s, {}), back = rr(8, 46); t.on = true; t.s = rr(0.75, 1.55); t.k = rr(0.7, 1.25); t.p.set(p.x - WD[0] * back + rr(-9, 9), 0, p.z - WD[1] * back + rr(-9, 9)); t.p.y = L.height(t.p.x, t.p.z) + 0.4 * t.s; t.v.set(0, 0, 0); t.age = 0; }
      t.age += dt; const r = 0.36 * t.s, sp = (1.4 + 4.6 * W) * t.k, a = 1 - Math.exp(-dt * (0.5 + 0.35 * W)), wob = Math.sin(t.age * 1.7 + t.k * 20) * 0.35; t.v.x += ((WD[0] - WD[1] * wob) * sp - t.v.x) * a; t.v.z += ((WD[1] + WD[0] * wob) * sp - t.v.z) * a; t.v.y -= 6.5 * dt; t.p.addScaledVector(t.v, dt);
      const g = L.height(t.p.x, t.p.z) + r * 0.92; if (t.p.y < g) { t.p.y = g; const v = Math.hypot(t.v.x, t.v.z); t.v.y = Math.max(0, -t.v.y * 0.5) + (R() < 0.35 ? rr(0.2, 0.5) * v * 0.5 : 0); }
      const v = Math.hypot(t.v.x, t.v.z); if (v > 0.05) t.q.premultiply(this._q.setFromAxisAngle(this._a.set(t.v.z / v, 0, -t.v.x / v), (v * dt) / r));
      const dx = t.p.x - car.pos.x, dy = t.p.y - car.pos.y, dz = t.p.z - car.pos.z, d = Math.hypot(dx, dz), lz = dx * car.Z.x + dy * car.Z.y + dz * car.Z.z, lx = dx * car.X.x + dy * car.X.y + dz * car.X.z;
      if (Math.abs(lx) < 0.86 + r && Math.abs(lz) < 2.1 + r && dy < 1.1 + r) { this._burst(t, car, ox, oz); t.on = false; t.wait = rr(2, 12); continue; }
      if (d > 135 || t.age > 40 || (W <= 0 && t.age > 6)) { t.on = false; t.wait = rr(1, 10); continue; }
      this._s.setScalar(t.s); this.weed.setMatrixAt(n++, this._m.compose(this._a.set(t.p.x - ox, t.p.y, t.p.z - oz), t.q, this._s));
    }
    this.weed.count = n; if (n) this.weed.instanceMatrix.needsUpdate = true;
  }
  _burst(t, car, ox, oz) {
    const P = this.fx.p, x = t.p.x - ox, y = t.p.y, z = t.p.z - oz; for (let i = 0; i < 46; i++) { const c = rr(0.6, 1.2); P.emit(x + rr(-0.35, 0.35), y + rr(-0.3, 0.35), z + rr(-0.35, 0.35), car.vel.x * rr(0.3, 1.0) + rr(-3, 3), rr(0.5, 4.6), car.vel.z * rr(0.3, 1.0) + rr(-3, 3), rr(0.7, 1.8), rr(0.012, 0.05), rr(0.012, 0.05), 0.9, 6, [0.46 * c, 0.31 * c, 0.15 * c], 1, KIND.LEAF ?? 7, y - 0.4); }
    for (let i = 0; i < 6; i++) P.emit(x, y, z, car.vel.x * 0.4 + rr(-2, 2), rr(0.3, 2), car.vel.z * 0.4 + rr(-2, 2), rr(0.6, 1.4), 0.25, rr(0.9, 1.7), 1.6, 0.2, [0.56, 0.31, 0.165], 0.28, KIND.DUST ?? 0, y - 0.4);
    if (this.audio.ready) this.audio.play('snap', 0.42, { rate: rr(1.5, 1.9), rev: 0.15 }); this.hits = (this.hits || 0) + 1;
  }

  _whirl(dt, car, ox, oz, W) {
    const L = this.land; let n = 0;
    for (const d of this.D) {
      if (d.life <= 0) { if (W < 0.45 || (d.wait -= dt * W) > 0) continue; const p = L.road.sample(car.s + rr(55, 150), {}), o = rr(10, 60) * (R() < 0.5 ? -1 : 1); d.life = d.full = rr(12, 26); d.x = p.x - WD[0] * 14 + Math.cos(p.th) * o; d.z = p.z - WD[1] * 14 - Math.sin(p.th) * o; d.w = rr(3.2, 6.5); d.h = rr(13, 30); d.seed = R() * 50; d.t = R() * 9; d.y = L.height(d.x, d.z); }
      d.life -= dt; d.t += dt; const v = 1.4 + 2.2 * W; d.x += (WD[0] * v + Math.sin(d.t * 0.7) * 2.2) * dt; d.z += (WD[1] * v + Math.cos(d.t * 0.53) * 2.2) * dt; d.y += (L.height(d.x, d.z) - 0.3 - d.y) * damp(6, Math.max(dt, 1e-3)); d.k = smoothstep(0, 3, d.full - d.life) * smoothstep(0, 4, d.life) * sat(0.4 + W * 0.6) * (W > 0 ? 1 : 0.4);
      const near = Math.hypot(d.x - car.pos.x, d.z - car.pos.z); if (near < d.w * 0.75 && d.k > 0.4) { this.inside = 1; if (!d.hit) { d.hit = true; for (let i = 0; i < 4; i++) this.fx.lens.splat(0.4); if (this.audio.ready) this.audio.play('flap', 0.5, { rate: 0.5 }); } } else if (near > 30) d.hit = false; if (near > 260) d.life = 0; if (d.life <= 0) { d.wait = rr(8, 30); continue; }
      this.dA.setXYZW(n, d.x - ox, d.y, d.z - oz, d.k); this.dB.setXYZW(n, d.w, d.h, 1, d.seed); n++;
    }
    this.devil.geometry.instanceCount = n; this.devil.visible = n > 0; if (n) this.dA.needsUpdate = this.dB.needsUpdate = true;
  }
}
