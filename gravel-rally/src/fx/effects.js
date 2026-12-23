// Decides what the car throws up, frame by frame, from what each tyre is doing.
import * as THREE from 'three';
import { U, LAMPS, NOISE } from '../render/shared.js';
import { Particles, KIND } from './particles.js';
import { GroundSim } from './ground-sim.js';
import { Sheets } from './sheets.js';
import { Spray, FROM } from './spray.js';
import { Lens } from './lens.js';
import { clamp, lerp, sat, smoothstep, damp } from '../core/util.js';

const R = Math.random, rr = (a, b) => a + (b - a) * Math.random();
const DUST0 = [0.50, 0.40, 0.29], STONE0 = [0.36, 0.32, 0.28], MUDS0 = [0.17, 0.112, 0.066], MUDC0 = [0.20, 0.138, 0.085];
const DUST = [0.50, 0.40, 0.29], MUDC = [0.20, 0.138, 0.085], WATER = [0.63, 0.595, 0.53], STONE = [0.36, 0.32, 0.28], MIST = [0.72, 0.68, 0.61];
const SMOKE = [0.66, 0.66, 0.68], CLAYD = [0.60, 0.30, 0.17], CLAYM = [0.30, 0.088, 0.036], PALED = [0.74, 0.70, 0.62], PALES = [0.72, 0.68, 0.60];
const SNOW = [0.80, 0.85, 0.92], SLUSH = [0.60, 0.65, 0.70], MUDW = [0.27, 0.18, 0.105], MILKY = [0.60, 0.48, 0.345], MUDS = [0.17, 0.112, 0.066];
// What the ground is made of changes along the way, so the colours above are the ones in use right now.
const HOME = { DUST: [...DUST], MUDC: [...MUDC], WATER: [...WATER], STONE: [...STONE], MUDW: [...MUDW], MUDS: [...MUDS] }, RED = { DUST: [0.62, 0.36, 0.20], MUDC: [0.40, 0.19, 0.09], WATER: [0.60, 0.44, 0.32], STONE: [0.42, 0.25, 0.16], MUDW: [0.36, 0.19, 0.10], MUDS: [0.28, 0.13, 0.065] };
const SANDC = [0.56, 0.31, 0.165];
const mixc = (a, b, k) => [a[0] + (b[0] - a[0]) * k, a[1] + (b[1] - a[1]) * k, a[2] + (b[2] - a[2]) * k];
const V = (x = 0, y = 0, z = 0) => new THREE.Vector3(x, y, z);

export class Effects {
  constructor(renderer, pipe, land, scene, quality, drops) {
    this.r = renderer; this.pipe = pipe; this.land = land; this.p = new Particles(pipe); this.level = { dust: 0, stones: 0, mud: 0, splash: 0, water: 0, snow: 0, burst: 0 }; this.E = 1; this.blots = []; this.soil = [0, 1, 2, 3].map(() => ({ q: 0, col: MUDS })); this.mudCol = MUDS;
    this.acc = [0, 1, 2, 3].map(() => ({ d: 0, s: 0, m: 0, w: 0, g: 0, wet: false, px: 0, pz: 0, on: false, ring: 0, hit: 0, u: 0, lx: 0, lz: 0, sp: [0, 0, 0, 0] })); this.ringI = 0; this.blobT = 0; this.blobI = 0; this.wetTyre = 0;
    this.blobs = pipe.mHalf.uniforms.uDust.value; this.amount = 1;
    this.sim = new GroundSim(renderer, scene, quality);
    this.sheets = new Sheets(pipe, this.p.scene); this.spray = new Spray(pipe, this.p.scene, drops); this.lens = new Lens(renderer, this.sim.cam);
    this._rain(pipe); this._snowfall(pipe); this._veil(pipe); this.look({ snowHere: 0, P: [1, 0, 0, 0] });
  }
  /** Colours of what flies, by place and by how much snow lies here. w: Weather. */
  look(w) {
    const s = this.snow = w.snowHere, d = this.des = w.P[3], now = { DUST, MUDC, WATER, STONE, MUDW, MUDS }; if (d !== this._d) { this._d = d; for (const k in now) for (let i = 0; i < 3; i++) now[k][i] = lerp(HOME[k][i], RED[k][i], d); }
    this.cDust = s > 0.5 ? SNOW : DUST; this.cStone = s > 0.5 ? SNOW : STONE; this.pipe.mHalf.uniforms.uDustCol.value.setRGB(...mixc(mixc([0.8, 0.68, 0.5], [0.95, 0.58, 0.36], d), [0.85, 0.9, 1], s));
  }

  _rain(pipe) {
    const N = this.rainN = 16000, g = new THREE.InstancedBufferGeometry(); g.setAttribute('position', new THREE.PlaneGeometry(1, 1).attributes.position); g.setIndex(new THREE.PlaneGeometry(1, 1).index); const a = new Float32Array(N * 4); for (let i = 0; i < N * 4; i++) a[i] = R(); g.setAttribute('aR', new THREE.InstancedBufferAttribute(a, 4)); g.instanceCount = N;
    const m = new THREE.ShaderMaterial({ transparent: true, depthTest: false, depthWrite: false, uniforms: { uTime: U.uTime, uGT: U.uGT, uAmbient: U.uAmbient, uVel: { value: V() }, uRain: U.uRain, uGust: U.uGust, uRes: U.uResolution, uOff: { value: V() }, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: U.uTailC, tDepth: pipe.camU.tDepth, uNF: pipe.camU.uNF }, blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneMinusSrcAlphaFactor,
      vertexShader: 'attribute vec4 aR; uniform float uTime, uGT, uRain, uGust; uniform vec3 uVel, uOff; varying float vA, vX, vZ; varying vec3 vL; ' + LAMPS + ' void main(){ vec3 B = vec3(40.,18.,40.); vec3 f = vec3(1.4*uGust,-9.5,.7*uGust)*(.85+.3*aR.w); vec3 p = mod(aR.xyz*B+vec3(1.4*uGT,-9.5*uTime,.7*uGT)*(.85+.3*aR.w)-uOff,B)-B*.5; vec3 rel = f-uVel; vec3 w = cameraPosition+p; vec4 v = viewMatrix*vec4(w,1.); vec3 d = (viewMatrix*vec4(rel*(.012+.012*min(uRain,1.6)),0.)).xyz; vec2 s = normalize(vec2(-d.y,d.x)+1e-5)*(.0024+.0010*min(uRain,1.5)+.0011*-v.z); v.xyz += d*position.y; v.xy += s*position.x; vX = position.x*2.; vZ = -v.z; vA = smoothstep(.4,2.,vZ)*smoothstep(20.,10.,length(p)); vL = lampsAt(w); gl_Position = projectionMatrix*v; }',
      fragmentShader: 'varying vec3 vL; uniform vec3 uAmbient; uniform float uRain; uniform sampler2D tDepth; uniform vec2 uNF, uRes; varying float vA, vX, vZ; void main(){ float d = texture2D(tDepth,gl_FragCoord.xy/uRes).r, z = uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x)); if(z < vZ) discard; float a = vA*(.24+.12*min(uRain,1.6))*(1.-vX*vX); gl_FragColor = vec4((uAmbient*2.1+vL*1.5)*a,a*.5); }' });
    this.rain = new THREE.Mesh(g, m); this.rain.frustumCulled = false; this.rain.layers.enableAll(); this.rain.visible = false; this.p.scene.add(this.rain); this.rm = m;
  }

  _snowfall(pipe) {
    const N = this.flakeN = 42000, g = new THREE.InstancedBufferGeometry(), q = new THREE.PlaneGeometry(1, 1); g.setAttribute('position', q.attributes.position); g.setIndex(q.index); const a = new Float32Array(N * 4); for (let i = 0; i < N * 4; i++) a[i] = R(); g.setAttribute('aR', new THREE.InstancedBufferAttribute(a, 4)); g.instanceCount = N;
    const m = new THREE.ShaderMaterial({ transparent: true, depthTest: false, depthWrite: false, uniforms: { uTime: U.uTime, uGT: U.uGT, uGust: U.uGust, uAmbient: U.uAmbient, uSunColor: U.uSunColor, uSunDir: U.uSunDir, uVel: { value: V() }, uRes: U.uResolution, uOff: { value: V() }, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: U.uTailC, tDepth: pipe.camU.tDepth, uNF: pipe.camU.uNF }, blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneMinusSrcAlphaFactor,
      vertexShader: /* glsl */`attribute vec4 aR; uniform float uTime, uGT, uGust; uniform vec3 uVel, uOff, uSunColor, uSunDir, uAmbient; varying vec2 vQ; varying float vA, vZ; varying vec3 vC; ${LAMPS}
void main(){ vec3 B = vec3(46.,20.,46.); float gu = uGust*(1.+.25*sin(uTime*.7+aR.y*3.)); vec3 f = vec3(1.5*uGust,-1.25-.7*aR.w-.25*uGust,.8*uGust); vec3 p = aR.xyz*B+vec3(1.5*uGT,-(1.25+.7*aR.w)*uTime-.25*uGT,.8*uGT)-uOff; p.x += sin(uTime*1.3+aR.w*40.)*.35+gu*.2; p.z += cos(uTime*1.1+aR.x*50.)*.35; p = mod(p,B)-B*.5;
  vec3 w = cameraPosition+p; vec4 v = viewMatrix*vec4(w,1.); vZ = -v.z; vec3 d = (viewMatrix*vec4((f-uVel)*.0085,0.)).xyz; float l = length(d.xy), r = .017+.040*aR.w*aR.w*aR.w+.0021*vZ; vec2 y = l > 1e-4 ? d.xy/l : vec2(0.,1.), x = vec2(-y.y,y.x);
  v.xy += x*position.x*2.*r + y*position.y*2.*(r+l*.5); vQ = position.xy*2.; vA = smoothstep(.5,2.2,vZ)*smoothstep(23.,12.,length(p))*min(1.,r/(r+l*.22));
  float fw = pow(max(dot(normalize(p),uSunDir),0.),5.); vC = uAmbient*2.4+uSunColor*(.13+.30*fw)+lampsAt(w)*.8; gl_Position = projectionMatrix*v; }`,
      fragmentShader: 'uniform sampler2D tDepth; uniform vec2 uNF, uRes; varying vec2 vQ; varying float vA, vZ; varying vec3 vC; void main(){ float r = dot(vQ,vQ); if(r > 1.) discard; float d = texture2D(tDepth,gl_FragCoord.xy/uRes).r, z = uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x)); if(z < vZ) discard; float a = vA*(1.-r)*.95; gl_FragColor = vec4(vC*a,a*.8); }' });
    this.flakes = new THREE.Mesh(g, m); this.flakes.frustumCulled = false; this.flakes.layers.enableAll(); this.flakes.visible = false; this.p.scene.add(this.flakes); this.fm = m;
  }

  /** Rain and snow too far off to draw one by one: layers of streaks and flakes that hang between you and the trees. */
  _veil(pipe) {
    const c = pipe.camU, g = new THREE.PlaneGeometry(2, 2), m = new THREE.ShaderMaterial({ transparent: true, depthTest: false, depthWrite: false, blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneMinusSrcAlphaFactor,
      uniforms: { uTime: U.uTime, uGT: U.uGT, uRain: U.uRain, uFall: U.uFall, uGust: U.uGust, uAmbient: U.uAmbient, uSunColor: U.uSunColor, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: U.uTailC, tDepth: c.tDepth, uNF: c.uNF, uInvProj: c.uInvProj, uInvView: c.uInvView },
      vertexShader: 'varying vec2 vUv; void main(){ vUv = uv; gl_Position = vec4(position.xy,0.,1.); }',
      fragmentShader: /* glsl */`varying vec2 vUv; uniform sampler2D tDepth; uniform vec2 uNF; uniform mat4 uInvProj, uInvView; uniform float uTime, uGT, uRain, uFall, uGust; uniform vec3 uAmbient, uSunColor; ${NOISE} ${LAMPS}
void main(){
  float d = textureLod(tDepth,vUv,0.).r, z = uNF.x*uNF.y/(uNF.y-d*(uNF.y-uNF.x)); vec4 v = uInvProj*vec4(vUv*2.-1.,1.,1.); vec3 P = v.xyz/v.z*-1., dir = mat3(uInvView)*P; float flat_ = length(dir.xz); dir /= flat_; // one metre away on the level
  float ang = atan(dir.x,dir.z)/6.2831853, a = 0., b = 0.; vec3 eye = uInvView[3].xyz, lamp = vec3(0.); float up = 1.-smoothstep(1.,2.2,abs(dir.y));
  for(int i=0;i<4;i++){
    float D = 9.*pow(1.95,float(i)), see = smoothstep(D*.75,D*1.1,z*flat_)*up; if(see <= 0.) continue; float fi = float(i), gust = .45+.9*vnoise(vec2(ang*9.+.10*uGT+fi*3., dir.y*1.5-uTime*.22+fi)); float s = 0.;
    if(uRain > .01){ float n = floor(D*(74.-fi*13.)); vec2 q = vec2(ang*n, dir.y*D*(.62-.07*fi)+uTime*(7.4-.5*fi)); q.x += dir.y*D*uGust*(3.2-.6*fi); float id = floor(q.x); vec2 h = hash22(vec2(mod(id,n),fi*17.)); q.y += h.y*9.; vec2 r = hash22(vec2(mod(id,n)+.5,floor(q.y)+fi*31.)); float f = fract(q.y);
      s += step(1.-.17*min(uRain,1.8)-.03,r.x)*(1.-smoothstep(.04,.42,abs(fract(q.x)-.5)))*smoothstep(0.,.35,f)*smoothstep(1.,.45,f)*(.25+.75*r.y*r.y)*.52*min(uRain+.2,1.3); }
    if(uFall > .01) for(int j=0;j<2;j++){ float fj = float(j), cell = (.50+.26*fi+.13*fi*fi)*(1.+.37*fj), n = floor(6.2831853*D/cell), u = n/(6.2831853*D); vec2 q = vec2(ang*n, (dir.y*D+uTime*(1.3+.5*fj)+.2*uGT)*u+fj*7.3); q.x += (uGT*(1.5+.6*fj)+sin(uTime*(.8+.3*fj)+q.y*.7+fi)*.25)*u; vec2 id = floor(q), h = hash22(vec2(mod(id.x,n),id.y)+fi*19.+fj*53.), h2 = hash22(id.yx+fi*7.+fj*11.+vec2(mod(id.x,n)-id.x,0.).yx); float R = (.022+.0016*D)*(.6+.9*h2.x*h2.x)*u, r = length(fract(q)-R-(1.-2.*R)*h);
      s += step(h2.y,.12+.40*min(uFall,2.))*smoothstep(R,R*.35,r)*(.45+.55*h2.x); }
    float k = clamp(s*see*gust,0.,1.); a = max(a,k); lamp += lampsAt(eye+dir*D)*k*.35;
  }
  // The fine stuff behind all that: moving curtains.
  float cur = (.12*max(uRain-.5,0.)+.13*max(uFall-.5,0.))*smoothstep(.35,.8,fbm2(vec2(ang*26.+.12*uGT, dir.y*2.6-uTime*.35)+uTime*.05))*smoothstep(12.,50.,z)*up;
  float w = clamp(uFall*3.,0.,1.); vec3 col = uAmbient*mix(1.5,2.3,w)+uSunColor*.05; gl_FragColor = vec4(col*a*mix(.75,1.,w)+lamp+col*.8*cur, a*mix(.42,.85,w)+cur);
}` });
    this.veil = new THREE.Mesh(g, m); this.veil.frustumCulled = false; this.veil.layers.enableAll(); this.veil.renderOrder = -5; this.veil.visible = false; this.p.scene.add(this.veil);
  }

  reset() { this.p.clear(); this.sheets.clear(); this.spray.clear(); this.falls = []; this.sim.reset(); this.lens.clear(); for (const b of this.blobs) b.w = 0; }

  /** Called once per drawn frame. */
  update(dt, car, model, camera, origin, shadows) {
    const P = this.p, wh = car.wheels, sp = car.speed, vx = car.vel.x, vz = car.vel.z, ox = origin.x, oz = origin.z, L = this.level, wet = U.uWet.value, open = 1 - (this.cover || 0), rain = U.uRain.value * open, fall = U.uFall.value * open, E = this.E, Es = Math.sqrt(E), snowy = this.snow > 0.5, sandy = this.des > 0.5; dt = Math.min(dt, 0.05);
    if (this.ox !== ox || this.oz !== oz) { P.clear(); this.spray.clear(); for (const b of this.blobs) b.w = 0; this.ox = ox; this.oz = oz; }
    this.vx = vx; this.vz = vz; let dust = 0, stones = 0, mud = 0, water = 0, burst = 0, powder = 0, murk = 0; const X = car.X, Z = car.Z;
    for (const w of wh) {
      const a = this.acc[w.i], so = w.i, si = w.i + 4, cutting = w.fresh * sp, so_ = this.soil[w.i]; so_.q = 0; if (!w.contact) { a.on = false; a.wet = false; a.air = true; this.sheets.stop(so); this.sheets.stop(si); continue; }
      const x = w.px - ox, y = w.py, z = w.pz - oz, inW = w.depth > 0.012, top = inW ? Math.max(y, w.wl || y) : y, slip = w.slip, rear = w.front ? 0.45 : 1, damp_ = sat(Math.max(wet, w.surf === 'mud' ? w.mud : 0, this.wetTyre * 0.7)), cs = Math.cos(w.steer), sn = Math.sin(w.steer);
      const fx = Z.x * cs + X.x * sn, fz = Z.z * cs + X.z * sn, thr = clamp(w.slipX, -14, 14), side = w.side, lx = X.x, lz = X.z; // wheel forward, left
      // What leaves the tyre heads backwards when it spins, forwards when it locks, sideways when it slides.
      const tx = -fx * thr * 0.42 + lx * w.slipY * 0.42 + vx * 0.24, tz = -fz * thr * 0.42 + lz * w.slipY * 0.42 + vz * 0.24, act = sat((slip - 0.8) / 7), roll = sat(sp / 26);
      // Coming down hard throws up a ring of whatever is underneath.
      // A sheet either side: from water by how deep and fast, from mud and snow by how much is being cut.
      const wk = inW && sp > 2.5 ? sat(sp / 17) * sat(w.depth * 16 + 0.25) : 0, mk = !inW && !snowy && w.surf === 'mud' && sp > 6 ? sat((w.sink - 0.018) * 13) * sat(sp / 17) * sat(act * 1.2 + cutting * 0.5 - 0.15) * 0.6 * E : 0, sk = !inW && (w.surf === 'deep' || w.surf === 'sand') && sp > 4 ? sat(w.sink * (w.surf === 'sand' ? 7 : 5)) * sat(sp / 15) * 0.9 * Es : 0, kk = Math.max(wk, mk, sk) * (rear < 1 ? 1 : 0.72);
      if (kk > 0.07) { const kind = wk ? 0 : mk ? 1 : 2, m0 = w.mud > 0.5 ? sat(w.mud * 1.2 - 0.4) : 0, col = kind === 2 ? (w.surf === 'sand' ? SANDC : SNOW) : kind ? MUDS : mixc(snowy ? SLUSH : WATER, MILKY, m0 * 0.85), kd = kind === 2 && w.surf === 'sand' ? 3 : kind, hf = 0.11, sy = top, tl = 0.8 + 0.3 * Es, sl = clamp(w.slipY / 9, -0.6, 0.6) * side; this.sheets.lay(so, dt, x + lx * side * hf, sy, z + lz * side * hf, lx * side, lz * side, fx, fz, sp, Math.min(1.2, kk * (1 + sl)), tl, col, kd); this.sheets.lay(si, dt, x - lx * side * hf, sy, z - lz * side * hf, -lx * side, -lz * side, fx, fz, sp, Math.min(1.1, kk * 0.72 * (1 - sl)), tl, col, kd); } else { this.sheets.stop(so); this.sheets.stop(si); }
      const slam = a.air && w.fz > w.ax.fz0 * 1.5 ? sat(w.fz / w.ax.fz0 / 5) : 0; a.air = false;
      if (inW) {
        const k = sat(sp / 17) * sat(w.depth * 16 + 0.25), m = w.mud > 0.5 ? sat(w.mud * 1.2 - 0.4) : 0, col = mixc(snowy ? SLUSH : WATER, MILKY, m * 0.85); water = Math.max(water, k); murk = Math.max(murk, m); this.wetTyre = 1; so_.q = m * k * 1.2 * Es; so_.col = MUDS;
        // Driving into it, or landing in it, lifts far more than ploughing on through.
        const deep = sat((w.depth - 0.03) * 8), big = (0.66 + 0.5 * deep * sat(sp / 24)) * k * (0.75 + 0.25 * Es); if (!a.wet && sp > 3.5) a.hit = 1; if (slam > 0.12) a.hit = 1 + slam; a.hit *= Math.exp(-dt * 4.5); const pk = big * (1 + 0.55 * a.hit), q = Es * sat(k * 1.6);
        this._shoot(a, 0, FROM.WING, 150 * q * (w.front ? 1 : 0.6), dt, x + lx * side * 0.1, top, z + lz * side * 0.1, lx * side, lz * side, fx, fz, sp, pk * (w.front ? 1 : 0.62), col); this._shoot(a, 1, FROM.WING, 60 * q * (w.front ? 1 : 0.6), dt, x - lx * side * 0.1, top, z - lz * side * 0.1, -lx * side, -lz * side, fx, fz, sp, pk * 0.6, col);
        if (slam > 0.12 || (!a.wet && sp > 3.5)) for (let i = Math.round((5 + 26 * slam) * Es); i > 0; i--) this.spray.shoot(FROM.CROWN, x, top, z, 0, 0, 0.03, lx * side, lz * side, fx, fz, Math.max(sp, 24 * slam), Math.min(1.7, Math.max(k, slam) * (0.75 + 0.9 * slam)), a.u + i, col);
        if (!a.wet && sp > 3.5) { burst = Math.max(burst, k); this._splash(x, top, z, fx, fz, lx * side, lz * side, sp, k, 1, col, m); }
        a.w += dt * 62 * k * Es * (w.front ? 1 : 0.7); while (a.w > 1) { a.w--; this._splash(x + rr(-0.15, 0.15), top, z + rr(-0.15, 0.15), fx, fz, lx * side, lz * side, sp, k, 0, col, m); }
        // Nose down into deep water: a bow wave that comes back over the bonnet.
        if (w.front && sp > 7 && w.depth > 0.045) { const n = car.spec.noseZ || 0.75; this._shoot(a, 2, FROM.NOSE, 52 * Es * sat((sp - 6) / 10) * (0.16 + 0.75 * deep + 0.9 * a.hit), dt, x + Z.x * n - lx * side * 0.68, top, z + Z.z * n - lz * side * 0.68, lx * side, lz * side, Z.x, Z.z, sp, Math.min(1.5, (0.35 + 0.5 * deep + 0.75 * a.hit) * k), col); }
        a.ring -= dt * (0.6 + sp * 0.35); if (a.ring <= 0 && sp > 0.4) { a.ring = 0.55; const r = U.uRings.value[this.ringI = (this.ringI + 1) % 10]; r.set(x, z, 0, sat(0.25 + sp / 14)); }
      } else if (w.surf === 'sand') {
        // Dry sand: a fan of grains with a long veil of dust behind it.
        const q = (0.6 * roll + 1.1 * act) * rear * (1 - 0.8 * wet); dust = Math.max(dust, q);
        a.d += dt * 58 * q * Es * this.amount; while (a.d > 1) { a.d--; const f = R(), c = rr(0.9, 1.08); P.emit(x - vx * dt * f + rr(-0.15, 0.15), y + 0.12, z - vz * dt * f + rr(-0.15, 0.15), tx * rr(0.5, 1.1) + rr(-0.8, 0.8), rr(0.6, 1.8) + act * 1.4, tz * rr(0.5, 1.1) + rr(-0.8, 0.8), rr(1.6, 3.6), rr(0.2, 0.36), (rr(1.4, 2.7) + act * 1.3) * (0.72 + 0.28 * Es), 1.6, 0, [DUST[0] * c, DUST[1] * c, DUST[2] * c], (0.17 + 0.27 * act) * sat(0.35 + q), KIND.DUST, y); }
        stones = Math.max(stones, act * 0.5); a.s += dt * (150 * act + 30 * roll + 90 * cutting) * E * rear; while (a.s > 1) { a.s--; const c = rr(0.8, 1.15); P.emit(x + rr(-0.12, 0.12), y + 0.05, z + rr(-0.12, 0.12), tx * rr(0.6, 1.7) + rr(-0.9, 0.9), rr(1, 4) * (0.45 + 0.7 * act), tz * rr(0.6, 1.7) + rr(-0.9, 0.9), rr(0.5, 1.1), 0.006 + 0.014 * R() ** 2, 0.012, 0.6, 9.8, [SANDC[0] * c, SANDC[1] * c, SANDC[2] * c], 1, KIND.STONE, y + 0.01, 0.02); }
      } else if (w.surf === 'snow' || w.surf === 'deep') {
        // Powder: a rolling cloud, and clods of packed snow kicked out of it.
        const deep = w.surf === 'deep' ? 1 : 0, q = (0.5 * roll + 1.0 * act + deep * 0.9 * roll) * (deep ? 0.8 : rear); powder = Math.max(powder, q); dust = Math.max(dust, q * 0.55); so_.q = (q * 0.42 + cutting * 1.6 + deep * 0.6 * roll) * Es; so_.col = SNOW;
        a.d += dt * 52 * q * Es * this.amount; while (a.d > 1) { a.d--; const f = R(), c = rr(0.92, 1.05); P.emit(x - vx * dt * f + rr(-0.15, 0.15), y + 0.12, z - vz * dt * f + rr(-0.15, 0.15), tx * rr(0.5, 1.2) + rr(-0.8, 0.8), rr(0.7, 2.1) + (act + deep) * 1.4, tz * rr(0.5, 1.2) + rr(-0.8, 0.8), rr(1.0, 2.4), rr(0.18, 0.36), (rr(1.0, 2.1) + (act + deep) * 0.9) * (0.75 + 0.25 * Es), 1.9, 0.7, [SNOW[0] * c, SNOW[1] * c, SNOW[2] * c], (0.24 + 0.26 * act) * sat(0.4 + q), KIND.DUST, y); }
        a.s += dt * (90 * act + 26 * roll + deep * 60 * roll + 70 * cutting) * E * (deep ? 1 : rear); while (a.s > 1) { a.s--; const c = rr(0.85, 1.05), big = R() ** 3; P.emit(x + rr(-0.12, 0.12), y + 0.06, z + rr(-0.12, 0.12), tx * rr(0.6, 1.6) + rr(-1.2, 1.2) + lx * side * rr(0, deep * 2), rr(1, 4.2) * (0.5 + 0.6 * act + 0.5 * deep * roll), tz * rr(0.6, 1.6) + rr(-1.2, 1.2) + lz * side * rr(0, deep * 2), rr(0.5, 1.2), 0.010 + 0.05 * big, 0.010 + 0.03 * big, 0.5, 9.8, [SNOW[0] * c, SNOW[1] * c, SNOW[2] * c], 1, KIND.MUD, y + 0.01, 0); }
      } else if (w.surf === 'tar' || w.surf === 'cob' || w.surf === 'wood') {
        // Nothing here comes loose: a hard slide cooks the rubber instead, and leaves a bank of smoke. In the wet, spray.
        const tarK = w.surf === 'tar' ? 1 : w.surf === 'cob' ? 0.45 : 0.25, dry = 1 - sat(w.damp || 0), hot = sat((slip - 3) / 7) ** 1.3 * dry * tarK, haze = (0.10 * roll + 0.18 * act) * dry * (w.surf === 'cob' ? 1.3 : 1); dust = Math.max(dust, haze * 0.6);
        a.d += dt * (64 * hot + 20 * haze) * Es * this.amount; while (a.d > 1) { a.d--; const f = R(), c = rr(0.92, 1.06), smoke = R() < hot * 3.2 / (hot * 3.2 + haze); P.emit(x - vx * dt * f + rr(-0.10, 0.10), y + 0.08, z - vz * dt * f + rr(-0.10, 0.10), smoke ? vx * 0.16 + tx * 0.16 + rr(-0.5, 0.5) : tx * rr(0.3, 0.8), rr(0.3, 1.1) + (smoke ? 0.5 : 0), smoke ? vz * 0.16 + tz * 0.16 + rr(-0.5, 0.5) : tz * rr(0.3, 0.8), smoke ? rr(1.6, 3.8) : rr(1.0, 2.2), rr(0.16, 0.30), (smoke ? rr(1.5, 3.0) + hot * 1.6 : rr(0.8, 1.6)) * (0.72 + 0.28 * Es), smoke ? 1.5 : 1.8, smoke ? -0.28 : -0.05, smoke ? [SMOKE[0] * c, SMOKE[1] * c, SMOKE[2] * c] : [DUST[0] * c, DUST[1] * c, DUST[2] * c], smoke ? 0.16 + 0.30 * hot : 0.10 + 0.08 * act, KIND.DUST, y); }
        if (w.surf !== 'wood' && slam > 0.3) this.sparks({ x, y: y + 0.05, z }, { x: vx, y: 0, z: vz }, Math.round(10 * slam));
        a.s += dt * 9 * (0.3 * roll + act) * rear * E; while (a.s > 1) { a.s--; const c = rr(0.6, 1.2); P.emit(x + rr(-0.1, 0.1), y + 0.04, z + rr(-0.1, 0.1), tx * rr(0.7, 1.7) + rr(-1, 1), rr(0.6, 2.4), tz * rr(0.7, 1.7) + rr(-1, 1), rr(0.5, 1.0), 0.004 + 0.008 * R() ** 3, 0.012, 0.15, 9.8, [STONE[0] * c, STONE[1] * c, STONE[2] * c], 1, KIND.STONE, y + 0.01, 0); }
      } else if (w.surf === 'gravel' || w.surf === 'mud' || w.surf === 'clay' || w.surf === 'pale') {
        const clay = w.surf === 'clay' || (w.surf === 'mud' && w.red), pale = w.surf === 'pale', DUST = clay ? CLAYD : pale ? PALED : DUST0, STONE = clay ? CLAYD : pale ? PALES : STONE0, MUDS = clay ? CLAYM : MUDS0;
        const dry = 1 - damp_; let q = (0.42 * roll + 1.0 * act) * rear * dry * this.amount * (pale ? 1.35 : clay ? 1.15 : 1); dust = Math.max(dust, q);
        a.d += dt * 46 * q * Es; while (a.d > 1) { a.d--; const f = R(), c = rr(0.86, 1.1); P.emit(x - vx * dt * f + rr(-0.12, 0.12), y + 0.10, z - vz * dt * f + rr(-0.12, 0.12), tx * rr(0.5, 1.1) + rr(-0.7, 0.7), rr(0.5, 1.5) + act * 1.3, tz * rr(0.5, 1.1) + rr(-0.7, 0.7), rr(1.5, 3.4), rr(0.18, 0.34), (rr(1.3, 2.5) + act * 1.2) * (0.72 + 0.28 * Es), 1.7, -0.12, [DUST[0] * c, DUST[1] * c, DUST[2] * c], (0.16 + 0.27 * act) * sat(0.35 + q), KIND.DUST, y); }
        const st = (0.18 * roll + 1.1 * act) * (w.surf === 'gravel' ? 1 : pale ? 1.7 : clay ? 0.5 : 0.35); stones = Math.max(stones, st * rear); a.s += dt * 82 * st * rear * E;
        while (a.s > 1) { a.s--; const c = rr(0.6, 1.25), u = rr(0.8, 3.6) * (0.5 + act); P.emit(x + rr(-0.1, 0.1), y + 0.04, z + rr(-0.1, 0.1), tx * rr(0.7, 1.7) + rr(-1, 1), u, tz * rr(0.7, 1.7) + rr(-1, 1), rr(0.5, 1.1), 0.006 + 0.018 * R() ** 3, 0.012, 0.15, 9.8, [STONE[0] * c, STONE[1] * c, STONE[2] * c], 1, KIND.STONE, y + 0.01, 0); }
        const md = damp_ * (0.42 * roll + 1.2 * act) * rear; mud = Math.max(mud, md); so_.q = md * (w.surf === 'mud' ? 1.1 : 0.16) * Es; so_.col = MUDS; a.m += dt * (150 * md + 260 * cutting * damp_) * E;
        while (a.m > 1) { a.m--; this._mud(x, y, z, tx, tz, lx * side, lz * side, act, roll, Es, clay);
          if (R() < 0.22) P.emit(x, y + 0.2, z, tx * 0.6 + rr(-0.6, 0.6), rr(0.8, 2), tz * 0.6 + rr(-0.6, 0.6), rr(0.4, 0.9), 0.14, rr(0.6, 1.2), 2.6, 1.5, [0.20, 0.145, 0.095], 0.24 * act + 0.06, KIND.MIST, y); }
      } else {
        const q = (0.3 * roll + act) * rear; a.g += dt * 60 * q * E; stones = Math.max(stones, q * 0.3);
        while (a.g > 1) { a.g--; const gr = R() < 0.6; P.emit(x + rr(-0.12, 0.12), y + 0.05, z + rr(-0.12, 0.12), tx * rr(0.5, 1.3) + rr(-1, 1), rr(1, 3.8) * (0.5 + act), tz * rr(0.5, 1.3) + rr(-1, 1), rr(0.6, 1.4), gr ? rr(0.02, 0.05) : rr(0.01, 0.03), 0.02, gr ? 1.2 : 0.3, 9.8, gr ? (sandy ? [0.42, 0.33, 0.17] : [0.16, 0.19, 0.05]) : MUDC, 1, gr ? KIND.LEAF : KIND.MUD, y + 0.01, 0); if (R() < 0.25) P.emit(x, y + 0.1, z, tx * 0.5, 0.8, tz * 0.5, 1.3, 0.2, 1.3, 2, 0, [0.34, 0.28, 0.19], 0.10 * (1 - wet), KIND.DUST, y); }
      }
      if (slam > 0.1 && !inW) for (let i = 0; i < 16 * slam * Es; i++) { const an = R() * 6.283, v = rr(1.5, 4.5) * (0.5 + slam), ca = Math.cos(an), sa = Math.sin(an); if (snowy || damp_ < 0.5) P.emit(x, y + 0.1, z, ca * v + vx * 0.4, rr(0.4, 1.6), sa * v + vz * 0.4, rr(0.9, 2.2), 0.25, rr(1.2, 2.4), 2.2, 0.1, this.cDust, 0.3, KIND.DUST, y); if (damp_ > 0.3 || snowy) P.emit(x, y + 0.08, z, ca * v * 1.3 + vx * 0.5, rr(1.5, 4.5), sa * v * 1.3 + vz * 0.5, rr(0.6, 1.2), 0.03 + 0.05 * R() ** 3, 0.03, 0.3, 9.8, snowy ? SNOW : MUDC, 1, KIND.MUD, y + 0.01, 0.01); }
      const tw = inW ? 0 : Math.max(this.wetTyre * 0.9, Math.min(1, wet) * 0.42 * (snowy || sandy ? 0 : 1)) * sat((sp - 6) / 16); if (tw > 0.04) this._shoot(a, 3, FROM.TREAD, 46 * tw * Es, dt, x, y + 0.02, z, lx, lz, fx, fz, sp, 0.5 + 0.5 * tw, snowy ? SLUSH : WATER);
      a.wet = inW; a.u += Math.hypot(x - a.lx, z - a.lz); a.lx = x; a.lz = z;
    }
    this.wetTyre = Math.max(0, this.wetTyre - dt * 0.4); this._rainBack(dt, car, water, ox, oz);
    const sm = damp(14, dt); L.dust += (dust - L.dust) * sm; L.stones += (stones - L.stones) * sm; L.mud += (mud - L.mud) * sm; L.snow += (powder - L.snow) * sm; L.water += (water - L.water) * damp(10, dt); L.burst = burst; this.murk = murk;
    // --- the car gets filthy, and clean water rinses it
    const S = model.S, rinse = water * (1 - 0.85 * murk); S.uDust.value = clamp(S.uDust.value + dt * ((snowy ? powder * 0.05 * Math.max(0, 1 - S.uDust.value / 0.5) : dust * 0.020 * (1 - S.uDust.value)) - water * 0.35 - Math.min(rain, 1.5) * 0.05), 0, 0.92); S.uDirt.value = clamp(S.uDirt.value + dt * ((mud * 0.05 + water * murk * 0.10) * Es * (1 - S.uDirt.value) + (water > 0.1 ? 0.03 : 0) - rinse * S.uDirt.value * 0.16) + burst * murk * 0.05 * Es * (1 - S.uDirt.value), 0, 0.97);
    // --- rings age
    for (const r of U.uRings.value) if (r.w > 0) { r.z += dt; if (r.z > 3) r.w = 0; }
    // --- haze hanging in the air, seen by the light shafts
    this.blobT += dt; if (this.blobT > 0.16) { this.blobT = 0; const b = this.blobs[this.blobI = (this.blobI + 1) % 8]; const w = wh[2]; b.set(w.px - ox - Z.x, w.py + 0.7, w.pz - oz - Z.z, clamp(dust * 0.85 + water * 0.18, 0, 1.2) * 0.13 * Math.min(1.5, Es)); } for (const b of this.blobs) { b.w *= Math.exp(-dt * 0.9); b.y += dt * 0.15; }
    this.sim.update(dt, car, ox, oz, this.blots, this.wetTyre); this.sheets.update(dt, camera, shadows); this.spray.u.uTall.value = 0.80 + 0.30 * Es; this.spray.update(dt, camera, shadows); this._lens(dt, camera, water, burst, wet, sp, mud, powder);
    this.rain.geometry.instanceCount = Math.floor(this.rainN * sat(rain / 1.75)); this.flakes.geometry.instanceCount = Math.floor(this.flakeN * sat(fall / 2)); this._patter(dt, camera, rain, car.s); this.veil.visible = this.far !== false && rain + fall > 0.02;
    for (const [mesh, m, on, bx, by] of [[this.rain, this.rm, rain > 0.01, 40, 18], [this.flakes, this.fm, fall > 0.01, 46, 20]]) { mesh.visible = on; if (on) { m.uniforms.uOff.value.set((camera.position.x + ox) % bx, camera.position.y % by, (camera.position.z + oz) % bx); m.uniforms.uVel.value.set(vx, car.vel.y, vz); } }
    P.update(dt, camera, shadows);
  }

  /** Raindrops bursting on the road near the camera. */
  _patter(dt, camera, rain, s) {
    this.pt = (this.pt || 0) + dt * rain * 260 * this.amount; let n = Math.min(12, Math.floor(this.pt)); this.pt -= Math.floor(this.pt); const c = U.uCarPos.value;
    while (n-- > 0) { const q = Math.sqrt(R()) * 13, a = R() * 6.283, x = c.x + (camera.position.x - c.x) * 0.3 + Math.cos(a) * q, z = c.z + (camera.position.z - c.z) * 0.3 + Math.sin(a) * q, i = this._ri || (this._ri = {}), y = this.land.heightNear(x + this.ox, z + this.oz, s, i) + Math.max(0, i.depth); this.p.emit(x, y + 0.02, z, 0, 0.5, 0, rr(0.09, 0.17), 0.012, rr(0.05, 0.10), 0, 3, [0.75, 0.79, 0.84], 0.42, KIND.MIST, y); }
  }

  /** One gob of mud: mostly spatter, now and then a fat clod that sails. */
  _mud(x, y, z, tx, tz, sx, sz, act, roll, Es, red) {
    const c = rr(0.7, 1.3), MUDC = red ? CLAYM : MUDC0, clod = R() < 0.10, big = clod ? rr(0.5, 1) : R() ** 4, u = rr(1.2, 4.8) * (0.45 + 0.75 * act + 0.25 * roll) * (clod ? 1.25 : 1) * (0.8 + 0.2 * Es), o = rr(0, 1.4);
    this.p.emit(x + rr(-0.1, 0.1), y + 0.06, z + rr(-0.1, 0.1), tx * rr(0.7, 1.6) + rr(-0.9, 0.9) + sx * o, u, tz * rr(0.7, 1.6) + rr(-0.9, 0.9) + sz * o, clod ? rr(0.9, 1.6) : rr(0.6, 1.3), 0.009 + 0.042 * big, 0.009 + 0.034 * big, 0.25, 9.8, [MUDC[0] * c, MUDC[1] * c, MUDC[2] * c], 1, KIND.MUD, y + 0.01, clod ? 0.012 : 0.034);
  }

  /** Rows of drops leaving one place on the car at so many a second, spread evenly over the frame and the way it has come. */
  _shoot(a, slot, from, rate, dt, x, y, z, ox, oz, fx, fz, sp, k, col) {
    a.sp[slot] = Math.min(8, a.sp[slot] + rate * dt); const n = Math.floor(a.sp[slot]); if (n < 1) return; a.sp[slot] -= n; const dx = this.vx * dt, dz = this.vz * dt;
    for (let i = 0; i < n; i++) { const f = i / n; this.spray.shoot(from, x - dx * f, y, z - dz * f, dx / n, dz / n, dt / n, ox, oz, fx, fz, sp, k * rr(0.88, 1.12), a.u - Math.hypot(dx, dz) * f, col, dt * f); }
  }

  /** What goes up comes down: a moment later the pool either side of the car is pelted with its own water. */
  _rainBack(dt, car, water, ox, oz) {
    const Q = this.falls || (this.falls = []), uR = this.sim.uR.value; this.fallT = (this.fallT || 0) + dt; if (water > 0.25 && this.fallT > 0.16) { this.fallT = 0; const v = Math.min(car.speed, 32); for (const s of [-1, 1]) { const o = s * (1.6 + v * 0.085), f = v * 0.24; Q.push({ x: car.pos.x + car.X.x * o + car.Z.x * f, z: car.pos.z + car.X.z * o + car.Z.z * f, r: 1.5 + v * 0.06, k: water, t: -0.42 - v * 0.008 }); } }
    let n = 0; for (let i = Q.length - 1; i >= 0; i--) { const q = Q[i]; q.t += dt; if (q.t > 0.75) { Q.splice(i, 1); continue; } if (q.t > 0 && n < 6) uR[n++].set(q.x - ox, q.z - oz, q.r, q.k * Math.sin(Math.PI * q.t / 0.75) * Math.min(1.6, 0.6 + 0.5 * this.E)); } while (n < 6) uR[n++].w = 0;
  }

  /** The white heart of a splash and the mist it leaves hanging; the drops themselves are in spray.js. */
  _splash(x, y, z, fx, fz, sx, sz, sp, k, burst, base = WATER, mud = 0) {
    const P = this.p, E = this.E, Es = Math.sqrt(E), n = burst ? Math.round(16 * Es) : 1, v = Math.min(sp, 32), tall = 0.82 + 0.28 * Es, foam = mixc(base, [0.74, 0.74, 0.73], 0.45 * (1 - mud * 0.8));
    for (let i = 0; i < n; i++) {
      const out = rr(0.4, 1) * v * (burst ? 0.36 : 0.29) * (R() < 0.82 ? 1 : -0.45), up = rr(0.35, 1) * (1.5 + v * (burst ? 0.25 : 0.185)) * (0.5 + 0.6 * k) * tall, fw = v * rr(0.2, 0.62), c = rr(0.9, 1.08), col = [foam[0] * c, foam[1] * c, foam[2] * c];
      const px = x + sx * rr(0, 0.25), pz = z + sz * rr(0, 0.25), qx = sx * out + fx * fw + rr(-0.6, 0.6), qz = sz * out + fz * fw + rr(-0.6, 0.6);
      P.emit(px, y + 0.05, pz, qx, up * 0.9, qz, rr(0.35, 0.7) * tall, rr(0.10, 0.18), rr(0.55, 1.05) * (0.6 + 0.6 * k) * tall, 1.0, 8.5, col, (0.22 + 0.16 * k) * (1 - 0.45 * mud), KIND.MIST, y);
      if (mud > 0.3 && R() < 0.8 * mud) P.emit(px, y, pz, qx * rr(0.6, 1.3), up * rr(0.6, 1.25), qz * rr(0.6, 1.3), rr(0.7, 1.4), 0.015 + 0.05 * R() ** 3, 0.03, 0.2, 9.8, [MUDC[0] * c, MUDC[1] * c, MUDC[2] * c], 1, KIND.MUD, y + 0.01, 0.015);
      if (R() < 0.55) P.emit(px, y + 0.2, pz, qx * 0.55, up * 0.55, qz * 0.55, rr(1.1, 2.6), 0.25, rr(1.3, 2.8) * (0.6 + 0.5 * k) * tall, 2.1, 0.7, mixc(MIST, base, 0.25 + 0.3 * mud), (0.13 * k + 0.05) * (1 - 0.4 * mud), KIND.MIST, y);
      if (burst && i % 3 === 0 && this.blots.length < 24) { const t = up / 9.8 * rr(0.8, 1.9); this.blots.push([x + qx * t, z + qz * t, rr(0.05, 0.22), rr(0.3, 0.8) * k]); }   // where it lands, the road goes dark
    }
  }

  _lens(dt, camera, water, burst, wet, sp, mud, powder) {
    const L = this.lens, d = Math.hypot(camera.position.x - U.uCarPos.value.x, camera.position.z - U.uCarPos.value.z), near = sat(1.4 - d / 9), E = this.E, Es = Math.sqrt(E), murk = this.murk || 0, open = 1 - (this.cover || 0), rain = U.uRain.value * open, fall = U.uFall.value * open, hot = this.hot || 0, rate = (k) => { const n = dt * k; return Math.floor(n) + (R() < n % 1 ? 1 : 0); };
    if (burst > 0.4 && near > 0) { L.wash(near * burst * (0.8 - 0.35 * murk) * Math.min(1.4, E), murk * 0.15); for (let i = 0; i < 12 * Es * burst; i++) L.drop(R(), R(), rr(0.008, 0.032), rr(0.4, 0.9)); for (let i = 0; i < Math.round((murk * 3.5 + 0.6) * E * burst * near); i++) L.splat(0.8 + 0.5 * burst); }
    for (let i = rate(water * 26 * near * Es + rain * 14 + fall * 3.4); i > 0; i--) L.drop(R(), R(), rr(0.004, 0.015) * (1 + water), rr(0.35, 0.8));
    for (let i = rate(near * E * (sat(mud * 1.3 - 0.25) * 3.2 + water * murk * 3.6)); i > 0; i--) L.splat(R() < 0.15 ? 1.25 : 0.62); for (let i = rate(powder * near * 0.7 * E); i > 0; i--) L.splat(0.5);
    // A camera down at the roadside takes it full in the face.
    if (hot && d < 7.5) { const m = sat(mud * 1.2 - 0.1) * 0.8 + burst * murk * 1.5 + water * murk * 0.6; for (let i = rate(hot * m * 9 * sat(1.5 - d / 6)); i > 0; i--) L.splat(R() < 0.22 ? rr(1.5, 2.3) : 0.9); if (burst > 0.3) for (let i = Math.round(14 * hot * burst); i > 0; i--) L.drop(R(), R(), rr(0.015, 0.05), rr(0.6, 1)); }
    this.overlay = L.update(dt, camera.aspect, sp);
  }

  /** Dirt, chips and splinters where the car hits something. n points away from the obstacle. */
  impact(p, n, vel, power, kind) {
    const P = this.p, k = clamp(power, 0.1, 1.6), g = p.g ?? -1e4;
    for (let i = 0; i < 14 * k; i++) P.emit(p.x + rr(-0.2, 0.2), p.y + rr(-0.2, 0.3), p.z + rr(-0.2, 0.2), n.x * rr(0, 3) + vel.x * 0.25 + rr(-1.5, 1.5), rr(0.3, 2), n.z * rr(0, 3) + vel.z * 0.25 + rr(-1.5, 1.5), rr(0.9, 2.2), 0.25, rr(0.9, 2.0), 2.2, 0.1, kind === 'tree' && this.snow < 0.5 ? [0.30, 0.25, 0.18] : this.cDust, 0.3, KIND.DUST, g);
    const chip = kind === 'tree' || kind === 'wood' ? [0.32, 0.22, 0.13] : [0.30, 0.29, 0.28];
    for (let i = 0; i < 46 * k; i++) P.emit(p.x, p.y + rr(-0.2, 0.3), p.z, n.x * rr(0, 5) + vel.x * 0.4 + rr(-3, 3), rr(0.5, 5.5), n.z * rr(0, 5) + vel.z * 0.4 + rr(-3, 3), rr(0.7, 1.5), 0.006 + 0.03 * R() ** 3, 0.015, 0.3, 9.8, chip, 1, KIND.STONE, g + 0.02);
    if (kind === 'rock') for (let i = 0; i < 26 * k; i++) P.emit(p.x, p.y, p.z, n.x * rr(0, 4) + vel.x * 0.5 + rr(-3, 3), rr(0, 4), n.z * rr(0, 4) + vel.z * 0.5 + rr(-3, 3), rr(0.2, 0.6), 0.010, 0.006, 0.6, 9.8, [1, 1, 1], 1, KIND.SPARK, g, 0.05);
    if (kind === 'tree' || kind === 'sapling') for (let i = 0; i < 34 * k; i++) P.emit(p.x + rr(-1.4, 1.4), p.y + rr(1, 5), p.z + rr(-1.4, 1.4), rr(-1, 1), rr(-1, 0.6), rr(-1, 1), rr(1.6, 3.6), rr(0.018, 0.04), 0.03, 2.4, 6, R() < 0.5 ? [0.14, 0.18, 0.06] : [0.34, 0.24, 0.09], 1, KIND.LEAF, g + 0.02);
  }
  glass(p, vel, n = 60) { for (let i = 0; i < n; i++) this.p.emit(p.x + rr(-0.3, 0.3), p.y + rr(-0.2, 0.2), p.z + rr(-0.3, 0.3), vel.x * rr(0.5, 1) + rr(-2, 2), rr(0, 3), vel.z * rr(0.5, 1) + rr(-2, 2), rr(0.7, 1.4), rr(0.006, 0.018), 0.01, 0.3, 9.8, [1, 1, 1], 1, KIND.GLASS, p.g ?? -1e4); }
  sparks(p, vel, n = 6) { for (let i = 0; i < n; i++) this.p.emit(p.x, p.y, p.z, vel.x * rr(0.5, 0.95) + rr(-1.4, 1.4), rr(0.2, 2), vel.z * rr(0.5, 0.95) + rr(-1.4, 1.4), rr(0.15, 0.5), 0.008, 0.005, 0.7, 9.8, [1, 1, 1], 1, KIND.SPARK, p.g ?? -1e4, 0.05); }
  flame(p, dir, vel, k = 1) { for (let i = 0; i < 5 * k; i++) this.p.emit(p.x, p.y, p.z, vel.x * 0.92 + dir.x * rr(2, 6), vel.y + rr(-0.1, 0.4), vel.z * 0.92 + dir.z * rr(2, 6), rr(0.05, 0.12), rr(0.05, 0.08), rr(0.14, 0.24) * k, 3, 0, [1, 1, 1], 1, KIND.FLAME, -1e4, 0.03); }
  smoke(p, vel, k, steam) { const c = steam ? [0.78, 0.78, 0.80] : [0.09, 0.088, 0.085]; this.p.emit(p.x + rr(-0.15, 0.15), p.y, p.z + rr(-0.15, 0.15), vel.x * 0.6, rr(0.8, 1.6), vel.z * 0.6, rr(0.9, 1.9), 0.12, rr(0.8, 1.5), 1.6, -0.5, c, 0.22 * k, steam ? KIND.STEAM : KIND.SMOKE); }
}
