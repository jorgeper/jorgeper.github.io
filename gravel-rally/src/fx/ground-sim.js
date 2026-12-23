// The ground as a living surface, worked out on the graphics card around the car.
//
//  marks  a height map of what tyres have done: ruts pressed in, soil heaped beside them, slumping back to
//         the slope that mud, gravel or snow can hold (Sumner, O'Brien and Hodgins 1999).
//  water  shallow water on the same ground, by the virtual pipe method (Mei, Decaudin and Hu 2007, as set
//         out by Jako and Toth 2011), so it is thrown aside, sloshes back, runs up the banks and fills ruts.
import * as THREE from 'three';
import { U, NOISE, PLACE } from '../render/shared.js';
import { SOIL, TYRE } from '../world/soil.js';
import { clamp, sat } from '../core/util.js';

const MAXQ = 160, SLUMP = 16;                                 // metres round the car where soil still moves
const V2 = (x = 0, y = 0) => new THREE.Vector2(x, y), V4 = () => new THREE.Vector4();
const FULL = 'varying vec2 vUv; void main(){ vUv = uv; gl_Position = vec4(position.xy,0.,1.); }';

export class GroundSim {
  constructor(renderer, scene, quality = 'high') {
    this.r = renderer; this.world = scene; const hi = quality === 'high', lo = quality === 'low';
    this.TR = hi ? 64 : 32; this.TS = hi ? 2048 : 1024; this.WR = lo ? 24 : 40; this.WS = hi ? 640 : lo ? 256 : 448; this.lo = lo;
    const rt = (w, h, rep) => new THREE.WebGLRenderTarget(w, h, { depthBuffer: false, type: THREE.HalfFloatType, format: THREE.RGBAFormat, minFilter: THREE.LinearFilter, magFilter: THREE.LinearFilter, wrapS: rep ? THREE.RepeatWrapping : THREE.ClampToEdgeWrapping, wrapT: rep ? THREE.RepeatWrapping : THREE.ClampToEdgeWrapping, generateMipmaps: false });
    this.marks = rt(this.TS, this.TS, true); const sl = Math.round((SLUMP / this.TR) * this.TS); this.slump = rt(sl, sl); this.sl = sl;
    this.bed = rt(this.WS, this.WS); this.W = [rt(this.WS, this.WS), rt(this.WS, this.WS)]; this.F = [rt(this.WS, this.WS), rt(this.WS, this.WS)];
    U.tTracks.value = this.marks.texture; U.uTrackSize.value = this.TR; U.uTrackPx.value = 1 / this.TS;
    this.cam = new THREE.OrthographicCamera(0, this.TR, this.TR, 0, -1, 1); this.quad = new THREE.Mesh(new THREE.PlaneGeometry(2, 2)); this.quad.frustumCulled = false; this.qs = new THREE.Scene(); this.qs.add(this.quad);
    this.org = V2(1e9, 1e9); this.fresh = true; this.acc = 0; this.blots = []; this.last = [0, 1, 2, 3].map(() => ({ on: false, x: 0, z: 0, l: 0, wx: 0, wz: 0, e: null })); this.cx = null; this.run = 0;
    this._stamps(); this._passes();
    this.down = new THREE.OrthographicCamera(-60, 60, 60, -60, -4000, 4000); this.down.rotation.x = -Math.PI / 2; this.down.layers.set(3);
  }
  reset() { this.fresh = true; this.cx = null; this.blots.length = 0; for (const l of this.last) l.on = false; }

  _stamps() {
    const g = this.sg = new THREE.BufferGeometry(); g.setAttribute('position', new THREE.BufferAttribute(new Float32Array(MAXQ * 12), 3)); g.setAttribute('aT', new THREE.BufferAttribute(new Float32Array(MAXQ * 16), 4)); g.setAttribute('aU', new THREE.BufferAttribute(new Float32Array(MAXQ * 16), 4));
    const idx = []; for (let i = 0; i < MAXQ; i++) idx.push(i * 4, i * 4 + 1, i * 4 + 2, i * 4 + 2, i * 4 + 1, i * 4 + 3); g.setIndex(idx);
    const vs = 'attribute vec4 aT, aU; varying vec4 vT, vU; varying vec2 vP; void main(){ vT = aT; vU = aU; vP = position.xy; gl_Position = projectionMatrix*vec4(position.xy,0.,1.); }';
    const mk = (fs, eq) => new THREE.ShaderMaterial({ depthTest: false, depthWrite: false, transparent: true, side: THREE.DoubleSide, blending: THREE.CustomBlending, blendEquation: eq, blendEquationAlpha: eq, blendSrc: THREE.OneFactor, blendDst: THREE.OneFactor, blendSrcAlpha: THREE.OneFactor, blendDstAlpha: THREE.OneFactor, uniforms: { uSnow: U.uSnow }, vertexShader: vs, fragmentShader: 'varying vec4 vT, vU; varying vec2 vP; uniform float uSnow; ' + NOISE + fs });
    // vT: metres across, metres along, depth, wetness.  vU: half width of the tyre, soil heaped left and right, churn.
    this.mRut = mk(/* glsl */`void main(){
      if(vU.x <= 0.){ float k = (1.-smoothstep(.35,1.,abs(vT.x)+(vnoise(vP*9.)-.5)*.5)); gl_FragColor = vec4(-9.,vT.w*k,0.,0.); return; }
      float a = abs(vT.x), ch = vU.w, rag = (vnoise(vP*13.)-.5)*(.030+.05*ch)+(vnoise(vP*37.)-.5)*.018;
      float in_ = smoothstep(.016,-.016,a-vU.x+rag);
      // Tread blocks stay readable until the wheel starts to spin or slide.
      float lug = step(.52,fract(vT.y*8.6+a*5.5))*smoothstep(.012,.03,abs(a-.035)), tread = lug*min(.011,vT.z*.45)*(1.-ch);
      float d = vT.z - tread + (vnoise(vP*11.+3.)-.5)*vT.z*.55*ch;
      gl_FragColor = vec4(in_ > .02 ? d*in_ : -9., vT.w*smoothstep(vU.x+.06,vU.x-.03,a), in_*(1.-.7*ch), in_*ch); }`, THREE.MaxEquation);
    this.mBerm = mk(/* glsl */`void main(){
      if(vU.x <= 0.) discard; float a = abs(vT.x)-vU.x, side = vT.x > 0. ? vU.y : vU.z; float t = clamp(a/.17,0.,1.);
      float lump = .45+1.1*vnoise(vP*17.)*vnoise(vP*7.+5.)*2.; float h = side*smoothstep(-.01,.03,a)*(1.-t)*(1.-t)*2.4*lump;
      gl_FragColor = vec4(-h, 0., 0., clamp(h*14.,0.,.6)); }`, THREE.AddEquation);
    this.ss = new THREE.Scene(); this.sm = new THREE.Mesh(g, this.mRut); this.sm.frustumCulled = false; this.ss.add(this.sm);
  }

  _passes() {
    const px = 1 / this.WS, l = this.WR / this.WS, common = `precision highp float; varying vec2 vUv; uniform sampler2D tW, tF, tBed, tMarks; uniform vec2 uO; uniform float uDt, uTime, uWet, uFall, uFlood; const float S = ${this.WR.toFixed(1)}, PX = ${px.toFixed(9)}, L = ${l.toFixed(6)}, TS = ${this.TR.toFixed(1)}; ${NOISE} ${PLACE}
      uniform vec4 uR[6];          // where thrown water is raining back down: centre, radius, strength
      uniform vec4 uA[4], uB[4];   // each wheel this frame: path start and end; then half width, speed, strength, clearance
      float cut(vec2 uv){ return texture2D(tMarks,(uO+uv*S)/TS).r; }
      // Height of the ground against the still water line of the nearest puddle.
      float bed(vec2 uv){ return -max(texture2D(tBed,uv).r+uFlood,-.10)-cut(uv); }
      // Distance to the path a wheel swept, and which way is out.
      vec3 sweep(int i, vec2 p){ vec2 a = uA[i].xy, b = uA[i].zw, d = b-a; float q = dot(d,d), t = q > 1e-6 ? clamp(dot(p-a,d)/q,0.,1.) : 1.; vec2 o = p-(a+d*t); float r = length(o); return vec3(o/max(r,1e-4),r); }`;
    const pass = (fs, u) => new THREE.ShaderMaterial({ depthTest: false, depthWrite: false, blending: THREE.NoBlending, vertexShader: FULL, fragmentShader: common + fs, uniforms: { tPlace: U.tPlace, uPlace: U.uPlace, uSnow: U.uSnow, tW: { value: null }, tF: { value: null }, tBed: { value: null }, tMarks: { value: this.marks.texture }, uO: { value: this.org }, uDt: { value: 0.016 }, uTime: U.uTime, uWet: U.uWet, uFall: U.uFall, uFlood: U.uFlood, uA: this.uA, uB: this.uB, uR: this.uR, ...u } });
    this.uR = { value: Array.from({ length: 6 }, V4) }; this.uA = { value: [V4(), V4(), V4(), V4()] }; this.uB = { value: [V4(), V4(), V4(), V4()] };
    // Flow through four pipes to the neighbours: faster where the water stands higher or deeper.
    this.pFlux = pass(/* glsl */`void main(){
      float d = texture2D(tW,vUv).r, e = bed(vUv)+d; vec4 f = texture2D(tF,vUv), n; vec2 o = vec2(PX,0.);
      float dl = texture2D(tW,vUv-o.xy).r, dr = texture2D(tW,vUv+o.xy).r, db = texture2D(tW,vUv-o.yx).r, dt = texture2D(tW,vUv+o.yx).r;
      vec4 h = e-vec4(bed(vUv-o.xy)+dl, bed(vUv+o.xy)+dr, bed(vUv-o.yx)+db, bed(vUv+o.yx)+dt);
      f *= exp(-uDt*(.35+.006/(d+.004)));                                    // the thinner the film, the more the ground holds it
      n = max(vec4(0.), f + uDt*9.81*h*min(d,.4));
      vec2 p = uO+vUv*S; for(int i=0;i<4;i++){ if(uB[i].z <= 0.) continue; vec3 s = sweep(i,p); float a = s.z-uB[i].x; if(a > .7) continue;
        float v = uB[i].y*(.16+.10*uB[i].z)*exp(-max(a,0.)*4.5); vec2 u = s.xy*v*uB[i].z; n = max(n, d*L*vec4(max(-u.x,0.),max(u.x,0.),max(-u.y,0.),max(u.y,0.))); }
      vec2 q = min(vUv,1.-vUv); if(vUv.x < PX) n.x = 0.; if(vUv.x > 1.-PX) n.y = 0.; if(vUv.y < PX) n.z = 0.; if(vUv.y > 1.-PX) n.w = 0.;
      float s = (n.x+n.y+n.z+n.w)*uDt; if(s > 0.) n *= min(1., d*L*L/s);     // never more than there is
      gl_FragColor = n; }`);
    // Depth, churned-up mud, foam, and the height of the surface.
    this.pDepth = pass(/* glsl */`void main(){
      vec4 w = texture2D(tW,vUv), f = texture2D(tF,vUv); vec2 o = vec2(PX,0.); vec4 b = texture2D(tBed,vUv);
      float il = texture2D(tF,vUv-o.xy).y, ir = texture2D(tF,vUv+o.xy).x, ib = texture2D(tF,vUv-o.yx).w, it = texture2D(tF,vUv+o.yx).z;
      float d = max(0., w.r + uDt*(il+ir+ib+it-f.x-f.y-f.z-f.w)/(L*L)), D = max(b.r+uFlood,-.10), c = cut(vUv);
      vec2 v = .5*vec2(il-f.x+f.y-ir, ib-f.z+f.w-it)/(L*max(.5*(d+w.r),.006)); v = clamp(v,-6.,6.);
      vec4 a = texture2D(tW,vUv-v*uDt/S); float turb = a.g*exp(-uDt*.10), foam = a.b*exp(-uDt*.9);
      vec2 p = uO+vUv*S; float in_ = 0.;
      for(int i=0;i<4;i++){ if(uB[i].z <= 0.) continue; vec3 s = sweep(i,p); float k = smoothstep(uB[i].x+.05,uB[i].x-.03,s.z)*uB[i].z; in_ = max(in_,k);
        d *= 1.-k*uB[i].w; float wake = exp(-pow(max(s.z-uB[i].x,0.)*3.6,2.))*uB[i].z*smoothstep(.002,.02,d)*smoothstep(1.,7.,uB[i].y); foam = max(foam,wake*(.18+.55*vnoise(p*6.)*vnoise(p*15.+3.)*1.6)); turb = max(turb,wake); }
      for(int i=0;i<6;i++){ vec4 r = uR[i]; if(r.w <= 0. || d < .003) continue; vec2 o2 = (p-r.xy)/r.z; float q = 1.-dot(o2,o2); if(q <= 0.) continue;
        for(int j=0;j<2;j++){ float fj = float(j); vec2 c = p*(4.2+3.7*fj)+fj*.37, id = floor(c); vec2 h = hash22(id+floor(uTime*22.+fj*.5)*vec2(7.31,3.17)+fj*19.); if(h.x > .13*q*r.w) continue; float l = length(fract(c)-.3-.4*vec2(h.y,fract(h.y*7.3))); d += (.55-l*2.6)*exp(-l*l*22.)*(.022-.009*fj)*min(1.,uDt*70.)*smoothstep(.003,.02,d); foam = max(foam,smoothstep(.30,.06,l)*.62); turb = max(turb,.35*q*r.w); } }
      float e = bed(vUv)+d; vec2 g = vec2(bed(vUv+o.xy)+texture2D(tW,vUv+o.xy).r-e, bed(vUv+o.yx)+texture2D(tW,vUv+o.yx).r-e)/L; 
      foam = max(foam, smoothstep(.35,1.1,length(g))*smoothstep(.004,.03,d)*.55);
      // Springs back to its level in the hollow, soaks away on open ground, gathers in ruts when it rains or the mud is sodden.
      d += (max(D,0.)-d)*uDt*step(0.,D)*.22; float dry = step(D,-.004);
      d -= dry*uDt*(.0045*(1.-.8*uWet))*(1.-.7*b.g); float rut = smoothstep(.012,.05,c); d += dry*rut*uDt*uWet*.0022;
      float soak = smoothstep(.62,1.,b.g)*smoothstep(.035,.09,c)*(1.-snowAt(placeAt(uO+vUv*S),.5)); d += dry*soak*uDt*.9*max(0.,(c-.03)*.75-d);
      d = clamp(d,0.,1.2); if(d < .00012) d = 0.; gl_FragColor = vec4(d, clamp(max(turb,dry*b.g*.8),0.,1.), clamp(foam,0.,1.), bed(vUv)+d); }`);
    this.pShift = pass(/* glsl */`uniform vec2 uShift; uniform float uKind; uniform sampler2D tIn; void main(){ vec2 q = vUv+uShift; bool old = q.x > 0. && q.y > 0. && q.x < 1. && q.y < 1.; vec4 c = texture2D(tIn,q); if(uKind > .5){ gl_FragColor = old ? c : vec4(0.); return; }
      vec4 b = texture2D(tBed,vUv); float d = max(b.r+uFlood,0.); gl_FragColor = old ? c : vec4(d,b.g*.5,0.,bed(vUv)+d); }`, { uShift: { value: V2() }, uKind: { value: 0 }, tIn: { value: null } });
    this.pSlump = pass(/* glsl */`uniform vec2 uBedO; void main(){
      vec2 p = uO+vUv*${SLUMP.toFixed(1)}; const float P = ${(1 / this.TS).toFixed(9)}, X = ${(this.TR / this.TS).toFixed(6)}; vec2 t = p/TS; vec4 c = texture2D(tMarks,t);
      float m = texture2D(tBed,(p-uBedO)/S).g; vec4 pl = placeAt(p); float sn = snowAt(pl,.5), ds = pl.w*(1.-sn); vec2 o = vec2(P,0.);
      vec4 n = vec4(texture2D(tMarks,t-o.xy).r,texture2D(tMarks,t+o.xy).r,texture2D(tMarks,t-o.yx).r,texture2D(tMarks,t+o.yx).r), h = n-c.r;
      // Slopes at which each will stand, as tangents: loose gravel .466, mud 1.96, snow packs and stays nearly upright.
      float mud = smoothstep(.45,.75,m), lim = mix(mix(mix(.62,.55,ds),1.96,mud),3.7,sn)*X, creep = mix(.0,.32,mud*(1.-sn)*smoothstep(.7,1.,m))*X;
      vec4 ex = sign(h)*max(abs(h)-lim,0.); float r = c.r+dot(ex,vec4(1.))*.2;
      if(creep > 0.){ vec4 e2 = sign(h)*max(abs(h)-creep,0.); r += dot(e2,vec4(1.))*.2*min(1.,uDt*1.6); }   // sloppy mud goes on flowing
      r *= 1.-uDt*(sn*(.010+.055*uFall)+uWet*.006+ds*(1.-mud)*.012);                // falling snow and blown sand fill the tracks
      c.g = clamp(c.g-uDt*.012*(1.-uWet)*(1.-m),0.,1.); c.a *= 1.-uDt*.02; gl_FragColor = vec4(clamp(r,-.16,.34),c.gba); }`, { uBedO: { value: V2() } });
    this.mCopy = new THREE.ShaderMaterial({ depthTest: false, depthWrite: false, blending: THREE.NoBlending, side: THREE.DoubleSide, uniforms: { tIn: { value: this.slump.texture } }, vertexShader: 'varying vec2 vUv; void main(){ vUv = uv; gl_Position = projectionMatrix*modelMatrix*vec4(position,1.); }', fragmentShader: 'varying vec2 vUv; uniform sampler2D tIn; void main(){ gl_FragColor = texture2D(tIn,vUv); }' });
    this.cs = new THREE.Scene(); const cg = new THREE.PlaneGeometry(SLUMP, SLUMP); cg.translate(SLUMP / 2, SLUMP / 2, 0); this.cp = [0, 1, 2, 3].map(() => { const m = new THREE.Mesh(cg, this.mCopy); m.frustumCulled = false; this.cs.add(m); return m; });
    this.mBed = new THREE.ShaderMaterial({ side: THREE.DoubleSide, depthTest: false, depthWrite: false, blending: THREE.NoBlending, uniforms: { uO: { value: this.org } }, vertexShader: `attribute vec4 aRoad; uniform vec2 uO; varying vec4 vR; void main(){ vR = aRoad; vec3 w = (modelMatrix*vec4(position,1.)).xyz; gl_Position = vec4((w.xz-uO)/${this.WR.toFixed(1)}*2.-1.,0.,1.); }`, fragmentShader: 'varying vec4 vR; void main(){ gl_FragColor = vec4(vR.w, max(vR.z,0.), 1., smoothstep(1.5,-.5,abs(vR.x)-vR.y)); }' });
  }
  _draw(m, to) { this.quad.material = m; this.r.setRenderTarget(to); this.r.render(this.qs, this.cam); }
  _set(m, W, F) { const u = m.uniforms; u.tW.value = W.texture; u.tF.value = F.texture; u.tBed.value = this.bed.texture; }

  /** Once per frame. wheels in render space; blots: wet patches [x, z, radius, strength]. */
  update(dt, car, ox, oz, blots, wetTyre) {
    const r = this.r, ac = r.autoClear; r.autoClear = false; r.setClearColor(0, 0); const cx = car.pos.x - ox, cz = car.pos.z - oz;
    if (this.ox !== ox || this.oz !== oz) { this.ox = ox; this.oz = oz; this.reset(); car.ruts.clear(); }
    this._scroll(cx, cz); const n = this._stamp(car, ox, oz, blots, wetTyre); if (n) { this.sg.setDrawRange(0, n * 6); for (const m of [this.mRut, this.mBerm]) { this.sm.material = m; r.setRenderTarget(this.marks); r.render(this.ss, this.cam); } }
    if (dt > 0) { this._slumping(dt, cx, cz); this._water(dt, car, ox, oz, cx, cz); }
    U.uWater.value.set(this.org.x, this.org.y, 1 / this.WR, 1); U.tWater.value = this.W[0].texture;
    r.setRenderTarget(null); r.autoClear = ac;
  }

  // The marks wrap round: as the car moves, the strip coming into range is wiped.
  _scroll(cx, cz) {
    const T = this.TR, N = this.TS, H = T / 2, px = N / T, clear = [];
    if (this.cx === null || Math.hypot(cx - this.cx, cz - this.cz) > H * 0.6) { clear.push([0, 0, N, N]); for (const a of this.last) a.on = false; }
    else { const strip = (o, n, ax) => { const lo = n > o ? o + H : n - H, hi = n > o ? n + H : o - H, a = Math.floor(lo * px), b = Math.floor(hi * px); let s = ((a % N) + N) % N, len = b - a; while (len > 0) { const l = Math.min(len, N - s); clear.push(ax ? [0, s, N, l] : [s, 0, l, N]); len -= l; s = 0; } }; strip(this.cx, cx, 0); strip(this.cz, cz, 1); }
    this.cx = cx; this.cz = cz; const m = this.marks; m.scissorTest = true; for (const c of clear) { m.scissor.set(...c); this.r.setRenderTarget(m); this.r.clear(true, false, false); } m.scissorTest = false; m.scissor.set(0, 0, N, N);
  }

  _stamp(car, ox, oz, blots, wetTyre) {
    const pos = this.sg.attributes.position, T = this.sg.attributes.aT, A = this.sg.attributes.aU, R = this.TR, H = R / 2, mod = (v) => ((v % R) + R) % R; let n = 0;
    const put = (x, z, q, t, a) => { // q: four corners relative to x, z; drawn again on the far side where it wraps
      const bx = mod(x), bz = mod(z); for (const ux of bx < 6 ? [0, R] : bx > R - 6 ? [0, -R] : [0]) for (const uz of bz < 6 ? [0, R] : bz > R - 6 ? [0, -R] : [0]) { if (n >= MAXQ) return; const v = n++ * 4; for (let i = 0; i < 4; i++) { pos.setXYZ(v + i, bx + ux + q[i][0], bz + uz + q[i][1], 0); T.setXYZW(v + i, ...t[i]); A.setXYZW(v + i, ...a[i]); } } };
    for (const w of car.wheels) {
      const a = this.last[w.i], x = w.px - ox, z = w.pz - oz; a.wx = a.wx0 ?? x; a.wz = a.wz0 ?? z; a.wx0 = x; a.wz0 = z; if (!w.contact) { a.on = false; continue; }
      if (!a.on) { a.on = true; a.x = x; a.z = z; a.e = null; continue; } const dx = x - a.x, dz = z - a.z, l = Math.hypot(dx, dz); if (l < 0.05) continue; if (l > 4) { a.on = false; continue; }
      const c = Math.abs(dx * car.Z.x + dz * car.Z.z) / l, half = TYRE * 0.5 + 0.07 * (1 - c), W = half + 0.18, nx = dz / l, nz = -dx / l, S = SOIL[w.surf], f = Math.sign(dx * car.Z.x + dz * car.Z.z || 1);
      // Sliding sideways ploughs most of the soil to the outside.
      const lean = clamp((dx * car.X.x + dz * car.X.z) / l, -1, 1) * f, heap = (S.out * half * 2 * w.fresh) / 0.17 + (1 - c) * w.sink * 0.35, churn = sat((w.slip - 1.2) / 6), wet = sat(wetTyre * 0.8 + w.mud * 0.4), e = [nx * W, nz * W, W, w.sink, wet, half, heap * (1 + lean), heap * (1 - lean), churn], p = a.e || e;
      put(a.x, a.z, [[-p[0], -p[1]], [p[0], p[1]], [dx - e[0], dz - e[1]], [dx + e[0], dz + e[1]]], [[-p[2], a.l, p[3], p[4]], [p[2], a.l, p[3], p[4]], [-e[2], a.l + l, e[3], e[4]], [e[2], a.l + l, e[3], e[4]]], [p.slice(5), p.slice(5), e.slice(5), e.slice(5)]);
      a.x = x; a.z = z; a.e = e; a.l = (a.l + l) % 500;
    }
    for (const [x, z, rad, g] of blots) { if (n > MAXQ - 6) break; if (Math.abs(x - this.cx) > H - 3 || Math.abs(z - this.cz) > H - 3) continue; const q = Math.random() * 6.283, ax = Math.cos(q) * rad * 1.5, az = Math.sin(q) * rad * 1.5, bx = -az * 0.7, bz = ax * 0.7, O = [0, 0, 0, 0]; put(x, z, [[-bx, -bz], [bx, bz], [ax - bx * 0.4, az - bz * 0.4], [ax + bx * 0.4, az + bz * 0.4]], [[0, 0, 0, g], [0, 0, 0, g], [1, 0, 0, g], [1, 0, 0, g]], [O, O, O, O]); }
    blots.length = 0; if (n) { pos.needsUpdate = T.needsUpdate = A.needsUpdate = true; } return n;
  }

  _slumping(dt, cx, cz) {
    const X = this.TR / this.TS, o = this.pSlump.uniforms, x = Math.floor((cx - SLUMP / 2) / X) * X, z = Math.floor((cz - SLUMP / 2) / X) * X; this._so = this._so || V2(); this._so.set(x, z); o.uO.value = this._so; o.uBedO.value = this.org; o.uDt.value = Math.min(dt, 0.05); o.tBed.value = this.bed.texture; this._draw(this.pSlump, this.slump);
    const R = this.TR, bx = ((x % R) + R) % R, bz = ((z % R) + R) % R; this.cp.forEach((m, i) => { m.position.set(bx - (i & 1 ? R : 0), bz - (i & 2 ? R : 0), 0); m.visible = (!(i & 1) || bx + SLUMP > R) && (!(i & 2) || bz + SLUMP > R); });
    this.r.setRenderTarget(this.marks); this.r.render(this.cs, this.cam);
  }

  _water(dt, car, ox, oz, cx, cz) {
    const l = this.WR / this.WS, H = this.WR / 2, tx = cx + car.Z.x * H * 0.3, tz = cz + car.Z.z * H * 0.3; 
    if (this.fresh || Math.hypot(tx - this.org.x - H, tz - this.org.y - H) > 4) {
      const nx = Math.round((tx - H) / l) * l, nz = Math.round((tz - H) / l) * l, s = this.pShift.uniforms; if (this.fresh) s.uShift.value.set(9, 9); else s.uShift.value.set((nx - this.org.x) / this.WR, (nz - this.org.y) / this.WR); this.org.set(nx, nz);
      const W = this.world, o = W.overrideMaterial, bg = W.background; this.down.position.set(cx, 0, cz); this.down.updateMatrixWorld(); W.overrideMaterial = this.mBed; W.background = null; this.r.setRenderTarget(this.bed); this.r.setClearColor(0, 0); this.r.clear(true, false, false); this.r.render(W, this.down); W.overrideMaterial = o; W.background = bg;
      s.tBed.value = this.bed.texture; s.uKind.value = 0; s.tIn.value = this.W[0].texture; this._draw(this.pShift, this.W[1]); this.W.reverse(); s.uKind.value = 1; s.tIn.value = this.F[0].texture; this._draw(this.pShift, this.F[1]); this.F.reverse(); this.fresh = false;
    }
    let any = 0; for (const w of car.wheels) { const a = this.last[w.i], A = this.uA.value[w.i], B = this.uB.value[w.i], x = w.px - ox, z = w.pz - oz, v = Math.hypot(car.vel.x, car.vel.z); let px = a.wx, pz = a.wz; if (Math.hypot(x - px, z - pz) > 3) { px = x; pz = z; } A.set(px, pz, x, z); const on = w.contact && w.depth > -0.12 ? 1 : 0; B.set(0.10, v, on * sat(0.25 + v / 9), 0.92); any += on; }
    const steps = this.lo ? 1 : Math.min(3, Math.max(1, Math.ceil(dt / 0.0125))), h = Math.min(dt, 0.045) / steps;
    for (let i = 0; i < steps; i++) { const f = this.pFlux.uniforms, d = this.pDepth.uniforms; f.uDt.value = d.uDt.value = h; this._set(this.pFlux, this.W[0], this.F[0]); this._draw(this.pFlux, this.F[1]); this.F.reverse(); this._set(this.pDepth, this.W[0], this.F[0]); this._draw(this.pDepth, this.W[1]); this.W.reverse(); if (i === 0) for (const b of this.uB.value) b.z = 0; }
  }
}
