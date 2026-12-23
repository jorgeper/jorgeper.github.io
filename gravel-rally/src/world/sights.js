// The things worth looking at along the way: bridges, tunnels, lakes, barns, mills, ruins, arches. The road decides what stands
// where (see _sights in road.js) and the land makes room for it; here they are built, a little ahead of the car.
import * as THREE from 'three';
import { clamp, lerp, noise1, noise2, rng, sat, smoothstep } from '../core/util.js';
import { U, LAMPS, NOISE, PLACE, patch, rep, snowy } from '../render/shared.js';
import { Kit, L } from './kit.js';
import { Land } from './terrain-height.js';

const V = (x = 0, y = 0, z = 0) => new THREE.Vector3(x, y, z), S = 512, N = 6, TILE = [2.2, 2.4, 2.6, 3.0, 2.2, 2.6];

export async function loadSights(aniso, onStep) {
  const px = async (url) => { const b = await createImageBitmap(await (await fetch(url)).blob(), { colorSpaceConversion: 'none', premultiplyAlpha: 'none' }), c = new OffscreenCanvas(S, S), g = c.getContext('2d', { willReadFrequently: true }); g.drawImage(b, 0, 0); return g.getImageData(0, 0, S, S).data; };
  const C = new Uint8Array(S * S * 4 * N), M = new Uint8Array(S * S * 4 * N); await Promise.all(Array.from({ length: N }, async (_, i) => { const [c, n] = await Promise.all([px(`assets/sights/${i}_c.webp`), px(`assets/sights/${i}_n.webp`)]); C.set(c, i * S * S * 4); M.set(n, i * S * S * 4); })); onStep && onStep();
  const mk = (d, srgb) => { const t = new THREE.DataArrayTexture(d, S, S, N); t.format = THREE.RGBAFormat; t.colorSpace = srgb ? THREE.SRGBColorSpace : THREE.NoColorSpace; t.wrapS = t.wrapT = THREE.RepeatWrapping; t.magFilter = THREE.LinearFilter; t.minFilter = THREE.LinearMipmapLinearFilter; t.generateMipmaps = true; t.anisotropy = aniso; t.needsUpdate = true; t.onUpdate = () => { t.image.data = null; t.onUpdate = null; }; return t; }; return { col: mk(C, true), nrm: mk(M, false) };
}

/** One material for all of it: boards, stone and roofs by uv, rough rock from three sides at once. */
function material(tex, ground, this_) {
  const m = new THREE.MeshStandardMaterial({ vertexColors: true, roughness: 0.9, metalness: 0, side: THREE.DoubleSide });
  patch(m, 'sight', (sh) => {
    Object.assign(sh.uniforms, { tSC: { value: tex.col }, tSN: { value: tex.nrm }, tCol: { value: ground.col }, tNrm: { value: ground.nrm }, uLit: { value: 0 }, uWet: U.uWet, uCaveDay: U.uCaveDay, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: U.uTailC }); this_.lit = sh.uniforms.uLit;
    sh.vertexShader = 'attribute vec3 aLay; varying vec3 vLay, vLp, vLn, vSw; varying vec2 vSu;\n' + rep(sh.vertexShader, '#include <fog_vertex>', '#include <fog_vertex>\n vLay = aLay; vSw = (modelMatrix*vec4(transformed,1.)).xyz; vLp = position; vLn = normal; vSu = uv;');
    let f = `uniform sampler2DArray tSC, tSN, tCol, tNrm; uniform float uLit, uWet, uCaveDay; varying vec3 vLay, vLp, vLn, vSw; varying vec2 vSu; float sRough; vec3 sBump;\n${NOISE}\n${LAMPS}\n` + sh.fragmentShader;
    f = rep(f, '#include <color_fragment>', /* glsl */`
      float ly = floor(vLay.x+.5); vec3 sc = vec3(1.); sRough = .92; sBump = vec3(0.); float grime = fbm2(vLp.xz*.35+vLp.y*.41);
      if(ly > 9.5){
        vec3 b = pow(abs(vLn),vec3(4.)); b /= b.x+b.y+b.z+1e-4; vec3 q = vLp/6.5; float l = ly-10.;
        sc = texture(tCol,vec3(q.zy,l)).rgb*b.x+texture(tCol,vec3(q.xz,l)).rgb*b.y+texture(tCol,vec3(q.xy,l)).rgb*b.z;
        vec3 a = texture(tNrm,vec3(q.zy,l)).xyz*2.-1., c = texture(tNrm,vec3(q.xz,l)).xyz*2.-1., d = texture(tNrm,vec3(q.xy,l)).xyz*2.-1.;
        sBump = (viewMatrix*vec4(vec3(0.,a.y,a.x)*b.x+vec3(c.x,0.,c.y)*b.y+vec3(d.x,d.y,0.)*b.z,0.)).xyz*1.1; sc *= mix(.55,1.1,smoothstep(-.7,.3,a.z*b.x+c.z*b.y+d.z*b.z));
        if(l > 8.5){ float y = vLp.y+1.6*grime, k = vnoise(vec2(y*.42,3.))*.65+vnoise(vec2(y*1.9,9.))*.35; sc = mix(vec3(dot(sc,vec3(.33))),sc,.92)*mix(vec3(1.05,.62,.42),vec3(1.95,1.42,1.02),smoothstep(.30,.72,k)); } else sc = mix(vec3(dot(sc,vec3(.33))),sc,.45);
      } else if(ly < 8.5){
        float s = ly < .5 ? ${TILE[0]} : ly < 1.5 ? ${TILE[1]} : ly < 2.5 ? ${TILE[2]} : ly < 3.5 ? ${TILE[3].toFixed(1)} : ly < 4.5 ? ${TILE[4]} : ${TILE[5]}; vec3 uv = vec3(vSu/s,ly); sc = texture(tSC,uv).rgb; vec3 n = texture(tSN,uv).xyz; sRough = n.z; n = n*2.-1.;
        vec3 p1 = dFdx(-vViewPosition), p2 = dFdy(-vViewPosition); vec2 d1 = dFdx(vSu), d2 = dFdy(vSu); float dt = sign(d1.x*d2.y-d1.y*d2.x+1e-12); sBump = (normalize(p1*d2.y-p2*d1.y+1e-9)*n.x+normalize(p2*d1.x-p1*d2.x+1e-9)*n.y)*dt;
      } else sc = vec3(.86+.2*grime);
      #include <color_fragment>
      diffuseColor.rgb *= sc*(.78+.42*grime)*(1.-.35*uWet); sRough *= 1.-.45*uWet;`);
    f = rep(f, '#include <roughnessmap_fragment>', 'float roughnessFactor = clamp(sRough,.25,1.);');
    f = rep(f, '#include <normal_fragment_maps>', 'normal = normalize(normal+sBump*faceDirection);\n#include <normal_fragment_maps>');
    // Lamps along a tunnel light the rock; windows are only lit after dark.
    f = rep(f, '#include <emissivemap_fragment>', '#include <emissivemap_fragment>\n { float g = vLay.y; totalEmissiveRadiance += g > 1. ? diffuseColor.rgb*vec3(1.,.60,.27)*(g-1.) : vec3(1.,.50,.17)*g*uLit*1.7; if(uCaveDay > .001) totalEmissiveRadiance += diffuseColor.rgb*lampsAt(vSw)*uCaveDay*.8*vLay.z; }');
    f = rep(f, '#include <lights_fragment_end>', '#include <lights_fragment_end>\n reflectedLight.indirectDiffuse *= 1.-vLay.z; reflectedLight.indirectSpecular *= 1.-vLay.z;');
    sh.fragmentShader = f;
  });
  return snowy(m);
}

/** Still and running water: what it mirrors comes from the picture the puddles use, looked up by direction. */
function water() {
  const m = new THREE.ShaderMaterial({
    uniforms: Object.fromEntries(['uTime', 'uSunDir', 'uSunColor', 'uAmbient', 'uFogColor', 'uFogSun', 'tReflect', 'uReflMat', 'uReflectOn', 'uReflY', 'uRain', 'uGust', 'tPlace', 'uPlace', 'uSnow', 'uOrg', 'uHeadP', 'uHeadD', 'uHeadC'].map((k) => [k, U[k]])),
    vertexShader: /* glsl */`attribute vec3 aWat; varying vec3 vW, vA; void main(){ vec4 p = modelMatrix*vec4(position,1.); vW = p.xyz; vA = aWat; gl_Position = projectionMatrix*viewMatrix*p; }`,
    fragmentShader: /* glsl */`varying vec3 vW, vA; uniform float uTime, uReflectOn, uReflY, uRain, uGust; uniform vec3 uSunDir, uSunColor, uAmbient, uFogColor, uFogSun, uHeadP, uHeadD, uHeadC; uniform sampler2D tReflect; uniform mat4 uReflMat; uniform vec2 uOrg; ${NOISE} ${PLACE}
      float wave(vec2 p, vec2 fl){ float t = uTime, run = length(fl); vec2 q = p-fl*t; float a = vnoise(q*vec2(.9,1.3)+t*.35)+.55*vnoise(q*2.6-t*.5)+.28*vnoise(q*6.1+t*.9); return a*(1.+run*1.6)+.5*run*vnoise(vec2(q.x*3.,q.y*3.)+t); }
      void main(){
        vec3 V = cameraPosition-vW; float D = length(V); V /= D; vec2 P = vW.xz+uOrg, fl = vA.yz; float e = .12+D*.004, amp = (.020+.022*min(uGust,2.)+.05*length(fl)+.03*uRain)/(1.+D*.012);
        float w0 = wave(P,fl); vec3 N = normalize(vec3((w0-wave(P+vec2(e,0.),fl))*amp/e, 1., (w0-wave(P+vec2(0.,e),fl))*amp/e));
        vec4 pl = placeAt(vW.xz); float ice = smoothstep(.45,.7,snowAt(pl,fbm2(P*.05))+.10*(fbm2(P*.3)-.5))*(1.-smoothstep(.2,.9,length(fl))); N = normalize(mix(N,vec3(0.,1.,0.),ice*.92));
        float nv = max(dot(N,V),0.02), F = .02+.98*pow(1.-nv,5.); vec3 R = reflect(-V,N); R.y = abs(R.y)+.01;
        vec3 sky = mix(uFogColor*1.15, uAmbient*vec3(1.5,1.8,2.3), smoothstep(0.,.55,R.y))+uFogSun*.25*pow(max(dot(R,uSunDir),0.),6.);
        if(uReflectOn > .5){ vec3 C = cameraPosition; C.y = 2.*uReflY-C.y; vec4 r = uReflMat*vec4(C+R*500.,1.); vec2 s = r.xy/r.w; float in_ = step(0.,r.w)*smoothstep(0.,.04,min(min(s.x,1.-s.x),min(s.y,1.-s.y))); sky = mix(sky, textureLod(tReflect,s,ice*3.5).rgb, in_); }
        vec3 light = uAmbient*1.2+uSunColor*max(uSunDir.y,0.)*.30; float dp = vA.x, fall = exp(-dp*1.1);
        vec3 deep = mix(mix(vec3(.010,.022,.018),vec3(.020,.020,.010),pl.y), vec3(.012,.040,.046), pl.z), bed = mix(vec3(.115,.090,.060),vec3(.10,.105,.10),pl.z); vec3 c = mix(deep, bed*(.7+.6*vnoise(P*3.)), fall)*light*mix(2.2,.75,smoothstep(.3,.7,length(fl)));
        vec2 fd = normalize(fl+1e-5); vec2 fq = vec2(dot(P-fl*uTime,fd)*1.1,dot(P,vec2(-fd.y,fd.x))*3.7); float foam = smoothstep(.55,.9,length(fl))*smoothstep(.62,.86,fbm2(fq)+.06*w0+.12*smoothstep(.30,.05,dp)); foam = mix(foam, .22*smoothstep(.55,.9,length(fl)), smoothstep(35.,110.,D)); c = mix(c, vec3(.40,.44,.46)*light, foam*.6); F *= 1.-foam*.7;
        if(ice > .01){ float cr = 1.-smoothstep(.0,.035,abs(vnoise(P*.35+3.*vnoise(P*.2))-.5)), sn = smoothstep(.42,.62,fbm2(P*.16+7.)); vec3 ic = mix(vec3(.24,.33,.38)*(1.+.8*cr),vec3(.80,.85,.92),max(sn,smoothstep(.5,.0,dp))); c = mix(c, ic*light*1.5, ice); F = mix(F, F*(1.-sn)*.6, ice); }
        vec3 o = mix(c, sky, clamp(F,0.,1.)); vec3 H = normalize(V+uSunDir); o += uSunColor*pow(max(dot(N,H),0.),420.)*3.5*(1.-ice*.8)*step(0.,uSunDir.y);
        vec3 h = vW-uHeadP; float hz = dot(h,uHeadD); if(hz > 0.) o += c*uHeadC*.5*exp(-pow(length(h-uHeadD*hz)/(hz*.32+.5),2.)*2.)/(1.+hz*.12);
        gl_FragColor = vec4(o,1.); }`,
  });
  return m;
}

export class Sights {
  constructor(root, land, tex, ground) {
    this.root = root; this.land = land; this.mat = material(tex, ground, this); this.mat.shadowSide = THREE.DoubleSide; this.wat = water(); this.wat.side = THREE.DoubleSide; this.items = new Map(); this.sol = []; this.count = 0;
  }
  clear() { for (const it of this.items.values()) this._drop(it); this.items.clear(); }
  _drop(it) { this.root.remove(it.o); it.o.traverse((m) => { if (m.isMesh) m.geometry.dispose(); }); }

  update(s, dt, night) {
    const road = this.land.road, gust = U.uGust.value; let built = false;
    for (const g of road.sights) if (!built && !this.items.has(g) && g.a - s < 640 && g.b > s - 240 && road.end > g.b + 60) { this.items.set(g, this._build(g)); built = true; }
    for (const [g, it] of this.items) { if (g.b < s - 260) { this._drop(it); this.items.delete(g); continue; } if (it.turn) it.turn.rotation.z += dt * (0.35 + 0.35 * Math.min(gust, 2)); }
    if (this.lit) this.lit.value = night;
  }
  solids(x, z, R, out) { for (const it of this.items.values()) for (const q of it.sol) if (Math.abs(q.x - x) < R + q.r && Math.abs(q.z - z) < R + q.r) out.push(q); }

  _build(g) {
    const k = new Kit(), road = this.land.road, c = road.sample(g.s, {}), o = new THREE.Group(), it = { g, o, sol: [], turn: null }, bx = Math.round(g.pad ? g.pad.x : c.x), by = Math.round(g.pad ? g.pad.level : c.y), bz = Math.round(g.pad ? g.pad.z : c.z);
    o.position.set(bx, by, bz); const r = {}, B = { g, k, it, o, c, R: rng(g.seed + 1), base: V(bx, by, bz),
      at: (s, lat, up = 0) => { road.sample(s, r); return V(r.x + Math.cos(r.th) * lat - bx, r.y + r.bank * clamp(lat, -r.hw - 1, r.hw + 1) + up - by, r.z - Math.sin(r.th) * lat - bz); },
      rs: (s) => road.sample(s, {}), ground: (x, z) => this.land.height(x + bx, z + bz) - by, solid: (x, z, rad, h = 4, kind = 'rock') => it.sol.push({ x: x + bx, y: this.land.height(x + bx, z + bz), z: z + bz, r: rad, h, kind }) };
    this['_' + g.type](B);
    if (k.I.length) { const m = new THREE.Mesh(k.geometry(), this.mat); m.castShadow = m.receiveShadow = true; o.add(m); }
    this.root.add(o); o.updateMatrixWorld(true); this.count++; return it;
  }
  /** Turned so that +Z looks at the road. */
  _face(B, turn = 0) { const { g, c, base } = B, yaw = Math.atan2(-g.side * Math.cos(c.th), g.side * Math.sin(c.th)) + turn; B.local = (x, z) => { const X = Math.cos(yaw) * x + Math.sin(yaw) * z, Z = -Math.sin(yaw) * x + Math.cos(yaw) * z; return [X + g.pad.x - base.x, Z + g.pad.z - base.z]; }; B.y0 = g.pad.level - base.y; B.k.place(g.pad.x - base.x, B.y0, g.pad.z - base.z, yaw); B.yaw = yaw; }
  _wall(B, x0, z0, x1, z1, r = 0.9) { const n = Math.max(1, Math.round(Math.hypot(x1 - x0, z1 - z0) / (r * 1.5))); for (let i = 0; i <= n; i++) { const [x, z] = B.local(lerp(x0, x1, i / n), lerp(z0, z1, i / n)); B.solid(x, z, r); } }
  /** Water: a sheet of quads from rows of points. rows[j][i] = {p, d (depth), fx, fz} */
  _water(B, rows) {
    const P = [], A = [], I = [], w = rows[0].length; for (const q of rows) for (const e of q) { P.push(e.p.x, e.p.y, e.p.z); A.push(e.d, e.fx || 0, e.fz || 0); } for (let j = 0; j < rows.length - 1; j++) for (let i = 0; i < w - 1; i++) { const a = j * w + i; I.push(a, a + w, a + 1, a + 1, a + w, a + w + 1); }
    const g = new THREE.BufferGeometry(); g.setAttribute('position', new THREE.Float32BufferAttribute(P, 3)); g.setAttribute('aWat', new THREE.Float32BufferAttribute(A, 3)); g.setIndex(I); g.computeBoundingSphere(); const h = new THREE.Mesh(g, this.wat); h.layers.set(1); B.o.add(h); return h;
  }

  // ---- water ---------------------------------------------------------------------------------
  _lake(B) {
    const { g, k, R } = B, l = g.lake, ox = l.x - B.base.x, oz = l.z - B.base.z, y = l.level - B.base.y, rows = [], n = 72, D = [0, 0.3, 0.55, 0.75, 0.88, 0.96, 1.02, 1.1];
    for (const d of D) { const q = []; for (let i = 0; i <= n; i++) { const a = (i / n) * Math.PI * 2, u = 1 / Land.shore({ g, r: 1 }, Math.cos(a), Math.sin(a)) * l.r * d; q.push({ p: V(ox + Math.cos(a) * u, y, oz + Math.sin(a) * u), d: Math.max(0, l.deep * (1 - d * d)) }); } rows.push(q); } this._water(B, rows);
    // A landing stage on the near shore, and a rowing boat tied up to it.
    const c = B.c, dx = -g.side * Math.cos(c.th), dz = g.side * Math.sin(c.th), a0 = Math.atan2(dz, dx) + (R() - 0.5) * 0.7, X = Math.cos(a0), Z = Math.sin(a0), sh = l.r / Land.shore({ g, r: 1 }, X, Z), yaw = Math.atan2(-X, -Z); k.place(ox + X * (sh + 1.2), y + 0.55, oz + Z * (sh + 1.2), yaw); const G = [0.95, 0.9, 0.82], len = 9 + R() * 4;
    for (let z = 0; z < len; z += 0.24) k.box((R() - 0.5) * 0.05, (R() - 0.5) * 0.02, z, 1.75, 0.05, 0.21, L.BOARD, G, { shift: z * 3.3 }); for (const x of [-0.75, 0.75]) { k.box(x, -0.11, len / 2, 0.12, 0.16, len, L.DARK, G); for (let z = 0.6; z < len; z += 2.6) k.tube(x * 1.12, z, -3.4, z > len - 2.7 ? 0.62 : 0.10, 0.09, 0.085, 7, L.DARK, [1.2, 1.15, 1.05]); }
    const bt = [[0.62, 0.10, 0.07], [0.10, 0.28, 0.42], [0.75, 0.72, 0.62]][Math.floor(R() * 3)], bx = 1.75, bz = len - 2.4; for (const [w, h, o, flip] of [[1, 1, 0, false], [0.90, 0.92, 0.03, true]]) k.sheet(10, 6, (i, j) => { const u = i / 10, v = (j / 6) * 2 - 1, wd = 0.62 * w * Math.sin(Math.PI * clamp(0.10 + 0.86 * u, 0, 1)) ** 0.55, s = Math.abs(v); return { p: V(bx + Math.sign(v) * wd * s ** 0.7, -0.62 + o + 0.46 * h * s ** 2.4 + 0.12 * (u - 0.45) ** 2 * 4 * s, bz - 1.7 + 3.4 * u * w + 0.1 * (1 - w)), c: flip ? [0.55, 0.42, 0.28] : bt }; }, L.PLAIN, bt, !flip); for (const z of [-0.7, 0.35]) k.box(bx, -0.34, bz + z, 0.98, 0.035, 0.24, L.BOARD, G);
  }

  // ---- crossing the road ---------------------------------------------------------------------
  _bridge(B) {
    const { g, k, R } = B, a = g.a, b = g.b, W = [1.15, 1.08, 1.0], y0 = (s) => B.at(s, 0).y, stone = g.kind === 'stone', st = [0.92, 0.90, 0.86];
    // The stream underneath, running across.
    { const rows = [], c = B.c, m = (a + b) / 2, yw = y0(m) - g.deep + 0.62, wd = (b - a) * 0.20; for (let j = -10; j <= 10; j++) { const lat = j * 4.6, q = []; for (let i = -3; i <= 3; i++) { const u = i / 3, p = B.at(m, 0), al = u * wd * (1 + 0.15 * Math.sin(j)); q.push({ p: V(p.x + Math.cos(c.th) * lat + Math.sin(c.th) * al, yw, p.z - Math.sin(c.th) * lat + Math.cos(c.th) * al), d: 0.6 * (1 - u * u), fx: Math.cos(c.th) * 0.75, fz: -Math.sin(c.th) * 0.75 }); } rows.push(q); } this._water(B, rows); }
    if (stone) {
      for (const sd of [1, -1]) {
        const in_ = (s) => B.rs(s).hw + 0.32, n = Math.round((b - a) / 1.2), S = (i) => lerp(a - 1.5, b + 1.5, i / n), e = 0.44, arch = (s) => { const u = (s - (a + b) / 2) / ((b - a) * 0.30); return Math.abs(u) < 1 ? -g.deep + (g.deep - 1.05) * Math.sqrt(1 - u * u) : -g.deep - 1.5; };
        const side = (lat, y1, y2, flip) => k.sheet(n, 3, (i, j) => { const s = S(i), t = B.at(s, sd * lat(s)), lo = y1(s), hi = y2(s); return { p: V(t.x, t.y + lerp(lo, hi, j / 3), t.z), u: s - a, v: lerp(lo, hi, j / 3) + 20, c: st.map((v) => v * lerp(0.62, 1, sat((lerp(lo, hi, j / 3) + g.deep) / 3))) }; }, L.STONE, st, flip);
        side((s) => in_(s) + e, arch, () => 0.92, sd < 0); side(in_, () => -0.4, () => 0.92, sd > 0); k.sheet(n, 1, (i, j) => { const s = S(i), t = B.at(s, sd * (in_(s) + (j ? e + 0.05 : -0.05)), 0.95); return { p: t, u: s, v: j * 0.5 + 0.1, c: [1.15, 1.12, 1.05] }; }, L.STONE, st, sd > 0); for (const s of [a - 1.5, b + 1.5]) { const t = B.at(s, sd * (in_(s) + e / 2)); const q = B.rs(s); k.place(t.x, t.y, t.z, q.th); k.box(0, 0.1, 0, 0.72, 2.3, 0.72, L.STONE, st); k.box(0, 1.32, 0, 0.86, 0.14, 0.86, L.STONE, [1.2, 1.17, 1.1]); k.at(new THREE.Matrix4()); }
      }
      const n = 14; k.sheet(n, 6, (i, j) => { const u = (i / n) * 2 - 1, m = (a + b) / 2, s = m + u * (b - a) * 0.30, h = B.rs(s).hw + 0.76, t = B.at(s, lerp(-h, h, j / 6)), mid = B.at(s, 0).y; return { p: V(t.x, mid - g.deep + (g.deep - 1.05) * Math.sqrt(Math.max(0, 1 - u * u)), t.z), u: i * 0.9, v: j * 1.3, dark: 0.5 }; }, L.STONE, st, false); return;
    }
    const n = Math.round((b - a) / 2.05), covered = g.kind === 'covered', red = [1.6, 0.36, 0.20], H = 4.5;
    for (const sd of [1, -1]) {
      for (const f of [0.55, 0]) for (let i = 0; i < n; i++) { const s0 = lerp(a, b, i / n), s1 = lerp(a, b, (i + 1) / n), h = (s) => sd * (B.rs(s).hw + 0.2 - f * 3.4); k.beam(B.at(s0, h(s0), -0.42), B.at(s1, h(s1), -0.42), 0.42, L.DARK, W, 0.26); }
      for (let i = 0; i <= n; i++) {
        const s = lerp(a, b, i / n), h = sd * (B.rs(s).hw + 0.36), top = covered ? H : 1.12; k.beam(B.at(s, h, -0.6), B.at(s, h, top), covered ? 0.22 : 0.16, L.DARK, W); if (!covered && i % 2 === 0) k.beam(B.at(s, h * 1.17, -0.55), B.at(s, h, 0.62), 0.10, L.DARK, W);
        if (i === n) continue; const s1 = lerp(a, b, (i + 1) / n), h1 = sd * (B.rs(s1).hw + 0.36), J = () => (R() - 0.5) * 0.03; k.beam(B.at(s, h - sd * 0.10, 0.16), B.at(s1, h1 - sd * 0.10, 0.16), 0.26, L.DARK, W, 0.2);
        for (const y of [0.58, 1.02]) k.beam(B.at(s, h - sd * 0.09, y + J()), B.at(s1, h1 - sd * 0.09, y + J()), 0.17, L.BOARD, [1.05, 1, 0.92], 0.055);
        if (covered) { k.beam(B.at(s, h, H), B.at(s1, h1, H), 0.26, L.DARK, W); k.beam(B.at(s, h, i % 2 ? 1.1 : H), B.at(s1, h1, i % 2 ? H : 1.1), 0.12, L.DARK, W); for (let q = 0; q < 6; q++) { const y = 0.2 + q * 0.2, u = h + sd * 0.12; k.beam(B.at(s, u, y), B.at(s1, h1 + sd * 0.12, y), 0.19, L.BOARD, red, 0.03); } for (let q = 0; q < 4; q++) { const y = 3.55 + q * 0.27; k.beam(B.at(s, h + sd * 0.12, y), B.at(s1, h1 + sd * 0.12, y), 0.26, L.BOARD, red, 0.03); } }
      }
    }
    // Legs down into the stream bed.
    for (let i = 2; i < n - 1; i += 3) { const s = lerp(a, b, i / n), h = B.rs(s).hw + 0.1, lo = -g.deep - 0.8; for (const x of [-1, -0.34, 0.34, 1]) k.beam(B.at(s, x * h * 1.12, lo), B.at(s, x * h * 0.96, -0.6), 0.30, L.DARK, W); k.beam(B.at(s, -h - 0.5, -0.72), B.at(s, h + 0.5, -0.72), 0.30, L.DARK, W); k.beam(B.at(s, -h, -0.9), B.at(s, h, lo + 1.6), 0.13, L.DARK, W); k.beam(B.at(s, h, -0.9), B.at(s, -h, lo + 1.6), 0.13, L.DARK, W); }
    if (!covered) return;
    const ov = 0.85, top = H + 2.75, m = n + 1; for (const sd of [1, -1]) for (const under of [0, 1]) k.sheet(m, 4, (i, j) => { const s = lerp(a - 0.9, b + 0.9, i / m), h = B.rs(s).hw + 0.36 + ov, u = j / 4; return { p: B.at(s, sd * lerp(h, 0, u), lerp(H - 0.35, top, u) - under * 0.10), u: s, v: u * h * 1.25, dark: under * 0.55 }; }, under ? L.BOARD : L.SHINGLE, under ? [0.62, 0.55, 0.46] : [1.05, 0.98, 0.9], (sd > 0) !== !!under);
    for (let i = 0; i <= n; i++) { const s = lerp(a, b, i / n), h = B.rs(s).hw + 0.36; k.beam(B.at(s, -h, H + 0.05), B.at(s, h, H + 0.05), 0.2, L.DARK, W); if (i % 2 === 0) for (const sd of [1, -1]) k.beam(B.at(s, sd * h, H - 1.0), B.at(s, sd * (h - 1.15), H), 0.13, L.DARK, W); }
    for (const [s, f] of [[a - 0.6, false], [b + 0.6, true]]) { const h = B.rs(s).hw + 0.42, q = (x, y) => B.at(s, x, y), go = (...p) => { const w = f ? p : [...p].reverse(); for (let i = 1; i < w.length - 1; i++) k.tri(w[0], w[i], w[i + 1], L.BOARD, red); }; go(q(-h, H - 0.45), q(h, H - 0.45), q(h, H + 0.4), q(0, top - 0.05), q(-h, H + 0.4)); for (const x of [-1, 1]) go(q(x * h - 0.22, -0.4), q(x * h + 0.22, -0.4), q(x * h + 0.22, H), q(x * h - 0.22, H)); const Wt = [2.2, 2.15, 2.0]; for (const x of [-1, 1]) k.beam(q(x * (h + ov), H - 0.42), q(0, top + 0.02), 0.24, L.BOARD, Wt, 0.10); k.beam(q(-h, H - 0.45), q(h, H - 0.45), 0.2, L.BOARD, Wt, 0.12); }
  }

  _tunnel(B) {
    const { g, k } = B, a = g.a, b = g.b, len = b - a, desert = B.c.ds > 0.5, rock = desert ? L.SAND : L.ROCK, col = desert ? [0.62, 0.44, 0.34] : [0.66, 0.66, 0.68], m = Math.round(len / 1.6), n = 20, seed = g.seed % 97, HI = 5.9, UP = 3.0;
    const arch = (hw, i) => { const w = hw + 0.95, t = i / n; if (t < 0.22) return [-w, lerp(-0.6, UP, t / 0.22)]; if (t > 0.78) return [w, lerp(UP, -0.6, (t - 0.78) / 0.22)]; const q = ((t - 0.22) / 0.56) * Math.PI; return [-Math.cos(q) * w, UP + Math.sin(q) * (HI - UP)]; };
    const lampAt = (s) => Math.round(s / 16) * 16, lit = (s, lat, y) => { const d = s - lampAt(s); return lampAt(s) > a + 3 && lampAt(s) < b - 3 ? 1.5 / (0.6 + (d * d + (lat + 2.9) ** 2 + (y - 4.6) ** 2) * 0.30) : 0; }, dark = (s) => 0.97 * smoothstep(-1, 15, Math.min(s - a, b - s));
    k.sheet(m, n, (j, i) => { const s = lerp(a, b, j / m), q = B.rs(s), [x, y] = arch(q.hw, i), e = 0.10 + 0.34 * (0.5 + 0.5 * noise2(s / 1.9 + seed, i * 0.62)) + 0.12 * noise2(s * 1.3, i * 1.9 + seed), k0 = 1 + e / Math.max(3, q.hw), yy = y > 0 ? y * (1 + e * 0.12) : y, t = B.at(s, x * k0, yy); return { p: t, c: col.map((v) => v * (y < 1 ? 0.75 : 1)), glow: 1 + 2.6 * lit(s, x, y), dark: dark(s) }; }, rock, col, true);
    // The lamps themselves, in a line along the right-hand side.
    for (let s = lampAt(a + 9); s < b - 3; s += 16) { if (s < a + 4) continue; const p = B.at(s, -2.9, 5.02), q = B.rs(s); k.glow = 26; k.place(p.x, p.y, p.z, q.th); k.box(0, 0, 0, 0.22, 0.12, 0.72, L.PLAIN, [1, 1, 1]); k.glow = 0; k.box(0, 0.10, 0, 0.34, 0.09, 0.9, L.PLAIN, [0.08, 0.09, 0.09]); k.at(new THREE.Matrix4()); }
    // Hillside on top, meeting the land on either side.
    const C = 16; k.sheet(m, C, (j, i) => { const s = lerp(a - 0.2, b + 0.2, j / m), q = B.rs(s), lat = lerp(-1, 1, i / C) * (q.hw + 8.5), e = Math.abs(lat) - q.hw, h = g.high * (1 + 0.12 * noise2(s / 14, lat / 14)) + 0.5 * noise2(s / 3, lat / 3) - (e > 4 ? 0.4 * (e - 4) : 0), t = B.at(s, lat); return { p: V(t.x, q.y - B.base.y + h, t.z), c: desert ? [0.9, 0.62, 0.46] : [0.62, 0.64, 0.60] }; }, rock, col, true);
    // Rock face round each mouth, with a ring of cut stone.
    for (const [s, out] of [[a, -1], [b, 1]]) {
      const q = B.rs(s), r = 5; k.sheet(n, r, (i, j) => { const [x, y] = arch(q.hw, i), t = j / r, X = lerp(x, Math.sign(x || 1) * Math.min(q.hw + 6.2, Math.abs(x) * 2.2 + 1), t), Y = lerp(y, i / n < 0.12 || i / n > 0.88 ? y : g.high * (1 + 0.12 * noise2(s / 14, X / 14)) + 0.1, t), e = j === 0 || j === r ? 0 : 0.7 * noise2(X / 2.1 + seed, Y / 2.1 + out * 9); return { p: B.at(s + out * (0.12 + e * 0.8), X, Y), c: col }; }, rock, col, out < 0);
      const ST = [1.06, 1.02, 0.95], w = 0.75, d = 0.5; for (const [j0, j1, z0, z1] of [[0, 1, 1, 1], [0, 0, 0, 1], [1, 1, 1, 0]]) k.sheet(n, 1, (i, j) => { const [x, y] = arch(q.hw, i), t = j ? j1 : j0, z = j ? z1 : z0, len2 = Math.hypot(x, Math.max(0, y - 1)) || 1, X = x * (1 - 0.03) + (x / len2) * w * t, Y = y * (1 - 0.02) + (Math.max(0, y - 1) / len2) * w * t; return { p: B.at(s + out * (0.15 + d * z), X, Y), u: i * 0.62, v: t * w + z * 0.4 }; }, desert ? L.BLOCK : L.STONE, ST, out < 0);
    }
  }

  _arch(B) {
    const { g, k, R } = B, s = g.s, q = B.rs(s), n = 46, m = 14, span = q.hw + 9.5, H = 12 + 3 * g.q, seed = g.seed % 89, tilt = (R() - 0.5) * 9, path = (t) => { const a = t * Math.PI; return [-Math.cos(a) * span * (1 + 0.05 * Math.sin(a * 3)), Math.sin(a) ** 0.72 * H - 2.5 * (1 - Math.sin(a)), tilt * Math.cos(a)]; };
    k.sheet(n, m, (i, j) => { const t = i / n, [x, y, al] = path(t), a = (j / m) * Math.PI * 2, fat = 1.9 + 2.6 * Math.abs(Math.cos(t * Math.PI)) ** 1.6, e = 1 + 0.26 * noise2(t * 9 + seed, Math.cos(a) * 1.7 + 5) + 0.10 * noise2(t * 31, Math.sin(a) * 3 + seed), nx = Math.cos(t * Math.PI), ny = Math.sin(t * Math.PI); const u = Math.cos(a) * fat * e, w = Math.sin(a) * fat * 1.15 * e, l = Math.max(0.35, 1); return { p: B.at(s + al + w, x - nx * u * l, y + ny * u * 0.85) }; }, L.SAND, [1, 1, 1], true);
    for (const sd of [1, -1]) { const p = B.at(s + sd * -tilt, sd * span * 0.985); for (const [dx, dz, r] of [[0, 0, 3.6], [1.6, 2.4, 2.2], [-1.6, -2.4, 2.2]]) B.solid(p.x + dx, p.z + dz, r, 9); for (let i = 0; i < 5; i++) { const lat = sd * (span + (R() - 0.35) * 6), al = (R() - 0.5) * 13; if (Math.abs(lat) < q.hw + 3.2) continue; const w = B.at(s + al, lat), y = B.ground(w.x, w.z), rr = 0.5 + R() * 1.1; k.tube(w.x, w.z, y - 0.5, y + rr * 1.1, rr, rr * 0.5, 9, L.SAND, [1, 1, 1], { rows: 3, bump: (a, h) => 0.28 * rr * noise2(a * 1.4 + i * 7, h * 2.2) }); B.solid(w.x, w.z, rr * 0.8, rr); } }
  }
  _canyon() { /* the land itself does all of this */ }
  _cliff(B) {
    const { g, k } = B, sd = g.side, W = [1.0, 0.98, 0.93]; // stones on the edge, and a river a long way down
    for (let s = g.a + 1; s < g.b; s += 2.9) { const q = B.rs(s), p = B.at(s, sd * (q.hw + 1.62)); p.y = B.ground(p.x, p.z); k.place(p.x, p.y, p.z, q.th + 0.2 * noise1(s), 0.06 * noise1(s + 9), 0.07 * noise1(s + 30)); k.box(0, 0.22, 0, 0.42, 1.25, 0.36, L.STONE, W, { shift: s }); k.box(0, 0.78, 0, 0.435, 0.22, 0.375, L.PLAIN, [0.78, 0.77, 0.72]); k.box(0, 0.60, 0, 0.435, 0.14, 0.375, L.PLAIN, [0.55, 0.05, 0.03]); } k.at(new THREE.Matrix4());
    // It lies on the ground in the bottom of the valley, and narrows to nothing and sinks in at both ends.
    const rows = [], s0 = g.a + 2, s1 = g.b - 2, mid = (s) => sd * (B.rs(s).hw + 23 + 4 * noise1(s / 40)), bed = (s) => { let y = 0; for (const o of [-4, 0, 4]) { const p = B.at(s, mid(s) + o); y += B.ground(p.x, p.z) / 3; } return y; };
    for (let s = s0; s <= s1 + 0.1; s += (s1 - s0) / Math.max(4, Math.round((s1 - s0) / 5))) { const q = B.rs(s), r = [], end = smoothstep(0, 16, Math.min(s - s0, s1 - s)), y = bed(s) + lerp(-0.7, 0.5, end); for (let i = -3; i <= 3; i++) { const u = i / 3, p = B.at(s, mid(s) + sd * u * (0.6 + 6.9 * end)); p.y = y; r.push({ p, d: 1.1 * (1 - u * u), fx: Math.sin(q.th) * 1.1, fz: Math.cos(q.th) * 1.1 }); } rows.push(r); } this._water(B, rows);
  }

  // ---- beside the road -----------------------------------------------------------------------
  /** A house: walls, gables, a roof that sticks out all round, corner boards. */
  _house(k, { w, d, h, rise, wall, wallC, roof, roofC, trim, over = 0.55, base = 0.45, thick = 0.14 }) {
    const x = w / 2, z = d / 2, ST = [0.95, 0.92, 0.86]; k.box(0, base / 2 - 0.9, 0, w + 0.24, base + 1.8, d + 0.24, L.STONE, ST); const y0 = base, y1 = base + h, yr = y1 + rise, o = { turn: false };
    k.quad(V(-x, y0, z), V(x, y0, z), V(x, y1, z), V(-x, y1, z), wall, wallC, o); k.quad(V(x, y0, -z), V(-x, y0, -z), V(-x, y1, -z), V(x, y1, -z), wall, wallC, o);
    for (const s of [1, -1]) { k.quad(V(s * x, y0, s * z), V(s * x, y0, -s * z), V(s * x, y1, -s * z), V(s * x, y1, s * z), wall, wallC, o); k.tri(V(s * x, y1, s * z), V(s * x, y1, -s * z), V(s * x, yr, 0), wall, wallC); }
    const sl = rise / z, ez = z + over, ey = y1 - over * sl, ex = x + over; for (const s of [1, -1]) { k.quad(V(-s * ex, ey, s * ez), V(s * ex, ey, s * ez), V(s * ex, yr, 0), V(-s * ex, yr, 0), roof, roofC); k.quad(V(s * ex, ey - thick, s * ez), V(-s * ex, ey - thick, s * ez), V(-s * ex, yr - thick, 0), V(s * ex, yr - thick, 0), L.BOARD, [0.5, 0.45, 0.4]); k.quad(V(-s * ex, ey - thick, s * ez), V(s * ex, ey - thick, s * ez), V(s * ex, ey, s * ez), V(-s * ex, ey, s * ez), L.BOARD, trim); for (const e of [1, -1]) k.beam(V(e * ex, ey - 0.04, s * ez), V(e * ex, yr - 0.04, 0), 0.22, L.BOARD, trim, 0.05); for (const e of [1, -1]) k.box(e * x, (y0 + y1) / 2, s * z, 0.2, h, 0.2, L.BOARD, trim, { turn: true }); }
    k.beam(V(-ex, yr + 0.03, 0), V(ex, yr + 0.03, 0), 0.10, roof, roofC.map((v) => v * 0.7), 0.4); return { y0, y1, yr };
  }
  _window(k, x, y, z, w, h, trim, side = 1, glow = 0.8) { k.glow = glow; k.box(x, y, z, w, h, 0.05, L.PLAIN, [0.035, 0.042, 0.05]); k.glow = 0; const f = z + side * 0.03, t = 0.09; for (const e of [1, -1]) { k.box(x + (e * w) / 2, y, f, t, h + t, 0.07, L.BOARD, trim); k.box(x, y + (e * h) / 2, f, w + t, t, 0.07, L.BOARD, trim); } k.box(x, y, f, 0.05, h, 0.05, L.BOARD, trim); k.box(x, y, f, w, 0.05, 0.05, L.BOARD, trim); }
  /** Posts and two rails along the road. */
  _fence(B, a, b, lat, skip) { const { k, R } = B, W = [1.05, 1.0, 0.92], P = (s, u) => { const p = B.at(s, lat(s)); p.y = B.ground(p.x, p.z) + u; return p; }; k.at(new THREE.Matrix4()); for (let s = a; s < b; s += 2.7) { if (skip && s > skip[0] && s < skip[1]) continue; k.beam(P(s, -0.4), P(s, 1.12 + R() * 0.1), 0.13, L.BOARD, W); const p = P(s, 0); B.it.sol.push({ x: p.x + B.base.x, y: p.y + B.base.y, z: p.z + B.base.z, r: 0.12, h: 1, kind: 'soft', weight: 0.01, fence: true }); if (s + 2.7 < b && !(skip && s + 2.7 > skip[0] && s + 2.7 < skip[1])) for (const u of [0.48, 0.92]) k.beam(P(s, u + (R() - 0.5) * 0.08), P(s + 2.7, u + (R() - 0.5) * 0.08), 0.12, L.BOARD, W, 0.05); } }
  _barn(B) {
    const { g, k, R } = B; this._face(B, (R() - 0.5) * 0.4); const red = R() < 0.65, wood = red ? [1.75, 0.34, 0.20] : [1.05, 0.98, 0.88], Wt = red ? [2.3, 2.25, 2.1] : [1.15, 1.05, 0.95], w = 15, d = 9.5, h = 4.1; k.ao = (p) => lerp(0.62, 1, sat(p.y / 1.4)) * (p.y > 3.6 && p.y < 4.5 && Math.abs(p.z) < d / 2 + 0.1 ? 0.75 : 1);
    const iron = R() < 0.5, q = this._house(k, { w, d, h, rise: 4.1, wall: L.BOARD, wallC: wood, roof: iron ? L.IRON : L.SHINGLE, roofC: iron ? [1.3, 1.05, 0.95] : [0.95, 0.9, 0.84], trim: Wt }), z = d / 2 + 0.04; k.ao = null;
    // Great doors with crosses on them, one standing open on the dark inside.
    k.box(-0.4, q.y0 + 1.7, z - 0.05, 3.9, 3.4, 0.05, L.PLAIN, [0.012, 0.011, 0.010]); for (const [x, yaw] of [[1.05, 0], [-2.75, -0.95]]) { const M = k.M.clone(); k.at(M.clone().multiply(new THREE.Matrix4().makeRotationY(yaw).setPosition(x - (yaw ? 0.6 : 0), q.y0, z + (yaw ? 0.85 : 0)))); k.box(0.0, 1.68, 0, 1.92, 3.3, 0.07, L.BOARD, wood, { turn: true }); for (const y of [0.12, 1.68, 3.24]) k.box(0, y, 0.05, 1.92, 0.18, 0.05, L.BOARD, Wt); for (const e of [-0.87, 0.87]) k.box(e, 1.68, 0.05, 0.18, 3.3, 0.05, L.BOARD, Wt, { turn: true }); for (const y of [0.2, 1.76]) k.beam(V(-0.85, y, 0.05), V(0.85, y + 1.42, 0.05), 0.15, L.BOARD, Wt, 0.05); k.at(M); }
    k.box(-0.4, q.y1 + 1.5, z, 1.5, 1.6, 0.06, L.BOARD, wood, { turn: true }); for (const x of [-5.6, 4.2, 6.2]) this._window(k, x, q.y0 + 2.1, z - 0.02, 0.95, 1.05, Wt); for (const x of [-5, 0, 5]) this._window(k, x, q.y0 + 2.1, -z + 0.02, 0.95, 1.05, Wt, -1); { const M = k.M.clone(); k.at(M.clone().multiply(new THREE.Matrix4().makeRotationY(Math.PI / 2))); this._window(k, 0, q.y1 + 1.2, w / 2 + 0.02, 1.1, 1.3, Wt, 1, 0.9); k.at(M); }
    this._wall(B, -w / 2, d / 2, w / 2, d / 2); this._wall(B, -w / 2, -d / 2, w / 2, -d / 2); this._wall(B, -w / 2, -d / 2, -w / 2, d / 2); this._wall(B, w / 2, -d / 2, w / 2, d / 2);
    // Round bales in the grass, and a fence with a gap for the gate.
    const hay = [0.66, 0.50, 0.24], hw = B.c.hw; for (let i = 0; i < 5; i++) { const s = g.s + (R() - 0.5) * 42, lat = g.side * (hw + 9 + R() * 4), p = B.at(s, lat); const [lx, lz] = [p.x, p.z]; if (Math.hypot(lx + B.base.x - g.pad.x, lz + B.base.z - g.pad.z) < 11) continue; const y = B.ground(lx, lz), yaw = R() * 6; k.place(lx, y + 0.72, lz, yaw, 0, Math.PI / 2); k.tube(0, 0, -0.62, 0.62, 0.76, 0.76, 18, L.PLAIN, hay, { rows: 5, bump: (a, u) => 0.02 * Math.sin(u * 40) + 0.015 * Math.sin(a * 9 + u * 7) }); k.place(lx, y + 0.72, lz, yaw, 0, -Math.PI / 2); k.tube(0, 0, 0.60, 0.621, 0.76, 0.74, 18, L.PLAIN, hay.map((v) => v * 0.85)); B.solid(lx, lz, 0.7, 1.2, 'wood'); }
    this._fence(B, g.a - 14, g.b + 14, (s) => g.side * (B.rs(s).hw + 5.6), [g.s - 5, g.s + 4]);
  }
  _chapel(B) {
    const { g, k, R } = B; this._face(B, (R() - 0.5) * 0.5 + Math.PI / 2 * (R() < 0.5 ? 1 : -1)); const Wh = [0.80, 0.78, 0.72], tr = [0.5, 0.46, 0.4], w = 9, d = 5.6; k.ao = (p) => lerp(0.6, 1, sat(p.y / 1.2)); const q = this._house(k, { w, d, h: 3.5, rise: 3.9, wall: L.PLAIN, wallC: Wh, roof: L.SHINGLE, roofC: [0.62, 0.62, 0.66], trim: tr, over: 0.35 });
    const x = w / 2 + 1.15; k.box(x, 3.6, 0, 2.7, 9.2, 2.7, L.PLAIN, Wh); k.ao = null; k.box(x, 8.2, 0, 2.95, 0.22, 2.95, L.STONE, [1, 1, 1]); const T = 8.3, P = 1.55, sp = T + 4.6; for (const [a, b] of [[[-P, P], [P, P]], [[P, P], [P, -P]], [[P, -P], [-P, -P]], [[-P, -P], [-P, P]]]) k.tri(V(x + a[0], T, a[1]), V(x + b[0], T, b[1]), V(x, sp, 0), L.SHINGLE, [0.62, 0.62, 0.66]); k.box(x, sp + 0.45, 0, 0.09, 1.2, 0.09, L.IRON, [0.6, 0.6, 0.6]); k.box(x, sp + 0.65, 0, 0.09, 0.09, 0.62, L.IRON, [0.6, 0.6, 0.6]);
    for (const e of [1, -1]) { k.box(x, 7.0, e * 1.36, 0.8, 1.3, 0.05, L.PLAIN, [0.02, 0.02, 0.02]); for (const u of [-2.6, 0, 2.6]) { k.glow = 0.9; k.box(u, q.y0 + 2.0, e * (d / 2 + 0.02), 0.62, 1.5, 0.05, L.PLAIN, [0.05, 0.06, 0.08]); k.tube(u, e * (d / 2 + 0.02) , q.y0 + 2.74, q.y0 + 2.75, 0.31, 0.31, 10, L.PLAIN, [0.05, 0.06, 0.08]); k.glow = 0; k.box(u, q.y0 + 1.2, e * (d / 2 + 0.06), 0.86, 0.10, 0.18, L.STONE, [1.1, 1.1, 1.05]); } } k.box(x + 1.37, 1.55, 0, 0.06, 2.3, 1.25, L.DARK, [1.1, 1, 0.9], { turn: true }); k.box(x + 1.4, 2.78, 0, 0.12, 0.2, 1.6, L.STONE, [1.1, 1.1, 1.05]); this._wall(B, -w / 2, d / 2, w / 2 + 2, d / 2); this._wall(B, -w / 2, -d / 2, w / 2 + 2, -d / 2); this._wall(B, -w / 2, -d / 2, -w / 2, d / 2);
    // A low wall of field stones round it.
    k.at(new THREE.Matrix4()); const cx = g.pad.x - B.base.x, cz = g.pad.z - B.base.z, n = 44, open = Math.atan2(-g.side * Math.cos(B.c.th), g.side * Math.sin(B.c.th)); for (const [r, f] of [[9.6, true], [9.1, false]]) k.sheet(n, 1, (i, j) => { const a = open + 0.22 + (i / n) * (Math.PI * 2 - 0.44), X = cx + Math.sin(a) * r, Z = cz + Math.cos(a) * r, y = B.ground(X, Z); return { p: V(X, y + (j ? 0.85 + 0.12 * noise1(i * 0.9) : -0.5), Z), u: (i / n) * 58, v: j * 1.3 }; }, L.STONE, [0.95, 0.93, 0.88], !f); k.sheet(n, 1, (i, j) => { const a = open + 0.22 + (i / n) * (Math.PI * 2 - 0.44), r = j ? 9.65 : 9.05, X = cx + Math.sin(a) * r, Z = cz + Math.cos(a) * r, y = B.ground(cx + Math.sin(a) * 9.6, cz + Math.cos(a) * 9.6); return { p: V(X, y + 0.85 + 0.12 * noise1(i * 0.9), Z), u: (i / n) * 58, v: j * 0.6 }; }, L.STONE, [1.1, 1.08, 1.02], true); for (let i = 0; i <= n; i += 1) { const a = open + 0.22 + (i / n) * (Math.PI * 2 - 0.44); B.solid(cx + Math.sin(a) * 9.35, cz + Math.cos(a) * 9.35, 0.6, 0.9); }
  }
  _mill(B) {
    const { g, k, R } = B; this._face(B, (R() - 0.5) * 0.5); const Wh = R() < 0.6 ? [0.82, 0.79, 0.72] : null, H = 10.5; k.ao = (p) => lerp(0.6, 1, sat(p.y / 1.8)); k.tube(0, 0, -1.6, H, 3.7, 2.45, 26, Wh ? L.PLAIN : L.STONE, Wh || [1, 0.97, 0.9], { rows: 8, cap: false }); k.ao = null; k.tube(0, 0, H - 0.05, H + 0.25, 2.75, 2.8, 26, L.DARK, [1.2, 1.1, 1]); k.tube(0, 0, H + 0.2, H + 3.1, 2.75, 0.25, 20, L.SHINGLE, [0.7, 0.64, 0.58], { rows: 3, bump: (a, y) => 0.35 * Math.sin(Math.PI * sat((y - H - 0.2) / 2.9)) });
    for (const [a, y] of [[0.5, 3.6], [-0.7, 6.3], [0.1, 8.4], [2.6, 4], [-2.4, 6.6]]) { const M = k.M.clone(), r = lerp(3.7, 2.45, (y + 1.6) / (H + 1.6)) + 0.0; k.at(M.clone().multiply(new THREE.Matrix4().makeRotationY(a).multiply(new THREE.Matrix4().makeTranslation(0, y, r - 0.06)))); this._window(k, 0, 0, 0, 0.7, 0.95, [1.8, 1.75, 1.6]); k.at(M); } k.box(0, 1.15, 3.62, 1.25, 2.3, 0.14, L.DARK, [1.3, 1.1, 0.9], { turn: true }); k.box(0, 2.4, 3.6, 1.6, 0.22, 0.3, L.STONE, [1.1, 1.1, 1]); B.solid(...B.local(0, 0), 3.7, 9);
    // Sails, on their own so that they can turn.
    const s = new Kit(), Dk = [1.2, 1.1, 1.0], sail = [0.80, 0.74, 0.62]; for (let i = 0; i < 4; i++) { s.at(new THREE.Matrix4().makeRotationZ((i * Math.PI) / 2)); s.beam(V(0, 0.2, 0), V(0, 7.6, 0), 0.2, L.DARK, Dk); for (let y = 1.6; y < 7.6; y += 0.55) s.box(0.68, y, 0.04, 1.5, 0.05, 0.05, L.DARK, Dk); s.box(1.42, 4.6, 0.04, 0.06, 6, 0.05, L.DARK, Dk); s.box(-0.10, 4.6, 0.02, 0.2, 6, 0.05, L.DARK, Dk); const cl = (z, f) => s.sheet(4, 12, (a, b) => ({ p: V(0.05 + (a / 4) * 1.35, 1.65 + (b / 12) * 5.8, z + 0.10 * Math.sin((a / 4) * Math.PI)) }), L.PLAIN, sail, f); cl(0.07, false); cl(0.065, true); } s.at(new THREE.Matrix4().makeRotationX(Math.PI / 2)); s.tube(0, 0, -1.4, 0.4, 0.28, 0.24, 10, L.DARK, Dk);
    const m = new THREE.Mesh(s.geometry(), this.mat); m.castShadow = m.receiveShadow = true; const p = V(0, H + 1.1, 3.35).applyMatrix4(k.M), piv = new THREE.Group(); piv.position.copy(p); piv.rotation.set(-0.09, B.yaw, 0, 'YXZ'); m.rotation.z = R() * 6; piv.add(m); B.o.add(piv); B.it.turn = m; this._fence(B, g.a - 8, g.b + 8, (q) => g.side * (B.rs(q).hw + 5.2), [g.s - 4, g.s + 4]);
  }
  _castle(B) {
    const { g, k, R } = B; this._face(B, (R() - 0.5) * 0.4); const C = [0.98, 0.94, 0.85], seed = R() * 90, moss = (p) => { const n = noise2(p.x * 0.5 + seed, p.z * 0.5 + p.y * 0.4); return lerp(0.55, 1, sat(p.y / 2.5)) * (0.86 + 0.2 * n); }; k.ao = moss;
    const tower = (x, z, r, h, brk, a0) => { const n = 28, top = (a) => h - brk * smoothstep(-0.1, 0.9, Math.sin(a + a0)) * (0.8 + 0.4 * noise1(a * 3 + seed)) + 0.5 * noise1(a * 7 + seed); for (const [rr, inw] of [[r, false], [r - 0.9, true]]) k.sheet(n, 8, (i, j) => { const a = (i / n) * Math.PI * 2, y = lerp(-2.5, top(a), j / 8), q = rr + (inw ? 0 : 0.06 * (h - y) * 0.35); return { p: V(x + Math.sin(a) * q, y, z + Math.cos(a) * q), u: a * r, v: y + 4 }; }, L.STONE, C, inw); k.sheet(n, 1, (i, j) => { const a = (i / n) * Math.PI * 2, q = j ? r - 0.92 : r + 0.02; return { p: V(x + Math.sin(a) * q, top(a), z + Math.cos(a) * q), u: a * r, v: j * 0.9 }; }, L.STONE, [1.05, 1.02, 0.95], false); for (const [a, y] of [[0.2, 4.2], [-0.8, 7.6], [0.9, 10.5]]) if (y < h - brk) { const M = k.M.clone(); k.at(M.clone().multiply(new THREE.Matrix4().makeTranslation(x, 0, z).multiply(new THREE.Matrix4().makeRotationY(a)))); k.box(0, y, r + 0.04, 0.34, 1.7, 0.3, L.PLAIN, [0.01, 0.01, 0.01]); for (const e of [-1, 1]) k.box(e * 0.32, y, r + 0.10, 0.26, 2.0, 0.26, L.STONE, [1.15, 1.1, 1.02]); k.at(M); } const [X, Z] = B.local(x, z); B.solid(X, Z, r, 9); };
    tower(-9.5, 1, 4.3, 16.5, 5.5, R() * 6); tower(11, -2, 3.1, 9, 5.5, R() * 6);
    // The curtain wall between them, with what is left of a gate.
    const n = 40, x0 = -6.2, x1 = 8.6, gate = 1.2, top = (x) => 6.4 + 1.7 * noise1(x * 0.55 + seed) + 0.7 * noise1(x * 1.9 + seed) - 3.6 * smoothstep(3.2, 7.4, x), low = (x) => { const u = (x - gate) / 1.9; return Math.abs(u) < 1 ? 2.3 + 1.5 * Math.sqrt(1 - u * u) : -2.5; }, zz = (x) => 1.4 - 0.10 * (x - x0), th = 1.4;
    const X = (i) => lerp(x0, x1, i / n), side = (dz, fl) => k.sheet(n, 6, (i, j) => { const x = X(i), y = lerp(low(x), Math.max(low(x) + 0.3, top(x)), j / 6); return { p: V(x, y, zz(x) + dz), u: x + 20, v: y + 4 }; }, L.STONE, C, fl); side(th / 2, false); side(-th / 2, true); k.sheet(n, 1, (i, j) => { const x = X(i); return { p: V(x, Math.max(low(x) + 0.3, top(x)), zz(x) + (j ? -th / 2 : th / 2)), u: x, v: j * th }; }, L.STONE, [1.05, 1.02, 0.95], false); k.sheet(12, 1, (i, j) => { const a = (i / 12) * Math.PI, x = gate - Math.cos(a) * 1.9; return { p: V(x, i === 0 || i === 12 ? 2.3 : low(x), zz(x) + (j ? th / 2 : -th / 2)), u: i * 0.5, v: j * th }; }, L.STONE, C, false); for (const e of [-1, 1]) k.box(gate + e * 1.93, 0.6, zz(gate), 0.08, 3.5, th, L.STONE, C); this._wall(B, x0, zz(x0), gate - 2.4, zz(gate), 0.8); this._wall(B, gate + 2.4, zz(gate), x1, zz(x1), 0.8);
    for (let i = 0; i < 16; i++) { const x = lerp(-13, 14, R()), z = 4 + R() * 9, q = 0.3 + R() * 0.75, y = B.ground(...B.local(x, z)) - B.y0; const M = k.M.clone(); k.at(M.clone().multiply(new THREE.Matrix4().makeRotationFromEuler(new THREE.Euler(R() * 0.8, R() * 6, R() * 0.8)).setPosition(x, y + q * 0.2, z))); k.box(0, 0, 0, q * 1.5, q, q * 1.1, L.STONE, C, { shift: R() * 9 }); k.at(M); if (q > 0.5) B.solid(...B.local(x, z), q * 0.7, q); }
  }
  _temple(B) {
    const { g, k, R } = B; this._face(B, (R() - 0.5) * 0.5); const C = [1.9, 1.5, 1.14], D = [1.75, 1.36, 1.02]; k.ao = (p) => lerp(0.68, 1, sat(p.y / 1.5)); for (let i = 0; i < 3; i++) k.box(0, -0.6 + i * 0.34, 0, 25 - i * 1.5, 1.2, 15 - i * 1.5, L.BLOCK, C, { shift: i * 3.1 }); const y = 0.68, cols = 6, H = 7.4, stand = [];
    for (const z of [-4.6, 4.6]) for (let i = 0; i < cols; i++) { const x = lerp(-10, 10, i / (cols - 1)), whole = R() < 0.62, h = whole ? H : 0.8 + R() * 3.8; stand.push([x, z, whole]); k.box(x, y + 0.16, z, 1.9, 0.34, 1.9, L.BLOCK, C, { shift: i }); k.tube(x, z, y + 0.3, y + h, 0.80, whole ? 0.66 : 0.74, 20, L.BLOCK, D, { rows: 7, bump: (a, v) => -0.035 * Math.abs(Math.sin(a * 10)) - (Math.abs((v / 1.05) % 1) < 0.05 ? 0.03 : 0) + (v > y + h - 0.6 && !whole ? 0.10 * noise2(a * 2, i) : 0) }); if (whole) { k.tube(x, z, y + H, y + H + 0.35, 0.72, 1.02, 16, L.BLOCK, C); k.box(x, y + H + 0.52, z, 2.1, 0.36, 2.1, L.BLOCK, C, { shift: i + 2 }); } B.solid(...B.local(x, z), 0.95, 6); }
    for (let i = 0; i < stand.length - 1; i++) { const [x, z, w] = stand[i], [x1, z1, w1] = stand[i + 1]; if (w && w1 && z === z1) k.box((x + x1) / 2, y + H + 1.22, z, x1 - x + 0.1, 1.05, 1.6, L.BLOCK, C, { shift: i * 1.7 }); }
    for (let i = 0; i < 13; i++) { const x = (R() - 0.5) * 30, z = 3 + R() * 9, a = R() * 6, q = 0.62 + R() * 0.15, [lx, lz] = B.local(x, z), gy = Math.abs(z) < 7.5 && Math.abs(x) < 12.5 ? 0.6 : B.ground(lx, lz) - B.y0, M = k.M.clone(); if (i % 3) { k.at(M.clone().multiply(new THREE.Matrix4().makeRotationFromEuler(new THREE.Euler(0, a, Math.PI / 2, 'YXZ')).setPosition(x, gy + q * 0.75, z))); k.tube(0, 0, -0.55, 0.55, q, q, 16, L.BLOCK, D, { bump: (t) => -0.035 * Math.abs(Math.sin(t * 10)) }); k.at(k.M.clone().multiply(new THREE.Matrix4().makeRotationX(Math.PI))); k.tube(0, 0, 0.54, 0.55, q, q, 16, L.BLOCK, D); } else { k.at(M.clone().multiply(new THREE.Matrix4().makeRotationFromEuler(new THREE.Euler(R() * 0.5, a, R() * 0.4)).setPosition(x, gy + 0.3, z))); k.box(0, 0, 0, 1.9, 0.9, 1.0, L.BLOCK, C, { shift: i }); } k.at(M); B.solid(lx, lz, 0.75, 1); }
  }
}
