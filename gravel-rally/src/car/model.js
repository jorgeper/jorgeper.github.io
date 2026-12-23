// Everything you see of the car: bodywork, glass, cockpit, wheels, lamps, mud flaps.
import * as THREE from 'three';
import { mergeGeometries } from '../core/merge.js';
import { patch, rep, NOISE, U } from '../render/shared.js';
import { paintLivery, ATLAS } from './livery.js';
import { Cake, CAKE } from './cake.js';
import { ENV, BUGS, paneMaterial, lampMaterial, shiny } from './glass.js';
import { Cabin } from './cabin.js';
import { fetchBytes, clamp, damp, lerp, sat, smoothstep, rng } from '../core/util.js';

const UP = new THREE.Vector3(0, 1, 0);
const cache = {};
export async function loadBody(id, lite = false) {
  if (lite) id += '-lite'; if (cache[id]) return cache[id];
  const b = await fetchBytes(`assets/car/${id}.b64.txt`), n = new DataView(b).getUint32(0, true);
  const h = JSON.parse(new TextDecoder().decode(new Uint8Array(b, 4, n)));
  return (cache[id] = { h, b, o: 4 + n });
}

export const ATL = /* glsl */`
uniform sampler2D tPaint, tMask; uniform float uInside, uDirt, uDust, uBrake, uWetCar, uLamp, uBeads, uBeadT, uLeft, uRight; uniform vec3 uMudCol, uDustCol; const float PPMS = ${(ATLAS.PPM / ATLAS.SIZE).toFixed(6)};
varying vec3 vRest, vRestN; varying vec4 vPart;
vec2 atlasUv(vec3 p, vec3 n){
  // The pictures of the nose and tail only go on the nose and the tail; edges elsewhere take the colour of the side or top they belong to.
  bool ends = n.z > 0. ? p.z > 1.45 : p.z < -1.40;
  const float S = ${ATLAS.SIZE}., K = ${ATLAS.PPM}.; vec2 q; vec3 a = abs(n);
#ifndef PANE
  if(vPart.y > .06 && vPart.y < .2) return vec2((${ATLAS.Z}-min(p.z,-1.8))*K, ${ATLAS.rowT}.+(p.x+${ATLAS.HX})*K)*vec2(1.,-1.)/S+vec2(0.,1.);
#endif
  if(n.y > .60 && a.y > a.z*.95 && !(a.x > .02 && abs(p.x) > .72 && p.y < .88)) q = vec2((${ATLAS.Z}-p.z)*K, ${ATLAS.rowT}.+(p.x+${ATLAS.HX})*K);
  else if(a.x > a.z*(abs(p.z) < 1.84 ? .12 : .82) || (n.y > .60 && a.x > a.z) || (!ends && abs(p.x) > .50 && a.x > .02 && n.y < .60)) q = p.x > 0. ? vec2((${ATLAS.Z}-p.z)*K,(${ATLAS.Y1}-p.y)*K) : vec2((p.z+${ATLAS.Z})*K, ${ATLAS.rowR}.+(${ATLAS.Y1}-p.y)*K);
  else if(!ends) q = vec2((${ATLAS.Z}-p.z)*K, ${ATLAS.rowT}.+(p.x+${ATLAS.HX})*K);
  else q = n.z > 0. ? vec2((p.x+${ATLAS.HX})*K, ${ATLAS.rowE}.+(${ATLAS.Y1}-p.y)*K) : vec2(${ATLAS.endW}.+(${ATLAS.HX}-p.x)*K, ${ATLAS.rowE}.+(${ATLAS.Y1}-p.y)*K);
  return vec2(q.x/S, 1.-q.y/S);
}
${NOISE}
${CAKE}
${ENV}
${BUGS}
// Beads of rain standing on the lacquer, and the ones that have run together and trickle down. Returns a slope.
vec2 beads(vec2 p, float run, float px){
  vec2 g = vec2(0.); float vis = smoothstep(.012,.003,px); if(vis <= 0.) return g;
  for(int k=0;k<2;k++){ float s = k == 0 ? 78. : 41.; vec2 q = p*s+float(k)*7.7, i = floor(q), h = hash22(i+float(k)*3.1), f = fract(q)-.22-.56*h; float R = .12+.20*hash12(i+9.), r = length(f); g += f/R*smoothstep(R,R*.72,r)*step(hash12(i+4.),.30+.45*uBeads); }
  if(run > 0.){ float c = floor(p.x*17.), h = hash12(vec2(c,3.)); float y = p.y*2.2+uBeadT*(.25+.6*h)+h*7., id = floor(y), f = fract(y), x = fract(p.x*17.)-.5-.25*sin(p.y*26.+h*20.), hh = hash12(vec2(c,id)); float w = .16*smoothstep(1.,.12,f); if(hh < .55*uBeads) g += vec2(x/.14*smoothstep(w,w*.4,abs(x)),0.)*run*1.2; }
  return clamp(g,-1.6,1.6)*vis; }
`;

/** Shared patch: rest-pose coordinates, dirt, and the marker that keeps the car sharp in motion blur. */
export function carMark(mat, key = 'mark') {
  return patch(mat, key, (sh) => { sh.fragmentShader = rep(sh.fragmentShader, '#include <opaque_fragment>', '#include <opaque_fragment>\ngl_FragColor.a = 0.;'); });
}
/** Plain parts still collect mud and dust. */
function dirty(mat, S, strength = 1) {
  return patch(mat, 'dirty', (sh) => {
    Object.assign(sh.uniforms, { uDirt: S.uDirt, uDust: S.uDust, uMudCol: S.uMudCol, uDustCol: S.uDustCol });
    sh.vertexShader = rep(sh.vertexShader, '#include <common>', '#include <common>\nvarying vec3 vOP;'); sh.vertexShader = rep(sh.vertexShader, '#include <begin_vertex>', '#include <begin_vertex>\nvOP = position;');
    let f = rep(sh.fragmentShader, '#include <common>', '#include <common>\nvarying vec3 vOP; uniform float uDirt,uDust; uniform vec3 uMudCol,uDustCol;\n' + NOISE);
    f = rep(f, '#include <roughnessmap_fragment>', `#include <roughnessmap_fragment>\n float dm = clamp((uDirt*1.15 + uDust*.7)*${strength.toFixed(2)}*(.35+.95*fbm2(vOP.zy*9.+vOP.x*4.)),0.,.94);\n diffuseColor.rgb = mix(diffuseColor.rgb,mix(uDustCol*.65,uMudCol*.8,clamp(uDirt*1.15/(uDirt*1.15+uDust*.7+.001),0.,1.)),dm); roughnessFactor = mix(roughnessFactor,.92,dm);`);
    f = rep(f, '#include <metalnessmap_fragment>', '#include <metalnessmap_fragment>\n metalnessFactor *= 1.-dm;');
    sh.fragmentShader = f;
  });
}

/** Door mirrors are set for the driver, who sees the road behind in both. */
const aim = (g, s) => { const n = g.attributes.normal, v = s > 0 ? [-0.21, 0.06, -0.976] : [0.41, 0.03, -0.911]; for (let i = 0; i < n.count; i++) n.setXYZ(i, ...v); return g; };
export class CarModel {
  static mark(m) { return carMark(m); }
  /** lite: fewer triangles and less going on in the cabin, for slower machines. */
  constructor(renderer, lite = false) {
    this.lite = lite;
    this.group = new THREE.Group(); this.group.matrixAutoUpdate = true;
    this.S = { uInside: { value: 0 }, uDirt: { value: 0 }, uDust: { value: 0 }, uBrake: { value: 0 }, uMudCol: { value: new THREE.Color(0.105, 0.07, 0.04) }, uDustCol: { value: new THREE.Color(0.2415, 0.161, 0.092) }, tPaint: { value: null }, tMask: { value: null }, uWetCar: { value: 0 }, uLamp: { value: 1 }, tCube: { value: null }, uCube: { value: 0 }, uBeads: { value: 0 }, uBeadT: { value: 0 }, uBugs: { value: 0 }, uGlow: { value: 0.35 }, uAmbC: U.uAmbient, uWip: { value: new THREE.Vector4(0, 0, 0, 1) }, uWipeA: { value: 0 }, uHotDisc: { value: 0 }, uLeft: { value: 1 }, uRight: { value: 1 }, ...Cake.uniforms() };
    this.aniso = renderer.capabilities.getMaxAnisotropy();
    this._materials();
  }

  _materials() {
    const S = this.S;
    const vs = (sh) => {
      sh.vertexShader = rep(sh.vertexShader, '#include <common>', '#include <common>\nattribute vec3 aRest; attribute vec3 aRestN; attribute vec4 aPart; varying vec3 vRest, vRestN; varying vec4 vPart;\n' + NOISE + CAKE);
      sh.vertexShader = rep(sh.vertexShader, '#include <begin_vertex>', '#include <begin_vertex>\nvRest = aRest; vRestN = aRestN; vPart = aPart;\n if(aPart.y < .5){ float ck = cakeAt(aRest); if(ck > .02) transformed += cakeDir(aRest)*ck*(.25+1.1*ckLump(aRest))*.034; transformed.y += uCkB.w*.040*smoothstep(.30,.80,aRestN.y)*smoothstep(.62,.80,aRest.y)*(.55+.8*vnoise(aRest.xz*7.)); }');
      Object.assign(sh.uniforms, S); sh.fragmentShader = rep(sh.fragmentShader, '#include <common>', '#include <common>\n' + ATL);
    };
    this.paint = new THREE.MeshPhysicalMaterial({ roughness: 0.42, metalness: 0, clearcoat: 1, clearcoatRoughness: 0.04, side: THREE.DoubleSide });
    patch(this.paint, 'carpaint', (sh) => {
      vs(sh);
      let f = sh.fragmentShader;
      f = rep(f, '#include <map_fragment>', /* glsl */`
        vec3 rn = normalize(vRestN); vec2 auv = atlasUv(vRest, vPart.y > .5 ? -rn : rn);
        vec2 gx = dFdx(vRest.xy)*0., gy = gx;
        // Gradients from the projection plane, so there are no seams where projections meet.
        float px = max(length(dFdx(vRest)),length(dFdy(vRest)))*${(ATLAS.PPM / ATLAS.SIZE).toFixed(6)};
        vec2 g1 = vec2(px,0.), g2 = vec2(0.,px);
        vec4 mk = textureGrad(tMask, auv, g1, g2);
        bool inner = vPart.y > .5 || (!gl_FrontFacing); if(uInside > .5 && vPart.y > .5) discard;
        bool rubber = (vPart.y > .2 && vPart.y < .45) || (mk.r > .5 && !inner), cabin = inner && vPart.y < .85 && vPart.y > .5;
        vec3 base = textureGrad(tPaint, auv, g1, g2).rgb; if(rubber){ base = vec3(.012); mk.g = .5; mk.b = 0.; }
        if(rn.y < -.55) { base = vec3(.02); mk.g = .5; }
        float fin = mk.g; float plastic = smoothstep(.25,.45,fin), chrome = smoothstep(.93,.99,fin), tail = step(.66,fin)*step(fin,.76), amber = step(.78,fin)*step(fin,.88), satin = smoothstep(.2,.33,fin)*(1.-plastic);
        tail *= step(vRest.z,-1.4); amber *= step(base.b*4.,base.r);
        if(inner){ base = cabin ? vec3(.17,.175,.18) : vec3(.020); plastic = 1.; chrome = tail = amber = satin = 0.; mk.b = 0.; }
        float ao = vPart.x;
        // Tail lamps: a ribbed lens with something behind it. Smashed, there is only a dark hole with a few splinters left.
        float lens = max(tail,amber), rib = 0., glow = 0., smash = lens*smoothstep(.34,.40,vPart.z+.10*(vnoise(vRest.xy*60.)-.5)); vec2 lq = abs(vRest.z) > 1.8 ? vRest.xy : vRest.zy;
        if(lens > .5){ rib = .5+.5*cos(lq.x*520.); glow = (.35+.65*rib)*(.55+1.5*exp(-pow(abs(fract(lq.x*11.)-.5)*2.6,2.)*2.)); base = mix(base*(.40+.75*rib),vec3(.008),smash); lens *= 1.-smash; tail *= 1.-smash; }
        // Damage: scuffed paint, then primer, then bare metal along the creases.
        float dmg = vPart.z; float nz = fbm2(vRest.zy*26.+vRest.x*13.), scr = vnoise(vec2(vRest.z*9.+vRest.x*5., vRest.y*170.+vRest.x*30.));
        float bare = smoothstep(.62,.92, dmg*1.05+nz*.55-.18)*(1.-float(inner)); float scuff = smoothstep(.30,.8,dmg+nz*.35-.12)*smoothstep(.45,.75,scr);
        base = mix(base, vec3(.42,.41,.40), clamp(scuff*.75,0.,1.)); base = mix(base, mix(vec3(.30,.29,.28),vec3(.16,.12,.10),nz), bare*.85);
        // Mud thrown up from the wheels, dust settling on top.
        float wz = min(abs(vRest.z-1.22), abs(vRest.z+1.22));
        float spray = exp(-wz*wz*2.4)*.6 + .42*smoothstep(-.3,-2.1,vRest.z) + .15;
        float low = smoothstep(1.02,.28,vRest.y);
        float sp = fbm2(vRest.zy*7.+vRest.x*3.1), fine = vnoise(vRest.zy*95.+vRest.xx*60.), mid = vnoise(vRest.zy*36.+vRest.xx*22.);
        float mud = clamp(uDirt*1.9*(low*(.40+spray)+.13*spray) + (sp-.5)*.75*uDirt,0.,1.);
        mud = smoothstep(.34,.66, mud + (fine-.5)*.42 + (mid-.5)*.30)*smoothstep(.0,.12,uDirt);
        float dst = clamp(uDust*(.30+.55*low+.42*max(rn.y,0.)+.35*spray)*(.55+.8*sp),0.,.80);
        if(inner){ mud *= .0; dst *= .4; }
        base = mix(base, uDustCol, dst); base = mix(base, uMudCol*(.7+.5*fine), mud);
        // The thick stuff: ck is how deep it lies here, in the same units as the vertex shader.
        float ck = inner ? 0. : cakeAt(vRest)*(.25+1.1*ckLump(vRest)); vec2 cq = abs(vRest.z) > 1.86 ? vRest.xy : vRest.zy; float grit = vnoise(cq*58.)*.6+vnoise(cq*130.)*.4;
        float thick = smoothstep(.10,.24, ck+(grit-.5)*.16), top = inner ? 0. : smoothstep(.10,.34, uCkB.w*smoothstep(.30,.80,rn.y)*smoothstep(.62,.80,vRest.y)*(.6+.8*vnoise(vRest.xz*7.))+(grit-.5)*.10);
        base = mix(base, uCakeCol*mix(1.35,.82,uCakeWet)*(.62+.62*grit)*mix(.72,1.08,smoothstep(.15,.7,ck)), thick); base = mix(base, vec3(.80,.85,.92)*(.93+.1*grit), top);
        float ckH = (thick*(ck+.10*grit)+top*(uCkB.w*.8+.06*grit))*.034; mud = max(mud, max(thick,top));
        float bugK = inner || rubber ? 0. : smoothstep(.10,.45,rn.z+(vRest.z > .7 ? rn.y*.35 : 0.)); if(bugK > .02){ vec4 bg = bugs(rn.y > .62 ? vec2(vRest.x,-vRest.z) : vRest.xy); base = mix(base,bg.rgb,bg.a*bugK*(1.-mud)); mud = max(mud,bg.a*bugK*.7); }
        diffuseColor.rgb = base*mix(.45,1.,max(ao,thick*.6));
        float cover = clamp(max(mud,dst*.95),0.,1.);
        float clean = (1.-cover)*(1.-bare)*(1.-scuff*.8);
        vec3 brakeGlow = tail*vec3(1.,.035,.02)*glow*(uBrake*(7.+uLamp)+.35*uLamp)*(1.-cover*.8)*(vRest.x > 0. ? uLeft : uRight);`);
      f = rep(f, '#include <roughnessmap_fragment>', 'float roughnessFactor = mix(mix(.42,.62,plastic),.55,satin); roughnessFactor = mix(roughnessFactor,.12,chrome); roughnessFactor = mix(roughnessFactor,.22,lens); if(cabin) roughnessFactor = .5; roughnessFactor = mix(roughnessFactor,.45,bare); roughnessFactor = mix(roughnessFactor,.93,cover); roughnessFactor = mix(roughnessFactor,mix(.95,.52+.3*grit,uCakeWet),thick);');
      f = rep(f, '#include <metalnessmap_fragment>', 'float metalnessFactor = max(chrome*.9, bare*.75)*(1.-cover);');
      f = rep(f, '#include <normal_fragment_maps>', /* glsl */`
        // Panel gaps are carved into the surface normal.
        if(!inner){ float e = .0016*${(ATLAS.PPM / ATLAS.SIZE).toFixed(6)}*1.; vec2 ex = vec2(max(e,px*.6),0.);
          float hx = textureGrad(tMask,auv+ex,g1,g2).b-textureGrad(tMask,auv-ex,g1,g2).b, hy = textureGrad(tMask,auv+ex.yx,g1,g2).b-textureGrad(tMask,auv-ex.yx,g1,g2).b;
          vec3 dx = dFdx(-vViewPosition), dy = dFdy(-vViewPosition); vec2 dux = dFdx(auv), duy = dFdy(auv);
          if(length(dux)+length(duy) < .05){ vec3 tU = dx*duy.y-dy*dux.y, tV = dy*dux.x-dx*duy.x; float s = sign(dux.x*duy.y-dux.y*duy.x); normal = normalize(normal + (normalize(tU+1e-9)*hx + normalize(tV+1e-9)*hy)*s*.55); }
          }
        if(thick+top > .01){ vec3 sx = dFdx(-vViewPosition), sy = dFdy(-vViewPosition), r1 = cross(sy,normal), r2 = cross(normal,sx); float dt = dot(sx,r1); vec3 gr = sign(dt)*(dFdx(ckH)*r1+dFdy(ckH)*r2); normal = normalize(max(abs(dt),1e-9)*normal-gr*1.3); }
        // Crumpled metal: light it by its actual folds.
        if(dmg > .02){ vec3 fn = normalize(cross(dFdx(-vViewPosition),dFdy(-vViewPosition))); if(dot(fn,normal) < 0.) fn = -fn; normal = normalize(mix(normal,fn,smoothstep(.02,.22,dmg)*.9)); }`);
      f = rep(f, '#include <clearcoat_normal_fragment_begin>', `vec3 clearcoatNormal = normal; float bd = 0.;
        if(uBeads > .02 && !inner && cover < .8){ float pxm = max(length(dFdx(vRest)),length(dFdy(vRest))); bool flat_ = rn.y > .72; vec2 bp = flat_ ? vRest.xz : abs(vRest.z) > 1.9 && abs(rn.z) > .7 ? vRest.xy : vRest.zy; vec2 g = beads(bp, flat_ ? 0. : 1., pxm)*uBeads*(1.-cover); bd = length(g); vec3 t1 = normalize(dFdx(-vViewPosition)), t2 = normalize(cross(normal,t1)); clearcoatNormal = normalize(normal+(t1*g.x+t2*g.y)*.55); normal = normalize(mix(normal,clearcoatNormal,.35)); }`);
      f = rep(f, '#include <lights_physical_fragment>', '#include <lights_physical_fragment>\n material.clearcoat = clean*max((1.-plastic)*(1.-satin*.8),lens); material.clearcoatRoughness = mix(.045,.3,dst);');
      f = rep(f, '#include <emissivemap_fragment>', '#include <emissivemap_fragment>\n totalEmissiveRadiance += brakeGlow;');
      f = rep(f, '#include <lights_fragment_maps>', `#include <lights_fragment_maps>\n if(uCube > .5 && !inner){ vec3 rc = reflect(-geometryViewDir, geometryClearcoatNormal); rc = normalize((vec4(rc,0.)*viewMatrix).xyz); clearcoatRadiance = textureLod(tCube, vec3(-rc.x,rc.yz), dst*4.+.3).rgb; }`);
      f = rep(f, '#include <aomap_fragment>', 'float aoc = mix(.25,1.,ao); reflectedLight.indirectDiffuse *= aoc; reflectedLight.indirectSpecular *= aoc; clearcoatSpecularIndirect *= smoothstep(.1,.8,ao)*mix(.35,1.,smoothstep(-.5,.15,rn.y));');
      sh.fragmentShader = f;
    });
    carMark(this.paint);

    const std = (o, dirt = 0) => { const m = new THREE.MeshStandardMaterial(o); if (dirt) dirty(m, S, dirt); return carMark(m); };
    this.m = {
      black: std({ color: 0x0d0d0e, roughness: 0.6 }, 1), rubber: std({ color: 0x141414, roughness: 0.88 }, 1.25), tyreIn: std({ color: 0x0b0b0b, roughness: 0.95 }),
      steel: std({ color: 0x8d9094, roughness: 0.3, metalness: 0.9 }, 0.6), chrome: std({ color: 0xd8dade, roughness: 0.08, metalness: 1 }, 0.25), dark: std({ color: 0x060607, roughness: 0.9 }),
      cage: std({ color: 0xb9bcc0, roughness: 0.4, metalness: 0.2 }), seat: std({ color: 0x1a1d26, roughness: 0.85 }), glove: std({ color: 0x17181b, roughness: 0.72 }), suede: std({ color: 0x0e0e10, roughness: 0.97 }), carbon: std({ color: 0x0c0d0f, roughness: 0.32 }), yellow: std({ color: 0xe0b010, roughness: 0.6 }),
      engine: std({ color: 0x3a3c40, roughness: 0.5, metalness: 0.7 }), red: std({ color: 0x9c1a14, roughness: 0.4 }), amber: std({ color: 0xd06a10, roughness: 0.2 }), brass: std({ color: 0xb98b3a, roughness: 0.3, metalness: 0.9 }),
      flap: std({ color: 0xb3201d, roughness: 0.7, side: THREE.DoubleSide }, 1.3), disc: std({ color: 0x6d6a66, roughness: 0.35, metalness: 0.9, emissive: 0xff3a08, emissiveIntensity: 0 }, 0.5), discR: std({ color: 0x6d6a66, roughness: 0.35, metalness: 0.9, emissive: 0xff3a08, emissiveIntensity: 0 }, 0.5),
    };
    // A hot disc glows in the ring the pads rub, darker at the hub, the rim and the drilled holes.
    { const c = document.createElement('canvas'); c.width = c.height = 128; const x = c.getContext('2d'), g = x.createRadialGradient(64, 64, 0, 64, 64, 64); [[0, 0], [0.42, 0.03], [0.6, 0.34], [0.76, 1], [0.88, 0.85], [0.97, 0.22], [1, 0.1]].forEach(([r, v]) => { const k = Math.round(v * 255); g.addColorStop(r, `rgb(${k},${k},${k})`); });
      x.fillStyle = g; x.fillRect(0, 0, 128, 128); x.fillStyle = '#0a0a0a'; for (let i = 0; i < 24; i++) { const a = i * Math.PI / 12, r = 40 + (i % 3) * 7.5; x.beginPath(); x.arc(64 + Math.cos(a) * r, 64 + Math.sin(a) * r, 1.7, 0, 7); x.fill(); } const t = new THREE.CanvasTexture(c); t.colorSpace = THREE.SRGBColorSpace; t.anisotropy = 4; this.m.disc.emissiveMap = this.m.discR.emissiveMap = t; }
    for (const k of ['chrome', 'steel']) shiny(this.m[k], S, k, { f0: k === 'chrome' ? 0.72 : 0.25, strength: 0.8, lod: k === 'chrome' ? 0.6 : 2.5 });
    this.m.glassy = carMark(shiny(new THREE.MeshStandardMaterial({ color: 0x020202, roughness: 0.05 }), S, 'mirror', { f0: 0.86, lod: 0 }));
    { const c = document.createElement('canvas'); c.width = 64; c.height = 110; const g = c.getContext('2d'); g.fillStyle = '#000'; g.fillRect(0, 0, 64, 110); g.strokeStyle = '#fff'; g.lineWidth = 9; for (const [x, y] of [[32, 0], [0, 55], [64, 55], [32, 110]]) { g.beginPath(); for (let i = 0; i <= 6; i++) { const q = (i / 6) * Math.PI * 2; g.lineTo(x + Math.sin(q) * 37, y + Math.cos(q) * 37); } g.stroke(); } const t = new THREE.CanvasTexture(c); t.wrapS = t.wrapT = THREE.RepeatWrapping; t.anisotropy = 4; this.m.grille = std({ color: 0x15161a, roughness: 0.5, metalness: 0.4, alphaMap: t, alphaTest: 0.34, side: THREE.DoubleSide }, 0.8);
      const d = document.createElement('canvas'); d.width = 32; d.height = 32; const q = d.getContext('2d'); q.fillStyle = '#6d7074'; q.fillRect(0, 0, 32, 32); q.fillStyle = '#1c1d1f'; for (let y = 0; y < 32; y += 8) q.fillRect(0, y, 32, 3); q.fillStyle = '#34363a'; for (let x = 0; x < 32; x += 4) q.fillRect(x, 0, 1.4, 32); const r = new THREE.CanvasTexture(d); r.colorSpace = THREE.SRGBColorSpace; r.wrapS = r.wrapT = THREE.RepeatWrapping; r.anisotropy = 4; this.m.fins = std({ map: r, roughness: 0.45, metalness: 0.5 }, 0.8); }
  }

  async setSpec(spec) {
    this.spec = spec; const [B, C] = await Promise.all([loadBody(spec.id, this.lite), loadBody('crew', this.lite)]);
    while (this.group.children.length) this.group.remove(this.group.children[0]); this.lamps = []; this.spots = [];
    const { color, mask } = paintLivery(spec);
    const tex = (c, srgb) => { const t = new THREE.CanvasTexture(c); t.colorSpace = srgb ? THREE.SRGBColorSpace : THREE.NoColorSpace; t.anisotropy = this.aniso; t.generateMipmaps = true; t.minFilter = THREE.LinearMipmapLinearFilter; t.wrapS = t.wrapT = THREE.ClampToEdgeWrapping; return t; };
    this.S.tPaint.value?.dispose(); this.S.tMask.value?.dispose();
    this.S.tPaint.value = tex(color, true); this.S.tMask.value = tex(mask, false); const w = spec.id === 'wrc';
    if (w) { this.paint.roughness = 0.35; }
    // Model space (ground, mid-wheelbase) to physics space (centre of gravity).
    this.off = new THREE.Vector3(0, -spec.cgHeight, w ? -0.05 : -0.0735); this.body = new THREE.Group(); this.body.position.copy(this.off); this.group.add(this.body);
    // Opaque parts that bend and come off (panels), and what you see through (panes). Left-hand parts are mirrored for the right.
    this.panels = {}; this.panes = {}; const PAIR = new Set(['door', 'rdoor', 'fend', 'glassD', 'glassR', 'glassQ', 'bumperF', 'cover', 'mirror']), late = []; this.mirG = {};
    for (const p of B.h.parts) for (const side of PAIR.has(p.name) ? ['L', 'R'] : ['']) {
      const g = CarModel.part(B, p, side === 'R'), name = p.name + side; if (p.name === 'mirror') { this.mirG[side] = g; continue; } if (/^(glass|cover)/.test(name)) { late.push([p.name, side, g]); continue; }
      const m = new THREE.Mesh(g, p.name.startsWith('bumper') && !w ? this.m.black : this.paint); m.castShadow = m.receiveShadow = true; m.name = name; this.body.add(m); this.panels[name] = m;
    }
    const F = w ? { slope: 2.37, wip: [0.40, -0.17, 0.985, -0.50] } : { slope: 1.76, wip: [0.27, -0.27, 0.955, 0.43] }; this.S.uWip.value.set(F.wip[0], F.wip[1], F.wip[2], F.wip[3]);
    for (const [n, side, g] of late) { const kind = n === 'glassF' ? 0 : n === 'cover' ? 2 : 1, mat = paneMaterial(this.S, ATL, { kind, tint: [0.14, 0.24, 0.05][kind], slope: n === 'glassF' ? F.slope : n === 'glassB' ? (w ? 1.28 : 1.69) : 1.2 }), m = new THREE.Mesh(g, mat); m.renderOrder = 5; m.receiveShadow = true; m.name = n + side; const on = n === 'glassD' ? 'door' : n === 'glassR' ? 'rdoor' : n === 'cover' ? 'nose' : ''; (on ? this.panels[on === 'nose' ? on : on + side] : this.body).add(m); this.panes[n + side] = { m, u: mat.userData.u, kind, on: on ? (on === 'nose' ? on : on + side) : '' }; }
    (w ? this._dressWrc : this._dressMk2).call(this); this._wipers(F, w);
    const P = {}; for (const p of C.h.parts) P[p.name] = CarModel.part(C, p, false); P.gloveR = CarModel.part(C, C.h.parts.find((p) => p.name === 'glove'), true); this.cabin = new Cabin(this, P, this.lite);
    this._wheels(); this._flaps(); const keep = new Set([...this.lamps, ...this.spots, this.mirL, this.mirR, this.pod, this.nightPod]); this.trim = []; for (const k of ['nose', 'bonnet', 'boot', 'bumperR']) for (const o of this.panels[k]?.children || []) if (!keep.has(o) && !Object.values(this.panes).some((q) => q.m === o)) this.trim.push(o); for (const o of this.bay || []) this.trim.push(o);
    this.S.uBrake.value = 0;
  }
  /** Unpack one part; the other side is its mirror image. */
  static part({ h, b, o }, p, flip) {
    const g = new THREE.BufferGeometry(), n = p.verts, q = new Int16Array(b, o + p.pos[0], p.pos[1]), nn = new Int8Array(b, o + p.nor[0], p.nor[1]), at = new Uint8Array(b, o + p.att[0], p.att[1]), k = flip ? -1 : 1, pos = new Float32Array(n * 3), nf = new Float32Array(n * 3), part = new Float32Array(n * 4);
    for (let i = 0; i < n * 3; i++) { const s = i % 3 ? 1 : k; pos[i] = q[i] * h.scale * s; nf[i] = (nn[i] / 127) * s; } for (let i = 0; i < n; i++) { part[i * 4] = at[i * 2] / 255; part[i * 4 + 1] = at[i * 2 + 1] / 255; }
    let I = p.wide ? new Uint32Array(b, o + p.idx[0], p.idx[1]) : new Uint16Array(b, o + p.idx[0], p.idx[1]); if (flip) { I = I.slice(); for (let i = 0; i < I.length; i += 3) { const t = I[i]; I[i] = I[i + 1]; I[i + 1] = t; } }
    g.setAttribute('position', new THREE.BufferAttribute(pos, 3)); g.setAttribute('normal', new THREE.BufferAttribute(nf, 3)); g.setAttribute('aRest', new THREE.BufferAttribute(pos.slice(), 3)); g.setAttribute('aRestN', new THREE.BufferAttribute(nf, 3)); g.setAttribute('aPart', new THREE.BufferAttribute(part, 4)); g.setIndex(new THREE.BufferAttribute(I, 1)); g.computeBoundingSphere(); g.boundingSphere.radius += 0.4; return g;
  }

  // ---- small parts --------------------------------------------------------------------------
  _add(geo, mat, parent = this.body, name) { const m = new THREE.Mesh(geo, mat); m.castShadow = m.receiveShadow = true; if (name) m.name = name; parent.add(m); return m; }
  static tube(pts, r, closed = false) { return new THREE.TubeGeometry(new THREE.CatmullRomCurve3(pts.map((p) => new THREE.Vector3(...p)), closed, 'catmullrom', 0.08), pts.length * 7, r, 8, closed); }
  static bx(w, h, d, x, y, z, r = 0.01) {
    // Box with bevelled edges, so highlights catch.
    const s = new THREE.Shape(), a = w / 2 - r, c = h / 2 - r; s.moveTo(-a, -c); s.lineTo(a, -c); s.lineTo(a, c); s.lineTo(-a, c); s.closePath();
    const g = new THREE.ExtrudeGeometry(s, { depth: Math.max(1e-3, d - 2 * r), bevelEnabled: true, bevelSize: r, bevelThickness: r, bevelSegments: 2, curveSegments: 1 }); g.translate(x, y, z - d / 2 + r); return g;
  }
  static lathe(pts, seg = 28) { return new THREE.LatheGeometry(pts.map((p) => new THREE.Vector2(...p)), seg); }

  /** A lamp: shell, chrome rim, and a glass with the bulb and bowl behind it. Local +z is where it shines. */
  _lamp(x, y, z, r, { yaw = 0, tilt = 0, parent = this.body, deep = 0.09, shell = this.m.black, fluted = 1, list = this.lamps } = {}) {
    const L = (pts) => CarModel.lathe(pts, this.lite ? 18 : 32).rotateX(Math.PI / 2), g = new THREE.Group(); g.position.set(x, y, z); g.rotation.set(tilt, yaw, 0); parent.add(g);
    if (deep) this._add(L([[0.002, -deep], [r * 0.5, -deep * 0.93], [r * 0.85, -deep * 0.55], [r * 1.03, -0.006], [r * 1.04, 0.004]]), shell, g);
    this._add(L([[r * 1.045, -0.010], [r * 1.085, -0.004], [r * 1.085, 0.006], [r * 1.04, 0.011], [r * 0.985, 0.005], [r * 0.975, -0.004]]), this.m.chrome, g);
    const mat = lampMaterial(this.S, { fluted }), lens = this._add(new THREE.CircleGeometry(r, this.lite ? 18 : 32), mat, g); lens.castShadow = false; g.userData.u = mat.userData.u; g.userData.r = r; list.push(g); return g;
  }
  /** Two arms and blades; update() swings them. */
  _wipers({ slope, wip }, w) {
    const { bx } = CarModel, len = Math.abs(wip[3]), n = w ? new THREE.Vector3(0, 0.9066, 0.422) : new THREE.Vector3(0, 0.823, 0.568), up = w ? new THREE.Vector3(0, 0.422, -0.9066) : new THREE.Vector3(0, 0.568, -0.823), at = w ? [0.955, 0.98] : [0.93, 0.74]; void slope;
    this.wipers = [0, 1].map((i) => { const g = new THREE.Group(), t = (wip[2] - at[0]) / up.y, d = Math.sign(wip[3]); g.position.set(wip[i], wip[2], at[1] + up.z * t).addScaledVector(n, 0.012 - (w ? 0.02 : 0.004)); g.quaternion.setFromRotationMatrix(new THREE.Matrix4().makeBasis(new THREE.Vector3(1, 0, 0), up, n.clone())); this.body.add(g); const a = new THREE.Group(); g.add(a); this._add(mergeGeometries([bx(len * 0.72, 0.012, 0.006, d * len * 0.36, 0, 0.016, 0.002), new THREE.CylinderGeometry(0.013, 0.016, 0.026, 10).rotateX(Math.PI / 2).translate(0, 0, 0.008), bx(len * 0.78, 0.007, 0.012, d * (len * 0.99 - len * 0.39), 0.0, 0.006, 0.002)]), this.m.black, a).castShadow = false; a.rotation.y = d * (w ? 0.05 : 0.07); return { a, d }; }); this.wipe = { t: 0, on: false };
  }

  _dressMk2() {
    this.nightPod = null;
    const { bx, tube, lathe } = CarModel, M = this.m;
    for (const s of [1, -1]) { this._lamp(s * 0.565, 0.598, 1.953, 0.081, { yaw: s * 0.05 }); this._lamp(s * 0.385, 0.598, 1.985, 0.070); }
    const bars = []; for (let y = 0.528; y < 0.665; y += 0.0215) bars.push(bx(0.56, 0.007, 0.022, 0, y, 1.998, 0.002)); for (const x of [-0.145, 0, 0.145]) bars.push(bx(0.006, 0.145, 0.014, x, 0.59, 1.992, 0.002)); this._add(mergeGeometries(bars), M.black, this.panels.nose).castShadow = false; this._add(new THREE.PlaneGeometry(0.66, 0.08, 1, 1).translate(0, 0.314, 1.985), M.fins, this.panels.nose).castShadow = false;
    // Four big spotlights on a bar: the face of every seventies forest rally.
    const pod = this.pod = new THREE.Group(); this.body.add(pod);
    this._add(tube([[-0.62, 0.50, 2.06], [-0.3, 0.50, 2.09], [0.3, 0.50, 2.09], [0.62, 0.50, 2.06]], 0.014), M.black, pod);
    for (const x of [-0.49, -0.175, 0.175, 0.49]) { const g = this._lamp(x, 0.63, 2.10 - Math.abs(x) * 0.05, 0.096, { parent: pod, deep: 0.10, list: this.spots }); this._add(mergeGeometries([bx(0.022, 0.05, 0.022, 0, -0.112, -0.03, 0.004), bx(0.20, 0.008, 0.02, 0, 0, -0.05, 0.002)]), M.black, g); }
    // Trim
    const trim = [];
    for (const s of [1, -1]) trim.push(bx(0.02, 0.022, 0.15, s * 0.795, 0.862, -0.43, 0.005), bx(0.012, 0.012, 0.98, s * 0.566, 1.340, -0.47, 0.004));
    this._add(mergeGeometries(trim.filter((_, i) => i % 2)), M.black); for (const s of [1, -1]) this._add(trim[s > 0 ? 0 : 2], M.black, this.panels[s > 0 ? 'doorL' : 'doorR']);
    for (const s of [1, -1]) { const g = new THREE.Group(); g.position.set(s * 0.785, 0.998, 0.42); this.panels[s > 0 ? 'doorL' : 'doorR'].add(g); this._add(this.mirG[s > 0 ? 'L' : 'R'], M.chrome, g); this._add(aim(new THREE.CircleGeometry(1, 24).scale(0.053, 0.041, 1).rotateY(Math.PI).translate(s * 0.055, 0.028, -0.031), s), M.glassy, g); this[s > 0 ? 'mirL' : 'mirR'] = g; }
    this._add(tube([[0.34, 0.33, -1.5], [0.36, 0.335, -1.9], [0.36, 0.33, -2.09]], 0.031), M.steel); this.exhaust = new THREE.Vector3(0.36, 0.33, -2.12);
    this._aerial(0.18, 1.40, -0.80, 0.85, -0.45);
    const pins = []; for (const s of [1, -1]) { pins.push(new THREE.CylinderGeometry(0.02, 0.02, 0.01, 12).translate(s * 0.44, 0.848, 1.66)); } this._add(mergeGeometries(pins), M.chrome, this.panels.bonnet);
    this._add(bx(0.04, 0.05, 0.03, 0.42, 0.33, 1.98, 0.008), M.red); this._add(new THREE.TorusGeometry(0.028, 0.008, 8, 18).translate(-0.42, 0.40, -2.06), M.red);
    this._engineBay(1.25, 0.80);
  }

  _dressWrc() {
    const { bx, tube } = CarModel, M = this.m;
    for (const s of [1, -1]) { const N = this.panels.nose, clear = { fluted: 0, parent: this.body, deep: 0.05, shell: M.carbon }; this._lamp(s * 0.605, 0.640, 1.905, 0.052, { ...clear, yaw: s * 0.10 }); this._lamp(s * 0.505, 0.612, 1.965, 0.040, { ...clear, yaw: s * 0.05 }); this._lamp(s * 0.62, 0.302, 1.955, 0.056, { yaw: s * 0.10 }); this._add(new THREE.SphereGeometry(0.019, 12, 8), M.amber, N).position.set(s * 0.688, 0.655, 1.865); }
    { const N = this.panels.nose, pl = (ww, hh, y, z, rep) => { const g = new THREE.PlaneGeometry(ww, hh); const u = g.attributes.uv; for (let i = 0; i < 4; i++) u.setXY(i, u.getX(i) * ww * rep, (u.getY(i) * hh * rep * 64) / 110); return g.translate(0, y, z); }; this._add(mergeGeometries([pl(0.79, 0.20, 0.315, 2.045, 38), pl(0.71, 0.066, 0.60, 2.045, 38)]), M.grille, N).castShadow = false; this._add(pl(0.78, 0.20, 0.315, 1.945, 14), M.fins, N).castShadow = false; }
    // For night stages the service crew bolts four big lamps to the bumper.
    const pod = this.pod = new THREE.Group(), night = this.nightPod = new THREE.Group(); this.body.add(pod); pod.add(night); night.visible = false; this._add(tube([[-0.44, 0.50, 2.0], [-0.2, 0.50, 2.05], [0.2, 0.50, 2.05], [0.44, 0.50, 2.0]], 0.014), M.black, night);
    for (const x of [-0.36, -0.125, 0.125, 0.36]) this._lamp(x, 0.60, 2.075 - x * x * 0.5, 0.094, { parent: night, deep: 0.095, list: this.spots });
    const trim = []; for (const s of [1, -1]) trim.push(bx(0.02, 0.025, 0.14, s * 0.845, 0.90, -0.33, 0.006), bx(0.02, 0.025, 0.12, s * 0.845, 0.94, -1.06, 0.006));
    for (const s of [1, -1]) { const D = this.panels[s > 0 ? 'doorL' : 'doorR']; this._add(trim[s > 0 ? 0 : 2], M.black, D); this._add(trim[s > 0 ? 1 : 3], M.black, this.panels[s > 0 ? 'rdoorL' : 'rdoorR']); const g = new THREE.Group(); g.position.set(s * 0.800, 1.035, 0.60); D.add(g); this._add(this.mirG[s > 0 ? 'L' : 'R'], this.m.carbon, g); this._add(aim(new THREE.CircleGeometry(1, 24).scale(0.084, 0.047, 1).rotateY(Math.PI + s * 0.167).translate(s * 0.075, 0.024, -0.0315), s), M.glassy, g); this[s > 0 ? 'mirL' : 'mirR'] = g; }
    for (const s of [1, -1]) { const v = []; for (let i = 0; i < 4; i++) v.push(bx(0.215, 0.005, 0.040, 0, 0, 0, 0.001).rotateX(-0.55).translate(s * 0.24, 0.862 - i * 0.0085, 1.345 + i * 0.05)); this._add(mergeGeometries(v), M.black, this.panels.bonnet); }
    this._add(tube([[-0.42, 0.30, -1.5], [-0.44, 0.31, -1.85], [-0.44, 0.31, -2.0]], 0.045), M.steel); this.exhaust = new THREE.Vector3(-0.44, 0.31, -2.02);
    this._aerial(0.20, 1.41, -1.08, 0.7, -0.5);
    this._add(new THREE.TorusGeometry(0.028, 0.008, 8, 18).translate(-0.5, 0.36, -2.0), M.red);
    this._engineBay(1.35, 0.82);
  }

  /** A whip aerial: three lengths, each bending a little more than the one below it. */
  _aerial(x, y, z, len, lean) { this.whip = { j: [], x: 0, z: 0, vx: 0, vz: 0 }; let p = this.body; const L = len / 3; for (let i = 0; i < 3; i++) { const g = new THREE.Group(); if (i) g.position.y = L; else { g.position.set(x, y, z); g.userData.lean = lean; } p.add(g); this._add(new THREE.CylinderGeometry(0.0036 - i * 0.0008, 0.0044 - i * 0.0008, L, 5).translate(0, L / 2, 0), this.m.black, g).castShadow = i === 0; this.whip.j.push(g); p = g; } this._add(new THREE.CylinderGeometry(0.011, 0.016, 0.03, 10), this.m.black, this.whip.j[0]); this.whip.j[0].rotation.x = lean; }

  _engineBay(z, top) {
    const { bx, tube } = CarModel, M = this.m, g = [];
    g.push(bx(0.30, 0.28, 0.52, 0, top - 0.24, z, 0.02), bx(0.16, 0.05, 0.5, 0, top - 0.09, z, 0.015)); this._add(mergeGeometries(g), M.engine);
    this._add(bx(0.13, 0.035, 0.46, 0, top - 0.055, z, 0.012), M.red);
    const t = []; for (let i = 0; i < 4; i++) t.push(new THREE.CylinderGeometry(0.036, 0.022, 0.09, 14, 1, true).rotateZ(-Math.PI / 2 + 0.35).translate(0.24, top - 0.10, z - 0.18 + i * 0.12)); this._add(mergeGeometries(t), M.brass);
    const p = []; for (let i = 0; i < 4; i++) p.push(tube([[-0.14, top - 0.14, z - 0.18 + i * 0.12], [-0.28, top - 0.18, z - 0.14 + i * 0.09], [-0.30, top - 0.36, z - 0.12]], 0.02)); this._add(mergeGeometries(p), M.steel);
    this.bay = [this._add(new THREE.PlaneGeometry(0.62, 0.34).translate(0, top - 0.25, z + 0.485), M.fins), this._add(mergeGeometries([bx(0.66, 0.38, 0.05, 0, top - 0.25, z + 0.455, 0.01), bx(0.07, 0.10, 0.42, 0.40, 0.42, 1.76, 0.01), bx(0.07, 0.10, 0.42, -0.40, 0.42, 1.76, 0.01), bx(0.95, 0.09, 0.05, 0, 0.42, 1.93, 0.01), bx(0.95, 0.04, 0.05, 0, top - 0.05, z + 0.49, 0.008)]), M.dark)];
  }

  _wheels() {
    const { lathe, bx } = CarModel, sp = this.spec, R = sp.wheelR, w = sp.id === 'wrc', W = w ? 0.215 : 0.195, rim = w ? 0.205 : 0.178;
    const h = W / 2; this.wheels = [];
    const rimCol = carMark(dirty(new THREE.MeshStandardMaterial({ color: w ? 0xe9e8e3 : 0xc9993f, roughness: 0.38, metalness: w ? 0.05 : 0.55, side: THREE.DoubleSide }), this.S, 0.75));
    // Tyre carcass (axis along Y in lathe space, turned to X later)
    const tyre = lathe([[rim, -h + 0.012], [rim + 0.02, -h - 0.002], [R - 0.05, -h - 0.006], [R - 0.022, -h + 0.006], [R - 0.012, -h + 0.024], [R - 0.012, h - 0.024], [R - 0.022, h - 0.006], [R - 0.05, h + 0.006], [rim + 0.02, h + 0.002], [rim, h - 0.012]], 48);
    const blocks = []; const n = 30;
    for (let i = 0; i < n; i++) for (const [y, bw, off, sk] of [[-h + 0.026, 0.044, 0, 0.18], [0, 0.05, 0.5, 0], [h - 0.026, 0.044, 0, -0.18]]) { const a = ((i + off) / n) * Math.PI * 2, g = bx(((R * 6.283) / n) * 0.62, bw, 0.02, 0, 0, 0, 0.003); g.rotateZ(sk); g.translate(0, 0, R - 0.008); g.rotateY(a); g.translate(0, y, 0); blocks.push(g); }
    const tyreG = mergeGeometries([tyre, ...blocks]); tyreG.rotateZ(-Math.PI / 2);
    // Rim: barrel, dish and spokes. +X is the outside face.
    const barrel = lathe([[rim, -h + 0.012], [rim - 0.012, -h + 0.02], [rim - 0.03, -h * 0.4], [rim - 0.03, h * 0.45], [rim - 0.010, h - 0.018], [rim + 0.006, h - 0.004], [rim + 0.002, h + 0.004], [rim - 0.014, h - 0.006]], 40);
    const face = []; const N = w ? 10 : 8;
    for (let i = 0; i < N; i++) { const L = rim - 0.055, s = new THREE.Shape(), a = w ? 0.017 : 0.028, b = w ? 0.013 : 0.019; s.moveTo(-a, 0); s.lineTo(a, 0); s.lineTo(b, L); s.lineTo(-b, L); s.closePath(); const g = new THREE.ExtrudeGeometry(s, { depth: 0.018, bevelEnabled: true, bevelSize: 0.005, bevelThickness: 0.006, bevelSegments: 1, curveSegments: 1 }); g.rotateX(w ? 0.10 : 0.06); g.translate(0, 0.05, 0); g.rotateX(-Math.PI / 2); g.rotateY((i / N) * Math.PI * 2); g.translate(0, h * (w ? 0.30 : 0.30), 0); face.push(g); }
    face.push(new THREE.CylinderGeometry(0.062, 0.068, 0.04, 20).translate(0, h * 0.36, 0)); if (!w) for (let i = 0; i < 4; i++) face.push(new THREE.CylinderGeometry(0.008, 0.008, 0.02, 6).translate(Math.cos(i * 1.571) * 0.042, h * 0.36 + 0.025, Math.sin(i * 1.571) * 0.042));
    const rimG = mergeGeometries([barrel]); rimG.rotateZ(-Math.PI / 2); const faceG = mergeGeometries(face.map((g) => (g.index ? g.toNonIndexed() : g))); faceG.rotateZ(-Math.PI / 2);
    const cap = new THREE.CylinderGeometry(0.03, 0.034, 0.03, 16).translate(0, h * 0.36 + 0.03, 0).rotateZ(-Math.PI / 2);
    const back = new THREE.CylinderGeometry(rim - 0.03, rim - 0.03, 0.008, 28).translate(0, -h * 0.5, 0).rotateZ(-Math.PI / 2);
    const disc = mergeGeometries([new THREE.CylinderGeometry(rim - 0.055, rim - 0.055, 0.02, 30).translate(0, -h * 0.05, 0).rotateZ(-Math.PI / 2)]);
    // Blurred spokes for speed
    const c = document.createElement('canvas'); c.width = c.height = 128; const g2 = c.getContext('2d'); const col = w ? '233,232,227' : '196,150,66'; const gr = g2.createRadialGradient(64, 64, 0, 64, 64, 64); gr.addColorStop(0, `rgba(${col},1)`); gr.addColorStop(0.36, `rgba(${col},.95)`); gr.addColorStop(0.5, `rgba(${col},.55)`); gr.addColorStop(0.96, `rgba(${col},.32)`); gr.addColorStop(1, `rgba(${col},.8)`); g2.fillStyle = gr; g2.fillRect(0, 0, 128, 128);
    const bt = new THREE.CanvasTexture(c); bt.colorSpace = THREE.SRGBColorSpace; const blurM = new THREE.MeshStandardMaterial({ map: bt, transparent: true, roughness: 0.5, metalness: 0.2, depthWrite: false, blending: THREE.CustomBlending, blendSrcAlpha: THREE.ZeroFactor, blendDstAlpha: THREE.OneFactor });
    const blurG = new THREE.CircleGeometry(rim - 0.028, 32).rotateY(Math.PI / 2).translate(h * 0.42, 0, 0);
    // The maker's name round the sidewall, in worn white paint. The lighter levels do without.
    let nameG = null, nameM = null; if (!this.lite) {
      const q = document.createElement('canvas'); q.width = q.height = 512; const g = q.getContext('2d'), r0 = rim + 0.024, r1 = R - 0.053, k = 256 / r1, size = (r1 - r0) * k * 0.86; g.fillStyle = '#e9e6dc'; g.font = `italic 700 ${size}px "Barlow Condensed","Arial Narrow",sans-serif`; g.textAlign = 'center'; g.textBaseline = 'middle';
      const say = (txt, at) => { const w = [...txt].map((c) => g.measureText(c).width + size * 0.10), rr = ((r0 + r1) / 2) * k, all = w.reduce((a, b) => a + b, 0); let a = at - all / rr / 2; [...txt].forEach((c, i) => { a += w[i] / rr / 2; g.save(); g.translate(256 + Math.sin(a) * rr, 256 - Math.cos(a) * rr); g.rotate(a); g.fillText(c, 0, 0); g.restore(); a += w[i] / rr / 2; }); }; say('NORTHLINE', 0); say(w ? 'GRAVEL 65' : 'FOREST M+S', Math.PI);
      const tx = new THREE.CanvasTexture(q); tx.colorSpace = THREE.SRGBColorSpace; tx.anisotropy = 8; nameG = new THREE.RingGeometry(r0, r1, 48, 1).rotateY(Math.PI / 2).translate(h + 0.0072, 0, 0); { const u = nameG.attributes.uv; for (let i = 0; i < u.count; i++) u.setX(i, u.getX(i)); }
      nameM = carMark(dirty(new THREE.MeshStandardMaterial({ map: tx, alphaTest: 0.4, roughness: 0.8, polygonOffset: true, polygonOffsetFactor: -2, polygonOffsetUnits: -2 }), this.S, 1.1));
    }
    for (let i = 0; i < 4; i++) {
      const hub = new THREE.Group(), spin = new THREE.Group(); hub.add(spin); this.group.add(hub); const left = i % 2 === 0;
      const dir = new THREE.Group(); if (!left) dir.rotation.y = Math.PI; spin.add(dir);
      this._add(tyreG, this.m.rubber, dir); if (nameG) this._add(nameG, nameM, dir).castShadow = false; this._add(rimG, rimCol, dir); const f = this._add(faceG, rimCol, dir); this._add(cap, this.m.black, dir); this._add(back, this.m.dark, dir);
      const still = new THREE.Group(); if (!left) still.rotation.y = Math.PI; hub.add(still); this._add(disc, i < 2 ? this.m.disc : this.m.discR, still); this._add(bx(0.05, 0.1, 0.075, -0.0, 0.02, -(rim - 0.085), 0.01), this.m.red, still);
      const bl = new THREE.Mesh(blurG, blurM.clone()); bl.renderOrder = 6; bl.visible = false; still.add(bl);
      this.wheels.push({ hub, spin, face: f, blur: bl, still });
    }
  }

  _flaps() {
    this.flaps = []; const sp = this.spec;
    for (const [i, ax] of [[0, sp.front], [1, sp.front], [2, sp.rear], [3, sp.rear]]) {
      const s = i % 2 ? -1 : 1, g = new THREE.PlaneGeometry(0.25, 0.30, 3, 5); g.translate(0, -0.15, 0);
      const p = new THREE.Group(); p.position.set((s * ax.track) / 2 + s * 0.005, 0.40 - sp.cgHeight, ax.z - sp.wheelR - 0.095); this.group.add(p); this._add(g, this.m.flap, p); this.flaps.push({ p, a: 0, v: 0 });
    }
  }

  // ---- per frame ------------------------------------------------------------------------------
  update(car, pose, dt) {
    this.group.position.copy(pose.pos); this.group.quaternion.copy(pose.q);
    const sp = this.spec, ax = (this._acc || (this._acc = { x: 0, z: 0, vx: 0, vz: 0, y: 0 }));
    for (let i = 0; i < 4; i++) {
      const w = car.wheels[i], v = this.wheels[i];
      v.y = v.y === undefined ? w.y - w.L : lerp(v.y, w.y - w.L, damp(45, dt));
      const ho = v.off || 0;
      v.hub.position.set(w.x, v.y, w.z); v.hub.rotation.set(0, (w.front ? car.steerNow : 0) + (v.toe || 0), 0); v.still.children[2] && 0;
      const camber = clamp((w.x > 0 ? -1 : 1) * (0.02 + (w.c - w.ax.static) * 0.18), -0.09, 0.09) + ho; v.hub.rotation.z = camber;
      v.spin.rotation.x = w.rot % (Math.PI * 2);
      const fast = smoothstep(26, 46, Math.abs(w.w)); v.blur.visible = fast > 0.02; v.blur.material.opacity = fast; v.face.visible = fast < 0.98;
      const f = this.flaps[i], tgt = clamp(car.vF * 0.022 + (w.contact ? 0 : -0.1), -0.25, 0.75) + (w.contact ? Math.sin(w.rot * 2.3) * 0.05 * sat(car.speed / 12) : 0);
      f.v += ((tgt - f.a) * 160 - f.v * 9) * Math.min(dt, 0.02); f.a += f.v * Math.min(dt, 0.02); f.p.rotation.x = f.a;
    }
    // Crew lean with the car.
    const lx = car.w.y * car.vF, lz = (car.vF - (this._lv ?? car.vF)) / Math.max(dt, 1e-3); this._lv = car.vF;
    ax.x += (clamp(lx * 0.012, -0.14, 0.14) - ax.x) * damp(7, dt); ax.z += (clamp(-lz * 0.012, -0.14, 0.14) - ax.z) * damp(5, dt);
    this.cabin.update(car, dt, ax, this.night || 0);
    // Brake discs run hot: a dull red after one big stop, orange after three. Water cools them.
    { const H = this.heat || (this.heat = [0, 0]), b = car.input.brake, h = car.input.hand, v = sat(car.speed / 32), cool = 0.16 + 0.5 * sat(car.speed / 30) + 2.2 * this.S.uBeads.value * 0.3; H[0] += (b * v * v * 1.15 * (1.1 - H[0]) - H[0] * cool * 0.55) * dt; H[1] += ((b * 0.6 + h * 0.8) * v * v * 1.0 * (1.1 - H[1]) - H[1] * cool * 0.55) * dt; [this.m.disc, this.m.discR].forEach((m, i) => { const q = sat((H[i] - 0.22) / 0.6); m.emissiveIntensity = q * q * 1.15; m.emissive.setRGB(1, 0.022 + 0.075 * q * q, 0.004); }); }
    if (this.whip) { const W = this.whip, n = Math.min(4, Math.ceil(dt / 0.006)), q = Math.min(dt, 0.05) / n, gx = clamp(car.w.y * car.vF, -20, 20) * 0.9 + car.w.z * 26, gz = clamp(-lz, -20, 20) * 0.9 - car.w.x * 26 + car.speed * 0.10; for (let i = 0; i < n; i++) { W.vx += (gx - W.x * 210 - W.vx * 3.2) * q; W.vz += (-gz - W.z * 210 - W.vz * 3.2) * q; W.x += W.vx * q; W.z += W.vz * q; } W.x = clamp(W.x, -0.35, 0.35); W.z = clamp(W.z, -0.35, 0.35); W.j.forEach((g, i) => { g.rotation.set((i ? 0 : g.userData.lean) + W.z * (0.4 + i * 0.5), 0, W.x * (0.4 + i * 0.5)); }); }
    this._sweep(dt);
    const S = this.S; S.uBrake.value += ((car.input.brake > 0.05 || car.input.hand > 0.3 ? 1 : 0) - S.uBrake.value) * damp(22, dt);
  }
  /** The car's own wipers: they start when the windscreen gets wet and finish the stroke they are on. */
  _sweep(dt) {
    const W = this.wipe, wet = this.S.uBeads.value > 0.12 && !this.noWipers && !this.wipersOff; if (wet && !W.t) W.t = 1e-3; if (W.t) { W.t += dt / 0.95; if (W.t >= 1) W.t = wet ? W.t % 1 : 0; } const k = 0.5 - 0.5 * Math.cos(W.t * Math.PI * 2), a = k * 1.82; this.S.uWipeA.value = W.t ? 0.05 + a : 0; for (const w of this.wipers) w.a.rotation.z = w.d * a;
  }
}
