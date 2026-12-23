// The ground: sixteen scanned surfaces blended by slope, forest cover and distance from the road,
// with ruts, wet mud, standing water and live tyre tracks on the road itself.
import * as THREE from 'three';
import { U, LAMPS, MEADOW, NOISE, PLACE, placeU, patch, rep } from '../render/shared.js';

const S = 1024, LAYERS = 16;

async function pixels(url) {
  const r = await fetch(url);
  const bmp = await createImageBitmap(await r.blob(), { colorSpaceConversion: 'none', premultiplyAlpha: 'none' });
  const c = new OffscreenCanvas(S, S), g = c.getContext('2d', { willReadFrequently: true });
  g.drawImage(bmp, 0, 0);
  return g.getImageData(0, 0, S, S).data;
}

export async function loadGround(aniso, onStep) {
  const col = new Uint8Array(S * S * 4 * LAYERS), nrm = new Uint8Array(S * S * 4 * LAYERS);
  await Promise.all(Array.from({ length: LAYERS }, async (_, i) => {
    const [c, n] = await Promise.all([pixels(`assets/ground/${i}_c.jpg`), pixels(`assets/ground/${i}_n.jpg`)]);
    col.set(c, i * S * S * 4); nrm.set(n, i * S * S * 4);
    onStep && onStep();
  }));
  const mk = (data, srgb) => {
    const t = new THREE.DataArrayTexture(data, S, S, LAYERS);
    t.format = THREE.RGBAFormat; t.type = THREE.UnsignedByteType;
    t.colorSpace = srgb ? THREE.SRGBColorSpace : THREE.NoColorSpace;
    t.wrapS = t.wrapT = THREE.RepeatWrapping; t.magFilter = THREE.LinearFilter; t.minFilter = THREE.LinearMipmapLinearFilter;
    t.generateMipmaps = true; t.anisotropy = aniso; t.needsUpdate = true; t.onUpdate = () => { t.image.data = null; t.onUpdate = null; };   // the graphics card has it now
    return t;
  };
  return { col: mk(col, true), nrm: mk(nrm, false) };
}

const COMMON = /* glsl */`
uniform sampler2DArray tCol, tNrm;
uniform sampler2D tTracks, tReflect;
uniform float uTime, uTrackSize, uReflectOn, uWet, uRain, uFlood, uFall, uGust;
${PLACE}
vec4 gP; float gSnow;                                        // the place, and the snow that lies here
uniform vec2 uResolution, uOrg;
uniform vec4 uRings[10];
uniform vec3 uSunDir, uCarPos;
uniform mat4 uReflMat;
varying vec3 vW; varying vec3 vWN;
uniform sampler2D tWater; uniform vec4 uWater; uniform float uTrackPx, uRelief; uniform vec2 uPZ;
// What the wheels have done here: r = depth pressed in (minus where soil is heaped), g = wet, b = packed, a = churned.
float gKeep, gBack, gShade;                                   // fade with distance; how far along the view ray the real surface lies; sun reaching it
float dep(vec2 p){ return textureLod(tTracks,p/uTrackSize,0.).r; }
vec2 relief(vec3 N){
  vec2 p = vW.xz, dc = abs(p-uCarPos.xz); gKeep = smoothstep(uTrackSize*.47,uTrackSize*.38,max(dc.x,dc.y)); gBack = 0.; gShade = 1.; if(gKeep <= 0.) return p;
  vec3 V = cameraPosition-vW; float D = length(V); V /= D; float amp = uRelief*gKeep*smoothstep(30.,17.,D); if(amp <= .01) return p;
  float up = max(dot(V,N),.09); vec2 k = V.xz/up; const float T = .13, B = -.30; float n = mix(26.,13.,smoothstep(5.,18.,D)), st = (T-B)/n, y = T, hp = 0., yp = T, h = 0.; bool hit = false;
  for(int i=0;i<27;i++){ h = -dep(p+k*y)*amp; if(h >= y){ hit = true; break; } yp = y; hp = h; y -= st; if(y < B) break; }
  if(!hit) return p; float a = yp-hp, b = h-y; y = mix(yp,y,a/max(a+b,1e-5)); p += k*y; gBack = y/up;
  if(uSunDir.y > .03){ vec2 s = uSunDir.xz/max(uSunDir.y,.10); float o = 0.; for(int i=1;i<7;i++){ float t = float(i)*.026; o = max(o,(-dep(p+s*t)*amp-y-t)/(.012+t*.30)); } gShade = 1.-clamp(o,0.,1.); }
  return p;
}
${NOISE} ${MEADOW}
float duo(vec2 p){ return vnoise(p)*.62+vnoise(p*2.3+7.)*.32; }   // half the price of fbm2, for shapes nobody looks at closely
struct Lay { vec3 c; vec2 n; float h; };
vec2 gDx, gDy;
Lay lay(vec2 p, float scale, float l){
  vec2 uv = p/scale; Lay r;
  r.c = textureGrad(tCol, vec3(uv,l), gDx/scale, gDy/scale).rgb;
  vec4 t = textureGrad(tNrm, vec3(uv,l), gDx/scale, gDy/scale);
  r.n = t.xy*2.-1.; r.h = t.z; return r;
}
// Two offset, rotated copies hide the tiling.
Lay lay2(vec2 p, float scale, float l, float mixv){
  Lay a = lay(p,scale,l);
  vec2 q = mat2(.8,.6,-.6,.8)*p + 13.7; Lay b;
  vec2 uv = q/(scale*1.37); vec2 dx = mat2(.8,.6,-.6,.8)*gDx/(scale*1.37), dy = mat2(.8,.6,-.6,.8)*gDy/(scale*1.37);
  b.c = textureGrad(tCol, vec3(uv,l), dx, dy).rgb; vec4 t = textureGrad(tNrm, vec3(uv,l), dx, dy);
  b.n = (t.xy*2.-1.)*mat2(.8,.6,-.6,.8); b.h = t.z;
  float k = smoothstep(.35,.65, mixv + (b.h-a.h)*.35);
  a.c = mix(a.c,b.c,k); a.n = mix(a.n,b.n,k); a.h = mix(a.h,b.h,k); return a;
}
void blend(inout Lay a, Lay b, float w){
  float k = smoothstep(-.42,.42, (w*2.-1.)*1.42 + (b.h-a.h)*.75);
  a.c = mix(a.c,b.c,k); a.n = mix(a.n,b.n,k); a.h = mix(a.h,b.h,k);
}
float luma(vec3 c){ return dot(c,vec3(.3,.59,.11)); }
vec3 tone(vec3 c, float sat, vec3 tint){ return mix(vec3(luma(c)),c,sat)*tint; }

// Fresh snow, with the odd crystal catching the light close by.
vec3 snowCol(vec2 p, float n){
  float s = hash12(floor(p*150.)), near = smoothstep(16.,6.,distance(vW,cameraPosition)), tw = fract(s*913.7+dot(floor(cameraPosition.xz*4.),vec2(.37,.61)));
  return vec3(.86,.88,.92)*(.90+.14*n) + step(.9972,s)*step(.55,tw)*near*4.5; }
vec2 drifts(vec2 P){ return vec2(vnoise(P*1.3+vec2(.25,0.))-vnoise(P*1.3-vec2(.25,0.)), vnoise(P*1.3+vec2(0.,.25))-vnoise(P*1.3-vec2(0.,.25)))*.42; }

// Verge, forest floor, meadow and rock.
Lay landscape(vec3 W, vec3 N, float edge, float wood){
  vec2 p = W.xz, P = p+uOrg; float n1 = vnoise(P*.11), n2 = fbm2(P*.37), big = fbm2(P*.012);
  if(N.y < .88){ // seen from above a wall is a line: there, patches run along it and up it instead
    float bx = N.x*N.x/(N.x*N.x+N.z*N.z+1e-4); n2 = mix(n2, mix(fbm2(vec2(P.x,W.y*1.4)*.55), fbm2(vec2(P.y,W.y*1.4)*.55), bx), smoothstep(.88,.74,N.y)); }
  Lay g = lay2(p, 2.56, 7., n1);
  g.c = tone(g.c, .85, vec3(1.35,1.45,1.05));
  Lay m = lay2(p+5.1, 3.2, 4., 1.-n1);
  m.c = tone(m.c, .8, vec3(.62,.72,.46));
  blend(g, m, smoothstep(.35,.62,n2));
  g.c *= mix(vec3(1.25,1.1,.7), vec3(.8,1.,.75), smoothstep(.3,.6,big));
  float fl = smoothstep(.3,.8, wood + (n2-.5)*.7), aut = gP.y, des = gP.w;
  if(des < .9){ // straw, lush grass, heather and bare earth, each in its own patches
    vec4 md = meadow(P+(n2-.5)*7.)*(1.-des); g.c = mix(g.c, tone(g.c,.8,vec3(1.70,1.36,.74)), md.x*.8); g.c = mix(g.c, tone(g.c,1.15,vec3(.62,1.0,.46)), md.y*.75*(1.-aut));
    g.c = mix(g.c, vec3(.20,.085,.135)*(.45+1.1*vnoise(P*8.)), md.z*(1.-fl)*(1.-gSnow)*.62*smoothstep(.35,.6,n2+.15));
    float ea = smoothstep(.56,.70,n2*.55+vnoise(P*.075+60.)*.55)*(1.-fl); if(ea > .01){ Lay e = lay2(p, 2.6, 13., n1); e.c = tone(e.c,.55,vec3(.98,.96,.90)); blend(g, e, ea*.9); } }
  if(aut > .01) g.c = mix(g.c, tone(g.c,.75,vec3(1.62,1.08,.52)), aut*(.45+.5*n1));       // grass going over
  if(fl > .001){ Lay f = lay2(p, 3.2, 3., n1); f.c = tone(f.c,.72,vec3(.62,.6,.5));
    float mo = smoothstep(.44,.62,duo(P*.13+17.)+(n2-.5)*.3)*(1.-des)*(1.-.6*aut), ne = smoothstep(.50,.64,duo(P*.06+90.)); f.c = mix(f.c, tone(f.c,.55,vec3(.98,.66,.44)), ne*.8); // needles, and cushions of moss
    if(mo > .01){ float cu = vnoise(P*3.1)*.6+vnoise(P*7.3)*.4; f.c = mix(f.c, mix(vec3(.040,.062,.012),vec3(.135,.180,.036),cu)*(.7+.6*f.h), mo*.85); f.n = mix(f.n, f.n*.5+(vec2(vnoise(P*3.1+vec2(.2,0.)),vnoise(P*3.1+vec2(0.,.2)))-vnoise(P*3.1))*-1.6, mo); f.h = mix(f.h,.35+.5*cu,mo); }
    blend(g, f, fl); }
  if(aut > .01){ // fallen leaves, deepest under the trees and where the wind drops them
    float lv = aut*smoothstep(.22,.72, .30+.55*fl+(n2-.5)*1.25+(big-.5)*.4); Lay f = lay2(p, 1.9, 10., n1); f.c = tone(f.c,1.2,vec3(1.40,1.02,.60)); blend(g, f, lv); }
  if(des > .01){ // red sand combed by the wind, with harder stony ground between
    Lay d = lay2(p, 3.6, 6., n1); d.c = tone(d.c,1.05,vec3(1.62,1.30,1.02))*mix(.88,1.12,big); float hard = smoothstep(.50,.66,fbm2(P*.045)+(n2-.5)*.25);
    float w1 = dot(P,vec2(.94,.34))+.34*vnoise(P*.42)+.07*vnoise(P*1.9), near = smoothstep(26.,7.,distance(vW,cameraPosition)), x = w1*24., rp = sin(x)*.5+.5; float am = (1.-hard)*smoothstep(.25,.6,vnoise(P*.13+3.));
    d.n = d.n*.8 - vec2(.94,.34)*(cos(x)*.42*near + cos(w1*3.1+4.*n1)*.13)*am; d.h = mix(d.h, rp, .45*near*am); d.c *= 1.-.13*(1.-rp)*near*am;
    Lay h = lay2(p, 2.8, 8., n1); h.c = tone(h.c,1.0,vec3(1.38,1.10,.88)); blend(d, h, hard); blend(g, d, smoothstep(.28,.72,des+(n2-.5)*.4)); }
  // Loose stones thrown to the side of the road.
  float ve = 1.-smoothstep(.2, 2.3, edge + (n2-.5)*2.6);
  if(ve > .001){ Lay s = lay2(p, 2.048, 1., n1); s.c = tone(s.c,.65,mix(vec3(1.45,1.34,1.22),vec3(1.75,1.12,.74),des)); blend(g, s, ve*(1.-.55*des)); }
  float rk = smoothstep(.80,.66, N.y + (n2-.5)*.16 - .07*gP.z + .03*des);
  if(rk > .001){
    vec3 b = pow(abs(N), vec3(5.)); b /= b.x+b.y+b.z;
    vec2 sx = gDx, sy = gDy;
    vec3 dX = dFdx(W), dY = dFdy(W);
    gDx = dX.zy; gDy = dY.zy; Lay a = lay(W.zy, 5.12, 5.);
    gDx = dX.xy; gDy = dY.xy; Lay c = lay(W.xy, 5.12, 5.);
    gDx = sx; gDy = sy;
    Lay r = lay(p, 5.12, 5.);
    r.c = a.c*b.x + r.c*b.y + c.c*b.z; r.h = a.h*b.x + r.h*b.y + c.h*b.z; r.n = r.n*b.y;
    r.c = tone(r.c,.45,vec3(.95,.97,1.));
    r.c = mix(r.c, r.c*vec3(.55,.68,.4), smoothstep(.5,.75,n2)*.6*(1.-des)*(1.-gP.z));
    if(des > .01){ // layers of sandstone, level for miles
      gDx = dX.zy; gDy = dY.zy; Lay a2 = lay(W.zy, 7., 9.); gDx = dX.xy; gDy = dY.xy; Lay c2 = lay(W.xy, 7., 9.); gDx = sx; gDy = sy; float bx = b.x/(b.x+b.z+1e-4);
      Lay q; q.c = mix(c2.c,a2.c,bx); q.h = mix(c2.h,a2.h,bx); q.n = vec2(0.); float y = W.y+2.2*n2+1.2*big, ly = vnoise(vec2(y*.42,3.))*.65+vnoise(vec2(y*1.9,9.))*.35;
      q.c = tone(q.c,.92,mix(vec3(1.05,.62,.42),vec3(1.95,1.42,1.02),smoothstep(.30,.72,ly))); q.c *= mix(1.,.72,smoothstep(.62,.70,vnoise(vec2(y*.9,20.)))); r.c = mix(r.c,q.c,des); r.h = mix(r.h,q.h,des); }
    blend(g, r, rk);
  }
  if(gSnow > .01){
    // It lies on what faces up; needles, stones and steep rock poke through.
    float cv = gSnow*smoothstep(.52+.14*gP.z,.80+.05*gP.z, N.y + (n2-.5)*.30 - (g.h-.5)*.16)*(1.-.55*fl*smoothstep(.56,.74,n2));
    g.c = mix(g.c, snowCol(p,vnoise(P*.55)), cv); g.n = mix(g.n, g.n*.18+drifts(P), cv); g.h = mix(g.h,.66,cv);
  }
  return g;
}
// Snakes of loose snow or sand racing over the ground in the wind.
vec3 blown(vec3 c, vec2 p, float near){
  float sn = gSnow*clamp(uFall*.9-.2,0.,1.), sa = gP.w*.45*(1.-uWet)*(1.-gSnow), k = max(sn,sa)*clamp(uGust*.62,0.,1.3)*near; if(k < .01) return c;
  float u = dot(p,vec2(.894,.447)), v = dot(p,vec2(-.447,.894)); v += (vnoise(vec2(u*.11-uTime*.6,v*.22))-.5)*3.4;
  float s = vnoise(vec2(u*.34-uTime*3.1,v*4.2))*.65+vnoise(vec2(u*.9-uTime*7.,v*7.))*.35; s *= .45+1.1*vnoise(vec2(u*.07-uTime*.8,v*.3)+9.);
  return mix(c, mix(vec3(.70,.41,.23),vec3(.86,.90,.97),step(sa,sn)), clamp(smoothstep(.34,.72,s)*k*.55,0.,.7)); }
`;

function common(sh, mat) {
  placeU(sh);
  Object.assign(sh.uniforms, {
    tCol: { value: mat.userData.tex.col }, tNrm: { value: mat.userData.tex.nrm },
    tTracks: U.tTracks, tReflect: U.tReflect, uReflMat: U.uReflMat, uTime: U.uTime, uTrackSize: U.uTrackSize, uReflectOn: U.uReflectOn,
    tWater: U.tWater, uWater: U.uWater, uTrackPx: U.uTrackPx, uRelief: U.uRelief, uPZ: U.uPZ, uWet: U.uWet, uRain: U.uRain, uFlood: U.uFlood, uFall: U.uFall, uGust: U.uGust, uResolution: U.uResolution, uRings: U.uRings, uSunDir: U.uSunDir, uCarPos: U.uCarPos, uOrg: U.uOrg,
  });
  sh.vertexShader = rep(sh.vertexShader, '#include <common>', '#include <common>\nvarying vec3 vW; varying vec3 vWN;\nVERTEX_DECL');
  sh.vertexShader = rep(sh.vertexShader, '#include <fog_vertex>', '#include <fog_vertex>\nvW = (modelMatrix*vec4(transformed,1.)).xyz; vWN = normalize(mat3(modelMatrix)*objectNormal);\nVERTEX_BODY');
  sh.fragmentShader = rep(sh.fragmentShader, '#include <common>', '#include <common>\n' + COMMON + '\nFRAG_DECL');
}

// Turn a tangent-space xy on a mostly flat surface into a view-space normal.
const APPLY_NORMAL = /* glsl */`
  vec3 Nw = normalize(vWN);
  vec3 Tn = normalize(cross(vec3(0,0,1), Nw)); vec3 Bn = cross(Nw, Tn);
  Tn = normalize(vec3(1,0,0) - Nw*Nw.x); Bn = normalize(vec3(0,0,1) - Nw*Nw.z);
  vec3 nW = normalize(Nw + Tn*gn.x + Bn*gn.y);
  normal = normalize((viewMatrix*vec4(nW,0.)).xyz);
`;

// The surface really drawn lies further along the view ray than the mesh: say so to the depth buffer.
const PUSH = (f) => {
  f = rep(f, '#include <lights_fragment_end>', '#include <lights_fragment_end>\n reflectedLight.directDiffuse *= gShade; reflectedLight.directSpecular *= gShade;');
  return rep(f, '#include <dithering_fragment>', '#include <dithering_fragment>\n { float vz = vViewPosition.z*(1.-gBack/max(length(vViewPosition),.01)); gl_FragDepth = gBack == 0. ? gl_FragCoord.z : clamp((-uPZ.x*vz+uPZ.y)/vz*.5+.5,0.,1.); }');
};

export function makeGroundMaterials(tex) {
  // --- open terrain ---
  const terrain = new THREE.MeshStandardMaterial({ color: 0xffffff, roughness: 0.95, metalness: 0 });
  terrain.userData.tex = tex;
  patch(terrain, 'terrain', (sh) => {
    common(sh, terrain);
    sh.vertexShader = sh.vertexShader.replace('VERTEX_DECL', 'attribute vec2 aGround; varying vec2 vGround;').replace('VERTEX_BODY', 'vGround = aGround;');
    let f = sh.fragmentShader.replace('FRAG_DECL', 'varying vec2 vGround; vec2 gn; float gAO;');
    f = rep(f, '#include <map_fragment>', /* glsl */`
      gDx = dFdx(vW.xz); gDy = dFdy(vW.xz);
      float far = smoothstep(120., 700., length(vViewPosition));
      vec3 Pw = vW; Pw.xz = relief(normalize(vWN)); vec4 tr = gKeep > 0. ? textureLod(tTracks,Pw.xz/uTrackSize,0.)*gKeep : vec4(0.);
      gP = placeAt(vW.xz); gSnow = snowAt(gP, fbm2((vW.xz+uOrg)*.09));
      Lay L = landscape(Pw, normalize(vWN), vGround.x, vGround.y);
      vec3 c = L.c;
      if(gKeep > 0.){ // pressed snow goes grey-blue and smooth, and turf tears down to earth
        float d = max(tr.r,0.), pk = smoothstep(.01,.10,d); vec3 earth = vec3(.085,.060,.040)*(.7+.6*vnoise(Pw.xz*9.));
        c = mix(mix(c, mix(mix(c,earth,.75),c*.80,gP.w), max(pk,tr.a*.8)), c*mix(vec3(1.),vec3(.70,.76,.86),pk*tr.b), gSnow); c = mix(c, earth*1.3, gSnow*smoothstep(.20,.30,d+tr.a*.03)); }
      // At a distance the woods read as dark canopy rather than bare floor.
      c = mix(c, mix(mix(vec3(.028,.040,.018),vec3(.105,.058,.016),gP.y),vec3(.17,.20,.225),gSnow)*(.7+.6*fbm2((vW.xz+uOrg)*.05)), smoothstep(.35,.9,vGround.y)*far*.85*smoothstep(.55,.8,vWN.y));
      gn = L.n*mix(1.0,.35,far)*(1.-.6*tr.b); gAO = mix(.55,1.,smoothstep(.05,.55,L.h))*(1.-.45*smoothstep(.02,.22,tr.r)*uRelief);
      if(gKeep > 0.){ vec2 q = Pw.xz/uTrackSize; gn -= -vec2(textureLod(tTracks,q+vec2(uTrackPx,0.),0.).r-textureLod(tTracks,q-vec2(uTrackPx,0.),0.).r, textureLod(tTracks,q+vec2(0.,uTrackPx),0.).r-textureLod(tTracks,q-vec2(0.,uTrackPx),0.).r)/(2.*uTrackPx*uTrackSize)*gKeep; }
      c *= gAO; c = blown(c, vW.xz+uOrg, 1.-far);
      diffuseColor.rgb = c;`);
    f = rep(f, '#include <roughnessmap_fragment>', 'float roughnessFactor = mix(.97,.80,L.h*uWet);');
    f = rep(f, '#include <normal_fragment_maps>', APPLY_NORMAL);
    sh.fragmentShader = PUSH(f);
  });

  // --- road ribbon ---
  const road = new THREE.MeshStandardMaterial({ color: 0xffffff, roughness: 0.9, metalness: 0 });
  road.userData.tex = tex;
  patch(road, 'road', (sh) => {
    common(sh, road);
    sh.vertexShader = sh.vertexShader.replace('VERTEX_DECL', 'attribute vec4 aRoad; attribute vec4 aSurf; attribute vec2 aS; varying vec4 vRoad; varying vec2 vS; varying vec4 vSf;').replace('VERTEX_BODY', 'vRoad = aRoad; vS = aS; vSf = vec4(aSurf.x,aSurf.yzw/255.);');
    Object.assign(sh.uniforms, { uCaveDay: U.uCaveDay, uHeadP: U.uHeadP, uHeadD: U.uHeadD, uHeadC: U.uHeadC, uTailP: U.uTailP, uTailC: U.uTailC });
    let f = sh.fragmentShader.replace('FRAG_DECL', /* glsl */`
      varying vec4 vRoad; varying vec2 vS; varying vec4 vSf; uniform float uCaveDay; ${LAMPS} vec2 gn; float gAO, gRough, gWater, gGloss, gFoam;
      // Rings spreading from where wheels hit the water, plus a breath of wind.
      vec2 ripples(vec2 p){
        vec2 g = vec2(0.);
        for(int i=0;i<10;i++){ vec4 r = uRings[i]; if(r.w<=0.) continue;
          vec2 d = p-r.xy; float l = length(d)+1e-3, R = r.z*2.6, x = l-R;
          float a = r.w*exp(-r.z*1.5)*exp(-x*x*9.)*smoothstep(3.6,.4,l);
          g += d/l*cos(x*22.)*a; }
        vec2 q = p*5.; float t = uTime*1.3;
        g += .012*vec2(vnoise(q+t)-vnoise(q+vec2(.35,0)+t), vnoise(q-t)-vnoise(q+vec2(0,.35)-t));
        if(uRain>.01){ vec2 c=floor(p*3.); for(int k=0;k<2;k++){ vec2 h=hash22(c+float(k)*7.3+floor(uTime*1.7+hash12(c+float(k)))); vec2 d=fract(p*3.)-h; float l=length(d), a=fract(uTime*1.7+hash12(c+float(k)));
          if(hash12(c+float(k)*3.7+floor(uTime*1.7+hash12(c+float(k)))*1.3) < uRain*.8) g += .35*min(uRain+.3,1.3)*d/(l+.02)*sin((l-a*.55)*40.)*exp(-pow((l-a*.55)*9.,2.))*(1.-a); } }
        return g;
      }`);
    f = rep(f, '#include <map_fragment>', /* glsl */`
      gDx = dFdx(vW.xz); gDy = dFdy(vW.xz);
      gP = placeAt(vW.xz); vec2 p = relief(normalize(vWN)), P = p+uOrg, mv = p-vW.xz, sg = vec2(0.); gSnow = snowAt(gP, fbm2(P*.09))*(1.-smoothstep(.02,.30,vSf.z)); float des = gP.w;
      { vec2 gs = vec2(dFdx(vS.x),dFdy(vS.x)), gl = vec2(dFdx(vRoad.x),dFdy(vRoad.x)); float j = gDx.x*gDy.y-gDx.y*gDy.x; j = abs(j) < 1e-12 ? 1e-12 : j; // road space at the displaced point
        sg = vec2(dot(mv,vec2(gl.x*gDy.y-gl.y*gDx.y, gl.y*gDx.x-gl.x*gDy.x)), dot(mv,vec2(gs.x*gDy.y-gs.y*gDx.y, gs.y*gDx.x-gs.x*gDy.x)))/j; }
      float lat = vRoad.x+sg.x, hw = vRoad.y, mud = max(vRoad.z,0.), sand = max(-vRoad.z,0.), a = abs(lat), edge = a-hw, S1 = vS.x+sg.y; float n1 = vnoise(P*.21), n2 = fbm2(P*.55), n3 = vnoise(P*2.3), ns = fbm2(vec2(S1*.09, lat*.9));
      Lay L; float far = smoothstep(60.,260.,length(vViewPosition));
      vec2 sdx = gDx, sdy = gDy;
      // Road space: textures run along the road, so wheel marks do too.
      vec2 r = vec2(lat, S1), r0 = vec2(vRoad.x,vS.x); gDx = dFdx(r0); gDy = dFdy(r0);
      float rutD = (a-.95 + (n1-.5)*.35)/.42; float rut = exp(-rutD*rutD);
      Lay grav = lay2(r, 2.56, 0., n1);
      grav.c = tone(grav.c, .8, vec3(.92,.84,.76));
      if(des > .01){ Lay q = lay2(r, 2.7, 8., n1); q.c = tone(q.c,.72,vec3(1.08,.93,.80)); blend(grav, q, smoothstep(.2,.8,des)); }
      Lay stone = lay2(r+3.3, 2.048, 1., n3);
      stone.c = tone(stone.c,.62,mix(vec3(1.86,1.72,1.62),vec3(1.90,1.26,.86),des));
      float loose = smoothstep(.25,.85, .55*(1.-rut) + .5*smoothstep(1.6,3.4,a) + (n2-.5)*1.1);
      L = grav; blend(L, stone, loose*(1.-mud*.6)*(1.-.45*des));
      // Stretches that are not gravel. hard: how sealed the surface is here; rub: how well it takes tyre rubber.
      float sk = floor(vSf.x+.5), sw = vSf.y, hard = 0., rub = 0., red = 0., snow0 = gSnow;
      if(sw > .004 && sk > .5){
        float rag = edge+(n2-.5)*.9+(n3-.5)*.3, on = smoothstep(.42,.58, sw+(n2-.5)*.5), side = smoothstep(.10,-.26,rag);
        // One shared look-up for all of them: shaders copy every call, and a copy for each surface took seconds to build.
        vec2 sp = r, dx0 = gDx, dy0 = gDy; float sl = 11., ss = 2.9, sm = -9.;
        if(sk > 5.5){ sl = des+(n2-.5)*.4 > .5 ? 8. : 7.; ss = 2.56; sm = n1; } else if(sk > 4.5){ sl = 15.; ss = 2.4; sp = r.yx; gDx = dx0.yx; gDy = dy0.yx; } else if(sk > 3.5){ sl = 14.; ss = 1.7; sm = n1; } else if(sk > 2.5){ sl = 13.; ss = 2.6; sm = n1; } else if(sk > 1.5){ sl = 12.; ss = 2.15; sp.x += .06*(n3-.5); }
        Lay q = lay2(sp, ss, sl, sm); gDx = dx0; gDy = dy0;
        if(sk < 1.5){ // tarmac: patched, polished where wheels run, with what is left of the paint
          vec2 pc = vec2(floor(lat*.42+.5), floor(S1*.085+.37*floor(lat*.42+.5))); float ph = hash12(pc+vec2(3.,floor(vS.x/1024.))), pt = smoothstep(.80,.82,ph); q.c = tone(q.c,.45,mix(vec3(1.28,1.24,1.18),vec3(1.5,1.22,.96),des))*(1.-.42*pt)*(.80+.40*n1)*mix(1.,1.16,rut); q.h = mix(q.h,.5,pt*.7); q.n *= .8;
          float wear = smoothstep(.30,.62,fbm2(P*2.7)+.10*n1), dash = smoothstep(.075,.05,a)*smoothstep(.02,.05,fract(S1/9.))*smoothstep(.42,.39,fract(S1/9.)), line = smoothstep(.06,.035,abs(a-hw+.42)); q.c = mix(q.c, vec3(.60,.585,.53), max(dash,line)*wear*.85); hard = rub = 1.; on = smoothstep(.47,.53, sw+(n2-.5)*.4);
        } else if(sk < 2.5){ // cobbles, sunk here and there, moss in the joints
          q.c = tone(q.c,.72,vec3(.80,.76,.70))*(.74+.52*n1); q.c = mix(q.c, vec3(.10,.115,.045)*(.7+.6*n3), smoothstep(.50,.24,q.h)*smoothstep(.42,.68,n2+.12*smoothstep(1.4,3.4,a))*(1.-des)*.8); q.n *= 1.35; hard = 1.; rub = .5; side = smoothstep(.02,-.10,edge+(n3-.5)*.25);
        } else if(sk < 3.5){ q.c = tone(q.c,1.02,vec3(1.18,1.10,1.02))*mix(1.,.86,rut); side = smoothstep(1.5,.1,rag); hard = .25; red = on*side; }
        else if(sk < 4.5){ q.c = tone(q.c,.55,mix(vec3(.66,.60,.51),vec3(.92,.82,.68),des))*mix(1.05,.74,rut)*(.86+.3*ns); q.n *= 1.4; Lay q2 = stone; q2.c = tone(q2.c,.4,vec3(1.32,1.30,1.26)); blend(q,q2,.55*smoothstep(.45,.75,n2)*(1.-rut)); side = smoothstep(1.7,.2,rag); }
        else if(sk < 5.5){ q.n = q.n.yx; q.c = tone(q.c,.7,vec3(2.0,1.86,1.62))*(.78+.44*hash12(vec2(floor(S1*2.5),7.)))*mix(1.,1.12,rut); hard = 1.; rub = .35; side = 1.; }
        else { // a lane: two wheel tracks with grass between them
          float mid = smoothstep(.62,.26,a+(n3-.5)*.32)*smoothstep(.22,.5,n2+.18); vec4 md = meadow(P)*(1.-des); q.c = mix(tone(q.c,.8,vec3(.95,.98,.70)), tone(q.c,1.0,vec3(1.1,.9,.72)), des)*mix(vec3(1.),vec3(1.45,1.2,.85),md.x*.7)*mix(vec3(1.),vec3(.70,1.0,.55),md.y*.7); q.c = mix(q.c, tone(q.c,.75,vec3(1.5,1.02,.52)), gP.y*.6); side = max(mid, smoothstep(-.95,-.25,edge+(n2-.5)*.9)*.9); }
        blend(L, q, on*side); hard *= on*side; rub *= on*side; gSnow *= 1.-.94*hard*step(sk,2.5)*smoothstep(.1,-.5,edge+(n2-.5)*1.1);
      }
      // No two hundred metres alike. ch: four things that come and go along the road.
      float hole = 0., dank = 0.;
      { vec4 ch = vec4(vnoise(vec2(S1*.013,3.)),vnoise(vec2(S1*.017,17.)),vnoise(vec2(S1*.012,31.)),vnoise(vec2(S1*.019,47.))); float soft = 1.-hard, lane = step(5.5,sk)*sw, big = duo(P*.10+5.);
        L.c *= mix(vec3(1.), mix(vec3(1.17,.97,.76),vec3(.80,.85,.90),smoothstep(.32,.68,ch.x)), .8*(1.-red)*(1.-.5*hard))*mix(.76,1.24,smoothstep(.28,.72,big));
        dank = smoothstep(.50,.66,duo(P*.17+21.)*.68+ch.w*.36)*(1.-des);
        if(soft > .02){
          // Wheels press two smooth lines and leave the stones heaped in the middle and along the sides.
          float pol = rut*soft*smoothstep(.22,.55,ch.y); L.n *= 1.-.65*pol; L.c *= 1.-.24*pol;
          float hp = max(smoothstep(.62,.20,a+(n3-.5)*.3), smoothstep(1.45,2.1,a+(n2-.5)*.7)*smoothstep(.2,-.5,edge))*soft*smoothstep(.28,.60,ch.y+(n2-.5)*.6)*(1.-.8*lane)*(1.-.7*mud);
          if(hp > .01){ Lay q = stone; q.c *= clamp(luma(L.c)/max(luma(stone.c),.03),.55,1.9)*1.12; q.n *= 1.6; blend(L, q, hp*.9); }
          float rk = soft*smoothstep(.65,.76,duo(P*.23+9.)*.70+ch.z*.44)*(1.-mud)*(1.-lane); // the hill's own rock, worn bare
          float gs = soft*(1.-des)*(1.-mud)*(1.-lane)*smoothstep(.50,.66,ch.w)*smoothstep(.72,.16,a+(n3-.5)*.5+(vnoise(P*8.)-.5)*.5)*smoothstep(.30,.60,n2+.12*(vnoise(P*5.)-.5)); // grass coming up the middle
          if(max(rk,gs) > .01){ bool ro = rk >= gs; Lay q = lay2(r, ro ? 4.6 : 2.2, ro ? (des > .5 ? 9. : 5.) : 4., ro ? -9. : n1);
            if(ro){ q.c = tone(q.c,mix(.40,.85,des),mix(vec3(.98,.98,.98),vec3(1.30,.98,.74),des))*mix(1.,.84,rut); q.h = q.h*.8+.2; } else q.c = mix(tone(q.c,.78,vec3(.40,.43,.25)), tone(q.c,.7,vec3(.62,.46,.26)), gP.y); q.n *= 1.45; blend(L, q, max(rk,gs)); }
          float ri = abs(fract((S1*.42+lat*(ch.x > .5 ? .8 : -.8)+n2*2.4)*.17)-.5), wash = soft*smoothstep(.055,.012,ri)*smoothstep(.48,.64,ch.z)*(.4+.6*n3); L.c = mix(L.c, luma(L.c)*vec3(1.75,1.55,1.28), wash*.6*(1.-red)); L.n *= 1.-.5*wash; // where rain has run across
          vec2 pc = vec2(floor(S1/3.3),step(0.,lat)), h = hash22(pc*vec2(1.,37.)+5.); vec2 pd = vec2(lat-(pc.y*2.-1.)*(.75+.7*h.x),S1-(pc.x+.25+.5*h.y)*3.3); float pr = .17+.24*fract(h.x*7.3), d0 = length(pd)+(n3-.5)*.10;
          if(hash12(pc+11.) < .55*smoothstep(.45,.62,ch.w+.2*ch.x)){ hole = smoothstep(pr,pr*.45,d0)*soft; L.c *= 1.-.38*hole; L.n -= pd/(d0+.02)*smoothstep(pr*.25,pr*.7,d0)*smoothstep(pr*1.15,pr*.85,d0)*1.1*soft; }
        }
        if(sk > .5 && sk < 1.5 && hard > .02){ // tarmac of different ages, sealed cracks, stones dragged on from the side, rubber
          float age = smoothstep(.34,.66,ch.y), jn = abs(fract(S1/13.7+.02*n3)-.5)*13.7; L.c *= mix(1., mix(.58,1.26,age), hard); vec2 rs = r;
          float seal = max(smoothstep(.050,.022,abs(lat-1.25*sin(S1*.11+9.*ch.x)-(n3-.5)*.5)), smoothstep(.05,.02,jn))*smoothstep(.40,.52,ch.z)*hard; L.c = mix(L.c, vec3(.022,.022,.024), seal*.85); L.n *= 1.-.7*seal; dank = max(dank*.4, seal*.55);
          float dr = smoothstep(-1.5,-.15,edge+(n2-.5)*1.5)*smoothstep(.40,.60,ch.w+(n3-.5)*.2)*hard; if(dr > .01){ Lay q = stone; q.c *= .75; blend(L, q, dr*.72); }
          vec2 fi = vec2(0.,1.), kc = (ch.x-.5)*2.4+1.5*sin(S1*.040+fi*2.+4.*ch.z), k2 = min(abs(lat-kc-.66),abs(lat-kc+.66)), kw = smoothstep(vec2(.13),vec2(.07),k2)*smoothstep(vec2(.52,.55),vec2(.66,.69),vec2(ch.w,1.-ch.y)); L.c *= 1.-.52*hard*max(kw.x,kw.y)*(.55+.45*vnoise(vec2(S1*1.7,lat*9.)));
        }
        if(sk > 1.5 && sk < 2.5){ float ea = hard*smoothstep(.60,.70,duo(P*.42+33.)); L.c = mix(L.c, vec3(.11,.082,.055)*(.6+.8*n3), ea*.75); L.n *= 1.-.6*ea; } // stones lost, earth trodden in
      }
      if(gP.y > .01){ Lay q = lay2(r, 1.9, 10., n3); q.c = tone(q.c,1.2,vec3(1.32,.96,.58)); blend(L, q, gP.y*smoothstep(.60,1.05, smoothstep(1.4,hw,a)*.62+n2*.62-rut*.35)*(1.-mud)); }
      L.c *= mix(mix(1.06, .84, rut*(.6+.4*ns)), 1., hard);
      L.c *= .84+.34*fbm2(vec2(S1*.035,lat*.35));
      if(mud > .02){
        Lay m = lay2(r*vec2(1.,.62), 2.56, 2., n1);
        m.c = tone(m.c,1.1,vec3(1.75,1.36,1.0));
        if(red > .01) m.c = mix(m.c, luma(m.c)*vec3(2.35,.86,.40), red);
        blend(L, m, smoothstep(.10,.80, mud*(.62+.5*rut) + (n2-.5)*.55));
      }
      if(sand > .02){ // drifts of blown sand, ribbed where nobody has driven
        Lay m = lay2(r, 3.2, 6., n1); m.c = tone(m.c,1.05,vec3(1.70,1.36,1.06)); float x = (S1*.9+lat*.45+.10*n3+.35*n1)*22., near = smoothstep(22.,6.,distance(vW,cameraPosition)); m.n = m.n*.7-vec2(.45,.9)*cos(x)*.38*near; m.h = mix(m.h,sin(x)*.5+.5,.4*near); m.c *= 1.-.10*(1.-m.h)*near;
        blend(L, m, smoothstep(.30,.85, sand*(.62-.55*rut+.60*smoothstep(1.2,3.6,a))+(n2-.5)*.7+(ns-.5)*.5)); }
      // What tyres have done here, and the water that is moving about.
      vec4 tr = vec4(0.); vec2 td = vec2(0.);
      if(gKeep > 0.){ vec2 q = p/uTrackSize; tr = textureLod(tTracks,q,0.)*gKeep;
        td = -vec2(textureLod(tTracks,q+vec2(uTrackPx,0.),0.).r-textureLod(tTracks,q-vec2(uTrackPx,0.),0.).r, textureLod(tTracks,q+vec2(0.,uTrackPx),0.).r-textureLod(tTracks,q-vec2(0.,uTrackPx),0.).r)/(2.*uTrackPx*uTrackSize)*gKeep; }
      float cut = max(tr.r,0.), heap = max(-tr.r,0.), pressed = smoothstep(.004,.05,cut)*(.35+.65*tr.b);
      float still = vRoad.w+uFlood+hole*.10*uWet, live = 0., foam = 0., turb = 0.; vec2 wn = vec2(0.);
      if(uWater.w > .5){ vec2 u = (p-uWater.xy)*uWater.z, e = min(u,1.-u); live = smoothstep(.0,.05,min(e.x,e.y));
        if(live > 0.){ float X = uWater.z*.085; vec4 w = textureLod(tWater,u,0.); foam = w.b*live; turb = w.g*live; still = mix(still, w.r > .0008 ? w.r+.002 : min(still,-.012), live);
          vec4 l0 = textureLod(tWater,u-vec2(X,0.),0.), l1 = textureLod(tWater,u+vec2(X,0.),0.), l2 = textureLod(tWater,u-vec2(0.,X),0.), l3 = textureLod(tWater,u+vec2(0.,X),0.);
          wn = -vec2((l1.a-w.a)*step(.002,l1.r)+(w.a-l0.a)*step(.002,l0.r), (l3.a-w.a)*step(.002,l3.r)+(w.a-l2.a)*step(.002,l2.r))/.17*live; } }
      // Wetness from mud, rain, and the margins of puddles.
      float water = still + ((L.h-.5)*-.035 + (n2-.5)*.018)*mix(1.,smoothstep(.10,.03,still)*.6,live);
      float damp_ = clamp(mud*.75*(.55+.6*rut)*smoothstep(.25,.6,n2+.2) + smoothstep(-.10,.0,water) + tr.g*.42 + uWet*.7 + .38*dank + .55*hard*max(snow0-gSnow,0.), 0., 1.);
      L.c *= mix(1., .50, damp_*.9);
      L.c *= mix(vec3(1.), mix(vec3(.66,.60,.54),vec3(.84,.80,.76),max(des,sand)), max(pressed*.8,tr.a*.55)*(1.-hard)); L.c *= 1.+heap*2.2*(1.-damp_); L.c *= 1.-rub*.80*smoothstep(.03,.75,tr.a+tr.b*.05)*(.75+.25*L.h); L.n *= 1.-.55*pressed*(1.-hard); L.n += (vec2(vnoise(P*19.),vnoise(P*19.+7.))-.5)*tr.a*(1.2+mud)*(1.-hard);
      L.n += (n3-.5)*0.;
      gDx = sdx; gDy = sdy;
      // Rotate road-space normals into the world.
      vec2 tdir = normalize(vec2(dFdx(vS.x)*gDy.y-dFdy(vS.x)*gDx.y, dFdy(vS.x)*gDx.x-dFdx(vS.x)*gDy.x)+1e-9);
      vec2 ldir = vec2(tdir.y,-tdir.x);
      vec2 nw = ldir*L.n.x + tdir*L.n.y;
      float vg = smoothstep(-.25+.15*gSnow, .75-.45*gSnow, edge + (n2-.5)*1.5*(1.-.5*gSnow))*(1.-vSf.w)*(1.-.8*smoothstep(.02,.5,vSf.z));
      if(gSnow > .01){
        // Packed snow: polished in the wheel tracks, torn through to gravel and mud where it has been churned.
        float wear = rut*(.30+.55*n2)+.10*smoothstep(3.6,1.2,a) + mud*.80*smoothstep(.34,.66,n2*.75+rut*.30) + pressed*.10 + tr.a*.34 + smoothstep(.030,.075,cut)*.55 + smoothstep(-.05,.02,water)*.9;
        float sc = gSnow*(1.-smoothstep(.36,.84,wear)); // The road is driven on and gritted, so it is always darker than the banks beside it.
        vec3 pack = snowCol(vW.xz,n3)*vec3(.60,.62,.655)*mix(1.,.66,rut*(.5+.5*n1))*(.86+.28*ns)*(1.-.26*pressed)*(1.+.5*smoothstep(.004,.03,heap));
        pack = mix(pack, pack*vec3(.70,.63,.55), clamp(mud*.45+tr.g*.35,0.,1.));
        L.c = mix(L.c, pack, sc); L.h = mix(L.h,.62,sc); nw = mix(nw, nw*.30+drifts(P*1.7)*.8, sc); damp_ = mix(damp_*.85, .10+.62*rut*smoothstep(.45,.75,n1), sc);
      }
      if(vg > .001){ gSnow = snow0; Lay V = landscape(vec3(p.x,vW.y,p.y), normalize(vWN), edge, vS.y); V.c = mix(mix(V.c, mix(vec3(.085,.060,.040)*(.7+.6*n3),V.c*.82,des), max(pressed*.8,tr.a*.7)), V.c*mix(vec3(1.),vec3(.70,.76,.86),pressed), gSnow); Lay Q = L; Q.n = nw; blend(Q, V, vg); L = Q; nw = Q.n; damp_ *= 1.-vg*.7; }
      gWater = smoothstep(.0,.016,water);
      // In snow only the middle of a puddle stays open; the rest is slush.
      float slush = 0.; if(gSnow > .01){ slush = gSnow*(1.-smoothstep(.02,.085,water+(fbm2(P*2.1)-.5)*.13+(n3-.5)*.03)); gWater *= 1.-.92*slush*step(.001,water); }
      gGloss = damp_*(1.-vg);
      gAO = mix(.5,1.,smoothstep(.02,.5,L.h))*(1.-.5*smoothstep(.015,.20,cut)*uRelief);
      gn = nw*(1.15-.4*far)*mix(1.,.55,damp_) - td*mix(1.6,1.,uRelief);
      vec3 c = L.c*gAO;
      // Standing water: murky, darker as it deepens.
      vec3 murk = mix(c*.6, mix(mix(mix(vec3(.088,.063,.038),vec3(.034,.034,.032),hard*.8),vec3(.150,.080,.040),max(des,red)),vec3(.085,.095,.10),gSnow*(1.-mud*.7))*(.85+.3*n2), smoothstep(.0,.13,water)); murk = mix(murk, mix(vec3(.128,.090,.054),vec3(.24,.25,.25),gSnow*(1.-mud)), turb*.7);
      if(gSnow > .01){ float w0 = smoothstep(.0,.016,water); vec3 sl = mix(vec3(.42,.46,.50),vec3(.70,.74,.79),smoothstep(.35,.75,fbm2(P*3.3)))*mix(vec3(1.),vec3(.78,.68,.57),mud*.8); c = mix(c, sl, w0*slush); gn = mix(gn, drifts(P*3.)*1.2, w0*slush); gGloss = mix(gGloss,.62,w0*slush); }
      c = mix(c, murk, gWater);
      gn = mix(gn, ripples(p)*(1.-.6*live)+wn*1.15, gWater);
      { float fb = fbm2(P*7.+wn*2.), ve = 1.-abs(vnoise(P*11.+wn*3.+fb*2.)*2.-1.), fm = foam*smoothstep(.62,1.02,foam*.55+fb*.55+ve*.34)*gWater; c = mix(c, mix(vec3(.36,.30,.225),vec3(.58,.62,.66),gSnow), fm*.75); gFoam = fm; }
      c = mix(blown(c, P, 1.-far), c, gWater);
      gRough = mix(mix(.96,.34,smoothstep(.45,1.,damp_)*(.55+.45*L.h)), .06+.6*gFoam, gWater);
      diffuseColor.rgb = c;`);
    f = rep(f, '#include <roughnessmap_fragment>', 'float roughnessFactor = gRough;');
    f = rep(f, '#include <normal_fragment_maps>', APPLY_NORMAL);
    // Under a roof there is no sky to light it, only the lamps along the wall and the ones on the car.
    f = rep(f, '#include <lights_fragment_end>', '#include <lights_fragment_end>\n reflectedLight.indirectDiffuse *= 1.-vSf.z; reflectedLight.indirectSpecular *= 1.-vSf.z;');
    f = rep(f, '#include <emissivemap_fragment>', '#include <emissivemap_fragment>\n if(vSf.z > .01){ float d = mod(vS.x+8.,16.)-8., g = smoothstep(.12,.5,vSf.z)*step(.62,vSf.z+.2)*1.5/(.6+(d*d+(vRoad.x+2.9)*(vRoad.x+2.9)+21.)*.30); totalEmissiveRadiance += diffuseColor.rgb*(vec3(1.,.60,.27)*2.6*g+lampsAt(vW)*uCaveDay*.8); }');
    f = rep(f, '#include <opaque_fragment>', /* glsl */`
      float shiny = max(gWater*(1.-gFoam*.85), smoothstep(.55,1.,gGloss)*.75);
      if(shiny > .002){
        vec3 V = normalize(vViewPosition);
        vec3 Nf = normalize(mix(normal, normalize((viewMatrix*vec4(0,1,0,0)).xyz), .35*(1.-gWater)));
        float fr = .02+.98*pow(1.-max(dot(Nf,V),0.),5.);
        fr = mix(fr*.8, fr, gWater);
        if(uReflectOn > .5){
          vec4 rc = uReflMat*vec4(vW,1.); vec2 suv = rc.xy/rc.w;
          vec2 off = (viewMatrix*vec4(nW-vec3(0,1,0),0.)).xy;
          vec3 R = textureLod(tReflect, suv + off*vec2(.10,.22), mix(3.6,0.,gWater)).rgb;
          R = mix(R, vec3(dot(R,vec3(.3,.6,.1))), .35+.4*gSnow)*mix(vec3(.86),vec3(.78,.86,.95),gSnow);                 // muddy water dulls what it mirrors
          outgoingLight = mix(outgoingLight - reflectedLight.indirectSpecular*shiny, R, clamp(fr*shiny*1.25,0.,1.));
        }
      }
      #include <opaque_fragment>`);
    sh.fragmentShader = PUSH(f);
  });
  return { terrain, road };
}
