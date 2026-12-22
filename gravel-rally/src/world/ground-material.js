// The ground: eleven scanned surfaces blended by slope, forest cover and distance from the road,
// with ruts, wet mud, standing water and live tyre tracks on the road itself.
import * as THREE from 'three';
import { U, NOISE, PLACE, placeU, patch, rep } from '../render/shared.js';

const S = 1024, LAYERS = 11;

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
    t.generateMipmaps = true; t.anisotropy = aniso; t.needsUpdate = true;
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
${NOISE}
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
  if(aut > .01) g.c = mix(g.c, tone(g.c,.75,vec3(1.62,1.08,.52)), aut*(.45+.5*n1));       // grass going over
  if(fl > .001){ Lay f = lay2(p, 3.2, 3., n1); f.c = tone(f.c,.72,vec3(.62,.6,.5)); blend(g, f, fl); }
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
    sh.vertexShader = sh.vertexShader.replace('VERTEX_DECL', 'attribute vec4 aRoad; attribute vec2 aS; varying vec4 vRoad; varying vec2 vS;').replace('VERTEX_BODY', 'vRoad = aRoad; vS = aS;');
    let f = sh.fragmentShader.replace('FRAG_DECL', /* glsl */`
      varying vec4 vRoad; varying vec2 vS; vec2 gn; float gAO, gRough, gWater, gGloss, gFoam;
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
      gP = placeAt(vW.xz); vec2 p = relief(normalize(vWN)), P = p+uOrg, mv = p-vW.xz, sg = vec2(0.); gSnow = snowAt(gP, fbm2(P*.09)); float des = gP.w;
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
      if(gP.y > .01){ Lay q = lay2(r, 1.9, 10., n3); q.c = tone(q.c,1.2,vec3(1.32,.96,.58)); blend(L, q, gP.y*smoothstep(.60,1.05, smoothstep(1.4,hw,a)*.62+n2*.62-rut*.35)*(1.-mud)); }
      L.c *= mix(1.06, .84, rut*(.6+.4*ns));
      L.c *= .84+.34*fbm2(vec2(S1*.035,lat*.35));
      if(mud > .02){
        Lay m = lay2(r*vec2(1.,.62), 2.56, 2., n1);
        m.c = tone(m.c,1.1,vec3(1.75,1.36,1.0));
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
      float still = vRoad.w+uFlood, live = 0., foam = 0., turb = 0.; vec2 wn = vec2(0.);
      if(uWater.w > .5){ vec2 u = (p-uWater.xy)*uWater.z, e = min(u,1.-u); live = smoothstep(.0,.05,min(e.x,e.y));
        if(live > 0.){ float X = uWater.z*.085; vec4 w = textureLod(tWater,u,0.); foam = w.b*live; turb = w.g*live; still = mix(still, w.r > .0008 ? w.r+.002 : min(still,-.012), live);
          vec4 l0 = textureLod(tWater,u-vec2(X,0.),0.), l1 = textureLod(tWater,u+vec2(X,0.),0.), l2 = textureLod(tWater,u-vec2(0.,X),0.), l3 = textureLod(tWater,u+vec2(0.,X),0.);
          wn = -vec2((l1.a-w.a)*step(.002,l1.r)+(w.a-l0.a)*step(.002,l0.r), (l3.a-w.a)*step(.002,l3.r)+(w.a-l2.a)*step(.002,l2.r))/.17*live; } }
      // Wetness from mud, rain, and the margins of puddles.
      float water = still + ((L.h-.5)*-.035 + (n2-.5)*.018)*mix(1.,smoothstep(.10,.03,still)*.6,live);
      float damp_ = clamp(mud*.75*(.55+.6*rut)*smoothstep(.25,.6,n2+.2) + smoothstep(-.10,.0,water) + tr.g*.42 + uWet*.7, 0., 1.);
      L.c *= mix(1., .50, damp_*.9);
      L.c *= mix(vec3(1.), mix(vec3(.66,.60,.54),vec3(.84,.80,.76),max(des,sand)), max(pressed*.8,tr.a*.55)); L.c *= 1.+heap*2.2*(1.-damp_); L.n *= 1.-.55*pressed; L.n += (vec2(vnoise(P*19.),vnoise(P*19.+7.))-.5)*tr.a*(1.2+mud);
      L.n += (n3-.5)*0.;
      gDx = sdx; gDy = sdy;
      // Rotate road-space normals into the world.
      vec2 tdir = normalize(vec2(dFdx(vS.x)*gDy.y-dFdy(vS.x)*gDx.y, dFdy(vS.x)*gDx.x-dFdx(vS.x)*gDy.x)+1e-9);
      vec2 ldir = vec2(tdir.y,-tdir.x);
      vec2 nw = ldir*L.n.x + tdir*L.n.y;
      float vg = smoothstep(-.25+.15*gSnow, .75-.45*gSnow, edge + (n2-.5)*1.5*(1.-.5*gSnow));
      if(gSnow > .01){
        // Packed snow: polished in the wheel tracks, torn through to gravel and mud where it has been churned.
        float wear = rut*(.30+.55*n2)+.10*smoothstep(3.6,1.2,a) + mud*.80*smoothstep(.34,.66,n2*.75+rut*.30) + pressed*.10 + tr.a*.34 + smoothstep(.030,.075,cut)*.55 + smoothstep(-.05,.02,water)*.9;
        float sc = gSnow*(1.-smoothstep(.36,.84,wear)); // The road is driven on and gritted, so it is always darker than the banks beside it.
        vec3 pack = snowCol(vW.xz,n3)*vec3(.60,.62,.655)*mix(1.,.66,rut*(.5+.5*n1))*(.86+.28*ns)*(1.-.26*pressed)*(1.+.5*smoothstep(.004,.03,heap));
        pack = mix(pack, pack*vec3(.70,.63,.55), clamp(mud*.45+tr.g*.35,0.,1.));
        L.c = mix(L.c, pack, sc); L.h = mix(L.h,.62,sc); nw = mix(nw, nw*.30+drifts(P*1.7)*.8, sc); damp_ = mix(damp_*.85, .10+.62*rut*smoothstep(.45,.75,n1), sc);
      }
      if(vg > .001){ Lay V = landscape(vec3(p.x,vW.y,p.y), normalize(vWN), edge, vS.y); V.c = mix(mix(V.c, mix(vec3(.085,.060,.040)*(.7+.6*n3),V.c*.82,des), max(pressed*.8,tr.a*.7)), V.c*mix(vec3(1.),vec3(.70,.76,.86),pressed), gSnow); Lay Q = L; Q.n = nw; blend(Q, V, vg); L = Q; nw = Q.n; damp_ *= 1.-vg*.7; }
      gWater = smoothstep(.0,.016,water);
      // In snow only the middle of a puddle stays open; the rest is slush.
      float slush = 0.; if(gSnow > .01){ slush = gSnow*(1.-smoothstep(.02,.085,water+(fbm2(P*2.1)-.5)*.13+(n3-.5)*.03)); gWater *= 1.-.92*slush*step(.001,water); }
      gGloss = damp_*(1.-vg);
      gAO = mix(.5,1.,smoothstep(.02,.5,L.h))*(1.-.5*smoothstep(.015,.20,cut)*uRelief);
      gn = nw*(1.15-.4*far)*mix(1.,.55,damp_) - td*mix(1.6,1.,uRelief);
      vec3 c = L.c*gAO;
      // Standing water: murky, darker as it deepens.
      vec3 murk = mix(c*.6, mix(mix(vec3(.088,.063,.038),vec3(.150,.080,.040),des),vec3(.085,.095,.10),gSnow*(1.-mud*.7))*(.85+.3*n2), smoothstep(.0,.13,water)); murk = mix(murk, mix(vec3(.128,.090,.054),vec3(.24,.25,.25),gSnow*(1.-mud)), turb*.7);
      if(gSnow > .01){ float w0 = smoothstep(.0,.016,water); vec3 sl = mix(vec3(.42,.46,.50),vec3(.70,.74,.79),smoothstep(.35,.75,fbm2(P*3.3)))*mix(vec3(1.),vec3(.78,.68,.57),mud*.8); c = mix(c, sl, w0*slush); gn = mix(gn, drifts(P*3.)*1.2, w0*slush); gGloss = mix(gGloss,.62,w0*slush); }
      c = mix(c, murk, gWater);
      gn = mix(gn, ripples(p)*(1.-.6*live)+wn*1.15, gWater);
      { float fb = fbm2(P*7.+wn*2.), ve = 1.-abs(vnoise(P*11.+wn*3.+fb*2.)*2.-1.), fm = foam*smoothstep(.62,1.02,foam*.55+fb*.55+ve*.34)*gWater; c = mix(c, mix(vec3(.36,.30,.225),vec3(.58,.62,.66),gSnow), fm*.75); gFoam = fm; }
      c = mix(blown(c, P, 1.-far), c, gWater);
      gRough = mix(mix(.96,.34,smoothstep(.45,1.,damp_)*(.55+.45*L.h)), .06+.6*gFoam, gWater);
      diffuseColor.rgb = c;`);
    f = rep(f, '#include <roughnessmap_fragment>', 'float roughnessFactor = gRough;');
    f = rep(f, '#include <normal_fragment_maps>', APPLY_NORMAL);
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
