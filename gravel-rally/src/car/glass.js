// Everything on the car you can see through or that throws light back: windows, headlamps, rally lamps and mirrors.
// They reflect the real surroundings (the little all-round picture that car-mirror.js keeps), crack where they are hit,
// and break the way the real thing does: the windscreen crazes and hangs together, side windows fall out in crumbs.
import * as THREE from 'three';
import { patch, rep, NOISE, U } from '../render/shared.js';

/** env(direction in the world, blur): what the surroundings look like that way. */
export const ENV = /* glsl */`
uniform samplerCube tCube; uniform float uCube; uniform vec3 uAmbC;
vec3 env(vec3 d, float lod){ return uCube > .5 ? textureLod(tCube,vec3(-d.x,d.yz),lod).rgb : uAmbC*mix(.22,.75,smoothstep(-.25,.35,d.y)); }
`;

/** Insects, by the kilometre. n: how many; the smear runs along +y of p. Returns colour and cover. */
export const BUGS = /* glsl */`
uniform float uBugs;
vec4 bugs(vec2 p){
  vec4 o = vec4(0.); float px = max(length(dFdx(p)),length(dFdy(p))); if(uBugs < .003 || px > .012) return o;
  for(int k=0;k<2;k++){ float s = k == 0 ? 9. : 21.; vec2 q = p*s+float(k)*31.7, i = floor(q); vec2 h = hash22(i+float(k)*7.3); if(hash12(i*1.7+float(k)*5.1+2.) > uBugs*(k == 0 ? .42 : .55)) continue;
    vec2 d = (fract(q)-.28-.44*h)/s; float g = (h.x-.5)*.9; d = vec2(d.x*cos(g)-d.y*sin(g),d.x*sin(g)+d.y*cos(g)); float R = (k == 0 ? .0062 : .0026)*(.7+.8*h.y), r = length(d*vec2(1.,.62)), a = atan(d.x,d.y), w = R*(.62+.75*vnoise(vec2(a*2.6+h.x*40.,h.y*17.))+.35*vnoise(vec2(a*9.,h.x*9.))), aa = px*.7+.0002;
    float goo = smoothstep(w+aa,w*.45-aa,r), run = smoothstep(.0009+aa,.0002,abs(d.x-.0015*sin(d.y*300.+h.x*9.)))*smoothstep(R*(3.+5.*h.x),0.,d.y)*step(0.,d.y); vec3 c = mix(vec3(.52,.47,.12),mix(vec3(.30,.36,.10),vec3(.36,.07,.04),step(.72,h.y)),step(.4,h.x));
    float body = smoothstep(R*.42+aa,R*.2,length((d-vec2(.2,-.25)*R)*vec2(1.25,.7))), wing = smoothstep(aa,-aa,abs(abs(d.x)-R*.55)-R*.34+d.y*.35)*smoothstep(R*1.6,R*.4,abs(d.y-R*.35))*.35; float al = max(max(goo*.85,run*.6),wing);
    c = mix(mix(c,vec3(.32,.31,.28),wing*(1.-goo)),vec3(.022,.018,.014),body); al = max(al,body); if(al > o.a) o = vec4(c,al); }
  return o; }
`;

export const CRACK = /* glsl */`
uniform vec4 uHitA, uHitB, uWip; uniform float uGone, uTint, uKind, uSlope, uCraze, uWipeA;
// The two fans the wipers keep clean. uWip: pivots left and right, height of the pivots, length (negative: they park to the right).
float wiped(vec3 p){ vec2 q = vec2(p.x,p.y*uSlope); float w = 0.; for(int k=0;k<2;k++){ vec2 d = q-vec2(k == 0 ? uWip.x : uWip.y,uWip.z*uSlope); d.x *= sign(uWip.w); float l = length(d), a = atan(d.y,d.x); w = max(w,smoothstep(.10,.12,l)*smoothstep(abs(uWip.w),abs(uWip.w)-.012,l)*smoothstep(.02,.06,a)*smoothstep(1.86,1.80,a)); } return w; }
// A star of cracks round a blow: rays that wander, broken rings between them. x: line, yz: which splinter this is.
vec3 web(vec2 d, float s, float seed, float px){
  float r = length(d), R = .07+.95*s; if(s < .01 || r > R*1.35) return vec3(0.); float a = atan(d.y,d.x)+.16*sin(r*17.+seed*9.)*smoothstep(0.,.35,r), n = floor(11.+9.*fract(seed*7.31)+6.*s), q = (a/6.28318+.5)*n, id = floor(q), h = hash12(vec2(id,seed*31.)), f = fract(q)-(.2+.6*h), wd = max(.0009,px*.75), lit = min(1.,.0011/wd+.25);
  float ray = smoothstep(wd*1.6,wd*.5,abs(f)*r*6.28318/n)*step(r,R*(.30+1.05*hash12(vec2(id,seed+4.)))); float sec = id+step(0.,f), l = log(r/.016+1.)*(2.1+1.4*s)+.8*hash12(vec2(mod(sec,n),seed)), ri = floor(l), fr = fract(l), ds = min(fr,1.-fr)*(r+.016)/(2.1+1.4*s); float ring = smoothstep(wd*1.6,wd*.5,ds)*step(hash12(vec2(mod(sec,n)+ri*3.7,seed*3.)),.18+.72*s)*step(r,R*.85);
  float heart = smoothstep(.010+.035*s,.0,r)*(.5+.5*hash12(floor(d*600.))); return vec3(max(max(ray,ring)*lit,heart), hash22(vec2(mod(sec,n)+seed*13.,ri))-.5); }
// Safety glass: a mosaic of crumbs. x: edge, y: one number for each crumb.
vec2 crumbs(vec2 p, float px){ vec2 q = p*88., c = floor(q); float m1 = 9., m2 = 9., id = 0.; for(int j=-1;j<=1;j++)for(int i=-1;i<=1;i++){ vec2 g = vec2(i,j), o = hash22(c+g); float d = length(g+o-fract(q)); if(d < m1){ m2 = m1; m1 = d; id = hash12(c+g+3.); } else m2 = min(m2,d); } return vec2(smoothstep(.10+px*60.,.02,m2-m1),id); }
`;

const vs = (sh) => { sh.vertexShader = rep(sh.vertexShader, '#include <common>', '#include <common>\nattribute vec3 aRest; attribute vec3 aRestN; attribute vec4 aPart; varying vec3 vRest, vRestN; varying vec4 vPart;'); sh.vertexShader = rep(sh.vertexShader, '#include <begin_vertex>', '#include <begin_vertex>\nvRest = aRest; vRestN = aRestN; vPart = aPart;'); };
const PRE = { transparent: true, depthWrite: false, blending: THREE.CustomBlending, blendSrc: THREE.OneFactor, blendDst: THREE.OneMinusSrcAlphaFactor, blendSrcAlpha: THREE.ZeroFactor, blendDstAlpha: THREE.OneFactor, premultipliedAlpha: true };

/** One pane. kind: 0 laminated (windscreen), 1 toughened (sides and back), 2 a lamp cover. ATL: the livery and dirt helpers from model.js. */
export function paneMaterial(S, ATL, { kind = 1, tint = 0.2, slope = 1 } = {}) {
  const u = { uHitA: { value: new THREE.Vector4() }, uHitB: { value: new THREE.Vector4() }, uGone: { value: 0 }, uTint: { value: tint }, uKind: { value: kind }, uSlope: { value: slope }, uCraze: { value: 0 }, uWipeA: S.uWipeA, uAmbC: U.uAmbient };
  const m = new THREE.MeshStandardMaterial({ color: 0x0a0a0a, roughness: 0.05, metalness: 0, side: THREE.FrontSide, ...PRE }); m.userData.u = u;
  patch(m, 'pane', (sh) => {
    vs(sh); Object.assign(sh.uniforms, S, u); let f = rep(sh.fragmentShader, '#include <common>', '#include <common>\n#define PANE\n' + ATL + CRACK);
    f = rep(f, '#include <map_fragment>', /* glsl */`
      bool side_ = abs(vRestN.x) > .62; vec2 pq = side_ ? vec2(vRest.z,vRest.y) : vec2(vRest.x,vRest.y*uSlope); float pxm = max(length(dFdx(vRest)),length(dFdy(vRest)));
      vec2 crm = vec2(0.); if(uCraze > .02 || uGone > .5) crm = crumbs(pq,pxm)*vec2(1.,1.);
      if(uGone > .5){ float left = .10+.42*vnoise(pq*9.+uHitA.xy*3.)*vnoise(pq*3.7+5.); if(vPart.y > left+(crm.y-.5)*.22) discard; }
      vec4 mk = vec4(1.,.5,0.,1.); if(uKind < 1.5){ vec2 auv = atlasUv(vRest, normalize(vRestN)); float px = pxm*PPMS; mk = textureGrad(tMask, auv, vec2(px,0.), vec2(0.,px)); if(mk.r < .5) diffuseColor.rgb = textureGrad(tPaint, auv, vec2(px,0.), vec2(0.,px)).rgb; }
      vec2 h1 = side_ ? uHitA.zy : vec2(uHitA.x,uHitA.y*uSlope), h2 = side_ ? uHitB.zy : vec2(uHitB.x,uHitB.y*uSlope); vec3 w1 = web(pq-h1,uHitA.w,.37+h1.x,pxm), w2 = web(pq-h2,uHitB.w,.71+h2.y,pxm);
      float craze = max(uCraze,step(.5,uGone))*(uKind < .5 ? smoothstep(.75,.15,length(pq-h1)) : 1.); float crack = max(max(w1.x,w2.x),crm.x*craze*.8); vec2 tilt = (w1.yz+w2.yz)*.10+(vec2(crm.y,fract(crm.y*7.))-.5)*.30*craze;
      float dirtg = clamp((uDust*.36+uDirt*.55)*(.5+.8*fbm2(vRest.zy*8.+vRest.x*5.)),0.,.72); float swept = 0.;
      if(uKind < .5){ swept = wiped(vRest); dirtg *= mix(1.,.10,swept); }`);
    f = rep(f, '#include <normal_fragment_maps>', /* glsl */`{ vec3 t1 = normalize(dFdx(-vViewPosition)), t2 = normalize(cross(normal,t1)); normal = normalize(normal+t1*tilt.x+t2*tilt.y);
      if(uBeads > .02 && crack < .5){ vec2 g = beads(side_ ? vRest.zy : vec2(vRest.x,vRest.y*uSlope), 1., pxm)*uBeads*(1.-swept*.85*step(.02,uWipeA)); normal = normalize(normal+(t1*g.x+t2*g.y)*.5); } }`);
    f = rep(f, '#include <opaque_fragment>', /* glsl */`
      vec3 V = normalize(vViewPosition); float fr = min(1.,(.05+.95*pow(1.-abs(dot(normal,V)),5.))*1.7); vec3 rw = inverseTransformDirection(reflect(-V,normal),viewMatrix);
      vec3 light = (reflectedLight.directDiffuse+reflectedLight.indirectDiffuse)/max(diffuseColor.rgb,vec3(.004)); vec3 o = env(rw,.2+3.*dirtg)*fr*(1.-dirtg)+reflectedLight.directSpecular*(1.-dirtg)*.8; float a = mix(uTint,1.,fr*.85);
      if(mk.r < .5){ o += diffuseColor.rgb*light; a = 1.; }
      o = mix(o, mix(uDustCol,uMudCol,clamp(uDirt/(uDirt+uDust+.01),0.,1.))*light, dirtg); a = mix(a,.96,dirtg);
      float white = crack*(.55+.45*hash12(floor(pq*300.))); o = mix(o, vec3(.55,.60,.60)*light+reflectedLight.directSpecular, white*.85); a = max(a,white*.9); a = max(a,craze*.34); o += craze*vec3(.10,.115,.11)*light;
      if(!side_ && uKind < .5 && uGone < .5){ vec4 b = bugs(vec2(vRest.x,vRest.y*uSlope)); b.a *= 1.-swept*.8; o = mix(o,b.rgb*light,b.a); a = max(a,b.a); }
      gl_FragColor = vec4(o,a);`);
    sh.fragmentShader = f;
  }); return m;
}

/** A lamp seen through its glass: bulb, bowl and all, worked out behind a flat disc. dead: the bulb is out; broken: so is the glass. */
export function lampMaterial(S, { fluted = 1, warm = 0xffedc4 } = {}) {
  const u = { uDead: { value: 0 }, uBroke: { value: 0 }, uFlute: { value: fluted }, uGlow: S.uGlow, uWarm: { value: new THREE.Color(warm) }, uSeed: { value: Math.random() * 9 }, uAmbC: U.uAmbient };
  const m = new THREE.MeshStandardMaterial({ color: 0x050505, roughness: 0.06, metalness: 0 }); m.userData.u = u;
  patch(m, 'lampglass', (sh) => {
    Object.assign(sh.uniforms, { tCube: S.tCube, uCube: S.uCube, uDirt: S.uDirt, uDust: S.uDust, uMudCol: S.uMudCol, uDustCol: S.uDustCol, uBugs: S.uBugs }, u);
    sh.vertexShader = rep(sh.vertexShader, '#include <common>', '#include <common>\nvarying vec3 vLp, vLc; flat varying mat3 vLm;'); sh.vertexShader = rep(sh.vertexShader, '#include <begin_vertex>', '#include <begin_vertex>\nvLp = vec3(uv*2.-1.,0.); vLm = mat3(modelMatrix); vLc = (inverse(modelMatrix)*vec4(cameraPosition,1.)).xyz-position;');
    let f = rep(sh.fragmentShader, '#include <common>', '#include <common>\nvarying vec3 vLp, vLc; flat varying mat3 vLm; uniform float uDead, uBroke, uFlute, uGlow, uSeed, uDirt, uDust; uniform vec3 uWarm, uMudCol, uDustCol;\n' + NOISE + ENV + BUGS);
    f = rep(f, '#include <opaque_fragment>', /* glsl */`
      vec2 p = vLp.xy; float R = length(p); vec3 v = -normalize(vLc), n = normalize(vec3(p*.26,1.)); float jag = .80+.20*vnoise(vec2(atan(p.y,p.x)*3.1+uSeed*5.,uSeed))-.32*vnoise(vec2(atan(p.y,p.x)*9.,uSeed+4.)); float glass = uBroke > .5 ? step(jag,R) : 1.;
      vec3 g = n; float cell = 0.; if(glass > .5 && uFlute > .5){ float ph = p.x*30.; g.x += .30*sin(ph)*step(.18,R); g.y += .22*sin(p.y*17.)*step(.55,abs(p.y)); cell = .5+.5*cos(ph); } g = normalize(g);
      vec3 rd = glass > .5 ? refract(v,g,.80) : v; const float D = .82; float m = dot(rd.xy,rd.xy), b = rd.z-2.*D*dot(p,rd.xy), c = D*max(1.-R*R,0.), t = 2.*c/(-b+sqrt(max(b*b+4.*D*m*c,1e-6))); vec2 h = p+rd.xy*t; vec3 nb = normalize(vec3(-2.*D*h,1.)), rr = reflect(rd,nb); float deep = 1.; if(rr.z < .12){ rr = reflect(rr,normalize(vec3(h*1.6,1.))); rr.z = abs(rr.z); deep = .55; }
      float on = uGlow*(1.-uDead)*(1.-uBroke); vec3 silver = env(normalize(vLm*rr),2.2)*vec3(.84,.85,.86)*deep*mix(1.,.55,uBroke);
      // The bulb and its cap stand in the middle of the bowl.
      float t0 = m > 1e-5 ? clamp(-dot(p,rd.xy)/m,0.,t) : t, bz = rd.z*t0; float bd = length(p+rd.xy*t0); if(bd < .15 && bz < -.18 && uBroke < .5){ float s = sqrt(1.-bd*bd/.0225); silver = env(normalize(vLm*vec3(p+rd.xy*t0,.1+s*.12)),3.)*mix(.12,.65,s); }
      float ax = max(-v.z,0.), beam = .20+.80*ax*ax; vec3 hot = uWarm*on*beam*(.55+.45*cell)*(1.+2.4*exp(-dot(h,h)*5.))*.62;
      vec3 light = (reflectedLight.directDiffuse+reflectedLight.indirectDiffuse)/max(diffuseColor.rgb,vec3(.004)); vec3 N = normalize(vLm*n), VW = normalize(vLm*vLc); float fr = min(1.,(.045+.955*pow(1.-max(dot(N,VW),0.),5.))*1.8)*glass;
      vec3 o = (silver+hot)*(1.-fr)+env(reflect(-VW,N),0.)*fr+reflectedLight.directSpecular*glass*1.2; if(uBroke > .5) o += glass*smoothstep(.05,.0,abs(R-jag))*.5*light;
      float dirt = clamp((uDirt*.85+uDust*.4)*(fbm2(p*2.3+uSeed*7.)+.32),0.,.8)*glass; dirt = smoothstep(.18,.62,dirt)*.86; vec3 mudc = mix(uDustCol,uMudCol,clamp(uDirt*1.4/(uDirt*1.4+uDust+.01),0.,1.)); o = mix(o,mudc*light+hot*.22,dirt); vec4 bg = bugs(p*.10+uSeed*3.); o = mix(o,bg.rgb*light+hot*.15,bg.a*glass);
      gl_FragColor = vec4(o,1.);`);
    sh.fragmentShader = rep(f, '#include <common>', '#include <common>');
  }); return m;
}

/** A shiny part that shows what is around it: helmet shells, visors, mirrors, chrome. strength: how much of it gets in. */
export function shiny(mat, S, key, { f0 = 0.045, strength = 1, lod = 0.6 } = {}) {
  return patch(mat, 'shiny' + key, (sh) => { Object.assign(sh.uniforms, { tCube: S.tCube, uCube: S.uCube, uAmbC: U.uAmbient }); let f = rep(sh.fragmentShader, '#include <common>', '#include <common>\n' + ENV);
    f = rep(f, '#include <opaque_fragment>', `{ vec3 V = normalize(vViewPosition), rw = inverseTransformDirection(reflect(-V,normal),viewMatrix); float fr = ${f0.toFixed(3)}+${(1 - f0).toFixed(3)}*pow(1.-abs(dot(normal,V)),5.); outgoingLight += env(rw,${lod.toFixed(2)})*fr*${strength.toFixed(3)}; }\n#include <opaque_fragment>`); sh.fragmentShader = f; });
}
