// Uniforms and shader snippets shared by every material.
import * as THREE from 'three';
import { warp } from '../world/places.js';

export const U = {
  uTime: { value: 0 },
  uSunDir: { value: new THREE.Vector3(0, 1, 0) },
  uSunColor: { value: new THREE.Color(1, 1, 1) },
  uAmbient: { value: new THREE.Color(0.3, 0.35, 0.4) },
  uOrigin: { value: new THREE.Vector3() }, uOrg: { value: new THREE.Vector2() },          // world position of the render origin
  uCarPos: { value: new THREE.Vector3() }, uEye: { value: new THREE.Vector3() },
  uWind: { value: new THREE.Vector2(1, 0.4) },
  uSnow: { value: 0 },                               // weather: how much snow lies on the ground, 0 to 1
  tPlace: { value: null }, uPlace: { value: new THREE.Vector3(0, 0, 1) },      // which place lies where, along z
  uHeadP: { value: new THREE.Vector3() }, uHeadD: { value: new THREE.Vector3(0, 0, 1) }, uHeadC: { value: new THREE.Color(0, 0, 0) },   // headlamps
  uCave: { value: 0 }, uCaveDay: { value: 0 }, uReflY: { value: 0 },      // how dark it is round the car under a roof, and by how much its lamps show there in daytime; height of the mirrored water
  uTailP: { value: new THREE.Vector3() }, uTailC: { value: new THREE.Color(0, 0, 0) },                                                // tail lamps
  uWet: { value: 0 },                                // weather: how wet the ground is, 0 to 1
  uCloud: { value: new THREE.Vector3() }, uHeat: { value: 0 },     // cloud shadows: offset and strength; hot air over the ground
  uGT: { value: 0 }, uBlow: { value: new THREE.Vector4(0, 0, 0, 1) }, uPlane: { value: new THREE.Vector4() }, uPlaneAt: { value: new THREE.Vector2() },     // wind added up over time; blowing sand, blowing snow, haze of it, its height; the lie of the land
  uFall: { value: 0 }, uGust: { value: 0 },                          // how hard it is snowing, and the wind
  uMist: { value: new THREE.Vector4(0, 2, 0, 0) },      // how thick the mist lies, and how deep
  uRain: { value: 0 }, uFlood: { value: 0 },          // how hard it is raining, and how far that has raised the puddles, m
  tReflect: { value: null }, uReflMat: { value: new THREE.Matrix4() }, uReflectOn: { value: 0 }, uResolution: { value: new THREE.Vector2(1, 1) },
  tTracks: { value: null }, uTrackSize: { value: 64 }, uTrackPx: { value: 1 / 2048 },                // what tyres did to the ground
  tWater: { value: null }, uWater: { value: new THREE.Vector4(0, 0, 0, 0) },                         // moving water: origin x, z, 1 / size, on
  uRelief: { value: 0 }, uPZ: { value: new THREE.Vector2() },                                        // draw ruts as real depth; projection terms for that
  uRings: { value: Array.from({ length: 10 }, () => new THREE.Vector4(0, 0, -10, 0)) }, // x, z, age, strength
  uFogColor: { value: new THREE.Color(0.6, 0.65, 0.7) }, uFogSun: { value: new THREE.Color(1, 0.8, 0.5) },
  uFogDensity: { value: 0.0016 }, uFogHeight: { value: 0 }, uFogFall: { value: 0.012 },
};

export const NOISE = /* glsl */`
float hash12(vec2 p){ vec3 p3=fract(vec3(p.xyx)*.1031); p3+=dot(p3,p3.yzx+33.33); return fract((p3.x+p3.y)*p3.z); }
vec2 hash22(vec2 p){ vec3 p3=fract(vec3(p.xyx)*vec3(.1031,.1030,.0973)); p3+=dot(p3,p3.yzx+33.33); return fract((p3.xx+p3.yz)*p3.zy); }
float vnoise(vec2 p){ vec2 i=floor(p), f=fract(p); f=f*f*(3.-2.*f);
  return mix(mix(hash12(i),hash12(i+vec2(1,0)),f.x),mix(hash12(i+vec2(0,1)),hash12(i+vec2(1,1)),f.x),f.y); }
float fbm2(vec2 p){ float s=0.,a=.5; for(int i=0;i<4;i++){ s+=a*vnoise(p); p=p*2.03+17.1; a*=.5; } return s; }
`;

/** What the open ground is like here: x straw, y lush grass, z heather, w flowers. The grass and the soil under it both ask. */
export const MEADOW = /* glsl */`
vec4 meadow(vec2 P){ return smoothstep(vec4(.50,.52,.60,.46), vec4(.74,.76,.78,.72), vec4(vnoise(P*.026+7.),vnoise(P*.031+43.),vnoise(P*.037+81.),vnoise(P*.052+120.))); }`;

/** Car lamps as seen by things that are not ordinary materials: haze, rain, snow, dust and marker posts. */
export const LAMPS = /* glsl */`
uniform vec3 uHeadP, uHeadD, uHeadC, uTailP, uTailC;
vec3 lampsAt(vec3 p){
  vec3 d = p-uHeadP; float z = dot(d,uHeadD), k = 0.;
  if(z > 0.){ float r = length(d-uHeadD*z)/(z+.5); k = (.22*smoothstep(.75,.1,r)+.78*exp(-r*r*16.))*smoothstep(0.,.8,z)/pow(1.+z*.22,1.35); }
  vec3 t = p-uTailP; float tt = dot(t,t), b = 1./(.35+tt*1.5+tt*tt*.45);
  return uHeadC*k + uTailC*b;
}`;

/** Which place a point is in: x forest, y autumn, z pass, w desert. p is relative to the render origin. */
export const PLACE = /* glsl */`
uniform sampler2D tPlace; uniform vec3 uPlace; uniform float uSnow;
vec4 placeAt(vec2 p){ float x = p.x+uPlace.x; return textureLod(tPlace, vec2((p.y+46.*sin(x/173.)+24.*sin(x/61.+2.)-uPlace.y)*uPlace.z,.5), 0.); }
float snowAt(vec4 pl, float n){ return max(uSnow*(1.-smoothstep(.18,.5,pl.w+(n-.5)*.24)), smoothstep(.30,.64,pl.z+(n-.5)*.30)); }
`;
export const placeU = (sh) => { sh.uniforms.tPlace = U.tPlace; sh.uniforms.uPlace = U.uPlace; sh.uniforms.uSnow = U.uSnow; };
const W0 = warp(0), PN = 2048, PS = 10, PD = new Uint8Array(PN * 4), pw = new Float32Array(4);
/** Fill the texture behind placeAt() for the 20 km around the render origin. */
export function setPlaces(tour, ox, oz) {
  if (!U.tPlace.value) { const t = new THREE.DataTexture(PD, PN, 1, THREE.RGBAFormat); t.magFilter = t.minFilter = THREE.LinearFilter; U.tPlace.value = t; }
  const z0 = -PN * PS / 2; for (let i = 0; i < PN; i++) { tour.at(0, oz + z0 + (i + 0.5) * PS - W0, pw); for (let k = 0; k < 4; k++) PD[i * 4 + k] = Math.round(pw[k] * 255); }
  U.uPlace.value.set(ox, z0, 1 / (PN * PS)); U.tPlace.value.needsUpdate = true;
}

/** Snow settles on anything that faces up. */
export function snowy(mat, amount = 1) {
  return patch(mat, 'snowy' + amount, (sh) => {
    placeU(sh);
    sh.vertexShader = 'varying vec2 vSnowP;\n' + rep(sh.vertexShader, '#include <project_vertex>', '#include <project_vertex>\n vSnowP = (modelMatrix*vec4(transformed,1.)).xz;');
    sh.fragmentShader = 'varying vec2 vSnowP;\n' + PLACE + rep(sh.fragmentShader, '#include <normal_fragment_maps>', `#include <normal_fragment_maps>
      { float up = dot(normal,(viewMatrix*vec4(0.,1.,0.,0.)).xyz); diffuseColor.rgb = mix(diffuseColor.rgb, vec3(.80,.85,.92), snowAt(placeAt(vSnowP),.5)*${amount.toFixed(2)}*smoothstep(.35,.8,up)); }`);
  });
}

/** Atmosphere, the same maths for solid things (in post) and for particles. */
export const FOG = /* glsl */`
uniform vec3 uFogColor, uFogSun, uSunDir; uniform float uFogDensity, uFogHeight, uFogFall;
// Returns fog colour in rgb and transmittance in a, for a ray from the eye (absolute height eyeY).
vec4 atmosphere(vec3 dir, float dist, float eyeY){
  float k = uFogFall * dir.y, h = exp(-clamp((eyeY-uFogHeight)*uFogFall,-3.,20.));
  float x = clamp(k*dist,-12.,40.);
  float od = uFogDensity * h * dist * (abs(x) < 1e-3 ? 1. : (1.-exp(-x))/x);
  float t = exp(-od);
  float s = max(dot(dir,uSunDir),0.);
  vec3 c = uFogColor + uFogSun*(.22*pow(s,4.)+.75*pow(s,28.));
  return vec4(c,t);
}`;

/** Chain several onBeforeCompile patches and give the material a stable cache key. */
export function patch(mat, key, fn) {
  const prev = mat.onBeforeCompile, pk = mat.userData.pk || '';
  mat.onBeforeCompile = (sh, r) => { if (prev) prev.call(mat, sh, r); fn(sh, r); };
  mat.userData.pk = pk + '|' + key;
  mat.customProgramCacheKey = () => mat.userData.pk;
  return mat;
}
export const rep = (src, a, b) => {
  if (!src.includes(a)) throw new Error('shader patch point missing: ' + a);
  return src.replace(a, b);
};
