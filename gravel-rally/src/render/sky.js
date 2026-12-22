// Photographic sky dome, sun or moon, stars, northern lights, image-based lighting and haze.
import * as THREE from 'three';
import { U, NOISE } from './shared.js';
import { clamp } from '../core/util.js';

const D = Math.PI / 180;

const VS = 'varying vec3 vD; void main(){ vD = position; vec4 p = projectionMatrix*mat4(mat3(modelViewMatrix))*vec4(position,1.); gl_Position = p.xyww; }';
const FS = /* glsl */`
uniform sampler2D tSky, tSkyB; uniform vec4 uAB; uniform float uGain, uMix; uniform vec3 uSunDir, uSunColor, uGround; uniform float uDisc, uFloor, uNight, uStars, uAurora, uSat, uTime, uFlashS; uniform vec3 uTint; varying vec3 vD;
${NOISE}
vec3 dec(vec3 e){ e*=e; return e/(1.0001-min(e,vec3(.985))); }
// The photo covers the upper hemisphere: top row is straight up. ab: turn, and how far the lower sky is stretched.
vec3 photo(sampler2D t, vec3 d, float el, vec2 ab){ return dec(textureGrad(t, vec2(atan(d.x,d.z)/6.2831853+ab.x, clamp(pow(max(el,0.),ab.y),.002,.998)), vec2(1./4096.,0.), vec2(0.,1./1024.)).rgb); }
float stars(vec3 d){
  vec3 a = abs(d); vec2 p; float f;
  if(a.y > max(a.x,a.z)){ p = d.xz/a.y; f = 1.; } else if(a.x > a.z){ p = d.yz/a.x; f = 2.; } else { p = d.xy/a.z; f = 3.; }
  float s = 0.;
  for(int k=0;k<2;k++){ vec2 q = p*(k==0 ? 62. : 118.)+f*31.7, i = floor(q); float h = hash12(i+f*7.); vec2 o = .2+.6*hash22(i+3.1);
    float r = length(fract(q)-o), m = pow(fract(h*57.3),5.); s += step(.62,h)*smoothstep(k==0 ? .075 : .12,0.,r)*(.10+1.9*m)*(.8+.2*sin(uTime*(2.+5.*h)+h*90.)); }
  return s; }
// Curtains of light: a few slices through a folded sheet, brightest along the lower hem.
vec3 aurora(vec3 d){
  if(d.y < .04) return vec3(0.); vec3 c = vec3(0.);
  for(int i=0;i<9;i++){ float h = float(i)/9.; vec2 q = d.xz/(d.y+.16)*(1.+h*.42);
    float w = vnoise(q*.7+vec2(uTime*.012,0.))*3.2; float x = q.x*.8+q.y*.55+w; float fold = 1.-abs(fract(x*.42+.2*vnoise(q*2.1-uTime*.03))*2.-1.);
    float ray = .55+.45*vnoise(vec2(x*9.,uTime*.25)); float k = pow(fold,7.)*ray*exp(-h*2.6);
    c += k*mix(vec3(.10,1.,.42),vec3(.55,.18,.95),smoothstep(.15,.9,h)); }
  return c*.055*smoothstep(.04,.22,d.y)*smoothstep(.95,.5,d.y); }
void main(){
  vec3 d = normalize(vD);
  float el = asin(clamp(d.y,-1.,1.))/1.5707963;
  vec3 c = uMix < .999 ? photo(tSky,d,el,uAB.xy) : vec3(0.); if(uMix > .001) c = mix(c, photo(tSkyB,d,el,uAB.zw), uMix); c *= uGain;
  float lum = dot(c,vec3(.3,.59,.11)); c = mix(vec3(lum),c,uSat)*uTint;
  if(uNight > .01){
    // Clouds in the photo hide the stars behind them.
    float open = smoothstep(.95,.35,lum/max(uGain,1e-4));
    c += (stars(d)*.55*vec3(.86,.92,1.)+vec3(.5,.6,1.)*.006*smoothstep(.45,.8,fbm2(d.xz*3.+d.y)))*uStars*uNight*uNight*open*smoothstep(.02,.22,d.y);
    c += aurora(d)*uAurora*uNight*uNight;
    c += uFlashS*vec3(.75,.85,1.)*(.35+.65*lum/max(uGain,1e-4));
  }
  c = mix(c, uGround, smoothstep(.0,-.06,d.y)*uFloor);
  float s = max(dot(d,uSunDir),0.);
  if(uNight > .5){ // the moon, with its grey seas
    vec3 mx = normalize(cross(vec3(0.,1.,0.),uSunDir)), my = cross(uSunDir,mx); vec2 m = vec2(dot(d,mx),dot(d,my))/.0175; float r = length(m);
    float seas = .72+.55*smoothstep(.35,.7,fbm2(m*1.7+4.)); c = mix(c, vec3(1.,.97,.90)*1.55*seas*(.75+.25*sqrt(max(0.,1.-r*r)))*step(0.,dot(d,uSunDir)), smoothstep(1.,.93,r)*uDisc*uStars);
    c += uDisc*uSunColor*(pow(s,2200.)*.35+pow(s,260.)*.10+pow(s,24.)*.018);
  } else c += uSunColor*uDisc*(smoothstep(.99985,.99995,s)*60. + pow(s,900.)*1.2 + pow(s,60.)*.12);
  gl_FragColor = vec4(c,1.);
}`;

export class Sky {
  constructor(renderer, scene) {
    this.renderer = renderer; this.scene = scene;
    this.mat = new THREE.ShaderMaterial({
      vertexShader: VS, fragmentShader: FS, side: THREE.BackSide, depthWrite: false, toneMapped: false, fog: false,
      uniforms: { tSky: { value: null }, tSkyB: { value: null }, uAB: { value: new THREE.Vector4(0, 1, 0, 1) }, uMix: { value: 0 }, uGain: { value: 1 }, uSunDir: U.uSunDir, uSunColor: U.uSunColor, uGround: { value: new THREE.Color() }, uDisc: { value: 1 }, uFloor: { value: 1 }, uNight: { value: 0 }, uStars: { value: 0 }, uAurora: { value: 0 }, uSat: { value: 1 }, uTint: { value: new THREE.Vector3(1, 1, 1) }, uTime: U.uTime, uFlashS: { value: 0 } },
    });
    this.dome = new THREE.Mesh(new THREE.SphereGeometry(1, 48, 32), this.mat);
    this.dome.frustumCulled = false; this.dome.renderOrder = 10; // after solids: only fills what is left
    this.dome.onBeforeRender = (r, s, cam) => { this.dome.matrixWorld.copyPosition(cam.matrixWorld); this.dome.modelViewMatrix.multiplyMatrices(cam.matrixWorldInverse, this.dome.matrixWorld); };
    scene.add(this.dome);
    this.cache = {};
  }
  async load(file) {
    if (this.cache[file]) return this.cache[file];
    const t = await new THREE.TextureLoader().loadAsync(`assets/sky/${file}.jpg`);
    t.wrapS = THREE.RepeatWrapping; t.wrapT = THREE.ClampToEdgeWrapping; t.colorSpace = THREE.NoColorSpace;
    t.generateMipmaps = false; t.minFilter = THREE.LinearFilter; t.anisotropy = 1;
    return (this.cache[file] = t);
  }
  /** Load every photo, so that the weather can turn without a pause. */
  async ready() { for (const t of await Promise.all(['golden', 'day', 'grey'].map((f) => this.load(f)))) if (t) this.renderer.initTexture(t); }

  /** m: Weather.now. Called every frame; the light that the sky throws on things is worked out again when it has changed enough. */
  apply(m, shadows, grade, dt, now) {
    const u = this.mat.uniforms, A = m.skyA || m, B = m.skyB || A, ab = (p) => [p.srcAz / 360 - p.az / 360, Math.log(p.srcEl / 90) / Math.log(p.el / 90)]; this.mood = m; this.shadows = shadows;
    if (!this.cache[A.file] || !this.cache[B.file]) return;
    u.tSky.value = this.cache[A.file]; u.tSkyB.value = this.cache[B.file]; u.uMix.value = m.skyB ? m.mix : 0; u.uAB.value.set(...ab(A), ...ab(B));   // lifts the sun above the trees by stretching the lower sky
    u.uGain.value = m.sky; u.uGround.value.setRGB(...m.ground); u.uTint.value.set(...m.tint); u.uSat.value = m.sat; u.uNight.value = m.night; u.uStars.value = m.stars; u.uAurora.value = m.aurora; u.uDisc.value = m.disc;
    const el = m.el * D, az = m.az * D, dir = (this._d || (this._d = new THREE.Vector3())).set(Math.sin(az) * Math.cos(el), Math.sin(el), Math.cos(az) * Math.cos(el)), jump = dir.dot(U.uSunDir.value) < 0.999;
    U.uSunDir.value.copy(dir); (this.sunC || (this.sunC = new THREE.Color())).setRGB(...m.sun); U.uSunColor.value.copy(this.sunC).multiplyScalar(m.power); shadows.setSun(dir, this.sunC, m.power, jump);
    U.uFogColor.value.setRGB(...m.fog); U.uFogSun.value.setRGB(...m.fogSun); U.uFogDensity.value = m.density; U.uFogFall.value = m.fall; U.uAmbient.value.setRGB(...m.ambient);
    grade.uEv.value.set(...m.ev); grade.uSatur.value = m.satur;
    const sig = [m.sky, m.mix, ...m.ground, ...m.tint, m.night, el, az, m.aurora], far = !this.sig || sig.some((v, i) => Math.abs(v - this.sig[i]) > 0.05 * Math.max(0.15, Math.abs(this.sig[i])));
    this.age = (this.age || 0) + dt; if (now || !this.env || (far && this.age > 0.6)) { this.age = 0; this.sig = sig; this._light(u); this.lit0 = m.sky; }
    this.scene.environmentIntensity = m.env * clamp(m.sky / this.lit0, 0.6, 1.7); if (this.lit) this.flash(this.k || 0);
  }
  /** Ambient light comes from the same sky, without the sun disc (the sun is a real light). */
  _light(u) {
    if (!this.pm) { this.pm = new THREE.PMREMGenerator(this.renderer); this.ps = new THREE.Scene(); const ball = new THREE.Mesh(this.dome.geometry, this.mat); ball.frustumCulled = false; this.ps.add(ball); }
    const disc = u.uDisc.value, f = u.uFlashS.value; u.uDisc.value = 0; u.uFlashS.value = 0; const rt = this.pm.fromScene(this.ps, 0.02, 0.1, 10); u.uDisc.value = disc; u.uFlashS.value = f;
    if (this.env) this.env.dispose(); this.env = rt; this.scene.environment = rt.texture;
  }
  /** Lightning: k from 0 to 1 lights the whole valley for a moment. */
  flash(k) {
    const m = this.mood; this.k = k; if (!m || (k <= 0 && !this.lit)) return; this.lit = k > 0; const n = m.night > 0.5;
    const p = n ? 7 : 5; this.shadows.lights[0].intensity = m.power + p * k; U.uSunColor.value.copy(this.sunC).multiplyScalar(m.power + p * k);
    this.scene.environmentIntensity = m.env * (1 + (n ? 26 : 1.2) * k); this.mat.uniforms.uFlashS.value = k * 0.9;
    const a = n ? 0.24 * k : 0.2 * k; U.uAmbient.value.setRGB(m.ambient[0] + a, m.ambient[1] + a * 1.1, m.ambient[2] + a * 1.3); U.uFogColor.value.setRGB(m.fog[0] + a * 0.7, m.fog[1] + a * 0.8, m.fog[2] + a);
  }
}
