// Materials. Every surface is a scanned PBR set; the shell also gets the baked decay: occlusion, peeling, mould and damp runs.
import * as THREE from 'three';
export const U={ // uniforms shared by every material
  uFill:{value:new THREE.Vector4(0,0,0,1.5)}, uFillDir:{value:new THREE.Vector3()}, uMoon:{value:1}, uAmb:{value:new THREE.Color(0,0,0)}, uTime:{value:0},
};
const tl=new THREE.TextureLoader();let aniso=8;
const cache={};
export function tex(name,srgb,{wrap=true,ext=/_(diff|arm)$/.test(name)?'webp':'jpg',flip=true}={}){
  const k=name;if(cache[k])return cache[k];
  const t=tl.load(`assets/tex/${name}.${ext}`);t.flipY=flip;if(wrap)t.wrapS=t.wrapT=THREE.RepeatWrapping;t.colorSpace=srgb?THREE.SRGBColorSpace:THREE.NoColorSpace;t.anisotropy=aniso;return cache[k]=t;
}
export const loading=()=>new Promise(r=>{const m=THREE.DefaultLoadingManager;m.onLoad=r});
// size = metres per texture repeat; peel/mould/wet 0..1
export const SURF={
  hidraulica:{size:1.6,mould:.25,wet:.8,peel:0,ns:.9}, hidraulica2:{size:1.6,mould:.3,wet:.5,peel:0,ns:.9}, barro:{size:2.4,mould:.3,wet:.7,peel:0}, tierra:{size:1.9,mould:.2,wet:1,peel:0,ns:1.4},
  cal:{size:2.1,mould:.75,wet:.6,peel:.62,under:'ladrillo'}, yeso:{size:2.4,mould:1.0,wet:.5,peel:.5,under:'ladrillo'}, papel:{size:2.6,mould:.8,wet:.5,peel:.66,under:'cal',edge:1}, papel2:{size:2.6,mould:.7,wet:.5,peel:.6,under:'cal',edge:1},
  zocalo:{size:1.6,mould:.8,wet:.6,peel:.72,under:'cal'}, azulejo:{size:1.5,mould:.55,wet:.7,peel:0,ns:1}, piedra:{size:2.2,mould:.7,wet:1,peel:0,ns:1.4}, ladrillo:{size:2.2,mould:.8,wet:1,peel:0,ns:1.3},
  madera:{size:1.3,mould:.4,wet:.1,peel:0}, puerta:{size:1.1,mould:.35,wet:.2,peel:0,ns:1.1}, persiana:{plain:1,color:0x6b6a60,rough:.55},
};
const PLAIN={
  madera_osc:{set:'madera_osc',size:1.0}, portal:{set:'portal',size:1.1}, tablas:{set:'tablas',size:.95}, hierro:{set:'hierro',size:.6,metal:.35,color:0x8a8580}, oxido:{set:'oxido',size:.4,metal:.2},
  laton:{color:0x7a6236,rough:.38,metal:.55}, acero:{color:0x8b8d8f,rough:.32,metal:.6}, esmalte:{color:0xb9b7aa,rough:.22}, espejo:{color:0x16181a,rough:.06,metal:.2}, trapo:{set:'lino',size:.5,color:0x5a5146}, plastico:{color:0x17171a,rough:.42},
  etiqueta:{color:0xcfc9b4,rough:.8}, etiqueta_bat:{color:0x9a9c98,rough:.5}, lente:{color:0x050608,rough:.03}, cuero:{set:null,color:0x2a1a11,rough:.5}, tinaja:{set:'yeso',size:1.3,color:0xc07a52}, botijo:{set:'yeso',size:.7,color:0xd9b28c},
  tela_neg:{color:0x1b1713,rough:.9}, baquelita:{color:0x120d0a,rough:.3}, vidrio:{color:0x5d5f58,rough:.05,op:.35}, canutillo:{color:0x7b5a34,rough:.35}, hollin:{color:0x060505,rough:1}, pozo:{color:0x0b0a08,rough:.12}, cortinilla:{set:'lino',size:.6,color:0x8d8a78,ds:1}, faldas:{set:'terciopelo',size:.5,color:0x9a8f84,ds:1}, colchon:{set:'lino',size:.5,ds:1}, mesa:{set:'mesa',size:1.2},
  sabana:{set:'lino',size:.55,color:0xb8b2a2,ds:1}, lino_sucio:{set:'lino',size:.5,color:0x4f473a,ds:1}, saco:{set:'saco',size:.16,color:0x8d8068,ns:2.2}, carne:{color:0x4a3a33,rough:.42}, jamon:{set:'yeso',size:.30,color:0xffffff,rough:.55,ns:.8}, muerto:{color:0xffffff,rough:.36}, soga:{color:0xffffff,rough:.95}, hierro_vc:{color:0x8a8078,rough:.55,metal:.3}, arpillera:{set:'saco',size:.13,color:0xffffff,rough:1,ns:2}, cera:{color:0xb9ad90,rough:.35},
  tela_muneca:{color:0x6d6658,rough:.95}, encaje:{set:'lino',size:.22,color:0x8f8875,ds:1}, porcelana:{color:0xc4bdb0,rough:.16}, zapato:{color:0x1c1512,rough:.28}, ojo_muneca:{color:0x8d9296,rough:.05}, pelo_muneca:{color:0x120d0a,rough:.45}, cuenta:{color:0x1d120c,rough:.25}, diente_viejo:{color:0x9c8c66,rough:.25},
  abrigo:{set:'lino',size:.35,color:0x3a4049,rough:.92,ns:1.5}, tejano:{set:'lino',size:.25,color:0x262d37,ns:1.5},
  mochila:{set:'lino',size:.18,color:0x24262a,rough:.8,ns:1.3}, cascos:{color:0x1a1b1d,rough:.35}, almohadilla:{color:0x0c0c0d,rough:.8}, pelo:{color:0x120e0b,rough:.5,ds:1},
  terciopelo:{set:'terciopelo',size:.4}, chaqueta:{set:'lino',size:.35,color:0x2b3038,rough:.95,ns:1.6,folds:1}, vaquero:{set:'lino',size:.25,color:0x20262f,ns:1.6,folds:.7}, wine_bottles_01_wine_red:{color:0x0d1410,rough:.06}, wine_bottles_01_wine_clear:{color:0x3a4038,rough:.05}, wine_bottles_01_wine_light_red:{color:0x151a12,rough:.06}, lamps_classic_chandelier_1:{color:0x9a9688,rough:.15},
};
const PARS=`uniform vec4 uFill;uniform vec3 uAmb;uniform float uMoon,uTime;`;
function common(s){Object.assign(s.uniforms,U)}
// faint light around the camera (LCD glow) and ambient, both occluded
const FILL=(ao)=>`{float dd=length(vViewPosition);vec3 vv=vViewPosition/dd;float k=uFill.w/(.25+dd*dd*dd)*(.35+.65*max(dot(normal,vv),0.));reflectedLight.indirectDiffuse+=diffuseColor.rgb*(uFill.rgb*k+uAmb)*${ao};}`;
export function patchProp(m){
  m.onBeforeCompile=s=>{common(s);s.fragmentShader=s.fragmentShader.replace('#include <common>','#include <common>\n'+PARS).replace('#include <lights_fragment_end>','#include <lights_fragment_end>\n'+FILL('1.'))};
  m.customProgramCacheKey=()=>'prop';return m;
}
// value noise as a lookup: the same look as computing it, at a fraction of the cost on an integrated GPU
let nz=null;function noiseTex(){if(nz)return nz;const n=256,d=new Uint8Array(n*n);let s=77;for(let i=0;i<d.length;i++){s=(s*16807)%2147483647;d[i]=(s>>8)&255}nz=new THREE.DataTexture(d,n,n,THREE.RedFormat);nz.wrapS=nz.wrapT=THREE.RepeatWrapping;nz.magFilter=nz.minFilter=THREE.LinearFilter;nz.unpackAlignment=1;nz.needsUpdate=true;return nz}
const shellCache={};
export function shell(name){
  if(shellCache[name])return shellCache[name];const d=SURF[name];if(!d)return shellCache[name]=plain(name);
  if(d.plain)return shellCache[name]=patchProp(new THREE.MeshStandardMaterial({color:d.color,roughness:d.rough}));
  const m=new THREE.MeshStandardMaterial({map:tex(name+'_diff',true),normalMap:tex(name+'_nor',false),roughnessMap:tex(name+'_arm',false),metalness:0,roughness:1});m.normalScale.setScalar(d.ns??1);
  const un={tNz:{value:noiseTex()},tMask:{value:tex('masks',false,{wrap:false,flip:false})},tLight:{value:tex('light',false,{wrap:false,flip:false})},uD:{value:new THREE.Vector4(d.mould,d.wet,d.peel,1/d.size)}};
  if(d.under){un.tUD={value:tex(d.under+'_diff',true)};un.tUN={value:tex(d.under+'_nor',false)}}
  m.onBeforeCompile=s=>{common(s);Object.assign(s.uniforms,un);
    s.vertexShader=s.vertexShader.replace('#include <common>','#include <common>\nattribute vec2 uv1;varying vec2 vLm;varying vec3 vWp;').replace('#include <begin_vertex>','#include <begin_vertex>\nvLm=vec2(uv1.x,uv1.y);vWp=(modelMatrix*vec4(position,1.)).xyz;');
    s.fragmentShader=s.fragmentShader.replace('#include <common>',`#include <common>
${PARS}uniform sampler2D tMask,tLight;uniform vec4 uD;varying vec2 vLm;varying vec3 vWp;${d.under?'uniform sampler2D tUD,tUN;':''}
float gAo,gPeel,gMould,gWet,gLip;
uniform sampler2D tNz;float sp(vec2 p){vec2 i=floor(p),f=p-i;f=f*f*(3.-2.*f);return textureLod(tNz,(i+f+.5)/256.,0.).r;}`)
    .replace('#include <map_fragment>',`vec2 mu=vMapUv*uD.w;vec4 tc=texture2D(map,mu);
  vec3 mk=texture2D(tMask,vLm).rgb;gAo=mk.r;float dt=dot(tc.rgb,vec3(.4));
  vec2 pc=vMapUv;float fine=sp(pc*34.)*.6+sp(pc*91.)*.4;
  gPeel=0.;gLip=0.;
  ${d.under?`{float th=mix(1.05,.52,uD.z);float e=mk.g+(fine-.5)*.055+(dt-.5)*.05+(1.-gAo)*.10;gPeel=smoothstep(th,th+.012,e);gLip=smoothstep(th-.030,th,e)*(1.-gPeel);
   vec2 ux=dFdx(vMapUv)*.46,uy=dFdy(vMapUv)*.46;if(gPeel>.002){vec3 ud=textureGrad(tUD,vMapUv*.46,ux,uy).rgb;float sh=1.-.65*smoothstep(th+.05,th,e)*gPeel;tc.rgb=mix(tc.rgb*(1.-.30*gLip),ud*sh*${d.edge?'.82':'.9'},gPeel);}else tc.rgb*=1.-.30*gLip;}`:''}
  // mould: colonies of specks that merge where it is damp, dark and high up in the corners
  float damp=(1.-gAo)*1.25+(mk.b-.45)*1.1+(mk.g-.5)*.7;float mo=clamp(damp*uD.x*1.35-.10,0.,1.);
  float col=sp(pc*13.)*.45+sp(pc*37.)*.33+sp(pc*110.)*.22;gMould=smoothstep(1.-mo*.92,1.-mo*.92+.16,col+.12*mo)*smoothstep(.02,.25,mo);
  gWet=smoothstep(.60,.82,mk.b+(fine-.5)*.10+(1.-gAo)*.15)*uD.y;
  tc.rgb*=mix(vec3(1.),vec3(.52,.44,.33),clamp(gWet*.75+smoothstep(.35,.9,mo)*.5,0.,1.));
  tc.rgb=mix(tc.rgb,vec3(.018,.020,.015),gMould*.88);
  tc.rgb*=.55+.45*smoothstep(.0,.75,gAo);diffuseColor*=tc;`)
    .replace('#include <roughnessmap_fragment>',`float roughnessFactor=texture2D(roughnessMap,mu).g;roughnessFactor=mix(roughnessFactor,.9,max(gPeel,gMould*.7));roughnessFactor=mix(roughnessFactor,.16+.25*fine,gWet*(1.-gMould*.6));`)
    .replace('#include <normal_fragment_maps>',`vec3 mapN=texture2D(normalMap,mu).xyz*2.-1.;${d.under?'{vec2 ux=dFdx(vMapUv)*.46,uy=dFdy(vMapUv)*.46;if(gPeel>.002)mapN=mix(mapN,textureGrad(tUN,vMapUv*.46,ux,uy).xyz*2.-1.,gPeel);}':''}mapN.xy*=normalScale;
  {vec3 q0=dFdx(-vViewPosition),q1=dFdy(-vViewPosition);float hh=gLip*.0035-gPeel*.004;vec2 dh=vec2(dFdx(hh),dFdy(hh));vec3 r1=cross(q1,normal),r2=cross(normal,q0);float det=dot(q0,r1);
   normal=normalize(tbn*mapN);vec3 g=sign(det)*(dh.x*r1+dh.y*r2);vec3 nn=abs(det)*normal-g;normal=normalize(mix(normal,normalize(nn),${d.under?'.8':'0.'}));}`)
    .replace('#include <lights_fragment_end>',`#include <lights_fragment_end>
  float aoD=mix(.22,1.,smoothstep(.0,.85,gAo));reflectedLight.directDiffuse*=aoD;reflectedLight.directSpecular*=aoD;
  {vec3 li=texture2D(tLight,vLm).rgb;reflectedLight.indirectDiffuse+=diffuseColor.rgb*li*li*4.*uMoon;}
  ${FILL('gAo')}`);
    if(!s.fragmentShader.includes('vMapUv*uD.w'))console.error('shell patch failed');
  };
  m.customProgramCacheKey=()=>'shell'+(d.under?1:0)+(d.edge?1:0);return shellCache[name]=m;
}
export function vcol(name){const k='vc_'+name;if(plainCache[k])return plainCache[k];const m=asPlain(PLAIN[name]);m.vertexColors=true;return plainCache[k]=m}
const plainCache={};
export function plain(name){
  if(plainCache[name])return plainCache[name];const d=PLAIN[name];if(!d){if(SURF[name]&&!SURF[name].plain)return plainCache[name]=asPlain({set:name,size:SURF[name].size});console.warn('material?',name);return plainCache[name]=asPlain({color:0x777777,rough:.8})}
  return plainCache[name]=asPlain(d);
}
/** creases in worn cloth, from noise in the rest pose so they stay put when the body moves */
function folds(m,k){
  const f=m.onBeforeCompile;m.onBeforeCompile=s=>{f(s);
    s.vertexShader=s.vertexShader.replace('#include <common>','#include <common>\nvarying vec3 vRest;').replace('#include <begin_vertex>','#include <begin_vertex>\nvRest=position;');
    s.fragmentShader=s.fragmentShader.replace('#include <common>',`#include <common>
varying vec3 vRest;float h3(vec3 p){return fract(sin(dot(p,vec3(127.1,311.7,74.7)))*43758.5453);}
float n3(vec3 p){vec3 i=floor(p),f=fract(p);f=f*f*(3.-2.*f);vec2 e=vec2(0,1);return mix(mix(mix(h3(i),h3(i+e.yxx),f.x),mix(h3(i+e.xyx),h3(i+e.yyx),f.x),f.y),mix(mix(h3(i+e.xxy),h3(i+e.yxy),f.x),mix(h3(i+e.xyy),h3(i+e.yyy),f.x),f.y),f.z);}
float fold(vec3 p){vec3 w=p+.05*vec3(n3(p*9.),n3(p*9.+7.),n3(p*9.+3.));float a=abs(n3(w*vec3(9.,17.,9.))*2.-1.),b=abs(n3(w*vec3(21.,34.,21.)+5.)*2.-1.);return a*.7+b*.3;}`)
    .replace('#include <normal_fragment_maps>',`#include <normal_fragment_maps>
{float hh=fold(vRest);vec3 q0=dFdx(-vViewPosition),q1=dFdy(-vViewPosition);vec2 dh=vec2(dFdx(hh),dFdy(hh))*${(.022*k).toFixed(4)};vec3 r1=cross(q1,normal),r2=cross(normal,q0);float det=dot(q0,r1);normal=normalize(abs(det)*normal-sign(det)*(dh.x*r1+dh.y*r2));diffuseColor.rgb*=.45+.75*smoothstep(0.,.55,hh);}`)};
  m.customProgramCacheKey=()=>'folds'+k;
}
function asPlain(d){
  const o={color:d.color??0xffffff,roughness:d.rough??1,metalness:d.metal??0,side:d.ds?THREE.DoubleSide:THREE.FrontSide};
  if(d.set){for(const[k,n,s]of[['map','_diff',1],['normalMap','_nor',0],['roughnessMap','_arm',0]]){const t=tl.load(`assets/tex/${d.set}${n}.${n==='_nor'?'jpg':'webp'}`);t.wrapS=t.wrapT=THREE.RepeatWrapping;t.colorSpace=s?THREE.SRGBColorSpace:THREE.NoColorSpace;t.repeat.setScalar(1/d.size);t.anisotropy=4;o[k]=t}}
  if(d.op){o.transparent=true;o.opacity=d.op}
  const mm=new THREE.MeshStandardMaterial(o);if(d.ns)mm.normalScale.setScalar(d.ns);patchProp(mm);if(d.folds)folds(mm,d.folds);return mm;
}
