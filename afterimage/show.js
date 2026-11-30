import * as T from 'https://cdn.jsdelivr.net/npm/three@0.160.0/build/three.module.js';
import {openCore} from './core.js';
import {makeShore} from './shore.js';
import {inkShader,vaultShader} from './volume.js';

const $=s=>document.querySelector(s);
const renderer=new T.WebGLRenderer({canvas:$('canvas'),antialias:false,alpha:false,powerPreference:'high-performance'});
const core=await openCore();
core.prepare();
const coast=makeShore(core), clock={value:0};
const camera=new T.Camera();
function pass(fragmentShader,uniforms){
  const scene=new T.Scene();
  scene.add(new T.Mesh(new T.PlaneGeometry(2,2),new T.ShaderMaterial({uniforms,vertexShader:
    'varying vec2 screen;void main(){screen=uv;gl_Position=vec4(position.xy,0,1.);}',fragmentShader})));
  return scene;
}
const pigment=new T.DataTexture(new Float32Array(core.memory.buffer,core.flow(0),176*100*4),176,100,T.RGBAFormat,T.FloatType);
pigment.needsUpdate=true;
const ink=pass(inkShader,{ink:{value:pigment}}),vault=pass(vaultShader,{clock});
const particles=new T.BufferGeometry(),count=23000;
const stars=new T.InterleavedBuffer(new Float32Array(core.memory.buffer,core.galaxy(),count*11),11);
particles.setAttribute('position',new T.InterleavedBufferAttribute(stars,3,5));
particles.setAttribute('orbit',new T.InterleavedBufferAttribute(stars,4,0));
particles.setAttribute('seed',new T.InterleavedBufferAttribute(stars,1,4));
particles.setAttribute('color',new T.InterleavedBufferAttribute(stars,3,8));
const galaxy=new T.Scene(),pointScale={value:1};
const points=new T.Points(particles,new T.ShaderMaterial({uniforms:{clock,pointScale},vertexColors:true,depthTest:false,blending:T.AdditiveBlending,transparent:true,
  vertexShader:`uniform float clock,pointScale;attribute vec4 orbit;attribute float seed;varying vec3 dye;
  void main(){
    float t=clock,a=orbit.y+t*orbit.w,r=orbit.x+5.*sin(5.*a+t);
    float flare=max(0.,1.-abs(t-8.15)*1.75),warp=1.+1.2*flare*seed;
    vec2 p=vec2(cos(a),sin(a))*r*warp;float tilt=.92+.32*sin(t*.56);
    float z=p.y*sin(tilt)+orbit.z*cos(tilt);p.y=p.y*cos(tilt)-orbit.z*sin(tilt);
    float morph=smoothstep(0.,1.,(t-7.9)*.34-seed*.35-position.x*.0009);
    p=mix(p*(480./(545.-z))*(1.1+.19*sin(t*.53)),position.xy,morph);
    p.x+=20.*sin(t*3.+orbit.y)*morph*(1.-morph);
    float scatter=smoothstep(13.1,15.8,t);
    p=p*vec2(1.+2.*scatter,1.+scatter)+scatter*vec2(155.*cos(orbit.y),112.*sin(orbit.y));
    gl_Position=vec4(p/vec2(320.,-180.),0,1);gl_PointSize=max(1.3,pointScale*(1.+seed*1.5));
    dye=color*(.3+.65*seed)*(.8+.2*cos(a+t));
  }`,fragmentShader:'varying vec3 dye;void main(){float a=max(0.,1.-2.*length(gl_PointCoord-.5));gl_FragColor=vec4(dye,a);}' }));
points.frustumCulled=false;galaxy.add(points);
const nebula=pass(`varying vec2 screen;uniform float clock;void main(){
vec2 p=(screen-.5)*vec2(640.,360.);float k=(1.-smoothstep(7.,10.,clock))*(.75+.25*cos(12.56637*clock));
float core=k*(1.5/(1.+.012*p.x*p.x+.021*p.y*p.y)+.44/(1.+.0004*p.x*p.x+1.1*p.y*p.y));
gl_FragColor=vec4(vec3(.006,.009,.028)+vec3(.06,.035,.10)*max(0.,1.-length(p)/270.)+core*vec3(1,.78,.55),1.);}`,{clock});
const chapters=['PELAGIC','CONFLUENCE','RELIQUARY','AFTERIMAGE'];
function size(){
  const bounds=$('#screen').getBoundingClientRect(),w=Math.min(1100,Math.round(bounds.width*Math.min(devicePixelRatio,1.5)));
  renderer.setSize(w,Math.round(w*9/16),false);pointScale.value=w/640;
}
function draw(t,poster=false){
  const act=Math.min(3,Math.floor(t/16)),local=t-act*16;
  clock.value=local;
  if(act===0)coast(renderer,local);
  if(act===1){core.flow(local);pigment.needsUpdate=true;renderer.render(ink,camera);}
  if(act===2)renderer.render(vault,camera);
  if(act===3){
    renderer.render(nebula,camera);renderer.autoClear=false;renderer.render(galaxy,camera);renderer.autoClear=true;
  }
  const end=act===3?.5:2.5;
  $('canvas').style.opacity=poster?1:Math.max(0,Math.min(1,local*2+.01,(16-local)*end));
  $('#chapter').textContent=chapters[act];
  $('time').textContent=(t<60?'0:':'1:')+String(Math.floor(t)%60).padStart(2,'0')+' / 1:04';
}
let current=1.7,mode='cover',audio,buffer,source,startTime=0,ticket=0;
size();draw(current,true);
new ResizeObserver(()=>{size();draw(current,mode==='cover');}).observe($('#screen'));
const worker=new Worker(new URL('./music.js',import.meta.url),{type:'module'});
const stereo=await new Promise((resolve,reject)=>{worker.onmessage=e=>resolve(e.data);worker.onerror=reject;});
worker.terminate();
$('#detail').textContent='Four scenes · 64 seconds · Three.js';
$('#start').disabled=false;
function stopSource(){
  if(source){source.onended=null;source.stop();source.disconnect();source=null;}
  cancelAnimationFrame(ticket);
}
function finish(){
  current=64;mode='cover';stopSource();$('nav').hidden=true;$('#cover').hidden=false;$('#home').hidden=false;
  $('#start').textContent='Play again';draw(1.7,true);
}
function tick(){
  if(mode!=='playing')return;
  current=Math.min(64,audio.currentTime-startTime);
  if(current>=64){finish();return;}draw(current);ticket=requestAnimationFrame(tick);
}
function play(offset){
  source=audio.createBufferSource();source.buffer=buffer;source.connect(audio.destination);
  startTime=audio.currentTime-offset;source.start(0,offset);source.onended=finish;
  mode='playing';$('#pause').textContent='Pause';tick();
}
$('#start').onclick=async()=>{
  audio??=new AudioContext();await audio.resume();
  if(!buffer){
    buffer=audio.createBuffer(2,64*32000,32000);
    for(let ch=0;ch<2;ch++){const out=buffer.getChannelData(ch);for(let i=0;i<out.length;i++)out[i]=stereo[2*i+ch]/32768;}
  }
  $('#cover').hidden=true;$('#home').hidden=true;$('nav').hidden=false;current=0;play(0);
};
function pause(){
  if(mode!=='playing')return;
  current=Math.min(64,audio.currentTime-startTime);mode='paused';stopSource();$('#pause').textContent='Resume';
}
$('#pause').onclick=async()=>{if(mode==='playing')pause();else{await audio.resume();play(current);}};
document.addEventListener('visibilitychange',()=>{if(document.hidden)pause();});
$('#full').hidden=!document.fullscreenEnabled;
$('#full').onclick=()=>document.fullscreenElement?document.exitFullscreen():document.documentElement.requestFullscreen();
