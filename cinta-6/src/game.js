import * as THREE from 'three';
import {Camcorder} from './camcorder.js';import {World} from './world.js';import {U,patchProp} from './mats.js';
import {Creature,Persona,cu} from './creature.js';import {Stalker} from './stalker.js';import {Nav} from './nav.js';import {Audio} from './audio.js';import {OSD} from './osd.js';import {CLIPS,sample} from './tapes.js';import {Sustos} from './sustos.js';import {Vivo} from './vivo.js';import {Pistas} from './pistas.js';import {Abrir} from './abrir.js';import {Mano} from './mano.js';import {tr,isEn} from './idioma.js';import {INTRO,still,visitor} from './cine.js';
import {Borron} from './borron.js';
const V=(x=0,y=0,z=0)=>new THREE.Vector3(x,y,z),PI=Math.PI,R=Math.random,cl=(x,a=0,b=1)=>Math.max(a,Math.min(b,x)),pad=n=>String(Math.floor(n)).padStart(2,'0'),wrap=a=>Math.atan2(Math.sin(a),Math.cos(a));
const nz=(()=>{const r=Array.from({length:512},()=>R()*2-1);return x=>{const i=Math.floor(x),f=x-i,u=f*f*(3-2*f);return r[i&511]*(1-u)+r[(i+1)&511]*u}})();
const FULL=155,CODE='274';                                       // seconds of night vision in one battery
export const HIDE={
  camilla:{room:'salon',cam:[-3.27,.44,-6.62],yaw:-PI/2,out:[-2.9,-5.9],label:'Esconderse bajo la mesa',slit:'h'},
  armario1:{room:'dorm',cam:[4.88,1.48,-8.6],yaw:PI/2,out:[4.3,-8.55],label:'Esconderse en el armario',slit:'v'},
  mesa:{room:'cocina',cam:[-3.6,.42,-10.93],yaw:PI,out:[-3.3,-10.4],label:'Esconderse bajo la mesa',slit:'h'},
  armario2:{room:'nina',cam:[3.95,1.48,-19.86],yaw:PI,out:[3.95,-19.35],label:'Esconderse en el armario',slit:'v'},
  tinaja:{room:'sotano',cam:[-7.42,-1.62,-22.6],yaw:-PI/2,out:[-7.0,-22.6],label:'Meterse en la tinaja',slit:'h'},
};
const BATS={b1:[-3.55,.752,-6.38],b2:[-4.35,.722,-11.62],b3:[.50,.765,-11.05],b4:[2.45,.012,-17.6],b5:[-2.05,-2.62,-21.95]};
const NOTES=[['nota1',-1.36,.957,-1.93,1.35],['nota2',-4.25,.756,-6.95,.4],['nota3',-3.05,.722,-11.15,.2],['nota4',4.33,.705,-4.98,2.9]];
const START=[[0,-1.0,0],[2.05,-6.0,PI],[-1.75,-7.9,0],[2.3,-19.0,.4],[-2.3,-12.6,.1],[-5.45,-20.75,0]];
export const TXT={locked:'Cerrada con llave.',front:'No se abre.',blocked:'Algo la bloquea por el otro lado.'};
const LIVE=5,CUT=21,SIDE=.52,FILL=80,LCD=.35; // tape 5: seconds before it turns out to be now, and until it cuts to the front door
export class Game{
  constructor(canvas,ui){this.ui=ui;const r=this.r=new THREE.WebGLRenderer({canvas,antialias:false,powerPreference:'high-performance'});r.shadowMap.enabled=true;r.shadowMap.type=THREE.PCFShadowMap;r.info.autoReset=false;
    this.cc=new Camcorder(r);this.cam=new THREE.PerspectiveCamera(52,4/3,.04,40);this.cam.rotation.order='YXZ';this.head=new THREE.PerspectiveCamera(52,4/3,.04,40);this.head.rotation.order='YXZ';
    this.world=new World();this.au=new Audio();this.cre=new Creature();this.man=new Persona();this.yo=new Persona('camara');this.dani=new Persona();this.mano=new Mano(this);this.osd=new OSD(this.cc);
    this.set={idioma:'es',calidad:'alta',vol:90,sens:50,luz:50,formato:'4:3',invertir:false,...JSON.parse(localStorage.getItem('cinta6.ajustes')||'{}')};
    this.mode='menu';this.keys={};this.pos=V();this.eye=V();this.vel=V();this.yaw=0;this.pitch=0;this.T=0;this.hintQ=[];this.gl=0;this.lampI=0;this.zoom=0;this.zoomT=0;this.beat={};this.msgT=0;this.dev={}}
  async load(onp){
    let a=0,b=0;const up=()=>onp((a*.8+b*.2));let tex=0;const M=THREE.DefaultLoadingManager;let busy=0;M.onStart=()=>{busy=1};M.onLoad=()=>{busy=0};
    await Promise.all([this.world.load(x=>{a=x;up()}),this.au.load(x=>{b=x;up()}),this.cre.load(),this.man.load(),this.yo.load(),this.dani.load(),this.mano.load(),document.fonts.load('40px VT323')]);
    const w=this.world;w.scene.add(this.cre.root,this.yo.root,this.man.root,this.dani.root,this.mano.root);this.yo.root.visible=this.man.root.visible=false;this.nav=new Nav(w);this.st=new Stalker(this);this.props();this.abrir=new Abrir(this);this.borron=new Borron(this,-.12);this.sus=new Sustos(this);this.vivo=new Vivo(this);this.pista=new Pistas(this);still(this);this.done=!!localStorage.getItem('cinta6.fin');
    await new Promise(r=>{let ok=0;const f=()=>{ok=busy?0:ok+1;ok>5?r():setTimeout(f,60)};f()});
    this.applySettings();this.au.occ=q=>this.occ(q);
    // compile and upload everything once so that nothing stutters later
    for(const k in w.rooms)w.rooms[k].visible=true;for(const k in w.ops)w.ops[k].group.visible=true;this.cre.root.visible=this.yo.root.visible=this.man.root.visible=this.mano.root.visible=true;w.lamp.intensity=14;w.scene.traverse(o=>{if(o.isMesh)for(const m of[].concat(o.material))for(const k of['map','normalMap','roughnessMap'])if(m[k]&&m[k].image)this.r.initTexture(m[k])});
    this.cam.position.set(0,1.5,-8);this.cam.updateMatrixWorld();w.aimLamp(this.cam);const fc=[];w.scene.traverse(o=>{if(o.isMesh&&o.frustumCulled){o.frustumCulled=false;fc.push(o)}});this.cc.p.nv=1;this.cc.render(w.scene,this.cam,.02,false);w.lamp.intensity=0;this.cc.p.nv=0;/* without the lamp every material is another program: built now, not when play begins */w.lamp.visible=false;this.cc.render(w.scene,this.cam,.02,false);w.lamp.visible=true;fc.forEach(o=>o.frustumCulled=true);this.cc.sortLayers(w.scene);this.cam.layers.enable(1);this.cre.root.visible=this.yo.root.visible=this.man.root.visible=this.mano.root.visible=false;this.sus.hide();
    this.last=performance.now();const loop=t=>{requestAnimationFrame(loop);if(t-this.last<13.5&&!this.fast)return;let dt=Math.min(.05,(t-this.last)/1000);this.last=t;this.frame(dt)};requestAnimationFrame(loop);
  }
  props(){
    const w=this.world,S=w.scene;const mk=(n,room)=>{const o=w.make(n);w.rooms[room]?.add(o)||S.add(o);return o};
    this.bats={};for(const k in BATS){const p=BATS[k],o=mk('bateria',w.roomAt(p[0],p[2]));o.position.set(...p);o.rotation.y=k.charCodeAt(1)*2.1;this.bats[k]=o}
    this.tape1=mk('cinta','dorm');this.tape1.position.set(2.16,.702,-4.80);this.tape1.rotation.y=.5;const l=w.decal('et1',.062,.0195);l.rotation.x=-PI/2;l.position.y=.0156;this.tape1.add(l);
    w.rooms.dorm.children.forEach(o=>{if(o.pr?.m==='cuna')this.cuna=o});
    this.clipProp=mk('cinta','');this.clipProp.visible=false;this.clipL={};for(const n of[2,3,4]){const l=w.decal('et'+n,.062,.0195);l.rotation.x=-PI/2;l.position.y=.0156;this.clipL[n]=l;this.clipProp.add(l)}
    this.noteM={};for(const[n,x,y,z,r]of NOTES){const o=w.decal(n,.15,.20);o.rotation.set(-PI/2,0,r);o.position.set(x,y,z);w.rooms[w.roomAt(x,z)].add(o)}
    this.sheet=new THREE.Mesh(new THREE.PlaneGeometry(.75,1),new THREE.MeshBasicMaterial({color:0xb0b0b0,depthTest:false,transparent:true}));this.sheet.renderOrder=20;this.sheet.visible=false;this.cam.add(this.sheet);S.add(this.cam);
    const doll=this.doll=new THREE.Group();const body=w.make('muneca');this.dhead=w.make('muneca_cabeza');this.dhead.position.set(0,.238,-.004);doll.add(body,this.dhead);S.add(doll);
    // slits to look through from a hiding place
    this.slits={};for(const k of['v','h']){const c=document.createElement('canvas');c.width=c.height=256;const x=c.getContext('2d');x.fillStyle='#000';x.fillRect(0,0,256,256);x.globalCompositeOperation='destination-out';x.filter='blur(5px)';x.fillStyle='#fff';if(k==='v'){x.fillRect(112,10,30,236);x.fillRect(60,40,5,170);x.fillRect(196,30,4,190)}else{x.beginPath();x.moveTo(0,120);for(let i=0;i<=16;i++)x.lineTo(i*16,112+9*Math.sin(i*1.9)+5*Math.sin(i*4.1));for(let i=16;i>=0;i--)x.lineTo(i*16,158+4*Math.sin(i*2.3));x.fill()}const m=new THREE.Mesh(new THREE.PlaneGeometry(.30,.22),new THREE.MeshBasicMaterial({map:new THREE.CanvasTexture(c),transparent:true,depthTest:false}));m.position.z=-.12;m.renderOrder=19;m.visible=false;this.cam.add(m);this.slits[k]=m}
    // the street outside, seen only when the door opens
    const c=document.createElement('canvas');c.width=512;c.height=256;const x=c.getContext('2d');let g=x.createLinearGradient(0,0,0,256);g.addColorStop(0,'#0d1626');g.addColorStop(.6,'#2a3a52');g.addColorStop(1,'#10141c');x.fillStyle=g;x.fillRect(0,0,512,256);x.fillStyle='#05070b';x.beginPath();x.moveTo(0,256);for(const[a,b]of[[0,120],[70,96],[130,128],[131,150],[210,112],[290,146],[300,90],[330,78],[352,92],[353,140],[430,108],[512,132],[512,256]])x.lineTo(a,b);x.fill();g=x.createRadialGradient(236,150,2,236,150,70);g.addColorStop(0,'#ffd08a');g.addColorStop(.08,'#c9883a');g.addColorStop(1,'rgba(120,70,20,0)');x.fillStyle=g;x.fillRect(150,70,180,180);
    const tx=new THREE.CanvasTexture(c);tx.colorSpace=THREE.SRGBColorSpace;this.street=new THREE.Mesh(new THREE.PlaneGeometry(11,5.5),new THREE.MeshBasicMaterial({map:tx}));this.street.rotation.y=PI;this.street.position.set(0,1.9,4.5);this.street.visible=false;S.add(this.street);
    this.moon=new THREE.PointLight(0x9fb8e8,0,9,1.6);this.moon.position.set(.3,1.9,1.6);S.add(this.moon);
    this.dani.slump(V(-2.35,-3,-23.75),-.9);this.dani.root.visible=false;
  }
  // ---------- settings and saving
  applySettings(){const s=this.set,a=s.formato==='16:9'?16/9:4/3;localStorage.setItem('cinta6.ajustes',JSON.stringify(s));if(this.cc.q!==s.calidad)this.cc.setQuality(s.calidad);if(Math.abs(this.cc.aspect-a)>.01)this.cc.setAspect(a);this.osd.size();this.cam.aspect=this.head.aspect=a;this.cam.updateProjectionMatrix();this.world.lamp.shadow.mapSize.setScalar(s.calidad==='baja'?512:1024);this.world.lamp.shadow.map?.dispose();this.world.lamp.shadow.map=null;this.world.dustMat.uniforms.uH.value=this.cc.H;this.au.setVol(s.vol/100);this.fit()}
  fit(){const a=this.cc.aspect,W=innerWidth,H=innerHeight,h=Math.min(H,W/a),w=h*a,d=Math.min(devicePixelRatio||1,Math.max(1,1080/h),1200/h);this.r.setPixelRatio(1);this.r.setSize(Math.round(w*d),Math.round(h*d),false);const c=this.r.domElement;c.style.width=w+'px';c.style.height=h+'px'}
  get saved(){try{const s=JSON.parse(localStorage.getItem('cinta6.partida'));return s&&s.v===1?s:null}catch(e){return null}}
  save(cp){const s=this.s;if(this.beat.end)return;if(cp){s.cp=s.tapes;s.ch=this.charge;s.sp=this.spare;s.bt=[...this.taken]}s.clock=this.clock;s.beat={...this.beat};localStorage.setItem('cinta6.partida',JSON.stringify(s))}
  newGame(intro){this.finalN=this.mercy=0;this.beat={};this.clock=0;this.s={v:1,tapes:0,cp:0,clock:0,ch:.62,sp:0,bt:[],beat:{},key:0};this.save();this.enter(true);if(intro)this.clip(0,false,INTRO)}
  resume(){this.s=this.saved;this.enter(false)}
  /** put the house and the player where the save says */
  enter(first){
    const s=this.s,b=this.beat=s.beat,w=this.world;this.clock=s.clock||0;this.taken=new Set(s.bt);this.charge=Math.max(s.ch,s.cp?.4:0);this.spare=s.sp;this.st.off();this.st.next=s.cp>=3&&b.hide?45+20*(this.mercy||0):1e9;this.au.silence();this.unstage();
    this.hidden=null;this.camOn=true;this.dead=false;this.nv=false;this.zoom=this.zoomT=0;this.wasNv=0;this.live=null;this.final=0;this.dark=null;this.code=null;this.gl=0;this.freeze=0;this.vel.set(0,0,0);this.msg='';this.msgT=0;this.hint='';this.hintQ=[];this.evT=14;
    for(const k in this.bats)this.bats[k].visible=!this.taken.has(k);if(w.named.llave)w.named.llave.visible=!s.key;
    const D=w.doors;for(const k in D){D[k].speed=2.2;w.setDoor(k,false,true)}D.dorm.locked=!b.dorm;D.gate.locked=!b.gate;D.barricada.locked=!b.barr;D.bodega.locked=!b.bod;D.portalA.locked=D.portalB.locked=true;w.padlock.visible=!b.gate;if(b.gate)w.setDoor('gate',true,true);if(b.t1&&b.s1)w.setDoor('dorm',true,true);if(s.cp>=1)w.setDoor('salon',true,true);if(b.t2&&b.gate)w.setDoor('nina',s.cp!==3,true);if(b.bod)w.setDoor('bodega',true,true);this.barricade(!!b.barr);this.openFront(!!b.live,true);this.hideNumber(false);this.vivo.reset();this.sus.reset();this.abrir.reset();
    this.dollAt(s.tapes);const[x,z,y]=START[s.cp],f=this.nav.free(x,z,.3);this.pos.set(f[0],w.floorY(f[0],f[1]),f[1]);this.yaw=y;this.pitch=0;this.bob=0;this.mode='play';this.fadeIn=first?0:.4;this.noLuz=0;this.flick=0;this.cc.p.fade=this.fadeIn;this.cc.cut();
    this.timers=[];this.onLeft=null;this.kt=0;this.zh=0;this.fig=0;this.figT=0;this.sheet.visible=false;this.slits.v.visible=this.slits.h.visible=false;this.au.muffle(false);this.cc.p.on=1;this.st.final=0;this.cre.smooth=false;this.beds();if(first){this.au.play('portazo',{pos:V(0,1.2,0),vol:1,rev:.8});this.au.play('cerrojo',{pos:V(0,1.1,0),vol:.6,delay:1.1,rev:.6});this.usedNv=0;this.hints([[7,7,'[W][A][S][D] moverse'],[25,5,'[MAYÚS] correr']])}else this.au.play('corte0',{vol:.35});
    if(s.pend)this.after(.6,()=>this.clip(s.tapes));else if(b.live&&!b.end)this.after(.3,()=>this.escape());else if(s.cp===5)this.after(.6,()=>this.startLive());else if(s.cp===3&&b.dark&&!b.hide)this.after(1,()=>this.firstHide(true));else if(s.cp===3&&!b.dark)this.armDark();
  }
  beds(){const a=this.au;a.loop('casa','casa',.42);a.loop('viento','viento',.16);a.loop('motor','motor',.035);a.loop('siseo','siseo',.05)}
  after(t,f){(this.timers??=[]).push({t,f,m:this.runId})}
  hints(l){this.hintQ=l.map(h=>({w:h[0],d:h[1],t:h[2],skip:h[3]}))}
  say(t,d=2.4){this.msg=tr(t);this.msgT=d}
  glitch(k){this.gl=Math.max(this.gl,k);if(k>.4&&this.mode!=='menu')this.au.play('corte'+(R()<.5?0:1),{vol:.28*k,tape:this.mode==='clip'})}
  occ(q){const p=this.ear||this.eye;if(Math.abs(q.y-p.y)>1.9)return{lp:360,g:.55};if(!this.nav)return{lp:2e4,g:1};if(this.nav.los(q.x,q.z,p.x,p.z,.01))return{lp:2e4,g:1};return this.nav.los(q.x,q.z,p.x,p.z,.01,false)?{lp:750,g:.6}:{lp:1300,g:.72}}
  door(k,open,sp=2.2,slam){const w=this.world,D=w.doors[k];D.speed=sp;w.setDoor(k,open);const a=D.pivot.rotation.y,p=V(D.pivot.position.x+Math.cos(a)*.5,1.1,D.pivot.position.z-Math.sin(a)*.5);if(k==='bodega')p.y=.9;this.au.play(k==='gate'?'verja':slam?'portazo':open?(sp<1.6?'puerta_lenta':'puerta_abre'):'puerta_cierra',{pos:p,vol:.85,ref:1.5,rev:.7})}
  barricade(done){const w=this.world,o=w.named.aparador,s=w.solids.find(q=>q.id==='aparador');if(!o)return;if(done){o.position.set(-1.52,.02,-11.08);o.rotation.set(0,-PI/2+.35,.16);Object.assign(s,{x0:-1.85,x1:-1.15,z0:-11.6,z1:-10.6});w.setDoor('barricada',true,true)}else{o.position.fromArray(o.userData.p);o.rotation.set(0,o.userData.r,0);Object.assign(s,{x0:-1.75,x1:-1.1,z0:-12.55,z1:-11.45})}if(w._bar!==done){w._bar=done;w.buildField()}}
  openFront(o,inst){const w=this.world;w.doors.portalA.locked=w.doors.portalB.locked=!o;w.setDoor('portalA',o,inst);w.setDoor('portalB',o,inst);w.doors.portalA.speed=w.doors.portalB.speed=.9;this.street.visible=o;this.moon.intensity=o?5:0}
  hideNumber(h){if(!this.num)this.num=this.world.rooms.pasillo.children.find(o=>o.isMesh&&Math.abs(o.position.z+20.975)<.01&&Math.abs(o.scale.x-.62)<.01);if(this.num)this.num.visible=!h}
  dollAt(n){const P=[[-1.78,.50,-4.70,.72],[-4.2,.72,-11.25,.9],[.44,.44,-6.3,-1.5],[3.0,.62,-17.6,0],[-4.9,.02,-13.2,2.2],[-4.3,-2.80,-23.3,.1]][Math.min(5,n)];this.doll.position.set(P[0],P[1],P[2]);this.doll.rotation.y=P[3]}
  // ---------- input
  bind(){
    addEventListener('keydown',e=>{if(e.repeat)return;this.keys[e.code]=1;if(this.locked)e.preventDefault();if(e.ctrlKey||e.metaKey)return;this.key(e.code)});addEventListener('keyup',e=>{this.keys[e.code]=0});addEventListener('blur',()=>{this.keys={}});
    addEventListener('mousemove',e=>{if(!this.locked||this.paused)return;let x=e.movementX,y=e.movementY;if(Math.abs(x)>400||Math.abs(y)>400)return;this.look(x,y)});
    addEventListener('wheel',e=>{if(this.locked)this.zoomT=cl(this.zoomT-Math.sign(e.deltaY)*.09)},{passive:true});addEventListener('mousedown',e=>{if(this.locked&&e.button===2)this.zoomT=1;if(this.locked&&e.button===0)this.key('KeyE')});addEventListener('mouseup',e=>{if(e.button===2)this.zoomT=0});addEventListener('contextmenu',e=>e.preventDefault());
    addEventListener('resize',()=>this.fit());
  }
  look(x,y){const k=.0021*(.25+1.5*this.set.sens/100)*(this.cam.fov/52);if(this.mode==='note'){this.noteY=cl(this.noteY+y*.0009,-.30,.30);return}if(this.mode!=='play'||this.freeze>0||this.live)return;this.yaw-=x*k;this.pitch=cl(this.pitch-y*k*(this.set.invertir?-1:1),-1.35,1.35);if(this.hidden){const h=this.hidden;this.yaw=h.yaw+cl(wrap(this.yaw-h.yaw),-.55,.55);this.pitch=cl(this.pitch,-.35,.35)}}
  key(c){
    if(this.paused||this.mode==='menu')return;
    if(c==='KeyH'&&(this.mode==='code'||this.mode==='note')){if(this.mode==='note')this.closeNote();this.mode='play';this.pista.key();return}
    if(this.mode==='clip'){if((c==='KeyE'||c==='Space'||c==='Enter')&&(this.cl.re||(this.cl.c.skip&&this.cl.T>.8)))this.endClip();return}
    if(this.mode==='note'){if(c==='KeyE'||c==='Escape')this.closeNote();return}
    if(this.mode==='code'){const m=c.match(/^(?:Digit|Numpad)(\d)$/);if(m&&this.code.length<3){this.code+=m[1];this.au.play('rueda',{vol:.4});if(this.code.length===3)this.after(.35,()=>this.tryCode())}else if(c==='Backspace')this.code=this.code.slice(0,-1);else if(c==='KeyE'||c==='KeyQ'){this.mode='play';this.clue()}return}
    if(this.mode==='caught'){if(this.over&&this.kt>2.1&&(c==='KeyE'||c==='Enter'||c==='Space'))this.again();return}
    if(this.mode!=='play'||this.dark)return;
    if(c==='KeyF'){if(this.live)return;if(!this.camOn){return}this.nv=!this.nv;this.usedNv=1;this.au.play('clic_nv',{vol:.5});this.cc.cut()}
    if(c==='KeyQ'){if(this.live||this.final)return;if(this.dead){this.say2('');return}this.power(!this.camOn)}
    if(c==='KeyR')this.swap();if(c==='KeyH')this.pista.key();
    if(c==='KeyE'){if(this.hidden){this.leaveHide();return}if(this.target){const t=this.target;t.act(t)}}
  }
  say2(){}
  power(on){this.camOn=on;this.au.play(on?'clic':'apaga',{vol:on?.5:.35});if(on){this.nv=!!this.wasNv;this.cc.cut();this.beds()}else{this.wasNv=this.nv;this.nv=false;this.offT=0;this.usedOff=1;this.au.loop('motor','motor',0,{t:.05});this.au.loop('siseo','siseo',0,{t:.05})}}
  swap(){if(this.live)return;if(this.spare>0&&(this.charge<.97)){this.spare--;this.charge=1;this.au.play('pila',{vol:.7});if(this.dead){this.dead=false;this.after(.9,()=>{if(!this.camOn)this.power(true)})}}}
  // ---------- things to use
  things(){
    const s=this.s,b=this.beat,w=this.world,rm=w.roomAt(this.pos.x,this.pos.z),L=[],P=(x,y,z,l,act,r=1.7)=>{const t={p:V(x,y,z),l,act,r};L.push(t);return t};const D=w.doors;
    for(const k of['salon','dorm','nina','barricada','bodega']){const d=D[k];if(this.final)continue;const a=d.pivot.rotation.y,x=d.pivot.position.x+Math.cos(a)*d.w*.62,z=d.pivot.position.z-Math.sin(a)*d.w*.62,open=Math.abs(d.target)>.1;
      P(x,1.05,z,open?'Cerrar':'Abrir',()=>{if(d.locked){if(k==='dorm'&&s.key){d.locked=false;b.dorm=1;this.save();this.au.play('llave',{vol:.7});this.after(1.1,()=>this.door('dorm',true));return}this.au.play('cerrada',{pos:V(x,1,z),vol:.8});this.say(k==='barricada'?TXT.blocked:TXT.locked);return}if(k==='dorm'&&!open)this.sus.silla();this.door(k,!open,open?3:2.2)},1.6);L[L.length-1].leaf=d}
    if(!b.live)P(0,1.15,.1,'Abrir',()=>{this.au.play('cerrada',{pos:V(0,1.1,.1),vol:.9});this.say(TXT.front)},1.5);
    if(!b.gate)P(.37,1.05,-9.9,'Abrir el candado',()=>{this.code='';this.mode='code'},1.5);
    if(!s.key&&rm==='cocina')P(-3.75,1.5,-9.56,'Coger la llave',()=>{s.key=1;this.mano.small(w.named.llave);w.named.llave.visible=false;this.au.play('llaves',{vol:.7});this.save();this.say('Una llave. En la etiqueta pone «Dormitorio».',3.6)},1.8);
    for(const k in this.bats)if(!this.taken.has(k)&&!(k==='b3'&&!b.gate)){const q=this.bats[k].position;if(w.roomAt(q.x,q.z)!==rm)continue;P(q.x,q.y+.02,q.z,'Coger la batería',()=>{this.taken.add(k);this.mano.small(this.bats[k]);this.bats[k].visible=false;this.spare++;this.au.play('pila',{vol:.5});if(!this.usedR){this.usedR=1;this.hints([[.4,5,'[R] cambiar batería']])}},1.8)}
    for(const[n,x,y,z]of NOTES)P(x,y,z,'Leer',()=>this.readNote(n),1.6);
    if(s.tapes===0&&rm==='dorm')P(2.16,.71,-4.8,'Coger la cinta 1',()=>this.take(1));
    this.abrir.things(P,rm);
    if(s.tapes===4)P(-5.6,-1.75,-21.5,'Sacar la cinta de la cámara',()=>this.take(5));
    if((b.dark||this.dark)&&!this.final)for(const k in HIDE){const h=HIDE[k];const q=k==='camilla'?[-3.9,.6,-6.7]:k==='mesa'?[-3.75,.6,-11.45]:h.cam;P(q[0],q[1],q[2],h.label,()=>this.hideIn(k),k==='mesa'||k==='camilla'?1.9:1.6)}
    return L;
  }
  aim(){let best=null,bs=.80;const f=V(0,0,-1).applyQuaternion(this.cam.quaternion);for(const t of this.things()){if(t.leaf){const q=t.leaf,a=q.pivot.rotation.y,c=Math.cos(a),s=-Math.sin(a),k=cl(((this.eye.x-q.pivot.position.x)*c+(this.eye.z-q.pivot.position.z)*s)/q.w,.2,.92)*q.w;t.p.x=q.pivot.position.x+c*k;t.p.z=q.pivot.position.z+s*k;const h=Math.hypot(t.p.x-this.eye.x,t.p.z-this.eye.z),fy=this.eye.y-1.56;t.p.y=cl(this.eye.y+f.y/Math.max(.2,Math.hypot(f.x,f.z))*h,fy+.6,fy+1.9)}const d=t.p.clone().sub(this.eye),l=d.length();if(l>t.r+(this.eye.y-t.p.y>.6?.45:0))continue;const c=d.dot(f)/l,s=c-l*.04+(/cinta|batería|llave|Leer|reloj|horno|pupitre/.test(t.l)?.06:0);if(c>(.80)&&s>bs-.05){bs=s;best=t}}return best}
  readNote(n){const m=this.sheet.material;m.map=this.world.tl.load(`assets/dec/${n}${isEn()?'_en':''}.webp`,()=>{m.needsUpdate=true});m.map.colorSpace=THREE.SRGBColorSpace;m.needsUpdate=true;this.sheet.visible=true;this.noteY=-.16;this.mode='note';this.au.play('papel',{vol:.6});this.noteT=0}
  closeNote(){this.sheet.visible=false;this.mode='play';this.au.play('papel1',{vol:.45})}
  tryCode(){if(this.mode!=='code')return;if(this.code===CODE){const b=this.beat;b.gate=1;this.world.padlock.visible=false;this.world.doors.gate.locked=false;this.au.play('candado',{pos:V(.37,1,-9.9),vol:.9});this.save();this.mode='play';this.after(.8,()=>this.door('gate',true,1.4))}else{this.code='';this.mode='play';this.au.play('cerrada',{vol:.6});this.clue()}}
  /** stuck at the padlock: remind him of what the tape did there */
  clue(){this.say(this.beat.t2?'En la cinta, el zoom buscaba algo al fondo del pasillo.':'Hacen falta tres cifras.',4.5);if(this.beat.t2)this.hints([[.3,7,'[F] visión nocturna   [RUEDA] zoom',()=>this.zoomT>.6]])}
  hideIn(k){this.mano.end();const h=HIDE[k];this.hidden={...h,k,lean:this.nav.free(h.out[0],h.out[1],.24)};this.back=this.pos.clone();this.pos.set(h.cam[0],h.room==='sotano'?-3:0,h.cam[2]);this.yaw=h.yaw;this.pitch=0;this.vel.set(0,0,0);this.zoomT=0;this.au.play(h.slit==='v'?'armario':'tela',{vol:.7});this.au.muffle(true);this.slits[h.slit].visible=true;this.cc.cut();if(!this.usedOff)this.hints([[.8,12,'[Q] apagar la cámara',()=>!this.camOn]])}
  leaveHide(){const h=this.hidden;this.hidden=null;const f=this.nav.free(h.out[0],h.out[1],.3);this.pos.set(f[0],this.world.floorY(...f),f[1]);this.au.muffle(false);this.slits.v.visible=this.slits.h.visible=false;this.au.play(h.slit==='v'?'armario':'tela',{vol:.6});this.cc.cut()}
  // ---------- tapes
  take(n){const s=this.s;s.tapes=n;this.mercy=0;s.pend=n<5?1:0;this.abrir.grab(n);this.save(true);this.st.off();this.au.play('tela',{vol:.35});this.au.play('cinta_mete',{vol:.8,delay:.45});this.freeze=1.6;this.after(1.5,()=>n<5?this.clip(n):this.startLive())}
  clip(n,re,def){
    const w=this.world;this.runClip={doors:Object.fromEntries(Object.entries(w.doors).map(([k,d])=>[k,[d.ang,d.target]])),doll:[this.doll.position.clone(),this.doll.rotation.y],barr:w._bar};this.sus.clip(true);this.abrir.clip(true);
    this.mode='clip';this.cl={n,re,c:def||CLIPS[n],i:-1,t:0,T:0,f:{}};this.mano.end();for(const k in this.clipL)this.clipL[k].visible=+k===n+1;this.au.silence(.1);this.st.off();for(const k of['salon','dorm','nina'])w.setDoor(k,true,true);w.setDoor('gate',n!==2,true);if(n>=2)this.dollAt(n-1);this.barricade(false);this.clipLoops={};this.au.loop('estatica','estatica',.05,{tape:true});this.au.loop('siseo','siseo',.16);this.next()}
  next(){const c=this.cl;c.sh?.out?.(this);this.yo.root.visible=false;c.i++;c.t=0;this.mano.end();this.abrir.clip(true);this.man.root.visible=false;this.clipProp.visible=false;for(const k in this.clipLoops)this.clipLoops[k].stop(.1);this.clipLoops={};const sh=c.c.shots[c.i];if(!sh){this.endClip();return}if(c.i===1&&c.n===2)this.world.setDoor('gate',true,true);c.sh=sh;c.f={};sh.in?.(this);this.cc.cut();if(c.i)this.glitch(.7);this.slits.v.visible=sh.slit==='v';this.slits.v.scale.x=1;c.dim=0;this.cuna.rotation.z=0}
  endClip(){
    this.mano.end();this.slits.v.scale.x=1;this.cuna.rotation.z=0;    const c=this.cl,w=this.world,o=this.runClip,s=this.s,b=this.beat;for(const k in this.clipLoops)this.clipLoops[k].stop(.05);this.unstage();this.man.root.visible=false;this.clipProp.visible=false;this.hideNumber(false);this.slits.v.visible=false;for(const k in o.doors){w.doors[k].ang=o.doors[k][0];w.doors[k].target=o.doors[k][1];w.doors[k].pivot.rotation.y=w.doors[k].base+w.doors[k].ang}this.set0.visible=this.front.visible=this.marks.visible=false;this.moon.intensity=b.live?5:0;if(c.c.end){this.sus.clip(false);this.abrir.clip(false);this.au.silence(.02);this.cc.p.grey=0;c.c.end(this);return}this.barricade(!!o.barr);this.doll.position.copy(o.doll[0]);this.doll.rotation.y=o.doll[1];this.au.silence(.05);this.beds();this.cc.p.grey=0;this.cc.cut();this.glitch(.8);this.mode='play';this.sus.clip(false,c.n===2&&!c.re);this.abrir.clip(false);if(c.re)return;
    s.pend=0;b['t'+c.n]=1;this.dollAt(c.n);
    if(c.n===1){w.setDoor('dorm',false,true);this.yaw=PI;this.nv=true;this.evT=22;}                      // he left it open
    if(c.n===2)this.evT=10;if(c.n===3)this.armDark();
    if(c.n===4){b.bod=1;w.doors.bodega.locked=false;this.say('Dentro de la caja hay una llave. «Bodega».',4)}
    this.save();
  }
  /** a person is carrying that camera: steps and their bob, heard and seen */
  tapeStep(c,S,C){if(!c.px||c.pi!==c.i){c.pi=c.i;c.px=C.position.clone();c.st=0;c.sn=0;return}const m=Math.hypot(C.position.x-c.px.x,C.position.z-c.px.z);c.px.copy(C.position);if(S.slit||S.roll||m>.4)return;c.st+=m;const n=Math.floor(c.st/.68);if(n!==c.sn){c.sn=n;this.tsnd((C.position.y<-.4?'tierra':'paso')+n%6,S.run?.75:.4)}C.position.y-=Math.abs(Math.sin(c.st/.68*PI))*(S.run?.06:.028);C.rotation.z+=Math.sin(c.st/.68*PI)*(S.run?.035:.008)}
  once(k,c){const f=this.cl.f;if(c&&!f[k]){f[k]=1;return true}return false}
  tsnd(n,v,rate=1){this.au.play(n,{vol:v,tape:true,rate})}
  /** Dani hides the next tape in q, from second t0 of the shot */
  hides(q,t,t0,v=1){q=this.abrir.q[q];if(t<t0)return;this.mano.hide(q,t-t0,v,this.clipProp,n=>{if(!this.once('m'+n,1))return;if(n==='abre')this.tsnd(q.snd,.6,1.5);else if(n==='deja')this.tsnd('cinta_mete',.3);else this.tsnd(q.shut,.5)})}
  tloop(n,v){const l=this.clipLoops[n];if(l)l.set(v,.05);else this.clipLoops[n]=this.au.play(n,{vol:v,tape:true,loop:true})}
  prop(n,x,y,z,r){const o=this.clipProp;o.visible=true;o.position.set(x,y,z);o.rotation.set(...r)}
  propAt(x,y,z,v){this.clipProp.position.set(x,y,z);this.clipProp.visible=v}
  stage(x,z,yaw,p,o={}){this.st.place(x,z,yaw,p);this.st.voice=false;const c=this.cre;if(o.y)c.pos.y+=o.y,c.drawPos.y+=o.y;c.rev=o.rev??null;c.spec=o.spec;c.stillK=o.still;c.hold=0;c.update(.001,this.cam.position);c.on=true}
  unstage(){this.cre.on=false;this.cre.blind=false;this.cre.vis=false;this.cre.rev=null;this.cre.root.visible=false;this.cre.kill=false}
  walk(dt,x,z,sp){const c=this.cre,dx=x-c.pos.x,dz=z-c.pos.z,d=Math.hypot(dx,dz);if(d<.03){c.speed=0;return}c.speed=sp;const m=Math.min(d,sp*dt);c.pos.x+=dx/d*m;c.pos.z+=dz/d*m}
  // ---------- beat 4: the battery dies
  armDark(){this.darkArm=0;this.st.next=1e9}
  runDark(dt){
    const d=this.dark,a=this.au;d.t+=dt;const on=(k,t)=>d.t>t&&!d[k]&&(d[k]=1);const back=q=>V(this.pos.x+Math.sin(this.yaw)*q,1.4,this.pos.z+Math.cos(this.yaw)*q),fw=q=>V(this.pos.x-Math.sin(this.yaw)*q,1.5,this.pos.z-Math.cos(this.yaw)*q);
    if(on('a',1.6))d.m=a.play('nana_rota',{pos:V(2.12,.1,-16.45),vol:.75,ref:1.2,rev:.5});
    if(on('b',5.6)){d.m?.stop(.02);a.loop('casa','casa',0,{t:.05});a.loop('viento','viento',0,{t:.05})}         // silence, on purpose
    if(on('c',7.3))a.play('tabla1',{pos:back(2.6),vol:.7});if(on('d',8.4))a.play('pie1',{pos:back(1.7),vol:.8});if(on('e',9.4))a.play('pie3',{pos:V(this.pos.x+Math.cos(this.yaw)*1.1,.1,this.pos.z-Math.sin(this.yaw)*1.1),vol:.8});
    if(on('f',10.2))a.play('pie0',{pos:fw(1.1),vol:.7});if(on('g',10.9))a.play('olfatea',{pos:fw(.9),vol:.9,ref:.8});
    if(on('h',12.5)){const f=fw(1.02);this.st.place(f.x,f.z,Math.atan2(this.pos.x-f.x,this.pos.z-f.z),{hunch:.85,tilt:1.15,look:1});this.st.mode='script';this.st.voice=false;this.cre.rev=.34;this.cre.hold=0;this.cre.update(.001,this.eye);this.camOn=true;this.nv=true;this.charge=Math.max(this.charge,.45);this.dead=false;this.cc.cut();a.play('clic_nv',{vol:.6});this.st.breathe(1)}
    if(d.h&&d.t<14.4){this.cre.jaw=cl((d.t-13.3)*1.2,0,.8);this.cre.p.tilt=1.15+.35*cl(d.t-12.9);this.st.prox=.9}
    if(on('i',13.7))a.play('aviso',{pos:fw(.9),vol:1,ref:2});
    if(on('j',14.4)){this.camOn=false;this.nv=false;this.st.off();a.play('apaga',{vol:.4});a.play('pie2',{pos:fw(1.4),vol:.8});a.play('pie5',{pos:fw(2.4),vol:.7,delay:.22});a.play('arrastre1',{pos:fw(3),vol:.6,delay:.5})}
    if(on('k',15.5)){this.camOn=true;this.nv=true;this.cc.cut();this.beds();this.dark=null;this.beat.dark=1;this.save();this.freeze=0;this.firstHide()}
  }
  firstHide(again){const w=this.world;w.setDoor('nina',true);this.hints([[.2,14,'Escóndete.',()=>this.hidden],[.3,10,'[Q] apagar la cámara',()=>!this.camOn&&this.hidden]]);if(!again)this.st.off();
    this.after((again?8:10)+3*(this.mercy||0),()=>{if(this.beat.hide||this.mode!=='play'||this.dev.calm)return;this.st.place(0,-15.2,PI);this.st.breathe();this.st.mode='come';this.st.t=0;this.st.rep=0;this.st.voice=true;this.st.aware=0});
    this.onLeft=()=>{this.onLeft=null;this.beat.hide=1;this.st.next=1e9;this.save();this.after(3.5,()=>{this.au.play('mueble',{pos:V(-1.4,.8,-12),vol:1,ref:4,rev:1});this.barricade(true);this.world.doors.barricada.locked=false;this.beat.barr=1;this.save();this.st.next=55})}}
  /** developer mode without scares: what the first hide would have left behind */
  quiet(){const b=this.beat;this.st.off();this.dark=null;this.timers=[];this.onLeft=null;this.camOn=true;this.freeze=0;b.dark=b.hide=b.barr=1;this.barricade(true);this.world.doors.barricada.locked=false;this.world.setDoor('nina',true);this.st.next=55;this.beds();this.save()}
  setDev(k,v){this.dev[k]=v;if(k==='calm'&&v&&this.s&&this.mode!=='menu'){this.vivo.hum?.h.stop(.05);this.vivo.hum=null;this.glitch(0);this.st.prox=0;if(this.dark||(this.beat.t3&&!this.beat.hide&&this.s.tapes===3))this.quiet();else if(!this.live){this.st.off();if(this.fig)this.fig=0;if(this.beat.t3)this.st.next=55}}}
  /** developer mode: the house as it is with n tapes found. 6 is the run to the door */
  goto(n){this.over=0;this.kt=0;this.ui.over(null);this.cc.p.on=1;this.live=null;if(this.mode==='clip')this.endClip();this.man.root.visible=this.clipProp.visible=false;this.cc.p.grey=0;const B=[['','key'],['dorm','t1'],['s1','t2'],['s2','pies','zoom','gate','t3'],['dark','hide','barr','s3','t4','bod'],['s4'],['live']],beat={};for(let i=1;i<=n;i++)for(const k of B[i])beat[k]=1;const t=Math.min(5,n);this.s={v:1,tapes:t,cp:t,clock:t*150,ch:1,sp:2,bt:[],beat,key:n?1:0};this.beat=beat;this.clock=this.s.clock;this.save();this.enter(n===0)}
  // ---------- beat 5: tape 5 is now
  /** tape 5: himself, now, filmed from behind. It is a recording to him: nothing he presses does anything */
  startLive(){
    const P=this.nav.path(this.pos.x,this.pos.z,0,-.4),q=P&&P.find(v=>Math.hypot(v[0]-this.pos.x,v[1]-this.pos.z)>.9)||[0,-.4],out=Math.atan2(-(q[0]-this.pos.x),-(q[1]-this.pos.z));let tu=wrap(out-this.yaw);
    this.live={t:0,yaw:this.yaw,y0:this.yaw,tu,dist:.4};this.mode='play';this.keys={};this.vel.set(0,0,0);this.pitch=0;this.nv=true;this.camOn=true;this.glitch(1);this.cc.cut();this.yo.root.visible=true;this.yo.head.set(this.pos.x,this.pos.y+1.6,this.pos.z);for(let i=0;i<40;i++)this.yo.stand(1/30,this.pos,this.yaw+PI,0);{const q=this.world.named.tripode;q?.traverse(o=>{o.castShadow=false})}if(!this.lcdT){this.lcdT=new THREE.WebGLRenderTarget(192,144,{type:THREE.HalfFloatType});this.yo.lcd.material.map=this.lcdT.texture;this.yo.lcd.material.needsUpdate=true;this.lcdC=new THREE.PerspectiveCamera(50,4/3,.05,30)}this.lcdN=0;this.au.unloop('viento');this.au.loop('tension','tension',.0)}
  runLive(dt){
    const l=this.live,a=this.au,w=this.world;l.t+=dt;const t=l.t,on=(k,s)=>t>s&&!l['_'+k]&&(l['_'+k]=1),ss=(p,q)=>{const x=cl((t-p)/(q-p));return x*x*(3-2*x)};
    if(t<CUT){
      if(on('rec',LIVE)){this.glitch(1);this.cc.cut();a.play('clic',{vol:.6})}
      // he hears it behind him, listens, and turns. The camera behind him turns too, a little late
      this.yaw=l.y0+l.tu*ss(12.4,15.2);const look=.95*(ss(8.6,9.7)-ss(11.2,12.6))*(l.tu<0?-1:1);
      const d=wrap(this.yaw-l.yaw);l.vy=(l.vy||0)+(d*7-(l.vy||0)*4.6)*dt;l.yaw+=l.vy*dt;const bx=Math.sin(l.yaw-SIDE),bz=Math.cos(l.yaw-SIDE);let m=0;while(m<1.45&&w.dist(this.pos.x+bx*(m+.08),this.pos.z+bz*(m+.08))>.10)m+=.05;l.dist+=(Math.max(.55,m)-l.dist)*Math.min(1,dt*3);
      const y=this.pos.y+1.80+.03*nz(this.T*.7);this.cam.position.set(this.pos.x+bx*l.dist,y,this.pos.z+bz*l.dist);this.cam.rotation.set(-.17+.012*nz(this.T*.9+4),l.yaw-SIDE*.72+.02*nz(this.T*.6),.05*nz(this.T*.4+9));this.cam.fov=52;
      this.yo.stand(dt,this.pos,this.yaw+PI,look);
      /* the light is his own camera's: he is a shape against what he films */this.head.position.copy(this.yo.lens).add(V(-Math.sin(this.yaw)*.15,.01,-Math.cos(this.yaw)*.15));this.head.rotation.set(-.10+.02*nz(this.T*.8),this.yaw+.02*nz(this.T*.5+3),0);this.head.updateMatrixWorld();
      a.loop('tension','tension',.30*cl((t-4)/11));if(on('a',7.2))a.loop('resp','respira',.9,{pos:V(this.pos.x+bx*.9,this.pos.y+1.7,this.pos.z+bz*.9),ref:.8});a.loops.resp?.move(V(this.pos.x+bx*.8,this.pos.y+1.7,this.pos.z+bz*.8));
      // whoever is holding it reaches round
      const k=cl((t-13.4)/7);if(k>0){const c=this.cre;if(!l.h){l.h=1;this.st.place(this.cam.position.x,this.cam.position.z,0,{hunch:.2,look:0});this.st.mode='script';this.st.voice=false;c.rev=.30;c.smooth=true}const F=V(-bx,0,-bz),S=V(bz,0,-bx);c.pos.set(this.cam.position.x+bx*.62,this.pos.y,this.cam.position.z+bz*.62);c.yaw=l.yaw+PI;const sp=.62-.44*k+.02*nz(this.T*2),at=V().copy(this.cam.position).addScaledVector(F,.42+.16*k);c.p.hand={L:at.clone().addScaledVector(S,sp).add(V(0,-.10,0)),R:at.clone().addScaledVector(S,-sp).add(V(0,-.16,0))};c.p.handDir=V(0,.35,1);c.update(dt,null)}
      if(on('b',CUT-.6)){this.glitch(1);a.play('aviso',{vol:.9})}
    }else if(t<CUT+6.4){
      if(on('c',CUT)){this.cre.smooth=false;this.st.off();a.unloop('resp',.05);a.loop('tension','tension',0,{t:.03});this.cc.cut();this.yo.root.visible=false;this.yaw=l.y0+l.tu}
      this.cam.position.set(.30,1.5,-3.4);this.cam.rotation.set(-.02+.01*nz(this.T),PI+.06,.02);this.cam.fov=52;this.head.copy(this.cam,false);
      if(on('bolt',CUT+.9))a.play('cerrojo',{pos:V(0,1.1,.1),vol:1,ref:3,free:1});
      if(on('open',CUT+2.0)){this.openFront(true);a.play('puerta_lenta',{pos:V(0,1.2,.1),vol:.9,ref:3,free:1})}
    }else{this.live=null;this.beat.live=1;this.save();this.cc.cut();this.glitch(1);this.beds();this.cam.fov=52;this.escape()}
  }
  escape(){const w=this.world;this.sus.casa();this.final=1;this.nv=true;this.camOn=true;this.dead=false;this.charge=Math.max(this.charge,.5);this.openFront(true,true);for(const k of['bodega','barricada','gate','salon'])w.setDoor(k,true,true);w.setDoor('nina',false,true);w.setDoor('dorm',false,true);
    const o=[[-3.3,-22.4],[-6.9,-23.4],[-6.6,-20.4],[-3.0,-20.6]].filter(q=>Math.hypot(q[0]-this.pos.x,q[1]-this.pos.z)>2.4).sort((a,b)=>Math.hypot(b[0]+5.5,b[1]+18.9)-Math.hypot(a[0]+5.5,a[1]+18.9))[0];
    // one word, nothing at all to hear, and then her. She screams before she runs: whoever freezes gets a second to stop freezing
    for(const k of['tension','casa','viento','goteo','latido','jadeo'])if(this.au.loops[k])this.au.loop(k,k,0,{t:.05});this.hints([[.15,3.4,'Corre.'],[1.6,4.5,'A la puerta de la calle.']]);this.evT=1e9;
    if(this.dev.calm)return;const c=this.cre;
    this.after(1.15,()=>{this.st.place(o[0],o[1],Math.atan2(this.pos.x-o[0],this.pos.z-o[1]),{hunch:.35,tilt:.9,look:1});this.st.mode='script';c.rev=.22;c.jaw=1.12;this.scr=this.au.play('grito',{pos:c.head,vol:.75,ref:5,rev:.7});this.glitch(1);this.sus.jolt(.8)});
    this.after(2.15,()=>{this.au.loop('tension','tension',.5);this.st.breathe(1);this.st.mode='chase';this.st.final=1;this.st.csp=.8;this.st.rt=0;c.rev=.16});
    // and again, much nearer, on the last stretch
    this.scr2=0;this.swN=0;this.swT=0}
  /** the last run: she gets a hand on him several times before she really has him. False when she has */
  swipe(){if(!this.final)return false;if(this.swT>0)return true;if(this.swN>=(this.finalN?3:2))return false;this.swN++;this.swT=2.2;const c=this.cre;this.st.csp=.2;this.glitch(1);this.sus.jolt(.9);this.au.play('rasca'+(this.swN%2),{pos:c.head,vol:.9,ref:1.2});this.au.play('aviso',{pos:c.head,vol:.75,ref:2});return true}
  /** out of the door: black at once, the tape comes out, and that is the game beaten */
  finish(){this.mode='end';this.timers=[];this.au.silence(.004);this.st.off();this.unstage();this.live=null;this.st.final=0;this.cc.p.fade=0;this.beat.end=1;this.s.done=1;localStorage.removeItem('cinta6.partida');localStorage.setItem('cinta6.fin','1');document.exitPointerLock?.();
    setTimeout(()=>this.au.play('cinta_saca',{vol:1}),1700);setTimeout(()=>{this.au.loop('viento','viento',.22,{t:2});this.ui.ending()},4300)}
  // ---------- caught
  caught(){if(this.mode!=='play'||this.kt)return;if(this.dev.god||this.dev.calm){this.ui.saved?.();if(!this.final&&this.st.mode!=='leave')this.st.leave();return}const c=this.cre;this.mode='caught';this.kt=.0001;if(this.final)this.finalN=(this.finalN||0)+1;else this.mercy=Math.min(3,(this.mercy||0)+1);this.timers=[];this.onLeft=null;this.slits.v.visible=this.slits.h.visible=false;this.au.silence(.02);this.au.muffle(false);this.sheet.visible=false;this.hidden=null;this.st.mode='script';this.zoom=this.zoomT=0;
    this.au.play('caza',{vol:.8});c.p={hunch:.5,tilt:.32,crawl:0,lean:0,reach:.0,look:1,hand:null};c.kill=true;c.revealK=.36;c.jaw=.15;c.vis=true;this.camOn=true;this.nv=true;this.cc.cut();this.kyaw=this.yaw;this.save()}
  runCaught(dt){this.mano.end();const t=this.kt+=dt,c=this.cre;const f=V(-Math.sin(this.kyaw),0,-Math.cos(this.kyaw));const d=.50-.17*cl(t/.16);c.jaw=cl((t-.05)*5,0,1.12);c.side=.6;
    // her head is put in front of the lens, wherever the body ends up
    c.pos.set(this.eye.x+f.x*(d+.25),this.pos.y,this.eye.z+f.z*(d+.25));c.yaw=Math.atan2(-f.x,-f.z);c.reset(c.pos.clone(),c.yaw);c.update(dt,this.eye);const off=c.head.clone();const j=t<.10||t>.62?1:.25;this.cam.position.set(off.x-f.x*(d+.17),off.y-.015,off.z-f.z*(d+.17));this.cam.rotation.set(-.02+.03*j*nz(t*30),this.kyaw+.04*j*nz(t*28+7),.09*j*nz(t*17+3));this.cam.fov=52;
    this.gl=t<.08?.6:t<.62?.10:.35+.6*cl((t-.62)*4);if(t>.92){this.cc.p.on=0;this.st.off();c.kill=false;c.side=null}if(t>1.7&&!this.over){this.over=1;this.au.play('apaga',{vol:.4});this.ui.over(this.saved?.cp||0)}}
  /** from the screen that says she got him, back to the last tape */
  again(){this.over=0;this.ui.over(null);this.kt=0;this.cc.p.on=1;this.s=this.saved;this.enter(false)}
  // ---------- one frame
  frame(dt){
    if(this.paused)return;this.T+=dt;const cc=this.cc,p=cc.p,w=this.world,a=this.au;this.r.info.reset();
    if(this.mode==='menu'||this.mode==='end'){if(this.mode==='menu')this.menuFrame(dt);else{p.fade=0;p.on=0;cc.present();}return}
    this.clock+=dt;if(this.mode!=='caught'&&this.timers){const L=this.timers;this.timers=[];for(const t of L){t.t-=dt;if(t.t<=0)t.f();else this.timers.push(t)}}
    if(this.mode==='play'||this.mode==='code'||this.mode==='note')this.play(dt);else if(this.mode==='clip')this.clipStep(dt);else if(this.mode==='caught')this.runCaught(dt);
    if(this.mode==='end')return;
    w.updateDoors(dt);const gs=this.zoom<.4;if(gs!==this.gs){this.gs=gs;w.doors.gate.pivot.traverse(o=>{o.castShadow=gs});(this.gf??=w.rooms.pasillo.children.filter(o=>Math.abs(o.position.z-w.GZ)<.001)).forEach(q=>q.traverse(o=>{o.castShadow=gs}))}this.render(dt);
  }
  play(dt){
    const w=this.world,a=this.au,s=this.s,b=this.beat,K=this.keys;this.freeze=Math.max(0,this.freeze-dt);
    // --- moving
    const can=this.mode==='play'&&!this.freeze&&!this.live&&!this.hidden&&!(this.dark&&this.dark.t>.0);let ix=(K.KeyD||K.ArrowRight?1:0)-(K.KeyA||K.ArrowLeft?1:0),iz=(K.KeyW||K.ArrowUp?1:0)-(K.KeyS||K.ArrowDown?1:0);if(!can)ix=iz=0;const run=(K.ShiftLeft||K.ShiftRight)&&iz>0;this.running=run&&(ix||iz);const l=Math.hypot(ix,iz)||1;let sp=(run?(this.final?3.05:2.6):1.38)*(iz<0?.75:1)*(1-.55*this.zoom);if(this.pos.y<-.1&&this.pos.y>-2.9)sp*=.78;if(this.live)sp=Math.min(sp,1.0);if(this.dev.fast)sp*=2.2;
    const sy=Math.sin(this.yaw),cy=Math.cos(this.yaw),tx=(ix*cy-iz*sy)/l*sp,tz=(-ix*sy-iz*cy)/l*sp,k=Math.min(1,dt*(ix||iz?7:10));this.vel.x+=(tx-this.vel.x)*k;this.vel.z+=(tz-this.vel.z)*k;const ox=this.pos.x,oz=this.pos.z;
    if(!this.hidden){this.pos.x+=this.vel.x*dt;this.pos.z+=this.vel.z*dt;w.collide(this.pos,.25);const fy=w.floorY(this.pos.x,this.pos.z);this.pos.y+=(fy-this.pos.y)*Math.min(1,dt*12)}
    const mv=Math.hypot(this.pos.x-ox,this.pos.z-oz);this.bob+=mv*(run?.78:1);const st=Math.floor(this.bob/.68);if(st!==this.stepI&&mv>0){this.stepI=st;const rm=w.roomAt(this.pos.x,this.pos.z),e=rm==='sotano'||rm==='escalera';a.play((e?'tierra':'paso')+Math.floor(R()*6),{vol:(run?.30:.15)*(e?1.2:1),pos:V(this.pos.x+(st%2?.12:-.12)*cy,this.pos.y+.05,this.pos.z),ref:1.6,rev:.45,free:1});if(!e&&R()<.05)a.play('tabla'+Math.floor(R()*3),{vol:.16,pos:V(this.pos.x,this.pos.y,this.pos.z),free:1})}
    // --- the lens
    const T=this.T,v=cl(Math.hypot(this.vel.x,this.vel.z)/1.4,0,2),ph=this.bob/.68*PI;this.zoom+=(this.zoomT-this.zoom)*Math.min(1,dt*3.2);const fov=52*Math.pow(6.2/52,this.zoom),zk=.35+.65*fov/52;
    if(this.hidden)this.eye.set(...this.hidden.cam);else this.eye.set(this.pos.x,this.pos.y+1.56-Math.abs(Math.sin(ph))*.032*v-this.abrir.duck,this.pos.z);this.eye.x+=Math.cos(this.yaw)*Math.sin(ph)*.016*v;this.eye.z-=Math.sin(this.yaw)*Math.sin(ph)*.016*v;
    if(this.live)this.runLive(dt);else{const C=this.cam,sk=(.0045+.004*v+(this.st.prox>.5?.004:0))*zk*(this.hidden?.4:1);C.position.copy(this.eye);C.rotation.set(this.pitch+sk*(nz(T*.8)+.6*nz(T*2.7+30))+.006*v*Math.sin(ph*2),this.yaw+sk*1.2*(nz(T*.7+60)+.5*nz(T*2.3+90)),.012*nz(T*.4+20)+.007*v*Math.sin(ph));C.fov=fov;this.head.copy(C,false)}
    // --- battery
    if(this.dev.power){this.charge=1;if(this.dead){this.dead=false;this.power(true)}}
    if(this.camOn&&!this.live&&!this.final&&!this.dark&&this.mode!=='note'){this.charge-=dt*(this.nv?1/FULL:1/1500);if(this.charge<=0){this.charge=0;this.dead=true;this.power(false);this.rest=0}}
    if(this.dead){this.rest+=dt;if(this.rest>7&&this.spare===0){this.charge=.09;this.dead=false}}
    if(this.mode==='note')return;
    this.target=this.mode==='play'&&!this.hidden&&!this.live&&!this.dark&&!this.freeze?this.aim():null;
    this.abrir.step(dt);this.sus.step(dt);this.vivo.step(dt);this.pista.step(dt);this.beats(dt);
    // --- her
    if(!this.live&&!this.dark){if(this.st.final&&this.st.mode==='chase'){const d=this.st.dist,v=Math.hypot(this.vel.x,this.vel.z);this.slow=v<1.2?(this.slow||0)+dt:0;const ease=1-.07*Math.min(4,this.finalN||0);/* always at his back, but only a mistake lets her have him */this.swT=Math.max(0,(this.swT||0)-dt);this.st.csp=Math.min(this.st.csp+dt*(this.swT>1.2?.5:2.2),this.swT>0&&d<.85?0:(d>5?4.5:d>3?3.8:d>2?3.05:this.slow>.9?2.6:2.1)*(d>3?1:ease))}this.st.update(dt);if(this.st.mode==='off'&&!this.dev.calm&&this.st.next<1e8&&this.mode==='play'&&!this.final){const cellar=this.pos.y<-1.5;if((this.st.next-=dt*(cellar?.0:1))<=0&&!this.st.visit())this.st.next=6}}
    if(this.mode!=='play')return;
    if(this.final&&this.st.final&&!this.scr2&&this.pos.y>-.1&&this.pos.z>-7.5&&Math.abs(this.pos.x)<1&&this.st.on){this.scr2=1;this.au.play('grito2',{pos:this.cre.head,vol:.65,ref:3,rev:.6});this.glitch(.7)}
    if(this.final&&this.pos.z>-.42&&Math.abs(this.pos.x)<.75){this.finish();return}
    // --- breathing in the dark
    a.loop('jadeo','jadeo',this.hidden?(this.st.on?.10:.05):this.st.mode==='chase'?.22:0,{t:.6});a.loop('latido','latido',this.st.prox>.35?cl((this.st.prox-.35)*.8):0,{t:.5});
  }
  beats(dt){
    const s=this.s,b=this.beat,a=this.au,w=this.world,rm=w.roomAt(this.pos.x,this.pos.z);
    // beat 3: something to read at the far end of the corridor
    if(b.t2&&!b.gate&&!this.dark){const near=this.pos.z<-7.6&&this.pos.z>-10&&Math.abs(this.pos.x)<.8;const ahead=near&&Math.abs(wrap(this.yaw))<.35;
      if(ahead&&this.zoomT<.5&&!this.hintQ.length&&!b.zoom&&(this.zh=(this.zh||0)+dt)>3){this.zh=-14;this.hints([[0,5,'[RUEDA] zoom',()=>this.zoomT>.6]])}
      if(!b.zoom){if(near&&!this.nan){this.nan=1;a.play('nana',{pos:V(1.2,.8,-19),vol:.55,ref:4,rev:1})}
        if(ahead&&this.zoomT>.25&&this.nv&&!this.fig&&!this.dev.calm){this.fig=1;this.stage(.06,-20.35,0,{hunch:.35,tilt:.65,look:1},{rev:.035,still:1});this.st.mode='script';this.st.voice=false}
        if(this.fig){this.cre.hold=1;if(this.zoom>.88&&ahead&&this.nv)this.figT=(this.figT||0)+dt;if(this.zoom>.5&&ahead&&this.nv)this.figS=(this.figS||0)+dt;/* one flinch is enough: she must never go on standing in front of the number */const seen=this.figS>.3;if(this.figT>1.5&&!this.figQ){this.figQ=1;for(const k of['casa','viento'])a.loop(k,k,0,{t:.05})}
          if(this.figT>3.6||this.figS>7||(seen&&(this.zoom<.5||this.zoomT<.3||!ahead||!this.nv))||(!near)){const saw=seen;this.unstage();this.st.off();this.fig=0;if(saw){b.zoom=1;this.glitch(1);this.st.prox=.7;this.beds();this.save();this.evT=6}this.figT=this.figS=0;this.figQ=0}}}}
    // beat 4
    if(this.dev.calm&&b.t3&&!b.hide&&s.tapes===3){this.quiet();return}
    if(b.t3&&!b.dark&&!this.dark&&s.tapes===3){this.darkArm=(this.darkArm||0)+dt;const fx=this.pos.x-Math.sin(this.yaw)*1.02,fz=this.pos.z-Math.cos(this.yaw)*1.02;if(this.darkArm>4&&rm==='nina'&&w.dist(fx,fz)>.24&&this.nav.los(this.pos.x,this.pos.z,fx,fz,.12)||this.darkArm>4&&rm!=='nina'){if(rm!=='nina'&&w.dist(fx,fz)<.24)return;this.dark={t:0};this.camOn=false;this.nv=false;this.zoomT=0;this.pitch*=.2;for(const k of['motor','siseo'])a.loop(k,k,0,{t:.04});a.play('apaga',{vol:.6});this.vel.set(0,0,0);this.hintQ=[];this.hint='';return}}
    if(this.dark)this.runDark(dt);
    // the house, settling. In the first minutes there is nothing else.
    if(!this.dark&&!this.live&&!this.final&&!this.st.on&&(this.evT-=dt)<0){const early=!b.t1;this.evT=early?11+R()*15:13+R()*20;const ang=R()*6.28,r=3.5+R()*4,q=V(this.pos.x+Math.cos(ang)*r,this.pos.y+(R()<.4?2.7:.6),this.pos.z+Math.sin(ang)*r);let n='crujido'+Math.floor(R()*6),v=.35+R()*.3;if(!early&&R()<.4){n=['golpe0','golpe1','golpe2','canica','rasca1','nudillo1','tabla0'][Math.floor(R()*7)];v=.5;if(n==='canica')q.y=this.pos.y+2.9}if(rm==='sotano'){q.y=.1;n=R()<.6?'pie'+Math.floor(R()*6):'golpe'+Math.floor(R()*3);v=1;for(let i=1;i<4&&n[0]==='p';i++)a.play('pie'+i,{pos:V(q.x+i*.6,.1,q.z),vol:1,ref:2.5,delay:i*.75})}a.play(n,{pos:q,vol:v,ref:2.2,rev:.8})}
    // the church strikes three
    if(!b.bell&&this.clock>13*60&&!this.st.on&&!this.dark){b.bell=1;for(let i=0;i<3;i++)a.play('campana',{vol:.10,rate:1,delay:i*3.4,lp:900,rev:.4})}
    // the doll looks at him when he is not looking at it
    const dx=this.doll.position.x-this.pos.x,dz=this.doll.position.z-this.pos.z;if(Math.hypot(dx,dz)<7&&Math.abs(wrap(Math.atan2(-dx,-dz)-this.yaw))>1.1){this.dhead.rotation.y=cl(wrap(Math.atan2(-dx,-dz)-this.doll.rotation.y),-1.5,1.5);this.dhead.rotation.z=.22}
    if(this.dead===false&&!this.camOn&&!this.st.on&&!this.dark&&(this.offT=(this.offT||0)+dt)>5&&!this.offH&&this.hidden&&b.dark){this.offH=1;this.lateHint='Pulsa Q para encender la cámara'}
  }
  clipStep(dt){const c=this.cl,sh=c.sh;c.t+=dt;c.T+=dt;if(c.t>=sh.d){this.next();if(this.mode!=='clip')return}const S=c.sh,o=this._o||(this._o=[]);if(S.cam){S.cam(c.t,this,dt,this.cam);this.eye.copy(this.cam.position);if(!S.lampH)this.head.copy(this.cam,false);S.on?.(c.t,this,dt);return}sample(S.k,c.t,o);const k=typeof S.shake==='function'?S.shake(c.t):S.shake??1,T=this.T,C=this.cam;C.position.set(o[0]+.012*k*nz(T*1.3),o[1]+.014*k*nz(T*1.7+8),o[2]);C.rotation.set(o[4]+k*(.010*nz(T*1.1+20)+.006*nz(T*3.3)),o[3]+k*(.014*nz(T*.9+40)+.006*nz(T*3.1+50)),(S.roll?S.roll(c.t):0)+.02*k*nz(T*.6+70));C.fov=o[5];this.tapeStep(c,S,C);this.eye.copy(C.position);this.head.copy(C,false);S.on?.(c.t,this,dt);const q=this.cre;if(q.on){if(q.stillK)q.hold=Math.max(q.hold,.0);q.update(dt,C.position)}}
  render(dt){
    const w=this.world,cc=this.cc,p=cc.p,C=this.cam,m=this.mode,clip=m==='clip',nv=clip||m==='caught'?1:this.nv||this.flick?1:0,on=clip||m==='caught'?(this.kt>.92?0:1):this.camOn?1:0;
    C.updateProjectionMatrix();C.updateMatrixWorld();this.head.updateMatrixWorld();
    const lum=.6+.8*this.set.luz/100;this.lampI+=((nv&&on?14:0)-this.lampI)*Math.min(1,dt*(nv?14:30));/* something pale right in front of the lens: the camera closes down */this.shy=(this.shy||0)+((this.mano.root.visible?.72*cl((.66-this.mano.root.position.distanceTo(C.position))/.2):0)-(this.shy||0))*Math.min(1,dt*9);w.lamp.intensity=this.lampI*(1-this.shy)*(clip?1-(this.cl.dim||0):1);w.lamp.visible=this.lampI>.02;const sh=clip?this.cl.sh:null;w.aimLamp((this.live&&this.live.t<CUT)||sh?.lampH?this.head:C);
    U.uTime.value=this.T;U.uMoon.value=nv?.25:1;U.uAmb.value.setScalar((nv?.0012:.0006)*lum);nv?U.uFill.value.set(.010,.010,.010,this.live||sh?.yo?FILL:0):U.uFill.value.set(.010*lum,.010*lum,.012*lum,1);
    w.dustMat.uniforms.uI.value=nv?.9:0;w.dust.visible=!!nv&&!sh?.quiet;w.dustMat.uniforms.uC.value.copy(C.position);w.dustMat.uniforms.uT.value=this.T;
    if(!this.live&&!sh?.yo)this.yo.root.visible=false;if(this.yo.cam)this.yo.cam.visible=this.yo.root.visible;const c=this.cre;if((this.st.on||c.on||m==='caught')&&c.vis){c.light(C.position,!!nv,this.lampI);if(clip&&c.on)c.root.visible=true}else c.root.visible=false;const calm=this.dev.calm;if(calm){c.root.visible=false;if(clip)this.man.root.visible=false}this.doll.visible=!calm;
    if(this.dev.bright){U.uAmb.value.setScalar(nv?.30:.22);w.dust.visible=false}
    const room=w.roomAt(C.position.x,C.position.z)||w.roomAt(this.pos.x,this.pos.z)||this.lastRoom||'zaguan';this.lastRoom=room;w.cull(room,this.live?null:C);this.dani.root.visible=!clip&&(room==='sotano'||room==='escalera')&&!calm;this.au.room(room==='pasillo'||room==='zaguan'?'pasillo':room==='sotano'||room==='escalera'?'bodega':'sala');
    // --- picture
    this.gl=Math.max(0,this.gl-dt*1.9);const px=clip||this.live||this.kt?0:this.st.prox,tr=Math.pow(px,1.7)*.62*(this.final?.8:1)*(.72+.45*nz(this.T*5));p.nv=nv;p.on=on;p.tear=cl(Math.max(tr,this.gl*.95,clip?.05+.10*Math.max(0,nz(this.T*1.3)):0));p.degrade=clip?sh?.deg??1:this.live?.35:cl(px*.35);p.grey=clip&&!sh?.own?1:0;p.roll=this.gl>.55?(this.gl-.55)*.9*nz(this.T*20):clip&&nz(this.T*.7)>.86?.02*nz(this.T*30):0;p.noise=1+px*.7;p.focus=this.kt?-.25:clip&&this.cl.sh?.focus?this.cl.sh.focus(this.cl.t):Math.abs(this.zoomT-this.zoom)*.9;p.lag=this.kt?.08:.38;p.zoom=52/C.fov;p.gainMax=26*(.7+.6*this.set.luz/100);if(this.dev.bright){p.noise=.25;p.tear=p.roll=0}
    this.fadeIn=Math.min(1,(this.fadeIn??1)+dt*.8);p.fade=this.fadeIn;
    // --- sound of the picture
    const a=this.au;if(!clip){a.loop('estatica','estatica',on?Math.pow(px,1.5)*.42:Math.pow(px,2)*.05,{t:.12})}
    const f=V(0,0,-1).applyQuaternion(this.live&&this.live.t<CUT?this.head.quaternion:C.quaternion),u=V(0,1,0).applyQuaternion(C.quaternion),ep=this.live?this.eye:C.position;this.ear=ep;a.ear(ep,f,u);if((this.oc=(this.oc||0)+dt)>.15){this.oc=0;for(const h of a.live)if(h.pan)a.put(h)}
    this.sinLuz(dt);this.drawOsd(dt,clip,on);
    // what his camera sees, on its own little screen
    if(this.yo.root.visible&&(this.lcdN-=dt)<0){this.lcdN=.1;const L=this.lcdC,r=this.r;L.position.copy(this.head.position);L.quaternion.copy(this.head.quaternion);L.updateMatrixWorld();this.yo.lcd.visible=false;const d=w.dust.visible;w.dust.visible=false;r.setRenderTarget(this.lcdT);r.setClearColor(0,1);r.clear();r.render(w.scene,L);w.dust.visible=d;this.yo.lcd.visible=true;this.yo.lcd.material.color.setScalar(LCD)}
    if(on)cc.render(w.scene,C,dt);w.uncull();if(!on){cc.t+=dt;cc.present();cc.cut()}
  }
  /** he does not know yet that the camera can see in the dark, and the camera tells him: its warning blinks in the viewfinder, and now and then the lamp catches by itself, dies, and he has seen what is in front of him */
  sinLuz(dt){
    const go=this.mode==='play'&&!this.usedNv&&!this.nv&&this.camOn&&!this.dead&&!this.hidden&&!this.dark&&!this.live&&!this.final&&!this.dev.bright;if(!go){this.noLuz=this.flick=0;return}
    const t=this.noLuz+=dt,k=t<3?-1:(t-3)%9,f=t<75&&(k>=0&&k<.13||k>.3&&k<.85)?1:0;if(f!==this.flick){this.flick=f;if(f){this.cc.cut();this.au.play('clic_nv',{vol:.32})}}}
  drawOsd(dt,clip,on){
    let hint='';const q=this.hintQ[0];if(q&&!clip){if(q.skip?.())this.hintQ.shift();else if(q.w>0)q.w-=dt;else{hint=tr(q.t);if((q.d-=dt)<0)this.hintQ.shift()}}if(this.msgT>0)this.msgT-=dt;
    // with the camera off there is no viewfinder: only the key he needs, barely there
    this.ui.whisper(tr(!on&&!clip&&!this.dark&&!this.kt?(this.dead?(this.spare?'R   cambiar batería':this.rest>1.5?'batería agotada':''):this.lateHint&&!this.st.on?this.lateHint:''):''));if(on)this.lateHint='';
    const s2=clip?null:2*3600+47*60+this.clock,D=clip?this.cl.c.at:null,ct=clip?D[0]*3600+D[1]*60+D[2]+this.cl.T:s2,tm=`${pad(ct/3600%24)}:${pad(ct/60%60)}:${pad(ct%60)}`;
    if(this.mode==='caught'||this.mode==='note'){this.osd.draw({hide:1});if(this.mode==='note'){this.noteT+=dt;const h=2*Math.tan(this.cam.fov*PI/360)*.5,w=h*Math.min(this.cc.aspect,4/3)*.94;this.sheet.scale.setScalar(w/.75);this.sheet.position.set(0,this.noteY*w/.75*1.0,-.5);this.sheet.rotation.z=.008*nz(this.T*.5)}return}
    if(clip&&this.cl.sh?.osd){const o=this.cl.sh.osd(this.cl.t,this);this.osd.draw(this.cl.c.skip&&this.cl.sh.quiet?{...o,hide:0,only:1,skip:this.cl.T>.8?tr('[E] o clic: saltar'):''}:this.cl.c.skip?{...o,skip:tr('[E] o clic: saltar')}:o);return}
    if(clip){this.osd.draw({play:tr('CINTA')+' '+this.cl.n,date:this.cl.c.date,time:tm,msg:this.cl.re?tr('[E] parar'):''});return}
    if(this.live&&(this.live.t<LIVE||this.live.t>=CUT)){this.osd.draw({play:tr('CINTA')+' 5',date:'02/11/2001',time:tm});return}
    const tc=this.clock;this.osd.draw({dot:this.T%1<.6?1:0,tc:`${pad(tc/3600)}:${pad(tc/60%60)}:${pad(tc%60)}`,bat:Math.ceil(this.charge*4-.12),sp:this.spare,nv:this.nv?1:0,luz:this.noLuz>1.4?(this.T%1.1<.75?2:1):0,low:this.charge<.12&&this.T%1<.5?1:0,date:'02/11/2001',time:tm,zoom:this.zoom>.03?Math.round(this.zoom*50)/50:0,code:this.mode==='code'?this.code.padEnd(3,'_').split('').join(' '):'',msg:this.mode==='code'?tr('[0]-[9] combinación   [H] pista   [E] dejarlo'):this.msgT>0?this.msg:this.hidden?tr('[E] salir'):this.target?`[E] ${tr(this.target.l)}`:'',hint});
  }
  menuFrame(dt){const w=this.world,C=this.cam,p=this.cc.p,T=this.T,vg=visitor(this,dt);C.position.set(.0,1.5,-4.1);C.rotation.set(-.03+.006*nz(T*.5),.02+(this.done?.15:0)+.01*nz(T*.4+9),.01*nz(T*.3));C.fov=50;C.updateProjectionMatrix();C.updateMatrixWorld();w.lamp.intensity=14;w.lamp.visible=true;w.aimLamp(C);U.uMoon.value=.25;U.uAmb.value.setScalar(.001);U.uFill.value.w=0;w.dust.visible=true;w.dustMat.uniforms.uI.value=.9;w.dustMat.uniforms.uC.value.copy(C.position);w.dustMat.uniforms.uT.value=T;w.cull('pasillo',C);Object.assign(p,{nv:1,on:1,tear:Math.max(vg,.04+.12*Math.max(0,nz(T*1.1))),degrade:.5,grey:0,noise:1.2,focus:.5,fade:.30,roll:0,zoom:1,gainMax:26,lag:.4});this.osd.draw({hide:1});this.cc.render(w.scene,C,dt);w.uncull()}
}
