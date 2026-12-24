// What frames the story: the intro (1979, 1998, an envelope, a front door) and the start screen once he has got out.
import * as THREE from 'three';
import {plain,patchProp} from './mats.js';
import {tr} from './idioma.js';
const V=(x=0,y=0,z=0)=>new THREE.Vector3(x,y,z),PI=Math.PI,cl=(x,a=0,b=1)=>Math.max(a,Math.min(b,x)),sm=(a,b,x)=>{x=cl((x-a)/(b-a));return x*x*(3-2*x)},wrap=a=>Math.atan2(Math.sin(a),Math.cos(a)),pad=n=>String(Math.floor(n)).padStart(2,'0');
const nz=t=>.6*Math.sin(t*1.13+.4)+.4*Math.sin(t*2.71+1.9);

/** the envelope, the key and the tape, on a table */
export function still(g){const w=g.world,G=g.set0=new THREE.Group();G.position.set(0,.75,9);
  const T=new THREE.Mesh(new THREE.BoxGeometry(2.4,.04,1.8),plain('madera_osc'));T.position.y=-.021;T.receiveShadow=true;const uv=T.geometry.attributes.uv;for(let i=0;i<uv.count;i++)uv.setXY(i,uv.getX(i)*2.4,uv.getY(i)*1.8);G.add(T);
  const d=w.decal('tapete',1.0,1.0);d.rotation.x=-PI/2;d.position.set(-.34,.002,-.30);G.add(d);
  const geo=new THREE.PlaneGeometry(.27,.19,40,28),p=geo.attributes.position;for(let i=0;i<p.count;i++){const x=p.getX(i)/.135,y=p.getY(i)/.095;p.setZ(i,.013*(1-Math.pow(Math.abs(x),5))*(1-Math.pow(Math.abs(y),5))+.0016*Math.sin(x*7+y*3)*Math.sin(y*6-x*2)*(1-x*x)*(1-y*y))}geo.computeVertexNormals();
  const tx=new THREE.TextureLoader().load('assets/dec/sobre.webp');tx.colorSpace=THREE.SRGBColorSpace;tx.anisotropy=8;const E=new THREE.Mesh(geo,patchProp(new THREE.MeshStandardMaterial({map:tx,roughness:.9,alphaTest:.5})));E.rotation.set(-PI/2,0,.10);E.position.set(-.03,.002,-.035);E.castShadow=E.receiveShadow=true;G.add(E);
  const K=w.make('cinta');K.position.set(.035,.016,.055);K.rotation.y=-.16;G.add(K);const l=w.decal('et6g',.070,.0260);l.rotation.x=-PI/2;l.position.set(0,.0157,-.002);K.add(l);
  const q=w.named.llave.clone();q.position.set(0,0,0);q.rotation.set(0,0,0);q.visible=true;const b=new THREE.Box3().setFromObject(q),H=new THREE.Group(),z=b.getSize(V()),m=b.getCenter(V());q.position.sub(m);H.add(q);if(z.y>=z.x&&z.y>=z.z)H.rotation.set(-PI/2,0,1.9);H.position.set(-.075,.030,-.090);G.add(H);
  G.visible=false;w.scene.add(G);
  const mk=g.marks=w.decal('marcas',.967,2.9);mk.rotation.y=PI/2;mk.position.set(1.116,1.45,-17.45);mk.visible=false;w.scene.add(mk);
  // the wall on the street side of the front door
  const S=g.front=new THREE.Group(),W=plain('cal'),P=(sx,sy,x,y,z=.452,mat=W,rx=0)=>{const o=new THREE.Mesh(new THREE.PlaneGeometry(sx,sy),mat);const a=o.geometry.attributes.uv;for(let i=0;i<a.count;i++)a.setXY(i,a.getX(i)*sx+x,a.getY(i)*sy+y);o.position.set(x,y,z);o.rotation.x=rx;o.receiveShadow=true;S.add(o);return o};
  P(3,4.4,-2.265,2.2);P(3,4.4,2.265,2.2);P(1.56,1.9,0,3.345);P(8,5,0,-.02,2.95,plain('piedra'),-PI/2);S.visible=false;w.scene.add(S)}
const table=lines=>({own:1,deg:.25,quiet:1,shake:.25,
  in(g){g.set0.visible=true;g.lastRoom='zaguan';g.cl.dim=.955;g.tsnd('papel',.5)},
  k:[[0,-.015,1.44,9.19,.02,-1.30,30],[lines,-.005,1.385,9.175,.02,-1.32,28]],d:lines});
const say=(t,L)=>{for(const[a,b,s]of L)if(t>a&&t<b)return{text:tr(s),a:Math.min(1,(t-a)*2.2,(b-t)*2.2)};return{hide:1}};
const dani=(t,h,m,s)=>({hide:0,ty:.74,dot:t%1<.6?1:0,tc:'00:'+pad(m%60)+':'+pad(s+t),bat:h<5?1:3,sp:0,date:h<5?'01/11/1998':'31/10/1998',time:pad(h)+':'+pad(m)+':'+pad(s+t)});
export const INTRO={date:'',at:[0,0,0],skip:1,shots:[
  // 1979: what was done to her. Pictures of the house, a lullaby. What she did then he has to find out by himself
  {quiet:1,shake:.3,deg:.3,d:7.8,k:[[0,2.30,.92,-17.42,PI/2,.0,42],[1.8,2.30,.95,-17.42,PI/2,.0,42],[5.6,2.30,2.05,-17.46,PI/2,.05,42],[7.8,2.30,2.45,-17.46,PI/2,.16,44]],
    in(g){g.marks.visible=true;g.au.loop('estatica','estatica',.03);g.au.loop('nana','nana',.32,{tape:true})},
    out(g){g.marks.visible=false},osd:t=>say(t,[[.7,7.3,'1979. En esta casa vivía una niña\nque no dejaba de crecer.']])},
  {quiet:1,shake:.3,deg:.3,d:5.2,k:[[0,3.05,1.95,-18.75,PI,-.80,44],[5.2,3.05,1.80,-18.45,PI,-.86,42]],
    on(t,g){if(g.once('a',t>2.6))g.tsnd('mueble',.35)},osd:t=>say(t,[[.4,4.8,'Sus padres la ataron a la cama.']])},
  {quiet:1,shake:.3,deg:.3,d:7.6,k:[[0,-5.5,1.22,-11.85,0,-.05,42],[7.6,-5.5,1.12,-12.75,0,-.04,42]],
    on(t,g){if(g.once('n',t>2.9))g.au.unloop('nana',.02);const D=g.world.doors.bodega,T=[3.5,4.15,4.8,6.7];let j=0;T.forEach((q,i)=>{if(g.once('g'+i,t>q))g.tsnd('golpe'+i%3,i===3?1:.5+.12*i);if(t>q)j+=(i===3?.030:.010)*Math.exp(-(t-q)*9)*Math.cos((t-q)*46)});D.pivot.rotation.y=D.base+j;if(g.once('z',t>7.0))g.glitch(.7)},
    osd:t=>say(t,[[.4,3.3,'Luego la encerraron en la bodega.'],[4.9,7.3,'Nadie volvió a ver a la familia.']])},
  // 1998: Dani walks in, and then the camera is on the floor
  {shake:1.1,deg:.8,d:5.0,k:[[0,.05,1.56,-.9,.05,-.05],[2.6,.0,1.56,-3.5,-.02,-.04],[5.0,.0,1.56,-6.0,.06,-.05]],in(g){g.tloop('jadeo_d',.16)},
    osd:t=>({...say(t,[[.4,4.7,'En 1998, Dani entró con una cámara.']]),...dani(t,22,51,8)})},
  {shake:.05,deg:.9,d:6.6,roll:()=>1.22,k:[[0,-.30,.16,-4.6,-.05,.10,58],[6.6,-.30,.16,-4.6,-.05,.10,58]],
    on(t,g){for(let i=0;i<3;i++)if(g.once('r'+i,t>.9+i*1.5))g.tsnd('arrastre'+i,.8-.24*i);if(g.once('p',t>5.6)){g.tsnd('portazo',.35)}},
    osd:t=>({...say(t,[[.7,6.2,'Tampoco volvió a salir.\nNadie la ha buscado más que tú.']]),...dani(t,3,14,40)})},
  Object.assign(table(11.0),{osd:t=>say(t,[[.5,3.9,'Hace una semana te llegó un sobre\nsin remitente.'],[4.1,7.2,'Dentro había una llave y una cinta virgen.'],[7.4,10.7,'La etiqueta está escrita\ncon la letra de Dani.']])}),
  // the street, then the door. From here on it is his own camera
  {own:1,shake:.9,deg:.12,d:11.2,k:[[0,.25,1.60,3.7,.10,.06],[1.2,.18,1.57,3.0,.03,.02],[3.2,.10,1.56,1.62,-.02,-.05],[4.1,.10,1.52,1.55,-.05,-.30],[6.1,.10,1.52,1.55,-.04,-.26],[7.0,.04,1.56,1.62,.0,-.04],[8.9,.0,1.56,1.45,.0,-.03],[11.2,.0,1.56,-.75,.0,-.02]],
    in(g){g.set0.visible=false;g.front.visible=true;g.cl.dim=0;g.moon.intensity=1.1;g.lastRoom='zaguan';g.world.doors.portalA.speed=g.world.doors.portalB.speed=.85;g.tloop('viento',.45)},
    on(t,g){if(g.once('a',t>4.3))g.tsnd('llaves',.6);if(g.once('b',t>5.2))g.tsnd('llave',.9);if(g.once('c',t>6.3)){g.world.setDoor('portalA',true);g.world.setDoor('portalB',true);g.tsnd('puerta_lenta',.9)}if(g.once('d',t>8.2))g.tsnd('crujido2',.4)},
    osd:(t,g)=>({dot:g.T%1<.6?1:0,tc:'00:00:'+pad(t),bat:3,sp:0,nv:1,date:'02/11/2001',time:'02:46:'+pad(48+t)})}],
  end(g){g.clock=0;g.enter(true)}};
/** the start screen of someone who has finished it: she comes and goes at the end of the hallway */
export function visitor(g,dt){const T=g.T,on=g.done&&!g.dev.calm&&(T%26>9&&T%26<20);if(on!==!!g.vz){g.vz=on;g.vg=.45;if(on){g.stage(.10,-12.6,0,{hunch:.35,tilt:.65,look:1},{rev:.07,still:1})}else g.unstage()}g.vg=Math.max(0,(g.vg||0)-dt*1.6);if(on){g.cre.update(dt,g.cam.position);g.cre.light(g.cam.position,true,14)}return g.vg}
