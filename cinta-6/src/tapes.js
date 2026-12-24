// Dani's tapes. Each is a list of shots: a camera path through the real house, and what was there that she did not see.
// key: [t, x, y, z, yaw, pitch, fov]   yaw 0 looks into the house, PI towards the street
import * as THREE from 'three';
const V=(x=0,y=0,z=0)=>new THREE.Vector3(x,y,z),PI=Math.PI,sm=(a,b,x)=>{x=Math.max(0,Math.min(1,(x-a)/(b-a)));return x*x*(3-2*x)};
// The rule: she is not in them, only what she does. Except once: at the end of tape 1 something crosses a doorway, too fast to be sure of it.
const whip=(g,k=1)=>{g.tsnd('respingo',.9*k)};
/** her, across the bedroom door, from the street end to the gate: a smear and nothing else, a quarter of a second */
const ZIP=.42,zip=(g,k)=>{const b=g.borron;if(k<0||k>ZIP||g.dev.calm){b.off();return}b.at(-7.1-11*k,1.25,1)};
export const CLIPS=[null,
{ // the bedroom, now. Then the camera is left running with nobody holding it, and somebody does.
  date:'31/10/1998',at:[23,12,4],shots:[
  {d:10.4,k:[[0,-1.55,1.58,-6.6,.35,-.05],[1.4,-1.75,1.58,-7.0,.02,-.02],[2.8,-1.58,1.46,-7.85,-.04,-.20],[4.0,-1.52,1.38,-8.06,-.02,-.40],[8.0,-1.50,1.36,-8.06,-.01,-.44],[9.2,-1.56,1.42,-7.95,.05,-.30],[10.4,-1.65,1.5,-7.7,.35,-.05]],
    in(g){g.unstage()},on(t,g){g.hides('reloj',t,3.2)}},
  {d:9.6,k:[[0,1.45,1.58,-8.75,-1.42,-.05],[1.7,2.05,1.58,-8.62,-1.50,-.10],[2.4,2.22,1.58,-8.50,-1.56,-.08],[3.3,2.26,1.58,-8.10,-3.10,-.10],[4.8,2.20,1.58,-7.55,-3.34,-.22],[6.8,2.08,1.52,-6.45,-3.24,-.42],[8.4,2.15,1.30,-5.70,-3.12,-.62],[9.6,2.22,1.05,-5.35,-2.95,-.40]],
    in(g){},on(t,g){if(g.once('a1',t>5.4))g.tsnd('crujido3',.35);if(g.once('a2',t>9.2))g.tsnd('golpe1',.35)}},
  {d:20.6,k:[[0,2.34,1.04,-5.10,.86,-.16],[.5,2.34,1.04,-5.10,.98,-.22],[12.4,2.34,1.04,-5.10,.98,-.22],[12.9,2.36,1.20,-5.20,.70,-.30],[13.6,2.55,1.50,-6.0,.35,-.10],[14.7,2.95,1.56,-7.7,1.15,-.06],[15.5,2.85,1.56,-8.45,1.60,-.05],[16.6,2.72,1.55,-8.52,1.63,-.05,48],[18.4,2.62,1.55,-8.56,1.62,-.04,44],[18.62,2.66,1.56,-8.55,1.66,-.02,44],[18.95,2.95,1.50,-8.45,1.40,.10,50],[19.5,3.25,1.42,-8.2,2.15,-.35,52],[20.6,3.4,1.20,-7.9,2.5,-.7,52]],shake:t=>t<12.4?.06:t<15.6?1.1:t<18.12?.45:t<18.42?3.4:2.6,
    in(g){g.tsnd('tela',.5);this.on1=0;if(!g.dev.calm){g.borron.bake(-8.7);g.borron.at(0,1,0)}},
    on(t,g){for(let i=0;i<6;i++)if(g.once('p'+i,t>.7+i*.52))g.tsnd('paso'+i,.62*Math.pow(.66,i));
      // Dani leaves it running and goes to look at something. The empty cot rocks, as if a hand were on it, and is stopped short
      const r=t<10?.075*sm(6.6,8.2,t)*Math.sin((t-6.6)*3.1):0;g.cuna.rotation.z=r;for(let i=0;i<4;i++)if(g.once('m'+i,t>7.1+i*1.0))g.tsnd('tabla'+i%3,.22);if(g.once('c0',t>10))g.tsnd('golpe1',.4);
      // she comes back for it, turns to the door she left open, and holds her breath
      for(let i=0;i<4;i++)if(g.once('v'+i,t>10.7+i*.42))g.tsnd('paso'+(i+1),.30+.12*i);if(g.once('c1',t>12.4))g.tsnd('tela',.7);if(g.once('c2',t>13.0))g.tloop('jadeo_d',.4);if(g.once('c3',t>14.4))g.tsnd('crujido3',.6);if(g.once('c4',t>16.4))g.tloop('jadeo_d',0);
      zip(g,t-18.1);if(g.once('c5',t>17.98))g.au.play('grito_cuerdas',{vol:1.25,rate:1,rev:.35});if(g.once('c5b',t>18.40))g.glitch(.75)
      if(g.once('c6',t>18.5))whip(g,1.1);if(g.once('c7',t>19.0))g.tloop('panico',.5);if(g.once('c8',t>20.35)){g.glitch(1);g.cl.dim=.98}},
    out(g){g.borron.off();g.unstage()}}]},
{ // through the gate to the girl's room. She hears the gate close behind her. Nobody is there.
  date:'31/10/1998',at:[23,41,5],shots:[
  {d:8.5,focus:t=>1.5*sm(4.7,5.6,t)-.35*sm(7.2,8.3,t),k:[[0,.05,1.56,-7.2,.05,-.05],[2.2,.0,1.56,-8.9,.0,-.10],[3.4,.0,1.5,-9.25,.02,-.42],[4.6,.0,1.54,-9.2,.0,.0,50],[6.4,.0,1.54,-9.2,.0,-.005,13],[8.5,.0,1.54,-9.2,-.004,-.012,8]],
    in(g){g.unstage()},on(t,g){if(g.once('a',t>3))g.tsnd('candado',.4);if(t>6.6&&Math.random()<.10)g.glitch(.25);if(g.once('b',t>7.9))g.glitch(1)}},
  {d:12.4,shake:t=>t<4.2?1:2.1,k:[[0,.0,1.56,-10.6,.05,-.04],[2.2,.0,1.56,-11.9,.20,-.05],[3.6,-.05,1.56,-12.7,.30,-.06],[4.3,-.10,1.56,-12.9,.25,-.05],[4.6,-.10,1.57,-12.95,.12,-.02],[5.03,-.10,1.57,-12.95,-.13,-.02],[5.5,-.08,1.56,-12.95,-2.95,.0],[5.9,-.08,1.56,-12.9,-3.20,-.06],[7.4,-.05,1.56,-12.95,-3.10,-.08,46],[8.4,-.05,1.56,-13.0,-3.05,-.08],[9.1,.0,1.56,-13.4,-.30,-.05],[10.6,.05,1.56,-16.6,-.10,-.06],[12.4,.45,1.56,-18.7,-1.1,-.10]],
    in(g){g.world.doors.gate.speed=1.5},on(t,g){if(g.once('c',t>4.25))g.tsnd('nudillo1',.9);if(g.once('g0',t>6.2)){g.world.setDoor('gate',false);g.tsnd('verja',.7)}if(g.once('g1',t>8.0))g.tsnd('candado',.6);if(g.once('c2',t>4.6)){whip(g);g.tloop('jadeo_d',.45)}if(g.once('e',t>9.0))g.tsnd('tabla1',.5)}},
  {d:10.6,shake:t=>t<7.4?1.0:2.2,k:[[0,1.5,1.58,-19.0,-1.2,-.1],[1.5,2.2,1.55,-19.2,.0,-.2],[2.6,2.0,1.45,-19.42,.35,-.66],[7.3,1.98,1.42,-19.42,.32,-.72],[7.8,2.15,1.52,-19.3,1.45,-.05],[8.7,2.3,1.55,-19.1,1.35,-.05],[9.4,2.65,1.55,-18.85,.60,-.20],[10.6,3.2,1.5,-19.1,.15,-.12]],
    in(g){g.tloop('jadeo_d',.35)},on(t,g){g.hides('pupitre',t,2.2,1.05);if(g.once('f',t>7.2)){g.tsnd('puerta_cierra',.7);whip(g)}if(g.once('g',t>8.7))g.tloop('panico',.4)}}]},
{ // the wardrobe; then the kitchen
  date:'01/11/1998',at:[0,26,31],shots:[
  {d:15.5,slit:'v',shake:t=>t<4.2?.75:t<8.6?.22:t<14?.6:3,k:[[0,3.95,1.42,-19.86,2.95,-.18],[5,3.95,1.42,-19.86,3.05,-.22],[8,3.95,1.42,-19.86,3.12,-.24],[13,3.95,1.42,-19.86,3.14,-.20],[15.5,3.95,1.42,-19.84,3.14,-.18]],
    in(g){g.tloop('panico',.38)},
    on(t,g){[1.2,2.0,2.7,3.5,4.2].forEach((s,i)=>{if(g.once('p'+i,t>s))g.tsnd('pie'+i,.35+.16*i)});
      if(g.once('q',t>4.6))g.tloop('panico',0);                                  // Dani stops breathing when the other one stops
      // something stands against the crack, and the door is tried, gently
      g.cl.dim=1*(sm(5.3,5.9,t)-sm(10.5,11.0,t));if(g.once('o',t>6.6))g.tsnd('olfatea',.9);if(g.once('a',t>8.6))g.tsnd('nudillo2',.8);const h=sm(11.2,12.0,t)-sm(12.5,13.1,t);g.slits.v.scale.x=1+.5*h;if(g.once('h',t>11.2))g.tsnd('crujido2',.8);if(g.once('u',t>12.9))g.tsnd('arrastre0',.6);
      if(g.once('r',t>14.0)){g.tsnd('rasca0',1);g.tsnd('golpe1',.8);whip(g,1.1)}if(g.once('b',t>15))g.glitch(1)}},
  {d:12.0,run:1,k:[[0,-2.6,1.5,-9.75,.1,-.1],[1.0,-2.35,1.5,-10.8,-.05,-.12],[2.0,-2.1,1.45,-12.3,.02,-.35],[2.9,-2.02,1.16,-12.52,.0,-.56],[7.2,-2.02,1.12,-12.52,.0,-.58],[7.7,-2.15,1.42,-12.5,1.2,-.1],[8.2,-2.3,1.5,-12.5,3.0,-.02],[9.8,-2.4,1.5,-12.6,3.08,-.03],[12.0,-2.45,1.45,-12.95,3.02,-.05]],shake:2.3,
    in(g){g.unstage();g.tloop('panico',.5);g.tsnd('cuentas',.7)},on(t,g){g.hides('horno',t,2.3,1.08);
      if(g.once('d',t>7.15)){g.tsnd('cuentas',1);whip(g);g.tloop('panico',0)}                                     // the beads are still moving. Nobody there.
      const o=g.world.cortina;o.rotation.x=t>7.1?.13*Math.exp(-(t-7.1)*.42)*Math.sin((t-7.1)*5.2):0;if(g.once('f',t>10.2))g.tsnd('tabla0',.9);if(g.once('e',t>11.5)){whip(g);g.glitch(1)}if(t>11.9)o.rotation.x=0}}]},
{ // the cellar
  date:'01/11/1998',at:[1,3,12],shots:[
  {d:7,shake:1.5,k:[[0,-4.9,1.55,-12.9,.25,-.1],[1.6,-5.4,1.55,-13.55,.0,-.12],[3,-5.5,1.45,-14.9,.0,-.35],[5,-5.5,-.05,-16.7,.0,-.35],[7,-5.5,-1.4,-18.7,.0,-.15]],
    in(g){g.unstage();g.world.setDoor('bodega',true,true);g.tsnd('puerta_lenta',.5);g.tloop('jadeo_d',.35)},on(t,g){}},
  {d:12.2,shake:t=>t<6.6?1.3:t<8.1?.7:4,k:[[0,-5.5,-1.42,-19.6,-.05,-.16],[2,-5.35,-1.42,-20.1,-.22,-.20],[4,-5.05,-1.42,-20.5,-.24,-.27],[6.6,-5.0,-1.43,-20.6,-.23,-.29,38],[8.1,-5.0,-1.43,-20.55,-.23,-.25,38],[8.35,-5.0,-1.36,-20.4,-.1,-.1],[8.8,-5.05,-1.42,-20.15,2.6,-.05],[9.3,-4.95,-1.7,-20.0,3.0,.1],[9.6,-4.8,-2.55,-20.5,4.4,.5],[9.85,-4.72,-2.86,-21.0,6.2,.1],[12.2,-4.72,-2.88,-21.0,6.5,.05]],roll:t=>1.45*sm(9.3,9.8,t),
    in(g){g.tloop('jadeo_d',.35)},
    on(t,g){if(g.once('n',t>1))g.tsnd('nana_rota',.35);
      if(g.once('m',t>5.6))g.tsnd('arrastre2',.5);
      // an empty mattress. What he hears is behind him
      if(g.once('q',t>6.7)){g.tloop('jadeo_d',0);g.tsnd('pie1',.8)}if(g.once('b2',t>7.45))g.tsnd('nudillo3',1);
      if(g.once('w',t>8.05)){whip(g,1.15);g.tsnd('aviso',.7)}if(g.once('p',t>8.5))g.tloop('panico',.6);for(let i=0;i<2;i++)if(g.once('s'+i,t>8.75+i*.24))g.tsnd('tierra'+i,.9);
      if(g.once('c',t>9.75)){g.tloop('panico',0);g.tsnd('golpe0',1);g.tsnd('mueble',.35);g.glitch(1)}if(g.once('x',t>11))g.tsnd('pie1',.8)}},
  {d:8.5,k:[[0,-4.72,-2.88,-21.0,.22,.05],[8.5,-4.72,-2.88,-21.0,.22,.05]],roll:()=>1.45,shake:.05,
    in(g){g.man.root.visible=true;g.manY=-.2;g.tsnd('respingo',.5)},on(t,g,dt){const k=sm(1.0,6.4,t),j=k+.03*Math.floor(t*2.2)%.04;g.man.slump(V(-5.05-.35*j,-3+.02,-22.75-1.5*j),.2,1);if(g.once('a',t>1))g.tsnd('arrastre1',1);if(g.once('b',t>2.6))g.tsnd('arrastre0',1);if(g.once('c',t>4.4))g.tsnd('arrastre2',1);if(g.once('d',t>6.6))g.tsnd('pie2',1);if(g.once('e',t>7.6)){g.tsnd('pie4',1);g.glitch(1)}}}]}
];
/** Catmull-Rom through the keys of a shot */
export function sample(k,t,o){let i=0;while(i<k.length-2&&t>k[i+1][0])i++;const a=k[i],b=k[i+1],p=k[Math.max(0,i-1)],n=k[Math.min(k.length-1,i+2)],h=b[0]-a[0],u=Math.max(0,Math.min(1,(t-a[0])/h));for(let c=1;c<7;c++){const A=a[c]??52,B=b[c]??52,P=p[c]??52,N=n[c]??52;const m0=p===a?(B-A):(B-P)/(b[0]-p[0])*h,m1=n===b?(B-A):(N-A)/(n[0]-a[0])*h;const u2=u*u,u3=u2*u;o[c-1]=(2*u3-3*u2+1)*A+(u3-2*u2+u)*m0*.8+(-2*u3+3*u2)*B+(u3-u2)*m1*.8}return o}
