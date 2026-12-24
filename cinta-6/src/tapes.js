// Dani's tapes. Each is a list of shots: a camera path through the real house, and what was there that he did not see.
// key: [t, x, y, z, yaw, pitch, fov]   yaw 0 looks into the house, PI towards the street
import * as THREE from 'three';
const V=(x=0,y=0,z=0)=>new THREE.Vector3(x,y,z),PI=Math.PI,sm=(a,b,x)=>{x=Math.max(0,Math.min(1,(x-a)/(b-a)));return x*x*(3-2*x)};
// The rule: either Dani does not see her, or Dani sees her and loses it. Nobody films a thing like that calmly.
const whip=(g,k=1)=>{g.tsnd('respingo',.9*k)};
export const CLIPS=[null,
{ // the bedroom, now. The camera only passes her; then it is left running with nobody holding it.
  date:'31/10/1998',at:[23,12,4],shots:[
  {d:9,k:[[0,-1.55,1.58,-6.6,.35,-.05],[1.6,-1.75,1.58,-7.0,.02,-.02],[3.6,-1.62,1.5,-7.75,-.04,-.08],[5.2,-1.58,1.4,-8.0,-.02,-.22],[7.4,-1.58,1.4,-8.0,0,-.20],[9,-1.65,1.5,-7.7,.35,-.05]],
    in(g){g.unstage();g.prop('cinta',-1.52,1.18,-8.35,[1.2,.1,0])},on(t,g){const k=sm(4.2,6.4,t);g.propAt(-1.52,1.20-.10*k,-8.30-.38*k,k<1);if(g.once('b1',t>4))g.tsnd('armario',.5);if(g.once('b2',t>6.4))g.tsnd('cinta_mete',.35)}},
  {d:9.6,k:[[0,1.45,1.58,-8.75,-1.42,-.05],[1.7,2.05,1.58,-8.62,-1.50,-.10],[2.4,2.22,1.58,-8.50,-1.56,-.08],[3.3,2.26,1.58,-8.10,-3.10,-.10],[4.8,2.20,1.58,-7.55,-3.34,-.22],[6.8,2.08,1.52,-6.45,-3.24,-.42],[8.4,2.15,1.30,-5.70,-3.12,-.62],[9.6,2.22,1.05,-5.35,-2.95,-.40]],
    in(g){g.stage(5.12,-5.05,-2.3,{hunch:.5,tilt:.45,look:0},{rev:.03,still:1});g.cre.blind=true},on(t,g){if(g.once('a1',t>5.4))g.tsnd('crujido3',.35);if(g.once('a2',t>9.2))g.tsnd('golpe1',.35)}},
  {d:12.5,k:[[0,2.36,1.02,-5.12,-1.42,.05],[.5,2.36,1.02,-5.12,-1.50,.02],[12.5,2.36,1.02,-5.12,-1.50,.02]],shake:.06,
    in(g){g.stage(5.12,-5.15,1.2,{hunch:.55,tilt:.5,look:0},{rev:.035,still:1});g.cre.blind=true;g.tsnd('tela',.5)},
    on(t,g){for(let i=0;i<6;i++)if(g.once('p'+i,t>.7+i*.52))g.tsnd('paso'+i,.62*Math.pow(.66,i));if(g.once('d',t>4.0))g.tsnd('puerta_cierra',.30);
      if(g.once('c1',t>8.0)){g.glitch(.45);g.stage(5.05,-5.2,-1.57,{hunch:.6,tilt:1.0,look:1},{rev:.045,still:1});g.cre.blind=false;g.tsnd('nudillo1',.5)}
      if(g.once('c2',t>10.4)){g.glitch(.9);g.unstage()}if(g.once('c3',t>11.4))g.tsnd('boca2',1)}}]},
{ // through the gate to the girl's room. She is in the doorway while he looks the other way.
  date:'31/10/1998',at:[23,41,5],shots:[
  {d:8.5,focus:t=>1.5*sm(4.7,5.6,t)-.35*sm(7.2,8.3,t),k:[[0,.05,1.56,-7.2,.05,-.05],[2.2,.0,1.56,-8.9,.0,-.10],[3.4,.0,1.5,-9.25,.02,-.42],[4.6,.0,1.54,-9.2,.0,.0,50],[6.4,.0,1.54,-9.2,.0,-.005,13],[8.5,.0,1.54,-9.2,-.004,-.012,8]],
    in(g){g.unstage()},on(t,g){if(g.once('a',t>3))g.tsnd('candado',.4);if(t>6.6&&Math.random()<.10)g.glitch(.25);if(g.once('b',t>7.9))g.glitch(1)}},
  {d:12,shake:t=>t<4.2?1:2.1,k:[[0,.0,1.56,-12.2,.12,-.04],[2.2,.0,1.56,-14.9,.40,-.05],[3.6,-.05,1.56,-16.9,.52,-.06],[4.3,-.10,1.56,-17.45,.50,-.05],[4.6,-.10,1.57,-17.5,.22,-.02],[4.85,-.10,1.57,-17.5,-.02,-.02],[5.03,-.10,1.57,-17.5,-.13,-.02],[5.5,-.08,1.56,-17.5,-2.95,.0],[5.9,-.08,1.56,-17.45,-3.20,-.02],[7.4,-.05,1.56,-17.5,-3.08,-.02,40],[8.4,-.05,1.56,-17.5,-2.95,-.03],[9.3,.0,1.56,-17.6,-.62,-.05],[10.4,.05,1.56,-17.9,-.70,-.06],[12,.55,1.56,-18.75,-1.2,-.10]],
    in(g){g.stage(.74,-18.92,-1.2,{hunch:.35,tilt:.7,look:1},{rev:.05,still:1});g.cre.blind=true},on(t,g){if(g.once('c',t>4.25))g.tsnd('nudillo1',.9);if(g.once('c2',t>4.6)){whip(g);g.tloop('jadeo',.45)}if(g.once('d',t>5.6))g.unstage();if(g.once('e',t>8.2))g.tsnd('tabla1',.5)}},
  {d:8.2,shake:t=>t<5?1.2:2.2,k:[[0,1.5,1.58,-19.0,-1.2,-.1],[1.6,2.2,1.55,-19.2,.0,-.2],[3,2.05,1.45,-19.45,.45,-.62],[5.1,2.05,1.42,-19.45,.42,-.66],[5.6,2.15,1.52,-19.3,1.45,-.05],[6.4,2.3,1.55,-19.1,1.35,-.05],[7.0,2.65,1.55,-18.85,.60,-.20],[8.2,3.2,1.5,-19.1,.15,-.12]],
    in(g){g.prop('cinta',1.8,1.0,-19.85,[0,.5,0]);g.tloop('jadeo',.35)},on(t,g){const k=sm(3.2,4.8,t);g.propAt(1.80-.02*k,1.0-.22*k,-19.80-.2*k,k<1);if(g.once('e',t>2.7))g.tsnd('armario',.45);if(g.once('f',t>5)){g.tsnd('puerta_cierra',.7);whip(g)}if(g.once('g',t>6.4))g.tloop('panico',.4)}}]},
{ // the wardrobe; then the kitchen
  date:'01/11/1998',at:[0,26,31],shots:[
  {d:15.5,slit:'v',shake:t=>t<4.2?.75:t<8.6?.22:t<14?.6:3,k:[[0,3.95,1.42,-19.86,2.95,-.18],[5,3.95,1.42,-19.86,3.05,-.22],[8,3.95,1.42,-19.86,3.12,-.24],[13,3.95,1.42,-19.86,3.14,-.20],[15.5,3.95,1.42,-19.84,3.14,-.18]],
    in(g){g.stage(1.55,-18.7,1.6,{crawl:1,tilt:.5,hunch:.3,look:0},{rev:.03,spec:.06});g.cre.blind=true;g.tloop('panico',.38)},
    on(t,g,dt){const c=g.cre;if(t>1.6&&t<5.4)g.walk(dt,3.22,-18.35,.62);else if(t<10.6)c.speed=0;
      if(g.once('q',t>4.6))g.tloop('panico',0);                                  // he stops breathing when she stops
      if(t>5.4&&t<8.6)c.hold=1;if(g.once('a',t>8.6)){c.hold=0;c.blind=false;c.p.look=1;c.p.tilt=1.5;g.tsnd('nudillo2',.8)}
      if(g.once('u',t>10.4)){g.glitch(.7);g.tsnd('arrastre0',.9);g.unstage()}
      if(g.once('r',t>14.0)){g.tsnd('rasca0',1);g.tsnd('golpe1',.8);whip(g,1.1)}if(g.once('b',t>15))g.glitch(1)}},
  {d:10.4,run:1,k:[[0,-2.6,1.5,-9.75,.1,-.1],[1.0,-2.35,1.5,-10.8,-.05,-.12],[2.0,-2.1,1.45,-12.4,.02,-.35],[3,-2.05,1.25,-12.75,.0,-.52],[5.6,-2.05,1.22,-12.75,.0,-.55],[6.1,-2.15,1.42,-12.6,1.2,-.1],[6.6,-2.3,1.5,-12.5,3.0,-.02],[8.2,-2.4,1.5,-12.6,3.08,-.03],[10.4,-2.45,1.45,-12.95,3.02,-.05]],shake:2.3,
    in(g){g.unstage();g.prop('cinta',-2.05,.9,-13.15,[0,0,0]);g.tloop('panico',.5);g.tsnd('cuentas',.7)},on(t,g){const k=sm(3,4.4,t);g.propAt(-2.05,.88-.32*k,-13.1-.35*k,k<1);if(g.once('c',t>2.8))g.tsnd('vajilla',.5);
      if(g.once('d',t>5.55)){g.tsnd('cuentas',1);whip(g);g.tloop('panico',0)}                                     // the beads are still moving. Nobody there.
      const o=g.world.cortina;o.rotation.x=t>5.5?.13*Math.exp(-(t-5.5)*.42)*Math.sin((t-5.5)*5.2):0;if(g.once('f',t>8.6))g.tsnd('tabla0',.9);if(g.once('e',t>9.9)){whip(g);g.glitch(1)}if(t>10.3)o.rotation.x=0}}]},
{ // the cellar
  date:'01/11/1998',at:[1,3,12],shots:[
  {d:7,shake:1.5,k:[[0,-4.9,1.55,-12.9,.25,-.1],[1.6,-5.4,1.55,-13.55,.0,-.12],[3,-5.5,1.45,-14.9,.0,-.35],[5,-5.5,-.05,-16.7,.0,-.35],[7,-5.5,-1.4,-18.7,.0,-.15]],
    in(g){g.unstage();g.world.setDoor('bodega',true,true);g.tsnd('puerta_lenta',.5);g.tloop('jadeo',.35)},on(t,g){}},
  {d:12.2,shake:t=>t<6.6?1.3:t<8.1?.7:4,k:[[0,-5.5,-1.42,-19.6,-.05,-.16],[2,-5.35,-1.42,-20.1,-.22,-.20],[4,-5.05,-1.42,-20.5,-.24,-.27],[6.6,-5.0,-1.43,-20.6,-.23,-.29,38],[8.1,-5.0,-1.43,-20.55,-.23,-.25,38],[8.35,-5.0,-1.36,-20.4,-.1,-.1],[8.8,-5.05,-1.42,-20.15,2.6,-.05],[9.3,-4.95,-1.7,-20.0,3.0,.1],[9.6,-4.8,-2.55,-20.5,4.4,.5],[9.85,-4.72,-2.86,-21.0,6.2,.1],[12.2,-4.72,-2.88,-21.0,6.5,.05]],roll:t=>1.45*sm(9.3,9.8,t),
    in(g){g.stage(-4.2,-23.35,PI,{hunch:1.25,tilt:.1,look:0},{rev:.03,still:1,y:-.98});g.cre.blind=true;g.tloop('jadeo',.35)},
    on(t,g,dt){const c=g.cre;if(g.once('n',t>1))g.tsnd('nana_rota',.35);
      if(g.once('m',t>5.6))g.tsnd('arrastre2',.5);
      const k=Math.floor(7*sm(6.7,8.0,t))/7;if(c.on)c.pos.y=c.drawPos.y=-3-.98+.30*k;                              // what he took for a heap of old clothes gets up
      if(g.once('q',t>6.7)){g.tloop('jadeo',0);c.hold=0;g.tsnd('nudillo0',.9)}if(g.once('b2',t>7.55)){c.hold=0;c.blind=false;c.p.look=1;c.p.tilt=1.3;g.tsnd('nudillo3',1)}
      if(g.once('w',t>8.05)){whip(g,1.15);g.tsnd('aviso',.7)}if(g.once('p',t>8.5))g.tloop('panico',.6);if(g.once('v',t>8.8))g.unstage();for(let i=0;i<2;i++)if(g.once('s'+i,t>8.75+i*.24))g.tsnd('tierra'+i,.9);
      if(g.once('c',t>9.75)){g.tloop('panico',0);g.tsnd('golpe0',1);g.tsnd('mueble',.35);g.glitch(1)}if(g.once('x',t>11))g.tsnd('pie1',.8)}},
  {d:8.5,k:[[0,-4.72,-2.88,-21.0,.22,.05],[8.5,-4.72,-2.88,-21.0,.22,.05]],roll:()=>1.45,shake:.05,
    in(g){g.man.root.visible=true;g.manY=-.2;g.tsnd('respingo',.5)},on(t,g,dt){const k=sm(1.0,6.4,t),j=k+.03*Math.floor(t*2.2)%.04;g.man.slump(V(-5.0-.35*j,-3+.02,-22.1-1.7*j),.2,1);if(g.once('a',t>1))g.tsnd('arrastre1',1);if(g.once('b',t>2.6))g.tsnd('arrastre0',1);if(g.once('c',t>4.4))g.tsnd('arrastre2',1);if(g.once('d',t>6.6)){g.stage(-4.95,-21.85,.2,{hunch:.5,look:0},{rev:.05});g.cre.blind=true;g.tsnd('pie2',1)}if(g.once('e',t>7.6)){g.tsnd('pie4',1);g.glitch(1)}}}]}
];
/** Catmull-Rom through the keys of a shot */
export function sample(k,t,o){let i=0;while(i<k.length-2&&t>k[i+1][0])i++;const a=k[i],b=k[i+1],p=k[Math.max(0,i-1)],n=k[Math.min(k.length-1,i+2)],h=b[0]-a[0],u=Math.max(0,Math.min(1,(t-a[0])/h));for(let c=1;c<7;c++){const A=a[c]??52,B=b[c]??52,P=p[c]??52,N=n[c]??52;const m0=p===a?(B-A):(B-P)/(b[0]-p[0])*h,m1=n===b?(B-A):(N-A)/(n[0]-a[0])*h;const u2=u*u,u3=u2*u;o[c-1]=(2*u3-3*u2+1)*A+(u3-2*u2+u)*m0*.8+(-2*u3+3*u2)*B+(u3-u2)*m1*.8}return o}
