// Hints. [H] at any time; each press on the same goal says a little more. Offered on screen when nothing has happened for a while.
import {tr} from './idioma.js';
export const goal=g=>{
  const s=g.s,b=g.beat;
  if(g.final)return{id:'fin',es:['Corre a la puerta de la calle.'],en:'Run to the front door, where you came in.'};
  if(g.live)return{id:'viva',es:['Aquí nadie puede ayudarte.'],en:'Tape 5 is live. You can only look around: it moves on by itself in about 30 seconds.'};
  if(s.tapes===0)return!s.key?{id:'llave',es:['Busca la llave del dormitorio en la cocina.','Está colgada en la pared de la cocina, junto a la cortina.'],en:'Take the key from the kitchen wall, next to the bead curtain (through the living room).'}
    :{id:'dorm',es:['El dormitorio está a la derecha del pasillo, antes de la reja.','La cinta está en la mesilla, al lado de la cuna.'],en:'Unlock the bedroom (right side of the hallway, before the gate). Tape 1 is on the nightstand by the crib.'};
  if(s.tapes===1)return{id:'reloj',es:['La cinta 2 está en el salón.','Abre el reloj de pie del salón.'],en:'Tape 2 is inside the grandfather clock in the living room.'};
  if(s.tapes===2)return!b.gate?{id:'reja',es:['Desde la reja, pulsa [F] y acerca el zoom al fondo.','Están pintadas en la pared del fondo: 2 7 4.'],en:'Open the hallway gate. The code is painted on the far wall, seen with night vision and zoom: 274.'}
    :{id:'pupitre',es:['Busca un pupitre en la habitación del fondo, a la derecha.','Levanta la tapa del pupitre.'],en:"Tape 3 is in the desk in the girl's room (past the gate, last door on the right)."};
  if(s.tapes===3)return!b.hide?{id:'esconde',es:['Métete en el armario y apaga la cámara con [Q].','No la enciendas hasta que dejes de oír pasos.'],en:"Hide in the wardrobe in the girl's room, press Q to switch the camera off, and wait until the steps are gone."}
    :{id:'horno',es:['La cinta 4 está en la cocina.','Abre el horno de la cocina.'],en:'Tape 4 is in the kitchen oven. Opening it sets off the rat; then take the tape. The way in from the hallway is clear now.'};
  if(s.tapes===4)return{id:'sotano',es:['Baja al sótano. La puerta está en la cocina.','La cinta sigue en la cámara del trípode, en el sótano.'],en:'Go down to the basement through the plank door in the kitchen. Tape 5 is in the camera on the tripod.'};
  return{id:'-',es:['Espera.'],en:'Wait.'}};
export class Pistas{
  constructor(g){this.g=g;this.id='';this.n=0;this.t=0;this.at=150}
  key(){const g=this.g,q=goal(g);if(q.id!==this.id){this.id=q.id;this.n=0}const x=tr(q.es[Math.min(this.n,q.es.length-1)]).replace(/[\[\]]/g,'');this.n++;this.t=0;this.at=120;g.hintQ=[];g.hint='';if(g.camOn){g.say('');g.msg=x;g.msgT=6}else{g.lateHint=x;g.after(6,()=>{g.lateHint=''})}}
  step(dt){const g=this.g,q=goal(g);if(q.id!==this.id){this.id=q.id;this.n=0;this.t=0;this.at=150}if(g.st.on||g.dark||g.live||g.final||g.hidden||g.mode!=='play')return;if((this.t+=dt)>this.at&&!g.hintQ.length){this.t=0;this.at=120;g.hints([[0,9,'[H] pista',()=>this.t<0]])}}
}
