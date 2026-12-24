// The viewfinder's lettering. Red channel is the glyph, alpha its dark edge; the camcorder shader lays it into the picture.
import * as THREE from 'three';
import {tr} from './idioma.js';
export class OSD{
  constructor(cc){this.cc=cc;this.c=document.createElement('canvas');this.x=this.c.getContext('2d');this.size()}
  size(){this.c.height=720;this.c.width=Math.round(720*this.cc.aspect);this.t?.dispose();this.t=new THREE.CanvasTexture(this.c);this.t.colorSpace=THREE.NoColorSpace;this.t.premultiplyAlpha=false;this.t.generateMipmaps=false;this.t.minFilter=THREE.LinearFilter;this.cc.osd=this.t;this.key=''}
  draw(s){
    const k=tr('CINTA')+JSON.stringify(s);if(k===this.key)return;this.key=k;const x=this.x,W=this.c.width,H=720;x.clearRect(0,0,W,H);x.lineJoin='round';x.textBaseline='middle';
    const T=(t,px,py,sz=38,al='left')=>{x.font=`${sz}px VT323`;x.textAlign=al;x.lineWidth=5;x.strokeStyle='#000';x.fillStyle='#fff';x.strokeText(t,px,py);x.fillText(t,px,py);return x.measureText(t).width};
    if(s.text){const L=s.text.split('\n');x.globalAlpha=Math.max(0,s.a);L.forEach((l,i)=>T(l,W/2,H*(s.ty||.86)+(i-(L.length-1)/2)*44,42,'center'));x.globalAlpha=1}if(s.skip){x.font='38px VT323';x.globalAlpha=.8;this.keys(s.skip,W-52-x.measureText(s.skip.replace(/[\[\]]/g,'')).width/2-9,s.only?60:s.nv?138:104,T);x.globalAlpha=1}if(s.only){this.t.needsUpdate=true;return}if(s.hide){this.t.needsUpdate=true;return}
    const m=52;
    if(s.play){x.fillStyle='#fff';x.strokeStyle='#000';x.lineWidth=4;x.beginPath();x.moveTo(m,48);x.lineTo(m+20,60);x.lineTo(m,72);x.closePath();x.stroke();x.fill();T('PLAY',m+32,60,40);T(s.play,W-m,60,40,'right');T(s.date,m,H-92,36);T(s.time,m,H-58,36);if(s.msg)this.keys(s.msg,W/2,H-62,T);this.t.needsUpdate=true;return}
    if(s.dot){x.fillStyle='#fff';x.strokeStyle='#000';x.lineWidth=4;x.beginPath();x.arc(m+9,60,9,0,7);x.stroke();x.fill()}
    T('REC',m+30,60,40);T(s.tc,m,96,32);
    // battery
    const bx=W-m-62,by=46;x.lineWidth=7;x.strokeStyle='#000';x.strokeRect(bx,by,54,26);x.fillStyle='#000';x.fillRect(bx+54,by+6,10,14);x.lineWidth=3;x.strokeStyle='#fff';x.strokeRect(bx,by,54,26);x.fillStyle='#fff';x.fillRect(bx+56,by+8,5,10);
    for(let i=0;i<4;i++)if(s.bat>i)x.fillRect(bx+5+i*12,by+5,8,16);
    if(s.sp)T('×'+s.sp,bx-14,60,36,'right');if(s.nv)T(tr('VISIÓN NOCTURNA'),W-m,96,32,'right');if(s.low)T(tr('BATERÍA BAJA'),W/2,60,38,'center');
    T(s.date,m,H-92,36);T(s.time,m,H-58,36);
    if(s.zoom){const zx=W-m-150,zy=H-58;T('W',zx-14,zy,32,'right');T('T',zx+150,zy,32,'left');x.lineWidth=6;x.strokeStyle='#000';x.strokeRect(zx,zy-6,136,12);x.lineWidth=2;x.strokeStyle='#fff';x.strokeRect(zx,zy-6,136,12);x.fillStyle='#fff';x.fillRect(zx+3+s.zoom*122,zy-10,8,20)}
    if(s.code){T(s.code,W/2,H/2-10,120,'center')}
    // too dark to film: the moon of its night vision button, and which one it is
    if(s.luz){const cy=H/2-30;if(s.luz>1){x.font='56px VT323';const w=x.measureText(tr('SIN LUZ')).width,mx=W/2-w/2-28;for(const[c,l]of[['#000',7],['#fff',0]]){x.beginPath();x.arc(mx,cy-2,17,.55,5.1);x.quadraticCurveTo(mx-9,cy+3,mx+17*Math.cos(.55),cy-2+17*Math.sin(.55));x.closePath();if(l){x.lineWidth=l;x.strokeStyle=c;x.stroke()}else{x.fillStyle=c;x.fill()}}T(tr('SIN LUZ'),W/2+16,cy,56,'center')}this.keys(tr('[F] visión nocturna'),W/2,cy+58,T)}
    if(s.big)T(s.big,W/2,H/2,56,'center');
    if(s.msg)this.keys(s.msg,W/2,s.play?H-62:H-150,T);if(s.hint)this.keys(s.hint,W/2,H-196,T);
    this.t.needsUpdate=true;
  }
  // "[E] Coger" draws the key as an inverted box
  keys(t,cx,y,T){const x=this.x;x.font='38px VT323';const p=t.split(/(\[[^\]]+\])/).filter(Boolean),w=p.map(s=>x.measureText(s.replace(/[\[\]]/g,'')).width+(s[0]==='['?18:0));let X=cx-w.reduce((a,b)=>a+b,0)/2;p.forEach((s,i)=>{if(s[0]==='['){const k=s.slice(1,-1);x.fillStyle='#000';x.fillRect(X-3,y-22,w[i]+2,42);x.fillStyle='#fff';x.fillRect(X,y-19,w[i]-4,36);x.fillStyle='#000';x.textAlign='left';x.font='38px VT323';x.fillText(k,X+7,y);X+=w[i]}else{T(s,X,y,38);X+=w[i]}})}
}
