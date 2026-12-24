import {Game} from './game.js';
const $=id=>document.getElementById(id),show=id=>{for(const s of document.querySelectorAll('.s'))s.classList.toggle('on',s.id===id)};
let whisper='';
const ui={whisper(t){if(t===whisper)return;whisper=t;if(t)$('wh').textContent=t;$('wh').style.opacity=t?1:0},
  ending(){document.body.classList.remove('play');show('end');const I=document.querySelector('#end img'),P=$('e1');setTimeout(()=>I.classList.add('v'),200);setTimeout(()=>P.classList.add('v'),4200);setTimeout(()=>{$('cred').innerHTML='<button id="fin">Volver al inicio</button><br><a href="CREDITOS.md" target="_blank" style="color:inherit">Créditos y licencias</a>';$('fin').onclick=()=>location.reload()},8500)}};
let g,dev;
try{g=new Game($('c'),ui)}catch(e){$('ld').textContent='Tu navegador no puede mostrar gráficos 3D. Prueba con Chrome, Edge o Firefox en un ordenador.';throw e}
g.bind();window.G=/[?&]dev/.test(location.search)?g:undefined;
const lock=async()=>{try{if(!document.fullscreenElement&&!/[?&]dev/.test(location.search))await document.documentElement.requestFullscreen?.({navigationUI:'hide'})}catch(e){}try{const p=$('c').requestPointerLock({unadjustedMovement:true});if(p?.catch)await p.catch(()=>$('c').requestPointerLock())}catch(e){}};
document.addEventListener('pointerlockchange',()=>{const on=document.pointerLockElement===$('c');g.locked=on;if(on){g.paused=false;g.au.c.resume();show(null);document.body.classList.add('play');g.last=performance.now()}else if(g.mode!=='menu'&&g.mode!=='end'&&!dev?.open){pause()}});
function pause(){if(g.mode==='menu'||g.mode==='end')return;g.paused=true;g.keys={};g.au.c.suspend();document.body.classList.remove('play');const last=g.s&&g.s.tapes>0&&g.s.tapes<5&&!g.s.pend&&g.mode==='play'&&!g.dark&&!g.st.on&&!g.hidden;document.querySelector('[data-a=cinta]').style.display=last?'':'none';document.querySelector('[data-a=pista]').style.display=(g.mode==='play'||g.mode==='code')&&!g.dark&&!g.live?'':'none';show('pause')}
// after Esc the browser refuses the mouse for a second or so: keep asking instead of dropping him back into the menu
let tries=0;
const start=async fn=>{const me=++tries;await g.au.start();document.body.classList.add('play');show(null);fn();for(let i=0;i<6;i++){await lock();await new Promise(r=>setTimeout(r,350));if(me!==tries||document.pointerLockElement||g.mode==='end'||window.NOLOCK||dev?.open)return}pause()};
function menu(){show('menu');const B=$('btns');B.innerHTML='';const add=(t,f)=>{const b=document.createElement('button');b.textContent=t;b.onclick=f;B.append(b)};const s=g.saved;
  if(s)add('Continuar',()=>start(()=>g.resume()));add('Partida nueva',()=>{if(!s)return start(()=>g.newGame());B.innerHTML='<p>Se borrará la partida guardada.</p>';add('Empezar de nuevo',()=>start(()=>g.newGame()));add('Cancelar',menu)});add('Ajustes',()=>opts('menu'));B.firstChild.focus?.({preventScroll:true})}
let from='menu';
function opts(f){from=f;const s=g.set;for(const k of['calidad','formato','vol','luz','sens'])$(k).value=s[k];$('invertir').checked=s.invertir;show('opts')}
for(const k of['calidad','formato','vol','luz','sens','invertir'])$(k).addEventListener(k==='vol'||k==='luz'||k==='sens'?'input':'change',e=>{const s=g.set;s[k]=k==='invertir'?e.target.checked:e.target.type==='range'?+e.target.value:e.target.value;g.applySettings()});
document.addEventListener('click',e=>{const a=e.target.dataset?.a;if(!a)return;if(a==='seguir')start(()=>{});if(a==='ajustes')opts('pause');if(a==='volver')from==='menu'?menu():show('pause');if(a==='salir'){g.save();location.reload()}if(a==='pista')start(()=>{if(g.mode==='code')g.mode='play';g.pista.key()});if(a==='cinta')start(()=>g.clip(g.s.tapes,true))});
document.addEventListener('visibilitychange',()=>{if(document.hidden&&!dev?.open&&g.mode!=='menu'&&g.mode!=='end'){document.exitPointerLock?.();pause()}});
if(/^(localhost|127\.0\.0\.1|\[::1\])$/.test(location.hostname)||/[?&]dev/.test(location.search))import('./dev.js').then(m=>{dev=m.mountDev(g,{start,menu})});
g.load(p=>{$('ld').textContent=`Cargando… ${Math.round(p*100)} %`}).then(menu,e=>{console.error(e);$('ld').textContent='No se ha podido cargar el juego. Recarga la página.'});
