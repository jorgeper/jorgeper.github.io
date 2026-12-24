import {Game} from './game.js';
import {tr,setLang} from './idioma.js';
try{setLang(JSON.parse(localStorage.getItem('cinta6.ajustes')||'{}').idioma)}catch(e){}
const $=id=>document.getElementById(id),show=id=>{for(const s of document.querySelectorAll('.s'))s.classList.toggle('on',s.id===id)};
const CREDITS=[['Texturas, muebles y objetos','Poly Haven'],['Figuras humanas','Human Base Meshes, Blender Studio'],['Sonidos','OpenGameArt'],['Nana','«Duérmete niño», tradicional'],['Gráficos','three.js'],['Letras','VT323, Peter Hull','Reenie Beanie, James Grieshaber','Homemade Apple, Font Diner']];
let whisper='';
const ui={whisper(t){if(t===whisper)return;whisper=t;if(t)$('wh').textContent=t;$('wh').style.opacity=t?1:0},
  /** she got him: tape n is where he goes back to; null takes the screen away */
  over(n){$('over').classList.toggle('on',n!=null);if(n!=null)$('ovt').textContent=tr(n?`[E]   Volver a la cinta ${n}`:'[E]   Volver a empezar')},
  /** he got out: that is said, and then the credits go by */
  ending(){document.body.classList.remove('play');show('end');const E=$('e1'),C=$('cred');E.textContent=tr('Has salido.');setTimeout(()=>E.classList.add('v'),100);setTimeout(()=>E.classList.remove('v'),4200);
    $('roll').innerHTML='<h1>CINTA 6</h1>'+CREDITS.map(([h,...l])=>`<h2>${tr(h)}</h2>`+l.map(x=>`<p>${tr(x)}</p>`).join('')).join('')+`<p class="z">${tr('Gracias por jugar.')}</p><p>${tr('Ya puedes encender la luz.')}</p>`;setTimeout(()=>$('roll').classList.add('v'),6000);
    C.innerHTML=`<button id="fin">${tr('Volver al inicio')}</button><br><a href="CREDITOS.md" target="_blank" style="color:inherit">${tr('Créditos y licencias')}</a>`;$('fin').onclick=()=>location.reload();setTimeout(()=>C.classList.add('v'),6000)}};
let g,dev;
try{g=new Game($('c'),ui)}catch(e){$('ld').textContent=tr('Tu navegador no puede mostrar gráficos 3D. Prueba con Chrome, Edge o Firefox en un ordenador.');throw e}
g.bind();window.G=/[?&]dev/.test(location.search)?g:undefined;
// Chrome gives one favour per click: full screen uses the click up and the mouse does not, so the mouse is always asked for first
const has=()=>document.pointerLockElement===$('c');let filling=-1e9;
const grab=async()=>{if(window.NOLOCK)return;const c=$('c');try{await c.requestPointerLock({unadjustedMovement:true})}catch(e){if(e.name==='NotSupportedError')try{await c.requestPointerLock()}catch(e){}}};
const fill=()=>{if(document.fullscreenElement||/[?&]dev/.test(location.search))return;filling=performance.now();try{document.documentElement.requestFullscreen?.({navigationUI:'hide'})?.catch(()=>{})}catch(e){}};
document.addEventListener('pointerlockchange',()=>{const on=document.pointerLockElement===$('c');g.locked=on;if(on){g.paused=false;g.au.c.resume();show(null);document.body.classList.add('play');g.last=performance.now()}else if(g.mode!=='menu'&&g.mode!=='end'&&!dev?.open){if(performance.now()-filling<900){filling=-1e9;grab().then(()=>{if(!has())pause()})}else pause()}});
function pause(){if(g.mode==='menu'||g.mode==='end')return;g.paused=true;g.keys={};g.au.c.suspend();document.body.classList.remove('play');const last=g.s&&g.s.tapes>0&&g.s.tapes<5&&!g.s.pend&&g.mode==='play'&&!g.dark&&!g.st.on&&!g.hidden;document.querySelector('[data-a=cinta]').style.display=last?'':'none';document.querySelector('[data-a=pista]').style.display=(g.mode==='play'||g.mode==='code')&&!g.dark&&!g.live?'':'none';show('pause')}
// the graphics driver let go of the page: nothing more can be drawn, so say how to go on
$('c').addEventListener('webglcontextlost',()=>{g.paused=true;g.au.c?.suspend();document.exitPointerLock?.();show(null);ui.whisper(tr('Se ha perdido la imagen. Recarga la página para seguir desde tu última cinta.'));$('wh').style.color='#d8dcd4'});
// after Esc the browser refuses the mouse for a second or so: keep asking instead of dropping him back into the menu
let tries=0;
const start=async fn=>{const me=++tries,first=grab();await g.au.start();document.body.classList.add('play');show(null);fn();for(let i=0;i<7;i++){await(i?grab():first);if(!has())await new Promise(r=>setTimeout(r,350));if(me!==tries||g.mode==='end'||window.NOLOCK||dev?.open)return;if(has())return fill()}pause()};
/** in either language, from the first screen or the settings */
function speak(l){g.set.idioma=l;if(loaded)g.applySettings();else localStorage.setItem('cinta6.ajustes',JSON.stringify(g.set));setLang(l);$('idioma').value=l}
let loaded=false;
function menu(){loaded=true;show('menu');const B=$('btns');B.innerHTML='';const add=(t,f)=>{const b=document.createElement('button');b.textContent=tr(t);b.onclick=f;B.append(b)};const s=g.saved;
  if(s)add('Continuar',()=>start(()=>g.resume()));add('Partida nueva',()=>{if(!s)return start(()=>g.newGame(true));B.innerHTML=`<p>${tr('Se borrará la partida guardada.')}</p>`;add('Empezar de nuevo',()=>start(()=>g.newGame(true)));add('Cancelar',menu)});add('Ajustes',()=>opts('menu'));B.firstChild.focus?.({preventScroll:true})}
let from='menu';
function opts(f){from=f;const s=g.set;for(const k of['idioma','calidad','formato','vol','luz','sens'])$(k).value=s[k];$('invertir').checked=s.invertir;show('opts')}
for(const k of['calidad','formato','vol','luz','sens','invertir'])$(k).addEventListener(k==='vol'||k==='luz'||k==='sens'?'input':'change',e=>{const s=g.set;s[k]=k==='invertir'?e.target.checked:e.target.type==='range'?+e.target.value:e.target.value;g.applySettings()});
$('idioma').addEventListener('change',e=>speak(e.target.value));
for(const b of document.querySelectorAll('[data-l]'))b.onclick=()=>{speak(b.dataset.l);if(loaded)menu();b.focus({preventScroll:true})};
document.addEventListener('click',e=>{const a=e.target.dataset?.a;if(!a)return;if(a==='seguir')start(()=>{});if(a==='ajustes')opts('pause');if(a==='volver')from==='menu'?menu():show('pause');if(a==='salir'){g.save();location.reload()}if(a==='pista')start(()=>{if(g.mode==='code')g.mode='play';g.pista.key()});if(a==='cinta')start(()=>g.clip(g.s.tapes,true))});
document.addEventListener('visibilitychange',()=>{if(document.hidden&&!dev?.open&&g.mode!=='menu'&&g.mode!=='end'){document.exitPointerLock?.();pause()}});
if(/^(localhost|127\.0\.0\.1|\[::1\])$/.test(location.hostname)||/[?&]dev/.test(location.search))import('./dev.js').then(m=>{dev=m.mountDev(g,{start,menu})});
g.load(p=>{$('ld').textContent=`${tr('Cargando…')} ${Math.round(p*100)} %`}).then(menu,e=>{console.error(e);$('ld').textContent=tr('No se ha podido cargar el juego. Recarga la página.')});
