// The game is written in Spanish. English is looked up from the Spanish line itself, so a line nobody translated still shows, in Spanish, and says so in the console.
// What is painted on the walls and written on the tapes stays as it is: the house is in Spain.
const EN={
'Cargando…':'Loading…','Ponte los cascos. Apaga la luz.':'Put your headphones on. Turn off the lights.','Continuar':'Continue','Partida nueva':'New game','Ajustes':'Settings','Se borrará la partida guardada.':'Your saved game will be erased.','Empezar de nuevo':'Start over','Cancelar':'Cancel',
'Tu navegador no puede mostrar gráficos 3D. Prueba con Chrome, Edge o Firefox en un ordenador.':'Your browser cannot show 3D graphics. Try Chrome, Edge or Firefox on a computer.','No se ha podido cargar el juego. Recarga la página.':'The game could not be loaded. Reload the page.',
'Seguir':'Resume','Pista':'Hint','Volver a ver la última cinta':'Watch the last tape again','Salir al inicio':'Quit to title','Volver':'Back',
'Idioma':'Language','Calidad':'Quality','Alta':'High','Media':'Medium','Baja':'Low','Imagen':'Picture','4:3, como en 2001':'4:3, as in 2001','Panorámica':'Widescreen','Volumen':'Volume','Brillo':'Brightness','Sensibilidad del ratón':'Mouse sensitivity','Invertir el eje vertical':'Invert vertical look',
'[W][A][S][D] moverse · [MAYÚS] correr · [E] usar, coger, esconderse':'[W][A][S][D] move · [SHIFT] run · [E] use, take, hide','[F] visión nocturna · [RUEDA] zoom · [Q] encender o apagar la cámara':'[F] night vision · [WHEEL] zoom · [Q] camera on or off','[R] cambiar batería · [H] pista · [ESC] pausa':'[R] change battery · [H] hint · [ESC] pause',
'TE HA COGIDO':'SHE GOT YOU','[E]   Volver a empezar':'[E]   Start again','[ESC]   Menú':'[ESC]   Menu','Has salido.':'You got out.','Gracias por jugar.':'Thank you for playing.','Ya puedes encender la luz.':'You can turn the light on now.','Texturas, muebles y objetos':'Textures, furniture and objects','Figuras humanas':'Human figures','Sonidos':'Sounds','Nana':'Lullaby','«Duérmete niño», tradicional':'“Duérmete niño”, traditional','Gráficos':'Graphics','Letras':'Lettering','Volver al inicio':'Back to title','Créditos y licencias':'Credits and licences',
'VISIÓN NOCTURNA':'NIGHT VISION','SIN LUZ':'TOO DARK','Se ha perdido la imagen. Recarga la página para seguir desde tu última cinta.':'The picture has been lost. Reload the page to go on from your last tape.','BATERÍA BAJA':'LOW BATTERY','CINTA':'TAPE',
'[W][A][S][D] moverse':'[W][A][S][D] move','[F] visión nocturna':'[F] night vision','[MAYÚS] correr':'[SHIFT] run','[R] cambiar batería':'[R] change battery','[RUEDA] zoom':'[WHEEL] zoom','[F] visión nocturna   [RUEDA] zoom':'[F] night vision   [WHEEL] zoom','[Q] apagar la cámara':'[Q] camera off','[H] pista':'[H] hint','[E] parar':'[E] stop','[E] salir':'[E] get out','[0]-[9] combinación   [H] pista   [E] dejarlo':'[0]-[9] combination   [H] hint   [E] leave it',
'R   cambiar batería':'R   change battery','batería agotada':'battery dead','Pulsa Q para encender la cámara':'Press Q to turn the camera on',
'Cerrada con llave.':'Locked.','No se abre.':'It won’t open.','Algo la bloquea por el otro lado.':'Something is blocking it from the other side.',
'Abrir':'Open','Cerrar':'Close','Abrir el candado':'Open the padlock','Leer':'Read','Coger la llave':'Take the key','Coger la batería':'Take the battery','Sacar la cinta de la cámara':'Take the tape out of the camera','Abrir el reloj':'Open the clock','Levantar la tapa del pupitre':'Lift the desk lid','Abrir el horno':'Open the oven',
'Esconderse bajo la mesa':'Hide under the table','Esconderse en el armario':'Hide in the wardrobe','Meterse en la tinaja':'Climb into the jar',
'Una llave. En la etiqueta pone «Dormitorio».':'A key. The label says “Dormitorio”: bedroom.','Dentro de la caja hay una llave. «Bodega».':'There’s a key inside the case. “Bodega”: cellar.',
'En la cinta, el zoom buscaba algo al fondo del pasillo.':'On the tape, the zoom was after something at the end of the hallway.','Hacen falta tres cifras.':'It takes three digits.',
'1979. En esta casa vivía una niña\nque no dejaba de crecer.':'1979. A little girl lived in this house.\nShe would not stop growing.','Sus padres la ataron a la cama.':'Her parents tied her to the bed.','Luego la encerraron en la bodega.':'Then they locked her in the cellar.','Nadie volvió a ver a la familia.':'Nobody saw the family again.','En 1998, Dani entró con una cámara.':'In 1998, Dani went in with a camera.','Tampoco volvió a salir.\nNadie la ha buscado más que tú.':'She never came out either.\nNobody has looked for her longer than you.','Hace una semana te llegó un sobre\nsin remitente.':'A week ago an envelope came for you.\nNo sender.','Dentro había una llave y una cinta virgen.':'Inside were a key and a blank tape.','La etiqueta está escrita\ncon la letra de Dani.':'The label is in Dani’s handwriting.','[E] o clic: saltar':'[E] or click: skip',
'Escóndete.':'Hide.','Corre.':'Run.','A la puerta de la calle.':'To the front door.',
'Corre a la puerta de la calle.':'Run to the front door.','Aquí nadie puede ayudarte.':'Nobody can help you here.','Espera.':'Wait.',
'Busca la llave del dormitorio en la cocina.':'Look for the bedroom key in the kitchen.','Está colgada en la pared de la cocina, junto a la cortina.':'It’s hanging on the kitchen wall, next to the curtain.',
'El dormitorio está a la derecha del pasillo, antes de la reja.':'The bedroom is on the right of the hallway, before the gate.','La cinta está en la mesilla, al lado de la cuna.':'The tape is on the bedside table, next to the crib.',
'La cinta 2 está en el salón.':'Tape 2 is in the living room.','Abre el reloj de pie del salón.':'Open the grandfather clock in the living room.',
'Desde la reja, pulsa [F] y acerca el zoom al fondo.':'From the gate, press [F] and zoom in on the far end.','Están pintadas en la pared del fondo: 2 7 4.':'The numbers are painted on the far wall: 2 7 4.',
'Busca un pupitre en la habitación del fondo, a la derecha.':'Look for a school desk in the last room on the right.','Levanta la tapa del pupitre.':'Lift the lid of the desk.',
'Métete en el armario y apaga la cámara con [Q].':'Get in the wardrobe and turn the camera off with [Q].','No la enciendas hasta que dejes de oír pasos.':'Don’t turn it on until the footsteps are gone.',
'La cinta 4 está en la cocina.':'Tape 4 is in the kitchen.','Abre el horno de la cocina.':'Open the kitchen oven.',
'Baja al sótano. La puerta está en la cocina.':'Go down to the cellar. The door is in the kitchen.','La cinta sigue en la cámara del trípode, en el sótano.':'The tape is still in the camera on the tripod, in the cellar.',
};
let lang='es';const told=new Set();
export const missing=told;
export const isEn=()=>lang==='en';
export function tr(s){
  if(lang==='es'||!s)return s;if(EN[s])return EN[s];
  let m;if(m=/^Coger la cinta (\d)$/.exec(s))return`Take tape ${m[1]}`;if(m=/^\[E\]   Volver a la cinta (\d)$/.exec(s))return`[E]   Back to tape ${m[1]}`;
  if(!told.has(s)){told.add(s);console.warn('not translated:',s)}return s}
/** every line that is in the page itself */
export function setLang(l){
  lang=l==='en'?'en':'es';document.documentElement.lang=lang;
  for(const id of['menu','pause','opts','over','end']){const W=document.createTreeWalker(document.getElementById(id),NodeFilter.SHOW_TEXT);while(W.nextNode()){const n=W.currentNode;if(n.parentElement.closest('[data-as-is]'))continue;const s=n.es??n.data.trim();if(!/[a-zñ]{2}/i.test(s))continue;n.es=s;n.data=tr(s)}}
  for(const b of document.querySelectorAll('[data-l]')){const on=b.dataset.l===lang;b.classList.toggle('sel',on);b.setAttribute('aria-pressed',on)}}
