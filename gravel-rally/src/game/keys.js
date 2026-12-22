// Which key does what. Everything else in the game asks for an action; only this file knows about real keys.
// Kept in the browser with the other settings.
const $ = (i) => document.getElementById(i);

/** id: [what it says, the code the rest of the game listens for, the usual keys]. */
export const ACTIONS = {
  gas: ['Accelerate', 'ArrowUp', ['ArrowUp', 'KeyW']], brake: ['Brake and reverse', 'ArrowDown', ['ArrowDown', 'KeyS']], left: ['Steer left', 'ArrowLeft', ['ArrowLeft', 'KeyA']], right: ['Steer right', 'ArrowRight', ['ArrowRight', 'KeyD']], hand: ['Handbrake', 'Space', ['Space', '']],
  camera: ['Camera', 'KeyC', ['KeyC', '']], wipe: ['Wipe the camera', 'KeyF', ['KeyF', '']], reset: ['Back on the road', 'KeyR', ['KeyR', '']], replay: ['Replay', 'KeyV', ['KeyV', '']], up: ['Gear up', 'KeyE', ['KeyE', '']], down: ['Gear down', 'KeyQ', ['KeyQ', '']], mute: ['Sound on or off', 'KeyM', ['KeyM', '']], pause: ['Pause', 'KeyP', ['KeyP', '']],
};
const PRESETS = {
  usual: {}, qaop: { gas: ['KeyQ', ''], brake: ['KeyA', ''], left: ['KeyO', ''], right: ['KeyP', ''], hand: ['Space', ''], up: ['KeyW', ''], down: ['KeyS', ''], pause: ['', ''] },
  ijkl: { gas: ['KeyI', ''], brake: ['KeyK', ''], left: ['KeyJ', ''], right: ['KeyL', ''], hand: ['Space', ''], up: ['KeyO', ''], down: ['KeyU', ''] },
};
const NAMES = { ArrowUp: 'Up arrow', ArrowDown: 'Down arrow', ArrowLeft: 'Left arrow', ArrowRight: 'Right arrow', Space: 'Space', ShiftLeft: 'Left Shift', ShiftRight: 'Right Shift', ControlLeft: 'Left Ctrl', ControlRight: 'Right Ctrl', AltLeft: 'Left Alt', AltRight: 'Right Alt', Enter: 'Enter', NumpadEnter: 'Numpad Enter', Tab: 'Tab', Backspace: 'Backspace', CapsLock: 'Caps Lock', Semicolon: ';', Quote: "'", Comma: ',', Period: '.', Slash: '/', Backslash: '\\', BracketLeft: '[', BracketRight: ']', Minus: '-', Equal: '=', Backquote: '`' };
const PASS = new Set(['Enter', 'Escape', 'Space', 'ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight']), NEVER = new Set(['Escape', 'MetaLeft', 'MetaRight', 'ContextMenu', 'PrintScreen', 'F5', 'F11', 'F12']);

export class Keys {
  constructor(saved, store) {
    this.store = store; this.map = {}; this.layout = null; this.wait = null; this.onchange = () => {}; this.use(saved && typeof saved === 'object' ? saved : {}, false);
    if (navigator.keyboard && navigator.keyboard.getLayoutMap) navigator.keyboard.getLayoutMap().then((m) => { this.layout = m; this.draw(); this.onchange(); }).catch(() => {});
  }
  use(m, keep = true) { for (const k in ACTIONS) { const v = Array.isArray(m[k]) ? m[k] : ACTIONS[k][2]; this.map[k] = [0, 1].map((i) => (typeof v[i] === 'string' ? v[i] : '')); } this._index(); if (keep) { this.store(this.map); this.draw(); this.onchange(); } }
  _index() { this.by = new Map(); for (const k in this.map) for (const c of this.map[k]) if (c) this.by.set(c, k); }
  /** The code the game listens for, or nothing when this key means nothing. */
  meaning(code) { const a = this.by.get(code); return a ? ACTIONS[a][1] : PASS.has(code) ? code : null; }
  name(code) { if (!code) return ''; if (NAMES[code] && !(this.layout && this.layout.has(code) && !PASS.has(code))) return NAMES[code]; const l = this.layout && this.layout.get(code); if (l) return l.length === 1 ? l.toUpperCase() : l; return code.replace(/^Key|^Digit/, '').replace(/^Numpad/, 'Numpad '); }
  /** What to call the key for an action in a hint. */
  say(action) { return this.name(this.map[action].find((c) => c)) || 'the menu'; }
  get driving() { const [g, b, l, r] = ['gas', 'brake', 'left', 'right'].map((k) => this.map[k]), first = (i) => [g, b, l, r].map((m) => m[i]).join(); const set = (i) => (first(i) === 'ArrowUp,ArrowDown,ArrowLeft,ArrowRight' ? 'Arrow keys' : first(i) === 'KeyW,KeyS,KeyA,KeyD' ? [g, l, b, r].map((m) => this.name(m[i])).join('') : [g, b, l, r].every((m) => m[i]) ? [g, b, l, r].map((m) => this.name(m[i])).join(' ') : ''); return [set(0), set(1)].filter(Boolean).join(' or ') || `${this.say('gas')} ${this.say('brake')} ${this.say('left')} ${this.say('right')}`; }

  // ---- the dialog ---------------------------------------------------------------------------------
  open() { const d = $('keybox'); if (!this.made) this._make(); this.draw(); d.showModal(); }
  _make() {
    this.made = true; const d = $('keybox'), T = $('binds'); for (const k in ACTIONS) { const r = document.createElement('div'), n = document.createElement('span'); n.textContent = ACTIONS[k][0]; r.append(n); for (const i of [0, 1]) { const b = document.createElement('button'); b.type = 'button'; b.dataset.k = k; b.dataset.i = i; b.onclick = () => { this.wait = [k, i]; this.draw(); }; r.append(b); } T.append(r); }
    // Listen before the game does, so that a key pressed here does nothing else.
    addEventListener('keydown', (e) => { if (!d.open || !this.wait) return; e.preventDefault(); e.stopImmediatePropagation(); if (e.repeat) return; const [k, i] = this.wait; this.wait = null; if (e.code === 'Delete' || e.code === 'Backspace') { this.map[k][i] = ''; this._keep(''); } else if (NEVER.has(e.code)) this.draw(e.code === 'Escape' ? '' : 'That key belongs to the computer. Pick another.'); else this._set(k, i, e.code); }, true);
    d.addEventListener('cancel', (e) => { if (this.wait) { e.preventDefault(); this.wait = null; this.draw(); } }); d.addEventListener('close', () => { this.wait = null; }); $('k-done').onclick = () => d.close(); for (const b of document.querySelectorAll('#kpresets button')) b.onclick = () => { this.wait = null; this.use(PRESETS[b.dataset.p]); };
  }
  _set(k, i, code) { let note = ''; const was = this.map[k][i], o = this.by.get(code); if (o && !(o === k && this.map[k][i] === code)) { const j = this.map[o].indexOf(code); this.map[o][j] = o === k ? was : ''; if (o !== k) note = `${this.name(code)} no longer does "${ACTIONS[o][0]}".`; } this.map[k][i] = code; this._keep(note); }
  _keep(note) { this._index(); this.store(this.map); this.draw(note); this.onchange(); }
  draw(note = '') {
    if (!this.made) return; const lost = ['gas', 'brake', 'left', 'right'].filter((k) => !this.map[k].some(Boolean)).map((k) => ACTIONS[k][0].toLowerCase());
    for (const b of $('binds').querySelectorAll('button')) { const { k, i } = b.dataset, w = this.wait && this.wait[0] === k && this.wait[1] === +i, c = this.map[k][i]; b.textContent = w ? 'Press a key' : this.name(c) || 'None'; b.className = w ? 'on' : c ? '' : 'none'; b.setAttribute('aria-label', `${ACTIONS[k][0]}, ${+i ? 'second' : 'first'} key: ${b.textContent}`); }
    for (const b of document.querySelectorAll('#kpresets button')) { const P = PRESETS[b.dataset.p]; b.setAttribute('aria-pressed', Object.keys(ACTIONS).every((k) => { const v = P[k] || ACTIONS[k][2]; return v.every((c, i) => (c || '') === this.map[k][i]); })); }
    $('k-note').textContent = note || (lost.length ? `Nothing is set for: ${lost.join(', ')}.` : this.wait ? 'Press the key you want. Delete clears it, Esc leaves it as it was.' : 'Click a key to change it. Esc always pauses.');
  }
}
