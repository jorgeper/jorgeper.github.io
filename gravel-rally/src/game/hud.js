// On-screen instruments: rev counter, distance, pace notes and pop-ups.
import { clamp, lerp, damp } from '../core/util.js';
import { Notes, COLOR } from './notes.js';
const $ = (i) => document.getElementById(i), num = (v) => Math.round(v).toLocaleString('en-US'), F = (w, s) => `${w} ${s}px "Barlow Condensed","Arial Narrow",sans-serif`;
export class Hud {
  constructor() { this.dial = $('dial'); this.g = this.dial.getContext('2d'); this.r = 0; this.key = ''; this.kmT = ''; }
  setCar(spec) {
    // The dial face is drawn once; only the needle, gear and speed move.
    const px = Math.round(230 * Math.min(2, devicePixelRatio || 1)); this.dial.width = this.dial.height = px; this.px = px; this.spec = spec; const c = this.face = document.createElement('canvas'); c.width = c.height = px; const g = c.getContext('2d'), R = px / 2; g.translate(R, R); const w = spec.id === 'wrc', max = this.max = Math.ceil(spec.engine.limit / 1000) * 1000, red = spec.engine.redline;
    g.fillStyle = 'rgba(8,11,14,.62)'; g.beginPath(); g.arc(0, 0, R * 0.98, 0, 7); g.fill(); g.lineWidth = R * 0.035; g.strokeStyle = w ? 'rgba(255,255,255,.28)' : 'rgba(214,218,222,.8)'; g.beginPath(); g.arc(0, 0, R * 0.955, 0, 7); g.stroke();
    const A = this.A = (r) => lerp(2.36, 7.07, r / max); g.strokeStyle = '#e0392d'; g.lineWidth = R * 0.075; g.beginPath(); g.arc(0, 0, R * 0.83, A(red), A(max)); g.stroke();
    for (let r = 0; r <= max; r += 250) { const a = A(r), big = r % 1000 === 0, l = big ? 0.15 : r % 500 === 0 ? 0.09 : 0.05; g.strokeStyle = r >= red ? '#fff' : '#f2f4f4'; g.lineWidth = R * (big ? 0.022 : 0.010); g.beginPath(); g.moveTo(Math.cos(a) * R * 0.87, Math.sin(a) * R * 0.87); g.lineTo(Math.cos(a) * R * (0.87 - l), Math.sin(a) * R * (0.87 - l)); g.stroke(); if (big) { g.fillStyle = r >= red ? '#ff6a5e' : '#fff'; g.font = F(600, R * 0.17); g.textAlign = 'center'; g.textBaseline = 'middle'; g.fillText(r / 1000, Math.cos(a) * R * 0.61, Math.sin(a) * R * 0.61); } }
  }
  draw(car, dt) {
    const g = this.g, P = this.px, R = P / 2, sp = this.spec; this.r += (clamp(car.rpm, 0, this.max) - this.r) * damp(32, dt); g.setTransform(1, 0, 0, 1, 0, 0); g.clearRect(0, 0, P, P); g.drawImage(this.face, 0, 0); g.translate(R, R);
    const gear = car.shiftT > 0 ? car.shiftTo : car.gear, hot = car.rpm > sp.shiftUp * 0.97; g.textAlign = 'center'; g.textBaseline = 'middle'; g.fillStyle = hot ? '#ff5a4c' : '#fff'; g.font = F('italic 700', R * 0.56); g.fillText(gear === 0 ? 'R' : gear === 1 ? 'N' : gear - 1, -R * 0.02, -R * 0.10); g.fillStyle = '#fff'; g.font = F(700, R * 0.30); g.fillText(Math.round(car.speed * 3.6), 0, R * 0.50); g.font = F(500, R * 0.145); g.fillStyle = '#d3d8dc'; g.fillText('km/h', 0, R * 0.71);
    const a = this.A(this.r); g.rotate(a); g.fillStyle = '#ff4a35'; g.shadowColor = '#0009'; g.shadowBlur = R * 0.05; g.beginPath(); g.moveTo(R * 0.34, -R * 0.022); g.lineTo(R * 0.86, -R * 0.007); g.lineTo(R * 0.86, R * 0.007); g.lineTo(R * 0.34, R * 0.022); g.fill(); g.shadowBlur = 0;
  }
  /** The road from above, turned so that ahead is up: bends in their pace-note colours, water blue, mud brown. */
  map(car, land, dt) {
    const c = $('map'); if (c.hidden) return; const px = Math.round((c.clientWidth || 190) * Math.min(2, devicePixelRatio || 1)); if (c.width !== px) c.width = c.height = px; const g = c.getContext('2d'), R = px / 2, road = land.road, s0 = car.s;
    const head = Math.atan2(car.Z.x, car.Z.z), go = car.speed > 4 && car.vF > 0 ? Math.atan2(car.vel.x, car.vel.z) : head; let d = go - (this.my ?? go); while (d > Math.PI) d -= Math.PI * 2; while (d < -Math.PI) d += Math.PI * 2; const y = this.my = (this.my ?? go) + d * damp(5, dt), cs = Math.cos(y), sn = Math.sin(y), K = R / 118;
    const at = (x, z) => { const dx = x - car.pos.x, dz = z - car.pos.z; return [R - (dx * cs - dz * sn) * K, R * 1.32 - (dx * sn + dz * cs) * K]; };
    g.setTransform(1, 0, 0, 1, 0, 0); g.clearRect(0, 0, px, px); g.save(); g.beginPath(); g.arc(R, R, R * 0.965, 0, 7); g.fillStyle = 'rgba(8,11,14,.62)'; g.fill(); g.clip(); g.lineCap = g.lineJoin = 'round';
    const line = (a, b, col, w, st = 4) => { g.beginPath(); for (let s = a, i = 0; ; s = Math.min(s + st, b), i++) { const p = road.pt(s), q = at(p.x, p.z); if (i) g.lineTo(q[0], q[1]); else g.moveTo(q[0], q[1]); if (s >= b) break; } g.strokeStyle = col; g.lineWidth = w; g.stroke(); };
    const a = Math.max(road.base, s0 - 90), b = s0 + 270; line(a, b, '#000a', R * 0.17); line(a, b, '#f4f6f6', R * 0.105);
    for (const f of road.features) if (f.s > a && f.s < b) { if (f.type === 'mud') line(f.s - f.w, f.s + f.w, '#b9803f', R * 0.105); else if (f.type === 'ford') line(f.s - 8 - (f.L || 0), f.s + 8 + (f.L || 0), '#4fb2ea', R * 0.13); }
    for (const n of road.corners) if (n.end > a && n.s < b && n.grade < 6) line(Math.max(a, n.s), Math.min(b, n.end), COLOR[n.grade], R * 0.105);
    for (const p of road.puddles) if (!p.ford && p.s > a && p.s < b && p.rs * p.rl > 2.4) { const r = road.pt(p.s), q = at(r.x + Math.cos(r.th) * p.lat, r.z - Math.sin(r.th) * p.lat); g.fillStyle = '#2f97d6'; g.beginPath(); g.arc(q[0], q[1], R * (p.rl > 3 ? 0.05 : 0.028), 0, 7); g.fill(); }
    for (const f of road.features) if (f.s > a && f.s < b && (f.type === 'jump' || f.type === 'bumps')) { const r = road.pt(f.s), q = at(r.x, r.z), z = R * 0.085; g.fillStyle = '#fff'; g.strokeStyle = '#0b1013'; g.lineWidth = R * 0.025; g.beginPath(); g.moveTo(q[0], q[1] - z); g.lineTo(q[0] + z, q[1] + z * 0.75); g.lineTo(q[0] - z, q[1] + z * 0.75); g.closePath(); g.stroke(); g.fill(); }
    for (const s of this.checks || []) if (s > a && s < b) { const r = road.pt(s), l = at(r.x + Math.cos(r.th) * 13, r.z - Math.sin(r.th) * 13), m = at(r.x - Math.cos(r.th) * 13, r.z + Math.sin(r.th) * 13); for (const [w, col] of [[0.075, '#0b1013'], [0.045, '#ffd23c']]) { g.strokeStyle = col; g.lineWidth = R * w; g.beginPath(); g.moveTo(l[0], l[1]); g.lineTo(m[0], m[1]); g.stroke(); } }
    if (Math.abs(car.lat) > 9) { const r = road.pt(s0), q = at(r.x, r.z); g.setLineDash([R * 0.05, R * 0.05]); g.strokeStyle = '#ff6a5e'; g.lineWidth = R * 0.03; g.beginPath(); g.moveTo(R, R * 1.32); g.lineTo(q[0], q[1]); g.stroke(); g.setLineDash([]); }
    g.translate(R, R * 1.32); let h = head - y; g.rotate(-h); g.fillStyle = '#ff4a35'; g.strokeStyle = '#fff'; g.lineWidth = R * 0.03; g.beginPath(); g.moveTo(0, -R * 0.15); g.lineTo(R * 0.10, R * 0.11); g.lineTo(0, R * 0.055); g.lineTo(-R * 0.10, R * 0.11); g.closePath(); g.stroke(); g.fill(); g.restore();
    g.lineWidth = R * 0.03; g.strokeStyle = 'rgba(255,255,255,.35)'; g.beginPath(); g.arc(R, R, R * 0.965, 0, 7); g.stroke();
  }
  distance(m, best) { const t = (m / 1000).toFixed(m < 1e5 ? 1 : 0); if (t !== this.kmT) { this.kmT = t; $('km').textContent = t; } const b = best > 100 ? `Best ${(best / 1000).toFixed(1)} km` : ''; if (b !== this.bT) { this.bT = b; $('best').textContent = b; } }
  /** The run so far, top right. It counts up to what has just been banked. */
  score(n, best, snap = false) {
    const from = this.scN ?? 0; if (snap) this.scN = n; else if (n !== from) this.scN = Math.abs(n - from) < 25 ? n : from + (n - from) * 0.09; const t = num(this.scN); if (t !== this.scT) { this.scT = t; $('sc').textContent = t; } const b = best > 0 ? `Best ${num(best)}` : ''; if (b !== this.scB) { this.scB = b; $('scbest').textContent = b; }
  }
  /** What is not banked yet: { pts, x, k: time left before it is, 0 to 1, what }. null: nothing, with what became of it. */
  chain(c, end = 0, big = false) {
    const e = $('chain'); if (c) { if (this.chE) { this.chE = 0; e.classList.remove('won', 'lost'); } if (!this.chOn) { this.chOn = true; e.classList.add('on'); } const p = num(c.pts); if (p !== this.chP) { this.chP = p; $('ch-n').textContent = p; } if (c.x !== this.chX) { this.chX = c.x; const x = $('ch-x'); x.textContent = c.x > 1 ? `×${c.x}` : ''; x.style.animation = 'none'; void x.offsetWidth; x.style.animation = ''; e.style.setProperty('--x', Math.min(1, (c.x - 1) / 7)); } if (c.what !== this.chW) { this.chW = c.what; $('ch-w').textContent = c.what; } e.style.setProperty('--k', c.k.toFixed(3)); return; }
    if (!end) { if (this.chOn) { this.chOn = false; e.classList.remove('on', 'won', 'lost'); } return; }
    this.chOn = false; this.chX = this.chP = this.chW = null; $('ch-n').textContent = (end > 0 ? '+' : '−') + num(Math.abs(end)); $('ch-x').textContent = ''; $('ch-w').textContent = end > 0 ? (big ? 'Best chain yet' : 'Banked') : 'Lost'; e.style.setProperty('--k', 0); e.classList.remove('won', 'lost'); void e.offsetWidth; e.classList.add(end > 0 ? 'won' : 'lost'); const id = (this.chE = performance.now()); setTimeout(() => { if (this.chE === id) { this.chE = 0; e.classList.remove('on', 'won', 'lost'); } }, 1300);
  }
  /** Seconds left, and how far it is to the next checkpoint. null: no clock in this run. */
  clock(left, away) {
    const e = $('clock'), on = left !== null; if (on !== this.ckOn) { this.ckOn = on; e.hidden = !on; $('hud').classList.toggle('timed', on); } if (!on) return; const t = left < 10 ? left.toFixed(1) : left < 60 ? String(Math.ceil(left)) : `${Math.floor(Math.ceil(left) / 60)}:${String(Math.ceil(left) % 60).padStart(2, '0')}`; if (t !== this.ckT) { this.ckT = t; $('ck').textContent = t; e.classList.toggle('low', left < 10); }
    const d = away == null ? '' : `Checkpoint ${away < 1000 ? Math.round(away / 10) * 10 + ' m' : (away / 1000).toFixed(1) + ' km'}`; if (d !== this.ckD) { this.ckD = d; $('ckd').textContent = d; }
  }
  clockPlus(t) { const e = $('ckp'); e.textContent = `+${t}`; e.style.animation = 'none'; void e.offsetWidth; e.style.animation = ''; }
  /** key: which key brakes, for as long as that is news. */
  brake(on, key = '') { if (on === this.brOn) return; this.brOn = on; const e = $('brake'); if (on) { e.firstElementChild.textContent = 'Brake'; e.lastElementChild.textContent = key; } e.classList.toggle('on', on); $('notes').classList.toggle('hot', on); }
  notes(list, s) { // rebuild only when the set of notes changes; distances tick on their own
    const L = list.filter((n) => !n.quiet && n.end > s + 2 && n.s - s < 420).slice(0, 3), k = L.map((n) => n.s | 0).join(); if (k !== this.key) { this.key = k; $('notes').innerHTML = L.map((n) => { const i = Notes.icon(n); return `<div class="n" style="color:${i.col}">${i.svg}<b>${i.txt}</b>${i.sub ? `<small>${i.sub}</small>` : ''}<em></em></div>`; }).join(''); this.em = [...$('notes').querySelectorAll('em')]; } L.forEach((n, i) => { const d = n.s - s, t = d > 12 ? Math.round(d / 10) * 10 + ' m' : ''; if (this.em[i] && this.em[i].textContent !== t) this.em[i].textContent = t; });
  }
  pop(txt, sub = '', secs = 0) { const p = document.createElement('p'); p.textContent = txt; if (sub) { const s = document.createElement('small'); s.textContent = sub; p.append(s); } const h = $('pop'); while (h.children.length > 1) h.firstChild.remove(); h.append(p); if (secs) p.style.animationDuration = secs + 's'; setTimeout(() => p.remove(), secs ? secs * 1000 : 1900); }
  hint(t) { const h = $('hint'); if (t) h.textContent = t; h.classList.toggle('on', !!t); }
  count(t) { const c = $('count'); c.innerHTML = ''; if (t) { const s = document.createElement('span'); s.textContent = t; if (String(t).length > 3) s.className = 'long'; c.append(s); } }
}
