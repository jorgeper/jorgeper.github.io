// Hands world-building jobs to a small pool of workers. Falls back to the main thread if workers are blocked.
import { Gen } from './gen.js';

export class Jobs {
  constructor(seed, n = 3, opts = {}) {
    this.seed = seed; this.opts = opts; this.pending = new Map(); this.id = 0; this.queue = []; this.workers = []; this.range = [0, 1500];
    this.local = null;
    try {
      for (let i = 0; i < n; i++) {
        const w = new Worker(new URL('./worker.js', import.meta.url), { type: 'module' });
        w.busy = 0; w.ok = false;
        w.onmessage = (e) => {
          if (e.data.ready) { w.ok = true; this._pump(); return; }
          w.busy--; const p = this.pending.get(e.data.id); this.pending.delete(e.data.id);
          if (p) p.res(e.data.r);
          this._pump();
        };
        w.onerror = () => this._fallback();
        w.postMessage({ op: 'init', seed, opts });
        this.workers.push(w);
      }
      this.timer = setTimeout(() => { if (!this.workers.some((w) => w.ok)) this._fallback(); }, 4000);
    } catch { this._fallback(); }
  }
  _fallback() {
    if (this.local) return;
    this.local = new Gen(this.seed, this.opts);
    this.queue.unshift(...this.pending.values()); this.pending.clear();   // redo whatever was in flight
    for (const w of this.workers) w.terminate();
    this.workers = [];
    this._pump();
  }
  /** Another world: forget all outstanding work and have every worker start over. */
  reset(seed, opts) {
    this.seed = seed; this.opts = opts; this.queue.length = 0; this.pending.clear();
    if (this.local) this.local = new Gen(seed, opts); else for (const w of this.workers) w.postMessage({ op: 'init', seed, opts });
  }
  setRange(a, b) { this.range = [a, b]; }
  run(op, args, pri = 0) {
    return new Promise((res) => {
      const q = this.queue, job = { op, args, pri, res };
      let i = q.length; while (i > 0 && q[i - 1].pri > pri) i--;
      q.splice(i, 0, job);
      this._pump();
    });
  }
  get backlog() { return this.queue.length + this.pending.size; }
  _pump() {
    if (this.local) return;
    for (const w of this.workers) while (w.ok && w.busy < 2 && this.queue.length) this._send(w, this.queue.shift());
  }
  _send(w, job) {
    const id = ++this.id; w.busy++;
    this.pending.set(id, job);
    w.postMessage({ id, op: job.op, args: job.args, sMin: this.range[0], sMax: this.range[1] });
  }
  /** Main-thread fallback: do a little each frame. */
  tick(ms = 4) {
    if (!this.local) return;
    const t = performance.now();
    while (this.queue.length && performance.now() - t < ms) {
      const j = this.queue.shift();
      this.local.sync(this.range[0], this.range[1]);
      j.res(this.local[j.op](...j.args));
    }
  }
}
