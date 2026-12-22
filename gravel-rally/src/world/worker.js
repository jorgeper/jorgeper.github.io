import { Gen } from './gen.js';
let gen;
self.onmessage = (e) => {
  const m = e.data;
  if (m.op === 'init') { gen = new Gen(m.seed, m.opts); self.postMessage({ ready: true }); return; }
  gen.sync(m.sMin, m.sMax);
  const r = gen[m.op](...m.args);
  const tr = [];
  for (const k in r) if (r[k] && r[k].buffer) tr.push(r[k].buffer);
  if (r.buffer) tr.push(r.buffer);
  self.postMessage({ id: m.id, r }, tr);
};
