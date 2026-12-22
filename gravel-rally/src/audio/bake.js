// Makes the sound effects in the background while the title screen is open, so that Drive starts at once. Several of these share the list.
import { make, RATE, LOOPS, ONCE } from './audio.js';

onmessage = ({ data: [me, of] }) => {
  const list = []; const add = (k, f) => list.push([k, f]);
  for (const k of LOOPS) for (let c = 0; c < 2; c++) add(k + c, () => make.loopFade(make[k](RATE), (RATE * 0.25) | 0));
  for (let c = 0; c < 2; c++) add('ir' + c, () => make.forestIR(RATE, c));
  for (const [k, n] of ONCE) for (let i = 0; i < n; i++) add(k + i, () => make[k](RATE));
  list.forEach(([k, f], i) => { if (i % of === me) { const a = f(); postMessage({ k, a }, [a.buffer]); } }); postMessage(null);
};
