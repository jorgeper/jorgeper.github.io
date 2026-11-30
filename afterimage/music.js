import {openCore} from './core.js';
const core=await openCore();
core.music();
const samples=new Int16Array(core.memory.buffer,core.samples(),64*32000*2).slice();
postMessage(samples,[samples.buffer]);
