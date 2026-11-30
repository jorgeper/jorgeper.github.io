export async function openCore(){
  const response=await fetch(new URL('core.wasm',import.meta.url));
  if(!response.ok)throw new Error('Demo core failed to load');
  let memory;
  const imports={wasi_snapshot_preview1:{random_get(address,length){
    crypto.getRandomValues(new Uint8Array(memory.buffer,address,length));
    return 0;
  }}};
  const {instance}=await WebAssembly.instantiate(await response.arrayBuffer(),imports);
  memory=instance.exports.memory;
  instance.exports._initialize();
  return instance.exports;
}
