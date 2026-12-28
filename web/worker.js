const runtime = fetch("macrorun.wasm").then(async (response) => {
  if (!response.ok) throw new Error("Could not load Macrorun. Reload the page to try again.");
  const { instance } = await WebAssembly.instantiate(await response.arrayBuffer());
  return instance.exports;
});
runtime.catch(() => { /* Requests report this error to the page. */ });

self.onmessage = async ({ data }) => {
  try {
    const engine = await runtime;
    const { file, ...request } = data;
    const write = (index, bytes) => {
      const pointer = engine.room(index, bytes.length);
      new Uint8Array(engine.memory.buffer, pointer, bytes.length).set(bytes);
    };
    write(0, new Uint8Array(await file.arrayBuffer()));
    write(1, new TextEncoder().encode(JSON.stringify(request)));
    const time = new Date();
    engine.process(25569 + (time.getTime() - time.getTimezoneOffset() * 60000) / 86400000);
    const view = (index) => new Uint8Array(engine.memory.buffer, engine.out(index), engine.len(index));
    const report = JSON.parse(new TextDecoder().decode(view(0)));
    const workbook = view(1).slice().buffer;
    self.postMessage({ report, workbook }, [workbook]);
  } catch (error) {
    self.postMessage({ report: { error: error.message || "Macrorun stopped unexpectedly." } });
  }
};
