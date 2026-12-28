// Compare the native CLI and WASM on the same Excel-authored fixtures.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmdirSync, unlinkSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const fixtures = new URL("./excel/", import.meta.url);
const cases = JSON.parse(readFileSync(new URL("cases.json", fixtures), "utf8"));
const defaultBinary = process.platform === "win32" ? "macrorun.exe" : "macrorun";
const binary = process.argv[2] ?? fileURLToPath(new URL(`../target/release/${defaultBinary}`, import.meta.url));
const wasm = readFileSync(new URL("../web/macrorun.wasm", import.meta.url));
const { instance: { exports: runtime } } = await WebAssembly.instantiate(wasm);
const encoder = new TextEncoder();

function runWasm(bytes, name, macro) {
  for (const [slot, input] of [bytes, encoder.encode(JSON.stringify({ name, macro }))].entries()) {
    const address = runtime.room(slot, input.length);
    new Uint8Array(runtime.memory.buffer, address, input.length).set(input);
  }
  runtime.process(45842);
  const read = (slot) => Buffer.from(new Uint8Array(runtime.memory.buffer, runtime.out(slot), runtime.len(slot)));
  return { report: JSON.parse(read(0)), result: read(1) };
}

const directory = mkdtempSync(join(tmpdir(), "macrorun-web-parity-"));
const output = join(directory, "result.xlsx");
let passed = 0;
try {
  for (const { file } of cases.workbooks) {
    const input = fileURLToPath(new URL(file, fixtures));
    const bytes = readFileSync(input);
    for (const macro of cases.macros) {
      const report = JSON.parse(execFileSync(binary, [input, macro, "--json", "-o", output], {
        encoding: "utf8", timeout: 15000,
      }));
      try {
        const web = runWasm(bytes, file, macro);
        assert.deepStrictEqual(web.report, report, `${file}: ${macro} output report`);
        assert.ok(web.result.equals(readFileSync(output)), `${file}: ${macro} workbook bytes differ`);
        passed++;
      } finally {
        unlinkSync(output);
      }
    }
  }
} finally {
  rmdirSync(directory);
}
console.log(`Native CLI and WASM matched for all ${passed} Excel-authored workbook runs.`);
