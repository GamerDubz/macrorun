// node bench/bench.mjs [--runs 9] [--binary FILE] [--wasm FILE] [--save]
import { basename, give, join, readFileSync, root, run } from "./harness.mjs";

function macro(name, path, macro) {
  const data = readFileSync(join(root, path));
  const request = Buffer.from(JSON.stringify({ name: basename(path), macro }));
  const page = (engine) => (give(engine, data, 0), give(engine, request, 1), engine.process(45842), 2);
  return { name, args: [`../../${path}`, macro, "--json", "-o", "result.xlsx"], writes: ["result.xlsx"], wasm: page };
}
await run("macrorun", [
  macro("ledger saved by Excel", "tests/excel/ledger.xlsm", "LedgerScenarios.TransformRanges"),
  // Airport elevations from OurAirports, which are in the public domain.
  macro("statistics of 24,000 rows", "bench/inputs/airport-elevations.xlsm", "AirportSummary.CalculateElevations"),
]);
