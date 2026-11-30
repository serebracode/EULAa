import { execFileSync } from "node:child_process";
import { mkdirSync, writeFileSync, rmSync } from "node:fs";
try {
  execFileSync(
    process.execPath,
    ["node_modules/typescript/bin/tsc", "-p", "tsconfig.test.json"],
    { stdio: "inherit" },
  );
  mkdirSync(".test-build", { recursive: true });
  writeFileSync(".test-build/package.json", '{"type":"commonjs"}');
  execFileSync(process.execPath, ["--test", "tests/word.test.cjs"], {
    stdio: "inherit",
  });
} finally {
  rmSync(".test-build", { recursive: true, force: true });
}
