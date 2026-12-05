import { execFileSync } from "node:child_process";
import { copyFileSync, readFileSync, rmSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";

const CORE_DIR = dirname(dirname(fileURLToPath(import.meta.url)));
const DIST_DIR = join(CORE_DIR, "dist");
const pkg = JSON.parse(readFileSync(join(CORE_DIR, "package.json"), "utf8"));
const PKG_VERSION = String(pkg.version);

rmSync(DIST_DIR, { recursive: true, force: true });

/**
 * Rewrites relative imports to a target specifier and marks them external so
 * secondary entry points (/node, cli) share the exact same class instances and
 * do not duplicate the bundled SheetJS runtime.
 */
function externalRewritePlugin(fromPath, toPath) {
  return {
    name: `external-rewrite-${toPath}`,
    setup(pluginBuild) {
      pluginBuild.onResolve({ filter: /.*/ }, (args) => {
        if (args.path === fromPath) {
          return { path: toPath, external: true };
        }
        return null;
      });
    },
  };
}

// 1. Main entry (browser-safe ESM + CJS; bundles SheetJS 0.20.3, keeps zod external)
// Omit sourcemaps on bundled SheetJS outputs to keep the published tarball lean.
await build({
  entryPoints: [join(CORE_DIR, "src/index.ts")],
  outfile: join(DIST_DIR, "index.js"),
  bundle: true,
  sourcemap: false,
  format: "esm",
  platform: "browser",
  target: "es2022",
  external: ["zod"],
});

await build({
  entryPoints: [join(CORE_DIR, "src/index.ts")],
  outfile: join(DIST_DIR, "index.cjs"),
  bundle: true,
  sourcemap: false,
  format: "cjs",
  platform: "browser",
  target: "es2022",
  external: ["zod"],
});

// 2. Node entry (excel-mapping/node: ESM + CJS, delegating core exports to ../index)
await build({
  entryPoints: [join(CORE_DIR, "src/node/index.ts")],
  outfile: join(DIST_DIR, "node/index.js"),
  bundle: true,
  sourcemap: true,
  format: "esm",
  platform: "node",
  target: "es2022",
  external: ["zod", "node:*"],
  plugins: [externalRewritePlugin("../index.js", "../index.js")],
});

await build({
  entryPoints: [join(CORE_DIR, "src/node/index.ts")],
  outfile: join(DIST_DIR, "node/index.cjs"),
  bundle: true,
  sourcemap: true,
  format: "cjs",
  platform: "node",
  target: "es2022",
  external: ["zod", "node:*"],
  plugins: [externalRewritePlugin("../index.js", "../index.cjs")],
});

// 3. CLI binary (dist/cli.js)
await build({
  entryPoints: [join(CORE_DIR, "src/cli/bin.ts")],
  outfile: join(DIST_DIR, "cli.js"),
  bundle: true,
  sourcemap: true,
  format: "esm",
  platform: "node",
  target: "es2022",
  banner: { js: "#!/usr/bin/env node" },
  define: {
    __EXCEL_MAPPING_VERSION__: JSON.stringify(PKG_VERSION),
  },
  external: ["zod", "node:*"],
  plugins: [
    externalRewritePlugin("../index.js", "./index.js"),
    externalRewritePlugin("../node/index.js", "./node/index.js"),
  ],
});

// 4. TypeScript declaration files (.d.ts) + CJS mirrors (.d.cts)
const tscJs = join(CORE_DIR, "../../node_modules/typescript/bin/tsc");

execFileSync(
  process.execPath,
  [tscJs, "-p", join(CORE_DIR, "tsconfig.build.json"), "--emitDeclarationOnly"],
  {
    cwd: CORE_DIR,
    stdio: "inherit",
  },
);

copyFileSync(join(DIST_DIR, "index.d.ts"), join(DIST_DIR, "index.d.cts"));
copyFileSync(join(DIST_DIR, "node/index.d.ts"), join(DIST_DIR, "node/index.d.cts"));

console.log(
  `Built excel-mapping@${PKG_VERSION} (ESM + CJS + types + CLI; SheetJS 0.20.3 bundled).`,
);
