/**
 * Bundles the WordInWeb core (@wordinweb/core, Apache-2.0) + the vanilla
 * WordInWeb controller (../src/js/index.ts) into ONE self-contained browser-global
 * IIFE that the H5/Tesserae WordInWebEditor wrapper embeds as a resource:
 *
 *   assets/js/wordinweb.js       -> window.wordinweb   (readable, Debug builds)
 *   assets/js/wordinweb.min.js   -> window.wordinweb   (minified, Release builds)
 *
 * Self-contained by design (the CEO's requirement): everything is inlined —
 * no external imports, no runtime network/CDN, no WASM, and NO JavaScript UI
 * framework (React/Vue). The WordInWeb layout metrics are embedded in the core,
 * so pagination matches Word without loading font files.
 *
 * Run with:  npm run bundle   (from the Tesserae.WordInWeb/ folder)
 */
import { build } from "esbuild";
import { fileURLToPath } from "node:url";
import { dirname, resolve } from "node:path";
import fs from "node:fs";

const here = dirname(fileURLToPath(import.meta.url));
const entry = resolve(here, "../src/js/index.ts");
const outDir = resolve(here, "../assets/js");
const coreNodeModules = resolve(here, "../../packages/wordinweb-core/node_modules");
const selfNodeModules = resolve(here, "../node_modules");

// @wordinweb/core sources use NodeNext ".js" specifiers that point at ".ts"
// files — rewrite relative ".js" imports to their ".ts" source on resolve.
const jsToTs = {
  name: "js-to-ts",
  setup(b) {
    b.onResolve({ filter: /\.js$/ }, (args) => {
      if (args.kind === "entry-point" || !args.path.startsWith(".")) return;
      const base = resolve(args.resolveDir, args.path);
      const ts = base.replace(/\.js$/, ".ts");
      if (fs.existsSync(ts)) return { path: ts };
      if (fs.existsSync(base)) return { path: base };
      return;
    });
  },
};

const common = {
  entryPoints: [entry],
  bundle: true,
  format: "iife",
  platform: "browser",
  target: "es2020",
  legalComments: "none",
  plugins: [jsToTs],
  nodePaths: [coreNodeModules, selfNodeModules],
  loader: { ".ttf": "binary", ".woff": "binary", ".woff2": "binary", ".bin": "binary" },
  logLevel: "info",
};

fs.mkdirSync(outDir, { recursive: true });

await build({ ...common, outfile: resolve(outDir, "wordinweb.js"), minify: false });
await build({ ...common, outfile: resolve(outDir, "wordinweb.min.js"), minify: true });

for (const f of ["wordinweb.js", "wordinweb.min.js"]) {
  const p = resolve(outDir, f);
  const kb = (fs.statSync(p).size / 1024).toFixed(0);
  console.log(`  ${f}  ${kb} KB`);
}
console.log("WordInWeb bundle OK (self-contained, no external deps).");
