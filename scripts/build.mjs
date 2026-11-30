import * as esbuild from "esbuild";
import * as fs from "node:fs";
import * as path from "node:path";
import { fileURLToPath } from "node:url";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, "..");
const DIST = path.join(ROOT, "dist");

fs.mkdirSync(DIST, { recursive: true });

// 1. Bundle Node MCP server into standalone dist/server.mjs
await esbuild.build({
  entryPoints: [path.join(ROOT, "src", "server.ts")],
  bundle: true,
  platform: "node",
  target: "node20",
  format: "esm",
  outfile: path.join(DIST, "server.mjs"),
  banner: {
    js: `import { createRequire as __wvCreateRequire } from "node:module"; const require = __wvCreateRequire(import.meta.url);`,
  },
  logLevel: "info",
});

// 2. Bundle browser viewer script (ESM IIFE, zero external requests)
const clientRes = await esbuild.build({
  entryPoints: [path.join(ROOT, "src", "viewer.ts")],
  bundle: true,
  platform: "browser",
  target: "es2022",
  format: "iife",
  minify: true,
  write: false,
  logLevel: "info",
});

const jsCode = clientRes.outputFiles[0].text;
const cssCode = fs.readFileSync(path.join(ROOT, "src", "styles.css"), "utf8");
const template = fs.readFileSync(path.join(ROOT, "src", "viewer.html"), "utf8");

// Prevent accidental </script> termination inside bundled JS
const safeJs = jsCode.replace(/<\/script/gi, "<\\/script");
const safeCss = cssCode.replace(/<\/style/gi, "<\\/style");

const finalHtml = template
  .replace("/*__INLINE_CSS__*/", () => safeCss)
  .replace("/*__INLINE_JS__*/", () => safeJs);

const outHtml = path.join(DIST, "viewer.html");
fs.writeFileSync(outHtml, finalHtml, "utf8");

const serverSize = (fs.statSync(path.join(DIST, "server.mjs")).size / 1024).toFixed(1);
const htmlSize = (fs.statSync(outHtml).size / 1024).toFixed(1);
console.log(`Built dist/server.mjs (${serverSize} KB) and dist/viewer.html (${htmlSize} KB)`);
