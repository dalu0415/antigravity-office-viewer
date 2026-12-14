import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import * as esbuild from "esbuild";

const __dirname = path.dirname(fileURLToPath(import.meta.url));

function resolveOutDir() {
  const args = process.argv.slice(2);
  const flagIdx = args.indexOf("--out-dir");
  if (flagIdx !== -1 && args[flagIdx + 1]) {
    return path.resolve(__dirname, args[flagIdx + 1]);
  }
  const eqArg = args.find((a) => a.startsWith("--out-dir="));
  if (eqArg) {
    return path.resolve(__dirname, eqArg.slice("--out-dir=".length));
  }
  if (process.env.OV_OUT_DIR?.trim()) {
    return path.resolve(__dirname, process.env.OV_OUT_DIR.trim());
  }
  // Dual-mode default: workshop build/source/ -> ../../skill ; standalone repo -> ./office-viewer
  const workshopAgents = path.resolve(__dirname, "..", "..", "..", "..", "AGENTS.md");
  const workshopSkillDir = path.resolve(__dirname, "..", "..", "skill");
  if (fs.existsSync(workshopAgents) && path.basename(path.resolve(__dirname, "..")) === "build") {
    return workshopSkillDir;
  }
  return path.join(__dirname, "office-viewer");
}

function resolveManifestFile(fname) {
  const inManifestDir = path.join(__dirname, "manifest", fname);
  if (fs.existsSync(inManifestDir)) return inManifestDir;
  return path.join(__dirname, fname);
}

// 0. Assert version consistency across package.json, plugin.json, server.ts, and 4 viewers
const pkgJson = JSON.parse(fs.readFileSync(path.join(__dirname, "package.json"), "utf8"));
const pluginJsonPath = resolveManifestFile("plugin.json");
const pluginJson = JSON.parse(fs.readFileSync(pluginJsonPath, "utf8"));
const expectedVer = pkgJson.version;
if (!expectedVer || pluginJson.version !== expectedVer) {
  throw new Error(
    `Version mismatch: package.json=${pkgJson.version} vs plugin.json=${pluginJson.version}`
  );
}
for (const rel of [
  "src/server.ts",
  "src/docx-viewer.ts",
  "src/docx-viewer.html",
  "src/xlsx-viewer.ts",
  "src/xlsx-viewer.html",
  "src/ppt-viewer.ts",
  "src/ppt-viewer.html",
  "src/md-viewer.ts",
  "src/md-viewer.html",
  "src/html-viewer.ts",
  "src/html-viewer.html",
]) {
  const txt = fs.readFileSync(path.join(__dirname, rel), "utf8");
  if (!txt.includes(expectedVer)) {
    throw new Error(`Version string "${expectedVer}" not found in ${rel}`);
  }
}

const outRoot = resolveOutDir();
const serverOutDir = path.join(outRoot, "server");
const uiOutDir = path.join(outRoot, "ui");
const assetsOutDir = path.join(outRoot, "assets");

for (const d of [serverOutDir, uiOutDir, assetsOutDir]) {
  if (fs.existsSync(d)) fs.rmSync(d, { recursive: true, force: true });
  fs.mkdirSync(d, { recursive: true });
}

// 1. Bundle MCP stdio server (self-contained single ESM file)
await esbuild.build({
  entryPoints: [path.join(__dirname, "src", "server.ts")],
  bundle: true,
  platform: "node",
  target: "node20",
  format: "esm",
  outfile: path.join(serverOutDir, "server.mjs"),
  banner: {
    js: 'import { createRequire as __createRequire } from "node:module"; const require = __createRequire(import.meta.url);',
  },
  minify: false,
  logLevel: "info",
});

// Helper: build offline KaTeX CSS with all 20 woff2 fonts inlined as data URIs (CSP-safe)
function buildInlineKatexCss() {
  const katexDist = path.join(__dirname, "node_modules", "katex", "dist");
  const cssPath = path.join(katexDist, "katex.min.css");
  const fontsDir = path.join(katexDist, "fonts");
  const rawCss = fs.readFileSync(cssPath, "utf8");
  let fontCount = 0;
  let totalFontBytes = 0;

  const inlined = rawCss.replace(
    /src:url\(fonts\/([^)]+\.woff2)\)\s*format\("woff2"\)(?:,url\(fonts\/[^)]+\)\s*format\("[^"]+"\))*/g,
    (_full, woff2File) => {
      const fontPath = path.join(fontsDir, woff2File);
      const buf = fs.readFileSync(fontPath);
      fontCount += 1;
      totalFontBytes += buf.byteLength;
      return `src:url("data:font/woff2;base64,${buf.toString("base64")}") format("woff2")`;
    }
  );

  if (fontCount !== 20 || /url\(\s*['"]?fonts\//i.test(inlined)) {
    throw new Error(`KaTeX font inlining check failed (inlined=${fontCount}, remaining fonts/ URL found).`);
  }
  console.log(
    `Inlined ${fontCount} KaTeX woff2 fonts (${(totalFontBytes / 1024).toFixed(1)} KB raw -> ${(
      Buffer.byteLength(inlined, "utf8") / 1024
    ).toFixed(1)} KB CSS)`
  );
  return inlined.replace(/<\/style/gi, "<\\/style");
}

// Helper: bundle browser TS and inline safely into HTML template
async function buildSingleHtml(entryTs, templateHtml, outHtml, extraReplacements = {}) {
  const result = await esbuild.build({
    entryPoints: [entryTs],
    bundle: true,
    platform: "browser",
    target: ["chrome120"],
    format: "iife",
    write: false,
    minify: true,
    define: {
      "process.env.NODE_ENV": '"production"',
      global: "globalThis",
    },
    logLevel: "info",
  });

  const jsCode = result.outputFiles[0].text.replace(/<\/script/gi, "<\\/script");
  let finalHtml = fs.readFileSync(templateHtml, "utf8");
  for (const [token, replacement] of Object.entries(extraReplacements)) {
    if (!finalHtml.includes(token)) {
      throw new Error(`Missing placeholder "${token}" in ${templateHtml}`);
    }
    finalHtml = finalHtml.replace(token, () => replacement);
  }
  const placeholder = "<!-- INLINE_SCRIPT -->";
  if (!finalHtml.includes(placeholder)) {
    throw new Error(`Missing placeholder in ${templateHtml}`);
  }
  finalHtml = finalHtml.replace(placeholder, () => `<script>\n${jsCode}\n</script>`);
  fs.writeFileSync(outHtml, finalHtml, "utf8");
  const kb = (Buffer.byteLength(finalHtml, "utf8") / 1024).toFixed(1);
  console.log(`Built ${path.basename(outHtml)} (${kb} KB)`);
}

await buildSingleHtml(
  path.join(__dirname, "src", "docx-viewer.ts"),
  path.join(__dirname, "src", "docx-viewer.html"),
  path.join(uiOutDir, "docx-viewer.html")
);

await buildSingleHtml(
  path.join(__dirname, "src", "xlsx-viewer.ts"),
  path.join(__dirname, "src", "xlsx-viewer.html"),
  path.join(uiOutDir, "xlsx-viewer.html")
);

await buildSingleHtml(
  path.join(__dirname, "src", "ppt-viewer.ts"),
  path.join(__dirname, "src", "ppt-viewer.html"),
  path.join(uiOutDir, "ppt-viewer.html")
);

const katexInlineStyle = `<style id="katex-inline-style">\n${buildInlineKatexCss()}\n</style>`;
await buildSingleHtml(
  path.join(__dirname, "src", "md-viewer.ts"),
  path.join(__dirname, "src", "md-viewer.html"),
  path.join(uiOutDir, "md-viewer.html"),
  { "<!-- INLINE_KATEX_STYLE -->": katexInlineStyle }
);

await buildSingleHtml(
  path.join(__dirname, "src", "html-viewer.ts"),
  path.join(__dirname, "src", "html-viewer.html"),
  path.join(uiOutDir, "html-viewer.html")
);

// Copy static plugin manifest & metadata into output bundle
for (const fname of ["plugin.json", "mcp_config.json", "LICENSE", "README.md"]) {
  const src = fname === "plugin.json" || fname === "mcp_config.json"
    ? resolveManifestFile(fname)
    : path.join(__dirname, fname);
  if (fs.existsSync(src)) {
    fs.copyFileSync(src, path.join(outRoot, fname));
  }
}
const srcAssets = path.join(__dirname, "assets");
if (fs.existsSync(srcAssets)) {
  for (const f of fs.readdirSync(srcAssets)) {
    fs.copyFileSync(path.join(srcAssets, f), path.join(assetsOutDir, f));
  }
}

const srvKb = (fs.statSync(path.join(serverOutDir, "server.mjs")).size / 1024).toFixed(1);
console.log(`Built clean plugin bundle v${expectedVer} at ${outRoot} (server.mjs: ${srvKb} KB)`);
