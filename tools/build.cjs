/** Genera un directorio desplegable por clasp sin alterar el código fuente. */
const fs = require("node:fs");
const path = require("node:path");
const manifest = require("./build-manifest.cjs");
const { checkBaseManifest } = require("./deployment-policy.cjs");
const root = path.resolve(__dirname, "..");
const outputRoot = path.join(root, "dist");
const seen = new Set();

function safePath(relative) {
  if (!relative || path.isAbsolute(relative) || relative.split(/[\\/]/).includes("..")) {
    throw new Error(`Ruta no permitida en el manifiesto: ${relative}`);
  }
  return path.resolve(root, relative);
}

for (const [source, destination] of manifest) {
  safePath(source);
  safePath(destination);
  if (!source.startsWith("src/") || seen.has(destination)) {
    throw new Error(`Entrada inválida o duplicada: ${source} -> ${destination}`);
  }
  if (!fs.existsSync(safePath(source))) {
    throw new Error(`Falta archivo fuente: ${source}`);
  }
  seen.add(destination);
}

const config = checkBaseManifest();
if (config.runtimeVersion !== "V8") throw new Error("Apps Script debe utilizar V8.");

const { transformSync } = require("esbuild");
fs.rmSync(outputRoot, { recursive: true, force: true });
for (const [source, destination] of manifest) {
  const to = path.join(outputRoot, destination);
  fs.mkdirSync(path.dirname(to), { recursive: true });
  if (!destination.startsWith("Frontend/")) {
    fs.copyFileSync(safePath(source), to);
    continue;
  }
  let html = fs.readFileSync(safePath(source), "utf8");
  if (destination === "Frontend/views/HomeDashboard.html") {
    const summarySource = fs.readFileSync(safePath("src/shared/home/DashboardModel.js"), "utf8");
    html = "<script>\n" + summarySource + "</script>\n" + html;
  }
  if (destination === "Frontend/_HomeCurrency.html") {
    html = "<script>\n" + fs.readFileSync(safePath("src/shared/home/Currency.js"), "utf8") + "</script>\n" + html;
  }
  const compile = (code, loader) => transformSync(code, {
    loader, sourcefile: source, target: "es2020",
    minifyWhitespace: true, minifySyntax: true, legalComments: "inline",
  }).code.trim();
  const output = html
    .replace(/<script type="text\/babel">([\s\S]*?)<\/script>/g, (_, jsx) =>
      "<script>\n" + compile(jsx, "jsx") + "\n</script>")
    .replace(/<style>([\s\S]*?)<\/style>/g, (_, css) =>
      "<style>\n" + compile(css, "css") + "\n</style>");
  fs.writeFileSync(to, output);
}

// React UMD is pinned by the lockfile and runs within the Apps Script document.
const react = ["react", "react-dom"].map(name => {
  const root = path.dirname(require.resolve(name + "/package.json"));
  return fs.readFileSync(path.join(root, "umd", name + ".production.min.js"), "utf8");
}).join("\n;\n");
fs.writeFileSync(path.join(outputRoot, "Frontend/_ReactProduction.html"), "<script>\n" + react + "\n</script>\n");
console.log(`HOME_BUILD_OK: ${manifest.length + 1} archivos en dist/`);
