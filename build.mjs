/**
 * Bundle the add-on for clasp.
 *
 * Apps Script has no module system and no npm, so everything — including
 * @jobo-ai/connector-core — is inlined into a single `Code.gs`. IIFE format
 * keeps the module scope private; Code.ts assigns the handlers Apps Script needs
 * onto `globalThis` explicitly.
 *
 * Also emits an ESM copy under dist-test/ so the pure helpers can be unit tested
 * on Node without an Apps Script runtime.
 */
import { build } from "esbuild";
import { copyFileSync, mkdirSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { createContext, runInContext } from "node:vm";

const root = dirname(fileURLToPath(import.meta.url));
const dist = join(root, "dist");
const distTest = join(root, "dist-test");
const connectorUi = join(root, "..", "packages", "connector-ui");

mkdirSync(dist, { recursive: true });
mkdirSync(distTest, { recursive: true });

// ── The bundle clasp pushes ──────────────────────────────────────────────────
await build({
  entryPoints: [join(root, "src", "Code.ts")],
  outfile: join(dist, "Code.js"),
  bundle: true,
  format: "iife",
  // Apps Script's V8 runtime does not accept ES2020+ syntax in every position;
  // es2019 is the safe floor and costs nothing here.
  target: "es2019",
  platform: "neutral",
  legalComments: "none",
});

// Apps Script expects .gs for server code.
renameSync(join(dist, "Code.js"), join(dist, "Code.gs"));

// ── Top-level declarations for the handlers ──────────────────────────────────
// Apps Script runs a function by name (the onOpen/onInstall triggers, a menu
// item, google.script.run) only if the file declares it at the top level. The
// IIFE's assignments to globalThis happen while the file runs, which is too late:
// an installed add-on never got its menu. So every handler Code.ts puts on
// globalThis also gets an empty top-level declaration here; the assignment then
// replaces it with the real function.
{
  const file = join(dist, "Code.gs");
  const code = readFileSync(file, "utf8");
  const names = [...code.matchAll(/^\s*globals\.(\w+) = \w+;$/gm)].map((m) => m[1]);
  if (!names.includes("onOpen")) {
    throw new Error("Code.gs: no globals.onOpen assignment found; the handler stubs cannot be generated");
  }
  const strict = '"use strict";\n';
  const head = code.startsWith(strict) ? strict : "";
  const stubs = names.map((name) => `function ${name}() {}\n`).join("");
  writeFileSync(file, head + stubs + code.slice(head.length));

  // The stubs must lose to the real handlers once the file has run.
  const context = createContext({});
  runInContext(readFileSync(file, "utf8"), context);
  for (const name of names) {
    const fn = context[name];
    if (typeof fn !== "function" || /^function \w+\(\) \{\}$/.test(String(fn))) {
      throw new Error(`Code.gs: ${name} is still the empty stub after the bundle ran`);
    }
  }
}

// ── HTML: inline the shared UI assets from packages/connector-ui ─────────────
// The HTML files carry @inline markers instead of committed copies, so
// tokens/combobox can never drift from their single source. combobox.js is
// authored as an ES module for its tests; stripping `export ` leaves plain
// function declarations a <script> block can use.
//
// Sidebar.html is the add-on's UI. Callback.html is the page a user lands on
// after Sign in with Jobo, and Welcome.html is the dialog that explains the
// add-on the first time; both are Apps Script templates and need the tokens only.
{
  const inlines = {
    "tokens.css": { marker: "/* @inline:tokens.css */", transform: (s) => s },
    "combobox.css": { marker: "/* @inline:combobox.css */", transform: (s) => s },
    "combobox.js": { marker: "// @inline:combobox.js", transform: (s) => s.replace(/^export /gm, "") },
  };
  const pages = [
    { page: "Sidebar.html", assets: ["tokens.css", "combobox.css", "combobox.js"] },
    { page: "Callback.html", assets: ["tokens.css"] },
    { page: "Welcome.html", assets: ["tokens.css"] },
  ];

  for (const { page, assets } of pages) {
    let html = readFileSync(join(root, "src", page), "utf8");
    for (const file of assets) {
      const { marker, transform } = inlines[file];
      if (!html.includes(marker)) {
        throw new Error(`${page} is missing the inline marker "${marker}" for ${file}`);
      }
      const asset = transform(readFileSync(join(connectorUi, file), "utf8"));
      // A function replacement is inserted as is. A string replacement would
      // read `$&`, `$'` and `` $` `` in the inlined code as replacement patterns.
      html = html.replace(marker, () => asset);
      if (!html.includes(asset)) {
        throw new Error(`${page}: ${file} was not inlined verbatim`);
      }
    }
    writeFileSync(join(dist, page), html);
  }
}

copyFileSync(join(root, "appsscript.json"), join(dist, "appsscript.json"));

// ── Testable ESM copy ────────────────────────────────────────────────────────
await build({
  entryPoints: [join(root, "src", "Code.ts")],
  outfile: join(distTest, "Code.js"),
  bundle: true,
  format: "esm",
  target: "es2022",
  platform: "neutral",
  legalComments: "none",
});

await build({
  entryPoints: [join(root, "src", "Code.test.ts")],
  outfile: join(distTest, "Code.test.js"),
  bundle: true,
  format: "esm",
  target: "es2022",
  platform: "node",
  external: ["node:*"],
  legalComments: "none",
});

console.log("built dist/Code.gs, dist/Sidebar.html, dist/Callback.html, dist/Welcome.html, dist/appsscript.json");
