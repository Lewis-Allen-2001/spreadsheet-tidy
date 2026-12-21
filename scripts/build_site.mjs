// Puts together the web version in _site/ (the TypeScript is compiled into it afterwards by `npm run build`).
// Plain Node, so it works the same in PowerShell, macOS and Linux.
import { cpSync, mkdirSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const root = join(dirname(fileURLToPath(import.meta.url)), "..");
const site = join(root, "_site");

rmSync(site, { recursive: true, force: true });
mkdirSync(site);
// Everything in web/ except the TypeScript sources and configs.
cpSync(join(root, "web"), site, {
  recursive: true,
  filter: (src) => !src.startsWith(join(root, "web", "src")) && !src.endsWith(".json"),
});
cpSync(join(root, "tidy.py"), join(site, "tidy.py"));
cpSync(join(root, "samples", "customers_messy.xlsx"), join(site, "customers_messy.xlsx"));
writeFileSync(join(site, ".nojekyll"), "");
console.log("Copied the page into _site/, compiling the TypeScript next…");
