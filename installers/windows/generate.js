#!/usr/bin/env node
/* eslint-disable no-undef */
/**
 * Writes the Windows installer scripts for a hosted manifest:
 * Install-OpenPane.cmd and Uninstall-OpenPane.cmd, with Windows line endings.
 *
 * Usage: node installers/windows/generate.js <https manifest URL> [--out <dir>]
 *
 * The release workflow runs it with <GitHub Pages URL>/manifest.xml, so a fork gets scripts that
 * point to its own site.
 */
const fs = require("fs");
const path = require("path");

const ROOT = path.join(__dirname, "..", "..");
const SCRIPTS = ["Install-OpenPane.cmd", "Uninstall-OpenPane.cmd"];

function fail(message) {
  console.error(`Error: ${message}`);
  console.error("Usage: node installers/windows/generate.js <https manifest URL> [--out dir]");
  process.exit(1);
}

function checkManifestUrl(raw) {
  let url;
  try {
    url = new URL(raw);
  } catch {
    fail(`invalid manifest URL: ${raw}`);
  }
  if (url.protocol !== "https:") fail("the manifest URL must use https://");
  const value = url.toString();
  // These characters change the meaning of a .cmd line; a plain URL never needs them.
  if (/[%"^&|<>!\s]/.test(value)) fail(`the manifest URL contains a character that is unsafe in a .cmd file: ${value}`);
  return value;
}

function main() {
  const args = process.argv.slice(2);
  const outIndex = args.indexOf("--out");
  const outDir = path.resolve(ROOT, outIndex !== -1 ? args[outIndex + 1] || fail("missing value for --out") : ".");
  const positional = args.filter((arg, i) => i !== outIndex && i !== outIndex + 1);
  if (positional.length !== 1) fail("one manifest URL is required");
  const manifestUrl = checkManifestUrl(positional[0]);

  fs.mkdirSync(outDir, { recursive: true });
  for (const name of SCRIPTS) {
    const template = fs.readFileSync(path.join(__dirname, `${name}.template`), "utf8");
    const output = template.replace(/\{\{MANIFEST_URL\}\}/g, manifestUrl).replace(/\r?\n/g, "\r\n");
    if (/\{\{[A-Z_]+\}\}/.test(output)) fail(`unknown placeholder left in ${name}.template`);
    fs.writeFileSync(path.join(outDir, name), output);
    console.log(`Wrote ${path.relative(ROOT, path.join(outDir, name))} (${manifestUrl}).`);
  }
}

main();
