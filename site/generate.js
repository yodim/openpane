#!/usr/bin/env node
/* eslint-disable no-undef */
/**
 * Writes the landing page of the hosted version: index.html and the two logo files it shows.
 *
 * Usage: node site/generate.js <https Pages URL> <https repository URL> [--out <dir>]
 *
 * The release workflow runs it after the build with the site's own Pages URL and repository, so a
 * fork gets a page that links to its own files. `npm run build` does not include the page: a
 * self-hosted copy of dist/ has its own manifest, and install steps pointing to the public site
 * would mislead its users.
 */
const fs = require("fs");
const path = require("path");

const ROOT = path.join(__dirname, "..");
const LOGOS = {
  "openpane-logo.svg": "design/logo/openpane-logo-horizontal.svg",
  "openpane-logo-dark.svg": "design/logo/openpane-logo-horizontal-dark.svg",
};

function fail(message) {
  console.error(`Error: ${message}`);
  console.error("Usage: node site/generate.js <https Pages URL> <https repository URL> [--out dir]");
  process.exit(1);
}

function checkHttpsUrl(raw, label) {
  let url;
  try {
    url = new URL(raw);
  } catch {
    fail(`invalid ${label}: ${raw}`);
  }
  if (url.protocol !== "https:") fail(`the ${label} must use https://`);
  return url;
}

function escapeHtml(value) {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function main() {
  const args = process.argv.slice(2);
  const outIndex = args.indexOf("--out");
  const outDir = path.resolve(ROOT, outIndex !== -1 ? args[outIndex + 1] || fail("missing value for --out") : "dist");
  const positional = args.filter((arg, i) => i !== outIndex && i !== outIndex + 1);
  if (positional.length !== 2) fail("a Pages URL and a repository URL are required");
  const pagesUrl = checkHttpsUrl(positional[0], "Pages URL");
  const repositoryUrl = checkHttpsUrl(positional[1], "repository URL");

  const values = {
    VERSION: require(path.join(ROOT, "package.json")).version,
    ORIGIN: pagesUrl.origin,
    REPOSITORY_URL: repositoryUrl.toString().replace(/\/+$/, ""),
  };
  const template = fs.readFileSync(path.join(__dirname, "index.template.html"), "utf8");
  const page = template.replace(/\{\{([A-Z_]+)\}\}/g, (_, name) =>
    Object.hasOwn(values, name) ? escapeHtml(values[name]) : fail(`unknown placeholder {{${name}}} in the template`)
  );

  fs.mkdirSync(outDir, { recursive: true });
  fs.writeFileSync(path.join(outDir, "index.html"), page);
  for (const [name, source] of Object.entries(LOGOS)) {
    fs.copyFileSync(path.join(ROOT, source), path.join(outDir, name));
  }
  console.log(`Wrote the landing page to ${path.relative(ROOT, outDir) || "."} (version ${values.VERSION}).`);
}

main();
