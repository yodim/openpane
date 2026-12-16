#!/usr/bin/env node
/* eslint-disable no-undef */
/**
 * Generates an add-in only manifest from manifests/manifest.template.xml.
 *
 * Usage: node manifests/generate.js <target> [baseUrl] [--out <file>] [--id <guid>]
 *        [--name <display name>] [--provider <provider name>] [--support-url <url>] [--version <x.y.z.w>]
 *
 * The id defaults to a stable GUID derived from the target name, so each target (dev, internal,
 * public, ...) can be installed side by side and keeps its identity across regenerations.
 * For the dev target the base URL defaults to https://localhost:<DEV_SERVER_PORT from .env.local>.
 */
const crypto = require("crypto");
const fs = require("fs");
const path = require("path");

const TEMPLATE = path.join(__dirname, "manifest.template.xml");
const ROOT = path.join(__dirname, "..");
const { devBaseUrl } = require("../scripts/env");
const pkg = require("../package.json");

function usage(message) {
  if (message) console.error(`Error: ${message}`);
  console.error("Usage: node manifests/generate.js <target> [baseUrl] [--out file] [--id guid] [--name text]");
  console.error("       [--provider text] [--support-url url] [--version x.y.z.w]");
  process.exit(1);
}

function parseArgs(argv) {
  const positional = [];
  const options = {};
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg.startsWith("--")) {
      const value = argv[i + 1];
      if (value === undefined) usage(`missing value for ${arg}`);
      options[arg.slice(2)] = value;
      i += 1;
    } else {
      positional.push(arg);
    }
  }
  return { positional, options };
}

/** Deterministic RFC 4122 style GUID (version 5 layout) from a name. */
function stableGuid(name) {
  const hash = crypto.createHash("sha1").update(`openpane-manifest:${name}`).digest();
  hash[6] = (hash[6] & 0x0f) | 0x50;
  hash[8] = (hash[8] & 0x3f) | 0x80;
  const hex = hash.subarray(0, 16).toString("hex");
  return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}`;
}

function escapeXml(value) {
  return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function main() {
  const { positional, options } = parseArgs(process.argv.slice(2));
  const [target, givenBaseUrl] = positional;
  if (!target || !/^[a-z0-9-]+$/i.test(target)) usage("a target name such as dev, internal or public is required");
  const rawBaseUrl = givenBaseUrl || (target === "dev" ? devBaseUrl() : undefined);
  if (!rawBaseUrl) usage("a base URL is required, e.g. https://localhost:3000");

  let baseUrl;
  try {
    baseUrl = new URL(rawBaseUrl);
  } catch {
    usage(`invalid base URL: ${rawBaseUrl}`);
  }
  if (baseUrl.protocol !== "https:") usage("the base URL must use https://");
  const base = baseUrl.toString().replace(/\/+$/, "");

  const version = options.version || "1.0.0.0";
  if (!/^\d+(\.\d+){0,3}$/.test(version)) usage("--version must look like 1.0.0.0");
  if (Number(version.split(".")[0]) < 1) usage("--version must be 1.0 or higher (Office rejects lower versions)");
  const id = options.id || stableGuid(target);
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id)) usage("--id must be a GUID");

  const defaultName = target === "dev" ? "OpenPane (dev)" : "OpenPane";
  const values = {
    ID: id,
    VERSION: version,
    BASE_URL: base,
    DISPLAY_NAME: options.name || defaultName,
    PROVIDER_NAME: options.provider || "OpenPane contributors",
    SUPPORT_URL: options["support-url"] || pkg.homepage || `${base}/taskpane.html`,
  };

  let output = fs.readFileSync(TEMPLATE, "utf8");
  output = output.replace(/^<!--.*-->\r?\n/m, "");
  output = output.replace(/\{\{([A-Z_]+)\}\}/g, (match, key) => {
    if (!(key in values)) usage(`unknown placeholder ${match} in template`);
    return escapeXml(values[key]);
  });

  const out = path.resolve(ROOT, options.out || (target === "dev" ? "manifest.xml" : `manifest.${target}.xml`));
  fs.writeFileSync(out, output);
  console.log(`Wrote ${path.relative(ROOT, out)} for target "${target}" (${base}).`);
}

main();
