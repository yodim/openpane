#!/usr/bin/env node
/* eslint-disable no-undef */
/**
 * Generates public/config.json for local development from .env.local.
 * The dev server proxies /gateway/* to GATEWAY_URL, so the profile points at that proxy.
 */
const fs = require("fs");
const path = require("path");
const { readEnvLocal, ENV_FILE } = require("./env");

const OUT = path.join(__dirname, "..", "public", "config.json");
const DEV_BASE_URL = "https://localhost:3000/gateway/v1";

const env = readEnvLocal();
if (!fs.existsSync(ENV_FILE)) {
  console.error("No .env.local found. Copy .env.local.example to .env.local and fill it in.");
  process.exit(1);
}
if (!env.GATEWAY_URL) {
  console.error("GATEWAY_URL is empty in .env.local.");
  process.exit(1);
}

const config = {
  defaultProfile: {
    name: "Development",
    baseUrl: DEV_BASE_URL,
    ...(env.DEFAULT_MODEL ? { defaultModel: env.DEFAULT_MODEL } : {}),
    locked: false,
  },
};
fs.writeFileSync(OUT, `${JSON.stringify(config, null, 2)}\n`);
console.log(`Wrote public/config.json (baseUrl ${DEV_BASE_URL}, proxied to GATEWAY_URL from .env.local).`);
