/* eslint-disable no-undef */
/** Reads KEY=VALUE pairs from .env.local (if present). Values are never printed. */
const fs = require("fs");
const path = require("path");

const ENV_FILE = path.join(__dirname, "..", ".env.local");

function parseEnv(text) {
  const result = {};
  for (const rawLine of text.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (line === "" || line.startsWith("#")) continue;
    const eq = line.indexOf("=");
    if (eq === -1) continue;
    const key = line.slice(0, eq).trim();
    let value = line.slice(eq + 1).trim();
    if ((value.startsWith('"') && value.endsWith('"')) || (value.startsWith("'") && value.endsWith("'"))) {
      value = value.slice(1, -1);
    }
    result[key] = value;
  }
  return result;
}

function readEnvLocal(file = ENV_FILE) {
  if (!fs.existsSync(file)) return {};
  return parseEnv(fs.readFileSync(file, "utf8"));
}

const DEFAULT_DEV_SERVER_PORT = 3000;

/** Dev server port: DEV_SERVER_PORT from the environment, then .env.local, else 3000. */
function devServerPort(env = readEnvLocal()) {
  const raw = process.env.DEV_SERVER_PORT || env.DEV_SERVER_PORT;
  if (!raw) return DEFAULT_DEV_SERVER_PORT;
  const port = Number(raw);
  if (!Number.isInteger(port) || port < 1 || port > 65535) {
    throw new Error(`DEV_SERVER_PORT must be a port number, got "${raw}".`);
  }
  return port;
}

function devBaseUrl(env) {
  return `https://localhost:${devServerPort(env)}`;
}

module.exports = { parseEnv, readEnvLocal, devServerPort, devBaseUrl, ENV_FILE };
