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

module.exports = { parseEnv, readEnvLocal, ENV_FILE };
