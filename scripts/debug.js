#!/usr/bin/env node
/* eslint-disable no-undef */
/**
 * `npm start` / `npm stop`.
 *
 * Windows and Mac: delegates to office-addin-debugging with the configured dev server port.
 * WSL: office-addin-debugging cannot sideload from Linux, so this starts the dev server in WSL
 * (WSL forwards localhost ports to Windows), trusts the dev CA in the Windows user store,
 * registers manifest.xml as a developer add-in for desktop Office and opens the app.
 *
 * Usage: node scripts/debug.js start|stop [desktop|web] [--app word|excel|powerpoint] [other options]
 */
const { spawn, spawnSync, execFileSync } = require("child_process");
const crypto = require("crypto");
const fs = require("fs");
const https = require("https");
const net = require("net");
const os = require("os");
const path = require("path");
const { devServerPort } = require("./env");

const ROOT = path.join(__dirname, "..");
const MANIFEST = path.join(ROOT, "manifest.xml");
const CA_CERT = path.join(os.homedir(), ".office-addin-dev-certs", "ca.crt");
const WEF_KEY = "HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer";
const APPS = { word: "winword", excel: "excel", powerpoint: "powerpnt" };

function fail(message) {
  console.error(`Error: ${message}`);
  process.exit(1);
}

function isWsl() {
  return process.platform === "linux" && /microsoft/i.test(os.release());
}

function portInUse(port) {
  return new Promise((resolve) => {
    const socket = net.connect({ host: "localhost", port });
    socket.once("connect", () => {
      socket.destroy();
      resolve(true);
    });
    socket.once("error", () => resolve(false));
  });
}

/** "free", "ours" (an HTTPS server serving taskpane.html) or "other". */
async function probePort(port) {
  if (!(await portInUse(port))) return "free";
  return new Promise((resolve) => {
    const request = https.get(
      { host: "localhost", port, path: "/taskpane.html", rejectUnauthorized: false, timeout: 3000 },
      (response) => {
        response.resume();
        resolve(response.statusCode === 200 ? "ours" : "other");
      }
    );
    request.on("timeout", () => request.destroy());
    request.on("error", () => resolve("other"));
  });
}

function windowsPath(file) {
  return execFileSync("wslpath", ["-w", file], { encoding: "utf8" }).trim();
}

function manifestId() {
  if (!fs.existsSync(MANIFEST)) fail("manifest.xml not found. Run npm run manifest:dev first.");
  const match = /<Id>([^<]+)<\/Id>/.exec(fs.readFileSync(MANIFEST, "utf8"));
  if (!match) fail("no <Id> in manifest.xml.");
  return match[1].trim();
}

function parseArgs(argv) {
  const appIndex = argv.indexOf("--app");
  const app = appIndex !== -1 ? argv[appIndex + 1] : process.env.npm_package_config_app_to_debug || "word";
  const platform = argv.find((arg) => arg === "desktop" || arg === "web") || "desktop";
  return { app: String(app).toLowerCase(), platform };
}

function runOfficeAddinDebugging(command, argv, port) {
  const bin = path.join(ROOT, "node_modules", ".bin", "office-addin-debugging");
  const args = [command, "manifest.xml", ...argv];
  if (command === "start" && !argv.includes("--dev-server-port")) args.push("--dev-server-port", String(port));
  const result = spawnSync(bin, args, { cwd: ROOT, stdio: "inherit", shell: process.platform === "win32" });
  process.exit(result.status ?? 1);
}

/** Adds the dev CA to the Windows CurrentUser Root store unless it is already there. */
function trustDevCaOnWindows() {
  if (!fs.existsSync(CA_CERT)) fail(`${CA_CERT} not found. Run npx office-addin-dev-certs install first.`);
  const thumbprint = new crypto.X509Certificate(fs.readFileSync(CA_CERT)).fingerprint.replace(/:/g, "");
  const check = spawnSync("certutil.exe", ["-user", "-verifystore", "Root", thumbprint], { stdio: "ignore" });
  if (check.status === 0) return;
  console.log("Trusting the development CA in the Windows user certificate store (confirm the Windows prompt)...");
  const add = spawnSync("certutil.exe", ["-user", "-addstore", "Root", windowsPath(CA_CERT)], { stdio: "inherit" });
  if (add.status !== 0) fail("could not add the development CA to the Windows certificate store.");
}

function waitForServer(port, child, timeoutMs = 120000) {
  const started = Date.now();
  return new Promise((resolve, reject) => {
    const tick = async () => {
      if (child.exitCode !== null) return reject(new Error("the dev server exited."));
      if (await portInUse(port)) return resolve();
      if (Date.now() - started > timeoutMs) return reject(new Error(`the dev server is not listening on ${port}.`));
      setTimeout(tick, 1000);
    };
    tick();
  });
}

async function startWsl(argv, port, reuseServer) {
  const { app, platform } = parseArgs(argv);
  if (platform === "web") return runOfficeAddinDebugging("start", argv, port);
  const exe = APPS[app];
  if (!exe) fail(`unknown app "${app}". Use word, excel or powerpoint.`);

  trustDevCaOnWindows();
  const id = manifestId();

  if (reuseServer) {
    console.log(`The dev server is already running on https://localhost:${port}.`);
  } else {
    console.log(`Starting the dev server on https://localhost:${port} ...`);
    const server = spawn("npm", ["run", "dev-server"], { cwd: ROOT, stdio: "inherit" });
    const stopServer = () => server.kill("SIGINT");
    process.on("SIGINT", stopServer);
    process.on("SIGTERM", stopServer);
    server.on("exit", (code) => process.exit(code ?? 0));
    try {
      await waitForServer(port, server);
    } catch (error) {
      stopServer();
      fail(error.message);
    }
  }

  const reg = spawnSync("reg.exe", ["add", WEF_KEY, "/v", id, "/t", "REG_SZ", "/d", windowsPath(MANIFEST), "/f"], {
    stdio: "ignore",
  });
  if (reg.status !== 0) fail("could not register the add-in in the Windows registry.");
  spawnSync("powershell.exe", ["-NoProfile", "-Command", `Start-Process ${exe}`], { stdio: "ignore" });
  console.log(`Sideloaded into desktop ${app}. Open it from Home > Office Assistant (dev). ${
    reuseServer ? "" : " Ctrl+C stops the dev server."
  }`);
}

function stopWsl() {
  spawnSync("reg.exe", ["delete", WEF_KEY, "/v", manifestId(), "/f"], { stdio: "ignore" });
  console.log("Removed the developer add-in registration. Stop the dev server with Ctrl+C in its terminal.");
}

async function main() {
  const [command, ...argv] = process.argv.slice(2);
  if (command !== "start" && command !== "stop") fail("usage: node scripts/debug.js start|stop [options]");
  let port;
  try {
    port = devServerPort();
  } catch (error) {
    fail(error.message);
  }

  const state = command === "start" ? await probePort(port) : "free";
  if (state === "other") {
    fail(
      `port ${port} is already in use by another program. Stop it, or set DEV_SERVER_PORT in .env.local ` +
        "and rerun npm run config:dev."
    );
  }

  if (!isWsl()) return runOfficeAddinDebugging(command, argv, port);
  if (command === "start") return startWsl(argv, port, state === "ours");
  return stopWsl();
}

main();
