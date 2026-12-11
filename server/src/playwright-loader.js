// playwright-core cannot be bundled (it reads its own package files at runtime),
// so it is installed on demand into the data dir, which survives power updates.

import { spawn } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, renameSync, rmSync } from "node:fs";
import { dirname, join } from "node:path";
import { pathToFileURL } from "node:url";

export const PLAYWRIGHT_VERSION = "1.66.0";
const INSTALL_TIMEOUT_MS = 5 * 60 * 1000;

const pkgDir = (root) => join(root, "node_modules", "playwright-core");

function installedVersion(root) {
  try {
    return JSON.parse(readFileSync(join(pkgDir(root), "package.json"), "utf8")).version;
  } catch {
    return null;
  }
}

// shortcut: uses the npm that ships next to this node binary, not one on PATH. Add a PATH fallback if a setup lacks it.
function findNpmCli() {
  const base = dirname(process.execPath);
  const candidates = [
    join(base, "node_modules", "npm", "bin", "npm-cli.js"),
    join(base, "..", "lib", "node_modules", "npm", "bin", "npm-cli.js"),
  ];
  const found = candidates.find(existsSync);
  if (!found) throw new Error(`npm was not found next to ${process.execPath}. Install Node.js with npm included.`);
  return found;
}

function runNpmInstall(prefix) {
  // Running npm on this node directly avoids a shell, and lets it trust the OS certificate store.
  const nodeArgs = process.allowedNodeEnvironmentFlags.has("--use-system-ca") ? ["--use-system-ca"] : [];
  const args = [
    ...nodeArgs,
    findNpmCli(),
    "install",
    `playwright-core@${PLAYWRIGHT_VERSION}`,
    "--prefix",
    prefix,
    "--ignore-scripts",
    "--no-audit",
    "--no-fund",
    "--loglevel=error",
  ];
  return new Promise((resolve, reject) => {
    // stdout belongs to the MCP protocol, so npm output never goes there.
    const child = spawn(process.execPath, args, { stdio: ["ignore", "pipe", "pipe"], windowsHide: true });
    let output = "";
    const collect = (chunk) => {
      output = (output + chunk).slice(-4000);
    };
    child.stdout.on("data", collect);
    child.stderr.on("data", collect);
    const timer = setTimeout(() => child.kill(), INSTALL_TIMEOUT_MS);
    child.on("error", (err) => {
      clearTimeout(timer);
      reject(err);
    });
    child.on("close", (code, signal) => {
      clearTimeout(timer);
      if (code === 0) return resolve();
      const why = signal ? `was stopped (${signal}), likely the ${INSTALL_TIMEOUT_MS / 60000} min timeout` : `exited with code ${code}`;
      reject(new Error(`npm install of playwright-core ${why}.\n${output.trim()}`));
    });
  });
}

async function install(dataDir) {
  const root = join(dataDir, `playwright-core-${PLAYWRIGHT_VERSION}`);
  if (installedVersion(root) === PLAYWRIGHT_VERSION) return root;

  // Install into a private temp dir and rename it into place, so a crash or a
  // second server instance never leaves a half-installed package behind.
  mkdirSync(dataDir, { recursive: true });
  const staging = `${root}.partial-${process.pid}`;
  rmSync(staging, { recursive: true, force: true });
  process.stderr.write(`[microsoft-loop] installing playwright-core ${PLAYWRIGHT_VERSION} into ${root}\n`);
  try {
    await runNpmInstall(staging);
    if (installedVersion(staging) !== PLAYWRIGHT_VERSION) {
      throw new Error("npm finished but playwright-core is missing or the wrong version.");
    }
    rmSync(root, { recursive: true, force: true });
    try {
      renameSync(staging, root);
    } catch (err) {
      // Another instance may have finished first; its copy is just as good.
      if (installedVersion(root) !== PLAYWRIGHT_VERSION) throw err;
    }
  } finally {
    rmSync(staging, { recursive: true, force: true });
  }
  process.stderr.write("[microsoft-loop] playwright-core installed\n");
  return root;
}

let loading = null;

/** Resolves to the playwright-core module, installing it first if needed. Failed attempts are retried on the next call. */
export function loadPlaywright(dataDir) {
  loading ??= install(dataDir)
    .then((root) => import(pathToFileURL(join(pkgDir(root), "index.mjs")).href))
    .catch((err) => {
      loading = null;
      throw new Error(`Could not set up the browser automation needed for login: ${err.message}`);
    });
  return loading;
}
