// Auth for Microsoft Loop. There is no public Loop API, so this reuses the
// Loop web app's own first-party client ID and the MSAL tokens it keeps in
// browser storage. You sign in once in a real browser window; the access and
// refresh tokens are then cached locally and refreshed over plain HTTP.

import { homedir } from "node:os";
import { join } from "node:path";
import { existsSync, mkdirSync, readFileSync, writeFileSync, rmSync } from "node:fs";
import { loadPlaywright } from "./playwright-loader.js";

export const SUBSTRATE = "https://substrate.office.com";
export const GRAPH = "https://graph.microsoft.com";
export const LOOP_ORIGIN = "https://loop.cloud.microsoft";

const LOOP_CLIENT_ID = "a187e399-0c36-4b98-8f04-1edc167a0996";
const LOOP_URL = `${LOOP_ORIGIN}/`;
const EXPIRY_BUFFER_MS = 2 * 60 * 1000;
const HEADLESS_TIMEOUT_MS = 20 * 1000;
const HEADED_TIMEOUT_MS = 3 * 60 * 1000;

// Tokens live outside the power folder (it is wiped on every update).
function resolveDataDir(env = process.env) {
  const pluginData = (env.PLUGIN_DATA ?? "").trim();
  if (pluginData && !pluginData.startsWith("${")) return pluginData;
  return join(homedir(), ".microsoft-loop-power");
}

export const DATA_DIR = resolveDataDir();
const TOKEN_PATH = join(DATA_DIR, "tokens.json");
const PROFILE_DIR = join(DATA_DIR, "browser-profile");
export const IMAGE_DIR = join(DATA_DIR, "page-images");

// ---------------------------------------------------------------------------
// Token extraction from MSAL browser storage
// ---------------------------------------------------------------------------

function decodeJwt(token) {
  try {
    return JSON.parse(Buffer.from(token.split(".")[1], "base64url").toString("utf8"));
  } catch {
    return null;
  }
}

/** Maps an access token to the resource it is for: substrate, graph, or the SharePoint origin. */
function resourceOf(haystack, aud) {
  if (haystack.includes("substrate.office.com")) return SUBSTRATE;
  if (haystack.includes("graph.microsoft.com")) return GRAPH;
  if (haystack.includes(".sharepoint.com")) return aud?.match(/^https:\/\/[^/]+/)?.[0] ?? null;
  return null;
}

/**
 * Pulls Loop access + refresh tokens out of MSAL localStorage/sessionStorage
 * entries ({name, value}). Returns null unless a refresh token and at least one
 * unexpired access token are present.
 */
export function extractTokens(entries, now = Date.now()) {
  const access = {};
  let refreshToken = null;
  let tenantId;
  let upn;

  for (const { name, value } of entries) {
    let entry;
    try {
      entry = JSON.parse(value);
    } catch {
      continue;
    }
    if (!entry?.secret) continue;
    const key = name.toLowerCase();

    if (key.includes("refreshtoken")) {
      if (entry.clientId === LOOP_CLIENT_ID || !refreshToken) refreshToken = entry.secret;
      continue;
    }
    if (!key.includes("accesstoken") || !entry.secret.startsWith("ey")) continue;

    const jwt = decodeJwt(entry.secret);
    if (!jwt?.exp || jwt.exp * 1000 <= now) continue;

    const resource = resourceOf(`${entry.target ?? ""} ${jwt.aud ?? ""}`.toLowerCase(), jwt.aud);
    if (!resource) continue;
    upn ??= jwt.upn ?? jwt.preferred_username;
    tenantId ??= jwt.tid;
    if (!access[resource] || access[resource].exp < jwt.exp * 1000) {
      access[resource] = { token: entry.secret, exp: jwt.exp * 1000 };
    }
  }

  if (!refreshToken || Object.keys(access).length === 0) return null;
  return { refreshToken, tenantId, upn, access };
}

// ---------------------------------------------------------------------------
// Token store
// ---------------------------------------------------------------------------

function load() {
  if (!existsSync(TOKEN_PATH)) return null;
  try {
    return JSON.parse(readFileSync(TOKEN_PATH, "utf8"));
  } catch {
    return null;
  }
}

function save(state) {
  mkdirSync(DATA_DIR, { recursive: true });
  writeFileSync(TOKEN_PATH, JSON.stringify(state, null, 2), { encoding: "utf8", mode: 0o600 });
}

const NOT_LOGGED_IN = "Not signed in to Loop. Run the login tool first.";

// ---------------------------------------------------------------------------
// Refresh (HTTP, no browser)
// ---------------------------------------------------------------------------

const inflight = new Map();

async function refresh(resource) {
  const state = load();
  if (!state?.refreshToken || !state.tenantId) throw new Error(NOT_LOGGED_IN);

  const res = await fetch(`https://login.microsoftonline.com/${state.tenantId}/oauth2/v2.0/token`, {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded",
      // Required for SPA public clients, otherwise Entra returns AADSTS9002327.
      Origin: LOOP_ORIGIN,
    },
    body: new URLSearchParams({
      client_id: LOOP_CLIENT_ID,
      grant_type: "refresh_token",
      refresh_token: state.refreshToken,
      scope: `${resource}/.default`,
    }),
    signal: AbortSignal.timeout(15_000),
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error(
      `Token refresh for ${resource} failed (HTTP ${res.status} ${body.error ?? ""}). ` +
      "Run the login tool to sign in again."
    );
  }
  const data = await res.json();
  const latest = load() ?? state;
  latest.refreshToken = data.refresh_token ?? latest.refreshToken;
  latest.access[resource] = { token: data.access_token, exp: Date.now() + data.expires_in * 1000 };
  save(latest);
  return data.access_token;
}

/** Returns a valid access token for a resource origin (SUBSTRATE, GRAPH, or https://<host>.sharepoint.com). */
export async function getToken(resource) {
  const state = load();
  if (!state) throw new Error(NOT_LOGGED_IN);
  const cached = state.access?.[resource];
  if (cached && cached.exp - Date.now() > EXPIRY_BUFFER_MS) return cached.token;

  // Share one refresh between concurrent callers (refresh tokens rotate).
  if (!inflight.has(resource)) {
    inflight.set(resource, refresh(resource).finally(() => inflight.delete(resource)));
  }
  return inflight.get(resource);
}

export function status() {
  const state = load();
  if (!state) return { signedIn: false, message: NOT_LOGGED_IN };
  const now = Date.now();
  return {
    signedIn: true,
    upn: state.upn ?? null,
    tenantId: state.tenantId ?? null,
    // Expired access tokens are fine: they refresh automatically.
    accessTokens: Object.fromEntries(
      Object.entries(state.access ?? {}).map(([r, t]) => [
        r,
        t.exp > now ? `valid for ${Math.round((t.exp - now) / 60000)} min` : "expired (auto-refreshes)",
      ])
    ),
  };
}

// Keeps the cached playwright-core install so the next login does not re-download it.
export function logout() {
  rmSync(TOKEN_PATH, { force: true });
  rmSync(PROFILE_DIR, { recursive: true, force: true });
  rmSync(IMAGE_DIR, { recursive: true, force: true });
}

/** Installs playwright-core ahead of the first login so login does not wait on the download. */
export const preparePlaywright = () => loadPlaywright(DATA_DIR);

// ---------------------------------------------------------------------------
// Browser login
// ---------------------------------------------------------------------------

// Runs inside the page: every localStorage + sessionStorage entry.
function gatherStorage() {
  const out = [];
  for (const store of [localStorage, sessionStorage]) {
    for (let i = 0; i < store.length; i++) {
      const name = store.key(i);
      const value = name === null ? null : store.getItem(name);
      if (value !== null) out.push({ name, value });
    }
  }
  return out;
}

async function loginAttempt(headless, timeoutMs) {
  const { chromium } = await loadPlaywright(DATA_DIR);
  const channel = process.env.MS_LOOP_BROWSER?.trim() || (process.platform === "win32" ? "msedge" : "chrome");
  const context = await chromium.launchPersistentContext(PROFILE_DIR, {
    channel,
    headless,
    viewport: { width: 1280, height: 800 },
  });
  try {
    const page = context.pages()[0] ?? (await context.newPage());
    await page.goto(LOOP_URL, { waitUntil: "domcontentloaded" }).catch(() => { });

    const deadline = Date.now() + timeoutMs;
    while (Date.now() < deadline) {
      // evaluate() throws mid-redirect; just retry on the next tick.
      const entries = await page.evaluate(gatherStorage).catch(() => []);
      const tokens = extractTokens(entries);
      // Wait for the substrate token: it is what discovery needs. SharePoint
      // tokens are fetched on demand through refresh.
      if (tokens?.access[SUBSTRATE]) return tokens;
      await page.waitForTimeout(1000);
    }
    return null;
  } finally {
    await context.close().catch(() => { });
  }
}

let loginInProgress = null;

/** Silent (headless, reuses the saved profile) first, visible browser only if needed. */
export function login() {
  loginInProgress ??= (async () => {
    mkdirSync(DATA_DIR, { recursive: true });
    let tokens = null;
    if (existsSync(PROFILE_DIR)) tokens = await loginAttempt(true, HEADLESS_TIMEOUT_MS);
    tokens ??= await loginAttempt(false, HEADED_TIMEOUT_MS);
    if (!tokens) throw new Error("Sign-in did not complete in time. Run the login tool again.");
    save(tokens);
    return tokens.upn ?? "unknown";
  })().finally(() => {
    loginInProgress = null;
  });
  return loginInProgress;
}
