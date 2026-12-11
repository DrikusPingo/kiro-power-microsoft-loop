// Read-only Loop client. Substrate for workspace/page metadata, SharePoint for
// page content (rendered to HTML, then Markdown), Graph for search.
//
// Substrate and Graph are only called with GET, plus the one Graph search POST,
// which is a query. SharePoint uses a POST that is a GET by method override.
// There is no code path that writes to Loop.

import { randomUUID } from "node:crypto";
import TurndownService from "turndown";
import { getToken, SUBSTRATE, GRAPH, LOOP_ORIGIN } from "./auth.js";

const LOOP_API = `${SUBSTRATE}/recommended/api/v1.1/loop`;
const MAX_PAGINATION = 20;
const DISCOVERY_TTL_MS = 60 * 1000;
// Substrate and SharePoint expect to be talking to the Loop web client.
const USER_AGENT =
  "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/136.0.0.0 Safari/537.36 Edg/136.0.0.0";

// ---------------------------------------------------------------------------
// HTTP
// ---------------------------------------------------------------------------

async function request(url, init) {
  for (let attempt = 0; attempt < 3; attempt++) {
    const res = await fetch(url, { ...init, signal: AbortSignal.timeout(30_000) });
    if (![429, 503, 504].includes(res.status)) return res;
    const wait = (Number(res.headers.get("Retry-After")) || 2 ** attempt) * 1000;
    await new Promise((r) => setTimeout(r, wait));
  }
  throw new Error("Loop is rate limiting requests. Try again shortly.");
}

async function jsonRequest(resource, url, body) {
  const res = await request(url, {
    method: body ? "POST" : "GET",
    headers: {
      Authorization: `Bearer ${await getToken(resource)}`,
      "Content-Type": "application/json",
      Accept: "application/json",
      Origin: LOOP_ORIGIN,
      "User-Agent": USER_AGENT,
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  if (!res.ok) throw new Error(`HTTP ${res.status} ${res.statusText}: ${(await res.text()).slice(0, 300)}`);
  return res.json();
}

/** SharePoint Fluid endpoints take the bearer token inside a multipart POST that is overridden to a GET. */
async function sharePointText(host, url) {
  const boundary = randomUUID();
  const token = await getToken(`https://${host}`);
  const body = [
    `--${boundary}`,
    `Authorization: Bearer ${token}`,
    "X-HTTP-Method-Override: GET",
    "_post: 1",
    "",
    // No CRLF after the end marker: SharePoint rejects it ("End part marker is not expected").
    `--${boundary}--`,
  ].join("\r\n");
  const res = await request(url, {
    method: "POST",
    headers: {
      "Content-Type": `multipart/form-data; boundary=${boundary}`,
      Origin: LOOP_ORIGIN,
      Referer: `${LOOP_ORIGIN}/`,
      "User-Agent": USER_AGENT,
    },
    body,
  });
  if (!res.ok) throw new Error(`SharePoint HTTP ${res.status} ${res.statusText}: ${(await res.text()).slice(0, 300)}`);
  return res.text();
}

// ---------------------------------------------------------------------------
// Parsing helpers
// ---------------------------------------------------------------------------

/** Workspace pod_id is base64 of "...|host|driveId|itemId"; returns the last three segments. */
export function decodePodId(podId) {
  if (!podId) return null;
  const parts = Buffer.from(podId, "base64").toString("utf8").split("|").filter(Boolean);
  if (parts.length < 3) return null;
  const [host, driveId, itemId] = parts.slice(-3);
  return { host, driveId, itemId };
}

/** Loop page ids end with the SharePoint item id after the last underscore. */
export function itemIdFromPageId(pageId) {
  return pageId.slice(pageId.lastIndexOf("_") + 1);
}

function hostFromSiteUrl(siteUrl) {
  if (!siteUrl) return null;
  try {
    return new URL(siteUrl).host;
  } catch {
    return siteUrl.match(/[^/]+\.sharepoint\.com/i)?.[0] ?? null;
  }
}

const turndown = new TurndownService({ headingStyle: "atx", codeBlockStyle: "fenced", bulletListMarker: "-" });

// ---------------------------------------------------------------------------
// Discovery: no single endpoint returns everything, so merge three by id.
// ---------------------------------------------------------------------------

const DISCOVERY_ENDPOINTS = [
  `${LOOP_API}/workspaces?rs=en-us`,
  `${LOOP_API}/recent?top=30&settings=true&rs=en-us`,
  `${LOOP_API}/deltasync?loopComponents=true&rs=en-us`,
];

async function fetchAllPages(startUrl) {
  const results = [];
  let url = startUrl;
  for (let i = 0; url && i < MAX_PAGINATION; i++) {
    const data = await jsonRequest(SUBSTRATE, url);
    results.push(data);
    const next = data.next_page_link;
    url = !next ? null : /^https?:\/\//i.test(next) ? next : next.startsWith("/") ? `${SUBSTRATE}${next}` : `${LOOP_API}/${next}`;
  }
  return results;
}

let discoveryCache = null;

export async function discover() {
  if (discoveryCache && Date.now() - discoveryCache.at < DISCOVERY_TTL_MS) return discoveryCache.data;

  const workspaces = new Map();
  const pages = new Map();
  const settled = await Promise.allSettled(DISCOVERY_ENDPOINTS.map(fetchAllPages));
  const failures = [];

  for (const result of settled) {
    if (result.status === "rejected") {
      failures.push(result.reason);
      continue;
    }
    for (const data of result.value) {
      for (const ws of data.workspaces ?? []) if (ws.id && !workspaces.has(ws.id)) workspaces.set(ws.id, ws);
      for (const pg of data.pages ?? []) if (pg.id && !pages.has(pg.id)) pages.set(pg.id, pg);
    }
  }

  if (workspaces.size === 0 && pages.size === 0) {
    // Surface the real cause (auth, network) instead of a vague "no data".
    throw failures[0] ?? new Error("Loop returned no workspaces or pages.");
  }
  const data = { workspaces: [...workspaces.values()], pages: [...pages.values()] };
  discoveryCache = { at: Date.now(), data };
  return data;
}

// ---------------------------------------------------------------------------
// Public operations
// ---------------------------------------------------------------------------

export async function listWorkspaces() {
  const { workspaces } = await discover();
  return workspaces.map((w) => ({
    id: w.id,
    title: w.title ?? "(untitled)",
    isPersonal: w.isPersonal ?? false,
  }));
}

export async function listPages(workspaceId, includeDeleted = false) {
  const { pages } = await discover();
  return pages
    .filter((p) => p.workspace_id === workspaceId && (includeDeleted || !p.is_deleted))
    .map((p) => ({ id: p.id, title: p.title ?? "(untitled)", type: p.type, workspaceId: p.workspace_id }));
}

/** Returns null when the page id is unknown. */
export async function getPage(pageId, format) {
  const { pages, workspaces } = await discover();
  const page = pages.find((p) => p.id === pageId);
  if (!page) return null;

  // Page metadata is sometimes incomplete; the workspace pod_id fills the gaps.
  const fallback = decodePodId(workspaces.find((w) => w.id === page.workspace_id)?.mfs_info?.pod_id);
  const host = hostFromSiteUrl(page.sharepoint_info?.site_url) ?? fallback?.host;
  const driveId = page.onedrive_info?.drive_id ?? fallback?.driveId;
  const itemId = itemIdFromPageId(page.id) || fallback?.itemId;
  if (!host || !driveId || !itemId) {
    throw new Error(`Cannot locate SharePoint storage for page "${page.title ?? page.id}".`);
  }

  const html = await sharePointText(
    host,
    `https://${host}/_api/v2.0/drives/${driveId}/items/${itemId}/content?format=html&ump=1`
  );
  return {
    id: page.id,
    title: page.title ?? "(untitled)",
    workspaceId: page.workspace_id,
    content: format === "html" ? html : turndown.turndown(html).trim(),
  };
}

export async function search(query, size) {
  const res = await jsonRequest(GRAPH, `${GRAPH}/v1.0/search/query`, {
    requests: [
      {
        entityTypes: ["driveItem"],
        query: { queryString: `(${query}) AND (filetype:loop OR filetype:fluid)` },
        from: 0,
        size,
      },
    ],
  });
  const hits = res.value?.[0]?.hitsContainers?.[0]?.hits ?? [];
  return hits.map((h) => ({
    name: h.resource?.name,
    webUrl: h.resource?.webUrl,
    lastModified: h.resource?.lastModifiedDateTime,
    summary: h.summary,
  }));
}
