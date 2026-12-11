#!/usr/bin/env node
// Read-only Microsoft Loop MCP server (stdio transport).
//
// Lists workspaces and pages, reads page content as Markdown/HTML, and searches
// Loop files. It cannot create, edit or delete anything in Loop. Sign-in reuses
// the Loop web session, see auth.js.

// Trust the OS certificate store before any HTTPS request. Must be first.
import "./trust-system-ca.js";

import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";

import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";

import { login, logout, status, preparePlaywright, IMAGE_DIR } from "./auth.js";
import { listWorkspaces, listPages, getPage, search, itemIdFromPageId } from "./loop-client.js";

const server = new McpServer({ name: "microsoft-loop", version: "1.0.0" });

const IMAGES = Symbol("images");
const withImages = (payload, images) => ({ ...payload, [IMAGES]: images });
const ok = (payload) => ({
  content: [
    { type: "text", text: JSON.stringify(payload, null, 2) },
    ...(payload?.[IMAGES] ?? []).map(({ data, mimeType }) => ({ type: "image", data, mimeType })),
  ],
});
// Some MCP clients drop image content, so images are also written to disk for the agent to open.
const EXTENSIONS = { "image/png": "png", "image/jpeg": "jpg", "image/gif": "gif", "image/webp": "webp" };
function saveImages(pageId, images) {
  // The item id is unique per page and keeps the path short (full page ids are ~170 chars).
  const dir = join(IMAGE_DIR, itemIdFromPageId(pageId).replace(/[^A-Za-z0-9_-]/g, "_"));
  rmSync(dir, { recursive: true, force: true });
  if (images.length === 0) return [];
  mkdirSync(dir, { recursive: true });
  return images.map(({ data, mimeType }, i) => {
    const path = join(dir, `image-${i + 1}.${EXTENSIONS[mimeType]}`);
    writeFileSync(path, Buffer.from(data, "base64"));
    return { image: i + 1, path };
  });
}

const fail = (message) => ({ isError: true, content: [{ type: "text", text: message }] });

/** Registers a tool whose errors surface as tool errors instead of crashing the server. */
function tool(name, title, description, inputSchema, handler) {
  server.registerTool(name, { title, description, inputSchema }, async (args) => {
    try {
      return ok(await handler(args));
    } catch (err) {
      return fail(`${name} failed: ${err.message}`);
    }
  });
}

tool(
  "login",
  "Sign in to Loop",
  "Sign in to Microsoft Loop. Silent when a saved browser session exists; otherwise a browser window opens " +
  "and you sign in once (do not close it, it closes itself). Required before any other tool.",
  {},
  async () => ({ signedInAs: await login() })
);

tool("status", "Loop sign-in status", "Show whether you are signed in to Loop and token validity.", {}, async () =>
  status()
);

tool(
  "logout",
  "Sign out of Loop",
  "Delete the saved Loop tokens, browser session and saved page images from this machine.",
  {},
  async () => {
    logout();
    return { signedOut: true };
  }
);

tool(
  "list_workspaces",
  "List Loop workspaces",
  "List the Loop workspaces you can access, including your personal workspace. Read-only.",
  {},
  async () => {
    const workspaces = await listWorkspaces();
    return { count: workspaces.length, workspaces };
  }
);

tool(
  "list_pages",
  "List Loop pages",
  "List the pages in a Loop workspace. Pass a workspace id from list_workspaces. Read-only.",
  {
    workspaceId: z.string().min(1).describe("Workspace id from list_workspaces"),
    includeDeleted: z.boolean().optional().describe("Include deleted pages (default false)"),
  },
  async ({ workspaceId, includeDeleted }) => {
    const pages = await listPages(workspaceId, includeDeleted);
    return { count: pages.length, pages };
  }
);

tool(
  "get_page",
  "Read a Loop page",
  "Read a Loop page as Markdown (or raw HTML) by page id from list_pages. Pages are rich documents exported " +
  "to HTML, so tables and interactive components may render approximately. In Markdown, embedded images " +
  "are returned as image content after the text, in the order of their [image n] placeholders, and saved " +
  "locally; imageFiles lists each file path so the images can be opened if image content is not shown. Read-only.",
  {
    pageId: z.string().min(1).describe("Page id from list_pages"),
    format: z.enum(["markdown", "html"]).optional().describe("Output format (default markdown)"),
  },
  async ({ pageId, format }) => {
    const page = await getPage(pageId, format);
    if (!page) throw new Error(`No page found with id ${pageId}. Check list_pages.`);
    const { images, ...rest } = page;
    return withImages({ ...rest, imageFiles: saveImages(page.id, images) }, images);
  }
);

tool(
  "search",
  "Search Loop files",
  "Search your Loop files by keyword via Microsoft Graph. Returns names, links and summaries. Read-only.",
  {
    query: z.string().min(1).describe("Search keywords"),
    maxResults: z.number().int().min(1).max(50).optional().describe("Maximum hits (1-50, default 25)"),
  },
  async ({ query, maxResults }) => {
    const hits = await search(query, maxResults ?? 25);
    return { count: hits.length, hits };
  }
);

await server.connect(new StdioServerTransport());
process.stderr.write("[microsoft-loop] read-only MCP server started\n");

// Background warm-up; a failure here is retried (and reported) by the login tool.
preparePlaywright().catch((err) => process.stderr.write(`[microsoft-loop] ${err.message}\n`));
