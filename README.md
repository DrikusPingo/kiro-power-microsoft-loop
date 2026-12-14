# Microsoft Loop Power (read-only)

Pull Microsoft Loop docs into Kiro. It runs a small local MCP server that
reuses your own Loop web session, so there is no Azure app registration and no
admin consent step.

Inspired by [shayanline/msloop-mcp](https://github.com/shayanline/msloop-mcp),
rewritten as a small plain-JS server in the same shape as the other powers.

## What it can do

**Strictly read-only.** Loop has no public content API and this power does not
try to write to it.

| Tool | What it does |
|---|---|
| `login` | Sign in to Loop. Silent when a saved session exists, otherwise a browser opens once. |
| `status` | Show sign-in state and token validity. |
| `logout` | Delete the saved tokens and browser session. |
| `list_workspaces` | List your workspaces, including your personal one. |
| `list_pages` | List the pages in a workspace. |
| `get_page` | Read a page as Markdown (or raw HTML). |
| `search` | Search your Loop files by keyword (Microsoft Graph). |

## Prerequisites

- Node.js 20+ (22+ recommended, see [corporate networks](#certificate-errors-corporate-networks))
- Microsoft Edge (Windows default) or Chrome. Set `MS_LOOP_BROWSER=chrome` or `msedge` to force one.
- A Microsoft 365 work or school account with Loop access

## Setup

Install the power from this repo. No `npm install` is needed: the server runs
from the committed bundle at `server/dist/index.js`.

The one exception is `playwright-core` (used only to open the sign-in browser),
which cannot be bundled. On first start the server installs the pinned version
into its data folder (see below) using the npm that ships with Node. It needs
access to `registry.npmjs.org` once; later starts reuse the install.

Reconnect the `microsoft-loop` server in Kiro's MCP Servers panel, then ask
Kiro to run the `login` tool. A browser window opens the first time. Sign in
and leave it alone, it closes itself. Later logins are silent.

If your MCP client times out while you sign in, the browser flow keeps going in
the background. Run `status` afterwards to confirm.

## How it works

1. `login` opens `loop.cloud.microsoft` in a persistent browser profile and
   reads the MSAL tokens the Loop web app stores in browser storage, using
   Loop's own first-party client ID.
2. Access tokens last about an hour. They are refreshed over plain HTTP with
   the cached refresh token, no browser needed. If that fails, run `login`.
3. Workspaces and pages come from Loop's internal Substrate API. Page content is
   fetched by asking SharePoint to render the Fluid document to HTML, then
   converted to Markdown.

## Where data lives

Tokens and the browser profile are stored outside the power folder, in
`${PLUGIN_DATA}` when the host provides it, otherwise
`~/.microsoft-loop-power/`. An update to the power does not wipe them, and
nothing personal ships with the power. The `playwright-core-<version>` folder
there is the on-demand install; `logout` leaves it in place. `page-images/` holds
images from pages you have read; `logout` deletes it.

## Limits

- Uses undocumented internal APIs. Microsoft can change them without notice.
- Tables and interactive components (voting, mentions) may render approximately
  in Markdown. Use `format: "html"` on `get_page` if you need the raw output.
- In Markdown, embedded images (PNG, JPEG, GIF, WebP) are replaced by `[image n]`
  placeholders and returned as image content after the text. They are also saved
  to `page-images/<page item id>/` in the data folder and listed in `imageFiles`,
  because some clients (including Kiro) do not pass image content to the agent.
  Each read replaces that page's saved images. Other image types are left as a
  `[image: <type> not supported]` note. Linked (non-embedded) images are not
  downloaded.
- Page content cannot be created or edited.
- `search` returns file links and summaries, not page ids. Find the page id with
  `list_pages`, then use `get_page`.

## Troubleshooting

### Certificate errors (corporate networks)

If calls fail with `SELF_SIGNED_CERT_IN_CHAIN`, your network re-signs HTTPS
traffic. The server merges the OS certificate store with Node's CAs on startup
(Node 22+). On older Node set `NODE_OPTIONS=--use-system-ca` before launching
Kiro. Do not use `NODE_TLS_REJECT_UNAUTHORIZED=0`.

### Login cannot start the browser

Close any Edge/Chrome window using the power's profile and retry. Make sure the
browser named by `MS_LOOP_BROWSER` is installed.

### Login fails installing playwright-core

The error includes npm's output. Usually the network blocks
`registry.npmjs.org`, or npm needs your proxy settings (`npm config set proxy`).
Fix that, then run `login` again; it retries the install.

### Seeing the real error

```bash
cd server
node dist/index.js
```

A clean start prints `[microsoft-loop] read-only MCP server started`.

## Security notes

- Access is limited to what your account can already see in Loop.
- No tool takes a URL. Page content is fetched from the SharePoint host named in
  Loop's own metadata, and only if it is a `*.sharepoint.com` host. Pagination
  links are only followed on `substrate.office.com`. Anything else is refused
  before a token is requested or sent.
- To lock page reads to your organisation's SharePoint, set
  `MS_LOOP_SHAREPOINT_HOSTS` to a comma-separated list of hosts before starting
  Kiro, for example `contoso.sharepoint.com,contoso-my.sharepoint.com`. It can
  only narrow the default, not widen it.
- Tokens are stored as plain JSON in your user profile (file mode `0600` where
  the OS honours it, which Windows does not). Protect that folder like any
  credential. `logout` deletes it.
- This signs in as Microsoft's own Loop web client rather than a registered
  app. Check that your organisation is fine with that before using it on a
  managed tenant.

## Development

Edit `server/src`, then rebuild the bundle and commit `server/dist/index.js`
with your change:

```bash
cd server
npm install
npm run build
```
