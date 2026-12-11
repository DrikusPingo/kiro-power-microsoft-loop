// Trust the OS certificate store in addition to Node's bundled CA list, so the
// server works behind corporate TLS-inspection proxies. Full validation stays
// on. Needs Node 22+; on older Node use NODE_OPTIONS=--use-system-ca instead.
// Must be imported before any HTTPS request is made.

import tls from "node:tls";

try {
  if (
    typeof tls.getCACertificates === "function" &&
    typeof tls.setDefaultCACertificates === "function"
  ) {
    const merged = Array.from(
      new Set([...tls.getCACertificates("default"), ...tls.getCACertificates("system")])
    );
    tls.setDefaultCACertificates(merged);
  }
} catch (err) {
  process.stderr.write(`[microsoft-loop] system CA trust setup skipped: ${err.message}\n`);
}
