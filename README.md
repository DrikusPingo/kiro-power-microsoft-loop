# kiro-power-microsoft-loop
Read-only Microsoft Loop integration for Kiro. Exposes a local MCP server with list_workspaces, list_pages, get_page (Markdown or HTML) and search so Loop docs can be pulled into Kiro while coding. Reuses your own Loop web session (no Azure app registration). Strictly read-only: it never creates, edits or deletes anything in Loop.
