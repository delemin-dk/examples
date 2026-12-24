# deleminMCP

deleminMCP is a remote MCP server (Streamable HTTP) at `https://delemin.com/mcp`. Sign in with your delemin account
(OAuth) or send an API key.

## Claude Code

```bash
claude mcp add --transport http delemin https://delemin.com/mcp
```

## Claude (claude.ai and the desktop app)

Settings → Connectors → Add custom connector → URL `https://delemin.com/mcp`.

## ChatGPT

Settings → Apps → Create → MCP server URL `https://delemin.com/mcp`, authentication OAuth.

## Cursor

`~/.cursor/mcp.json`:

```json
{
  "mcpServers": {
    "delemin": { "url": "https://delemin.com/mcp" }
  }
}
```

## VS Code

`.vscode/mcp.json`:

```json
{
  "servers": {
    "delemin": { "type": "http", "url": "https://delemin.com/mcp" }
  }
}
```

The tools and what each costs are listed at https://delemin.com/developers/mcp.
