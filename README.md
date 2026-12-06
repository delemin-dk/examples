# delemin – examples for deleminAPI and deleminMCP

Official data on Danish companies – annual reports, owners and management, capital, notices, properties, public
contracts and grants – through **deleminAPI** (REST) and **deleminMCP** (Model Context Protocol).

This repository holds small, copy-ready examples. The data and the service itself are not open source; the examples are
(MIT licence). The data's own terms are at https://delemin.com/api-vilkaar.

| Folder | What it shows |
| --- | --- |
| [`api/curl`](api/curl) | Every common call as a one-line `curl` |
| [`api/python`](api/python) | A minimal Python client (standard library only) |
| [`api/javascript`](api/javascript) | The same in JavaScript (Node 18+ or the browser) |
| [`mcp`](mcp) | Connecting deleminMCP to Claude, ChatGPT, Cursor and VS Code |
| [`sheets`](sheets) | `=DELEMIN()` functions for Google Sheets |
| [`zapier`](zapier) | Using delemin in Zapier, Make and n8n |

## SDKs and tools

| Repository | What it is |
| --- | --- |
| [delemin-dk/delemin-js](https://github.com/delemin-dk/delemin-js) | TypeScript and JavaScript SDK, typed from the OpenAPI document |
| [delemin-dk/delemin-python](https://github.com/delemin-dk/delemin-python) | Python SDK – sync and asyncio, typed responses |
| [delemin-dk/n8n-nodes-delemin](https://github.com/delemin-dk/n8n-nodes-delemin) | The delemin node and trigger for n8n |
| [delemin-dk/postman](https://github.com/delemin-dk/postman) | A Postman collection of every operation |
| [delemin-dk/mcp-registry](https://github.com/delemin-dk/mcp-registry) | deleminMCP's entry in the official MCP Registry |
| [delemin-dk/obsidian-delemin](https://github.com/delemin-dk/obsidian-delemin) | delemin for Obsidian |

## Getting started

1. Create a key under **API-nøgler** at https://delemin.com/app/api – free keys get 1,000 calls a month
   (at most 100 a day).
2. Send it as `Authorization: Bearer dlm_…`.
3. The reference is at https://delemin.com/developers/api and the OpenAPI file at https://delemin.com/api/v1/openapi.json.

```bash
export DELEMIN_KEY=dlm_…
curl -H "Authorization: Bearer $DELEMIN_KEY" https://delemin.com/api/v1/companies/24256790
```

Amounts are in DKK. Gross profit is the default top line, because most small Danish companies do not disclose revenue.
Cite delemin as the source with the company's name and CVR number.

## Support

Questions and bugs in the examples: open an issue. Questions about your account or your data: https://delemin.com/kontakt.
Never post an API key in an issue.
