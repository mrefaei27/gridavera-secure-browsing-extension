# Gridavera Secure Browsing — SPFx Application Customizer

An open-source SharePoint Framework (SPFx) Application Customizer that restricts browser-based access to SharePoint list pages for non-site-admin users.

## What it does

When deployed, this extension runs on every modern SharePoint page load. It calls the SharePoint REST API to check whether the current user is a site admin:

```
GET /_api/web/currentuser?$select=IsSiteAdmin
```

- **Site admins / owners**: see the page normally.
- **All other users**: the page body is replaced with an "Access Restricted" message.

API access (Excel plugin, Power BI, connectors) is **not affected** — only browser-based SharePoint access is restricted.

## Security

| Property | Value |
|---|---|
| SharePoint permissions requested | None |
| External network calls | None |
| Code hosting | SharePoint tenant CDN (no external servers) |
| Data sent externally | None |
| `requiresCustomScript` | `false` |

## Source

All extension logic is in one file:
[`src/extensions/gridaveraSecureBrowsing/GridaveraSecureBrowsingApplicationCustomizer.ts`](src/extensions/gridaveraSecureBrowsing/GridaveraSecureBrowsingApplicationCustomizer.ts)

## Component details

| Property | Value |
|---|---|
| Component ID | `73914507-18ca-4130-850e-85b1894adbb3` |
| SPFx version | 1.22.2 |
| Extension type | Application Customizer |

## Building from source

Requires Node.js 22.x

```bash
npm install
node node_modules/@rushstack/heft/bin/heft build --clean --production
node node_modules/@rushstack/heft/bin/heft package-solution --production
```

Output: `sharepoint/solution/gridavera-secure-browsing.sppkg`

## License

MIT
