// ============================================================
// GridaveraSecureBrowsing Application Customizer
//
// Blanks SharePoint list pages for users who are NOT site admins.
// Runs on every modern SP page load via the App Catalog.
//
// Component ID: 73914507-18ca-4130-850e-85b1894adbb3
//
// Behaviour:
//   1. Calls /_api/web/currentuser?$select=IsSiteAdmin
//   2. If IsSiteAdmin = false → hides the page body and shows
//      a minimal access-denied message
//   3. Site admins / owners see the page normally
//
// This only affects browser access.
// SP REST API calls (plugin, Access, Power BI) are unaffected.
// ============================================================

import { BaseApplicationCustomizer } from '@microsoft/sp-application-base';

export interface IGridaveraSecureBrowsingApplicationCustomizerProperties {
  // No configurable properties needed
}

const BLOCKED_HTML = `
  <div style="
    display:flex;align-items:center;justify-content:center;
    height:100vh;width:100%;
    font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;
    background:#f5f5f5;
  ">
    <div style="text-align:center;max-width:400px;padding:40px;">
      <svg width="48" height="48" viewBox="0 0 24 24" fill="none"
        stroke="#c0392b" stroke-width="1.5" stroke-linecap="round"
        stroke-linejoin="round" style="margin-bottom:16px;">
        <rect x="3" y="11" width="18" height="11" rx="2"/>
        <path d="M7 11V7a5 5 0 0110 0v4"/>
      </svg>
      <h2 style="color:#222;font-size:20px;margin:0 0 8px;">Access Restricted</h2>
      <p style="color:#666;font-size:14px;margin:0;line-height:1.6;">
        Direct SharePoint access is not permitted.<br/>
        Please use the Gridavera Excel plugin to access your data.
      </p>
    </div>
  </div>
`;

export default class GridaveraSecureBrowsingApplicationCustomizer
  extends BaseApplicationCustomizer<IGridaveraSecureBrowsingApplicationCustomizerProperties> {

  public onInit(): Promise<void> {
    const webUrl = this.context.pageContext.web.serverRelativeUrl;

    fetch(`${webUrl}/_api/web/currentuser?$select=IsSiteAdmin`, {
      headers: {
        'Accept': 'application/json;odata=nometadata',
        'odata-version': '',
      },
      credentials: 'same-origin',
    })
    .then(res => res.json())
    .then((data: { IsSiteAdmin?: boolean }) => {
      if (!data.IsSiteAdmin) {
        // Replace entire page body with access-denied screen
        document.documentElement.innerHTML = BLOCKED_HTML;
      }
    })
    .catch(() => {
      // On fetch error, fail open (don't block the page)
    });

    return Promise.resolve();
  }
}
