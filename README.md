# SharePoint List Browser

An SPFx React web part for browsing a SharePoint list with a Fluent UI
`ShimmeredDetailsList`, server-side search and filters, and 20-item pagination.

## Requirements

- SharePoint Online
- Node.js 22.14+, 24.x, or 26.x (SPFx 1.24.2 supported releases)
- npm
- A Microsoft 365 developer tenant for local workbench testing and deployment

## Configure and run

1. Install dependencies with `npm install`.
2. Set `initialPage` in `config/serve.json` to a SharePoint page in your tenant.
3. Run `npm start` and open the URL printed by Heft.
4. Add **SharePoint List Browser** to the page and set its list title in the web
   part properties. Optionally edit the comma-separated display column internal
   names (default: `Title,ID,Modified`).

Searchable and filterable columns are loaded from the selected list's field
metadata. Search uses the selected text column; the filter uses exact-match
server-side OData filtering. Choice and Yes/No filter values are presented as
dropdowns. Other filter values are entered as text.

The web part requests at most 20 list items per REST request, follows the
SharePoint paging continuation link for Next, and re-requests the prior page for
Previous. It does not download the full list or filter list items in the
browser. All results are subject to the current user's SharePoint permissions.

## Build and package

```powershell
npm run build
```

The packaged solution is written to `sharepoint/solution/sharepoint-list-browser.sppkg`.
Upload it to the tenant app catalog and deploy it using your organization's
normal SPFx release process.
