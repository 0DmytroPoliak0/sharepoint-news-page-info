# Pulse News Page Info

News Page Info displays the editorial publish date, linked author name, and category below the title of an **FH news page**. It reads the current page’s saved Site Pages metadata with the reader’s SharePoint access.

| Site column internal name | Type |
| --- | --- |
| `FHPulseNewsPagePublishDate` | Date and Time |
| `FHPulseNewsPageAuthor` | Person or Group |
| `FHPulseNewsPageCategory` | Managed Metadata |

The table lists the names verified in the test tenant. The web part also accepts `FHNewsPageAuthor` and `FHNewsPageCategory` from the original brief when the corresponding verified column is unavailable.

The web part displays the editorial calendar day in a long Canadian English date format. It uses the site’s regional time zone when SharePoint returns a time-stamped value. The metadata row is inset 10 px on both sides to align with the article text. On wide web part columns the category sits on the right. On narrow columns the date, byline, and category stack in reading order.

The metadata row uses the site’s Brand Center font for normal text (`--fontFamilyCustomFont800`) and the SharePoint text size, weight, and line-height variables. Where those variables are unavailable, it falls back to the page font and the size estimated from the test-page screenshot. Text and links follow the section’s SPFx theme colors. [Microsoft’s Brand Center font slot reference](https://learn.microsoft.com/en-us/sharepoint/dev/design/use-brand-center-fonts-in-spfx-components)

## Build and test

Run from `packages/news-page-info` with Node 22.14 or later in the Node 22 release line.

```powershell
npm ci --legacy-peer-deps
npm test
npm run build
```

The local tests use synthetic SharePoint responses. The production-mode build writes `sharepoint/solution/pulse-news-page-info.sppkg`. The [implementation work log](NEWS-PAGE-INFO-WORK-LOG.md) records what has been checked and what remains pending.

## Test tenant

For an existing installation, upload the newer package under the same name, select **Replace**, and enable it in the test App Catalog. If **Site contents** offers an update under the app’s **Details**, apply it there. [Microsoft SPFx upgrade guide](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/web-parts/get-started/provision-sp-assets-from-package)

1. Upload and enable the package in the test App Catalog. Install **FraserHealth Pulse News Page Info** on the intended site from **Site contents**. The solution requires site installation and uses existing SharePoint access. [Microsoft SPFx deployment guide](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/web-parts/get-started/serve-your-web-part-in-a-sharepoint-page)
2. Open an editable copy of the sample news page. Check that it uses the **FH news page** content type and that the three columns are available in **Page details**. Choose an editorial publish date that differs from the page’s SharePoint publish date.
3. Populate the author and category, then add **News Page Info** below the title in the main article column. Remove any duplicate mockup text from the test copy and save or publish.
4. Reload and verify the editorial date, the byline and profile destination, and the readable category label. Clear one field and confirm that the other two still appear with clean spacing. Restore the sample values after the test.
5. Check a wide desktop column and a narrow mobile view. Tab to the author link, confirm visible keyboard focus, and compare the date typography with the native SharePoint Published date. Open the published page as a reader and verify that editor messages are hidden.

## Production handoff

Jen confirmed on November 30, 2026 that version **1.0.0.5** worked in the test tenant and was ready for a production deployment request. The production request covers App Catalog enablement. The Pulse team installs the app on the intended sites.

1. Extract `pulse-news-page-info.sppkg` from the deployment ticket attachment. Upload it to the **HealthBC SharePoint App Catalog**. Under **App Availability**, choose **Only enable this app** if that option is displayed, then enable the app. Confirm that **FraserHealth Pulse News Page Info** appears as enabled at version **1.0.0.5**. [Microsoft’s SPFx deployment guide](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/web-parts/get-started/serve-your-web-part-in-a-sharepoint-page)
2. On each intended Pulse site, install **FraserHealth Pulse News Page Info** from **Site contents**. Confirm that **FH news page** and the required Site Pages columns are available. Add **News Page Info** below the title in the main article column.
3. Open a published FH news page as a reader. Verify the editorial date, author profile link, and category label. Check the text alignment on desktop and the stacked layout on mobile.

## Troubleshooting and rollback

- If the web part is absent from the toolbox, verify that the package is enabled and the app is installed on the site.
- If metadata is blank after an edit, save the page and refresh. In edit mode, the web part reports unavailable context, missing columns, or a date it could not display. Check that the list columns use the exact internal names and types listed above.
- If the category name is unavailable, check the selected term in **Page details**. When SharePoint returns a local lookup ID, the web part reads the matching term from the current reader’s site collection taxonomy list. [Microsoft’s taxonomy lookup documentation](https://learn.microsoft.com/en-us/previous-versions/office/sharepoint-csom/jj164584%28v%3Doffice.15%29)
- To roll back a page, remove the web part and republish the page. If a site no longer needs the solution, remove the app after clearing its web part instances.
