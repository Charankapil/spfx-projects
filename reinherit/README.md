# ReInherit

<img src="assets/reinherit-logo-256.png" alt="ReInherit logo" width="96" align="right">

**Find unique permissions and put SharePoint back on inherited permissions,
in bulk, with a report of every change.** Install it on one site, then
pick any site collection in the tenant, choose sites, libraries, lists or
folders and how deep to go, review what was found, and restore inheritance
on all of it at once. It works on libraries with millions of files. No
Azure app registration, no PowerShell, one `.sppkg`.

![ReInherit restore report](docs/images/restore-report.png)
<sub>Sample data from a fictional site collection.</sub>

Years of "Share" clicks, one-off folder permissions and migrated ACLs leave
a site with thousands of objects that no longer follow the site's
permissions. SharePoint's own UI resets inheritance one item at a time, and
the usual script (`Get-PnPListItem` then `ResetRoleInheritance` per item)
needs an app registration or admin session and takes hours on a large
library. ReInherit runs in the page as a site owner and does the same job
in bulk.

## Highlights

- **One page for every site collection.** Add the web part to one page,
  for example on an admin site, and use **Change site** to work on any
  site collection in the tenant: search by name, or paste any link from
  the site. Reports for every site are kept in one place.
- **Choose the scope.** A tree of the site collection: subsites, lists,
  libraries and folders, loaded as you expand it. Objects that have unique
  permissions now are tagged **Unique**. Select as many as you need.
- **Recursive or not.** Restore just the selected objects, or everything
  below them. Choose which kinds of object to restore below the selection
  (subsites, lists and libraries, folders, files and list items) and how
  deep into folders to go: all the way down to the last file, or only the
  top 1, 2, 3 … folder levels.
- **Review before anything changes.** The scan only reads. You see every
  object with unique permissions, can filter and exclude any that should
  stay unique, and confirm before the restore starts.
- **Built for millions of items.** Items are read 5,000 IDs at a time,
  which stays under the list view threshold in a library of any size; a
  selected folder or a depth limit is walked folder by folder instead, so
  only that part of the library is read. Resets go 100 per REST `$batch`
  request. Throttling, including SharePoint's *Throttle.htm* page, pauses
  the run and it then continues by itself.
- **A report you can hand to someone.** Headline figures, a breakdown by
  type, and a searchable table of every site, list, folder and file that
  had unique permissions and what happened to it. Optionally records **who
  had access before** each reset. Every run is saved to the site under
  **Reports**, and exports to CSV for Excel.
- **Safe to re-run.** A restore that is stopped or fails part-way can be
  resumed with **Retry failed / unprocessed**. Running a new scan over the
  same scope only finds what is still unique.
- **Nothing outside SharePoint.** Runs as the signed-in user through SPFx's
  `SPHttpClient`. No Entra ID app, client secret, Graph permissions or
  tenant admin consent.

## How it works

![Choose what to clean up](docs/images/choose-scope.png)

0. **Pick the site collection.** The page opens on its own site. Click
   **Change site** in the header to work on another one.

1. **Choose scope.** Tick sites, libraries, lists or folders in the tree
   and set the options.
2. **Find unique permissions.** ReInherit walks the scope and lists every
   object whose `HasUniqueRoleAssignments` is true. The scan is saved as a
   report straight away, so it also works as a permissions audit.
3. **Review.** Filter by type, status or path, and **Exclude** anything
   that should keep its own permissions.
4. **Restore inheritance.** After you confirm, each remaining object's
   current permissions are backed up into the report (if backup is on),
   then `ResetRoleInheritance` is called on it.
5. **Report.** See what was restored and what failed and why, retry the
   failures, or export the CSV.

![Review before restoring](docs/images/review.png)

### Options

| Option | What it does |
| ------ | ------------ |
| **Include everything below the selection** | Off: only the selected sites, lists and folders are checked. On: everything underneath them is checked as well. |
| **Restore the selected objects themselves** | Also reset the ticked site, list or folder, not just what is below it. Off is useful when a library should keep its own permissions but everything inside should follow the library. |
| **Subsites (and walk into them)** | Go into subsites of a selected site, and restore subsites that have unique permissions. |
| **Lists and libraries** | Restore lists and libraries (below a selected site) that have unique permissions. |
| **Folders** / **Files and list items** | Restore folders, and files or list items, that have unique permissions. Untick **Files** to fix the folder structure but leave individually shared files alone. |
| **How deep into folders** | All levels (down to the last file), or 1, 2, 3, 4, 5 or 10 levels below the selected library or folder. A top-level file or folder is level 1. |
| **Speed** | **Gentle** (default): one request at a time, at least a second apart. Use it for big libraries and busy tenants. **Standard**: two at a time, 150 ms apart. Faster, but more likely to be throttled. Either way, throttling pauses the run rather than failing it. |
| **Back up current permissions into the report** | Before each reset, read the object's role assignments and store them in the report as *"Finance Members: Contribute; Jane Doe: Read"*. `Limited Access` is left out because SharePoint manages it itself. If an object's permissions can't be read, that object is not reset. |

### What restoring inheritance does

Resetting inheritance **deletes the object's own role assignments** and
makes it use its parent's permissions again. Anyone who had access only
through the object's unique permissions, including people given access
through a **sharing link**, loses that access. This is what SharePoint's
*Delete unique permissions* button does, applied in bulk. It can't be
undone automatically; with backup on, the report records exactly who had
which access so it can be put back by hand if needed.

A few things are never touched:

- The **root site** of a site collection. It has no parent to inherit
  from.
- Hidden lists, catalogs (master pages, web part gallery, etc.) and
  SharePoint's own system lists.
- App webs (add-in sites).
- **Style Library**, **Form Templates** and the `_catalogs` galleries. They
  often have unique permissions on purpose (for example read access to a
  site's branding files), so they are never offered or reset.

## Why it scales

A library with a million files and a few thousand unique permissions is
the case ReInherit is built for.

1. **Structure is cheap to read.** Sites, lists and folders in the picker
   come from `_api/web/webs`, `_api/web/lists` and `Folder/Folders`, one
   level at a time. None of these enumerate files.
2. **Whole libraries are read in ID ranges.**
   `items?$select=Id,FileRef,FSObjType,HasUniqueRoleAssignments&$filter=Id ge 1 and Id le 5000`,
   then 5,001–10,000, and so on up to the list's highest ID (one range at
   a time in Gentle mode, two in Standard). `Id` is always indexed, so
   every request stays under the 5,000-item list view threshold no matter
   how big the library is. A million items is about 200 requests. A range
   that times out is split in half and retried, at most twice; a range
   that still fails is recorded in the report and the scan carries on.
3. **Only what matters is kept.** Rows without unique permissions are
   counted and dropped, so memory grows with what is found, not with the
   size of the library.
4. **Selected folders and depth limits are walked, not read in full.**
   When you pick a folder, or limit how deep to go, ReInherit lists just
   those folders' subfolders (and files, if wanted) level by level, with
   `Folder/Folders` and `Folder/Files`, and stops at the depth limit.
   Picking one folder of a 500,000-item library reads that folder, not the
   whole library. If the walk would cost more than reading the library by
   ID ranges (a very deep tree, or a folder holding more than 5,000 items
   directly), it hands over to the ID-range read automatically.
5. **Folders share a pass.** Several folders selected in the same library
   are covered by one pass over that library, and a folder inside a
   library that has already been scanned in full is not read again.
6. **Resets are batched.** Objects are grouped by site and sent as
   `ResetRoleInheritance` calls, 100 per `_api/$batch` request (one batch
   at a time in Gentle mode, two in Standard). Each call is in its own change set, so one failure affects
   one object only. The permission backup is batched the same way. If a
   tenant rejects `$batch`, ReInherit falls back to one call at a time.
7. **Throttling is shared, not per request.** When SharePoint throttles,
   whether with `429` / `503` or by redirecting the browser to its
   *"Something's not right"* page (`/_layouts/15/Throttle.htm`), *every*
   request pauses, the screen says how long for, and the scan then carries
   on by itself. The throttle page means "stop for a while", so those
   pauses start at 30 seconds and grow to 5 minutes. A throttled request is
   retried as it is, never split into more requests. Gateway errors (`502`,
   `504`) and dropped connections are retried. **Stop** ends a wait straight
   away.
8. **It stops instead of piling up errors.** If 5 reads of a library fail
   in a row, ReInherit stops reading that library and reports it once.
9. **Speed is your choice.** **Gentle** (the default) sends one request at
   a time, at least a second apart, which is the right setting for very
   large libraries and busy tenants. **Standard** sends two at a time, 150 ms
   apart.

**Rough timings.** Scanning costs about one request per 5,000 item IDs.
Restoring costs about one request per 100 objects, or two with backup on.
Actual speed depends on your tenant's throttling.

**Keep the page open.** The work runs in your browser tab. Closing or
reloading the tab stops it (the browser asks first). If that happens, run
the scan again: the objects that were already restored no longer have
unique permissions, so only the rest are found.

## Working on any site collection

![Choose a site collection](docs/images/site-switcher.png)

The header shows which site collection you're working on and what you're
allowed to do there. **Change site** opens a panel where you can:

- **Search** by name. This uses the search index, so it only lists sites
  you can open, and a brand-new site may take a while to appear.
- **Paste a link**: the site's address, or any link from it, such as a
  library, folder, list or document. A subsite link opens its site
  collection; you can then pick the subsite in the tree.
- **Reopen a recent site.** The last eight sites you opened are
  remembered in your browser.

When you open a site, ReInherit checks your rights there. You need *Manage
Permissions* (site owners have it) or site collection administrator rights
to clean it up. On any other site you can browse but not restore, and the
page says so.

There is no extra setup and no elevated account: every call runs as you,
through SPFx's `SPHttpClient`, which fetches a request digest for
whichever site a change goes to. So a SharePoint admin who isn't a member
of a site still needs to be made its site collection administrator first,
exactly as they would in the SharePoint UI.

Only sites on the same host name as the page can be opened. OneDrive sites
(`-my.sharepoint.com`) are on another host the browser won't call.

## Reports

![Reports for every site](docs/images/reports.png)

Every scan, and the restore that follows it, is saved as a report in the
**root site of the site collection hosting the page**, whichever site the
run was for. That one page is the central record of every clean-up:

- `SiteAssets/ReInherit/reinherit-report-<id>.json`: one file per run.
- `SiteAssets/ReInherit/reinherit-index.json`: a short list of recent runs
  (the last 200), used by the **Reports** tab.

The **Reports** tab lists past runs: which site, when, who ran them, the
scope, and how many objects were found, restored and failed. Filter it by
site. Open any run to see its full
report and export it to CSV.

The CSV has one row per object: status, type, name, path, site, list, item
ID, folder depth, permissions before restore, restored-at time and any
error message. Parts of the scope that could not be read are listed at the
end.

**Who can see the reports.** The `ReInherit` folder inherits the Site
Assets library's permissions on the hosting site, which usually means that
site's members can read it. Because it collects reports for every site, a
report can name files on other sites that had unique permissions and, with
backup on, who had access to them. Host the web part on a site that only
admins can open, or give the `ReInherit` folder its own permissions.

## Who can use it

- **Restoring inheritance** on a site collection needs *Manage
  Permissions* there (site owners have it) or site collection
  administrator rights. This is checked for each site you open.
- **Anyone who can open the page** can see the **Reports** tab.
- Everything runs as the signed-in user. Subsites, lists and items the
  user can't manage return an error, which is recorded against that object
  or in the report's scan errors, and the rest of the run continues. Run it
  as a site collection administrator to cover everything.
- Saving reports needs write access to Site Assets on the hosting site's
  root. If the save fails, the report stays on screen and a warning says to
  export it.

## Get started

1. Download [`releases/reinherit-webpart.sppkg`](releases/reinherit-webpart.sppkg).
2. Upload it to your tenant or site collection **App Catalog** and click
   **Deploy**. The solution uses `skipFeatureDeployment`, so it can be made
   available to all sites without activating a feature on each one.
3. Add the **ReInherit** web part to a page on **one** site, ideally an
   admin site only your SharePoint admins can open. That site keeps the
   reports for every site collection.
4. Click **Change site** to choose the site collection to clean up, pick
   what to clean up, and click **Find unique permissions**.

No app registration, API permission request or admin consent is needed.

## Project layout

```
assets/
  reinherit-logo.svg                Logo (also embedded as the toolbox icon)
  reinherit-logo-256.png
sharepoint/images/
  ReInheritAppIcon.png              App Catalog icon
src/webparts/reInherit/
  ReInheritWebPart.ts               Web part entry point, property pane
  ReInheritWebPart.manifest.json
  components/
    ReInherit.tsx                   Main flow: scope -> scan -> review -> restore -> report
    ScopePicker.tsx                 Lazy tree of sites, lists, libraries and folders
    OptionsPanel.tsx                Recursive, object types, folder depth, backup
    ReportView.tsx                  Figures, breakdown by type, filterable table, CSV
    ReportHistory.tsx               Saved runs for every site, filterable by site
    SitePickerPanel.tsx             Change site: search, paste a link, recent sites
    SiteAvatar.tsx                  Site initials avatar
    Logo.tsx                        Inline logo
    format.ts                       Number, date and duration formatting
    ReInherit.module.scss
  services/
    SpRest.ts                       SPHttpClient wrapper: throttling, retries, $batch, cancel
    batch.ts                        $batch request builder and response parser
    SiteService.ts                  Finds site collections, checks your rights there
    ScopeService.ts                 Loads the picker tree for the chosen site
    UniquePermissionScanner.ts      Finds unique permissions (parallel ID ranges)
    InheritanceRestorer.ts          Backs up and resets inheritance, 100 per batch
    ReportStore.ts                  Saves and loads reports in Site Assets
    ExportService.ts                CSV export
    pool.ts                         Small concurrency pool
    httpErrors.ts                   Reads SharePoint's error message from a response
  models/                           Shared TypeScript interfaces
  loc/                              Localized strings
```

## Build

Requires Node.js 18 (SPFx 1.18 does not support Node 19 or later).

```bash
npm install
gulp bundle --ship
gulp package-solution --ship
```

This writes `sharepoint/solution/reinherit-webpart.sppkg`. The prebuilt
package is committed at `releases/reinherit-webpart.sppkg`.

To try it against a real site, run `gulp serve` and open
`https://<tenant>.sharepoint.com/sites/<site>/_layouts/15/workbench.aspx`.

When you upgrade, upload the new package with the **same file name** and
choose **Replace** in the App Catalog.
