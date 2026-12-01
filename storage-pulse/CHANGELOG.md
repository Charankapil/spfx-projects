# Changelog

## 2.6.3

### Fixed
- **Start scan took far longer than an instant estimate on large
  libraries.** Since 2.6.0, folder listings also asked for every
  subfolder's own subfolders, which is a heavy query on libraries of a
  million files. Scans and instant estimates now list folders the
  lightweight way again, as in 2.4. Only **List every folder** asks for
  subfolder names.
- A folder whose items are all files (SharePoint's item count equals its
  file count) has no subfolders, so it is no longer opened. That saves
  most folder listings at no cost.
- Search queries for an estimate are sent together instead of one after
  another, and a query that was not needed is gone. Each query falls back
  on its own if SharePoint rejects the response format.
- A standard scan estimates the large libraries first, then reads the
  small ones (one request each). It no longer asks for each library's
  storage figures twice, or lists folders in small libraries.
- An unfinished standard scan no longer counts small libraries waiting to
  be read as done.


## 2.6.2

### Fixed
- **A standard scan could run for a long time without showing anything.**
  It listed every folder of each large library before its search estimate,
  which on deep folder trees meant thousands of requests at the gentle
  pace. Now each library gets its estimate first and then at most 25 folder
  listings (biggest folders first, any depth), so a standard scan finishes
  in minutes.
- Progress is saved while a standard scan estimates libraries, and a
  resumed scan does not ask search again for libraries already estimated.
- The progress panel says what is happening in each library ("asking
  SharePoint search", "listing the biggest folders").

### Added
- **List every folder** on the Folders card lists all the folders a scan
  left out (up to 3,000 listings per library), with its own progress.


## 2.6.1

### Added
- **Other site collections** button in the header of a normal Storage
  Pulse page, for people who may scan. It opens the central overview right
  there, with *Back to this site*. Until now the central overview was only
  reachable by changing *What it scans* in the web part settings.


## 2.6.0

### Changed
- **Start scan is now the standard scan.** It lists every site and
  library, reads libraries of up to 5,000 items file by file (one request
  each, exact), and gives every larger library an instant estimate from
  SharePoint search. A site with million-file libraries is covered in
  minutes.
- **Deep scan** (new button) reads every file in every library. It
  replaces the *How to scan* setting: a deep scan never measures libraries
  as a whole.

### Added
- **Every folder** in instant estimates and standard scans, not only the
  biggest. Each listing also says which folders have subfolders, so
  folders with nothing below them cost no request, and the walk goes to
  any depth (up to 3,000 listings per library). Tenants that do not
  support this fall back to listing each folder.
- The folder card (now *Folders*) has a filter, *Biggest first* and *As a
  tree* views, and shows more in steps of 100.


## 2.5.0

### Added
- **Central mode.** Set *What it scans* to *Any site collection (central
  overview)* to scan any site collection on the tenant from one page.
  - **Scan a site collection** lists the site collections you can open,
    from SharePoint search, or takes a pasted address of a site, page or
    library. Access is checked first, and a site you can't open says why.
  - Each site opens in the full view, with scan, site map, instant
    estimate, resume and retry, and a button back to the overview.
  - The overview shows every site collection scanned from the page:
    storage used, files, inactive size and share for the chosen period,
    libraries read or estimated, and the last scan. It can be sorted and
    exported to CSV, and a site can be removed from it.
  - Results are saved on the central site only, one file per site
    collection plus an index for the overview.
- Scans still use the signed-in person's own access; no app registration
  or admin consent is needed.


## 2.4.0

### Fixed
- **Very large libraries no longer start over.** Until now a library was
  the smallest piece a scan could save. When a scan paused for throttling,
  the page was closed or the connection dropped, a library part-way
  through was saved as unread, and **Resume scan** read it again from its
  first file. On a library of a million files this meant the scan could
  keep starting over and never get to the end. Now the position of every
  ID range is saved with the scan's progress, every minute and inside the
  library, and a resume carries on from there.
- The automatic second try, and **Retry failed**, read only the batches
  that failed, not the whole library again.

### Added
- **Instant estimate** on the map: figures for the ticked libraries in
  about twenty requests each, whatever their size, without reading files.
  Counts by age band and file type come from SharePoint search. Sizes are
  estimated from search's size ranges and scaled to SharePoint's storage
  figures. The largest old files come with their exact sizes. Estimated
  libraries show on the dashboard marked *estimated from search*, with the
  share of files search found, until they are read file by file.
- **Biggest folders.** Libraries over 5,000 items get SharePoint's own
  figures for their biggest folders: size, version history, file count and
  last change, opened biggest first within a fixed request budget. Whole
  folders with no change for the chosen period are reported as inactive,
  exactly. The folders can be exported to CSV.
- The libraries CSV says where each library's figures come from (read file
  by file, measured as a whole, or a search estimate).


## 2.3.0

### Added
- **Choose what to scan.** A new map lists every site, subsite and library
  with SharePoint's own size and file count for each (one request per
  library, no files read). Tick the ones to read now and leave the rest for a
  later visit; sites have tri-state checkboxes that cover their subsites, and
  a filter box narrows a long list. Libraries above 250,000 files or 200 GB
  are flagged as large.
- **Results that build up over several visits.** **Scan selected** reads only
  the ticked libraries and merges them into the saved result; libraries read
  before stay as they are (or are replaced when ticked again). Ages stay
  measured from the first scan's start, so libraries added on different days
  are consistent with each other. Each library records when it was read.
- **Coverage.** The header and dashboard say how much has been read ("42 of
  181 libraries", and the share of the library storage), and libraries still
  on the map are left out of the totals. "Where the site collection storage
  goes" is shown once everything has been read.
- Pausing, checkpoints and **Resume scan** work for a selected scan the same
  way as for a full one. **Refresh map** adds new libraries and drops deleted
  ones without touching what was read.
- **Only the people I name** for *Who can run a scan*: list email addresses
  in the settings and only those people see the scan buttons, whether or not
  they own the site. It is a control on this page, not a permission change
  in SharePoint. Named people also save scans for everyone.

### Changed
- An unfinished scan is offered when its checkpoint is newer than the saved
  result (it used to compare the scan start, which selective scans keep).
- The libraries CSV lists libraries not read yet as "Not scanned yet".

## 2.2.0

### Fixes
- **The scan could contribute to tenant-wide throttling.** It ran up to six
  requests at once with almost no gap, at the same pace all the time. When
  SharePoint answered `429`, only that request waited; the others kept
  sending and were refused too. Against a simulated tenant that throttles
  above 8 requests a second, v2.1.1 sent 26 requests during throttling
  holds; v2.2 sends none, with a third of the throttles.
- **Throttling made libraries "fail" and sent you to Retry failed.** After
  12 throttled retries a request gave up and the library was marked failed.
  Throttling is now a pause, never a failure.

### Added
- **Scan speed** setting: Gentle (default), Balanced or Fast. Gentle is
  about three to four times slower than v2.1.1; see the README.
- **One request governor for the whole scan.** It spaces requests, caps
  requests in flight, holds everything on `Retry-After` (with jitter),
  halves the allowed concurrency on each throttle and raises it again
  after a run of successes.
- **Pause and resume.** After an hour of accumulated throttling the scan
  pauses with its progress saved. Owners' progress is also saved about every
  minute as the scan runs. **Resume scan** reads only the libraries still
  unread, and an unfinished scan is offered on the next visit (with
  **Discard**). Ages stay measured from the original scan start.
- **Throttling shown as a calm status** in the scan panel: countdown, reduced
  speed and how many times the scan was slowed, instead of an error.
- **Automatic second pass** for libraries that failed with a server error,
  timeout or network drop, after a 15-second cool-down.
- A test hook and a simulated throttling tenant (a rate limit, and an
  outage) in the test suite, including a check that nothing is sent while
  a hold is active.

## 2.1.1

### Fixes
- **HTTP 406 ("Not Acceptable") on item queries abandoned whole
  libraries.** SharePoint rejects the format of a request without saying
  which part it dislikes, and it did so on the first item request of many
  libraries in one tenant (54 of 181). The scan treated any 4xx as final, so
  those libraries were skipped entirely and the totals were understated.
  Item queries now fall back in order:
  1. `$filter` on `Id` plus `$orderby=Id`, lean `Accept` header (fastest);
  2. the same without `$orderby`;
  3. the same with SharePoint's default `Accept` header.

  The working form is learned within a few libraries, so the wasted
  requests stay a small constant. The dashboard notes how many libraries
  needed a fallback. A 406 that survives all three forms is reported as a
  real failure with a clear message.
- The highest-ID lookup for large libraries also retries with the default
  header, and otherwise reads the library as one range instead of failing.

**After upgrading:** open the page and click **Retry failed**. It re-reads
only the libraries that failed in the last scan.

## 2.1.0

### Fixes
- **Cancel and error handling were broken in the deployed web part.** The
  SPFx build compiles to ES5, where subclasses of `Error` lose their type.
  So `instanceof` checks for a cancelled scan or an HTTP error were always
  false:
  - a cancel was recorded as library failures instead of stopping cleanly;
  - failed pages were not retried with smaller page sizes as designed;
  - throttling, timeouts and access denied all looked the same.

  Both error classes now restore their prototype. The unit tests run against
  the compiled `lib/` output, so this kind of problem is caught.
- **Failures no longer say "with your access".** Each failure now states its
  cause (throttling, server error or timeout, list view threshold, access
  denied, not found or network).
- **One unreadable item no longer stops the rest of its library.** Paging
  now walks through IDs itself. A batch that fails even at 500 items is
  skipped and recorded, and the rest of the library is still read.
- **"Time left" is based on the last minute of progress.** Early per-library
  overhead used to inflate the estimate.

### Faster
- Four libraries are read at once, with at most six requests in flight
  across the whole scan. Small libraries no longer wait for each other.
  Measured on a simulated site of 72 libraries at 300 ms per request:
  66 s → 17 s.
- New **Quick scan** (the default). A library nobody has changed for the
  chosen "Inactive after" period is measured as a whole from SharePoint's
  storage metrics: one request instead of reading every file. That drops
  the same simulated site to 12 s, with 30% fewer requests. The split
  stays exact up to that period. For longer periods, those libraries count
  by the date of their last change, and the dropdown marks those periods
  "(approx.)". Choose **Detailed** in the settings to read every file.
- The highest item ID is looked up only when it's needed (large libraries,
  or skipping a bad batch).

### Added
- **Scan issues** panel: every site and library that could not be read
  completely, with the reason.
- **Retry failed** button: re-reads only what failed and merges it into the
  saved result.
- **Where the site collection storage goes**: the site's storage figure
  split into inactive files, active files, version history (and how much
  of it is in dormant libraries), and everything else (recycle bins,
  unscanned hidden or skipped libraries, lists).
- A CSV column saying whether each library was measured as a whole, plus
  the library's last change.

## 2.0.0 — Storage Pulse

Renamed from Storage Activity Analyser. The solution ID and web part ID are
unchanged, so existing pages and saved scans keep working (see *Upgrading*
in the README).

### Security
- The saved results file (in Site Assets, often editable by members) is now
  treated as untrusted. Links from it are only rendered when they're `https`
  on the tenant's own host. A tampered `javascript:` URL could previously
  run script when clicked.
- Every value in the saved file is checked, and sizes are capped. A damaged
  or edited file shows a warning instead of crashing the web part.
- "Last scanned by" now comes from SharePoint's record of who last modified
  the file, not from the file's contents.

### Fixes
- Cancel now stops the scan immediately. Before, it could wait up to 5
  minutes during a throttling back-off.
- Throttling retries and network retries use separate counters. Before, one
  network blip after a few throttled attempts failed the request.
- SharePoint's error messages are read from `nometadata` responses. Before,
  they appeared as raw JSON.
- The progress bar compares items with items, so it now reaches 100%.
- Links to files and libraries with `#` or `%` in their names now work.

### Added
- New settings:
  - include hidden libraries, such as the Preservation Hold Library;
  - skip system libraries;
  - libraries to skip;
  - who can run a scan;
  - warn when results are older than N days.
- A stale-results banner.
- A dark variant for dark section backgrounds and dark themes. Microsoft
  Teams tab and personal app support.
- A new look:
  - animated logo, and aurora header;
  - ring gauge;
  - live scan panel with radar, steps, speed and time left;
  - glass cards, staggered chart animations and loading skeletons.
  All animation respects "reduce motion".
- All on-screen text moved to `loc/en-us.js` for translation.
- Screen-reader progress announcements, and focusable warning icons.
- An error boundary.
- A logo, App Catalog icon, toolbox icon, screenshot and store categories.
- A test suite (unit, scan engine, browser) and a GitHub Actions workflow.

### Changed
- By default only site owners and site collection admins can run a scan.
  v1 let anyone scan for themselves.
- Package file name: `storage-pulse.sppkg`.

## 1.1.0
- Storage by file type and by category, with a CSV export.

## 1.0.1
- Parallel reading of very large libraries, leaner responses, longer
  throttling tolerance, next-link fallback, reporting of items hidden by
  permissions.

## 1.0.0
- First release as Storage Activity Analyser.
