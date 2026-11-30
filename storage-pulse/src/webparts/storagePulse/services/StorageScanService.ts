import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

import {
  IAgeHistogram,
  IFileTypeStat,
  ILargeFile,
  ILibraryReadState,
  ILibraryResult,
  ILibraryStorageMetrics,
  IReadRange,
  IScanProgress,
  IScanResult,
  IWebResult,
  ScanScope
} from '../models/IScanResult';
import { ageInMonths, bandIndex, emptyFileTypeStat, emptyHistogram, extensionOf, MIN_THRESHOLD_MONTHS } from './activity';
import { HttpError, ScanCancelledError, ScanPausedError } from './errors';
import { describeError } from './httpErrors';
import {
  DEFAULT_SPEED,
  ISpeedProfile,
  parseRetryAfter,
  RequestGovernor,
  ScanSpeed,
  SPEED_PROFILES
} from './RequestGovernor';
import { encodePath } from './safeData';
import { walkFolders } from './folderWalk';
import { libraryKey } from './siteMap';
import { estimateFromSearch } from './searchEstimate';

export { HttpError, ScanCancelledError, ScanPausedError };

/**
 * Every call goes through the ambient SPHttpClient, which reuses the signed-in
 * user's SharePoint session. No Azure AD app registration, API permission or
 * admin consent is involved, and the scan only sees what the user can open.
 */

interface IWebListItem {
  Title: string;
  ServerRelativeUrl: string;
  WebTemplate: string;
}

interface IListListItem {
  Id: string;
  Title: string;
  ItemCount: number;
  Hidden?: boolean;
  IsCatalog?: boolean;
  BaseTemplate?: number;
  /** Last time a person changed anything in the list (not system updates). */
  LastItemUserModifiedDate?: string;
  RootFolder: { ServerRelativeUrl: string };
}

/** Which libraries a scan reads, and how; set by the site owner in the web part properties. */
export interface IScanOptions {
  scope: ScanScope;
  /** Also read hidden libraries, such as the Preservation Hold Library. Catalogs (_catalogs/*) are always skipped. */
  includeHidden: boolean;
  /** Skip Site Pages, Style Library, Form Templates and Site Assets. */
  excludeSystemLibraries: boolean;
  /** Library titles or URL names to skip, compared case-insensitively. */
  excludedLibraries: string[];
  /**
   * Quick scan: libraries nobody has changed for at least this many months are
   * measured as a whole from SharePoint's storage metrics (one request)
   * instead of file by file. Undefined for a detailed scan.
   */
  quickAfterMonths?: number;
  /**
   * How hard the scan may push SharePoint (default gentle). Throttling is
   * measured per user, per app and per tenant, so a busy scan can slow down
   * other people and tools too.
   */
  speed?: ScanSpeed;
  /** Total time to wait for throttling before pausing the scan so it can be resumed (default 60 minutes). */
  throttlePatienceMs?: number;
  /** How often an unfinished scan's progress is handed to onCheckpoint (default 60 seconds). */
  checkpointEveryMs?: number;
  /** Wait before the automatic second pass over libraries that failed for a transient reason (default 15 seconds). */
  autoRetryDelayMs?: number;
  /**
   * Folder breakdowns: 'biggest' (default for reading files) lists the folders
   * holding most of the storage of libraries over the list view threshold;
   * 'all' lists every folder of every library (instant estimates and the
   * standard scan).
   */
  folderDetail?: 'biggest' | 'all';
  /** Test hook: overrides parts of the speed profile (for example minGapMs: 0). */
  profileOverride?: Partial<ISpeedProfile>;
}

/** URL names of the libraries SharePoint creates for the site itself rather than for people's files. */
const SYSTEM_LIBRARY_URL_NAMES = ['sitepages', 'style library', 'formservertemplates', 'siteassets'];
const SITE_PAGES_TEMPLATE = 119;

interface IFileItem {
  Id?: number;
  ID?: number;
  FSObjType?: number | string;
  FileSystemObjectType?: number;
  Modified?: string;
  FileRef?: string;
  File?: { Length?: number | string } | null;
}

interface IItemsPage {
  value?: IFileItem[];
}

interface IStorageMetricsResponse {
  StorageMetrics?: {
    TotalSize?: number | string;
    TotalFileStreamSize?: number | string;
    TotalFileCount?: number | string;
    LastModified?: string;
  };
}

/** Network failures (no HTTP response at all) are retried a few times. Throttling is handled by the RequestGovernor. */
const MAX_NETWORK_RETRIES = 3;
/** Total time the scan waits for SharePoint throttling before it pauses so it can be resumed. */
const DEFAULT_THROTTLE_PATIENCE_MS = 60 * 60 * 1000;
const DEFAULT_CHECKPOINT_MS = 60 * 1000;
const DEFAULT_AUTO_RETRY_MS = 15 * 1000;
/**
 * nometadata drops the per-item odata.type / id / etag / editLink fields
 * (also on the expanded File), which makes each 5,000-item page much
 * smaller to download and parse.
 */
const JSON_OPTIONS = { headers: { Accept: 'application/json;odata.metadata=nometadata' } };
/**
 * Item queries come in three forms, tried in this order when SharePoint
 * answers 406 "Not Acceptable" (it rejects a request's format, and which
 * part it dislikes can differ between libraries and tenants):
 *   0  fast:            $filter Id + $orderby=Id, lean Accept header
 *   1  no ordering:     $filter Id only, lean Accept header
 *   2  default headers: $filter Id only, SharePoint's default Accept header
 * Levels 1 and 2 rely on SharePoint returning items in ID order when no
 * $orderby is given (as it does), and the items read are checked against the
 * library's item count afterwards.
 */
const MAX_PAGING_LEVEL = 2;
/** After this many libraries needed a fallback, later libraries start at that level. */
const LEVEL_LEARN_AFTER = 3;
/** Libraries with more items than this are split into ID ranges read in parallel. */
const PARALLEL_ITEM_THRESHOLD = 20000;
const IDS_PER_RANGE = 50000;
/** The REST items endpoint returns at most 5,000 items per page. */
const MAX_PAGE_SIZE = 5000;
/** A page that fails for a reason other than throttling is retried with fewer items, down to this size. */
const MIN_PAGE_SIZE = 500;
/** After a batch still fails at the smallest size it is skipped; a range gives up after this many skips. */
const MAX_SKIPPED_BATCHES = 20;
const LARGEST_FILES_KEPT = 200;
/**
 * Distinct extensions tracked per library. Libraries full of odd names
 * (numbered backups like .001, .002 ...) would otherwise grow the saved
 * result without limit; anything past this is counted as "(other)".
 */
const MAX_FILE_TYPES_PER_LIBRARY = 300;
/** Libraries with at least this many items (SharePoint's list view threshold) get a folder breakdown from storage metrics. */
export const FOLDER_WALK_MIN_ITEMS = 5000;
/** Requests the folder breakdown may use per library: a few for mid-sized libraries, more for very large ones. */
function folderBudget(itemCount: number): number {
  return itemCount >= 100000 ? 60 : 15;
}
/** "List every folder": at most this many listings per library (folders with no subfolders cost none). */
const ALL_FOLDERS_BUDGET = 3000;
/**
 * Standard scans and instant estimates: folder listings per library, biggest
 * folders first, at any depth. Kept small so results come in minutes; "List
 * every folder" lists the rest.
 */
const STANDARD_FOLDERS_BUDGET = 25;

type FolderMode = 'biggest' | 'standard' | 'every';
/** The standard scan reads libraries up to this size file by file (one request: exact and as cheap as an estimate). */
export const EXACT_READ_MAX_ITEMS = 5000;

type FileTypeMap = Map<string, IFileTypeStat>;

/**
 * Says why a request failed in terms a site owner can act on. A site
 * collection admin can still see these: throttling, timeouts and SharePoint
 * refusing a query are not permission problems.
 */
export function describeFailure(err: unknown): string {
  const message = err instanceof Error ? err.message : String(err);
  if (err instanceof HttpError) {
    if (err.status === 429 || err.status === 503) {
      return `SharePoint kept throttling the requests (${message})`;
    }
    if (err.status === 401 || err.status === 403) {
      return `Access denied (${message})`;
    }
    if (err.status === 406) {
      return `SharePoint rejected the request format on every form tried (${message})`;
    }
    if (err.status === 404) {
      return `Not found - it may have been deleted during the scan (${message})`;
    }
    if (/threshold/i.test(message)) {
      return `SharePoint refused the query because of the list view threshold (${message})`;
    }
    if (err.status >= 500) {
      return `SharePoint returned a server error or timed out (${message})`;
    }
    return message;
  }
  if (/fetch|network/i.test(message)) {
    return `The network connection dropped (${message})`;
  }
  return message;
}

function toNumber(value: number | string | undefined | null): number {
  if (typeof value === 'number') {
    return value;
  }
  const parsed = parseFloat(String(value === undefined || value === null ? '' : value));
  return isNaN(parsed) ? 0 : parsed;
}

interface IRun {
  scope: ScanScope;
  rootUrl: string;
  rootTitle: string;
  siteStorageBytes?: number;
  webs: IWebResult[];
  libraries: ILibraryResult[];
  largest: ILargeFile[];
  scanStart: Date;
  options: IScanOptions;
  previousPaging?: { level: number; libraries: number };
  scanKind?: 'standard' | 'deep';
}

export class StorageScanService {
  private cancelled = false;
  /** Pending sleeps, so Cancel can end a long wait at once instead of after it. */
  private waiters: (() => void)[] = [];
  private profile: ISpeedProfile = SPEED_PROFILES[DEFAULT_SPEED];
  private governor: RequestGovernor;
  /** Item query level new libraries start at, raised once several libraries needed a fallback. */
  private pagingFloor = 0;
  private fallbackLibraries = 0;
  private highestLevelUsed = 0;
  /** State of the scan in progress, for checkpoints. */
  private run: IRun | undefined;
  private inProgress: ILibraryResult[] = [];
  /** Libraries that failed for a reason worth one more automatic try (server error, timeout, network). */
  private transient = new Set<ILibraryResult>();
  /** Each library's file types by extension, kept in step with library.fileTypes so checkpoints always see them. */
  private typeMaps = new WeakMap<ILibraryResult, FileTypeMap>();
  private onCheckpoint: ((snapshot: IScanResult) => Promise<void> | void) | undefined;
  private lastCheckpointAt = 0;
  private checkpointing = false;

  /**
   * `targetSiteUrl`: the site collection to scan, when it is not the one
   * hosting the page (central mode). It must be on the same SharePoint host:
   * the calls use the signed-in user's session, so they only reach sites that
   * person can open.
   */
  constructor(private context: WebPartContext, private targetSiteUrl?: string) {
    this.governor = this.createGovernor({ scope: 'siteCollection', includeHidden: false, excludeSystemLibraries: false, excludedLibraries: [] });
  }

  public cancel(): void {
    this.cancelled = true;
    const waiters = this.waiters;
    this.waiters = [];
    waiters.forEach((wake) => wake());
    this.governor.cancel();
  }

  private createGovernor(options: IScanOptions): RequestGovernor {
    this.profile = {
      ...(SPEED_PROFILES[options.speed || DEFAULT_SPEED] || SPEED_PROFILES[DEFAULT_SPEED]),
      ...(options.profileOverride || {})
    };
    return new RequestGovernor(
      this.profile,
      { now: () => Date.now(), sleep: (ms: number) => this.delay(ms) },
      options.throttlePatienceMs !== undefined ? options.throttlePatienceMs : DEFAULT_THROTTLE_PATIENCE_MS
    );
  }

  /** Starts a run: clears the previous one's state and applies the options' speed and patience. */
  private begin(options: IScanOptions, onCheckpoint?: (snapshot: IScanResult) => Promise<void> | void): void {
    this.cancelled = false;
    this.waiters = [];
    this.pagingFloor = 0;
    this.fallbackLibraries = 0;
    this.highestLevelUsed = 0;
    this.inProgress = [];
    this.transient = new Set<ILibraryResult>();
    this.onCheckpoint = onCheckpoint;
    this.lastCheckpointAt = Date.now();
    this.checkpointing = false;
    this.run = undefined;
    this.governor = this.createGovernor(options);
  }

  /** Wraps the caller's progress callback so every update also carries the current throttling state. */
  private makeEmitter(onProgress: (p: IScanProgress) => void): (p: IScanProgress) => void {
    return (p: IScanProgress): void => {
      const state = this.governor.state();
      onProgress({
        ...p,
        throttle:
          state.throttledCount > 0
            ? {
                pausedUntil: state.pausedUntil,
                throttledCount: state.throttledCount,
                concurrency: state.concurrency,
                maxConcurrency: state.maxConcurrency,
                waitedMs: state.waitedMs
              }
            : undefined
      });
    };
  }

  private throwIfCancelled(): void {
    if (this.cancelled) {
      throw new ScanCancelledError('Scan cancelled.');
    }
  }

  /** Waits `ms`, or rejects with ScanCancelledError as soon as the scan is cancelled. */
  private delay(ms: number): Promise<void> {
    this.throwIfCancelled();
    return new Promise<void>((resolve, reject) => {
      const wake = (): void => {
        clearTimeout(timer);
        reject(new ScanCancelledError('Scan cancelled.'));
      };
      const timer = setTimeout(() => {
        this.waiters = this.waiters.filter((w) => w !== wake);
        resolve();
      }, ms);
      this.waiters.push(wake);
    });
  }

  /**
   * GET through the RequestGovernor. Throttling (429/503) is never a failure:
   * the governor holds back every request until Retry-After has passed, and
   * this request simply goes again. Only after the scan has waited longer
   * than its patience does acquire() stop it with ScanPausedError.
   */
  private async getJson<T>(url: string, networkAttempt = 0, lean = true): Promise<T> {
    for (;;) {
      await this.governor.acquire();
      let response: SPHttpClientResponse;
      try {
        response = await this.context.spHttpClient.get(
          url,
          SPHttpClient.configurations.v1,
          lean ? JSON_OPTIONS : undefined
        );
      } catch (err) {
        this.governor.release({ throttled: false });
        this.throwIfCancelled();
        // Network failure or timeout (no response at all): retry a few times.
        if (networkAttempt < MAX_NETWORK_RETRIES) {
          await this.delay(2000 * (networkAttempt + 1));
          return this.getJson<T>(url, networkAttempt + 1, lean);
        }
        throw err;
      }

      const throttled = response.status === 429 || response.status === 503;
      let body: T | undefined;
      let failure: HttpError | undefined;
      try {
        if (response.ok) {
          body = (await response.json()) as T;
        } else if (!throttled) {
          const detail = await describeError(response);
          console.error(`[Storage Pulse] ${response.status} from ${url}: ${detail}`);
          failure = new HttpError(response.status, `${response.status}: ${detail}`);
        }
      } catch (err) {
        this.governor.release({ throttled: false });
        throw err;
      }
      this.governor.release(
        throttled
          ? { throttled: true, retryAfterMs: parseRetryAfter(response.headers.get('Retry-After'), Date.now()) }
          : { throttled: false }
      );
      this.throwIfCancelled();
      if (throttled) {
        continue;
      }
      if (failure) {
        throw failure;
      }
      return body as T;
    }
  }

  private get siteUrl(): string {
    return this.targetSiteUrl || this.context.pageContext.site.absoluteUrl;
  }

  /** Where a scan starts: another site collection always as a whole, otherwise the page's site or site collection. */
  private rootFor(scope: ScanScope): string {
    if (this.targetSiteUrl) {
      return this.targetSiteUrl;
    }
    return scope === 'currentWeb' ? this.context.pageContext.web.absoluteUrl : this.context.pageContext.site.absoluteUrl;
  }

  private get origin(): string {
    return new URL(this.siteUrl).origin;
  }

  private toAbsoluteUrl(serverRelativeUrl: string): string {
    // ServerRelativeUrl comes back unencoded; encode it so "#" or "%" in a name cannot break the URL.
    return `${this.origin}${encodePath(serverRelativeUrl)}`;
  }

  /** Site collection storage as SharePoint reports it; readable by anyone who can read the site. */
  private async getSiteStorage(): Promise<number | undefined> {
    try {
      const json = await this.getJson<{ Usage?: { Storage?: number | string } }>(
        `${this.siteUrl}/_api/site?$select=Usage`
      );
      return json.Usage && json.Usage.Storage !== undefined ? toNumber(json.Usage.Storage) : undefined;
    } catch (err) {
      if (err instanceof ScanCancelledError) {
        throw err;
      }
      return undefined;
    }
  }

  private async getWebTitle(webUrl: string): Promise<string> {
    if (webUrl === this.context.pageContext.web.absoluteUrl) {
      return this.context.pageContext.web.title;
    }
    try {
      const json = await this.getJson<{ Title?: string }>(`${webUrl}/_api/web?$select=Title`);
      return json.Title || webUrl;
    } catch (err) {
      if (err instanceof ScanCancelledError) {
        throw err;
      }
      return webUrl;
    }
  }

  /**
   * getsubwebsfilteredforcurrentuser only returns subsites the user can open,
   * so broken-inheritance subsites do not turn into a wall of 403s. App webs
   * live on a separate domain and are skipped.
   */
  private async getSubwebs(webUrl: string): Promise<IWebListItem[]> {
    const json = await this.getJson<{ value?: IWebListItem[] }>(
      `${webUrl}/_api/web/getsubwebsfilteredforcurrentuser(nwebtemplatefilter=-1,nconfigurationfilter=0)` +
        `?$select=Title,ServerRelativeUrl,WebTemplate`
    );
    return (json.value || []).filter((w) => w.WebTemplate !== 'APP');
  }

  /**
   * Every document library (BaseType 1) the options allow: Documents, Site
   * Assets, Site Pages, custom libraries and so on - they all count towards
   * the site's storage.
   */
  private async getLibraries(webUrl: string, options: IScanOptions): Promise<IListListItem[]> {
    const json = await this.getJson<{ value?: IListListItem[] }>(
      `${webUrl}/_api/web/lists?$filter=BaseType eq 1` +
        `&$select=Id,Title,ItemCount,Hidden,IsCatalog,BaseTemplate,LastItemUserModifiedDate,RootFolder/ServerRelativeUrl` +
        `&$expand=RootFolder`
    );
    const excluded = options.excludedLibraries.map((n) => n.trim().toLowerCase()).filter((n) => n.length > 0);
    return (json.value || []).filter((list) => {
      const urlName = decodeURIComponent(
        list.RootFolder.ServerRelativeUrl.substring(list.RootFolder.ServerRelativeUrl.lastIndexOf('/') + 1)
      ).toLowerCase();
      if (list.IsCatalog || urlName.charAt(0) === '_') {
        return false;
      }
      if (list.Hidden && !options.includeHidden) {
        return false;
      }
      if (
        options.excludeSystemLibraries &&
        (list.BaseTemplate === SITE_PAGES_TEMPLATE || SYSTEM_LIBRARY_URL_NAMES.indexOf(urlName) >= 0)
      ) {
        return false;
      }
      return excluded.indexOf(list.Title.toLowerCase()) < 0 && excluded.indexOf(urlName) < 0;
    });
  }

  /**
   * SharePoint's own storage figures for the whole library: size with and
   * without version history, file count and the most recent change anywhere
   * in it. Not every user can read them, so failure is not an error.
   */
  private async getStorageMetrics(webUrl: string, listId: string): Promise<ILibraryStorageMetrics | undefined> {
    try {
      const json = await this.getJson<IStorageMetricsResponse>(
        `${webUrl}/_api/web/lists(guid'${listId}')/RootFolder?$select=StorageMetrics&$expand=StorageMetrics`
      );
      const m = json.StorageMetrics;
      if (!m) {
        return undefined;
      }
      return {
        totalSize: toNumber(m.TotalSize),
        fileStreamSize: toNumber(m.TotalFileStreamSize),
        fileCount: m.TotalFileCount === undefined ? undefined : toNumber(m.TotalFileCount),
        lastModified: m.LastModified
      };
    } catch (err) {
      if (err instanceof ScanCancelledError) {
        throw err;
      }
      return undefined;
    }
  }

  private newLibrary(list: IListListItem, webUrl: string, webTitle: string): ILibraryResult {
    return {
      id: list.Id,
      title: list.Title,
      webTitle,
      webUrl,
      url: this.toAbsoluteUrl(list.RootFolder.ServerRelativeUrl),
      itemCount: list.ItemCount,
      files: 0,
      bytes: 0,
      histogram: emptyHistogram(),
      lastUserChange: list.LastItemUserModifiedDate,
      pending: true
    };
  }

  private async discoverWebs(
    webUrl: string,
    title: string,
    webs: IWebResult[],
    libraries: ILibraryResult[],
    options: IScanOptions,
    progress: IScanProgress,
    onProgress: (p: IScanProgress) => void
  ): Promise<void> {
    this.throwIfCancelled();
    progress.currentItem = webUrl;
    progress.websFound++;
    onProgress({ ...progress });

    const web: IWebResult = { title, url: webUrl };
    webs.push(web);
    const errors: string[] = [];

    let lists: IListListItem[] = [];
    try {
      lists = await this.getLibraries(webUrl, options);
    } catch (err) {
      if (err instanceof ScanCancelledError) {
        throw err;
      }
      errors.push(`Libraries: ${describeFailure(err)}`);
    }
    for (const list of lists) {
      libraries.push(this.newLibrary(list, webUrl, title));
      progress.itemsExpected += list.ItemCount;
    }
    progress.librariesFound = libraries.length;
    onProgress({ ...progress });

    let subwebs: IWebListItem[] = [];
    try {
      subwebs = await this.getSubwebs(webUrl);
    } catch (err) {
      if (err instanceof ScanCancelledError) {
        throw err;
      }
      errors.push(`Subsites: ${describeFailure(err)}`);
    }
    if (errors.length > 0) {
      web.error = errors.join(' | ');
    }

    for (const sub of subwebs) {
      await this.discoverWebs(this.toAbsoluteUrl(sub.ServerRelativeUrl), sub.Title, webs, libraries, options, progress, onProgress);
    }
  }

  /** The library's highest item ID, or undefined if it cannot be read. */
  private async getMaxId(library: ILibraryResult): Promise<number | undefined> {
    const url = `${library.webUrl}/_api/web/lists(guid'${library.id}')/items?$select=Id&$orderby=Id desc&$top=1`;
    // Lean header first, then SharePoint's default one; without a highest ID the library is simply read in one range.
    for (const lean of [true, false]) {
      try {
        const json = await this.getJson<IItemsPage>(url, 0, lean);
        const top = (json.value || [])[0];
        return top ? Number(top.Id !== undefined ? top.Id : top.ID) || 0 : 0;
      } catch (err) {
        if (err instanceof ScanCancelledError) {
          throw err;
        }
        if (!(err instanceof HttpError) || err.status !== 406) {
          return undefined;
        }
      }
    }
    return undefined;
  }

  /**
   * Splits a library into ID ranges so several readers can page through it
   * at once. ID is the list's primary key, so filtering on it is allowed on
   * libraries of any size. The last range is open-ended so files added during
   * the scan are not missed.
   */
  private planRanges(library: ILibraryResult, maxId: number | undefined): IReadRange[] {
    if (library.itemCount <= PARALLEL_ITEM_THRESHOLD || !maxId || maxId <= IDS_PER_RANGE) {
      return [{ from: 0, cursor: 0 }];
    }
    const ranges: IReadRange[] = [];
    for (let from = 0; from < maxId; from += IDS_PER_RANGE) {
      ranges.push(from + IDS_PER_RANGE >= maxId ? { from, cursor: from } : { from, to: from + IDS_PER_RANGE, cursor: from });
    }
    return ranges;
  }

  private typesOf(library: ILibraryResult): FileTypeMap {
    let map = this.typeMaps.get(library);
    if (!map) {
      map = new Map<string, IFileTypeStat>();
      if (!library.fileTypes) {
        library.fileTypes = [];
      }
      for (const stat of library.fileTypes) {
        map.set(stat.extension, stat);
      }
      this.typeMaps.set(library, map);
    }
    return map;
  }

  /** SharePoint's figures for a library's folders (no files are read). */
  private async addFolders(library: ILibraryResult, mode: FolderMode, onFound?: (found: number) => void): Promise<void> {
    const { folders, note, complete } = await walkFolders(
      <T>(url: string) => this.getJson<T>(url),
      library,
      mode === 'biggest'
        ? { maxRequests: folderBudget(library.itemCount), all: false, onProgress: onFound }
        : { maxRequests: mode === 'every' ? ALL_FOLDERS_BUDGET : STANDARD_FOLDERS_BUDGET, all: true, onProgress: onFound }
    );
    library.folders = folders;
    library.foldersNote = note;
    library.foldersAt = new Date().toISOString();
    if (complete) {
      delete library.foldersPartial;
    } else {
      library.foldersPartial = true;
    }
  }

  /** Turns ID windows that were skipped into ranges to read again; the rest of the library stays as read. */
  private reopenGaps(library: ILibraryResult): void {
    const state = library.readState as ILibraryReadState;
    state.ranges = state.gaps.map((g) => ({ from: g.from, to: g.to, cursor: g.from }));
    state.gaps = [];
    delete library.error;
    delete library.partial;
    delete library.unreadItems;
  }

  /**
   * Quick scan shortcut: a library nobody has changed for at least the quick
   * threshold is measured from its storage metrics. SharePoint updates the
   * list's LastItemUserModifiedDate (and the metrics' LastModified) on any
   * change by a person, so every file in it is at least that old.
   */
  private measureAsWhole(
    library: ILibraryResult,
    metrics: ILibraryStorageMetrics | undefined,
    scanStart: Date,
    quickAfterMonths: number | undefined
  ): boolean {
    if (quickAfterMonths === undefined || !metrics || metrics.fileCount === undefined || !library.lastUserChange) {
      return false;
    }
    const dates = [library.lastUserChange, metrics.lastModified]
      .map((d) => (d ? new Date(d) : undefined))
      .filter((d): d is Date => !!d && !isNaN(d.getTime()));
    if (dates.length === 0) {
      return false;
    }
    const lastChange = new Date(Math.max(...dates.map((d) => d.getTime())));
    const dormantMonths = ageInMonths(lastChange, scanStart);
    if (dormantMonths < quickAfterMonths) {
      return false;
    }
    library.files = metrics.fileCount;
    library.bytes = metrics.fileStreamSize;
    library.histogram.counts[dormantMonths] += metrics.fileCount;
    library.histogram.bytes[dormantMonths] += metrics.fileStreamSize;
    library.measuredAsWhole = { lastChange: lastChange.toISOString(), dormantMonths };
    return true;
  }

  /**
   * Reads every item in the library, keeping only each file's size and last
   * modified date. Large libraries are read by several readers in parallel,
   * one ID range each. Where each range has got to is kept in
   * library.readState, which checkpoints save: a scan that pauses or is
   * interrupted carries on from there instead of starting the library again.
   * A batch that keeps failing is skipped and recorded as a gap, so a retry
   * reads only the gaps.
   */
  private async readLibrary(
    library: ILibraryResult,
    scanStart: Date,
    largest: ILargeFile[],
    progress: IScanProgress,
    onProgress: (p: IScanProgress) => void
  ): Promise<void> {
    // The highest ID is only needed to split big libraries, or to skip past a bad batch.
    let maxId: Promise<number | undefined> | undefined;
    const lastId = (): Promise<number | undefined> => {
      if (!maxId) {
        maxId = this.getMaxId(library);
      }
      return maxId;
    };
    if (!library.readState) {
      const top = library.itemCount > PARALLEL_ITEM_THRESHOLD ? await lastId() : undefined;
      library.fileTypes = [];
      library.readState = { ranges: this.planRanges(library, top), seen: 0, gaps: [] };
    } else {
      progress.itemsRead += library.readState.seen;
    }
    this.typesOf(library);
    const state = library.readState;
    const queue = state.ranges.filter((r) => !r.done);
    const errors: string[] = [];
    // Shared by all readers of this library: once one range learns a form SharePoint accepts, the others use it too.
    const paging = { level: this.pagingFloor };
    let anyTransient = false;
    let nextRange = 0;

    const reader = async (): Promise<void> => {
      while (nextRange < queue.length) {
        const range = queue[nextRange++];
        const outcome = await this.readRange(library, range, lastId, paging, scanStart, largest, progress, onProgress);
        anyTransient = anyTransient || outcome.transient;
        outcome.errors.forEach((e) => {
          if (errors.indexOf(e) < 0) {
            errors.push(e);
          }
        });
      }
    };
    const readers: Promise<void>[] = [];
    for (let i = 0; i < Math.min(this.profile.rangeReaders, queue.length); i++) {
      readers.push(reader());
    }
    await Promise.all(readers);

    if (paging.level > this.pagingFloor) {
      this.fallbackLibraries++;
      this.highestLevelUsed = Math.max(this.highestLevelUsed, paging.level);
      console.info(`[Storage Pulse] SharePoint rejected the fast item query for "${library.title}" (406); read it with compatibility level ${paging.level}.`);
      if (this.fallbackLibraries >= LEVEL_LEARN_AFTER) {
        this.pagingFloor = Math.max(this.pagingFloor, this.highestLevelUsed);
      }
    }
    this.finishRead(library, errors, anyTransient);
  }

  /** Records the outcome of reading a library: errors and gaps, hidden items, and drops the read state once nothing is left to read. */
  private finishRead(library: ILibraryResult, errors: string[], transient: boolean): void {
    const state = library.readState as ILibraryReadState;
    state.ranges = state.ranges.filter((r) => !r.done);
    (library.fileTypes || []).sort((a, b) => b.bytes.reduce((x, y) => x + y, 0) - a.bytes.reduce((x, y) => x + y, 0));
    if (state.gaps.length > 0 || errors.length > 0) {
      library.error =
        (state.gaps.length > 0 ? `${state.gaps.length} batch(es) of items could not be read. ` : '') + errors.join(' | ');
      library.partial = library.files > 0;
      if (transient) {
        this.transient.add(library);
      }
    }
    const seen = state.seen;
    if (state.gaps.length === 0 && state.ranges.length === 0) {
      delete library.readState;
    }
    // ItemCount counts every item, including ones the user cannot see. A
    // shortfall beyond normal churn during the scan is reported, not hidden.
    const missing = library.itemCount - seen;
    if (!library.error && missing > Math.max(10, library.itemCount * 0.001)) {
      library.unreadItems = missing;
    }
  }

  /**
   * Pages through one ID range in ID order, using the last ID of each page as
   * the cursor for the next (no reliance on next links). The range's cursor
   * moves with every page, so a checkpoint taken at any moment records
   * exactly what has been counted. A page that fails is retried with fewer
   * items; if even the smallest batch fails, that batch of IDs is recorded as
   * a gap and skipped, so one bad item cannot stop the library.
   */
  private async readRange(
    library: ILibraryResult,
    range: IReadRange,
    lastId: () => Promise<number | undefined>,
    paging: { level: number },
    scanStart: Date,
    largest: ILargeFile[],
    progress: IScanProgress,
    onProgress: (p: IScanProgress) => void
  ): Promise<{ errors: string[]; transient: boolean }> {
    const histogram: IAgeHistogram = library.histogram;
    const state = library.readState as ILibraryReadState;
    const types = this.typesOf(library);
    const itemsUrl = `${library.webUrl}/_api/web/lists(guid'${library.id}')/items`;
    const errors: string[] = [];
    let pageSize = MAX_PAGE_SIZE;
    let skipped = 0;
    let successes = 0;
    let transient = false;

    for (;;) {
      this.throwIfCancelled();
      const filter = `Id gt ${range.cursor}${range.to !== undefined ? ` and Id le ${range.to}` : ''}`;
      const level = paging.level;
      const url =
        `${itemsUrl}?$select=Id,FSObjType,Modified,FileRef,File/Length&$expand=File` +
        `&$filter=${encodeURIComponent(filter)}${level === 0 ? '&$orderby=Id' : ''}&$top=${pageSize}`;
      let items: IFileItem[];
      try {
        items = (await this.getJson<IItemsPage>(url, 0, level < MAX_PAGING_LEVEL)).value || [];
      } catch (err) {
        if (err instanceof ScanCancelledError || err instanceof ScanPausedError) {
          throw err;
        }
        // 406 rejects the request's format, so a smaller page would not help: try the next, more
        // conservative form of the query from the same place. Another reader may already have.
        if (err instanceof HttpError && err.status === 406 && level < MAX_PAGING_LEVEL) {
          paging.level = Math.max(paging.level, level + 1);
          continue;
        }
        // Server errors and timeouts may pass with a smaller page; a 4xx will not.
        const retryable = !(err instanceof HttpError) || (err.status >= 500 && err.status !== 503);
        successes = 0;
        if (retryable && pageSize > MIN_PAGE_SIZE) {
          pageSize = Math.max(MIN_PAGE_SIZE, Math.floor(pageSize / 2));
          continue;
        }
        const reason = describeFailure(err);
        if (errors.indexOf(reason) < 0) {
          errors.push(reason);
        }
        // Server errors, timeouts and network drops are worth one more automatic try later.
        transient = transient || retryable;
        // Skip this batch of IDs and carry on, unless it keeps happening or there is nothing left.
        skipped++;
        const end = range.to !== undefined ? range.to : await lastId();
        if (!retryable || skipped >= MAX_SKIPPED_BATCHES || end === undefined || range.cursor + MIN_PAGE_SIZE >= end) {
          // The rest of the range is left unread, as one gap.
          state.gaps.push({ from: range.cursor, to: range.to });
          range.done = true;
          break;
        }
        state.gaps.push({ from: range.cursor, to: range.cursor + MIN_PAGE_SIZE });
        range.cursor += MIN_PAGE_SIZE;
        continue;
      }

      state.seen += items.length;
      progress.itemsRead += items.length;
      const fullPage = items.length >= pageSize;
      // One slow page should not slow the rest of the library: after a few
      // successes in a row, try bigger pages again.
      if (++successes >= 3 && pageSize < MAX_PAGE_SIZE) {
        pageSize = Math.min(MAX_PAGE_SIZE, pageSize * 2);
        successes = 0;
      }
      for (const item of items) {
        const id = Number(item.Id !== undefined ? item.Id : item.ID) || 0;
        if (id > range.cursor) {
          range.cursor = id;
        }
        const type = item.FSObjType !== undefined ? Number(item.FSObjType) : item.FileSystemObjectType;
        // Folders have FSObjType 1; if the type is missing, a folder is the item without a File.
        if (type === 1 || ((type === undefined || isNaN(type)) && !item.File)) {
          continue;
        }
        const modified = item.Modified ? new Date(item.Modified) : undefined;
        const bytes = item.File ? toNumber(item.File.Length) : 0;
        const age = modified && !isNaN(modified.getTime()) ? ageInMonths(modified, scanStart) : 0;

        histogram.counts[age]++;
        histogram.bytes[age] += bytes;
        library.files++;
        library.bytes += bytes;
        progress.filesRead++;
        progress.bytesRead += bytes;

        const name = item.FileRef ? item.FileRef.substring(item.FileRef.lastIndexOf('/') + 1) : '';
        let ext = extensionOf(name);
        let typeStat = types.get(ext);
        if (!typeStat) {
          if (types.size >= MAX_FILE_TYPES_PER_LIBRARY) {
            ext = '(other)';
            typeStat = types.get(ext);
          }
          if (!typeStat) {
            typeStat = emptyFileTypeStat(ext);
            types.set(ext, typeStat);
            (library.fileTypes as IFileTypeStat[]).push(typeStat);
          }
        }
        const band = bandIndex(age);
        typeStat.counts[band]++;
        typeStat.bytes[band] += bytes;

        if (age >= MIN_THRESHOLD_MONTHS && bytes > 0 && item.FileRef) {
          largest.push({
            name,
            serverRelativeUrl: item.FileRef,
            bytes,
            modified: item.Modified || '',
            ageMonths: age,
            libraryTitle: library.title,
            webTitle: library.webTitle
          });
        }
      }
      if (largest.length > LARGEST_FILES_KEPT * 2) {
        largest.sort((a, b) => b.bytes - a.bytes);
        largest.length = LARGEST_FILES_KEPT;
      }
      onProgress({ ...progress });

      if (!fullPage) {
        range.done = true;
        break;
      }
      // A library with a million files takes hours: save progress inside it, not only between libraries.
      this.checkpoint(false);
    }
    return { errors, transient };
  }

  /** Reads a set of libraries, `workers` at a time (the speed profile's library workers by default). */
  private async readLibraries(
    libraries: ILibraryResult[],
    options: IScanOptions,
    scanStart: Date,
    largest: ILargeFile[],
    progress: IScanProgress,
    onProgress: (p: IScanProgress) => void,
    workers: number = this.profile.libraryWorkers
  ): Promise<void> {
    let next = 0;
    const worker = async (): Promise<void> => {
      while (next < libraries.length) {
        const library = libraries[next++];
        this.throwIfCancelled();
        progress.currentItem = library.url;
        onProgress({ ...progress });
        library.metrics = (await this.getStorageMetrics(library.webUrl, library.id)) || library.metrics;
        const allFolders = options.folderDetail === 'all';
        if (!library.folders && (allFolders ? library.itemCount > 0 : library.itemCount >= FOLDER_WALK_MIN_ITEMS)) {
          await this.addFolders(library, allFolders ? 'standard' : 'biggest');
        }
        if (!library.readState && this.measureAsWhole(library, library.metrics, scanStart, options.quickAfterMonths)) {
          progress.itemsRead += library.itemCount;
          progress.filesRead += library.files;
          progress.bytesRead += library.bytes;
        } else {
          try {
            await this.readLibrary(library, scanStart, largest, progress, onProgress);
          } catch (err) {
            if (err instanceof ScanCancelledError || err instanceof ScanPausedError) {
              throw err;
            }
            library.error = describeFailure(err);
            library.partial = library.files > 0;
            const transient = !(err instanceof HttpError) || (err.status >= 500 && err.status !== 503);
            if (transient) {
              this.transient.add(library);
            }
            // Keep what was read: the unread ranges become gaps, so a retry carries on from there.
            const state = library.readState;
            if (state) {
              state.ranges.filter((r) => !r.done).forEach((r) => state.gaps.push({ from: r.cursor, to: r.to }));
              state.ranges = [];
            }
          }
        }
        if (!library.error) {
          // Read file by file now: the search estimate is out of date.
          delete library.estimate;
        }
        // Done (successfully or with a recorded error): a checkpoint taken from here on counts it as read.
        delete library.pending;
        delete library.unscanned;
        delete library.lastUserChange;
        library.scannedAt = new Date().toISOString();
        progress.librariesDone++;
        onProgress({ ...progress });
        this.checkpoint(false);
      }
    };
    const pool: Promise<void>[] = [];
    for (let i = 0; i < Math.min(workers, libraries.length); i++) {
      pool.push(worker());
    }
    await Promise.all(pool);
  }

  /**
   * One automatic second try, one library at a time and after a short
   * cool-down, for libraries that failed for a reason that often passes on its
   * own (server error, timeout, network drop), so the owner is not asked to
   * retry things the scan can retry itself. Throttling never gets here: it
   * pauses the whole scan instead of failing anything.
   */
  private async autoRetryTransient(
    libraries: ILibraryResult[],
    options: IScanOptions,
    scanStart: Date,
    largest: ILargeFile[],
    progress: IScanProgress,
    onProgress: (p: IScanProgress) => void
  ): Promise<void> {
    const failed = libraries.filter((l) => l.error && this.transient.has(l));
    if (failed.length === 0) {
      return;
    }
    await this.delay(options.autoRetryDelayMs !== undefined ? options.autoRetryDelayMs : DEFAULT_AUTO_RETRY_MS);
    const roots: string[] = [];
    for (const lib of failed) {
      this.transient.delete(lib);
      if (lib.readState && lib.readState.gaps.length > 0) {
        // Only the batches that failed are read again; everything else stays as read.
        this.reopenGaps(lib);
        continue;
      }
      delete lib.readState;
      roots.push(pathPrefix(lib.url));
      lib.files = 0;
      lib.bytes = 0;
      lib.histogram = emptyHistogram();
      lib.fileTypes = undefined;
      delete lib.error;
      delete lib.partial;
      delete lib.unreadItems;
      delete lib.measuredAsWhole;
    }
    // Drop what the failed attempt contributed to the largest-files list; the retry adds it again.
    for (let i = largest.length - 1; i >= 0; i--) {
      if (roots.some((root) => largest[i].serverRelativeUrl.indexOf(root) === 0)) {
        largest.splice(i, 1);
      }
    }
    await this.readLibraries(failed, { ...options, quickAfterMonths: undefined }, scanStart, largest, progress, onProgress, 1);
  }

  private newProgress(currentItem: string): IScanProgress {
    return {
      phase: 'starting',
      currentItem,
      websFound: 0,
      librariesFound: 0,
      librariesDone: 0,
      itemsExpected: 0,
      itemsRead: 0,
      filesRead: 0,
      bytesRead: 0
    };
  }

  private finishLargest(largest: ILargeFile[]): ILargeFile[] {
    largest.sort((a, b) => b.bytes - a.bytes);
    largest.length = Math.min(largest.length, LARGEST_FILES_KEPT);
    return largest;
  }

  /**
   * A detached copy of the scan so far, for saving. Libraries not finished
   * yet (including the ones being read right now) are written as unread, so
   * a resume reads them again from the start instead of double counting.
   */
  private snapshot(): IScanResult {
    const run = this.run as IRun;
    const pendingRoots: string[] = [];
    const libraries = run.libraries.map((lib) => {
      // A library part-way through keeps what has been read: its read state says where to carry on.
      if (!lib.pending || lib.readState) {
        return lib;
      }
      pendingRoots.push(pathPrefix(lib.url));
      return {
        ...lib,
        files: 0,
        bytes: 0,
        histogram: emptyHistogram(),
        fileTypes: undefined,
        error: undefined,
        partial: undefined,
        unreadItems: undefined,
        measuredAsWhole: undefined,
        readState: undefined
      } as ILibraryResult;
    });
    const largest = run.largest
      .filter((f) => !pendingRoots.some((root) => f.serverRelativeUrl.indexOf(root) === 0))
      .sort((a, b) => b.bytes - a.bytes)
      .slice(0, LARGEST_FILES_KEPT);
    const result: IScanResult = {
      scope: run.scope,
      rootUrl: run.rootUrl,
      rootTitle: run.rootTitle,
      siteStorageBytes: run.siteStorageBytes,
      webs: run.webs,
      libraries,
      largestOldFiles: largest,
      scanStartedAt: run.scanStart.toISOString(),
      scanCompletedAt: new Date().toISOString(),
      scannedBy: this.context.pageContext.user.displayName,
      options: {
        includeHidden: run.options.includeHidden,
        excludeSystemLibraries: run.options.excludeSystemLibraries,
        excludedLibraries: run.options.excludedLibraries
      },
      quickAfterMonths: run.options.quickAfterMonths,
      scanKind: run.scanKind,
      paging: this.pagingSummary(run.previousPaging),
      // Libraries left on the map (not selected for this run) are neither done nor pending.
      partial: {
        librariesDone: libraries.filter((l) => !l.pending && !l.unscanned).length,
        librariesTotal: libraries.filter((l) => l.pending || !l.unscanned).length
      }
    };
    return JSON.parse(JSON.stringify(result)) as IScanResult;
  }

  /** Hands a snapshot to onCheckpoint, at most once per checkpointEveryMs (or now, when forced). */
  private checkpoint(force: boolean): void {
    const run = this.run;
    if (!run || !this.onCheckpoint || this.checkpointing) {
      return;
    }
    const every = run.options.checkpointEveryMs !== undefined ? run.options.checkpointEveryMs : DEFAULT_CHECKPOINT_MS;
    if (!force && Date.now() - this.lastCheckpointAt < every) {
      return;
    }
    this.lastCheckpointAt = Date.now();
    this.checkpointing = true;
    const save = this.onCheckpoint;
    Promise.resolve()
      .then(() => save(this.snapshot()))
      .catch(() => undefined)
      .then(() => {
        this.checkpointing = false;
      })
      .catch(() => undefined);
  }

  /**
   * When SharePoint has throttled for longer than the scan's patience, the
   * progress so far is attached to the error (and handed to onCheckpoint, and
   * awaited) so the caller can save it and offer to resume. Other errors pass through.
   */
  private async withSnapshot(err: unknown): Promise<unknown> {
    if (err instanceof ScanPausedError && this.run) {
      const snapshot = this.snapshot();
      err.snapshot = snapshot;
      if (this.onCheckpoint) {
        try {
          await this.onCheckpoint(snapshot);
        } catch {
          // The caller still has the snapshot in memory.
        }
      }
    }
    return err;
  }

  public async scan(
    options: IScanOptions,
    onProgress: (p: IScanProgress) => void,
    onCheckpoint?: (snapshot: IScanResult) => Promise<void> | void
  ): Promise<IScanResult> {
    this.begin(options, onCheckpoint);
    const emit = this.makeEmitter(onProgress);
    const scope = options.scope;
    const scanStart = new Date();
    const rootUrl = this.rootFor(scope);

    const progress = this.newProgress(rootUrl);
    this.governor.onChange = () => emit(progress);
    emit(progress);

    const storagePromise = this.getSiteStorage();
    storagePromise.catch(() => undefined);
    const rootTitle = await this.getWebTitle(rootUrl);

    progress.phase = 'discovering';
    const webs: IWebResult[] = [];
    const libraries: ILibraryResult[] = [];
    await this.discoverWebs(rootUrl, rootTitle, webs, libraries, options, progress, emit);

    const largest: ILargeFile[] = [];
    const run: IRun = { scope, rootUrl, rootTitle, webs, libraries, largest, scanStart, options, scanKind: 'deep' };
    this.run = run;
    storagePromise.then((bytes) => (run.siteStorageBytes = bytes)).catch(() => undefined);

    progress.phase = 'reading-files';
    // Save the list of libraries now, so a scan that gets interrupted can resume without listing everything again.
    this.checkpoint(true);
    try {
      await this.readLibraries(libraries, options, scanStart, largest, progress, emit);
      await this.autoRetryTransient(libraries, options, scanStart, largest, progress, emit);
    } catch (err) {
      throw await this.withSnapshot(err);
    }

    const siteStorageBytes = await storagePromise;
    progress.phase = 'completed';
    emit(progress);
    this.run = undefined;

    return {
      scope,
      rootUrl,
      rootTitle,
      siteStorageBytes,
      webs,
      libraries,
      largestOldFiles: this.finishLargest(largest),
      scanStartedAt: scanStart.toISOString(),
      scanCompletedAt: new Date().toISOString(),
      scannedBy: this.context.pageContext.user.displayName,
      options: {
        includeHidden: options.includeHidden,
        excludeSystemLibraries: options.excludeSystemLibraries,
        excludedLibraries: options.excludedLibraries
      },
      quickAfterMonths: options.quickAfterMonths,
      scanKind: 'deep',
      paging: this.pagingSummary()
    };
  }

  /**
   * Continues a scan that was paused (SharePoint kept throttling) or
   * interrupted (page closed): reads only the libraries the checkpoint marks
   * as pending. Ages stay measured from the original scan's start.
   */
  public async resume(
    previous: IScanResult,
    options: IScanOptions,
    onProgress: (p: IScanProgress) => void,
    onCheckpoint?: (snapshot: IScanResult) => Promise<void> | void
  ): Promise<IScanResult> {
    // Work on a copy: the caller's object belongs to the UI.
    const copy = JSON.parse(JSON.stringify(previous)) as IScanResult;
    const resumeOptions: IScanOptions = {
      ...options,
      scope: copy.scope,
      quickAfterMonths: copy.quickAfterMonths,
      includeHidden: copy.options ? copy.options.includeHidden : options.includeHidden,
      excludeSystemLibraries: copy.options ? copy.options.excludeSystemLibraries : options.excludeSystemLibraries,
      excludedLibraries: copy.options ? copy.options.excludedLibraries : options.excludedLibraries
    };
    this.begin(resumeOptions, onCheckpoint);
    const emit = this.makeEmitter(onProgress);
    const scanStart = new Date(copy.scanStartedAt);
    const toRead = copy.libraries.filter((l) => l.pending);

    const progress = this.newProgress(copy.rootUrl);
    progress.phase = 'reading-files';
    progress.websFound = copy.webs.length;
    progress.librariesFound = toRead.length;
    progress.itemsExpected = toRead.reduce((sum, l) => sum + l.itemCount, 0);
    this.governor.onChange = () => emit(progress);
    emit(progress);

    const storagePromise = copy.siteStorageBytes === undefined ? this.getSiteStorage() : Promise.resolve(copy.siteStorageBytes);
    storagePromise.catch(() => undefined);
    const largest = copy.largestOldFiles.slice();
    const run: IRun = {
      scope: copy.scope,
      rootUrl: copy.rootUrl,
      rootTitle: copy.rootTitle,
      siteStorageBytes: copy.siteStorageBytes,
      webs: copy.webs,
      libraries: copy.libraries,
      largest,
      scanStart,
      options: resumeOptions,
      previousPaging: copy.paging,
      scanKind: copy.scanKind
    };
    this.run = run;
    storagePromise.then((bytes) => (run.siteStorageBytes = bytes)).catch(() => undefined);

    try {
      await this.readLibraries(toRead, resumeOptions, scanStart, largest, progress, emit);
      await this.autoRetryTransient(copy.libraries, resumeOptions, scanStart, largest, progress, emit);
    } catch (err) {
      throw await this.withSnapshot(err);
    }

    const siteStorageBytes = await storagePromise;
    progress.phase = 'completed';
    emit(progress);
    this.run = undefined;
    return {
      ...copy,
      siteStorageBytes,
      largestOldFiles: this.finishLargest(largest),
      scanCompletedAt: new Date().toISOString(),
      scannedBy: this.context.pageContext.user.displayName,
      paging: this.pagingSummary(copy.paging),
      partial: undefined
    };
  }

  /**
   * Lists every site and library the options allow, with SharePoint's own size
   * and file count for each (one request per library), without reading any
   * files. Libraries already read in `previous` keep their results; new ones
   * are added as unscanned, so the map can be refreshed at any time and the
   * result built up over several visits with scanSelected.
   */
  public async mapSite(
    options: IScanOptions,
    previous: IScanResult | undefined,
    onProgress: (p: IScanProgress) => void
  ): Promise<IScanResult> {
    this.begin(options);
    const emit = this.makeEmitter(onProgress);
    const now = new Date();
    const rootUrl = this.rootFor(options.scope);
    const progress = this.newProgress(rootUrl);
    progress.phase = 'discovering';
    this.governor.onChange = () => emit(progress);
    emit(progress);

    const storagePromise = this.getSiteStorage();
    storagePromise.catch(() => undefined);
    const rootTitle = await this.getWebTitle(rootUrl);
    const webs: IWebResult[] = [];
    const found: ILibraryResult[] = [];
    await this.discoverWebs(rootUrl, rootTitle, webs, found, options, progress, emit);

    const keyOf = (l: ILibraryResult): string => `${l.webUrl}|${l.id}`;
    const known = new Map<string, ILibraryResult>();
    (previous ? previous.libraries : []).forEach((l) => known.set(keyOf(l), l));
    const fresh: ILibraryResult[] = [];
    const libraries: ILibraryResult[] = found.map((lib) => {
      const before = known.get(keyOf(lib));
      if (before) {
        // Already on the map: keep what is known, refresh the item count for the size figures.
        before.itemCount = lib.itemCount;
        before.title = lib.title;
        before.webTitle = lib.webTitle;
        return before;
      }
      delete lib.pending;
      lib.unscanned = true;
      fresh.push(lib);
      return lib;
    });
    // A library that was read before but is not listed any more is dropped, unless its site could not be listed this time.
    const failedWebs = new Set(webs.filter((w) => w.error).map((w) => w.url));
    const listed = new Set(libraries.map(keyOf));
    (previous ? previous.libraries : []).forEach((l) => {
      if (!listed.has(keyOf(l)) && failedWebs.has(l.webUrl)) {
        libraries.push(l);
      }
    });

    // SharePoint's size and file count for libraries not read yet, so the map can show them.
    let next = 0;
    let measured = 0;
    const worker = async (): Promise<void> => {
      while (next < fresh.length) {
        const lib = fresh[next++];
        this.throwIfCancelled();
        progress.currentItem = lib.url;
        onProgress({ ...progress });
        lib.metrics = await this.getStorageMetrics(lib.webUrl, lib.id);
        measured++;
        progress.librariesDone = measured;
        emit(progress);
      }
    };
    const pool: Promise<void>[] = [];
    for (let i = 0; i < Math.min(this.profile.libraryWorkers, fresh.length); i++) {
      pool.push(worker());
    }
    await Promise.all(pool);

    const siteStorageBytes = await storagePromise;
    progress.phase = 'completed';
    emit(progress);
    return {
      scope: options.scope,
      rootUrl,
      rootTitle,
      siteStorageBytes: siteStorageBytes !== undefined ? siteStorageBytes : previous ? previous.siteStorageBytes : undefined,
      webs,
      libraries,
      largestOldFiles: previous ? previous.largestOldFiles : [],
      scanStartedAt: previous ? previous.scanStartedAt : now.toISOString(),
      scanCompletedAt: now.toISOString(),
      scannedBy: this.context.pageContext.user.displayName,
      options: {
        includeHidden: options.includeHidden,
        excludeSystemLibraries: options.excludeSystemLibraries,
        excludedLibraries: options.excludedLibraries
      },
      quickAfterMonths: previous ? previous.quickAfterMonths : options.quickAfterMonths,
      paging: previous ? previous.paging : undefined
    };
  }

  /**
   * Reads only the chosen libraries (keys are `webUrl|libraryId`) and merges
   * them into `previous`, a result from mapSite or an earlier scan. Libraries
   * read before are replaced when chosen again; the others stay as they are.
   * Ages stay measured from the first scan's start, so every visit adds
   * libraries that are consistent with the ones already there. Pausing,
   * checkpoints and resume work as for a full scan.
   */
  public scanSelected(
    previous: IScanResult,
    keys: string[],
    options: IScanOptions,
    onProgress: (p: IScanProgress) => void,
    onCheckpoint?: (snapshot: IScanResult) => Promise<void> | void
  ): Promise<IScanResult> {
    const chosen = new Set(keys);
    const copy = JSON.parse(JSON.stringify(previous)) as IScanResult;
    const restart: string[] = [];
    for (const lib of copy.libraries) {
      if (!chosen.has(`${lib.webUrl}|${lib.id}`)) {
        continue;
      }
      restart.push(pathPrefix(lib.url));
      lib.files = 0;
      lib.bytes = 0;
      lib.histogram = emptyHistogram();
      lib.fileTypes = undefined;
      delete lib.error;
      delete lib.partial;
      delete lib.unreadItems;
      delete lib.measuredAsWhole;
      delete lib.scannedAt;
      delete lib.readState;
      delete lib.folders;
      delete lib.foldersNote;
      lib.pending = true;
    }
    copy.largestOldFiles = copy.largestOldFiles.filter((f) => !restart.some((root) => f.serverRelativeUrl.indexOf(root) === 0));
    return this.resume(copy, options, onProgress, onCheckpoint);
  }

  /**
   * Instant figures for the chosen libraries (keys are `webUrl|libraryId`)
   * without reading their files: SharePoint's storage metrics, a breakdown of
   * the biggest folders, and counts by age and type from SharePoint search.
   * About twenty requests per library whatever its size. A library already
   * read file by file keeps its exact figures; the estimate only shows for
   * libraries not read yet.
   */
  public async estimateSelected(
    previous: IScanResult,
    keys: string[],
    options: IScanOptions,
    onProgress: (p: IScanProgress) => void,
    onCheckpoint?: (snapshot: IScanResult) => Promise<void> | void
  ): Promise<IScanResult> {
    this.begin(options);
    const emit = this.makeEmitter(onProgress);
    const chosen = new Set(keys);
    const checkpointEvery = options.checkpointEveryMs !== undefined ? options.checkpointEveryMs : DEFAULT_CHECKPOINT_MS;
    let lastSaved = Date.now();
    let saving = false;
    const copy = JSON.parse(JSON.stringify(previous)) as IScanResult;
    const libraries = copy.libraries.filter((l) => chosen.has(`${l.webUrl}|${l.id}`));
    const progress = this.newProgress(copy.rootUrl);
    progress.phase = 'estimating';
    progress.librariesFound = libraries.length;
    this.governor.onChange = () => emit(progress);
    emit(progress);

    // If search rejects the lean response format (406), it is asked with SharePoint's default one from then on.
    let lean = true;
    const get = async <T>(url: string): Promise<T> => {
      try {
        return await this.getJson<T>(url, 0, lean);
      } catch (err) {
        if (!lean || !(err instanceof HttpError) || err.status !== 406) {
          throw err;
        }
        lean = false;
        return this.getJson<T>(url, 0, false);
      }
    };
    let next = 0;
    const worker = async (): Promise<void> => {
      while (next < libraries.length) {
        const lib = libraries[next++];
        this.throwIfCancelled();
        progress.currentItem = format2(lib.title, 'asking SharePoint search');
        emit(progress);
        lib.metrics = (await this.getStorageMetrics(lib.webUrl, lib.id)) || lib.metrics;
        // The estimate first, so the figures people wait for are not held up by folders.
        lib.estimate = await estimateFromSearch(get, lib, new Date());
        if (lib.estimate.error) {
          console.warn(`[Storage Pulse] No search estimate for "${lib.title}": ${lib.estimate.error}`);
        }
        const biggestOnly = options.folderDetail === 'biggest';
        if (biggestOnly ? lib.itemCount >= FOLDER_WALK_MIN_ITEMS : lib.itemCount > 0) {
          progress.currentItem = format2(lib.title, 'listing the biggest folders');
          emit(progress);
          await this.addFolders(lib, biggestOnly ? 'biggest' : 'standard');
        }
        progress.librariesDone++;
        progress.filesRead += lib.estimate.files;
        progress.bytesRead += lib.estimate.bytes;
        emit(progress);
        // Saved as it goes, so a long estimate that stops does not have to start again.
        if (onCheckpoint && !saving && Date.now() - lastSaved >= checkpointEvery && progress.librariesDone < libraries.length) {
          lastSaved = Date.now();
          saving = true;
          const snapshot = JSON.parse(JSON.stringify(copy)) as IScanResult;
          const total = snapshot.libraries.length;
          snapshot.partial = { librariesDone: snapshot.libraries.filter((l) => !l.unscanned || l.estimate).length, librariesTotal: total };
          snapshot.scanCompletedAt = new Date().toISOString();
          Promise.resolve()
            .then(() => onCheckpoint(snapshot))
            .catch(() => undefined)
            .then(() => (saving = false))
            .catch(() => undefined);
        }
      }
    };
    const pool: Promise<void>[] = [];
    for (let i = 0; i < Math.min(this.profile.libraryWorkers, libraries.length); i++) {
      pool.push(worker());
    }
    await Promise.all(pool);
    progress.phase = 'completed';
    emit(progress);
    return { ...copy, scannedBy: this.context.pageContext.user.displayName };
  }

  /**
   * Lists every folder of the chosen libraries (or, without keys, of every
   * library whose folder list is not complete), within a generous request
   * budget per library. Folders with no subfolders cost no request.
   */
  public async listAllFolders(
    previous: IScanResult,
    options: IScanOptions,
    onProgress: (p: IScanProgress) => void,
    keys?: string[]
  ): Promise<IScanResult> {
    this.begin(options);
    const emit = this.makeEmitter(onProgress);
    const copy = JSON.parse(JSON.stringify(previous)) as IScanResult;
    const chosen = keys ? new Set(keys) : undefined;
    const libraries = copy.libraries.filter((l) =>
      chosen ? chosen.has(libraryKey(l)) : l.foldersPartial || (!l.folders && l.itemCount > 0)
    );
    const progress = this.newProgress(copy.rootUrl);
    progress.phase = 'listing-folders';
    progress.librariesFound = libraries.length;
    this.governor.onChange = () => emit(progress);
    emit(progress);
    let next = 0;
    let foundBefore = 0;
    const worker = async (): Promise<void> => {
      while (next < libraries.length) {
        const lib = libraries[next++];
        this.throwIfCancelled();
        const base = foundBefore;
        await this.addFolders(lib, 'every', (found) => {
          progress.filesRead = base + found;
          progress.currentItem = format2(lib.title, `${found.toLocaleString()} folders so far`);
          emit(progress);
        });
        foundBefore += (lib.folders || []).length;
        progress.filesRead = foundBefore;
        progress.librariesDone++;
        emit(progress);
      }
    };
    // One library at a time: its folders are listed biggest first, and the order is what people watch.
    await worker();
    progress.phase = 'completed';
    emit(progress);
    return copy;
  }

  /**
   * The standard scan: lists every site and library, reads small libraries
   * file by file (one request each, exact), and gives every larger library an
   * instant estimate from SharePoint search, with every folder listed from
   * storage metrics. Minutes for any site, whatever its libraries' size; the
   * deep scan reads every file.
   */
  public async standardScan(
    options: IScanOptions,
    onProgress: (p: IScanProgress) => void,
    onCheckpoint?: (snapshot: IScanResult) => Promise<void> | void
  ): Promise<IScanResult> {
    const standard: IScanOptions = { ...options, quickAfterMonths: undefined, folderDetail: 'all' };
    const map = await this.mapSite(standard, undefined, onProgress);
    map.scanKind = 'standard';
    for (const lib of map.libraries) {
      if (lib.itemCount <= EXACT_READ_MAX_ITEMS) {
        delete lib.unscanned;
        lib.pending = true;
      }
    }
    return this.continueStandard(map, standard, onProgress, onCheckpoint);
  }

  /**
   * The rest of a standard scan: reads the libraries still pending, then
   * estimates the ones not read. Also finishes a standard scan that was
   * paused or interrupted.
   */
  public async continueStandard(
    previous: IScanResult,
    options: IScanOptions,
    onProgress: (p: IScanProgress) => void,
    onCheckpoint?: (snapshot: IScanResult) => Promise<void> | void
  ): Promise<IScanResult> {
    const standard: IScanOptions = { ...options, quickAfterMonths: undefined, folderDetail: 'all' };
    let result: IScanResult = { ...previous, scanKind: 'standard' };
    if (result.libraries.some((l) => l.pending)) {
      result = await this.resume(result, standard, onProgress, onCheckpoint);
    }
    // Libraries estimated before a pause are not asked again.
    const rest = result.libraries.filter((l) => l.unscanned && !l.estimate).map(libraryKey);
    if (rest.length > 0) {
      result = await this.estimateSelected(result, rest, standard, onProgress, onCheckpoint);
    }
    return { ...result, scanKind: 'standard', partial: undefined, scanCompletedAt: new Date().toISOString() };
  }

  /** How many libraries needed a more conservative query form, for the dashboard note. */
  private pagingSummary(previous?: { level: number; libraries: number }): { level: number; libraries: number } | undefined {
    const libraries = this.fallbackLibraries + (previous ? previous.libraries : 0);
    if (libraries === 0) {
      return undefined;
    }
    return { level: Math.max(this.highestLevelUsed, previous ? previous.level : 0), libraries };
  }

  /**
   * Scans again only what failed last time: libraries with an error, and the
   * libraries and subsites of sites whose listing failed. Ages stay measured
   * from the original scan's start, so the merged result is consistent.
   */
  public async retryFailed(previous: IScanResult, options: IScanOptions, onProgress: (p: IScanProgress) => void): Promise<IScanResult> {
    this.begin(options);
    const emit = this.makeEmitter(onProgress);
    const scanStart = new Date(previous.scanStartedAt);
    const quick = { ...options, quickAfterMonths: previous.quickAfterMonths };
    const progress = this.newProgress(previous.rootUrl);
    progress.phase = 'discovering';
    this.governor.onChange = () => emit(progress);
    emit(progress);

    const webs = previous.webs.map((w) => ({ ...w }));
    const knownLibraries = new Set(previous.libraries.map((l) => `${l.webUrl}|${l.id}`));
    const knownWebs = new Set(webs.map((w) => w.url));
    const toRead: ILibraryResult[] = [];

    // Failed libraries start again from scratch.
    const failedKeys = new Set(previous.libraries.filter((l) => l.error).map((l) => `${l.webUrl}|${l.id}`));
    const kept = previous.libraries.filter((l) => !failedKeys.has(`${l.webUrl}|${l.id}`));
    const gapRoots: string[] = [];
    for (const lib of previous.libraries.filter((l) => failedKeys.has(`${l.webUrl}|${l.id}`))) {
      if (lib.readState && lib.readState.gaps.length > 0) {
        // Read only the batches that failed; the rest of the library stays as read.
        const copy = JSON.parse(JSON.stringify(lib)) as ILibraryResult;
        this.reopenGaps(copy);
        gapRoots.push(pathPrefix(lib.url));
        toRead.push(copy);
        progress.itemsExpected += lib.itemCount;
        continue;
      }
      toRead.push({
        id: lib.id,
        title: lib.title,
        webTitle: lib.webTitle,
        webUrl: lib.webUrl,
        url: lib.url,
        itemCount: lib.itemCount,
        files: 0,
        bytes: 0,
        histogram: emptyHistogram()
      });
      progress.itemsExpected += lib.itemCount;
    }

    // Sites whose library list or subsites could not be read are listed again.
    for (const web of webs.filter((w) => w.error)) {
      const errors: string[] = [];
      try {
        for (const list of await this.getLibraries(web.url, options)) {
          if (!knownLibraries.has(`${web.url}|${list.Id}`)) {
            toRead.push(this.newLibrary(list, web.url, web.title));
            progress.itemsExpected += list.ItemCount;
          }
        }
      } catch (err) {
        if (err instanceof ScanCancelledError || err instanceof ScanPausedError) {
          throw err;
        }
        errors.push(`Libraries: ${describeFailure(err)}`);
      }
      try {
        for (const sub of await this.getSubwebs(web.url)) {
          const url = this.toAbsoluteUrl(sub.ServerRelativeUrl);
          if (!knownWebs.has(url)) {
            const added: IWebResult[] = [];
            await this.discoverWebs(url, sub.Title, added, toRead, options, progress, emit);
            added.forEach((w) => {
              knownWebs.add(w.url);
              webs.push(w);
            });
          }
        }
      } catch (err) {
        if (err instanceof ScanCancelledError || err instanceof ScanPausedError) {
          throw err;
        }
        errors.push(`Subsites: ${describeFailure(err)}`);
      }
      web.error = errors.length ? errors.join(' | ') : undefined;
    }
    progress.librariesFound = toRead.length;

    progress.phase = 'reading-files';
    const retriedRoots = toRead.map((l) => pathPrefix(l.url)).filter((root) => gapRoots.indexOf(root) < 0);
    const largest = previous.largestOldFiles.filter((f) => !retriedRoots.some((root) => f.serverRelativeUrl.indexOf(root) === 0));
    await this.readLibraries(toRead, quick, scanStart, largest, progress, emit);
    await this.autoRetryTransient(toRead, quick, scanStart, largest, progress, emit);

    progress.phase = 'completed';
    emit(progress);
    return {
      ...previous,
      webs,
      libraries: kept.concat(toRead),
      largestOldFiles: this.finishLargest(largest),
      scannedBy: this.context.pageContext.user.displayName,
      paging: this.pagingSummary(previous.paging)
    };
  }
}

/** "Library: what is happening", for the progress panel. */
function format2(title: string, doing: string): string {
  return `${title}: ${doing}`;
}

/** A library's server-relative path with a trailing slash, to match the files inside it. */
function pathPrefix(libraryUrl: string): string {
  return decodeURIComponent(new URL(libraryUrl).pathname) + '/';
}
