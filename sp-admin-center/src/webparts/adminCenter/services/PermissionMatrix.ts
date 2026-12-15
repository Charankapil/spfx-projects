import { CancelledError, entityOf, HttpError, nextLinkOf, odataString, rowsOf, SPClient, trimSlash } from '../core/SPClient';
import { permissionLevel, toLogin } from './AdminApi';
import { dropRecords, idbRequest, loadJobRecord, MATRIX_ROWS, openDb, readRecord, saveJobRecord, storeRecord } from './jobStore';

/**
 * Permission matrix: for up to 10 people and groups, the access each one has on every site,
 * subsite, list, library, folder, file and item (or only the ones with their own permissions),
 * and how they get it.
 *
 * Every object with its own permissions costs ONE request (its role assignments), however many
 * people and groups are checked: the matching is done here, against each principal's claims
 * (the person, every group they are in, Everyone...). SharePoint group members are read once
 * per site collection. Objects that inherit take their parent's answer at no cost.
 *
 * When a person's group memberships cannot be read (Graph not approved), that person falls back
 * to SharePoint's own effective-permission check: one extra request per object with its own
 * permissions, and "how" just says "Effective permission".
 */

export type MatrixPrincipalKind = 'user' | 'security' | 'm365';

export interface IMatrixPrincipal {
  kind: MatrixPrincipalKind;
  /** UPN / e-mail (person) or object id (group). */
  key: string;
  label: string;
  /** Groups it belongs to, directly or nested (lower-case id → name). Undefined for a person: use the effective-permission check. */
  groups?: { [id: string]: string };
  /** Microsoft 365 groups a person owns (SharePoint grants some access to "group owners"). */
  owns?: { [id: string]: string };
  /** Guests are not part of "Everyone except external users". */
  external?: boolean;
}

export type MatrixDepth = 'lists' | 'unique' | 'all';

export interface IMatrixOptions {
  subsites: boolean;
  /** Lists as well as libraries. */
  lists: boolean;
  depth: MatrixDepth;
  /** Keep objects where none of the principals has access. */
  noAccessRows: boolean;
}

export type MatrixObject = 'Site' | 'Subsite' | 'Library' | 'List' | 'Folder' | 'File' | 'Item';

export interface IMatrixCell {
  /** Permission levels. */
  l: string;
  /** How. */
  h: string;
}

export interface IMatrixRow {
  /** Site collection URL. */
  site: string;
  /** (Sub)site URL. */
  web: string;
  type: MatrixObject;
  /** Title, or the path inside the site for folders, files and items. */
  name: string;
  url: string;
  /** Has its own permissions (does not inherit). */
  unique: boolean;
  /** One per principal, in order; null = no access. */
  cells: Array<IMatrixCell | null>;
}

export interface IRawMember {
  Id?: number;
  LoginName?: string;
  Title?: string;
  PrincipalType?: number;
}

export interface IRawRoleAssignment {
  PrincipalId?: number;
  Member?: IRawMember;
  RoleDefinitionBindings?: unknown;
}

const RA_QUERY =
  'roleassignments?$expand=Member,RoleDefinitionBindings&$select=PrincipalId,Member/Id,Member/LoginName,Member/Title,Member/PrincipalType,RoleDefinitionBindings/Name,RoleDefinitionBindings/RoleTypeKind&$top=5000';

/** SharePoint group principal type. */
const SP_GROUP = 8;
const MAX_WEBS = 2000;

function uniq(xs: string[]): string[] {
  return xs.filter((x, i) => xs.indexOf(x) === i);
}

/** The Entra group behind a claim, and whether it is the "owners" claim of a Microsoft 365 group. */
export function groupOfClaim(login: string): { id: string; owners: boolean } | undefined {
  const l = (login || '').toLowerCase();
  let m = /^c:0t\.c\|tenant\|([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})$/.exec(l);
  if (m) {
    return { id: m[1], owners: false };
  }
  m = /^c:0o\.c\|federateddirectoryclaimprovider\|([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})(_o)?$/.exec(l);
  if (m) {
    return { id: m[1], owners: !!m[2] };
  }
  return undefined;
}

/** How a login (user, group claim, Everyone...) stands for the principal, or undefined if it does not. */
export function claimMatch(login: string, p: IMatrixPrincipal): string | undefined {
  const l = (login || '').toLowerCase();
  if (!l) {
    return undefined;
  }
  if (p.kind === 'user') {
    if (l === toLogin(p.key).toLowerCase()) {
      return 'Direct';
    }
    if (l === 'c:0(.s|true') {
      return 'Everyone';
    }
    if (l.indexOf('c:0-.f|rolemanager|spo-grid-all-users') === 0) {
      return p.external ? undefined : 'Everyone except external users';
    }
  }
  const g = groupOfClaim(l);
  if (!g) {
    return undefined;
  }
  if (p.kind !== 'user' && g.id === p.key.toLowerCase()) {
    return g.owners ? 'Direct (group owners)' : 'Direct';
  }
  if (g.owners) {
    return p.owns && p.owns[g.id] ? `Owner of ${p.owns[g.id]}` : undefined;
  }
  return p.groups && p.groups[g.id] ? `Via group ${p.groups[g.id]}` : undefined;
}

/** Permission level names on an assignment, Limited Access left out (it only lets people pass through to an item). */
function roleNames(a: IRawRoleAssignment): string[] {
  return rowsOf<{ Name?: string; RoleTypeKind?: number }>(a.RoleDefinitionBindings)
    .filter((r) => r.RoleTypeKind !== 1 && !/^limited access/i.test(String(r.Name || '')))
    .map((r) => String(r.Name));
}

/**
 * The principal's access on one object, from the object's role assignments.
 * `groupMembers(id)`: logins in a SharePoint group (undefined when they could not be read).
 * `admin`: how the principal is a site collection admin, if it is.
 */
export function evaluate(assignments: IRawRoleAssignment[], p: IMatrixPrincipal, groupMembers: (id: number) => string[] | undefined, admin?: string): IMatrixCell | null {
  const levels: string[] = [];
  const how: string[] = [];
  if (admin) {
    levels.push('Full Control');
    how.push(admin === 'Direct' ? 'Site collection admin' : `Site collection admin (${admin})`);
  }
  assignments.forEach((a) => {
    const names = roleNames(a);
    if (!names.length || !a.Member) {
      return;
    }
    const m = a.Member;
    if (Number(m.PrincipalType) === SP_GROUP) {
      const members = groupMembers(Number(m.Id !== undefined ? m.Id : a.PrincipalId)) || [];
      const via = uniq(members.map((x) => claimMatch(x, p)).filter((x): x is string => !!x));
      if (via.length) {
        levels.push(...names);
        const direct = via.indexOf('Direct') >= 0;
        how.push(`SharePoint group ${m.Title || ''}${direct ? '' : ` (${via.join(', ')})`}`.trim());
      }
      return;
    }
    const h = claimMatch(String(m.LoginName || ''), p);
    if (h) {
      levels.push(...names);
      how.push(h);
    }
  });
  if (!levels.length) {
    return null;
  }
  return { l: uniq(levels).join(', '), h: uniq(how).join('; ') };
}

/** The parent path of a server-relative path, lower-case ("" at the top). */
function parentPath(path: string): string {
  const i = path.lastIndexOf('/');
  return i > 0 ? path.substring(0, i) : '';
}

interface IRawWeb {
  Title?: string;
  Url?: string;
  ServerRelativeUrl?: string;
  HasUniqueRoleAssignments?: boolean;
}

interface IRawList {
  Id?: string;
  Title?: string;
  BaseType?: number;
  ItemCount?: number;
  HasUniqueRoleAssignments?: boolean;
  IsSystemList?: boolean;
  RootFolder?: { ServerRelativeUrl?: string };
}

interface IRawItem {
  Id?: number;
  Title?: string;
  FileRef?: string;
  FileLeafRef?: string;
  FSObjType?: number | string;
  HasUniqueRoleAssignments?: boolean;
}

export interface IMatrixProgress {
  /** What is being read now. */
  text: string;
}

/**
 * `fn` over `items`, two at a time (the request client never runs more than two anyway), results
 * in order. The first error stops both and is thrown.
 */
export async function inPairs<T, R>(items: T[], fn: (item: T, index: number) => Promise<R>): Promise<R[]> {
  const out: R[] = new Array(items.length);
  let next = 0;
  let failed = false;
  const worker = async (): Promise<void> => {
    while (!failed && next < items.length) {
      const k = next++;
      try {
        out[k] = await fn(items[k], k);
      } catch (e) {
        failed = true;
        throw e;
      }
    }
  };
  await Promise.all(items.length > 1 ? [worker(), worker()] : [worker()]);
  return out;
}

export class PermissionMatrixScanner {
  constructor(private client: SPClient) {}

  /** Everything the principals can reach in one site collection. Throws CancelledError when stopped. */
  public async scanSite(
    site: { url: string; title: string },
    ps: IMatrixPrincipal[],
    o: IMatrixOptions,
    shouldStop: () => boolean,
    onProgress?: (text: string) => void
  ): Promise<{ rows: IMatrixRow[]; notes: string[] }> {
    const siteUrl = trimSlash(site.url);
    const origin = (/^(https:\/\/[^/]+)/i.exec(siteUrl) || [''])[1];
    const rows: IMatrixRow[] = [];
    const notes: string[] = [];
    const say = (t: string): void => {
      if (onProgress) {
        onProgress(t);
      }
    };
    const get = async (url: string): Promise<unknown> => {
      if (shouldStop()) {
        throw new CancelledError();
      }
      return this.client.get(url, { cacheTtlMs: 0 });
    };
    const keep = (cells: Array<IMatrixCell | null>): boolean => o.noAccessRows || cells.some((c) => !!c);

    // Site collection admins (Full Control everywhere) and SharePoint group members, once per site collection.
    const admins = rowsOf<IRawMember>(await get(`${siteUrl}/_api/web/siteusers?$filter=IsSiteAdmin eq true&$select=LoginName,Title`)).map((a) => String(a.LoginName || ''));
    const adminHow = ps.map((p) => (p.kind === 'user' && !p.groups ? undefined : admins.map((a) => claimMatch(a, p)).filter((x) => !!x)[0]));
    // SharePoint group members, read once per site collection (subsites share its groups).
    const members: { [id: number]: string[] | undefined } = {};
    const reading: { [id: number]: Promise<void> } = {};
    const loadGroup = (id: number, title: string): Promise<void> => {
      if (!reading[id]) {
        reading[id] = (async () => {
          try {
            members[id] = rowsOf<IRawMember>(await get(`${siteUrl}/_api/web/sitegroups/getbyid(${id})/users?$select=LoginName&$top=5000`)).map((u) => String(u.LoginName || ''));
          } catch (e) {
            if (e instanceof CancelledError || !(e instanceof HttpError)) {
              delete reading[id];
              throw e;
            }
            members[id] = undefined;
            notes.push(`Members of SharePoint group "${title}" could not be read (${e.status}); access through it is not shown.`);
          }
        })();
      }
      return reading[id];
    };
    const loadGroups = async (ras: IRawRoleAssignment[]): Promise<void> => {
      const groups = ras
        .filter((a) => a.Member && Number(a.Member.PrincipalType) === SP_GROUP)
        .map((a) => {
          const m = a.Member as IRawMember;
          return { id: Number(m.Id !== undefined ? m.Id : a.PrincipalId), title: String(m.Title || '') };
        });
      await inPairs(groups, (g) => loadGroup(g.id, g.title));
    };

    /** Cells for one object with its own permissions. `apiPath` is relative to <web>/_api/ (e.g. "web", "web/lists(guid'…')"). */
    const ownCells = async (webUrl: string, apiPath: string): Promise<Array<IMatrixCell | null>> => {
      const ras = rowsOf<IRawRoleAssignment>(await get(`${webUrl}/_api/${apiPath}/${RA_QUERY}`));
      await loadGroups(ras);
      return inPairs(ps, async (p, i) =>
        p.kind === 'user' && !p.groups ? this.effective(get, webUrl, apiPath, p) : evaluate(ras, p, (id) => members[id], adminHow[i])
      );
    };

    // Webs: the root, then (optionally) every subsite, breadth first.
    const root = entityOf<IRawWeb>(await get(`${siteUrl}/_api/web?$select=Title,Url,ServerRelativeUrl,HasUniqueRoleAssignments`));
    const queue: Array<{ web: IRawWeb; parentCells?: Array<IMatrixCell | null> }> = [{ web: root }];
    let webCount = 0;
    while (queue.length) {
      const { web, parentCells } = queue.shift() as { web: IRawWeb; parentCells?: Array<IMatrixCell | null> };
      webCount++;
      const webUrl = trimSlash(String(web.Url || siteUrl));
      const isRoot = !parentCells;
      say(`${webUrl}: permissions`);
      let webCells: Array<IMatrixCell | null>;
      try {
        webCells = isRoot || web.HasUniqueRoleAssignments ? await ownCells(webUrl, 'web') : (parentCells as Array<IMatrixCell | null>);
      } catch (e) {
        if (isRoot || e instanceof CancelledError || !(e instanceof HttpError)) {
          throw e;
        }
        notes.push(`Subsite ${webUrl} could not be read (${e.status}).`);
        continue;
      }
      if (keep(webCells)) {
        rows.push({ site: siteUrl, web: webUrl, type: isRoot ? 'Site' : 'Subsite', name: String(web.Title || webUrl), url: webUrl, unique: isRoot || !!web.HasUniqueRoleAssignments, cells: webCells });
      }
      try {
        await this.scanLists(get, webUrl, origin, String(web.ServerRelativeUrl || ''), siteUrl, webCells, ownCells, o, keep, rows, say);
      } catch (e) {
        if (isRoot || e instanceof CancelledError || !(e instanceof HttpError)) {
          throw e;
        }
        notes.push(`Lists of subsite ${webUrl} could not be read (${e.status}).`);
      }
      if (o.subsites) {
        let subs: IRawWeb[] = [];
        try {
          subs = rowsOf<IRawWeb>(await get(`${webUrl}/_api/web/webs?$select=Title,Url,ServerRelativeUrl,HasUniqueRoleAssignments&$top=5000`));
        } catch (e) {
          if (e instanceof CancelledError || !(e instanceof HttpError)) {
            throw e;
          }
          notes.push(`Subsites of ${webUrl} could not be listed (${e.status}).`);
        }
        for (const s of subs) {
          if (webCount + queue.length >= MAX_WEBS) {
            notes.push(`Stopped at ${MAX_WEBS} subsites.`);
            break;
          }
          queue.push({ web: s, parentCells: webCells });
        }
      }
    }
    return { rows, notes: uniq(notes) };
  }

  private async scanLists(
    get: (url: string) => Promise<unknown>,
    webUrl: string,
    origin: string,
    webPath: string,
    siteUrl: string,
    webCells: Array<IMatrixCell | null>,
    ownCells: (webUrl: string, apiPath: string) => Promise<Array<IMatrixCell | null>>,
    o: IMatrixOptions,
    keep: (cells: Array<IMatrixCell | null>) => boolean,
    rows: IMatrixRow[],
    say: (t: string) => void
  ): Promise<void> {
    const lists = rowsOf<IRawList>(
      await get(`${webUrl}/_api/web/lists?$select=Id,Title,BaseType,ItemCount,HasUniqueRoleAssignments,IsSystemList,RootFolder/ServerRelativeUrl&$expand=RootFolder&$filter=Hidden eq false&$top=5000`)
    ).filter((l) => !l.IsSystemList && (l.BaseType === 1 || (o.lists && l.BaseType === 0)));
    const prefix = trimSlash(webPath).toLowerCase();
    const relative = (p: string): string => (p.toLowerCase().indexOf(prefix + '/') === 0 ? p.substring(prefix.length + 1) : p);
    for (const l of lists) {
      const isLib = l.BaseType === 1;
      const listPath = `web/lists(guid'${l.Id}')`;
      const rootPath = String((l.RootFolder && l.RootFolder.ServerRelativeUrl) || '');
      say(`${webUrl}: ${l.Title}`);
      const listCells = l.HasUniqueRoleAssignments ? await ownCells(webUrl, listPath) : webCells;
      if (keep(listCells)) {
        rows.push({ site: siteUrl, web: webUrl, type: isLib ? 'Library' : 'List', name: String(l.Title), url: rootPath ? origin + rootPath : webUrl, unique: !!l.HasUniqueRoleAssignments, cells: listCells });
      }
      if (o.depth === 'lists' || !Number(l.ItemCount)) {
        continue;
      }
      // Every item's id, path and "own permissions" flag: 5,000 per request (paged by id, fine on large lists).
      const items: IRawItem[] = [];
      // Only what is needed to place each item (Title only for list items, which have no file name).
      let next: string | undefined = `${webUrl}/_api/${listPath}/items?$select=Id,${isLib ? '' : 'Title,'}FileRef,FSObjType,HasUniqueRoleAssignments&$top=5000`;
      while (next) {
        const page = await get(next);
        rowsOf<IRawItem>(page).forEach((it) => items.push(it));
        next = nextLinkOf(page);
        if (next && items.length >= 5000) {
          say(`${webUrl}: ${l.Title} (${items.length.toLocaleString()} items read)`);
        }
      }
      // Objects with their own permissions first (a folder can come after its files in id order).
      const own: { [path: string]: Array<IMatrixCell | null> } = {};
      const uniqueItems = items.filter((it) => it.HasUniqueRoleAssignments);
      let done = 0;
      await inPairs(uniqueItems, async (it) => {
        own[String(it.FileRef || '').toLowerCase()] = await ownCells(webUrl, `${listPath}/items(${it.Id})`);
        done++;
        if (uniqueItems.length > 20 && done % 20 === 0) {
          say(`${webUrl}: ${l.Title} (own permissions ${done.toLocaleString()} of ${uniqueItems.length.toLocaleString()})`);
        }
      });
      const rootLower = rootPath.toLowerCase();
      const inherited = (fileRef: string): Array<IMatrixCell | null> => {
        let p = parentPath(fileRef.toLowerCase());
        while (p && p.length > rootLower.length) {
          if (own[p]) {
            return own[p];
          }
          p = parentPath(p);
        }
        return listCells;
      };
      for (const it of items) {
        const ref = String(it.FileRef || '');
        const isUnique = !!it.HasUniqueRoleAssignments;
        if (!isUnique && o.depth !== 'all') {
          continue;
        }
        const cells = isUnique ? own[ref.toLowerCase()] : inherited(ref);
        if (!keep(cells)) {
          continue;
        }
        const folder = Number(it.FSObjType) === 1;
        const type: MatrixObject = folder ? 'Folder' : isLib ? 'File' : 'Item';
        const name = type === 'Item' ? `${l.Title}/${it.Title || `Item ${it.Id}`}` : relative(ref);
        const url = type === 'Item' ? `${origin}${rootPath}/DispForm.aspx?ID=${it.Id}` : origin + ref;
        rows.push({ site: siteUrl, web: webUrl, type, name, url, unique: isUnique, cells });
      }
    }
  }

  /** SharePoint's own answer for one person on one object (counts every group and claim). */
  private async effective(get: (url: string) => Promise<unknown>, webUrl: string, apiPath: string, p: IMatrixPrincipal): Promise<IMatrixCell | null> {
    const at = `@v='${encodeURIComponent(odataString(toLogin(p.key)))}'`;
    const j = (await get(`${webUrl}/_api/${apiPath}/getusereffectivepermissions(@v)?${at}`)) as { [k: string]: unknown };
    const d = (j && j.d ? j.d : j) as { [k: string]: unknown };
    const bp = ((d && (d.GetUserEffectivePermissions || d.value)) || d) as { Low?: unknown; High?: unknown };
    const level = bp ? permissionLevel(Number(bp.Low) || 0, Number(bp.High) || 0) : 'No access';
    return level === 'No access' ? null : { l: level, h: 'Effective permission' };
  }
}

/** Human text for a failed site. */
export function matrixError(e: unknown): string {
  if (e instanceof HttpError) {
    if (e.status === 401 || e.status === 403) {
      return 'You cannot open this site (not a site collection administrator there)';
    }
    if (e.status === 404) {
      return 'Site not found';
    }
    return `${e.status}: ${e.message.substring(0, 120)}`;
  }
  return ((e as Error).message || String(e)).substring(0, 120);
}

// ---- export -------------------------------------------------------------------------------

const BASE_HEADERS = ['Site collection', 'Site', 'Type', 'Name', 'URL', 'Own permissions'];

function base(r: IMatrixRow): unknown[] {
  return [r.site, r.web, r.type, r.name, r.url, r.unique ? 'Yes' : 'Inherits'];
}

/** One row per object, two columns (access, how) per person or group. */
export function matrixCsv(ps: IMatrixPrincipal[], rows: IMatrixRow[]): { headers: string[]; rows: unknown[][] } {
  const headers = BASE_HEADERS.slice();
  ps.forEach((p) => headers.push(p.label, `${p.label} - how`));
  return {
    headers,
    rows: rows.map((r) => {
      const out = base(r);
      ps.forEach((_, i) => {
        const c = r.cells[i];
        out.push(c ? c.l : '', c ? c.h : '');
      });
      return out;
    })
  };
}

/** One row per object and person or group with access. */
export function detailedCsv(ps: IMatrixPrincipal[], rows: IMatrixRow[]): { headers: string[]; rows: unknown[][] } {
  const out: unknown[][] = [];
  rows.forEach((r) =>
    ps.forEach((p, i) => {
      const c = r.cells[i];
      if (c) {
        out.push(base(r).concat([p.label, c.l, c.h]));
      }
    })
  );
  return { headers: BASE_HEADERS.concat(['Who', 'Access', 'How']), rows: out };
}

// ---- resumable job ------------------------------------------------------------------------
// The job (small) lives in localStorage; the results (can be large: every file) in IndexedDB,
// one record per site collection, written as soon as that site is finished.

export type MatrixSpeed = 'gentle' | 'normal';

export interface IMatrixJob {
  v: 1;
  id: string;
  principals: IMatrixPrincipal[];
  options: IMatrixOptions;
  speed: MatrixSpeed;
  next: number;
  pending: number[];
  failed: Array<{ i: number; error: string }>;
  /** Set aside site collections that have subsites instead of scanning them. */
  skipSubsites?: boolean;
  /** Indexes of the sites set aside because they have subsites (for a later run). */
  setAside?: number[];
  /** Set-aside sites queued to be scanned now, with their subsites. */
  withSubsites?: number[];
  /** Where the site list came from. */
  from?: string;
  /** Carry on by itself when the page is opened again (it was interrupted, not stopped by you). */
  autoResume?: boolean;
  started: number;
  saved: number;
  finished: boolean;
  total: number;
}

const JOB_KEY = 'spAdminCenter.matrix.job.v1';
const SITES_KEY = 'spAdminCenter.matrix.sites.v1';
const STORE = MATRIX_ROWS;

export function loadMatrixJob(): Promise<{ job: IMatrixJob; sites: Array<{ url: string; title: string }> } | undefined> {
  return loadJobRecord<IMatrixJob>(JOB_KEY, SITES_KEY);
}

export function saveMatrixJob(job: IMatrixJob, sites?: Array<{ url: string; title: string }>): Promise<boolean> {
  return saveJobRecord(JOB_KEY, SITES_KEY, job, sites);
}

export function remainingMatrix(job: IMatrixJob): number[] {
  const out = job.pending.slice();
  for (let i = job.next; i < job.total; i++) {
    out.push(i);
  }
  return out;
}

function tx<T>(mode: IDBTransactionMode, fn: (s: IDBObjectStore) => IDBRequest<T> | undefined): Promise<T | undefined> {
  return idbRequest(STORE, mode, fn);
}

export interface ISiteResult {
  rows: IMatrixRow[];
  notes: string[];
}

/** Saves one site's results (replacing an earlier attempt at the same site). false if the browser refused. */
export async function saveSiteRows(jobId: string, i: number, result: ISiteResult): Promise<boolean> {
  try {
    await tx('readwrite', (s) => s.put(result, `${jobId}:${i}`));
    return true;
  } catch {
    return false;
  }
}

/** All saved results of a job, by site index. */
export async function loadSiteRows(jobId: string): Promise<{ [i: number]: ISiteResult }> {
  const out: { [i: number]: ISiteResult } = {};
  try {
    const db = await openDb();
    try {
      await new Promise<void>((resolve, reject) => {
        const t = db.transaction(STORE, 'readonly');
        const req = t.objectStore(STORE).openCursor(IDBKeyRange.bound(`${jobId}:`, `${jobId}:￿`));
        req.onsuccess = () => {
          const c = req.result;
          if (c) {
            out[Number(String(c.key).split(':')[1])] = c.value as ISiteResult;
            c.continue();
          }
        };
        t.oncomplete = () => resolve();
        t.onerror = () => reject(t.error);
      });
    } finally {
      db.close();
    }
  } catch {
    /* nothing saved */
  }
  return out;
}

export async function clearMatrixJob(): Promise<void> {
  await dropRecords([JOB_KEY, SITES_KEY]);
  try {
    await tx('readwrite', (st) => st.clear());
  } catch {
    /* nothing saved */
  }
}

// ---- timing, for the estimate before a run ------------------------------------------------

/** Average time per site actually measured on this tenant, per depth (and with or without subsites). */
export type MatrixTiming = { [depthKey: string]: { sites: number; ms: number } };

const TIMING_KEY = 'spAdminCenter.matrix.timing.v1';
/** Older measurements fade out: the average follows the last ~200 sites. */
const TIMING_WINDOW = 200;
/** Pause between sites at Gentle speed (seconds). */
export const MATRIX_GENTLE_PAUSE_S = 0.5;

export const timingKey = (depth: MatrixDepth, subsites: boolean): string => depth + (subsites ? '+subsites' : '');

export async function loadMatrixTiming(): Promise<MatrixTiming> {
  const t = await readRecord<MatrixTiming>(TIMING_KEY).catch(() => undefined);
  return t && typeof t === 'object' ? t : {};
}

/** Adds one site's scan time (ms, without pauses) to `t` (changed in place). */
export function addTiming(t: MatrixTiming, depth: MatrixDepth, subsites: boolean, ms: number): MatrixTiming {
  const k = timingKey(depth, subsites);
  const cur = t[k] || { sites: 0, ms: 0 };
  const n = Math.min(cur.sites, TIMING_WINDOW - 1);
  t[k] = { sites: n + 1, ms: (cur.ms * n + ms) / (n + 1) };
  return t;
}

export function saveMatrixTiming(t: MatrixTiming): Promise<boolean> {
  return storeRecord(TIMING_KEY, t);
}

/** Estimated seconds for `sites` sites, or undefined when this depth was never measured here. */
export function matrixEstimate(t: MatrixTiming, depth: MatrixDepth, subsites: boolean, sites: number, speed: MatrixSpeed): number | undefined {
  const m = t[timingKey(depth, subsites)];
  if (!m || m.sites < 3) {
    return undefined;
  }
  const per = m.ms / 1000;
  return speed === 'gentle' ? sites * (per + MATRIX_GENTLE_PAUSE_S) : (sites * per) / 1.6;
}
