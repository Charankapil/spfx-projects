import { CancelledError, HttpError, nextLinkOf, rowsOf, SPClient, trimSlash } from '../core/SPClient';
import { ISearchResult, SearchApi, toDate } from './SearchApi';
import { SHARING_LEVELS } from './StorageImport';

/**
 * External sharing: what people outside the organisation can open, and how.
 *
 * - Shared files: one search query per 500 results (ViewableByExternalUsers), no file walking.
 * - Per-file detail: the item's own permission entries, read when asked (2–4 requests).
 * - Guests per site: one request per site (+1 when the site has guests).
 */

export { SHARING_LEVELS };

const SP_GROUP = 8;

export function isExternalLogin(login: string | undefined): boolean {
  const l = decodeURIComponent(String(login || '')).toLowerCase();
  return l.indexOf('#ext#') >= 0 || l.indexOf('urn:spo:guest') >= 0;
}

// ---- shared files (search) -------------------------------------------------------

export interface ISharedFile {
  title: string;
  url: string;
  siteUrl: string;
  webUrl: string;
  siteTitle: string;
  folder: boolean;
  extension: string;
  modified?: Date;
  modifiedBy: string;
  listId?: string;
  itemId?: number;
}

const FILE_SELECT = ['Title', 'Path', 'SPSiteUrl', 'SPWebUrl', 'SiteTitle', 'FileExtension', 'IsContainer', 'LastModifiedTime', 'ModifiedBy', 'ListId', 'ListItemID', 'DocId', 'FileLeafRef'];

/**
 * Every file and folder that search says people outside the organisation can open (a guest has
 * access or an "Anyone" link exists). Search is security trimmed: only content you can open is
 * listed. Pages of 500 in DocId order (no 50,000-row ceiling).
 */
export async function findSharedFiles(search: SearchApi, homeWebUrl: string, opts: { siteUrl?: string; max?: number; shouldStop?: () => boolean; onProgress?: (n: number) => void } = {}): Promise<{ files: ISharedFile[]; truncated: boolean }> {
  const max = opts.max || 100000;
  const scope = 'ViewableByExternalUsers:true (IsDocument:true OR IsContainer:true)' + (opts.siteUrl ? ` Path:"${trimSlash(opts.siteUrl).replace(/"/g, '')}/*"` : '');
  const files: ISharedFile[] = [];
  const seen: { [u: string]: boolean } = {};
  let lastDocId = 0;
  for (let guard = 0; guard < 1000; guard++) {
    if (opts.shouldStop && opts.shouldStop()) {
      throw new CancelledError();
    }
    const res: ISearchResult = await search.run(homeWebUrl, { query: `${scope} IndexDocId>${lastDocId}`, select: FILE_SELECT, rowLimit: 500, sort: '[DocId]:ascending' });
    let maxDoc = lastDocId;
    res.rows.forEach((r) => {
      const doc = Number(r.DocId);
      if (isFinite(doc) && doc > maxDoc) {
        maxDoc = doc;
      }
      const url = trimSlash(r.Path || '');
      if (!url || seen[url.toLowerCase()]) {
        return;
      }
      seen[url.toLowerCase()] = true;
      const name = r.FileLeafRef || url.substring(url.lastIndexOf('/') + 1);
      files.push({
        title: r.Title && r.Title !== name.replace(/\.[^.]+$/, '') ? `${name} (${r.Title})` : name || r.Title || url,
        url,
        siteUrl: trimSlash(r.SPSiteUrl || ''),
        webUrl: trimSlash(r.SPWebUrl || r.SPSiteUrl || ''),
        siteTitle: r.SiteTitle || '',
        folder: String(r.IsContainer).toLowerCase() === 'true',
        extension: (r.FileExtension || '').toLowerCase(),
        modified: toDate(r.LastModifiedTime),
        modifiedBy: r.ModifiedBy || '',
        listId: realId(r.ListId),
        itemId: Number(r.ListItemID) || undefined
      });
    });
    if (opts.onProgress) {
      opts.onProgress(files.length);
    }
    if (res.rows.length < 500 || maxDoc === lastDocId) {
      return { files, truncated: false };
    }
    if (files.length >= max) {
      return { files, truncated: true };
    }
    lastDocId = maxDoc;
  }
  return { files, truncated: true };
}

function realId(v: string | undefined): string | undefined {
  const m = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/i.exec(v || '');
  return m && !/^0{8}-/.test(m[0]) ? m[0] : undefined;
}

// ---- who can open one file ---------------------------------------------------------

export type HowShared = 'Anyone link' | 'Specific people link' | 'People in your organization link' | 'Direct permission' | 'SharePoint group';

export interface ISharingPerson {
  name: string;
  login: string;
  external: boolean;
}

export interface ISharingEntry {
  how: HowShared;
  /** Permission level (View, Edit, Full Control…). */
  access: string;
  /** Group name for SharePoint groups. */
  group?: string;
  people: ISharingPerson[];
  /** Opens to people outside the organisation (an Anyone link or any external person). */
  external: boolean;
}

export interface IFileSharing {
  /** false: the file has no permissions of its own (they come from the folder, library or site). */
  unique: boolean;
  entries: ISharingEntry[];
  notes: string[];
}

interface IRawAssignment {
  PrincipalId?: number;
  Member?: { Id?: number; Title?: string; LoginName?: string; PrincipalType?: number };
  RoleDefinitionBindings?: Array<{ Name?: string; RoleTypeKind?: number }> | { results?: Array<{ Name?: string; RoleTypeKind?: number }> };
}

const RA = 'roleassignments?$expand=Member,RoleDefinitionBindings&$select=PrincipalId,Member/Id,Member/Title,Member/LoginName,Member/PrincipalType,RoleDefinitionBindings/Name,RoleDefinitionBindings/RoleTypeKind&$top=5000';

function roleNames(a: IRawAssignment): string {
  const b = a.RoleDefinitionBindings;
  const list = Array.isArray(b) ? b : (b && b.results) || [];
  return list
    .filter((r) => Number(r.RoleTypeKind) !== 1 && !/^limited access/i.test(String(r.Name || '')))
    .map((r) => String(r.Name || ''))
    .join(', ');
}

/** "SharingLinks.<item>.<Kind>.<link>" → how and (for Anyone/organisation links) view or edit. */
export function sharingLinkKind(groupTitle: string): { how: HowShared; access?: string } | undefined {
  const m = /^SharingLinks\.[^.]+\.([A-Za-z]+)\./.exec(groupTitle || '');
  if (!m) {
    return undefined;
  }
  const k = m[1].toLowerCase();
  if (k.indexOf('anonymous') === 0) {
    return { how: 'Anyone link', access: /edit/.test(k) ? 'Edit' : 'View' };
  }
  if (k.indexOf('organization') === 0) {
    return { how: 'People in your organization link', access: /edit/.test(k) ? 'Edit' : 'View' };
  }
  return { how: 'Specific people link' };
}

/** Who can open one file or folder, from its own permission entries. */
export async function fileSharing(client: SPClient, webUrl: string, listId: string, itemId: number): Promise<IFileSharing> {
  const base = `${trimSlash(webUrl)}/_api/web/lists(guid'${listId}')/items(${itemId})`;
  const get = (u: string): Promise<unknown> => client.get(u, { cacheTtlMs: 0 });
  const item = (await get(`${base}?$select=Id,HasUniqueRoleAssignments`)) as { HasUniqueRoleAssignments?: boolean; d?: { HasUniqueRoleAssignments?: boolean } };
  const unique = !!(item.HasUniqueRoleAssignments || (item.d && item.d.HasUniqueRoleAssignments));
  const out: IFileSharing = { unique, entries: [], notes: [] };
  if (!unique) {
    out.notes.push('This item has no permissions of its own: people outside the organisation reach it through its folder, library or site (see Permission matrix).');
    return out;
  }
  const ras = rowsOf<IRawAssignment>(await get(`${base}/${RA}`));
  for (const a of ras) {
    const m = a.Member || {};
    const access = roleNames(a);
    if (!access) {
      continue;
    }
    if (Number(m.PrincipalType) === SP_GROUP) {
      const link = sharingLinkKind(String(m.Title || ''));
      let people: ISharingPerson[] = [];
      if (!link || link.how !== 'Anyone link') {
        try {
          people = rowsOf<{ Title?: string; LoginName?: string; Email?: string }>(await get(`${trimSlash(webUrl)}/_api/web/sitegroups/getbyid(${m.Id !== undefined ? m.Id : a.PrincipalId})/users?$select=Title,LoginName,Email&$top=5000`)).map((u) => ({
            name: String(u.Title || u.Email || u.LoginName || ''),
            login: String(u.LoginName || ''),
            external: isExternalLogin(u.LoginName)
          }));
        } catch (e) {
          if (!(e instanceof HttpError)) {
            throw e;
          }
          out.notes.push(`Members of "${m.Title}" could not be read (${e.status}).`);
        }
      }
      const how: HowShared = link ? link.how : 'SharePoint group';
      out.entries.push({ how, access: link && link.access ? link.access : access, group: link ? undefined : String(m.Title || ''), people, external: how === 'Anyone link' || people.some((p) => p.external) });
    } else {
      const login = String(m.LoginName || '');
      const p: ISharingPerson = { name: String(m.Title || login), login, external: isExternalLogin(login) };
      out.entries.push({ how: 'Direct permission', access, people: [p], external: p.external });
    }
  }
  // Most open first.
  const order: HowShared[] = ['Anyone link', 'Specific people link', 'Direct permission', 'People in your organization link', 'SharePoint group'];
  out.entries.sort((x, y) => Number(y.external) - Number(x.external) || order.indexOf(x.how) - order.indexOf(y.how));
  return out;
}

/** One line per entry, for the CSV and the detail panel. */
export function describeEntry(e: ISharingEntry): string {
  const who = e.how === 'Anyone link' ? 'anyone with the link' : e.people.map((p) => (p.external ? `${p.name} (external)` : p.name)).join('; ') || 'nobody yet';
  return `${e.how}${e.group ? ` "${e.group}"` : ''} · ${e.access} · ${who}`;
}

// ---- guests per site ---------------------------------------------------------------

export interface IGuestRow {
  siteUrl: string;
  siteTitle: string;
  /** SHARING_LEVELS index (0 unknown). */
  sharing: number;
  name: string;
  email: string;
  login: string;
  how: string;
}

interface IRawSiteUser {
  Id?: number;
  Title?: string;
  LoginName?: string;
  Email?: string;
  IsSiteAdmin?: boolean;
  Groups?: Array<{ Id?: number; Title?: string }> | { results?: Array<{ Id?: number; Title?: string }> };
}

/** The external people added to one site collection, with how they got access. One or two requests. */
export async function siteGuests(client: SPClient, site: { url: string; title: string; sharing?: number }): Promise<IGuestRow[]> {
  const siteUrl = trimSlash(site.url);
  const users: IRawSiteUser[] = [];
  let next: string | undefined = `${siteUrl}/_api/web/siteusers?$select=Id,Title,LoginName,Email,IsSiteAdmin,Groups/Id,Groups/Title&$expand=Groups&$top=5000`;
  for (let guard = 0; next && guard < 20; guard++) {
    const page = await client.get(next, { cacheTtlMs: 0 });
    rowsOf<IRawSiteUser>(page).forEach((u) => users.push(u));
    next = nextLinkOf(page);
  }
  const guests = users.filter((u) => isExternalLogin(u.LoginName));
  if (!guests.length) {
    return [];
  }
  // Direct permissions on the site itself (one request).
  const direct: { [id: number]: string } = {};
  try {
    rowsOf<IRawAssignment>(await client.get(`${siteUrl}/_api/web/${RA}`, { cacheTtlMs: 0 })).forEach((a) => {
      const id = Number(a.Member && a.Member.Id !== undefined ? a.Member.Id : a.PrincipalId);
      const r = roleNames(a);
      if (r) {
        direct[id] = r;
      }
    });
  } catch (e) {
    if (!(e instanceof HttpError)) {
      throw e;
    }
  }
  return guests.map((u) => {
    const gs = Array.isArray(u.Groups) ? u.Groups : (u.Groups && u.Groups.results) || [];
    const links = gs.filter((g) => sharingLinkKind(String(g.Title || '')));
    const named = gs.filter((g) => !sharingLinkKind(String(g.Title || ''))).map((g) => String(g.Title || ''));
    const how: string[] = [];
    if (u.IsSiteAdmin) {
      how.push('Site collection admin');
    }
    if (direct[Number(u.Id)]) {
      how.push(`Direct on the site: ${direct[Number(u.Id)]}`);
    }
    named.forEach((g) => how.push(`SharePoint group: ${g}`));
    if (links.length) {
      how.push(`Sharing links on ${links.length} item${links.length === 1 ? '' : 's'}`);
    }
    if (!how.length) {
      how.push('Files or folders shared directly (or access already removed)');
    }
    return {
      siteUrl,
      siteTitle: site.title,
      sharing: site.sharing || 0,
      name: String(u.Title || u.Email || ''),
      email: String(u.Email || ''),
      login: String(u.LoginName || ''),
      how: how.join('; ')
    };
  });
}

export const GUEST_HEADERS = ['Site URL', 'Site title', 'Site sharing setting', 'Guest', 'E-mail', 'Login', 'How they have access'];

export function guestCsvRows(rows: IGuestRow[]): string[][] {
  return rows.map((r) => [r.siteUrl, r.siteTitle, r.sharing ? SHARING_LEVELS[r.sharing] : '', r.name, r.email, r.login, r.how]);
}

export const FILE_HEADERS = ['Name', 'Type', 'URL', 'Site URL', 'Site title', 'Modified', 'Modified by', 'Who can open it (when loaded)'];
