import { CancelledError, trimSlash } from '../core/SPClient';
import { ISiteRow } from '../models';
import { AdminApi } from './AdminApi';
import { GraphApi } from './GraphApi';
import { dropPrefix, readPrefix, storeMany } from './jobStore';
import { fromGroupMembership, ISiteAccess } from './siteGroupsExport';

/**
 * Owners and members of the site collections in the imported site list (Tenant dashboard CSV),
 * without searching the tenant. One SharePoint request per site (two with site admins) reads
 * its Owners / Members / Visitors groups; a group-connected site shows itself there by its
 * Microsoft 365 group's owners claim, and those groups are then read from Microsoft Graph,
 * 10 per request. Every site's result is kept in this browser (IndexedDB), so the next export
 * only reads sites that are new or older than you choose.
 */

export interface IMembersEntry {
  url: string;
  title: string;
  access: ISiteAccess;
  /** Microsoft 365 group behind the site, found in its Owners group. */
  groupId?: string;
  /** Read with site collection admins. */
  admins: boolean;
  /** When SharePoint was read (ms). */
  at: number;
  /** When the Microsoft 365 group was read (ms); unset = SharePoint groups only. */
  graphAt?: number;
}

const PREFIX = 'spAdminCenter.siteMembers.v1|';
export const membersKey = (url: string): string => PREFIX + trimSlash(url).toLowerCase();

export type MembersCache = { [urlLower: string]: IMembersEntry };

export async function loadMembersCache(): Promise<MembersCache> {
  const all = await readPrefix<IMembersEntry>(PREFIX);
  const out: MembersCache = {};
  all.forEach((e) => {
    if (e && e.url && e.access) {
      out[trimSlash(e.url).toLowerCase()] = e;
    }
  });
  return out;
}

export function saveMembers(entries: IMembersEntry[]): Promise<boolean> {
  return storeMany(entries.map((e) => [membersKey(e.url), e] as [string, unknown]));
}

export function clearMembersCache(): Promise<void> {
  return dropPrefix(PREFIX);
}

const GUID_O = /^([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})_o$/;

/** The Microsoft 365 group of a group-connected site: its owners claim sits in the site's Owners group. */
export function groupIdOf(a: ISiteAccess): string | undefined {
  for (const p of a.owners.concat(a.admins || [])) {
    const m = GUID_O.exec(p.groupClaim || '');
    if (m) {
      return m[1];
    }
  }
  return undefined;
}

/** Sites to read: not saved yet, saved before `olderThan` (ms epoch), failed, or saved without admins when admins are wanted. */
export function membersToRead(sites: Array<{ url: string }>, cache: MembersCache, olderThan: number, admins: boolean): number[] {
  const out: number[] = [];
  sites.forEach((s, i) => {
    const e = cache[trimSlash(s.url).toLowerCase()];
    if (!e || e.at < olderThan || !!e.access.error || (admins && !e.admins)) {
      out.push(i);
    }
  });
  return out;
}

/** One site's SharePoint groups (and admins). Never throws for a site problem; the error is in `access.error`. */
export async function readSiteMembers(api: AdminApi, site: { url: string; title: string }, admins: boolean): Promise<IMembersEntry> {
  const url = trimSlash(site.url);
  const access = await api.siteAccess(url, admins);
  return { url, title: site.title, access, groupId: access.error ? undefined : groupIdOf(access), admins, at: Date.now() };
}

/**
 * Replaces the SharePoint view of group-connected sites with their Microsoft 365 group's owners
 * and members (site admins are kept). Entries are changed in place and saved.
 */
export async function readGroupMembers(
  graph: GraphApi,
  entries: IMembersEntry[],
  shouldStop: () => boolean,
  onProgress?: (done: number, total: number) => void
): Promise<void> {
  const ids = entries.filter((e) => e.groupId).map((e) => e.groupId as string);
  if (!ids.length) {
    return;
  }
  const mem = await graph.membershipMany(ids, onProgress, shouldStop);
  if (shouldStop()) {
    throw new CancelledError();
  }
  const changed: IMembersEntry[] = [];
  entries.forEach((e) => {
    const m = e.groupId ? mem[e.groupId.toLowerCase()] || mem[e.groupId] : undefined;
    if (m) {
      e.access = { ...fromGroupMembership(m), admins: e.access.admins, adminsError: e.access.adminsError };
      e.graphAt = Date.now();
      changed.push(e);
    }
  });
  await saveMembers(changed);
}

/** What the export shows for a saved site. */
export function entryAccess(e: IMembersEntry | undefined, graphOk: boolean): ISiteAccess | undefined {
  if (!e) {
    return undefined;
  }
  if (e.groupId && !e.graphAt) {
    return {
      ...e.access,
      note: graphOk
        ? 'Microsoft 365 group not read yet: its SharePoint groups are shown'
        : 'Microsoft 365 group members need the Group.Read.All Graph permission: the site’s SharePoint groups are shown'
    };
  }
  return e.access;
}

/** The export's site row for a site of the imported list. */
export function csvSiteRow(site: { url: string; title: string; template?: string }, e: IMembersEntry | undefined): ISiteRow {
  const template = site.template || '';
  const groupConnected = !!(e && e.groupId) || /^group#/i.test(template);
  return { url: trimSlash(site.url), title: site.title, template, groupConnected, groupId: e ? e.groupId : undefined, manageable: true };
}
