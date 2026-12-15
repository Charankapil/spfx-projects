import { CancelledError, entityOf, SPClient, trimSlash } from '../core/SPClient';
import { AdminApi } from './AdminApi';
import { GraphApi, IDirectoryObject } from './GraphApi';
import { readRecord, storeRecord } from './jobStore';
import { realGuid } from './SearchApi';
import { emailsText } from './siteGroupsExport';

/**
 * Owners of site collections, for reports that list sites (external sharing).
 * Per site: its Microsoft 365 group id, its SharePoint Owners group and its site collection
 * admins (2–3 requests); owners of group-connected sites then come from the group itself
 * (Microsoft Graph, 20 groups per request). Kept in the browser for a week.
 */

export interface ISiteOwners {
  owners: IDirectoryObject[];
  admins: IDirectoryObject[];
  /** Where the owners come from. */
  from: 'Microsoft 365 group' | 'SharePoint Owners group' | '';
  error?: string;
  at: number;
}

export type OwnersCache = { [siteUrlLower: string]: ISiteOwners };

const CACHE_KEY = 'spAdminCenter.siteOwners.v1';
export const OWNERS_MAX_AGE_MS = 7 * 86400000;

export const ownersKey = (url: string): string => trimSlash(url).toLowerCase();

export async function loadOwnersCache(): Promise<OwnersCache> {
  const c = await readRecord<OwnersCache>(CACHE_KEY);
  return c && typeof c === 'object' ? c : {};
}

export function saveOwnersCache(c: OwnersCache): Promise<boolean> {
  return storeRecord(CACHE_KEY, c);
}

/** Sites without owners in the cache (or older than a week). */
export function sitesToRead(urls: string[], cache: OwnersCache, now = Date.now()): string[] {
  const seen: { [k: string]: boolean } = {};
  return urls.filter((u) => {
    const k = ownersKey(u);
    if (!k || seen[k]) {
      return false;
    }
    seen[k] = true;
    const c = cache[k];
    return !c || now - c.at > OWNERS_MAX_AGE_MS;
  });
}

/** Reads the owners of `urls` into `cache` (changed in place); saves every 10 sites. */
export async function readSiteOwners(
  client: SPClient,
  api: AdminApi,
  graph: GraphApi | undefined,
  urls: string[],
  cache: OwnersCache,
  opts: { shouldStop?: () => boolean; onProgress?: (done: number, total: number) => void } = {}
): Promise<void> {
  const groupOf: { [k: string]: string } = {};
  for (let i = 0; i < urls.length; i++) {
    if (opts.shouldStop && opts.shouldStop()) {
      throw new CancelledError();
    }
    const url = trimSlash(urls[i]);
    const k = ownersKey(url);
    try {
      const site = entityOf<{ GroupId?: string }>(await client.get(`${url}/_api/site?$select=GroupId`, { cacheTtlMs: 0 }));
      const gid = realGuid(site.GroupId);
      if (gid) {
        groupOf[k] = gid.toLowerCase();
      }
    } catch (e) {
      if (e instanceof CancelledError) {
        throw e;
      }
      /* siteAccess below says why */
    }
    const a = await api.siteAccess(url, true);
    cache[k] = {
      owners: a.error ? [] : a.owners,
      admins: a.admins || [],
      from: a.error ? '' : 'SharePoint Owners group',
      error: a.error || a.adminsError,
      at: Date.now()
    };
    if (opts.onProgress) {
      opts.onProgress(i + 1, urls.length);
    }
    if (i % 10 === 9) {
      await saveOwnersCache(cache);
    }
  }
  // Owners of group-connected sites from the group itself.
  const ids = Object.keys(groupOf).map((k) => groupOf[k]);
  if (graph && ids.length) {
    try {
      const owners = await graph.ownersMany(ids, undefined, opts.shouldStop);
      Object.keys(groupOf).forEach((k) => {
        const o = owners[groupOf[k]];
        if (o && cache[k]) {
          cache[k].owners = o;
          cache[k].from = 'Microsoft 365 group';
          if (cache[k].error && /No access to this site/.test(cache[k].error || '')) {
            cache[k].error = 'Site admins: no access';
          }
        }
      });
    } catch (e) {
      Object.keys(groupOf).forEach((k) => {
        if (cache[k] && !cache[k].error) {
          cache[k].error = 'Microsoft 365 group owners could not be read; SharePoint Owners group shown';
        }
      });
    }
  }
  await saveOwnersCache(cache);
}

/** The owners of one site as cells: where from, count, owners' e-mail addresses, admins' addresses, note. */
export function ownerCells(o: ISiteOwners | undefined): string[] {
  if (!o) {
    return ['', '', '', '', 'Owners not read'];
  }
  return [o.from, o.from ? String(o.owners.length) : '', emailsText(o.owners), emailsText(o.admins), o.error || (o.from && !o.owners.length ? 'No owners' : '')];
}

export const OWNER_HEADERS = ['Owners from', 'Owners (count)', 'Site owners', 'Site collection admins', 'Owners note'];
