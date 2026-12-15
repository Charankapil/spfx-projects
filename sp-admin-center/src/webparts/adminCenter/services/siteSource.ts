import { SPClient, trimSlash } from '../core/SPClient';
import { isOneDriveSite } from './SearchApi';
import { TenantStore } from './TenantStore';

export interface ISourceSite {
  url: string;
  title: string;
  /** External sharing setting (SHARING_LEVELS index) when the CSV has that column. */
  sharing?: number;
  /** Site template when the CSV has that column (e.g. GROUP#0). */
  template?: string;
}

export interface ICsvSites {
  /** Active site collections (no OneDrive, no deleted). */
  sites: ISourceSite[];
  /** Site collections the import marked as archived (Microsoft 365 Archive). */
  archived: ISourceSite[];
  /** When the CSV's data was taken. */
  at: Date;
  file?: string;
  /** false when the import had no archive column: archived sites cannot be told apart. */
  archiveKnown: boolean;
  /** true when the import had an external sharing column. */
  sharingKnown: boolean;
}

/**
 * The site collections of the latest CSV imported in the Tenant dashboard: one or two
 * requests (the index and the snapshot file), instead of walking the search index.
 */
export async function csvSites(tenant: TenantStore, homeWebUrl: string): Promise<ICsvSites | undefined> {
  const origin = (/^(https:\/\/[^/]+)/i.exec(homeWebUrl) || [''])[1];
  const index = await tenant.loadIndex();
  const snap = await tenant.loadLatestSnapshot();
  if (!snap || !snap.u.length) {
    return undefined;
  }
  const titles = snap.titles || {};
  const sites: ISourceSite[] = [];
  const archived: ISourceSite[] = [];
  const seen: { [u: string]: boolean } = {};
  snap.u.forEach((path, i) => {
    const state = snap.s && snap.s[i] ? snap.s[i] : 0;
    const url = trimSlash(path.charAt(0) === '/' ? (path === '/' ? origin : origin + path) : path);
    const tpl = snap.tp && snap.tpl ? snap.tpl[snap.tp[i]] : undefined;
    if (state === 2 || !/^https:\/\//i.test(url) || isOneDriveSite(url, tpl) || seen[url.toLowerCase()]) {
      return;
    }
    seen[url.toLowerCase()] = true;
    const title = titles[path.toLowerCase()] || url.substring(url.lastIndexOf('/') + 1) || url;
    const site: ISourceSite = { url, title };
    if (snap.sh) {
      site.sharing = snap.sh[i] || 0;
    }
    if (tpl) {
      site.template = tpl;
    }
    (state === 1 ? archived : sites).push(site);
  });
  return {
    sites,
    archived,
    at: new Date(snap.t * 1000),
    file: index.lastFile ? index.lastFile.name : undefined,
    archiveKnown: !!(index.mapping && index.mapping.archived) || archived.length > 0,
    sharingKnown: !!snap.sh
  };
}

/** true when the site collection's top site has at least one subsite (one small request). */
export async function hasSubsites(client: SPClient, siteUrl: string): Promise<boolean> {
  const j = (await client.get(`${trimSlash(siteUrl)}/_api/web/webs?$select=Id&$top=1`, { cacheTtlMs: 0 })) as { value?: unknown[]; d?: { results?: unknown[] } };
  const rows = (j && (j.value || (j.d && j.d.results))) || [];
  return rows.length > 0;
}
