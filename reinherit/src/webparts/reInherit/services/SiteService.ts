import { ISiteSuggestion, ITargetSite } from '../models/ITargetSite';
import { HttpError, SpRest } from './SpRest';

/** SPBasePermissions.ManagePermissions, in the low 32 bits. */
const MANAGE_PERMISSIONS_LOW = 0x02000000;
const SEARCH_ROWS = 25;
const RECENT_KEY = 'reinherit:recent-sites';
const MAX_RECENT = 8;

interface IBasePermissions {
  High?: string | number;
  Low?: string | number;
}

type ODataCollection<T> = T[] | { results?: T[] } | undefined;

function toArray<T>(collection: ODataCollection<T>): T[] {
  if (!collection) {
    return [];
  }
  return Array.isArray(collection) ? collection : collection.results || [];
}

interface ISearchCell {
  Key: string;
  Value: string;
}

interface ISearchResponse {
  PrimaryQueryResult?: { RelevantResults?: { Table?: { Rows?: ODataCollection<{ Cells: ODataCollection<ISearchCell> }> } } };
  d?: { query?: ISearchResponse };
}

function trimSlash(url: string): string {
  return url.replace(/\/+$/, '');
}

/**
 * Finds and opens site collections other than the one hosting the page.
 *
 * Every call still goes through SPHttpClient as the signed-in user, so this
 * reaches exactly the sites that person can open and nothing more. SPHttpClient
 * fetches the form digest for whichever site a POST goes to, which is what
 * lets one page restore inheritance on any site in the tenant. Sites on
 * another host name (OneDrive's -my.sharepoint.com) are a different origin
 * the browser won't call, so they are not offered.
 */
export class SiteService {
  constructor(private rest: SpRest, private hostSiteUrl: string) {}

  public get origin(): string {
    return new URL(this.hostSiteUrl).origin;
  }

  /**
   * Turns whatever was pasted - a site, subsite, library or document link -
   * into its site collection, and checks what the current user may do there.
   */
  public async resolve(input: string): Promise<ITargetSite> {
    const raw = input.trim();
    let parsed: URL;
    try {
      parsed = new URL(raw.indexOf('/') === 0 ? `${this.origin}${raw}` : raw);
    } catch {
      throw new Error('Enter a full site address, for example https://contoso.sharepoint.com/sites/finance.');
    }
    if (parsed.origin.toLowerCase() !== this.origin.toLowerCase()) {
      throw new Error(
        `Only sites on ${this.origin} can be opened from here. OneDrive and other host names are separate origins the browser won't call.`
      );
    }
    // Cut a pasted library, list or page link back to the web it belongs to.
    let path = decodeURIComponent(parsed.pathname);
    const cut = path.search(/\/(forms|lists|_layouts|sitepages|shared documents)(\/|$)/i);
    if (cut >= 0) {
      path = path.substring(0, cut);
    }
    const candidate = trimSlash(`${parsed.origin}${path}`);

    let site: { Url: string; ServerRelativeUrl: string };
    try {
      site = await this.rest.getJson<{ Url: string; ServerRelativeUrl: string }>(
        `${candidate}/_api/site?$select=Url,ServerRelativeUrl`
      );
    } catch (err) {
      if (err instanceof HttpError && (err.status === 401 || err.status === 403)) {
        throw new Error(`You don't have access to ${candidate}.`);
      }
      if (err instanceof HttpError && err.status === 404) {
        throw new Error(`No SharePoint site was found at ${candidate}.`);
      }
      throw err;
    }
    return this.describe(trimSlash(site.Url), site.ServerRelativeUrl);
  }

  private async describe(url: string, serverRelativeUrl: string): Promise<ITargetSite> {
    const [web, user] = await Promise.all([
      this.rest.getJson<{ Title: string; EffectiveBasePermissions?: IBasePermissions }>(
        `${url}/_api/web?$select=Title,EffectiveBasePermissions`
      ),
      this.rest
        .getJson<{ IsSiteAdmin?: boolean }>(`${url}/_api/web/currentuser?$select=IsSiteAdmin`)
        .catch(() => ({ IsSiteAdmin: false }))
    ]);
    const low = Number((web.EffectiveBasePermissions && web.EffectiveBasePermissions.Low) || 0);
    // Bitwise on a 32-bit value: >>> 0 keeps the high bit from making it negative.
    const canManagePerms = ((low >>> 0) & MANAGE_PERMISSIONS_LOW) !== 0;
    const isSiteAdmin = !!user.IsSiteAdmin;
    const target: ITargetSite = {
      url,
      serverRelativeUrl,
      title: web.Title || url,
      canManage: canManagePerms || isSiteAdmin,
      isSiteAdmin
    };
    this.remember({ url, title: target.title });
    return target;
  }

  /**
   * Site collections whose title or address matches, from the search index -
   * security-trimmed, so only sites the user can open come back.
   */
  public async search(term: string): Promise<ISiteSuggestion[]> {
    const words = term
      .replace(/["'()*:]/g, ' ')
      .split(/\s+/)
      .filter((w) => w.length > 0);
    // Free-text prefix terms match words in the site's title and address.
    const match = words.map((w) => `${w}*`).join(' ');
    const kql = `contentclass:STS_Site${match ? ` AND ${match}` : ''}`;
    const url =
      `${this.hostSiteUrl}/_api/search/query` +
      `?querytext=${encodeURIComponent(`'${kql}'`)}` +
      `&selectproperties=${encodeURIComponent("'Title,Path,SPSiteURL'")}` +
      `&rowlimit=${SEARCH_ROWS}&trimduplicates=false` +
      `&clienttype=${encodeURIComponent("'ContentSearchRegular'")}`;
    const json = await this.rest.getJson<ISearchResponse>(url, true);
    const primary = json.PrimaryQueryResult || (json.d && json.d.query && json.d.query.PrimaryQueryResult);
    const rows = toArray(primary && primary.RelevantResults && primary.RelevantResults.Table && primary.RelevantResults.Table.Rows);
    const seen: { [url: string]: boolean } = {};
    const out: ISiteSuggestion[] = [];
    for (const row of rows) {
      const cells: { [key: string]: string } = {};
      toArray(row.Cells).forEach((c) => {
        cells[c.Key] = c.Value;
      });
      const siteUrl = trimSlash(cells.SPSiteURL || cells.Path || '');
      if (!siteUrl || seen[siteUrl.toLowerCase()]) {
        continue;
      }
      try {
        if (new URL(siteUrl).origin.toLowerCase() !== this.origin.toLowerCase()) {
          continue;
        }
      } catch {
        continue;
      }
      seen[siteUrl.toLowerCase()] = true;
      out.push({ url: siteUrl, title: cells.Title || siteUrl });
    }
    return out.sort((a, b) => a.title.localeCompare(b.title));
  }

  /** Sites opened before in this browser - a convenience only, so failures to store are ignored. */
  public recent(): ISiteSuggestion[] {
    try {
      const list = JSON.parse(window.localStorage.getItem(RECENT_KEY) || '[]');
      return Array.isArray(list) ? (list as ISiteSuggestion[]).filter((s) => s && s.url && s.title) : [];
    } catch {
      return [];
    }
  }

  private remember(site: ISiteSuggestion): void {
    try {
      const rest = this.recent().filter((s) => s.url.toLowerCase() !== site.url.toLowerCase());
      window.localStorage.setItem(RECENT_KEY, JSON.stringify([site, ...rest].slice(0, MAX_RECENT)));
    } catch {
      // Private window or blocked storage: the list just isn't remembered.
    }
  }
}
