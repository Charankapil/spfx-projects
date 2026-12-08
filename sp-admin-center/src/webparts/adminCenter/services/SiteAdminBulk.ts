import { entityOf, HttpError, rowsOf, SPClient, trimSlash } from '../core/SPClient';
import { AdminApi, toLogin } from './AdminApi';

/**
 * Adds or removes site collection administrators on many sites, one site at a time.
 *
 * SharePoint only lets a web part change site collection admins through each site's own API,
 * and only where the signed-in admin is already a site collection admin. Sites where that is
 * not the case are left unchanged and reported, with a PowerShell script (Set-SPOUser) to
 * finish them from the SharePoint Online Management Shell.
 *
 * Per site: 1 request for the current admins (+1 to check your own rights only when you are not
 * in that list), then 1 request per removal, or 2 per addition (ensure the user, then set them
 * as admin). A site is never left without a site collection admin, and you are always handled
 * last on a site, so removing yourself cannot block the other changes.
 */

export type AdminAction = 'add' | 'remove';

export interface IAdminAccount {
  /** Claims login, e.g. i:0#.f|membership|ann@contoso.com */
  login: string;
  /** e-mail / UPN for display and for PowerShell. */
  upn: string;
  label: string;
}

export interface IAdminResult {
  siteUrl: string;
  siteTitle: string;
  account: string;
  upn: string;
  /** Whether the account was a site collection admin before (unknown when the site could not be read). */
  before: 'Admin' | 'Not admin' | 'Unknown';
  outcome: string;
  /** Changed (or would change, in a preview). */
  changed: boolean;
  /** Not done here: needs PowerShell or a person with rights on the site. */
  blocked: boolean;
  /** Something went wrong (beyond "nothing to do"). */
  error: boolean;
}

/** The UPN part of a claims login, lower-case. */
export function upnOf(login: string): string {
  const v = (login || '').trim().toLowerCase();
  return v.indexOf('|') >= 0 ? v.substring(v.lastIndexOf('|') + 1) : v;
}

export function sameAccount(a: string, b: string): boolean {
  const x = (a || '').toLowerCase();
  const y = (b || '').toLowerCase();
  return x === y || (upnOf(x) !== '' && upnOf(x) === upnOf(y));
}

export function toAccount(input: string, label?: string): IAdminAccount {
  const login = toLogin(input).toLowerCase();
  const upn = upnOf(login);
  return { login, upn, label: label || upn };
}

interface IRawUser {
  Id?: number;
  LoginName?: string;
  Title?: string;
  IsSiteAdmin?: boolean;
}

export class SiteAdminBulk {
  private api: AdminApi;

  /** `myLogin`: the signed-in admin's claims login (from web/currentuser), or their e-mail. */
  constructor(private client: SPClient, private myLogin: string) {
    this.api = new AdminApi(client);
  }

  private result(site: { url: string; title: string }, a: IAdminAccount, before: IAdminResult['before'], outcome: string, flags: Partial<Pick<IAdminResult, 'changed' | 'blocked' | 'error'>> = {}): IAdminResult {
    return { siteUrl: trimSlash(site.url), siteTitle: site.title, account: a.label, upn: a.upn, before, outcome, changed: !!flags.changed, blocked: !!flags.blocked, error: !!flags.error };
  }

  /**
   * Applies (or, with apply = false, only previews) the change for every account on one site.
   * Throws only for problems that are not about this site (e.g. a lost connection), so the
   * caller can pause and resume; everything site-specific is returned as a result row.
   */
  public async processSite(site: { url: string; title: string }, accounts: IAdminAccount[], action: AdminAction, apply: boolean): Promise<IAdminResult[]> {
    const web = trimSlash(site.url);
    let admins: IRawUser[];
    try {
      admins = rowsOf<IRawUser>(await this.client.get(`${web}/_api/web/siteusers?$filter=IsSiteAdmin eq true&$select=Id,LoginName,Title,IsSiteAdmin&$top=5000`, { cacheTtlMs: 0 }));
    } catch (e) {
      if (e instanceof HttpError && (e.status === 401 || e.status === 403 || e.status === 404)) {
        const why = e.status === 404 ? 'Site not found' : 'Not changed: you cannot open this site';
        return accounts.map((a) => this.result(site, a, 'Unknown', why, { blocked: e.status !== 404, error: e.status === 404 }));
      }
      throw e;
    }

    // Can I change admins here? Only site collection admins can.
    let iAmAdmin = admins.some((u) => sameAccount(String(u.LoginName), this.myLogin));
    if (!iAmAdmin) {
      try {
        const me = entityOf<IRawUser>(await this.client.get(`${web}/_api/web/currentuser?$select=Id,LoginName,IsSiteAdmin`, { cacheTtlMs: 0 }));
        iAmAdmin = !!me.IsSiteAdmin;
      } catch (e) {
        if (!(e instanceof HttpError)) {
          throw e;
        }
      }
    }

    const out: IAdminResult[] = [];
    // Yourself last: removing your own admin right first would block the rest on this site.
    const ordered = accounts.slice().sort((a, b) => (sameAccount(a.login, this.myLogin) ? 1 : 0) - (sameAccount(b.login, this.myLogin) ? 1 : 0));
    let adminCount = admins.length;
    for (const a of ordered) {
      const entry = admins.filter((u) => sameAccount(String(u.LoginName), a.login))[0];
      const before: IAdminResult['before'] = entry ? 'Admin' : 'Not admin';
      if (action === 'add' && entry) {
        out.push(this.result(site, a, before, 'Already a site collection admin'));
        continue;
      }
      if (action === 'remove' && !entry) {
        out.push(this.result(site, a, before, 'Not a site collection admin'));
        continue;
      }
      if (action === 'remove' && adminCount <= 1) {
        out.push(this.result(site, a, before, 'Skipped: it is the only site collection admin', { error: true }));
        continue;
      }
      if (!iAmAdmin) {
        out.push(this.result(site, a, before, `Not changed: you are not a site collection admin here (use the PowerShell script)`, { blocked: true }));
        continue;
      }
      if (!apply) {
        out.push(this.result(site, a, before, action === 'add' ? 'Would be added' : 'Would be removed', { changed: true }));
        if (action === 'remove') {
          adminCount--;
        }
        continue;
      }
      try {
        if (action === 'add') {
          const u = await this.api.ensureUser(web, a.login);
          await this.api.setSiteAdmin(web, u.id, true);
          out.push(this.result(site, a, before, 'Added', { changed: true }));
        } else {
          await this.api.setSiteAdmin(web, Number((entry as IRawUser).Id), false);
          adminCount--;
          out.push(this.result(site, a, before, sameAccount(a.login, this.myLogin) ? 'Removed (you are no longer a site collection admin here)' : 'Removed', { changed: true }));
        }
      } catch (e) {
        if (!(e instanceof HttpError)) {
          throw e;
        }
        const denied = e.status === 401 || e.status === 403;
        const notFound = /could not (find|be found)|does not exist|not found/i.test(e.message);
        out.push(
          this.result(site, a, before, denied ? 'Not changed: access denied (use the PowerShell script)' : notFound ? 'Not changed: account not found' : `Failed: ${e.message.substring(0, 140)}`, {
            blocked: denied,
            error: !denied
          })
        );
      }
    }
    // Keep the rows in the order the accounts were given.
    return accounts.map((a) => out.filter((r) => r.upn === a.upn)[0]).filter((r): r is IAdminResult => !!r);
  }
}

// ---- outputs ------------------------------------------------------------------------------

export const ADMIN_HEADERS = ['Site URL', 'Site title', 'Account', 'Was admin', 'Result', 'Needs PowerShell'];

export function adminRows(rows: IAdminResult[]): unknown[][] {
  return rows.map((r) => [r.siteUrl, r.siteTitle, r.upn, r.before === 'Admin' ? 'Yes' : r.before === 'Not admin' ? 'No' : '', r.outcome, r.blocked ? 'Yes' : '']);
}

function psQuote(v: string): string {
  return "'" + v.replace(/'/g, "''") + "'";
}

/**
 * Set-SPOUser commands for the changes this tool could not make (sites where you are not a site
 * collection admin). Run in the SharePoint Online Management Shell as a SharePoint Administrator.
 */
export function powerShellFor(rows: IAdminResult[], action: AdminAction, origin: string): string {
  const todo = rows.filter((r) => r.blocked);
  const adminUrl = origin.replace(/^https:\/\/([^.]+)\.sharepoint\.(com|us|de|cn)/i, 'https://$1-admin.sharepoint.$2');
  const lines = [
    '# Site collection admin changes that SharePoint Admin Center could not make from the web part',
    '# (you are not a site collection admin on these sites). Run as a SharePoint Administrator.',
    `Connect-SPOService -Url ${psQuote(adminUrl)}`,
    '$changes = @('
  ];
  todo.forEach((r, i) => lines.push(`  @(${psQuote(r.siteUrl)}, ${psQuote(r.upn)})${i < todo.length - 1 ? ',' : ''}`));
  lines.push(')');
  lines.push('foreach ($c in $changes) {');
  lines.push('  try {');
  lines.push(`    Set-SPOUser -Site $c[0] -LoginName $c[1] -IsSiteCollectionAdmin $${action === 'add' ? 'true' : 'false'} | Out-Null`);
  lines.push(`    Write-Host "Done: $($c[1]) on $($c[0])"`);
  lines.push('  } catch {');
  lines.push(`    Write-Warning "Failed: $($c[1]) on $($c[0]): $($_.Exception.Message)"`);
  lines.push('  }');
  lines.push('}');
  return lines.join('\r\n') + '\r\n';
}

// ---- resumable job (saved in this browser) -------------------------------------------------

export interface IAdminJob {
  v: 1;
  id: string;
  action: AdminAction;
  apply: boolean;
  accounts: IAdminAccount[];
  speed: 'gentle' | 'normal';
  next: number;
  pending: number[];
  rows: IAdminResult[];
  /** Sites that could not be processed at all (connection lost, throttled for too long...). */
  failed: Array<{ i: number; error: string }>;
  /** Set aside site collections that have subsites instead of processing them. */
  skipSubsites?: boolean;
  /** Indexes of the sites set aside because they have subsites (for a later run). */
  setAside?: number[];
  /** Set-aside sites queued to be processed now (no subsite check). */
  withSubsites?: number[];
  /** Where the site list came from. */
  from?: string;
  started: number;
  saved: number;
  finished: boolean;
  total: number;
}

const JOB_KEY = 'spAdminCenter.siteAdmins.job.v1';
const SITES_KEY = 'spAdminCenter.siteAdmins.sites.v1';

export function loadAdminJob(): { job: IAdminJob; sites: Array<{ url: string; title: string }> } | undefined {
  try {
    const job = JSON.parse(window.localStorage.getItem(JOB_KEY) || 'null') as IAdminJob | null;
    const sites = JSON.parse(window.localStorage.getItem(SITES_KEY) || 'null') as Array<[string, string]> | null;
    if (!job || job.v !== 1 || !sites || sites.length !== job.total) {
      return undefined;
    }
    return { job, sites: sites.map(([url, title]) => ({ url, title })) };
  } catch {
    return undefined;
  }
}

export function saveAdminJob(job: IAdminJob, sites?: Array<{ url: string; title: string }>): boolean {
  try {
    if (sites) {
      window.localStorage.setItem(SITES_KEY, JSON.stringify(sites.map((s) => [s.url, s.title])));
    }
    job.saved = Date.now();
    window.localStorage.setItem(JOB_KEY, JSON.stringify(job));
    return true;
  } catch {
    return false;
  }
}

export function clearAdminJob(): void {
  try {
    window.localStorage.removeItem(JOB_KEY);
    window.localStorage.removeItem(SITES_KEY);
  } catch {
    /* nothing saved */
  }
}

export function remainingAdmin(job: IAdminJob): number[] {
  const out = job.pending.slice();
  for (let i = job.next; i < job.total; i++) {
    out.push(i);
  }
  return out;
}

/** Site addresses pasted by the admin: one per line (or separated by , ;), same tenant, no duplicates. */
export function parseSiteUrls(text: string, origin: string): Array<{ url: string; title: string }> {
  const seen: { [k: string]: boolean } = {};
  const out: Array<{ url: string; title: string }> = [];
  (text || '').split(/[\r\n,;]+/).forEach((raw) => {
    let v = raw.trim().replace(/^["'<]+|[>"']+$/g, '');
    if (!v) {
      return;
    }
    if (v.charAt(0) === '/') {
      v = origin + v;
    }
    const m = /^(https:\/\/[^/?#]+(?:\/(?:sites|teams|portals)\/[^/?#]+)?)/i.exec(v);
    if (!m || m[1].toLowerCase().indexOf(origin.toLowerCase()) !== 0) {
      return;
    }
    const url = trimSlash(m[1]);
    if (!seen[url.toLowerCase()]) {
      seen[url.toLowerCase()] = true;
      out.push({ url, title: url.substring(url.lastIndexOf('/') + 1) || url });
    }
  });
  return out;
}
