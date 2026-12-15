import { isTruthy } from './siteTypes';

/**
 * Turns the CSV produced by a flow (or a Get-SPOSite export) into a compact
 * storage snapshot. Column names are detected automatically but can always be
 * mapped by hand; units are guessed from the header or the size of the values
 * and confirmed by the admin in a preview. Pure functions, no network.
 */

export type Unit = 'bytes' | 'kb' | 'mb' | 'gb' | 'tb';

export const UNIT_BYTES: { [u in Unit]: number } = { bytes: 1, kb: 1024, mb: 1048576, gb: 1073741824, tb: 1099511627776 };

export interface IMapping {
  url: string;
  storage: string;
  storageUnit: Unit;
  quota?: string;
  quotaUnit: Unit;
  title?: string;
  deleted?: string;
  /** Column holding the Microsoft 365 Archive state (e.g. NotArchived / RecentlyArchived / FullyArchived). */
  archived?: string;
  /** External sharing setting column ("Anyone", "New and existing guests"… or SharingCapability). */
  sharing?: string;
  /** Site template column (STS#3, GROUP#0, SITEPAGEPUBLISHING#0, ...). */
  template?: string;
  /** Column that says whether the site is connected to Microsoft Teams (true/false). */
  teams?: string;
  /** Last activity / last content change date column. */
  lastActivity?: string;
  /** Keep deleted sites (still in the site recycle bin) as their own group instead of skipping them. */
  includeDeleted?: boolean;
  excludeOneDrive: boolean;
}

/** Site state codes stored in snapshots: 0 active, 1 archived, 2 deleted. */
export type SiteState = 0 | 1 | 2;
export const STATE_NAMES = ['Active', 'Archived', 'Deleted'];

/** One snapshot: parallel arrays so 17,000 sites stay around half a megabyte of JSON. */
export interface ISnapshotData {
  /** Epoch seconds. */
  t: number;
  /** Site addresses relative to the tenant origin (e.g. /sites/finance); other origins stay absolute. */
  u: string[];
  /** Storage used, bytes. */
  b: number[];
  /** Per-mille of quota used (0 = unknown). */
  q: number[];
  /** Site state per entry (0 active, 1 archived, 2 deleted). Missing in older snapshots = all active. */
  s?: number[];
  /** Template per entry as an index into `tpl` (only when a template column was mapped). */
  tp?: number[];
  tpl?: string[];
  /** 1 = connected to Teams, 0 = not (only when a Teams column was mapped). */
  tm?: number[];
  /** Last activity as days since 1970-01-01 (0 = unknown; only when mapped). */
  la?: number[];
  /** External sharing setting per entry (SHARING_LEVELS index; 0 = unknown; only when mapped). */
  sh?: number[];
}

/** External sharing levels, from least to most open. Index 0 = not known. */
export const SHARING_LEVELS = ['Unknown', 'Only people in your organization', 'Existing guests', 'New and existing guests', 'Anyone'];

/**
 * Reads a sharing setting as SharePoint admin center exports it ("Anyone", "New and existing
 * guests", "Existing guests", "Only people in your organization"), as Get-SPOSite writes it
 * (Disabled, ExistingExternalUserSharingOnly, ExternalUserSharingOnly, ExternalUserAndGuestSharing)
 * or as its number (0 Disabled, 1 ExternalUserSharingOnly, 2 ExternalUserAndGuestSharing, 3 ExistingExternalUserSharingOnly).
 */
export function sharingLevel(raw: string | undefined): number {
  const v = norm(raw || '');
  if (!v) {
    return 0;
  }
  const byName: { [k: string]: number } = {
    '0': 1, disabled: 1, onlypeopleinyourorganization: 1, onlypeopleinyourorg: 1, onlypeopleinyourorganisation: 1, onlypeopleinorganization: 1, none: 1, internal: 1,
    '3': 2, existingexternalusersharingonly: 2, existingguests: 2, existingguestsonly: 2,
    '1': 3, externalusersharingonly: 3, newandexistingguests: 3,
    '2': 4, externaluserandguestsharing: 4, anyone: 4
  };
  return byName[v] || 0;
}

const norm = (s: string): string => s.toLowerCase().replace(/[^a-z0-9]/g, '');

const CANDIDATES = {
  url: ['siteurl', 'url', 'siteaddress', 'weburl', 'sitecollectionurl', 'path', 'site'],
  storage: ['storageusagecurrent', 'storageused', 'storageusedmb', 'storageusedgb', 'storageusedbytes', 'storageusedbyte', 'storageusedinbytes', 'storageusage', 'storageinuse', 'currentstorage', 'sizemb', 'sizegb', 'sizebytes', 'storage', 'usage', 'size'],
  quota: ['storagequota', 'storagequotamb', 'storagequotagb', 'quota', 'quotamb', 'storagemaximumlevel', 'storagelimit', 'maxstorage', 'allocated', 'storageallocated', 'storageallocatedbyte', 'storageallocatedinbytes'],
  title: ['title', 'sitename', 'name', 'displayname'],
  deleted: ['timedeleted', 'isdeleted', 'deleted', 'deleteddate', 'deletiontime'],
  sharing: ['externalsharing', 'sharingcapability', 'externalsharingcapability', 'sharingsetting', 'sharing', 'sitesharing'],
  template: ['templatename', 'template', 'rootwebtemplate', 'webtemplate', 'sitetemplate', 'templateid'],
  teams: ['isteamsconnected', 'teamsconnected', 'isteamsconnectedsite', 'teamsenabled', 'hasteams', 'teams', 'isteamsteam'],
  lastActivity: ['lastactivityon', 'lastactivity', 'lastactivitydate', 'lastactivitydateutc', 'lastcontentmodifieddate', 'lastitemmodifieddate', 'lastmodified', 'lastmodifieddate'],
  archived: ['archivestatus', 'archivedstatus', 'archivestate', 'm365archivestatus', 'isarchived', 'archived', 'archivedby', 'archivedtime', 'archivedate', 'timearchived']
};

/** Any non-empty value other than an explicit "not archived" / false means archived (RecentlyArchived, FullyArchived, Reactivating, True, a date…). */
export function isArchivedValue(raw: string | undefined): boolean {
  const v = (raw || '').trim().toLowerCase().replace(/[^a-z0-9]/g, '');
  return !!v && ['notarchived', 'none', 'false', '0', 'no', 'active', 'null', 'unarchived'].indexOf(v) < 0;
}

export function isDeletedValue(raw: string | undefined): boolean {
  const v = (raw || '').trim().toLowerCase();
  return !!v && v !== 'false' && v !== '0' && v !== 'no' && v !== 'null';
}

function pick(headers: string[], names: string[]): string | undefined {
  const normalized = headers.map(norm);
  for (const n of names) {
    const i = normalized.indexOf(n);
    if (i >= 0) {
      return headers[i];
    }
  }
  return undefined;
}

export function unitFromHeader(header: string | undefined): Unit | undefined {
  const h = (header || '').toLowerCase();
  if (/\b(tb|terabytes?)\b|\(tb\)|tb$/.test(h) || /\btb\b/.test(h)) {
    return 'tb';
  }
  if (/gb$|\bgb\b|gigabytes?|\(gb\)/.test(h)) {
    return 'gb';
  }
  if (/mb$|\bmb\b|megabytes?|\(mb\)/.test(h)) {
    return 'mb';
  }
  if (/kb$|\bkb\b|kilobytes?|\(kb\)/.test(h)) {
    return 'kb';
  }
  if (/bytes?\b|\(b\)/.test(h)) {
    return 'bytes';
  }
  return undefined;
}

export function parseNumber(raw: string | undefined): number {
  if (raw === undefined || raw === null) {
    return NaN;
  }
  let t = String(raw).trim().replace(/[^\d.,\-+eE]/g, '');
  if (!t || !/\d/.test(t)) {
    return NaN;
  }
  const hasDot = t.indexOf('.') >= 0;
  const hasComma = t.indexOf(',') >= 0;
  if (hasDot && hasComma) {
    // The separator that comes last is the decimal mark; the other groups thousands.
    if (t.lastIndexOf(',') > t.lastIndexOf('.')) {
      t = t.replace(/\./g, '').replace(',', '.');
    } else {
      t = t.replace(/,/g, '');
    }
  } else if (hasComma) {
    t = /^[-+]?\d{1,3}(,\d{3})+$/.test(t) ? t.replace(/,/g, '') : t.replace(',', '.');
  }
  const n = Number(t);
  return isFinite(n) ? n : NaN;
}

function median(values: number[]): number {
  const v = values.filter((x) => isFinite(x)).sort((a, b) => a - b);
  return v.length ? v[Math.floor(v.length / 2)] : 0;
}

/** Guess a unit from the magnitude of the values when the header does not say. */
export function guessUnitFromValues(values: number[], kind: 'storage' | 'quota'): Unit {
  const m = median(values.filter((x) => x > 0));
  if (kind === 'quota') {
    return m > 1e9 ? 'bytes' : 'mb';
  }
  return m > 5e6 ? 'bytes' : 'mb';
}

export function detectMapping(headers: string[], rows: string[][]): IMapping | undefined {
  const url = pick(headers, CANDIDATES.url);
  const storage = pick(headers, CANDIDATES.storage);
  if (!url || !storage) {
    return undefined;
  }
  const quota = pick(headers, CANDIDATES.quota);
  const col = (h: string): number[] => rows.slice(0, 500).map((r) => parseNumber(r[headers.indexOf(h)]));
  return {
    url,
    storage,
    storageUnit: unitFromHeader(storage) || guessUnitFromValues(col(storage), 'storage'),
    quota,
    quotaUnit: quota ? unitFromHeader(quota) || guessUnitFromValues(col(quota), 'quota') : 'mb',
    title: pick(headers, CANDIDATES.title),
    deleted: pick(headers, CANDIDATES.deleted),
    archived: pick(headers, CANDIDATES.archived),
    sharing: pick(headers, CANDIDATES.sharing),
    template: pick(headers, CANDIDATES.template),
    teams: pick(headers, CANDIDATES.teams),
    lastActivity: pick(headers, CANDIDATES.lastActivity),
    includeDeleted: true,
    excludeOneDrive: true
  };
}

/** A saved mapping from before a column was supported picks that column up automatically ("" = chosen none). */
export function withNewColumns(mapping: IMapping, headers: string[]): IMapping {
  if (mapping.sharing === undefined) {
    const sharing = pick(headers, CANDIDATES.sharing);
    if (sharing) {
      return { ...mapping, sharing };
    }
  }
  return mapping;
}

export function toPath(url: string, origin: string): string {
  const u = url.trim().replace(/\/+$/, '');
  return u.toLowerCase().indexOf(origin.toLowerCase()) === 0 ? u.substring(origin.length) || '/' : u;
}

export function fromPath(path: string, origin: string): string {
  return path.charAt(0) === '/' ? (path === '/' ? origin : origin + path) : path;
}

export interface IBuildStats {
  rows: number;
  kept: number;
  noUrl: number;
  badNumber: number;
  /** Deleted rows (kept as their own group when includeDeleted, otherwise skipped). */
  deleted: number;
  archived: number;
  oneDrive: number;
  duplicates: number;
}

export interface IBuildResult {
  data: ISnapshotData;
  /** Titles by lower-cased path, when the CSV has a title column. */
  titles: { [pathLower: string]: string };
  stats: IBuildStats;
}

export function buildSnapshot(rows: string[][], mapping: IMapping, origin: string, t: number): IBuildResult {
  const headers = rows[0] || [];
  const idx = (h: string | undefined): number => (h ? headers.indexOf(h) : -1);
  const iUrl = idx(mapping.url);
  const iStorage = idx(mapping.storage);
  const iQuota = idx(mapping.quota);
  const iTitle = idx(mapping.title);
  const iDeleted = idx(mapping.deleted);
  const iArchived = idx(mapping.archived);
  const iTemplate = idx(mapping.template);
  const iTeams = idx(mapping.teams);
  const iActivity = idx(mapping.lastActivity);
  const iSharing = idx(mapping.sharing);
  const tplIndex: { [t: string]: number } = {};
  const includeDeleted = mapping.includeDeleted !== false;
  const stats: IBuildStats = { rows: Math.max(0, rows.length - 1), kept: 0, noUrl: 0, badNumber: 0, deleted: 0, archived: 0, oneDrive: 0, duplicates: 0 };
  const seen: { [k: string]: number } = {};
  const data: ISnapshotData = { t, u: [], b: [], q: [], s: [] };
  const states = data.s as number[];
  if (iTemplate >= 0) {
    data.tp = [];
    data.tpl = [];
  }
  if (iTeams >= 0) {
    data.tm = [];
  }
  if (iActivity >= 0) {
    data.la = [];
  }
  if (iSharing >= 0) {
    data.sh = [];
  }
  const extras = (row: string[]): { tp: number; tm: number; la: number } => {
    let tp = -1;
    if (data.tpl) {
      const name = (row[iTemplate] || '').trim().toUpperCase();
      if (tplIndex[name] === undefined) {
        tplIndex[name] = data.tpl.length;
        data.tpl.push(name);
      }
      tp = tplIndex[name];
    }
    return { tp, tm: iTeams >= 0 && isTruthy(row[iTeams]) ? 1 : 0, la: iActivity >= 0 ? toDay(row[iActivity]) : 0 };
  };
  const setExtras = (i: number, row: string[]): void => {
    const x = extras(row);
    if (data.tp) {
      data.tp[i] = x.tp;
    }
    if (data.tm) {
      data.tm[i] = x.tm;
    }
    if (data.la) {
      data.la[i] = x.la;
    }
    if (data.sh) {
      data.sh[i] = sharingLevel(row[iSharing]);
    }
  };
  const titles: { [k: string]: string } = {};
  for (let r = 1; r < rows.length; r++) {
    const row = rows[r];
    const rawUrl = (row[iUrl] || '').trim();
    if (!/^https?:\/\//i.test(rawUrl) && rawUrl.charAt(0) !== '/') {
      stats.noUrl++;
      continue;
    }
    let state: SiteState = 0;
    if (iDeleted >= 0 && isDeletedValue(row[iDeleted])) {
      if (!includeDeleted) {
        stats.deleted++;
        continue;
      }
      state = 2;
    } else if (iArchived >= 0 && isArchivedValue(row[iArchived])) {
      state = 1;
    }
    if (mapping.excludeOneDrive && /-my\.sharepoint\.com|\/personal\//i.test(rawUrl)) {
      stats.oneDrive++;
      continue;
    }
    const used = parseNumber(row[iStorage]);
    if (!isFinite(used) || used < 0) {
      stats.badNumber++;
      continue;
    }
    const bytes = Math.round(used * UNIT_BYTES[mapping.storageUnit]);
    let pm = 0;
    if (iQuota >= 0) {
      const quota = parseNumber(row[iQuota]) * UNIT_BYTES[mapping.quotaUnit];
      if (isFinite(quota) && quota > 0) {
        pm = Math.min(2000, Math.round((bytes / quota) * 1000));
      }
    }
    const path = toPath(rawUrl.charAt(0) === '/' ? origin + rawUrl : rawUrl, origin);
    const key = path.toLowerCase();
    if (seen[key] !== undefined) {
      stats.duplicates++;
      // A later row for the same address wins (e.g. an active site that replaced a deleted one).
      const prev = states[seen[key]];
      data.b[seen[key]] = bytes;
      data.q[seen[key]] = pm;
      states[seen[key]] = state;
      setExtras(seen[key], row);
      countState(stats, prev, -1);
      countState(stats, state, 1);
      continue;
    }
    seen[key] = data.u.length;
    data.u.push(path);
    data.b.push(bytes);
    data.q.push(pm);
    states.push(state);
    setExtras(data.u.length - 1, row);
    countState(stats, state, 1);
    if (iTitle >= 0 && row[iTitle]) {
      titles[key] = row[iTitle].trim();
    }
    stats.kept++;
  }
  return { data, titles, stats };
}

function countState(stats: IBuildStats, state: number, delta: number): void {
  if (state === 1) {
    stats.archived += delta;
  } else if (state === 2) {
    stats.deleted += delta;
  }
}

/** Days since 1970-01-01 for an ISO / US / "/Date(ms)/" date; 0 when empty or unreadable. */
export function toDay(raw: string | undefined): number {
  const v = (raw || '').trim();
  if (!v) {
    return 0;
  }
  const ms = /^\/Date\((\d+)\)\/$/.exec(v);
  const t = ms ? Number(ms[1]) : Date.parse(v);
  return isFinite(t) && t > 0 ? Math.floor(t / 86400000) : 0;
}
