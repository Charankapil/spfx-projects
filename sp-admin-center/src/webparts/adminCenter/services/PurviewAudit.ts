import { GraphClient } from '../core/GraphClient';
import { isExternalLogin } from './ExternalSharing';
import { dropRecords, readRecord, storeRecord } from './jobStore';

/**
 * SharePoint activity from the Microsoft Purview audit log, through the Microsoft Graph audit
 * log query API (delegated permission AuditLogsQuery-SharePoint.Read.All; the signed-in admin
 * also needs a Purview audit role such as View-Only Audit Logs).
 *
 * A query runs inside Microsoft 365 and can take from a few minutes to more than an hour; it
 * keeps running when this page is closed, so only its id is kept here and checked again later.
 */

export const AUDIT_SCOPE = 'AuditLogsQuery-SharePoint.Read.All';
const QUERIES = '/v1.0/security/auditLog/queries';
/** Standard audit keeps 180 days. */
export const MAX_DAYS_BACK = 180;
export const MAX_RECORDS = 100000;

export type AuditPreset = 'sharing' | 'external' | 'files' | 'permissions' | 'all';

export const SHARING_OPERATIONS = [
  'SharingSet',
  'SharingInvitationCreated',
  'SharingInvitationAccepted',
  'SharingInvitationRevoked',
  'SharingRevoked',
  'AnonymousLinkCreated',
  'AnonymousLinkUpdated',
  'AnonymousLinkRemoved',
  'AnonymousLinkUsed',
  'SecureLinkCreated',
  'SecureLinkUpdated',
  'SecureLinkDeleted',
  'SecureLinkUsed',
  'AddedToSecureLink',
  'RemovedFromSecureLink',
  'CompanyLinkCreated',
  'CompanyLinkRemoved',
  'CompanyLinkUsed'
];

export const FILE_OPERATIONS = ['FileAccessed', 'FileDownloaded', 'FileModified', 'FileUploaded', 'FileDeleted', 'FileRecycled', 'FileRestored', 'FileMoved', 'FileRenamed', 'FileCopied', 'FolderCreated', 'FolderDeleted', 'FolderRecycled', 'FolderRestored', 'FolderMoved', 'FolderRenamed'];

export const PERMISSION_OPERATIONS = [
  'AddedToGroup',
  'RemovedFromGroup',
  'GroupAdded',
  'GroupRemoved',
  'GroupUpdated',
  'PermissionLevelAdded',
  'PermissionLevelRemoved',
  'PermissionLevelModified',
  'SiteCollectionAdminAdded',
  'SiteCollectionAdminRemoved',
  'SharingInheritanceBroken',
  'SharingInheritanceReset',
  'SharingPolicyChanged'
];

export const PRESETS: Array<{ key: AuditPreset; text: string; operations?: string[] }> = [
  { key: 'external', text: 'External sharing (guests and Anyone links)', operations: SHARING_OPERATIONS },
  { key: 'sharing', text: 'All sharing activity', operations: SHARING_OPERATIONS },
  { key: 'files', text: 'File and folder activity', operations: FILE_OPERATIONS },
  { key: 'permissions', text: 'Permission and group changes', operations: PERMISSION_OPERATIONS },
  { key: 'all', text: 'All SharePoint activity' }
];

const RECORD_TYPES = ['sharePoint', 'sharePointFileOperation', 'sharePointSharingOperation', 'sharePointListOperation'];

export interface IAuditParams {
  preset: AuditPreset;
  /** ISO dates (inclusive start, exclusive end). */
  from: string;
  to: string;
  /** Only these people (user principal names). */
  users: string[];
  /** Only this site, folder or file (address; a trailing * matches everything below). */
  object?: string;
  /** Only these operations (overrides the preset's list). */
  operations?: string[];
}

export type QueryStatus = 'notStarted' | 'running' | 'succeeded' | 'failed' | 'cancelled' | string;

export interface IAuditRow {
  time: string;
  user: string;
  operation: string;
  site: string;
  item: string;
  itemType: string;
  target: string;
  targetType: string;
  clientIp: string;
  details: string;
  external: boolean;
}

export interface IAuditJob {
  v: 1;
  queryId: string;
  params: IAuditParams;
  status: QueryStatus;
  created: number;
  checked: number;
  /** Set once the records were read. */
  rows?: IAuditRow[];
  truncated?: boolean;
  error?: string;
}

/** Checks the dates and filters before a query is sent; returns the problem, if any. */
export function validateParams(p: IAuditParams, now = Date.now()): string | undefined {
  const from = Date.parse(p.from);
  const to = Date.parse(p.to);
  if (!isFinite(from) || !isFinite(to)) {
    return 'Choose a start and an end date.';
  }
  if (from >= to) {
    return 'The start must be before the end.';
  }
  if (from < now - (MAX_DAYS_BACK + 1) * 86400000) {
    return `The audit log keeps ${MAX_DAYS_BACK} days: choose a start date after ${new Date(now - MAX_DAYS_BACK * 86400000).toLocaleDateString()}.`;
  }
  if (p.object && !/^https:\/\//i.test(p.object)) {
    return 'The site, folder or file must be a full address starting with https://';
  }
  return undefined;
}

/** The Graph request body for a query. */
export function queryBody(p: IAuditParams, label: string): { [k: string]: unknown } {
  const preset = PRESETS.filter((x) => x.key === p.preset)[0];
  const ops = p.operations && p.operations.length ? p.operations : preset && preset.operations;
  const body: { [k: string]: unknown } = {
    '@odata.type': '#microsoft.graph.security.auditLogQuery',
    displayName: label,
    filterStartDateTime: new Date(p.from).toISOString(),
    filterEndDateTime: new Date(p.to).toISOString(),
    recordTypeFilters: RECORD_TYPES
  };
  if (ops && ops.length) {
    body.operationFilters = ops;
  }
  if (p.users.length) {
    body.userPrincipalNameFilters = p.users;
  }
  if (p.object) {
    body.objectIdFilters = [p.object];
  }
  return body;
}

export class PurviewAudit {
  constructor(private graph: GraphClient) {}

  public async start(p: IAuditParams): Promise<IAuditJob> {
    const label = `SharePoint Admin Center: ${PRESETS.filter((x) => x.key === p.preset).map((x) => x.text)[0] || p.preset} ${p.from.substring(0, 10)} to ${p.to.substring(0, 10)}`;
    const q = await this.graph.send<{ id?: string; status?: string }>('POST', QUERIES, queryBody(p, label));
    if (!q || !q.id) {
      throw new Error('Microsoft 365 did not return a query id.');
    }
    return { v: 1, queryId: q.id, params: p, status: q.status || 'notStarted', created: Date.now(), checked: Date.now() };
  }

  public async status(queryId: string): Promise<QueryStatus> {
    const q = await this.graph.get<{ status?: string }>(`${QUERIES}/${encodeURIComponent(queryId)}?$select=id,status`, { cacheTtlMs: 0 });
    return q.status || 'unknown';
  }

  /** Every record of a finished query (pages followed), flattened. */
  public async records(queryId: string, onProgress?: (n: number) => void, max = MAX_RECORDS): Promise<{ rows: IAuditRow[]; truncated: boolean }> {
    const r = await this.graph.getAll<IRawRecord>(`${QUERIES}/${encodeURIComponent(queryId)}/records?$top=1000`, max, onProgress, { cacheTtlMs: 0 });
    const rows = r.items.map(flattenRecord);
    rows.sort((a, b) => (a.time < b.time ? 1 : a.time > b.time ? -1 : 0));
    return { rows, truncated: r.truncated };
  }
}

interface IRawRecord {
  createdDateTime?: string;
  operation?: string;
  userPrincipalName?: string;
  userId?: string;
  objectId?: string;
  clientIp?: string;
  auditData?: { [k: string]: unknown } | string;
}

const str = (v: unknown): string => (v === undefined || v === null ? '' : String(v));

/** One audit record as a table row. */
export function flattenRecord(r: IRawRecord): IAuditRow {
  let d: { [k: string]: unknown } = {};
  if (typeof r.auditData === 'string') {
    try {
      d = JSON.parse(r.auditData);
    } catch {
      d = {};
    }
  } else if (r.auditData) {
    d = r.auditData;
  }
  const operation = str(r.operation || d.Operation);
  const target = str(d.TargetUserOrGroupName);
  const targetType = str(d.TargetUserOrGroupType);
  const eventData = str(d.EventData).replace(/<\/?([A-Za-z]+)>/g, (m, tag) => (m.charAt(1) === '/' ? '; ' : `${tag}: `)).replace(/(;\s*)+$/, '').trim();
  const item = str(d.ObjectId || r.objectId);
  return {
    time: str(r.createdDateTime || d.CreationTime),
    user: str(r.userPrincipalName || d.UserId || r.userId),
    operation,
    site: str(d.SiteUrl),
    item,
    itemType: str(d.ItemType),
    target,
    targetType,
    clientIp: str(r.clientIp || d.ClientIP),
    details: eventData.substring(0, 500),
    external: isExternalEvent(operation, target, targetType)
  };
}

/** Sharing that reaches outside the organisation: a guest, an external address or an Anyone link. */
export function isExternalEvent(operation: string, target: string, targetType: string): boolean {
  if (/^AnonymousLink/i.test(operation) || /^SharingInvitation/i.test(operation)) {
    return true;
  }
  if (/guest|external|anonymous/i.test(targetType)) {
    return true;
  }
  return isExternalLogin(target);
}

export const AUDIT_HEADERS = ['Time (UTC)', 'User', 'Activity', 'Site', 'Item', 'Item type', 'Shared with / target', 'Target type', 'External', 'Client IP', 'Details'];

export function auditCsvRows(rows: IAuditRow[]): string[][] {
  return rows.map((r) => [r.time, r.user, r.operation, r.site, r.item, r.itemType, r.target, r.targetType, r.external ? 'Yes' : '', r.clientIp, r.details]);
}

// ---- the saved query (one per panel) --------------------------------------------------

const keyOf = (panel: string): string => `spAdminCenter.audit.${panel}.v1`;

export async function loadAuditJob(panel: string): Promise<IAuditJob | undefined> {
  const j = await readRecord<IAuditJob>(keyOf(panel));
  return j && j.v === 1 && j.queryId ? j : undefined;
}

export function saveAuditJob(panel: string, job: IAuditJob): Promise<boolean> {
  return storeRecord(keyOf(panel), job);
}

export function clearAuditJob(panel: string): Promise<void> {
  return dropRecords([keyOf(panel)]);
}
