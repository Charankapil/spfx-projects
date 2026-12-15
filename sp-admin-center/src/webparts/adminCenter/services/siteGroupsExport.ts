import { ISiteRow } from '../models';
import { IDirectoryObject, IGroupMembership, IGroupSummary } from './GraphApi';
import { siteType } from './siteTypes';

/**
 * The "sites with their owners and members" export. Pure functions: the view gathers
 * sites (search), group names (one Graph listing), Microsoft 365 group memberships
 * (batched Graph reads) and SharePoint group memberships for the other sites (one
 * SharePoint request per site), and these turn them into CSV rows.
 */

export type ExportLayout = 'site' | 'person';

/** Who owns and belongs to a site: from its Microsoft 365 group, or from its SharePoint groups. */
export interface ISiteAccess {
  source: 'm365' | 'sharepoint';
  owners: IDirectoryObject[];
  members: IDirectoryObject[];
  visitors: IDirectoryObject[];
  /** Site collection administrators (only when asked for). */
  admins?: IDirectoryObject[];
  /** Why the admins are missing when they were asked for but could not be read. */
  adminsError?: string;
  /** SharePoint group names (SharePoint source). */
  ownerGroup?: string;
  memberGroup?: string;
  visitorGroup?: string;
  truncated: boolean;
  error?: string;
  /** Said in the Note column without hiding the counts. */
  note?: string;
}

export function fromGroupMembership(m: IGroupMembership): ISiteAccess {
  return { source: 'm365', owners: m.owners, members: m.members, visitors: [], truncated: m.truncated, error: m.error };
}

export const SITE_HEADERS = [
  'Site URL',
  'Site title',
  'Site type',
  'Membership from',
  'Microsoft 365 group',
  'Group name',
  'Group e-mail',
  'Privacy',
  'Teams',
  'Owners (count)',
  'Owners',
  'Members (count)',
  'Members',
  'Visitors (count)',
  'Visitors',
  'Site admins',
  'Note'
];
export const PERSON_HEADERS = ['Site URL', 'Site title', 'Membership from', 'Group', 'Role', 'Name', 'E-mail / UPN', 'User type'];

/** Separator between people in one cell: a semicolon (Outlook accepts it too) and a space. */
export const PEOPLE_SEPARATOR = '; ';

/** One line of text: no line breaks or tabs (they break rows in some tools), single spaces. */
export function oneLine(value: string | undefined): string {
  return String(value || '')
    .replace(/[\r\n\t\u2028\u2029\u0085]+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();
}

/** "Name <e-mail>"; just the e-mail when the name is the address, just the name for groups such as "Everyone". */
export function personLabel(name: string | undefined, email: string | undefined): string {
  // ; separates people and <> wraps the address, so they cannot appear inside a name.
  const n = oneLine(name).replace(/;/g, ',').replace(/[<>]/g, '');
  const e = oneLine(email).replace(/[;<>\s]/g, '');
  if (!e) {
    return n;
  }
  if (!n || n.toLowerCase() === e.toLowerCase()) {
    return e;
  }
  return `${n} <${e}>`;
}

export function personText(p: IDirectoryObject): string {
  return personLabel(p.displayName, p.mail || p.userPrincipalName);
}

export function peopleText(people: IDirectoryObject[]): string {
  return people.map(personText).filter((t) => !!t).join(PEOPLE_SEPARATOR);
}

/** How people are written in a cell: "Name <e-mail>" or the e-mail address only. */
export type PeopleFormat = 'name' | 'email';

/** The address only; an entry with no address (e.g. "Everyone except external users") keeps its name. */
export function emailText(p: IDirectoryObject): string {
  const e = oneLine(p.mail || p.userPrincipalName).replace(/[;<>\s]/g, '');
  return e || oneLine(p.displayName).replace(/;/g, ',');
}

/** E-mail addresses separated by "; ", each address once. */
export function emailsText(people: IDirectoryObject[]): string {
  const seen: { [k: string]: boolean } = {};
  return people
    .map(emailText)
    .filter((t) => {
      const k = t.toLowerCase();
      if (!t || seen[k]) {
        return false;
      }
      seen[k] = true;
      return true;
    })
    .join(PEOPLE_SEPARATOR);
}

/**
 * Longest text put in one cell before a list moves on to "(part 2)". Excel's hard limit is
 * 32,767 characters (longer cells spill onto the next row when a CSV is opened); 8,000 keeps
 * every cell readable and within what Excel, Excel online, Google Sheets and Power BI accept.
 */
export const EXCEL_CELL_LIMIT = 8000;

/** Splits a list text into pieces of at most `limit` characters, only at separators. */
export function splitList(text: string, limit: number, separator = PEOPLE_SEPARATOR): string[] {
  if (text.length <= limit) {
    return [text];
  }
  const parts: string[] = [];
  let current = '';
  text.split(separator).forEach((item) => {
    const piece = item.length > limit ? item.substring(0, limit) : item;
    if (current && current.length + separator.length + piece.length > limit) {
      parts.push(current);
      current = piece;
    } else {
      current = current ? current + separator + piece : piece;
    }
  });
  if (current) {
    parts.push(current);
  }
  return parts;
}

/**
 * Makes every cell fit: a column whose longest cell is too long is spread over
 * "Name (part 1)", "Name (part 2)"... columns, split between people, so no row is ever
 * broken and nothing is lost. Line breaks inside any cell become spaces.
 */
export function fitForExcel(headers: string[], rows: unknown[][], limit = EXCEL_CELL_LIMIT): { headers: string[]; rows: unknown[][] } {
  const parts = headers.map((_, c) => rows.reduce((m: number, r) => {
    const v = r[c];
    return typeof v === 'string' && v.length > limit ? Math.max(m, splitList(v, limit).length) : m;
  }, 1));
  rows = rows.map((r) => r.map((v) => (typeof v === 'string' && /[\r\n\t\u2028\u2029\u0085]/.test(v) ? oneLine(v) : v)));
  if (parts.every((n) => n === 1)) {
    return { headers, rows };
  }
  const outHeaders: string[] = [];
  headers.forEach((h, c) => {
    if (parts[c] === 1) {
      outHeaders.push(h);
      return;
    }
    for (let k = 1; k <= parts[c]; k++) {
      outHeaders.push(`${h} (part ${k})`);
    }
  });
  const outRows = rows.map((r) => {
    const out: unknown[] = [];
    headers.forEach((_, c) => {
      const v = r[c];
      const pieces = parts[c] > 1 && typeof v === 'string' ? splitList(v, limit) : [v];
      for (let k = 0; k < parts[c]; k++) {
        out.push(k < pieces.length ? pieces[k] : '');
      }
    });
    return out;
  });
  return { headers: outHeaders, rows: outRows };
}

function userType(p: IDirectoryObject): string {
  if (p.type === 'group') {
    return 'Group';
  }
  if (p.type === 'servicePrincipal') {
    return 'App';
  }
  return (p.userType || '').toLowerCase() === 'guest' ? 'Guest' : 'Member';
}

function sourceText(a: ISiteAccess | undefined): string {
  if (!a) {
    return '';
  }
  return a.source === 'm365' ? 'Microsoft 365 group' : 'SharePoint groups';
}

export function siteGroupRows(
  sites: ISiteRow[],
  groups: { [id: string]: IGroupSummary },
  accessOf: (s: ISiteRow) => ISiteAccess | undefined,
  layout: ExportLayout,
  format: PeopleFormat = 'name'
): unknown[][] {
  const rows: unknown[][] = [];
  const peopleCell = format === 'email' ? emailsText : peopleText;
  sites.forEach((s) => {
    const g = s.groupId ? groups[s.groupId] : undefined;
    const a = accessOf(s);
    const type = siteType(s.template, s.groupConnected);
    const notes: string[] = [];
    if (!s.groupId && s.relatedGroupId) {
      notes.push('Teams channel site: membership is the channel\u2019s');
    }
    if (!a) {
      notes.push('Not read (export stopped early)');
    } else if (a.error) {
      notes.push(a.error);
    } else if (a.truncated) {
      notes.push('Very large group: list truncated');
    }
    if (a && a.note) {
      notes.push(a.note);
    }
    if (a && a.adminsError) {
      notes.push(a.adminsError);
    }
    if (layout === 'site') {
      rows.push([
        s.url,
        s.title,
        type,
        sourceText(a),
        s.groupId ? 'Yes' : 'No',
        g ? g.displayName : '',
        g ? g.mail : '',
        g ? g.visibility : '',
        g ? (g.isTeam ? 'Yes' : 'No') : '',
        a && !a.error ? a.owners.length : '',
        a ? peopleCell(a.owners) : '',
        a && !a.error ? a.members.length : '',
        a ? peopleCell(a.members) : '',
        a && !a.error && a.source === 'sharepoint' ? a.visitors.length : '',
        a ? peopleCell(a.visitors) : '',
        a && a.admins ? peopleCell(a.admins) : '',
        notes.join('. ')
      ]);
      return;
    }
    if (!a || a.error) {
      rows.push([s.url, s.title, sourceText(a), g ? g.displayName : '', '', '', '', notes.join('. ')]);
      return;
    }
    const groupName = (role: 'owners' | 'members' | 'visitors'): string =>
      a.source === 'm365' ? (g ? g.displayName : 'Microsoft 365 group') : (role === 'owners' ? a.ownerGroup : role === 'members' ? a.memberGroup : a.visitorGroup) || '';
    const add = (people: IDirectoryObject[], role: string, group: string): void =>
      people.forEach((p) => rows.push([s.url, s.title, sourceText(a), group, role, oneLine(p.displayName), oneLine(p.mail || p.userPrincipalName || ''), userType(p)]));
    add(a.owners, 'Owner', groupName('owners'));
    add(a.members, 'Member', groupName('members'));
    add(a.visitors, 'Visitor', groupName('visitors'));
    add(a.admins || [], 'Site collection admin', '');
    if (!a.owners.length && !a.members.length && !a.visitors.length && !(a.admins || []).length) {
      rows.push([s.url, s.title, sourceText(a), '', 'No owners or members', '', '', notes.join('. ')]);
    }
  });
  return rows;
}
