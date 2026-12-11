/* eslint-disable @rushstack/no-new-null -- Microsoft Graph liefert für fehlende Werte null. */
import type { MSGraphClientV3 } from '@microsoft/sp-http';
import { graphBatchGet, graphGetAll, readCache, writeCache } from '../../../common/graph';
import { addDays, daysBetween, parseDateOnly, parseGraphUtc, startOfDay } from '../../../common/dates';

export type PeopleSource = 'tenant' | 'group';
export type JoinDateField = 'employeeHireDate' | 'createdDateTime';

export interface IPerson {
  id: string;
  displayName: string;
  jobTitle: string;
  department: string;
  account: string;
}

export interface INewJoiner extends IPerson {
  date: Date;
  upcoming: boolean;
}

export interface IBirthday extends IPerson {
  /** nächster Geburtstag (ohne Jahr anzeigen!) */
  date: Date;
}

interface IGraphUser {
  id: string;
  displayName?: string;
  jobTitle?: string | null;
  department?: string | null;
  mail?: string | null;
  userPrincipalName?: string;
  employeeHireDate?: string | null;
  createdDateTime?: string | null;
}

const SELECT = 'id,displayName,jobTitle,department,mail,userPrincipalName,employeeHireDate,createdDateTime';
const EVENTUAL = { ConsistencyLevel: 'eventual' };

function toPerson(u: IGraphUser): IPerson {
  return {
    id: u.id,
    displayName: u.displayName || '',
    jobTitle: u.jobTitle || '',
    department: u.department || '',
    account: u.userPrincipalName || u.mail || ''
  };
}

function baseUrl(source: PeopleSource, groupId: string): string {
  if (source === 'group') {
    const id = groupId.trim();
    if (!/^[0-9a-f-]{36}$/i.test(id)) {
      throw new Error('INVALID_GROUP');
    }
    return `/groups/${id}/transitiveMembers/microsoft.graph.user`;
  }
  return '/users';
}

/**
 * Neue Mitarbeitende werden serverseitig gefiltert (erweiterte Abfrage),
 * damit das auch in grossen Tenants schnell bleibt.
 */
export async function loadNewJoiners(
  client: MSGraphClientV3,
  source: PeopleSource,
  groupId: string,
  field: JoinDateField,
  daysBack: number,
  daysAhead: number,
  max: number
): Promise<INewJoiner[]> {
  const today = startOfDay(new Date());
  const from = addDays(today, -daysBack);
  const to = addDays(today, daysAhead + 1);
  const filter =
    `${field} ge ${from.toISOString()} and ${field} lt ${to.toISOString()}` +
    " and accountEnabled eq true and userType eq 'Member'";
  const url = `${baseUrl(source, groupId)}?$select=${SELECT}&$filter=${encodeURIComponent(filter)}&$count=true&$top=100`;
  const users = await graphGetAll<IGraphUser>(client, url, 200, EVENTUAL);

  return users
    .map((u) => {
      const raw = field === 'employeeHireDate' ? u.employeeHireDate : u.createdDateTime;
      const date = field === 'employeeHireDate' ? parseDateOnly(raw || undefined) : parseGraphUtc(raw || undefined);
      return date ? { ...toPerson(u), date, upcoming: daysBetween(today, date) > 0 } : undefined;
    })
    .filter((p): p is INewJoiner => !!p)
    .sort((a, b) => b.date.getTime() - a.date.getTime())
    .slice(0, max);
}

/**
 * Geburtstage stehen in Graph nur einzeln pro Benutzer zur Verfügung (Eigenschaft «birthday»,
 * aus dem SharePoint-Benutzerprofil). Deshalb: Benutzer auflisten, per $batch abfragen
 * und das Ergebnis für 12 Stunden im Browser zwischenspeichern.
 */
export async function loadBirthdays(
  client: MSGraphClientV3,
  source: PeopleSource,
  groupId: string,
  daysAhead: number,
  maxUsers: number,
  max: number
): Promise<IBirthday[]> {
  const cacheKey = `hx-birthdays:${source}:${groupId}:${maxUsers}`;
  type Cached = Array<IPerson & { md: string }>;
  const cached = readCache<Cached>(cacheKey, 12 * 60);
  const entries: Cached = cached || (await fetchBirthdays(client, source, groupId, maxUsers));
  if (!cached) {
    writeCache(cacheKey, entries);
  }

  const today = startOfDay(new Date());
  return entries
    .map((entry) => {
      const [month, day] = entry.md.split('-').map(Number);
      let next = nextOccurrence(today.getFullYear(), month, day);
      if (next < today) {
        next = nextOccurrence(today.getFullYear() + 1, month, day);
      }
      const person: IPerson = {
        id: entry.id,
        displayName: entry.displayName,
        jobTitle: entry.jobTitle,
        department: entry.department,
        account: entry.account
      };
      return { ...person, date: next };
    })
    .filter((b) => daysBetween(today, b.date) <= daysAhead)
    .sort((a, b) => a.date.getTime() - b.date.getTime() || a.displayName.localeCompare(b.displayName))
    .slice(0, max);
}

async function fetchBirthdays(
  client: MSGraphClientV3,
  source: PeopleSource,
  groupId: string,
  maxUsers: number
): Promise<Array<IPerson & { md: string }>> {
  const filter = "accountEnabled eq true and userType eq 'Member'";
  const users = await graphGetAll<IGraphUser>(
    client,
    `${baseUrl(source, groupId)}?$select=${SELECT}&$filter=${encodeURIComponent(filter)}&$count=true&$top=999`,
    maxUsers,
    EVENTUAL
  );
  const results = await graphBatchGet<{ birthday?: string }>(
    client,
    users.map((u) => `/users/${u.id}?$select=id,birthday`)
  );
  const found: Array<IPerson & { md: string }> = [];
  results.forEach((result, index) => {
    const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(result.body?.birthday || '');
    // «0001-01-01» = kein Geburtstag hinterlegt
    if (result.status === 200 && match && match[1] !== '0001') {
      found.push({ ...toPerson(users[index]), md: `${match[2]}-${match[3]}` });
    }
  });
  return found;
}

/** 29. Februar in Nicht-Schaltjahren am 28. Februar feiern. */
function nextOccurrence(year: number, month: number, day: number): Date {
  const date = new Date(year, month - 1, day);
  return date.getMonth() !== month - 1 ? new Date(year, month - 1, 28) : date;
}

export function teamsChatUrl(account: string, message?: string): string {
  const base = `https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(account)}`;
  return message ? `${base}&message=${encodeURIComponent(message)}` : base;
}
