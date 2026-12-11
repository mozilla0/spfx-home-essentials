/* eslint-disable @rushstack/no-new-null -- Microsoft Graph liefert für fehlende Werte null. */
import type { MSGraphClientV3 } from '@microsoft/sp-http';
import { graphBatchGet, graphGet, graphGetAll } from '../../../common/graph';
import { addDays, parseDateOnly, parseGraphUtc, startOfDay } from '../../../common/dates';

export interface ICalendarItem {
  id: string;
  subject: string;
  start: Date;
  end: Date;
  isAllDay: boolean;
  location: string;
  joinUrl?: string;
  webLink?: string;
  showAs: string;
}

export interface ITaskItem {
  id: string;
  title: string;
  due?: Date;
  source: 'planner' | 'todo';
  container: string;
  important: boolean;
  url: string;
}

interface IGraphEvent {
  id: string;
  subject?: string;
  isAllDay: boolean;
  isCancelled: boolean;
  showAs?: string;
  start: { dateTime: string };
  end: { dateTime: string };
  location?: { displayName?: string };
  onlineMeeting?: { joinUrl?: string } | null;
  webLink?: string;
}

interface IPlannerTask {
  id: string;
  title: string;
  planId: string;
  percentComplete: number;
  dueDateTime?: string | null;
  priority?: number;
}

interface ITodoList {
  id: string;
  displayName: string;
  wellknownListName?: string;
}

interface ITodoTask {
  id: string;
  title: string;
  status: string;
  importance?: string;
  dueDateTime?: { dateTime: string } | null;
}

export async function loadEvents(client: MSGraphClientV3, daysAhead: number, max: number): Promise<ICalendarItem[]> {
  const from = startOfDay(new Date());
  const to = addDays(from, daysAhead + 1);
  const url =
    `/me/calendarView?startDateTime=${from.toISOString()}&endDateTime=${to.toISOString()}` +
    '&$select=id,subject,isAllDay,isCancelled,showAs,start,end,location,onlineMeeting,webLink' +
    `&$orderby=start/dateTime&$top=${Math.min(max * 2, 100)}`;
  const events = await graphGetAll<IGraphEvent>(client, url, max * 2);

  return events
    .filter((e) => !e.isCancelled)
    .map((e) => {
      // Ganztägige Termine sind in Graph als Mitternacht–Mitternacht gespeichert: Datum lokal lesen
      const start = e.isAllDay ? parseDateOnly(e.start.dateTime) : parseGraphUtc(e.start.dateTime);
      const end = e.isAllDay ? parseDateOnly(e.end.dateTime) : parseGraphUtc(e.end.dateTime);
      return {
        id: e.id,
        subject: e.subject || '',
        start: start || from,
        end: end || from,
        isAllDay: e.isAllDay,
        location: e.location?.displayName || '',
        joinUrl: e.onlineMeeting?.joinUrl,
        webLink: e.webLink,
        showAs: e.showAs || 'busy'
      };
    })
    .slice(0, max);
}

export async function loadPlannerTasks(client: MSGraphClientV3): Promise<ITaskItem[]> {
  const tasks = (await graphGetAll<IPlannerTask>(client, '/me/planner/tasks', 400)).filter(
    (t) => t.percentComplete < 100
  );
  const planIds = Array.from(new Set(tasks.map((t) => t.planId)));
  const plans = await graphBatchGet<{ id: string; title: string }>(
    client,
    planIds.map((id) => `/planner/plans/${id}`)
  );
  const planTitles: Record<string, string> = {};
  plans.forEach((result, index) => {
    planTitles[planIds[index]] = result.status === 200 && result.body ? result.body.title : '';
  });

  return tasks.map((t) => ({
    id: t.id,
    title: t.title,
    due: parseGraphUtc(t.dueDateTime || undefined),
    source: 'planner',
    container: planTitles[t.planId] || 'Planner',
    important: t.priority !== undefined && t.priority <= 1,
    // To Do zeigt Planner-Aufgaben unter «Mir zugewiesen»; stabiler als Planner-Deep-Links
    url: 'https://to-do.office.com/tasks/assigned'
  }));
}

export async function loadTodoTasks(client: MSGraphClientV3): Promise<ITaskItem[]> {
  const lists = await graphGet<{ value: ITodoList[] }>(client, '/me/todo/lists?$top=100');
  const defaultList = lists.value.find((l) => l.wellknownListName === 'defaultList');
  if (!defaultList) {
    return [];
  }
  const tasks = await graphGetAll<ITodoTask>(
    client,
    `/me/todo/lists/${encodeURIComponent(defaultList.id)}/tasks?$filter=status ne 'completed'&$top=100`,
    200
  );
  return tasks.map((t) => ({
    id: t.id,
    title: t.title,
    due: parseDateOnly(t.dueDateTime?.dateTime),
    source: 'todo',
    container: defaultList.displayName,
    important: t.importance === 'high',
    url: `https://to-do.office.com/tasks/id/${encodeURIComponent(t.id)}/details`
  }));
}

/** Überfällige zuerst, dann nach Fälligkeit; ohne Datum zuletzt, wichtige vor den übrigen. */
export function sortTasks(tasks: ITaskItem[]): ITaskItem[] {
  return [...tasks].sort((a, b) => {
    const ad = a.due ? startOfDay(a.due).getTime() : Number.MAX_SAFE_INTEGER;
    const bd = b.due ? startOfDay(b.due).getTime() : Number.MAX_SAFE_INTEGER;
    if (ad !== bd) {
      return ad - bd;
    }
    if (a.important !== b.important) {
      return a.important ? -1 : 1;
    }
    return a.title.localeCompare(b.title);
  });
}
