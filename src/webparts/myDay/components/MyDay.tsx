import * as React from 'react';
import type { MSGraphClientV3 } from '@microsoft/sp-http';
import { Icon } from '@fluentui/react/lib/Icon';
import * as strings from 'MyDayWebPartStrings';
import styles from './MyDay.module.scss';
import common from '../../../common/Common.module.scss';
import { Card, Loading } from '../../../common/Card';
import { GraphError } from '../../../common/graph';
import { daysBetween, formatShortDate, formatTime, relativeDayLabel, startOfDay } from '../../../common/dates';
import {
  type ICalendarItem,
  type ITaskItem,
  loadEvents,
  loadPlannerTasks,
  loadTodoTasks,
  sortTasks
} from '../services/MyDayService';

export interface IMyDayProps {
  title: string;
  showCalendar: boolean;
  showTasks: boolean;
  includePlanner: boolean;
  includeTodo: boolean;
  daysAhead: number;
  maxEvents: number;
  maxTasks: number;
  boxed: boolean;
  locale: string;
  getClient: () => Promise<MSGraphClientV3>;
}

interface ISectionState<T> {
  loading: boolean;
  error?: string;
  items: T[];
}

const barClass: Record<string, string> = {
  free: styles.bar_free,
  workingElsewhere: styles.bar_workingElsewhere,
  tentative: styles.bar_tentative,
  oof: styles.bar_oof
};

const dayLabels = { today: strings.Today, tomorrow: strings.Tomorrow, yesterday: strings.Yesterday };

function errorText(error: unknown): string {
  return error instanceof GraphError && (error.status === 401 || error.status === 403)
    ? strings.ErrorPermission
    : strings.ErrorGeneric;
}

const EventRow: React.FC<{ item: ICalendarItem; locale: string; now: Date }> = ({ item, locale, now }) => {
  const isRunning = !item.isAllDay && item.start <= now && item.end > now;
  const isOver = !item.isAllDay && item.end <= now;
  const time = item.isAllDay ? strings.AllDay : formatTime(item.start, locale);
  const meta = [
    item.isAllDay ? '' : `${formatTime(item.start, locale)}–${formatTime(item.end, locale)}`,
    item.joinUrl ? strings.OnlineMeeting : item.location
  ]
    .filter(Boolean)
    .join(' · ');

  return (
    <li className={`${common.row} ${isOver ? styles.past : ''}`}>
      <span className={styles.time}>{time}</span>
      <span className={`${styles.bar} ${barClass[item.showAs] || ''}`} aria-hidden="true" />
      <span className={common.rowMain}>
        {item.webLink ? (
          <a className={common.rowTitle} href={item.webLink} target="_blank" rel="noopener noreferrer">
            {item.subject || strings.NoSubject}
          </a>
        ) : (
          <span className={common.rowTitle}>{item.subject || strings.NoSubject}</span>
        )}
        {meta && <span className={common.rowMeta}>{meta}</span>}
      </span>
      {item.joinUrl && !isOver && (
        <a
          className={`${common.button} ${isRunning ? '' : common.buttonSecondary}`}
          href={item.joinUrl}
          target="_blank"
          rel="noopener noreferrer"
          aria-label={`${strings.Join}: ${item.subject}`}
        >
          {strings.Join}
        </a>
      )}
    </li>
  );
};

const TaskRow: React.FC<{ item: ITaskItem; locale: string; now: Date }> = ({ item, locale, now }) => {
  let dueText = '';
  let overdue = false;
  if (item.due) {
    const diff = daysBetween(now, item.due);
    overdue = diff < 0;
    dueText = overdue
      ? strings.Overdue
      : diff === 0
        ? strings.DueToday
        : `${strings.DuePrefix} ${diff === 1 ? strings.Tomorrow.toLowerCase() : formatShortDate(item.due, locale)}`;
  }
  const source = item.source === 'planner' ? `Planner · ${item.container}` : `To Do · ${item.container}`;

  return (
    <li className={common.row}>
      <Icon
        iconName={item.important ? 'Important' : 'CircleRing'}
        className={`${styles.taskIcon} ${item.important ? styles.important : ''}`}
        aria-hidden="true"
      />
      <span className={common.rowMain}>
        <a className={common.rowTitle} href={item.url} target="_blank" rel="noopener noreferrer">
          {item.title}
        </a>
        <span className={common.rowMeta}>
          {dueText && <span className={overdue ? styles.overdue : undefined}>{dueText} · </span>}
          {source}
        </span>
      </span>
    </li>
  );
};

const MyDay: React.FC<IMyDayProps> = (props) => {
  const [events, setEvents] = React.useState<ISectionState<ICalendarItem>>({ loading: true, items: [] });
  const [tasks, setTasks] = React.useState<ISectionState<ITaskItem>>({ loading: true, items: [] });
  const [now, setNow] = React.useState(new Date());

  // Minütlich aktualisieren, damit «Beitreten» und vergangene Termine stimmen
  React.useEffect(() => {
    const timer = window.setInterval(() => setNow(new Date()), 60000);
    return () => window.clearInterval(timer);
  }, []);

  React.useEffect(() => {
    let cancelled = false;
    const run = async (): Promise<void> => {
      const client = await props.getClient();
      if (props.showCalendar) {
        loadEvents(client, props.daysAhead, props.maxEvents)
          .then((items) => !cancelled && setEvents({ loading: false, items }))
          .catch((e) => !cancelled && setEvents({ loading: false, items: [], error: errorText(e) }));
      }
      if (props.showTasks) {
        const loaders: Array<Promise<ITaskItem[]>> = [];
        if (props.includePlanner) {
          loaders.push(loadPlannerTasks(client));
        }
        if (props.includeTodo) {
          loaders.push(loadTodoTasks(client));
        }
        const items: ITaskItem[] = [];
        let failure: unknown;
        await Promise.all(
          loaders.map((loader) =>
            loader.then(
              (result) => {
                items.push(...result);
              },
              (reason: unknown) => {
                failure = reason;
              }
            )
          )
        );
        if (cancelled) {
          return;
        }
        setTasks({
          loading: false,
          items: sortTasks(items).slice(0, props.maxTasks),
          error: failure && items.length === 0 ? errorText(failure) : undefined
        });
      }
    };
    run().catch(() => {
      if (!cancelled) {
        setEvents({ loading: false, items: [], error: strings.ErrorGeneric });
        setTasks({ loading: false, items: [], error: strings.ErrorGeneric });
      }
    });
    return () => {
      cancelled = true;
    };
  }, [props.showCalendar, props.showTasks, props.includePlanner, props.includeTodo, props.daysAhead, props.maxEvents, props.maxTasks]);

  // Termine nach Tag gruppieren (nur wenn mehr als heute angezeigt wird)
  const groups: Array<{ label: string; items: ICalendarItem[] }> = [];
  events.items.forEach((item) => {
    const label = relativeDayLabel(startOfDay(item.start), now, props.locale, dayLabels);
    const last = groups[groups.length - 1];
    if (last && last.label === label) {
      last.items.push(item);
    } else {
      groups.push({ label, items: [item] });
    }
  });

  return (
    <Card title={props.title} boxed={props.boxed}>
      <div className={styles.columns}>
        {props.showCalendar && (
          <div className={styles.column}>
            <div className={common.header}>
              <h3 className={styles.subTitle}>{props.daysAhead === 0 ? strings.CalendarToday : strings.Calendar}</h3>
              <a className={common.headerLink} href="https://outlook.office.com/calendar/" target="_blank" rel="noopener noreferrer">
                {strings.OpenCalendar}
              </a>
            </div>
            {events.loading && <Loading label={strings.Loading} />}
            {events.error && <p className={common.error}>{events.error}</p>}
            {!events.loading && !events.error && events.items.length === 0 && (
              <p className={common.message}>{strings.NoEvents}</p>
            )}
            {groups.map((group) => (
              <div key={group.label}>
                {props.daysAhead > 0 && <p className={common.sectionLabel}>{group.label}</p>}
                <ul className={common.list}>
                  {group.items.map((item) => (
                    <EventRow key={item.id} item={item} locale={props.locale} now={now} />
                  ))}
                </ul>
              </div>
            ))}
          </div>
        )}
        {props.showTasks && (
          <div className={styles.column}>
            <div className={common.header}>
              <h3 className={styles.subTitle}>{strings.Tasks}</h3>
              <a className={common.headerLink} href="https://to-do.office.com/tasks/" target="_blank" rel="noopener noreferrer">
                {strings.OpenTasks}
              </a>
            </div>
            {tasks.loading && <Loading label={strings.Loading} />}
            {tasks.error && <p className={common.error}>{tasks.error}</p>}
            {!tasks.loading && !tasks.error && tasks.items.length === 0 && (
              <p className={common.message}>{strings.NoTasks}</p>
            )}
            <ul className={common.list}>
              {tasks.items.map((item) => (
                <TaskRow key={`${item.source}-${item.id}`} item={item} locale={props.locale} now={now} />
              ))}
            </ul>
          </div>
        )}
      </div>
    </Card>
  );
};

export default MyDay;
