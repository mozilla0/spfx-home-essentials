import * as React from 'react';
import { Icon } from '@fluentui/react/lib/Icon';
import * as strings from 'TimeTrackerWebPartStrings';
import common from '../../../common/Common.module.scss';
import styles from './TimeTracker.module.scss';
import { Card, Loading } from '../../../common/Card';
import { pad2 } from '../../../common/dates';
import { type IEntry, type IProject, type ITimeApi, type ITimerState, TimeApiError, localDate } from '../services/TimeApi';

export interface ITimeTrackerProps {
  title: string;
  boxed: boolean;
  showEntries: boolean;
  appName: string;
  appUrl: string;
  isDemo: boolean;
  api: ITimeApi;
}

function formatDuration(totalSeconds: number): string {
  const s = Math.max(0, Math.floor(totalSeconds));
  const h = Math.floor(s / 3600);
  const m = Math.floor((s % 3600) / 60);
  const sec = s % 60;
  return `${pad2(h)}:${pad2(m)}:${pad2(sec)}`;
}

function formatMinutes(minutes: number): string {
  const h = Math.floor(minutes / 60);
  const m = minutes % 60;
  return h > 0 ? `${h} h ${pad2(m)} min` : `${m} min`;
}

function errorText(error: unknown): string {
  if (error instanceof TimeApiError) {
    if (error.status === 401 || error.status === 403) {
      return strings.ErrorAuth;
    }
    if (error.status === 409) {
      return strings.ErrorConflict;
    }
  }
  return strings.ErrorGeneric;
}

const TimeTracker: React.FC<ITimeTrackerProps> = ({ title, boxed, showEntries, appName, appUrl, isDemo, api }) => {
  const [state, setState] = React.useState<ITimerState | undefined>();
  const [projects, setProjects] = React.useState<IProject[]>([]);
  const [entries, setEntries] = React.useState<IEntry[]>([]);
  const [projectId, setProjectId] = React.useState('');
  const [taskId, setTaskId] = React.useState('');
  const [description, setDescription] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState<string | undefined>();
  const [tick, setTick] = React.useState(Date.now());
  const ids = React.useMemo(() => Math.random().toString(36).slice(2, 8), []);

  const refresh = React.useCallback(async (): Promise<void> => {
    try {
      const [next, list] = await Promise.all([
        api.getState(),
        showEntries ? api.getEntries(localDate(new Date())).catch(() => []) : Promise.resolve([])
      ]);
      setState(next);
      setEntries(list);
      setError(undefined);
    } catch (e) {
      setError(errorText(e));
    }
  }, [api, showEntries]);

  // Erstes Laden, danach alle 60 s und beim Zurückkehren in den Tab abgleichen
  // (z. B. wenn der Timer in der Zeiterfassung selbst gestoppt wurde)
  React.useEffect(() => {
    refresh().catch(() => undefined);
    api
      .getProjects()
      .then((list) => {
        setProjects(list);
        if (list.length > 0) {
          setProjectId((current) => current || list[0].id);
        }
      })
      .catch((e) => setError(errorText(e)));
    const poll = window.setInterval(() => refresh().catch(() => undefined), 60000);
    const onVisible = (): void => {
      if (document.visibilityState === 'visible') {
        refresh().catch(() => undefined);
      }
    };
    document.addEventListener('visibilitychange', onVisible);
    return () => {
      window.clearInterval(poll);
      document.removeEventListener('visibilitychange', onVisible);
    };
  }, [api, refresh]);

  const running = state?.running || null;

  // Sekundenanzeige nur, solange ein Timer läuft
  React.useEffect(() => {
    if (!running) {
      return undefined;
    }
    const timer = window.setInterval(() => setTick(Date.now()), 1000);
    return () => window.clearInterval(timer);
  }, [running]);

  const project = projects.find((p) => p.id === projectId);
  const tasks = project?.tasks || [];

  const onStart = async (event: React.FormEvent): Promise<void> => {
    event.preventDefault();
    if (!projectId || busy) {
      return;
    }
    setBusy(true);
    try {
      setState(await api.start({ projectId, taskId: taskId || undefined, description: description.trim() || undefined }));
      setDescription('');
      setError(undefined);
    } catch (e) {
      setError(errorText(e));
    } finally {
      setBusy(false);
    }
  };

  const onStop = async (): Promise<void> => {
    if (busy) {
      return;
    }
    setBusy(true);
    try {
      setState(await api.stop());
      setError(undefined);
      await refresh();
    } catch (e) {
      setError(errorText(e));
    } finally {
      setBusy(false);
    }
  };

  const elapsed = running ? (tick - new Date(running.startedAt).getTime()) / 1000 : 0;
  const headerLink = appUrl ? { text: `${strings.OpenIn} ${appName || strings.DefaultAppName}`, url: appUrl } : undefined;

  return (
    <Card title={title} boxed={boxed} headerLink={headerLink}>
      {isDemo && <p className={styles.demo}>{strings.DemoNotice}</p>}
      {!state && !error && <Loading label={strings.Loading} />}
      {error && (
        <p className={common.error} role="alert">
          {error}
        </p>
      )}

      {state && running && (
        <div className={styles.running}>
          <div className={styles.clock} aria-live="off">
            <span className={styles.dot} aria-hidden="true" />
            <span className={styles.time}>{formatDuration(elapsed)}</span>
          </div>
          <div className={styles.runningInfo}>
            <span className={common.rowTitle}>
              {running.projectName}
              {running.taskName ? ` · ${running.taskName}` : ''}
            </span>
            {running.description && <span className={common.rowMeta}>{running.description}</span>}
          </div>
          <button type="button" className={`${common.button} ${styles.stop}`} onClick={onStop} disabled={busy}>
            <Icon iconName="CircleStopSolid" aria-hidden="true" />
            {strings.Stop}
          </button>
        </div>
      )}

      {state && !running && (
        <form className={styles.form} onSubmit={onStart}>
          <div className={styles.field}>
            <label htmlFor={`p-${ids}`}>{strings.Project}</label>
            <select
              id={`p-${ids}`}
              value={projectId}
              onChange={(e) => {
                setProjectId(e.target.value);
                setTaskId('');
              }}
            >
              {projects.map((p) => (
                <option key={p.id} value={p.id}>
                  {p.customer ? `${p.customer} – ${p.name}` : p.name}
                </option>
              ))}
            </select>
          </div>
          {tasks.length > 0 && (
            <div className={styles.field}>
              <label htmlFor={`t-${ids}`}>{strings.Task}</label>
              <select id={`t-${ids}`} value={taskId} onChange={(e) => setTaskId(e.target.value)}>
                <option value="">{strings.NoTask}</option>
                {tasks.map((t) => (
                  <option key={t.id} value={t.id}>
                    {t.name}
                  </option>
                ))}
              </select>
            </div>
          )}
          <div className={`${styles.field} ${styles.wide}`}>
            <label htmlFor={`d-${ids}`}>{strings.Description}</label>
            <input
              id={`d-${ids}`}
              type="text"
              value={description}
              maxLength={500}
              placeholder={strings.DescriptionPlaceholder}
              onChange={(e) => setDescription(e.target.value)}
            />
          </div>
          <button type="submit" className={`${common.button} ${styles.start}`} disabled={busy || !projectId}>
            <Icon iconName="Play" aria-hidden="true" />
            {strings.Start}
          </button>
        </form>
      )}

      {state && (
        <p className={styles.total}>
          {strings.Today}: <strong>{formatMinutes(state.todayMinutes + (running ? Math.floor(elapsed / 60) : 0))}</strong>
        </p>
      )}

      {showEntries && entries.length > 0 && (
        <ul className={common.list}>
          {entries.map((entry) => (
            <li key={entry.id} className={common.row}>
              <span className={common.rowMain}>
                <span className={common.rowTitle}>
                  {entry.projectName}
                  {entry.taskName ? ` · ${entry.taskName}` : ''}
                </span>
                {entry.description && <span className={common.rowMeta}>{entry.description}</span>}
              </span>
              <span className={styles.minutes}>{formatMinutes(entry.minutes)}</span>
            </li>
          ))}
        </ul>
      )}
    </Card>
  );
};

export default TimeTracker;
