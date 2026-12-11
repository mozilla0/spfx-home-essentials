/* eslint-disable @rushstack/no-new-null -- Die Timer-API v1 liefert «running: null», wenn kein Timer läuft. */
import { AadHttpClient, HttpClient, type HttpClientResponse } from '@microsoft/sp-http';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import { pad2 } from '../../../common/dates';

/*
 * Timer API v1 – kleiner, offener Vertrag, den jedes Zeiterfassungssystem anbieten kann.
 * Spezifikation: docs/timer-api-v1.openapi.yaml
 */

export interface ITask {
  id: string;
  name: string;
}

export interface IProject {
  id: string;
  name: string;
  customer?: string;
  tasks?: ITask[];
}

export interface IRunningTimer {
  id: string;
  startedAt: string;
  projectId: string;
  projectName: string;
  taskId?: string;
  taskName?: string;
  description?: string;
}

export interface ITimerState {
  running: IRunningTimer | null;
  todayMinutes: number;
}

export interface IEntry {
  id: string;
  projectName: string;
  taskName?: string;
  description?: string;
  minutes: number;
}

export interface IStartRequest {
  projectId: string;
  taskId?: string;
  description?: string;
}

export interface ITimeApi {
  getState(): Promise<ITimerState>;
  getProjects(): Promise<IProject[]>;
  getEntries(date: string): Promise<IEntry[]>;
  start(request: IStartRequest): Promise<ITimerState>;
  stop(): Promise<ITimerState>;
}

export class TimeApiError extends Error {
  public constructor(message: string, public readonly status: number) {
    super(message);
  }
}

export type AuthMode = 'aad' | 'none';

/** Ruft eine Timer-API v1 auf, mit Entra-ID-Token (AadHttpClient) oder ohne Authentifizierung. */
export class RestTimeApi implements ITimeApi {
  private readonly _base: string;
  private _aad: Promise<AadHttpClient> | undefined;

  public constructor(
    private readonly _context: WebPartContext,
    baseUrl: string,
    private readonly _authMode: AuthMode,
    private readonly _resource: string
  ) {
    this._base = baseUrl.replace(/\/+$/, '');
  }

  public getState(): Promise<ITimerState> {
    return this._request<ITimerState>('GET', '/v1/timer');
  }

  public getProjects(): Promise<IProject[]> {
    return this._request<IProject[]>('GET', '/v1/projects');
  }

  public getEntries(date: string): Promise<IEntry[]> {
    return this._request<IEntry[]>('GET', `/v1/entries?date=${encodeURIComponent(date)}`);
  }

  public start(request: IStartRequest): Promise<ITimerState> {
    return this._request<ITimerState>('POST', '/v1/timer/start', request);
  }

  public stop(): Promise<ITimerState> {
    return this._request<ITimerState>('POST', '/v1/timer/stop', {});
  }

  private async _request<T>(method: 'GET' | 'POST', path: string, body?: unknown): Promise<T> {
    const url = `${this._base}${path}`;
    const options = {
      method,
      headers: { Accept: 'application/json', 'Content-Type': 'application/json' },
      body: body === undefined ? undefined : JSON.stringify(body)
    };
    let response: HttpClientResponse;
    if (this._authMode === 'aad') {
      if (!this._aad) {
        this._aad = this._context.aadHttpClientFactory.getClient(this._resource);
      }
      const client = await this._aad;
      response = await client.fetch(url, AadHttpClient.configurations.v1, options);
    } else {
      response = await this._context.httpClient.fetch(url, HttpClient.configurations.v1, options);
    }
    if (!response.ok) {
      throw new TimeApiError(`${method} ${path} → ${response.status}`, response.status);
    }
    return (await response.json()) as T;
  }
}

/** Demo-Modus ohne Backend (Daten nur im Browser), damit das Webpart sofort ausprobiert werden kann. */
export class DemoTimeApi implements ITimeApi {
  private readonly _key = 'hx-timer-demo';
  private readonly _projects: IProject[] = [
    {
      id: 'p1',
      name: 'Interne Projekte',
      tasks: [
        { id: 't1', name: 'Administration' },
        { id: 't2', name: 'Weiterbildung' }
      ]
    },
    {
      id: 'p2',
      name: 'Kundenprojekt Beispiel AG',
      customer: 'Beispiel AG',
      tasks: [
        { id: 't3', name: 'Konzept' },
        { id: 't4', name: 'Umsetzung' },
        { id: 't5', name: 'Support' }
      ]
    }
  ];

  public async getState(): Promise<ITimerState> {
    const data = this._load();
    return { running: data.running, todayMinutes: this._todayMinutes(data) };
  }

  public async getProjects(): Promise<IProject[]> {
    return this._projects;
  }

  public async getEntries(date: string): Promise<IEntry[]> {
    return this._load().entries.filter((e) => e.date === date);
  }

  public async start(request: IStartRequest): Promise<ITimerState> {
    const data = this._load();
    if (data.running) {
      this._finish(data);
    }
    const project = this._projects.find((p) => p.id === request.projectId);
    const task = project?.tasks?.find((t) => t.id === request.taskId);
    data.running = {
      id: String(Date.now()),
      startedAt: new Date().toISOString(),
      projectId: request.projectId,
      projectName: project?.name || '',
      taskId: task?.id,
      taskName: task?.name,
      description: request.description
    };
    this._save(data);
    return this.getState();
  }

  public async stop(): Promise<ITimerState> {
    const data = this._load();
    this._finish(data);
    this._save(data);
    return this.getState();
  }

  private _finish(data: IDemoData): void {
    if (!data.running) {
      return;
    }
    const minutes = Math.max(1, Math.round((Date.now() - new Date(data.running.startedAt).getTime()) / 60000));
    data.entries.unshift({
      id: data.running.id,
      date: localDate(new Date()),
      projectName: data.running.projectName,
      taskName: data.running.taskName,
      description: data.running.description,
      minutes
    });
    data.running = null;
  }

  private _todayMinutes(data: IDemoData): number {
    const today = localDate(new Date());
    return data.entries.filter((e) => e.date === today).reduce((sum, e) => sum + e.minutes, 0);
  }

  private _load(): IDemoData {
    try {
      const raw = window.localStorage.getItem(this._key);
      if (raw) {
        return JSON.parse(raw) as IDemoData;
      }
    } catch {
      // ohne Speicher: leerer Zustand
    }
    return { running: null, entries: [] };
  }

  private _save(data: IDemoData): void {
    try {
      window.localStorage.setItem(this._key, JSON.stringify({ ...data, entries: data.entries.slice(0, 50) }));
    } catch {
      // ignorieren
    }
  }
}

interface IDemoData {
  running: IRunningTimer | null;
  entries: Array<IEntry & { date: string }>;
}

export function localDate(date: Date): string {
  return `${date.getFullYear()}-${pad2(date.getMonth() + 1)}-${pad2(date.getDate())}`;
}
