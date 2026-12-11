import type { MSGraphClientV3 } from '@microsoft/sp-http';

export interface IGraphCollection<T> {
  value: T[];
  '@odata.nextLink'?: string;
}

export interface IBatchResult<T> {
  status: number;
  body: T | undefined;
}

interface IBatchResponseItem<T> {
  id: string;
  status: number;
  body?: T;
}

/** Fehler mit HTTP-Status, damit die Oberfläche z. B. fehlende Berechtigungen erkennen kann. */
export class GraphError extends Error {
  public constructor(message: string, public readonly status: number | undefined) {
    super(message);
  }
}

function toGraphError(error: unknown): GraphError {
  const e = error as { statusCode?: number; message?: string };
  return new GraphError(e?.message || 'Microsoft Graph request failed', e?.statusCode);
}

export async function graphGet<T>(
  client: MSGraphClientV3,
  url: string,
  headers?: Record<string, string>
): Promise<T> {
  try {
    let request = client.api(url).version('v1.0');
    if (headers) {
      Object.keys(headers).forEach((key) => {
        request = request.header(key, headers[key]);
      });
    }
    return (await request.get()) as T;
  } catch (error) {
    throw toGraphError(error);
  }
}

/** Liest alle Seiten einer Collection, höchstens bis `max` Einträge. */
export async function graphGetAll<T>(
  client: MSGraphClientV3,
  url: string,
  max: number,
  headers?: Record<string, string>
): Promise<T[]> {
  const items: T[] = [];
  let next: string | undefined = url;
  while (next && items.length < max) {
    const page: IGraphCollection<T> = await graphGet<IGraphCollection<T>>(client, next, headers);
    items.push(...page.value);
    next = page['@odata.nextLink'];
  }
  return items.slice(0, max);
}

/**
 * Führt GET-Anfragen über JSON-Batching aus (20 pro Batch, begrenzt parallel).
 * Die Reihenfolge der Ergebnisse entspricht der Reihenfolge der URLs.
 */
export async function graphBatchGet<T>(
  client: MSGraphClientV3,
  urls: string[],
  parallel: number = 3
): Promise<Array<IBatchResult<T>>> {
  const results: Array<IBatchResult<T>> = urls.map(() => ({ status: 0, body: undefined }));
  const chunks: number[][] = [];
  for (let i = 0; i < urls.length; i += 20) {
    chunks.push(urls.slice(i, i + 20).map((_, j) => i + j));
  }

  const runChunk = async (indexes: number[]): Promise<void> => {
    const requests = indexes.map((index) => ({ id: String(index), method: 'GET', url: urls[index] }));
    try {
      const response = (await client.api('/$batch').version('v1.0').post({ requests })) as {
        responses: Array<IBatchResponseItem<T>>;
      };
      response.responses.forEach((item) => {
        results[Number(item.id)] = { status: item.status, body: item.body };
      });
    } catch (error) {
      const status = toGraphError(error).status || 500;
      indexes.forEach((index) => {
        results[index] = { status, body: undefined };
      });
    }
  };

  let cursor = 0;
  const worker = async (): Promise<void> => {
    while (cursor < chunks.length) {
      const chunk = chunks[cursor++];
      await runChunk(chunk);
    }
  };
  const workers: Array<Promise<void>> = [];
  for (let w = 0; w < Math.min(parallel, chunks.length); w++) {
    workers.push(worker());
  }
  await Promise.all(workers);
  return results;
}

/** Kleiner Cache im localStorage; ist der Speicher gesperrt, wird ohne Cache gearbeitet. */
export function readCache<T>(key: string, maxAgeMinutes: number): T | undefined {
  try {
    const raw = window.localStorage.getItem(key);
    if (!raw) {
      return undefined;
    }
    const parsed = JSON.parse(raw) as { at: number; data: T };
    if (Date.now() - parsed.at > maxAgeMinutes * 60000) {
      return undefined;
    }
    return parsed.data;
  } catch {
    return undefined;
  }
}

export function writeCache<T>(key: string, data: T): void {
  try {
    window.localStorage.setItem(key, JSON.stringify({ at: Date.now(), data }));
  } catch {
    // Speicher voll oder gesperrt: kein Cache
  }
}
