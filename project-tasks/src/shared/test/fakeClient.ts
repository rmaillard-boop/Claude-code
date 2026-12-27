import type { SPHttpClient } from '@microsoft/sp-http';

export interface ICall {
  method: string;
  /** Decoded, and relative to the site. */
  url: string;
  headers: Record<string, string>;
  body?: Record<string, unknown>;
}

export interface IReply {
  status?: number;
  etag?: string;
  json?: unknown;
}

export const WEB: string = 'https://contoso.example';
const PACIFIC: IReply = { json: { Information: { Bias: 480, DaylightBias: -60 } } };

export function fakeClient(reply: (call: ICall) => IReply): { client: SPHttpClient; calls: ICall[] } {
  const calls: ICall[] = [];
  type Send = (url: string, configuration: unknown, options: { headers: Record<string, string>; body?: string }) => Promise<unknown>;
  const send = (method: string): Send => async (url, _, options) => {
    const call: ICall = {
      method,
      url: decodeURIComponent(url).replace(`${WEB}/_api/web/`, ''),
      headers: options.headers,
      body: options.body ? JSON.parse(options.body) : undefined
    };
    const isTimeZone: boolean = url.endsWith('/TimeZone');
    if (!isTimeZone) calls.push(call);
    const { status = 200, etag, json = {} } = isTimeZone ? PACIFIC : reply(call);
    return {
      ok: status < 400,
      status,
      headers: { get: (name: string) => name === 'ETag' ? etag : undefined },
      json: async () => json
    };
  };
  return { client: { get: send('GET'), post: send('POST') } as unknown as SPHttpClient, calls };
}
