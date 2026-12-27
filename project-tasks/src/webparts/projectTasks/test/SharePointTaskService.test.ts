jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }));

import type { SPHttpClient } from '@microsoft/sp-http';
import { TaskConflictError } from '../services/ITaskService';
import { SharePointTaskService } from '../services/SharePointTaskService';
import { makeTask } from './fakes';

interface ICall {
  method: string;
  url: string;
  headers: Record<string, string>;
  body?: Record<string, unknown>;
}

interface IReply {
  status?: number;
  etag?: string;
  json?: unknown;
}

const LIST: string = 'https://contoso.example/_api/web/lists(guid\'list-1\')';
const PACIFIC: IReply = { json: { Information: { Bias: 480, DaylightBias: -60 } } };

function setup(reply: (call: ICall) => IReply): { service: SharePointTaskService; calls: ICall[] } {
  const calls: ICall[] = [];
  type Send = (url: string, configuration: unknown, options: { headers: Record<string, string>; body?: string }) => Promise<unknown>;
  const send = (method: string): Send =>
    async (url, _, options) => {
      // The real client rejects a POST that has neither a content type nor a known OData version.
      if (method === 'POST' && !options.headers['Content-Type'] && !options.headers['odata-version']) {
        throw new Error('ISPHttpClientConfiguration.jsonRequest is enabled');
      }
      const call: ICall = { method, url, headers: options.headers, body: options.body ? JSON.parse(options.body) : undefined };
      calls.push(call);
      const { status = 200, etag, json = {} } = url.endsWith('/TimeZone') ? PACIFIC : reply(call);
      return {
        ok: status < 400,
        status,
        headers: { get: (name: string) => name === 'ETag' ? etag : undefined },
        json: async () => json
      };
    };
  const client = { get: send('GET'), post: send('POST') } as unknown as SPHttpClient;
  return { service: new SharePointTaskService(client, 'https://contoso.example', 'list-1'), calls };
}

const item = (values: Record<string, unknown> = {}): Record<string, unknown> => ({
  Id: 5, Title: 'Inspect', ProjectIDId: 21, ProjectID: { ProjectID: 'PRJ-1001' },
  AssignedToId: 7, AssignedTo: { EmployeeName: 'Kim Park' }, Status: 'Scheduled', ...values
});

describe('SharePointTaskService', () => {
  it('reads every page of items', async () => {
    const { service } = setup(({ url }) => {
      if (url === 'page-2') return { json: { value: [item({ Id: 6 })] } };
      if (url.includes('/items?')) return { json: { value: [item()], 'odata.nextLink': 'page-2' } };
      return { json: { EffectiveBasePermissions: { Low: '1' } } };
    });
    expect((await service.getTasks()).tasks.map(t => t.id)).toEqual([5, 6]);
  });

  it('reads permissions from the mask', async () => {
    const read = async (low: number): Promise<unknown> => (await setup(({ url }) => ({
      json: url.includes('/items?') ? { value: [] } : { EffectiveBasePermissions: { Low: String(low) } }
    })).service.getTasks()).permissions;
    expect(await read(0x1 + 0x2 + 0x4)).toEqual({ canAdd: true, canEdit: true, canDelete: false });
    expect(await read(0x1)).toEqual({ canAdd: false, canEdit: false, canDelete: false });
    expect(await read(4294705151)).toEqual({ canAdd: true, canEdit: true, canDelete: true });
  });

  it('keeps the calendar date for winter and summer midnights and for midday UTC values', async () => {
    const { service } = setup(() => ({
      etag: '"a,1"',
      json: item({ StartDate: '2026-12-18T08:00:00Z', DueDate: '2026-07-01T07:00:00Z', CompletedDate: '2026-12-18T12:00:00Z' })
    }));
    const { task } = await service.getTask(5);
    expect([task.startDate, task.dueDate, task.completedDate]).toEqual(['2026-12-18', '2026-07-01', '2026-12-18']);
  });

  it('creates with lookup IDs, zoneless dates and nulls for empty values', async () => {
    const { service, calls } = setup(() => ({ status: 201, json: { Id: 30 } }));
    expect(await service.createTask(makeTask({ dueDate: '2026-12-18', percentComplete: undefined }))).toBe(30);
    expect(calls[0].url).toBe(`${LIST}/items`);
    expect(calls[0].body).toMatchObject({
      ProjectIDId: 21, AssignedToId: 7, PredecessorsId: null, DueDate: '2026-12-18T00:00:00', StartDate: null, PercentComplete: null
    });
    expect(calls[0].body).not.toHaveProperty('projectCode');
  });

  it('merges only the changed columns, with the version that was read', async () => {
    const { service, calls } = setup(() => ({ status: 204 }));
    await service.updateTask(5, '"a,1"', { percentComplete: 0, predecessorId: undefined });
    expect(calls[0].headers).toMatchObject({ 'IF-MATCH': '"a,1"', 'X-HTTP-Method': 'MERGE', 'odata-version': '' });
    expect(calls[0].body).toEqual({ PercentComplete: 0, PredecessorsId: null });
  });

  it('turns 412 into a conflict', async () => {
    const { service } = setup(() => ({ status: 412 }));
    await expect(service.updateTask(5, '"a,1"', {})).rejects.toBeInstanceOf(TaskConflictError);
  });

  it('recycles an unchanged task and leaves a changed one alone', async () => {
    const { service, calls } = setup(() => ({ etag: '"a,2"' }));
    await expect(service.recycleTask(5, '"a,1"')).rejects.toBeInstanceOf(TaskConflictError);
    expect(calls.filter(c => c.method === 'POST')).toHaveLength(0);
    await service.recycleTask(5, '"a,2"');
    expect(calls[calls.length - 1]).toMatchObject({ method: 'POST', url: `${LIST}/items(5)/recycle()` });
  });

  it('explains refusals and passes on SharePoint\'s own message', async () => {
    await expect(setup(() => ({ status: 403 })).service.createTask(makeTask())).rejects.toThrow('permission');
    await expect(setup(() => ({ status: 400, json: { 'odata.error': { message: { value: 'Bad value.' } } } }))
      .service.createTask(makeTask())).rejects.toThrow('Bad value.');
  });

  it('loads form options from the lookup lists, and retries after a failure', async () => {
    let fail: boolean = true;
    const field = (InternalName: string, extra: object = {}): object => ({ InternalName, Required: false, ...extra });
    const { service, calls } = setup(({ url }) => {
      if (fail) return { status: 500 };
      if (url.includes('/fields')) {
        return {
          json: {
            value: [
              field('ProjectID', { Required: true, LookupList: '{projects}' }),
              field('AssignedTo', { Required: true, LookupList: 'employees' }),
              field('Status', { Required: true, Choices: ['Scheduled'], DefaultValue: 'Scheduled' }),
              ...['Title', 'TaskDescription', 'Predecessors', 'StartDate', 'DueDate', 'CompletedDate', 'PercentComplete',
                'TaskStatus', 'TaskPriority'].map(name => field(name))
            ]
          }
        };
      }
      return {
        json: {
          value: url.includes('guid\'projects\'')
            ? [{ Id: 21, ProjectID: 'PRJ-1', ProjectName: 'Harbor' }]
            : [{ Id: 7, EmployeeName: 'Kim', ActiveFlag: false }]
        }
      };
    });
    await expect(service.getFormOptions()).rejects.toThrow('500');
    fail = false;
    const options = await service.getFormOptions();
    expect(options).toMatchObject({
      projects: [{ id: 21, code: 'PRJ-1', text: 'PRJ-1 - Harbor' }],
      employees: [{ id: 7, text: 'Kim', active: false }],
      required: ['projectId', 'assigneeId', 'status'],
      defaults: { status: 'Scheduled', taskStatus: '', priority: '' }
    });
    const count: number = calls.length;
    await service.getFormOptions();
    expect(calls).toHaveLength(count);
  });
});
