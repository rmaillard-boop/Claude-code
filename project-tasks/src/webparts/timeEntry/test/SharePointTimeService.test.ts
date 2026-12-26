jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }));

import { fakeClient, type ICall, type IReply, WEB } from '../../../shared/test/fakeClient';
import { SharePointTimeService } from '../services/SharePointTimeService';
import { makeEntry } from './fakes';

function setup(reply: (call: ICall) => IReply): { service: SharePointTimeService; calls: ICall[] } {
  const { client, calls } = fakeClient(reply);
  return { service: new SharePointTimeService(client, WEB, 'time'), calls };
}

const item = (Id: number, values: Record<string, unknown> = {}): Record<string, unknown> => ({
  Id, Entry_x0020_Date: '2026-12-10T12:00:00Z', Project_x0020_IDId: 21, Project_x0020_ID: { ProjectID: 'PRJ-1' },
  Employee_x0020_NameId: 7, Employee_x0020_Name: { EmployeeName: 'Kim Park' },
  RegularHours: 8, OvertimeHours: 1, TravelHours: 0.5, BillableHours: 8, LaborCost: 300, ...values
});
const filterOf = (call: ICall): string => /\$filter=(.*)&\$top/.exec(call.url)![1];
const DECEMBER: string = 'Entry_x0020_Date ge datetime\'2026-12-01T07:00:00Z\' and Entry_x0020_Date lt datetime\'2027-01-01T07:00:00Z\'';

describe('SharePointTimeService', () => {
  it('filters on the server, with the most selective column first', async () => {
    const { service, calls } = setup(() => ({ json: { value: [] } }));
    await service.getEntries({ month: '2026-12', projectId: 21, employeeId: 7 });
    await service.getEntries({ month: '', projectId: 21, employeeId: undefined });
    expect(calls.map(filterOf)).toEqual([
      `${DECEMBER} and Employee_x0020_NameId eq 7 and Project_x0020_IDId eq 21`,
      'Project_x0020_IDId eq 21'
    ]);
  });

  it('refuses to read the whole list', async () => {
    const { service, calls } = setup(() => ({ json: { value: [] } }));
    await expect(service.getEntries({ month: '', projectId: undefined, employeeId: undefined })).rejects.toThrow('Choose a month');
    expect(calls).toHaveLength(0);
  });

  it('reads every page, newest first', async () => {
    const { service } = setup(({ url }) => url === 'page-2'
      ? { json: { value: [item(3), item(2, { Entry_x0020_Date: '2026-12-18T08:00:00Z' })] } }
      : { json: { value: [item(1)], 'odata.nextLink': 'page-2' } });
    const entries = await service.getEntries({ month: '2026-12', projectId: undefined, employeeId: undefined });
    expect(entries.map(e => [e.id, e.date])).toEqual([[2, '2026-12-18'], [3, '2026-12-10'], [1, '2026-12-10']]);
    expect(entries[1]).toMatchObject({ projectCode: 'PRJ-1', employeeName: 'Kim Park', regular: 8 });
  });

  it('explains SharePoint\'s list view threshold', async () => {
    const { service } = setup(() => ({
      status: 500,
      json: { 'odata.error': { code: '-2147024860, Microsoft.SharePoint.SPQueryThrottledException', message: { value: 'The attempted operation is prohibited' } } }
    }));
    await expect(service.getEntries({ month: '', projectId: 21, employeeId: undefined })).rejects.toThrow('narrower filter');
  });

  it('adds up an employee\'s day without the entry being edited', async () => {
    const { service, calls } = setup(() => ({ json: { value: [item(1), item(2)] } }));
    expect(await service.getDayHours(7, '2026-12-10', 2)).toBe(9.5);
    expect(await service.getDayHours(7, '2026-12-10', undefined)).toBe(19);
    expect(filterOf(calls[0])).toBe('Entry_x0020_Date ge datetime\'2026-12-10T07:00:00Z\' and Entry_x0020_Date lt datetime\'2026-12-11T07:00:00Z\''
      + ' and Employee_x0020_NameId eq 7');
  });

  it('creates an entry with zero hours kept as zero', async () => {
    const { service, calls } = setup(() => ({ json: { Id: 9 } }));
    await service.createEntry(makeEntry({ overtime: 0 }));
    expect(calls[0].body).toEqual({
      Entry_x0020_Date: '2026-12-10T00:00:00', Project_x0020_IDId: 21, Employee_x0020_NameId: 7,
      RegularHours: 8, OvertimeHours: 0, TravelHours: 0.5, BillableHours: 8.5, LaborCost: 320.5
    });
  });
});
