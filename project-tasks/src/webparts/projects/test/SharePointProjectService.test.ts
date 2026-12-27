jest.mock('@microsoft/sp-http', () => ({ SPHttpClient: { configurations: { v1: {} } } }));

import { fakeClient, type ICall, type IReply, WEB } from '../../../shared/test/fakeClient';
import { SharePointProjectService } from '../services/SharePointProjectService';
import { makeProject } from './fakes';

function setup(reply: (call: ICall) => IReply): { service: SharePointProjectService; calls: ICall[] } {
  const { client, calls } = fakeClient(reply);
  return { service: new SharePointProjectService(client, WEB, 'projects'), calls };
}

const usedIn = (...paths: string[]): (call: ICall) => IReply => ({ url }) =>
  ({ etag: '"a,1"', json: { value: paths.some(p => url.includes(`'${p}'`)) ? [{ Id: 1 }] : [] } });

describe('SharePointProjectService', () => {
  it('repeats the code in Title, and only when the code changes', async () => {
    const { service, calls } = setup(() => ({ json: { Id: 30 } }));
    await service.createProject(makeProject({ code: ' PRJ-2030-030 ' }));
    expect(calls[0].body).toMatchObject({
      ProjectID: 'PRJ-2030-030', Title: 'PRJ-2030-030', Customer_x0020_NameId: 3, StartDate: '2026-03-02T00:00:00'
    });
    expect(calls[0].body).not.toHaveProperty('customerName');
    await service.updateProject(21, '"a,1"', { status: 'On Hold' });
    expect(calls[1].body).toEqual({ Status: 'On Hold' });
    await service.updateProject(21, '"a,1"', { code: 'PRJ-2' });
    expect(calls[2].body).toEqual({ ProjectID: 'PRJ-2', Title: 'PRJ-2' });
  });

  it('looks for the project in every list that refers to it', async () => {
    const { service, calls } = setup(usedIn('/Lists/TimeEntry', '/Lists/Budget'));
    expect(await service.getUsage(21)).toEqual(['time entries', 'budget rows']);
    expect(calls.map(c => /@list='([^']+)'.*\$filter=(.*)&\$top/.exec(c.url)!.slice(1).join(': '))).toEqual([
      '/Lists/TimeEntry: Project_x0020_IDId eq 21',
      '/Lists/Project Task: ProjectIDId eq 21',
      '/Lists/Invoices: Project_x0020_IDId eq 21',
      '/Lists/Budget: ProjectKey eq 21',
      '/Lists/JobFinancials: ProjectKey eq 21'
    ]);
  });

  it('never recycles a project that is in use, or that it couldn\'t check', async () => {
    const used = setup(usedIn('/Lists/Invoices'));
    await expect(used.service.recycleProject(21, '"a,1"')).rejects.toThrow('has invoices');
    const unknown = setup(call => call.url.includes('JobFinancials') ? { status: 404 } : usedIn()(call));
    await expect(unknown.service.recycleProject(21, '"a,1"')).rejects.toThrow('job financials couldn\'t be checked');
    expect([...used.calls, ...unknown.calls].filter(c => c.method === 'POST')).toHaveLength(0);
  });

  it('recycles an unused project', async () => {
    const { service, calls } = setup(usedIn());
    await service.recycleProject(21, '"a,1"');
    expect(calls[calls.length - 1]).toMatchObject({ method: 'POST', url: 'lists(guid\'projects\')/items(21)/recycle()' });
  });
});
