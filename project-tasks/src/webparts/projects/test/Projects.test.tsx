import * as React from 'react';
import { cleanup, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { setIconOptions } from '@fluentui/react/lib/Styling';
import { Projects } from '../components/Projects';
import { FakeProjectService, makeProject } from './fakes';

setIconOptions({ disableWarnings: true });
const user = userEvent.setup();

async function show(service: FakeProjectService, initialProject: string = ''): Promise<void> {
  render(<Projects
    service={service}
    initialProject={initialProject}
    listUrl="https://contoso.example/Lists/Projects"
    tasksUrl="/SitePages/Tasks.aspx"
  />);
  await screen.findByText('All projects');
}

describe('Projects', () => {
  afterEach(cleanup);

  it('starts on open projects and links each one to its tasks', async () => {
    await show(new FakeProjectService([makeProject(), makeProject({ id: 1, code: 'PRJ-2028-001', status: 'Completed' })]));
    expect(screen.getByRole('link', { name: 'Tasks for PRJ-2030-021' }).getAttribute('href')).toBe('/SitePages/Tasks.aspx?ProjectID=PRJ-2030-021');
    expect(screen.queryByText('PRJ-2028-001')).toBeNull();
    await user.click(screen.getByRole('button', { name: /Closed/ }));
    expect(screen.getByText('PRJ-2028-001')).toBeTruthy();
  });

  it('shows the project from the URL whatever its status, by code or item ID', async () => {
    const service: FakeProjectService = new FakeProjectService([makeProject(), makeProject({ id: 1, code: 'PRJ-2028-009', status: 'Completed' })]);
    await show(service, '1');
    expect(screen.getByText('PRJ-2028-009')).toBeTruthy();
    expect(screen.queryByText('PRJ-2030-021')).toBeNull();
  });

  it('creates a planned project with the next code', async () => {
    const service: FakeProjectService = new FakeProjectService([makeProject()]);
    await show(service);
    await user.click(screen.getByRole('button', { name: 'New project' }));
    const panel: HTMLElement = await screen.findByRole('dialog', { name: 'New project' });
    const code = await within(panel).findByLabelText('Project ID') as HTMLInputElement;
    expect(code.value).toMatch(/^PRJ-\d{4}-022$/);
    await user.type(within(panel).getByLabelText('Project Name'), 'Depot refit');
    await user.type(within(panel).getByLabelText('Start Date'), '2027-01-04');
    await user.type(within(panel).getByLabelText('Budget Revenue'), '5000');
    await user.type(within(panel).getByLabelText('Budget Cost'), '4000');
    for (const [label, option] of [['Customer Name', 'Harbor Trust'], ['Project Manager', 'Kim Park'], ['Estimator', 'Ana Ortiz']]) {
      await user.click(within(panel).getByRole('combobox', { name: label }));
      await user.click(await screen.findByRole('option', { name: option }));
    }
    await user.click(within(panel).getByRole('button', { name: 'Save' }));
    expect(await screen.findByText(`"${code.value}" was created.`)).toBeTruthy();
    expect(service.projects[1]).toMatchObject({ status: 'Planned', customerId: 3, estimatorId: 8, budgetCost: 4000, startDate: '2027-01-04' });
  });

  it('offers to cancel a project that is in use, instead of deleting it', async () => {
    const service: FakeProjectService = new FakeProjectService([makeProject()]);
    service.usage = ['time entries', 'tasks'];
    await show(service);
    await user.click(screen.getByRole('button', { name: 'Delete PRJ-2030-021' }));
    expect(await screen.findByText(/has time entries, tasks\./)).toBeTruthy();
    expect(screen.queryByRole('button', { name: 'Delete' })).toBeNull();
    await user.click(screen.getByRole('button', { name: 'Set to Cancelled' }));
    expect(await screen.findByText('"PRJ-2030-021" was set to Cancelled.')).toBeTruthy();
    expect(service.updates).toEqual([{ status: 'Cancelled' }]);
  });

  it('doesn\'t offer a delete when the check fails', async () => {
    const service: FakeProjectService = new FakeProjectService([makeProject()]);
    service.usageError = 'Couldn\'t check.';
    await show(service);
    await user.click(screen.getByRole('button', { name: 'Delete PRJ-2030-021' }));
    expect(await screen.findByText('Couldn\'t check.')).toBeTruthy();
    expect(screen.queryByRole('button', { name: /^Delete$|Set to/ })).toBeNull();
  });

  it('deletes an unused project', async () => {
    const service: FakeProjectService = new FakeProjectService([makeProject()]);
    await show(service);
    await user.click(screen.getByRole('button', { name: 'Delete PRJ-2030-021' }));
    const confirm: HTMLElement = await screen.findByRole('button', { name: 'Delete' });
    await waitFor(() => expect((confirm as HTMLButtonElement).disabled).toBe(false));
    await user.click(confirm);
    expect(await screen.findByText('"PRJ-2030-021" was moved to the recycle bin.')).toBeTruthy();
    expect(service.projects).toHaveLength(0);
  });

  it('hides changes from someone who can only read', async () => {
    const service: FakeProjectService = new FakeProjectService([makeProject()]);
    service.permissions = { canAdd: false, canEdit: false, canDelete: false };
    await show(service);
    expect(screen.queryByRole('button', { name: /New project|Edit|Delete/ })).toBeNull();
  });
});
