import * as React from 'react';
import { act, cleanup, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { setIconOptions } from '@fluentui/react/lib/Styling';
import { type IProjectsAppProps, ProjectsApp } from '../components/ProjectsApp';
import { FakeTaskService, makeTask } from '../../projectTasks/test/fakes';
import { FakeTimeService, makeEntry } from '../../timeEntry/test/fakes';
import { FakeProjectService, makeProject } from './fakes';

setIconOptions({ disableWarnings: true });
const user = userEvent.setup();

const TASKS = new FakeTaskService([makeTask()]);
const TIME = new FakeTimeService([makeEntry()]);

async function show(service: FakeProjectService, props: Partial<IProjectsAppProps> = {}): Promise<void> {
  render(<ProjectsApp
    projects={service}
    tasks={TASKS}
    time={TIME}
    initialProject=""
    {...props}
  />);
  await screen.findByRole('button', { name: /All projects/ });
}

async function goTo(hash: string): Promise<void> {
  await act(async () => {
    window.location.hash = hash;
    window.dispatchEvent(new HashChangeEvent('hashchange'));
  });
}

const codes = (): string[] => screen.getAllByRole('row').slice(1).map(row => within(row).getAllByRole('cell')[1].textContent || '');
const card = (name: string): HTMLElement => within(screen.getByRole('group', { name: 'Project totals' })).getByRole('button', { name: accessibleName => accessibleName.includes(name) });

const MIXED = (): FakeProjectService => new FakeProjectService([
  makeProject(),
  makeProject({ id: 1, code: 'PRJ-2028-001', status: 'Completed' }),
  makeProject({ id: 2, code: 'PRJ-2029-002', managerName: 'Ana Ortiz', endDate: '2020-01-01' }),
  makeProject({ id: 3, code: 'PRJ-2029-003', status: 'On Hold', type: 'Replacement', endDate: '' })
]);

describe('Projects', () => {
  beforeEach(() => {
    window.location.hash = '';
    Element.prototype.scrollIntoView = jest.fn();
  });
  afterEach(cleanup);

  it('opens on the dashboard, with every project and the flagged ones first', async () => {
    await show(MIXED());
    expect(screen.getByRole('heading', { name: 'Project Dashboard' })).toBeTruthy();
    expect(codes()).toEqual(['PRJ-2029-002', 'PRJ-2029-003', 'PRJ-2030-021', 'PRJ-2028-001']);
    expect(['All projects', 'In progress', 'Completed', 'Needs attention'].map(name => card(name).textContent))
      .toEqual(['4All projects', '2In progress', '1Completed', '2Needs attention']);
  });

  it('orders the row actions Edit, Delete, Tasks, Activities', async () => {
    await show(new FakeProjectService([makeProject()]));
    const cells: HTMLElement[] = within(screen.getAllByRole('row')[1]).getAllByRole('cell');
    expect(Array.from(cells[cells.length - 1].querySelectorAll('a, button')).map(e => e.textContent))
      .toEqual(['Edit', 'Delete', 'Tasks', 'Activities']);
  });

  it('counts the cards within the search and manager, and sets the other filters from them', async () => {
    await show(MIXED());
    await user.selectOptions(screen.getByLabelText('Manager'), 'Kim Park');
    await user.click(card('Completed'));
    expect(codes()).toEqual(['PRJ-2028-001']);
    expect(card('All projects').textContent).toBe('3All projects');
    await user.click(card('Needs attention'));
    expect((screen.getByLabelText('Status') as HTMLSelectElement).value).toBe('');
    expect(codes()).toEqual(['PRJ-2029-003']);
    await user.click(card('All projects'));
    await user.type(screen.getByLabelText('Search projects'), 'replacement');
    expect(codes()).toEqual(['PRJ-2029-003']);
    expect(card('In progress').textContent).toBe('0In progress');
  });

  it('turns a flag filter on and off, and clears filters that match nothing', async () => {
    await show(MIXED());
    await user.click(screen.getByRole('button', { name: 'Overdue · 1' }));
    expect(codes()).toEqual(['PRJ-2029-002']);
    await user.click(screen.getByRole('button', { name: 'Overdue · 1' }));
    expect(codes()).toHaveLength(4);
    await user.type(screen.getByLabelText('Search projects'), 'nothing like this');
    await user.click(screen.getByRole('button', { name: 'Clear filters' }));
    expect(codes()).toHaveLength(4);
  });

  it('shows the project from the URL by item ID', async () => {
    await show(MIXED(), { initialProject: '1' });
    expect(codes()).toEqual(['PRJ-2028-001']);
  });

  it('opens tasks and time in the same tab, and keeps the filters on the way back', async () => {
    await show(new FakeProjectService([makeProject({ code: 'PRJ-1001' }), makeProject({ id: 1, code: 'PRJ-1002', status: 'Completed' })]));
    await user.click(card('In progress'));
    const tasks: HTMLElement = screen.getByRole('link', { name: 'Tasks for PRJ-1001' });
    expect(tasks.getAttribute('target')).toBeNull();
    await goTo(tasks.getAttribute('href')!);
    expect(await screen.findByText('Inspect flashing')).toBeTruthy();
    expect(screen.queryByText('Project Dashboard')).toBeNull();
    expect(document.activeElement?.contains(screen.getByRole('heading', { name: 'Project Tasks' }))).toBe(true);
    await goTo(screen.getByRole('link', { name: 'Activities' }).getAttribute('href')!);
    expect(await screen.findByRole('rowheader', { name: /Dec 10, 2026/ })).toBeTruthy();
    expect(TIME.filters[TIME.filters.length - 1]).toMatchObject({ projectId: 21, month: '' });
    await goTo(screen.getByRole('link', { name: 'Back to Project Dashboard' }).getAttribute('href')!);
    await screen.findByRole('button', { name: /All projects/ });
    expect(codes()).toEqual(['PRJ-1001']);
  });

  it('has no link that leaves the page, on any screen or form', async () => {
    await show(new FakeProjectService([makeProject({ code: 'PRJ-1001' })]));
    const expectInPageLinks = (): void => Array.from(document.querySelectorAll('a')).forEach(link => {
      expect(link.getAttribute('href')).toMatch(/^#\//);
      expect(link.getAttribute('target')).toBeNull();
    });
    await user.click(screen.getByRole('button', { name: 'Edit PRJ-1001' }));
    await screen.findByLabelText('Project Name');
    expectInPageLinks();
    for (const [hash, edit, field] of [
      ['#/tasks/PRJ-1001', 'Edit Inspect flashing', 'Task Name'],
      ['#/activities/PRJ-1001', /^Edit Kim Park/, /Regular/]
    ] as [string, string | RegExp, string | RegExp][]) {
      await goTo(hash);
      await user.click(await screen.findByRole('button', { name: edit }));
      await within(await screen.findByRole('dialog')).findByLabelText(field);
      expectInPageLinks();
    }
  });

  it('shows every field of the filtered project above the task cards, read-only', async () => {
    window.location.hash = '#/tasks/prj-1001';
    render(<ProjectsApp
      projects={new FakeProjectService([makeProject({ code: 'PRJ-1001', endDate: '' }), makeProject({ id: 22, code: 'PRJ-1002', name: 'Depot refit' })])}
      tasks={new FakeTaskService([makeTask(), makeTask({ id: 2, projectId: 22, projectCode: 'PRJ-1002' })])}
      time={TIME}
      initialProject=""
    />);
    const details: HTMLElement = await screen.findByRole('region', { name: 'Project details' });
    expect(within(details).getAllByRole('term').map(term => `${term.textContent}: ${term.nextSibling!.textContent}`)).toEqual([
      'Project ID: PRJ-1001', 'Project Name: Harbor roof', 'Project Type: Repair', 'Contract Type: Fixed Price',
      'Customer Name: Harbor Trust', 'Project Manager: Kim Park', 'Estimator: Ana Ortiz',
      'Start Date: Mar 2, 2026', 'End Date: Not set', 'Status: In Progress',
      'Budget Revenue: $250,000', 'Budget Cost: $190,000'
    ]);
    expect(within(details).queryByRole('button')).toBeNull();
    const cards: HTMLElement = await screen.findByRole('group', { name: 'Filter by progress' });
    expect(details.compareDocumentPosition(cards)).toBe(Node.DOCUMENT_POSITION_FOLLOWING);

    const choose = async (option: string): Promise<void> => {
      await user.click(screen.getByRole('combobox', { name: /^Project ID/ }));
      await user.click(await screen.findByRole('option', { name: option }));
    };
    await choose('PRJ-1002');
    expect(within(screen.getByRole('region', { name: 'Project details' })).getByText('Depot refit')).toBeTruthy();
    await goTo('#/tasks');
    expect(await screen.findByText('Choose a project to see its tasks.')).toBeTruthy();
    expect(screen.queryByRole('region', { name: 'Project details' })).toBeNull();
  });

  it('shows the selected project\'s details on the activities screen, and none when no project is selected', async () => {
    window.location.hash = '#/activities';
    render(<ProjectsApp
      projects={new FakeProjectService([makeProject({ code: 'PRJ-1001' }), makeProject({ id: 22, code: 'PRJ-1002', name: 'Depot refit' })])}
      tasks={TASKS}
      time={new FakeTimeService([makeEntry()])}
      initialProject=""
    />);
    const choose = async (option: string): Promise<void> => {
      await user.click(await screen.findByRole('combobox', { name: 'Project' }));
      await user.click(await screen.findByRole('option', { name: option }));
    };
    const details = (): HTMLElement | null => screen.queryByRole('region', { name: 'Project details' });
    await screen.findByRole('combobox', { name: 'Project' });
    expect(details()).toBeNull();

    await choose('PRJ-1002 - Depot refit');
    const shown: HTMLElement = await screen.findByRole('region', { name: 'Project details' });
    expect(within(shown).getAllByRole('term')).toHaveLength(12);
    expect(within(shown).getByText('Depot refit')).toBeTruthy();
    expect(within(shown).queryByRole('button')).toBeNull();
    await choose('PRJ-1001 - Harbor roof');
    expect(within(details()!).getByText('Harbor roof')).toBeTruthy();
    await choose('All projects');
    expect(details()).toBeNull();

    await goTo('#/activities/PRJ-1001');
    expect(await screen.findByText('Harbor roof')).toBeTruthy();
  });

  it('keeps the tasks usable when the project details can\'t be loaded', async () => {
    const service: FakeProjectService = new FakeProjectService([makeProject({ code: 'PRJ-1001' })]);
    const getProjects = jest.spyOn(service, 'getProjects').mockRejectedValueOnce(new Error('SharePoint is busy.'));
    window.location.hash = '#/tasks/PRJ-1001';
    render(<ProjectsApp projects={service} tasks={TASKS} time={TIME} initialProject="" />);
    expect(await screen.findByText(/project details couldn't be loaded. SharePoint is busy/)).toBeTruthy();
    expect(await screen.findByText('Inspect flashing')).toBeTruthy();
    getProjects.mockRestore();
    await user.click(screen.getByRole('button', { name: 'Try again' }));
    expect(await screen.findByText('Harbor roof')).toBeTruthy();
  });

  it('says so when the project isn\'t in the list', async () => {
    window.location.hash = '#/tasks/PRJ-0';
    render(<ProjectsApp projects={MIXED()} tasks={TASKS} time={TIME} initialProject="" />);
    expect(await screen.findByText('"PRJ-0" isn\'t in the Projects list.')).toBeTruthy();
  });

  it('still shows the dashboard when another list can\'t be opened', async () => {
    await show(MIXED(), { tasks: undefined });
    await goTo('#/tasks/PRJ-2030-021');
    expect(screen.getByText(/project tasks list couldn't be opened/)).toBeTruthy();
    expect(screen.getByRole('link', { name: 'Back to Project Dashboard' })).toBeTruthy();
  });

  it('creates a planned project with the next code', async () => {
    const service: FakeProjectService = new FakeProjectService([makeProject()]);
    await show(service);
    await user.click(screen.getByRole('button', { name: 'Add project' }));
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
    expect(screen.queryByRole('button', { name: /Add project|Edit|Delete/ })).toBeNull();
  });
});
