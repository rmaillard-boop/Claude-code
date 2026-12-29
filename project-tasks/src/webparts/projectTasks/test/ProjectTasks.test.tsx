import * as React from 'react';
import { cleanup, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { setIconOptions } from '@fluentui/react/lib/Styling';
import { ProjectTasks } from '../components/ProjectTasks';
import { FakeTaskService, makeTask } from './fakes';

// SharePoint registers the icons at run time.
setIconOptions({ disableWarnings: true });
const user = userEvent.setup();

async function show(service: FakeTaskService, initialProject: string = 'PRJ-1001'): Promise<void> {
  render(<ProjectTasks service={service} initialProject={initialProject} />);
  await screen.findByText('All tasks');
}

async function openEditor(name: string): Promise<HTMLElement> {
  await user.click(screen.getByRole('button', { name: `Edit ${name}` }));
  const panel: HTMLElement = await screen.findByRole('dialog', { name: 'Edit task' });
  await within(panel).findByLabelText('Task Name');
  return panel;
}

async function retitle(panel: HTMLElement, title: string): Promise<void> {
  const box: HTMLElement = within(panel).getByLabelText('Task Name');
  await user.clear(box);
  await user.type(box, title);
}

const save = (panel: HTMLElement): Promise<void> => user.click(within(panel).getByRole('button', { name: 'Save' }));

describe('ProjectTasks', () => {
  afterEach(cleanup);

  it('filters to the project in the URL and counts only its tasks', async () => {
    await show(new FakeTaskService([
      makeTask({ id: 1, title: 'Mine' }),
      makeTask({ id: 2, title: 'Other', projectId: 22, projectCode: 'PRJ-1002' })
    ]), '21');
    expect(screen.getByText('Mine')).toBeTruthy();
    expect(screen.queryByText('Other')).toBeNull();
    expect(screen.getByRole('button', { name: /1\s*All tasks/ })).toBeTruthy();
  });

  it('says so when the project is unknown, without showing other tasks', async () => {
    await show(new FakeTaskService([makeTask()]), 'PRJ-0');
    expect(screen.getByText('No tasks found for project "PRJ-0".')).toBeTruthy();
    expect(screen.queryByText('Inspect flashing')).toBeNull();
    expect(screen.queryByRole('button', { name: /Show all/ })).toBeNull();
  });

  it('asks for a project when none is given, and offers no way to show them all', async () => {
    await show(new FakeTaskService([makeTask(), makeTask({ id: 2, title: 'Other', projectId: 22, projectCode: 'PRJ-1002' })]), '');
    expect(screen.getByText('Choose a project to see its tasks.')).toBeTruthy();
    expect(screen.queryByRole('table')).toBeNull();
    await user.click(screen.getByRole('combobox', { name: /^Project ID/ }));
    expect((await screen.findAllByRole('option')).map(option => option.textContent)).toEqual(['PRJ-1001', 'PRJ-1002']);
    await user.click(screen.getByRole('option', { name: 'PRJ-1002' }));
    expect(screen.getByText('Other')).toBeTruthy();
    expect(screen.queryByText('Inspect flashing')).toBeNull();
  });

  it('has one status field, which offers every status', async () => {
    await show(new FakeTaskService([makeTask()]));
    const panel: HTMLElement = await openEditor('Inspect flashing');
    expect(within(panel).queryByRole('combobox', { name: /Task Status/ })).toBeNull();
    await user.click(within(panel).getByRole('combobox', { name: /^Status/ }));
    expect((await screen.findAllByRole('option')).map(option => option.textContent)).toEqual([
      'Not Started', 'Scheduled', 'In Progress', 'Waiting on someone else', 'On Hold', 'Deferred', 'Overdue', 'Completed'
    ]);
  });

  it('creates a task with the project preselected and required fields checked', async () => {
    const service: FakeTaskService = new FakeTaskService([]);
    await show(service, 'PRJ-1002');
    await user.click(screen.getByRole('button', { name: 'New task' }));
    const panel: HTMLElement = await screen.findByRole('dialog', { name: 'New task' });
    await user.type(await within(panel).findByLabelText('Task Name'), 'Order steel');
    await save(panel);
    expect(await within(panel).findByText('Assigned To is required.')).toBeTruthy();
    expect(service.tasks).toHaveLength(0);

    await user.click(within(panel).getByRole('combobox', { name: 'Assigned To' }));
    expect(screen.queryByRole('option', { name: /Sam Lee/ })).toBeNull();
    await user.click(await screen.findByRole('option', { name: 'Ana Ortiz' }));
    await save(panel);
    expect(await screen.findByText('"Order steel" was created.')).toBeTruthy();
    expect(service.tasks[0]).toMatchObject({ title: 'Order steel', projectId: 22, assigneeId: 8, status: 'Scheduled' });
  });

  it('saves only what changed', async () => {
    const service: FakeTaskService = new FakeTaskService([makeTask()]);
    await show(service);
    const panel: HTMLElement = await openEditor('Inspect flashing');
    await retitle(panel, 'Inspect drains');
    await save(panel);
    expect(await screen.findByText('"Inspect drains" was saved.')).toBeTruthy();
    expect(service.updates).toEqual([{ title: 'Inspect drains' }]);
  });

  it('stops on a conflict, then keeps both people\'s changes', async () => {
    const service: FakeTaskService = new FakeTaskService([makeTask()]);
    await show(service);
    const panel: HTMLElement = await openEditor('Inspect flashing');
    service.changeAsSomeoneElse(1, { priority: 'High' });
    await retitle(panel, 'Inspect drains');
    await save(panel);
    expect(await within(panel).findByText('Priority: High')).toBeTruthy();
    expect(service.updates).toHaveLength(0);
    await user.click(within(panel).getByRole('button', { name: 'Keep my changes' }));
    await save(panel);
    await screen.findByText('"Inspect drains" was saved.');
    expect(service.tasks[0]).toMatchObject({ title: 'Inspect drains', priority: 'High' });
  });

  it('can take the other person\'s version after a conflict', async () => {
    const service: FakeTaskService = new FakeTaskService([makeTask()]);
    await show(service);
    const panel: HTMLElement = await openEditor('Inspect flashing');
    service.changeAsSomeoneElse(1, { title: 'Theirs' });
    await retitle(panel, 'Mine');
    await save(panel);
    expect(await within(panel).findByText(/Task Name: Theirs\s*\(yours: Mine\)/)).toBeTruthy();
    await user.click(within(panel).getByRole('button', { name: 'Use their version' }));
    expect((within(panel).getByLabelText('Task Name') as HTMLInputElement).value).toBe('Theirs');
  });

  it('keeps the form and what was typed when saving fails', async () => {
    const service: FakeTaskService = new FakeTaskService([makeTask()]);
    await show(service);
    const panel: HTMLElement = await openEditor('Inspect flashing');
    await retitle(panel, 'Inspect drains');
    service.failNext = 'SharePoint is busy.';
    await save(panel);
    expect(await within(panel).findByText('SharePoint is busy.')).toBeTruthy();
    expect((within(panel).getByLabelText('Task Name') as HTMLInputElement).value).toBe('Inspect drains');
  });

  it('asks before discarding changes', async () => {
    await show(new FakeTaskService([makeTask()]));
    const panel: HTMLElement = await openEditor('Inspect flashing');
    await retitle(panel, 'X');
    await user.click(within(panel).getByRole('button', { name: 'Cancel' }));
    await user.click(await within(panel).findByRole('button', { name: 'Discard' }));
    await waitFor(() => expect(screen.queryByRole('dialog')).toBeNull());
  });

  it('warns about dependent tasks, then deletes', async () => {
    const service: FakeTaskService = new FakeTaskService([
      makeTask(), makeTask({ id: 2, title: 'Paint', predecessorId: 1 })
    ]);
    await show(service);
    await user.click(screen.getByRole('button', { name: 'Delete Inspect flashing' }));
    expect(await screen.findByText(/predecessor of\s*"Paint"/)).toBeTruthy();
    const confirm: HTMLElement = screen.getByRole('button', { name: 'Delete' });
    await waitFor(() => expect((confirm as HTMLButtonElement).disabled).toBe(false));
    await user.click(confirm);
    expect(await screen.findByText('"Inspect flashing" was moved to the recycle bin.')).toBeTruthy();
    expect(service.tasks.map(t => t.id)).toEqual([2]);
  });

  it('does not delete a task that changed after the dialog opened', async () => {
    const service: FakeTaskService = new FakeTaskService([makeTask()]);
    await show(service);
    await user.click(screen.getByRole('button', { name: 'Delete Inspect flashing' }));
    const confirm: HTMLElement = await screen.findByRole('button', { name: 'Delete' });
    await waitFor(() => expect((confirm as HTMLButtonElement).disabled).toBe(false));
    service.changeAsSomeoneElse(1, { status: 'In Progress' });
    await user.click(confirm);
    expect(await screen.findByText(/it wasn't deleted/)).toBeTruthy();
    expect(service.tasks).toHaveLength(1);
  });

  it('hides actions the user has no permission for', async () => {
    const service: FakeTaskService = new FakeTaskService([makeTask()]);
    service.permissions = { canAdd: false, canEdit: false, canDelete: false };
    await show(service);
    expect(screen.queryByRole('button', { name: /New task|Edit|Delete/ })).toBeNull();
    expect(screen.queryByText('Actions')).toBeNull();
  });

  it('shows a load failure and recovers', async () => {
    const service: FakeTaskService = new FakeTaskService([makeTask()]);
    service.failNext = 'SharePoint is busy.';
    render(<ProjectTasks service={service} initialProject="PRJ-1001" />);
    await user.click(await screen.findByRole('button', { name: 'Try again' }));
    expect(await screen.findByText('Inspect flashing')).toBeTruthy();
  });
});
