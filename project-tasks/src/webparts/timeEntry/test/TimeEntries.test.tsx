import * as React from 'react';
import { cleanup, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { setIconOptions } from '@fluentui/react/lib/Styling';
import { todayIso } from '../../../shared/records';
import { projectHref } from '../../../shared/records';
import { TimeEntries } from '../components/TimeEntries';
import type { ITimeFields } from '../model/timeEntries';
import { FakeTimeService, makeEntry } from './fakes';

setIconOptions({ disableWarnings: true });
const user = userEvent.setup();
const TODAY: string = todayIso();
const MONTH: string = TODAY.slice(0, 7);

async function show(service: FakeTimeService, initialProject: string = ''): Promise<void> {
  render(<TimeEntries service={service} initialProject={initialProject} listUrl="https://contoso.example/Lists/TimeEntry" projectsHref={projectHref('/SitePages/Projects.aspx')} />);
  await screen.findByText(/^\d+ (entry|entries)/);
}

async function fill(panel: HTMLElement, label: string, value: string): Promise<void> {
  const box: HTMLElement = await within(panel).findByLabelText(label);
  await user.clear(box);
  await user.type(box, value);
}

const press = (panel: HTMLElement, name: string): Promise<void> => user.click(within(panel).getByRole('button', { name }));

describe('TimeEntries', () => {
  afterEach(cleanup);

  it('starts on this month for everyone', async () => {
    const service: FakeTimeService = new FakeTimeService([makeEntry({ date: TODAY }), makeEntry({ id: 2, date: '2020-01-01' })]);
    await show(service);
    expect(service.filters).toEqual([{ month: MONTH, projectId: undefined, employeeId: undefined }]);
    expect(screen.getByText('1 entry')).toBeTruthy();
  });

  it('shows all dates for a project from the URL, and goes back to a month when the project is cleared', async () => {
    const service: FakeTimeService = new FakeTimeService([makeEntry({ date: '2020-01-01' })]);
    await show(service, 'prj-1001');
    expect(screen.getByText('1 entry')).toBeTruthy();
    expect(screen.getByRole('link', { name: 'Back to PRJ-1001' }).getAttribute('href')).toBe('/SitePages/Projects.aspx?ProjectID=PRJ-1001');
    await user.click(screen.getByRole('combobox', { name: 'Project' }));
    await user.click(await screen.findByRole('option', { name: 'All projects' }));
    await waitFor(() => expect(service.filters[1]).toEqual({ month: MONTH, projectId: undefined, employeeId: undefined }));
  });

  it('says so when the URL names an unknown project', async () => {
    await show(new FakeTimeService([]), 'PRJ-0');
    expect(screen.getByText(/There is no project "PRJ-0"/)).toBeTruthy();
  });

  it('adds several entries without retyping the date, employee and project', async () => {
    const service: FakeTimeService = new FakeTimeService([]);
    await show(service, 'PRJ-1001');
    await user.click(screen.getByRole('button', { name: 'New entry' }));
    const panel: HTMLElement = await screen.findByRole('dialog', { name: 'New time entry' });
    await user.click(await within(panel).findByRole('combobox', { name: 'Employee Name' }));
    expect(screen.queryByRole('option', { name: /Sam Lee/ })).toBeNull();
    await user.click(await screen.findByRole('option', { name: 'Kim Park' }));
    await fill(panel, 'Regular Hrs', '8');
    await fill(panel, 'Billable Hrs', '8');
    await fill(panel, 'Labor Cost', '250');
    await press(panel, 'Save and add another');
    expect(await within(panel).findByText(/^"Kim Park, PRJ-1001, .*" was created\.$/)).toBeTruthy();
    expect((within(panel).getByLabelText('Regular Hrs') as HTMLInputElement).value).toBe('');
    expect((within(panel).getByRole('combobox', { name: 'Employee Name' }) as HTMLInputElement).value).toBe('Kim Park');

    await fill(panel, 'Regular Hrs', '2');
    await fill(panel, 'Billable Hrs', '0');
    await fill(panel, 'Labor Cost', '60');
    await press(panel, 'Save');
    await waitFor(() => expect(screen.queryByRole('dialog')).toBeNull());
    expect(service.entries.map(e => [e.date, e.projectId, e.employeeId, e.regular])).toEqual([[TODAY, 21, 7, 2], [TODAY, 21, 7, 8]]);
  });

  it('stops a day from going over 24 hours, counting the employee\'s other projects', async () => {
    const service: FakeTimeService = new FakeTimeService([
      makeEntry({ date: TODAY }),
      makeEntry({ id: 2, date: TODAY, projectId: 22, projectCode: 'PRJ-1002', regular: 8, overtime: 4, travel: 0 })
    ]);
    await show(service);
    await user.click(screen.getByRole('button', { name: /^Edit Kim Park, PRJ-1001/ }));
    const panel: HTMLElement = await screen.findByRole('dialog', { name: 'Edit time entry' });
    await fill(panel, 'Regular Hrs', '11');
    await press(panel, 'Save');
    expect(await within(panel).findByText(/This would make 24\.5 hours/)).toBeTruthy();
    expect(service.updates).toHaveLength(0);
    await fill(panel, 'Regular Hrs', '10');
    await press(panel, 'Save');
    await waitFor(() => expect(service.updates).toEqual([{ regular: 10 }]));
  });

  it('warns about time on a closed project', async () => {
    await show(new FakeTimeService([]), 'PRJ-1002');
    await user.click(screen.getByRole('button', { name: 'New entry' }));
    expect(await screen.findByText(/PRJ-1002 is completed/)).toBeTruthy();
  });

  it('keeps both people\'s changes after a conflict', async () => {
    const service: FakeTimeService = new FakeTimeService([makeEntry({ date: TODAY })]);
    await show(service);
    await user.click(screen.getByRole('button', { name: /^Edit/ }));
    const panel: HTMLElement = await screen.findByRole('dialog', { name: 'Edit time entry' });
    await fill(panel, 'Labor Cost', '400');
    const theirs: Partial<ITimeFields> = { travel: 2 };
    service.changeAsSomeoneElse(1, theirs);
    await press(panel, 'Save');
    expect(await within(panel).findByText('Travel Hrs: 2')).toBeTruthy();
    await press(panel, 'Keep my changes');
    await press(panel, 'Save');
    await waitFor(() => expect(service.entries[0]).toMatchObject({ laborCost: 400, travel: 2 }));
  });

  it('shows long lists in steps but totals everything', async () => {
    await show(new FakeTimeService(Array.from({ length: 130 }, (_, i) => makeEntry({ id: i + 1, date: TODAY, regular: 1 }))));
    expect(screen.getByText('130 entries, newest 100 shown')).toBeTruthy();
    expect(screen.getByText('Regular', { selector: 'dt' }).nextSibling!.textContent).toBe('130');
    fireEvent.click(screen.getByRole('button', { name: 'Show 30 more' }));
    expect(screen.getAllByRole('button', { name: /^Edit/ })).toHaveLength(130);
  });

  it('deletes an entry', async () => {
    const service: FakeTimeService = new FakeTimeService([makeEntry({ date: TODAY })]);
    await show(service);
    await user.click(screen.getByRole('button', { name: /^Delete/ }));
    const confirm: HTMLElement = await screen.findByRole('button', { name: 'Delete' });
    await waitFor(() => expect((confirm as HTMLButtonElement).disabled).toBe(false));
    await user.click(confirm);
    expect(await screen.findByText(/was moved to the recycle bin/)).toBeTruthy();
    expect(service.entries).toHaveLength(0);
  });
});
