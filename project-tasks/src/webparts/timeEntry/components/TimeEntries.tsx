import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { ComboBox, type IComboBoxOption } from '@fluentui/react/lib/ComboBox';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { DeleteDialog } from '../../../shared/DeleteDialog';
import type { IPageContext } from '../../../shared/ListWebPart';
import { formatDate, formatHours, formatMoney, type IPermissions, todayIso } from '../../../shared/records';
import styles from '../../../shared/Records.module.scss';
import { formatMonth, type ITimeEntry, type ITimeFilter, type ITotals, recentMonths, sumEntries } from '../model/timeEntries';
import type { IProjectOption, ITimeOptions, ITimeService } from '../services/ITimeService';
import { TimePanel } from './TimePanel';

export interface ITimeEntriesProps extends IPageContext {
  service: ITimeService;
  dashboardUrl?: string;
  /** What to show above the filters while one project is selected, given its code. */
  renderProject?: (projectCode: string) => React.ReactNode;
  /** The address of a project, or of all projects when the code is empty. */
  projectsHref?: (projectCode: string) => string;
}

const PAGE_SIZE: number = 100;
const ALL: string = 'all';

interface ISetup {
  options: ITimeOptions;
  permissions: IPermissions;
}

type Editing = { entryId: number | undefined } | undefined;

export function TimeEntries(props: ITimeEntriesProps): React.ReactElement {
  const { service, initialProject, dashboardUrl, renderProject, projectsHref } = props;
  const [setup, setSetup] = React.useState<ISetup>();
  const [filter, setFilter] = React.useState<ITimeFilter>();
  const [unknownProject, setUnknownProject] = React.useState('');
  const [entries, setEntries] = React.useState<ITimeEntry[]>();
  const [loading, setLoading] = React.useState(true);
  const [loadError, setLoadError] = React.useState('');
  const [notice, setNotice] = React.useState('');
  const [visible, setVisible] = React.useState(PAGE_SIZE);
  const [editing, setEditing] = React.useState<Editing>();
  const [deleting, setDeleting] = React.useState<ITimeEntry>();
  const latestLoad = React.useRef(0);

  const loadSetup = React.useCallback(async (): Promise<void> => {
    setLoadError('');
    setLoading(true);
    try {
      const [options, permissions] = await Promise.all([service.getOptions(), service.getPermissions()]);
      const wanted: string = initialProject.trim().toLowerCase();
      const project: IProjectOption | undefined = options.projects.find(p =>
        p.code.toLowerCase() === wanted || String(p.id) === wanted);
      if (wanted && !project) setUnknownProject(initialProject);
      setSetup({ options, permissions });
      // A link to one project shows all its time. Otherwise the page starts on this month.
      setFilter({ month: project ? '' : todayIso().slice(0, 7), projectId: project && project.id, employeeId: undefined });
    } catch (error) {
      setLoadError((error as Error).message);
      setLoading(false);
    }
  }, [service, initialProject]);

  const load = React.useCallback(async (): Promise<void> => {
    if (!filter) return;
    const thisLoad: number = ++latestLoad.current;
    setLoading(true);
    try {
      const loaded: ITimeEntry[] = await service.getEntries(filter);
      if (thisLoad !== latestLoad.current) return;
      setEntries(loaded);
      setLoadError('');
    } catch (error) {
      if (thisLoad !== latestLoad.current) return;
      // Entries for the previous filter would be misleading beside the new one.
      setEntries(undefined);
      setLoadError((error as Error).message);
    }
    setLoading(false);
  }, [service, filter]);

  React.useEffect(() => { loadSetup().catch(() => undefined); }, [loadSetup]);
  React.useEffect(() => {
    setVisible(PAGE_SIZE);
    load().catch(() => undefined);
    return () => { latestLoad.current++; };
  }, [load]);

  const reload = React.useCallback((): void => { load().catch(() => undefined); }, [load]);
  const closePanel = React.useCallback((): void => setEditing(undefined), []);
  const closeDialog = React.useCallback((): void => setDeleting(undefined), []);
  const onChanged = React.useCallback((message: string): void => {
    setEditing(undefined);
    setDeleting(undefined);
    setNotice(message);
    reload();
  }, [reload]);

  const deletingId: number | undefined = deleting && deleting.id;
  const loadEtag = React.useCallback(
    async () => deletingId === undefined ? '' : (await service.getEntry(deletingId)).etag, [service, deletingId]);

  const change = (changes: Partial<ITimeFilter>): void => {
    if (!filter) return;
    const next: ITimeFilter = { ...filter, ...changes };
    // All dates for everyone is more than SharePoint returns at once, and than anyone can read.
    if (!next.month && next.projectId === undefined && next.employeeId === undefined) next.month = todayIso().slice(0, 7);
    setUnknownProject('');
    setNotice('');
    setFilter(next);
  };

  const { canAdd, canEdit, canDelete } = setup ? setup.permissions : { canAdd: false, canEdit: false, canDelete: false };
  const selectedProject: IProjectOption | undefined = setup && filter && setup.options.projects.find(p => p.id === filter.projectId);
  const totals: ITotals = sumEntries(entries || []);
  const nameOf = (entry: ITimeEntry): string => `${entry.employeeName}, ${entry.projectCode}, ${formatDate(entry.date)}`;

  const picker = (
    label: string, selected: number | undefined, allText: string, choices: IComboBoxOption[], onPick: (id: number | undefined) => void
  ): React.ReactElement =>
    <ComboBox
      label={label}
      options={[{ key: ALL, text: allText }, ...choices]}
      selectedKey={selected ?? ALL}
      onChange={(_, option) => { if (option) onPick(option.key === ALL ? undefined : Number(option.key)); }}
      autoComplete="on"
      allowFreeInput
      useComboBoxAsMenuWidth
      calloutProps={{ calloutMaxHeight: 320 }}
    />;

  return (
    <section className={styles.root} aria-label="Activities">
      <header className={styles.header}>
        <div>
          <h2 className={styles.title}>Activities</h2>
          <p className={styles.subtitle}>Enter and correct hours by month, project or employee.</p>
        </div>
        <nav className={styles.actions} aria-label="Activity actions">
          {dashboardUrl && <a href={dashboardUrl} data-interception="off">Back to Project Dashboard</a>}
          {projectsHref &&
            <a href={projectsHref(selectedProject ? selectedProject.code : '')} data-interception="off">
              {selectedProject ? `Back to ${selectedProject.code}` : 'Projects'}
            </a>}
          {canAdd && <PrimaryButton text="New entry" onClick={() => setEditing({ entryId: undefined })} />}
        </nav>
      </header>

      {/* The region stays mounted so that screen readers announce each new message. */}
      <div role="status" className={styles.notice}>
        {notice &&
          <MessageBar messageBarType={MessageBarType.success} onDismiss={() => setNotice('')} dismissButtonAriaLabel="Dismiss">
            {notice}
          </MessageBar>}
      </div>
      {unknownProject &&
        <MessageBar messageBarType={MessageBarType.warning}>
          There is no project &quot;{unknownProject}&quot;, so this shows all projects.
        </MessageBar>}
      {loadError &&
        <MessageBar
          messageBarType={MessageBarType.error}
          isMultiline={false}
          actions={<DefaultButton text="Try again" onClick={filter ? reload : loadSetup} />}
        >
          The time entries couldn&apos;t be loaded. {loadError}
        </MessageBar>}

      {selectedProject && renderProject?.(selectedProject.code)}
      {setup && filter &&
        <div className={styles.timeFilters}>
          <Dropdown
            label="Month"
            options={[
              { key: ALL, text: 'All dates', disabled: filter.projectId === undefined && filter.employeeId === undefined },
              ...recentMonths(todayIso()).map(month => ({ key: month, text: formatMonth(month) }))
            ]}
            selectedKey={filter.month || ALL}
            onChange={(_, option) => { if (option) change({ month: option.key === ALL ? '' : String(option.key) }); }}
            calloutProps={{ calloutMaxHeight: 320 }}
          />
          {picker('Project', filter.projectId, 'All projects',
            setup.options.projects.map(p => ({ key: p.id, text: p.text })), projectId => change({ projectId }))}
          {picker('Employee', filter.employeeId, 'All employees',
            setup.options.employees.map(e => ({ key: e.id, text: e.active ? e.text : `${e.text} (inactive)` })),
            employeeId => change({ employeeId }))}
        </div>}

      {loading && !entries && <Spinner label="Loading time entries" className={styles.loading} />}

      {entries && <div aria-busy={loading} className={loading ? styles.stale : undefined}>
        <dl className={styles.totals}>
          {([
            ['Regular', formatHours(totals.regular)],
            ['Overtime', formatHours(totals.overtime)],
            ['Travel', formatHours(totals.travel)],
            ['Billable', formatHours(totals.billable)],
            ['Labor cost', formatMoney(totals.laborCost)]
          ]).map(([label, value]) => <div key={label}><dt>{label}</dt><dd>{value}</dd></div>)}
        </dl>

        <p className={styles.note} aria-live="polite">
          {entries.length.toLocaleString()} {entries.length === 1 ? 'entry' : 'entries'}
          {entries.length > visible && `, newest ${visible} shown`}
        </p>

        {!entries.length
          ? <div className={styles.empty}><p>No time was entered for these filters.</p></div>
          : <div className={styles.group}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th scope="col">Date</th>
                  <th scope="col">Employee</th>
                  <th scope="col">Project</th>
                  <th scope="col" className={styles.amount}>Regular</th>
                  <th scope="col" className={styles.amount}>Overtime</th>
                  <th scope="col" className={styles.amount}>Travel</th>
                  <th scope="col" className={styles.amount}>Billable</th>
                  <th scope="col" className={styles.amount}>Labor cost</th>
                  {(canEdit || canDelete) && <th scope="col">Actions</th>}
                </tr>
              </thead>
              <tbody>
                {entries.slice(0, visible).map(entry =>
                  <tr key={entry.id}>
                    <th scope="row" data-label="Date">{formatDate(entry.date)}</th>
                    <td data-label="Employee">{entry.employeeName}</td>
                    <td data-label="Project">{entry.projectCode}</td>
                    <td data-label="Regular" className={styles.amount}>{formatHours(entry.regular)}</td>
                    <td data-label="Overtime" className={styles.amount}>{formatHours(entry.overtime)}</td>
                    <td data-label="Travel" className={styles.amount}>{formatHours(entry.travel)}</td>
                    <td data-label="Billable" className={styles.amount}>{formatHours(entry.billable)}</td>
                    <td data-label="Labor cost" className={styles.amount}>{formatMoney(entry.laborCost, 2) || 'None'}</td>
                    {(canEdit || canDelete) &&
                      <td data-label="Actions" className={styles.rowActions}>
                        {canEdit &&
                          <button type="button" onClick={() => setEditing({ entryId: entry.id })} aria-label={`Edit ${nameOf(entry)}`}>Edit</button>}
                        {canDelete &&
                          <button type="button" onClick={() => setDeleting(entry)} aria-label={`Delete ${nameOf(entry)}`}>Delete</button>}
                      </td>}
                  </tr>)}
              </tbody>
            </table>
          </div>}
        {entries.length > visible &&
          <div className={styles.more}>
            <DefaultButton text={`Show ${Math.min(PAGE_SIZE, entries.length - visible)} more`} onClick={() => setVisible(visible + PAGE_SIZE)} />
          </div>}
      </div>}

      {editing && filter &&
        <TimePanel
          service={service}
          entryId={editing.entryId}
          projectId={filter.projectId}
          employeeId={filter.employeeId}
          onSaved={onChanged}
          onAdded={reload}
          onDismiss={closePanel}
        />}
      {deleting &&
        <DeleteDialog
          noun="time entry"
          name={nameOf(deleting)}
          loadEtag={loadEtag}
          recycle={etag => service.recycleEntry(deleting.id, etag)}
          onDeleted={onChanged}
          onDismiss={closeDialog}
        />}
    </section>
  );
}
