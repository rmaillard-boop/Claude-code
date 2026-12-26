import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Label } from '@fluentui/react/lib/Label';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { Spinner } from '@fluentui/react/lib/Spinner';
import type { IPageContext } from '../../../shared/ListWebPart';
import { formatDate, formatMoney, projectLink, todayIso } from '../../../shared/records';
import styles from '../../../shared/Records.module.scss';
import { type IProject, isPastEnd, matchesSearch, matchesSummary, type SummaryKey } from '../model/projects';
import type { IProjectList, IProjectService } from '../services/IProjectService';
import { DeleteProjectDialog } from './DeleteProjectDialog';
import { ProjectPanel } from './ProjectPanel';

export interface IProjectsProps extends IPageContext {
  service: IProjectService;
  tasksUrl?: string;
  timeEntryUrl?: string;
}

const SUMMARIES: { key: SummaryKey; label: string }[] = [
  { key: 'open', label: 'Open' },
  { key: 'inProgress', label: 'In progress' },
  { key: 'planned', label: 'Planned' },
  { key: 'onHold', label: 'On hold' },
  { key: 'pastEnd', label: 'Past end date' },
  { key: 'closed', label: 'Closed' },
  { key: 'all', label: 'All projects' }
];

type Editing = { projectId: number | undefined } | undefined;

export function Projects(props: IProjectsProps): React.ReactElement {
  const { service, initialProject, listUrl, tasksUrl, timeEntryUrl } = props;
  const [data, setData] = React.useState<IProjectList>();
  const [loadError, setLoadError] = React.useState('');
  const [notice, setNotice] = React.useState('');
  const [search, setSearch] = React.useState(initialProject);
  const [summary, setSummary] = React.useState<SummaryKey>(initialProject ? 'all' : 'open');
  const [editing, setEditing] = React.useState<Editing>();
  const [deleting, setDeleting] = React.useState<IProject>();
  const latestLoad = React.useRef(0);
  const searchId: string = React.useId();

  const load = React.useCallback(async (): Promise<void> => {
    const thisLoad: number = ++latestLoad.current;
    try {
      const loaded: IProjectList = await service.getProjects();
      if (thisLoad !== latestLoad.current) return;
      setData(loaded);
      setLoadError('');
    } catch (error) {
      if (thisLoad === latestLoad.current) setLoadError((error as Error).message);
    }
  }, [service]);

  React.useEffect(() => {
    load().catch(() => undefined);
    return () => { latestLoad.current++; };
  }, [load]);

  const closePanel = React.useCallback((): void => setEditing(undefined), []);
  const closeDialog = React.useCallback((): void => setDeleting(undefined), []);
  const onChanged = React.useCallback((message: string): void => {
    setEditing(undefined);
    setDeleting(undefined);
    setNotice(message);
    load().catch(() => undefined);
  }, [load]);

  const today: string = todayIso();
  const projects: IProject[] = data ? data.projects : [];
  // The URL can hold an item ID instead of a code. A typed number is an ordinary search.
  const byId: IProject | undefined = search === initialProject ? projects.find(p => String(p.id) === search.trim()) : undefined;
  const found: IProject[] = byId ? [byId] : projects.filter(p => matchesSearch(p, search));
  const shown: IProject[] = found
    .filter(p => matchesSummary(p, summary, today))
    .sort((a, b) => b.startDate.localeCompare(a.startDate) || b.id - a.id);
  const { canAdd, canEdit, canDelete } = data ? data.permissions : { canAdd: false, canEdit: false, canDelete: false };
  const hasActions: boolean = !!tasksUrl || !!timeEntryUrl || canEdit || canDelete;

  const showAll = (): void => {
    setSearch('');
    setSummary('all');
  };

  return (
    <section className={styles.root} aria-label="Projects">
      <header className={styles.header}>
        <div>
          <h2 className={styles.title}>Projects</h2>
          <p className={styles.subtitle}>Create projects and keep their status, dates and budgets current.</p>
        </div>
        <nav className={styles.actions} aria-label="Project actions">
          {canAdd && <PrimaryButton text="New project" onClick={() => setEditing({ projectId: undefined })} />}
        </nav>
      </header>

      {/* The region stays mounted so that screen readers announce each new message. */}
      <div role="status" className={styles.notice}>
        {notice &&
          <MessageBar messageBarType={MessageBarType.success} onDismiss={() => setNotice('')} dismissButtonAriaLabel="Dismiss">
            {notice}
          </MessageBar>}
      </div>
      {loadError &&
        <MessageBar
          messageBarType={MessageBarType.error}
          isMultiline={false}
          actions={<DefaultButton text="Try again" onClick={load} />}
        >
          {data ? 'The list below may be out of date. ' : 'The projects couldn\'t be loaded. '}{loadError}
        </MessageBar>}
      {!data && !loadError && <Spinner label="Loading projects" className={styles.loading} />}

      {data && <>
        <div className={styles.summaries} role="group" aria-label="Filter by status">
          {SUMMARIES.map(({ key, label }) =>
            <button
              key={key}
              type="button"
              className={styles.summary}
              aria-pressed={summary === key}
              onClick={() => setSummary(key)}
            >
              <strong>{found.filter(p => matchesSummary(p, key, today)).length}</strong>
              <span>{label}</span>
            </button>)}
        </div>

        <Label htmlFor={searchId}>Search projects</Label>
        <SearchBox
          id={searchId}
          placeholder="Project ID, name, customer, or manager"
          value={search}
          onChange={(_, value) => setSearch(value || '')}
        />

        <p className={styles.note} aria-live="polite">{shown.length} {shown.length === 1 ? 'project' : 'projects'}</p>

        {!shown.length &&
          <div className={styles.empty}>
            <p>No projects match these filters.</p>
            <DefaultButton text="Show all projects" onClick={showAll} />
          </div>}

        {shown.length > 0 &&
          <div className={styles.group}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th scope="col">Project</th>
                  <th scope="col">Customer</th>
                  <th scope="col">Manager</th>
                  <th scope="col">Dates</th>
                  <th scope="col">Status</th>
                  <th scope="col" className={styles.amount}>Budget revenue</th>
                  <th scope="col" className={styles.amount}>Budget cost</th>
                  {hasActions && <th scope="col">Actions</th>}
                </tr>
              </thead>
              <tbody>
                {shown.map(project =>
                  <tr key={project.id}>
                    <th scope="row" data-label="Project">
                      {project.code}
                      <span className={styles.detail}>{project.name}</span>
                    </th>
                    <td data-label="Customer">{project.customerName}</td>
                    <td data-label="Manager">{project.managerName}</td>
                    <td data-label="Dates">
                      {formatDate(project.startDate)} to {formatDate(project.endDate) || 'no end date'}
                      {isPastEnd(project, today) && <span className={styles.tag}>Past end date</span>}
                    </td>
                    <td data-label="Status">{project.status}</td>
                    <td data-label="Budget revenue" className={styles.amount}>{formatMoney(project.budgetRevenue)}</td>
                    <td data-label="Budget cost" className={styles.amount}>{formatMoney(project.budgetCost)}</td>
                    {hasActions &&
                      <td data-label="Actions" className={styles.rowActions}>
                        {tasksUrl &&
                          <a href={projectLink(tasksUrl, project.code)} data-interception="off" aria-label={`Tasks for ${project.code}`}>Tasks</a>}
                        {timeEntryUrl &&
                          <a href={projectLink(timeEntryUrl, project.code)} data-interception="off" aria-label={`Time for ${project.code}`}>Time</a>}
                        {canEdit &&
                          <button type="button" onClick={() => setEditing({ projectId: project.id })} aria-label={`Edit ${project.code}`}>Edit</button>}
                        {canDelete &&
                          <button type="button" onClick={() => setDeleting(project)} aria-label={`Delete ${project.code}`}>Delete</button>}
                      </td>}
                  </tr>)}
              </tbody>
            </table>
          </div>}
      </>}

      {editing &&
        <ProjectPanel
          service={service}
          projects={projects}
          projectId={editing.projectId}
          listUrl={listUrl}
          onSaved={onChanged}
          onDismiss={closePanel}
        />}
      {deleting &&
        <DeleteProjectDialog
          service={service}
          project={deleting}
          canEdit={canEdit}
          onChanged={onChanged}
          onDismiss={closeDialog}
        />}
    </section>
  );
}
