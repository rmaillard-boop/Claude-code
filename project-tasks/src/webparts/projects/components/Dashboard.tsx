import * as React from 'react';
import { DefaultButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { formatDate, todayIso } from '../../../shared/records';
import {
  COMPLETED,
  type Flag,
  FLAG_LABELS,
  flagsOf,
  IN_PROGRESS,
  type IProject,
  type IProjectFilter,
  matchesAttention,
  matchesSearch,
  NO_FILTER,
  sortRegister,
  statusesOf
} from '../model/projects';
import { tasksHref, timeHref } from '../model/routes';
import type { IProjectList, IProjectService } from '../services/IProjectService';
import styles from './Dashboard.module.scss';
import { DeleteProjectDialog } from './DeleteProjectDialog';
import { ProjectPanel } from './ProjectPanel';

export interface IDashboardProps {
  service: IProjectService;
  listUrl: string;
  /** Project code or Projects item ID from the page URL. */
  initialProject: string;
  filter: IProjectFilter;
  onFilter: (filter: IProjectFilter) => void;
}

const FLAGS: Flag[] = Object.keys(FLAG_LABELS) as Flag[];
const CARDS: { label: string; status: string; attention: IProjectFilter['attention'] }[] = [
  { label: 'All projects', status: '', attention: '' },
  { label: 'In progress', status: IN_PROGRESS, attention: '' },
  { label: 'Completed', status: COMPLETED, attention: '' },
  { label: 'Needs attention', status: '', attention: 'any' }
];
const BAR_CLASSES: Record<string, string> = {
  [IN_PROGRESS]: styles.inProgress,
  'Planned': styles.planned,
  'On Hold': styles.onHold,
  [COMPLETED]: styles.completed
};

type Editing = { projectId: number | undefined } | undefined;

export function Dashboard(props: IDashboardProps): React.ReactElement {
  const { service, listUrl, initialProject, filter, onFilter } = props;
  const [data, setData] = React.useState<IProjectList>();
  const [loadError, setLoadError] = React.useState('');
  const [notice, setNotice] = React.useState('');
  const [editing, setEditing] = React.useState<Editing>();
  const [deleting, setDeleting] = React.useState<IProject>();
  const latestLoad = React.useRef(0);
  const id: string = React.useId();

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
  const { search, status, manager, attention } = filter;
  const change = (changes: Partial<IProjectFilter>): void => onFilter({ ...filter, ...changes });

  // The URL can hold an item ID instead of a code. A typed number is an ordinary search.
  const byId: IProject | undefined = search && search === initialProject
    ? projects.find(p => String(p.id) === search.trim()) : undefined;
  // The cards count within the search and manager, and set the other two filters. The rest follows all four.
  const found: IProject[] = (byId ? [byId] : projects.filter(p => matchesSearch(p, search)))
    .filter(p => !manager || p.managerName === manager);
  const matches = (p: IProject, wantedStatus: string, wantedAttention: IProjectFilter['attention']): boolean =>
    (!wantedStatus || p.status === wantedStatus) && matchesAttention(p, wantedAttention, today);
  const shown: IProject[] = sortRegister(found.filter(p => matches(p, status, attention)), today);

  const managers: string[] = Array.from(new Set(projects.map(p => p.managerName))).filter(Boolean).sort((a, b) => a.localeCompare(b));
  const bars = statusesOf(shown).map(name => ({ name, count: shown.filter(p => p.status === name).length }));
  const longest: number = Math.max(1, ...bars.map(b => b.count));
  const { canAdd, canEdit, canDelete } = data ? data.permissions : { canAdd: false, canEdit: false, canDelete: false };

  return (
    <section className={styles.dashboard} aria-label="Project Dashboard">
      <header className={styles.hero}>
        <p className={styles.eyebrow}>Projects / Operations</p>
        <h2>Project Dashboard</h2>
        <p>Track progress, spot projects that need attention, and make changes.</p>
        {canAdd && <button type="button" onClick={() => setEditing({ projectId: undefined })}>Add project</button>}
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
          {data ? 'The projects below may be out of date. ' : 'The projects couldn\'t be loaded. '}{loadError}
        </MessageBar>}
      {!data && !loadError && <Spinner label="Loading projects" />}

      {data && <>
        <div className={styles.panel}>
          <div className={styles.filters}>
            <label className={styles.search}>
              Search projects
              <input
                type="search"
                placeholder="Name, project ID, type, or manager"
                value={search}
                onChange={event => change({ search: event.target.value })}
              />
            </label>
            <label>
              Status
              <select value={status} onChange={event => change({ status: event.target.value })}>
                <option value="">All statuses</option>
                {withSelected(statusesOf(projects), status).map(name => <option key={name}>{name}</option>)}
              </select>
            </label>
            <label>
              Manager
              <select value={manager} onChange={event => change({ manager: event.target.value })}>
                <option value="">All managers</option>
                {withSelected(managers, manager).map(name => <option key={name}>{name}</option>)}
              </select>
            </label>
            <label>
              Attention
              <select
                value={attention}
                onChange={event => change({ attention: event.target.value as IProjectFilter['attention'] })}
              >
                <option value="">All projects</option>
                <option value="any">Needs attention</option>
                {FLAGS.map(flag => <option key={flag} value={flag}>{FLAG_LABELS[flag]}</option>)}
              </select>
            </label>
          </div>
          <p className={styles.note}>Live Projects data · refreshed when this screen opens and after each change.</p>
        </div>

        <div className={styles.cards} role="group" aria-label="Project totals">
          {CARDS.map(card =>
            <button
              key={card.label}
              type="button"
              aria-pressed={status === card.status && attention === card.attention}
              onClick={() => change({ status: card.status, attention: card.attention })}
            >
              <strong>{found.filter(p => matches(p, card.status, card.attention)).length}</strong>
              <span>{card.label}</span>
            </button>)}
        </div>

        <div className={styles.columns}>
          <section className={styles.panel} aria-labelledby={`${id}-status`}>
            <h3 id={`${id}-status`}>Projects by status</h3>
            {!bars.length && <p className={styles.note}>No projects match these filters.</p>}
            <ul className={styles.bars}>
              {bars.map(({ name, count }) =>
                <li key={name}>
                  <span>{name}</span>
                  <span className={styles.track} aria-hidden="true">
                    <span className={BAR_CLASSES[name] || styles.other} style={{ width: `${100 * count / longest}%` }} />
                  </span>
                  <strong>{count}</strong>
                </li>)}
            </ul>
          </section>
          <section className={styles.panel} aria-labelledby={`${id}-attention`}>
            <h3 id={`${id}-attention`}>What needs attention</h3>
            <p className={styles.note}>
              Open projects are flagged when they&apos;re on hold, past their end date, due today or in the next 30 days,
              or missing an end date. A project can have more than one flag.
            </p>
            <div className={styles.chips}>
              {FLAGS.map(flag =>
                <button
                  key={flag}
                  type="button"
                  aria-pressed={attention === flag}
                  onClick={() => change({ attention: attention === flag ? '' : flag })}
                >
                  {FLAG_LABELS[flag]} · {shown.filter(p => flagsOf(p, today).includes(flag)).length}
                </button>)}
            </div>
          </section>
        </div>

        <section className={styles.panel} aria-labelledby={`${id}-register`}>
          <h3 id={`${id}-register`}>Project register</h3>
          <p className={styles.note} aria-live="polite">
            {shown.length} of {projects.length} projects shown. Flagged projects appear first.
          </p>
          {!shown.length
            ? <div className={styles.empty}>
              <p>No projects match these filters.</p>
              <button type="button" onClick={() => onFilter(NO_FILTER)}>Clear filters</button>
            </div>
            : <table className={styles.register}>
              <thead>
                <tr>
                  <th scope="col">ID</th>
                  <th scope="col">Project ID</th>
                  <th scope="col">Project Name</th>
                  <th scope="col">Status</th>
                  <th scope="col">Manager</th>
                  <th scope="col">Start</th>
                  <th scope="col">End</th>
                  <th scope="col">Attention</th>
                  <th scope="col">Actions</th>
                </tr>
              </thead>
              <tbody>
                {shown.map(project =>
                  <tr key={project.id}>
                    <td data-label="ID">{project.id}</td>
                    <td data-label="Project ID" className={styles.code}>{project.code}</td>
                    <th scope="row" data-label="Project Name">
                      {project.name}
                      <span className={styles.type}>{project.type}</span>
                    </th>
                    <td data-label="Status">{project.status}</td>
                    <td data-label="Manager">{project.managerName || '—'}</td>
                    <td data-label="Start" className={styles.date}>{formatDate(project.startDate) || '—'}</td>
                    <td data-label="End" className={styles.date}>{formatDate(project.endDate) || '—'}</td>
                    <td data-label="Attention">
                      {flagsOf(project, today).map(flag => <span key={flag} className={styles.flag}>{FLAG_LABELS[flag]}</span>)}
                    </td>
                    <td data-label="Actions">
                      <div className={styles.rowActions}>
                        {canEdit &&
                          <button type="button" onClick={() => setEditing({ projectId: project.id })} aria-label={`Edit ${project.code}`}>Edit</button>}
                        <a href={tasksHref(project.code)} data-interception="off" aria-label={`Tasks for ${project.code}`}>Tasks</a>
                        <a href={timeHref(project.code)} data-interception="off" aria-label={`Activities for ${project.code}`}>Activities</a>
                        {canDelete &&
                          <button type="button" onClick={() => setDeleting(project)} aria-label={`Delete ${project.code}`}>Delete</button>}
                      </div>
                    </td>
                  </tr>)}
              </tbody>
            </table>}
        </section>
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

/** Keeps the chosen value in its list after an edit removes the last project that had it. */
function withSelected(values: string[], selected: string): string[] {
  return !selected || values.includes(selected) ? values : [...values, selected];
}
