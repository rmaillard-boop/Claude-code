import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dropdown, type IDropdownOption } from '@fluentui/react/lib/Dropdown';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { SearchBox } from '@fluentui/react/lib/SearchBox';
import { Label } from '@fluentui/react/lib/Label';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { formatDate, projectLink, todayIso } from '../../../shared/records';
import styles from '../../../shared/Records.module.scss';
import {
  attentionReason,
  groupByProject,
  type ITask,
  matchesProject,
  matchesSearch,
  matchesSummary,
  type SummaryKey
} from '../model/tasks';
import type { ITaskList } from '../services/ITaskService';
import { DeleteTaskDialog } from './DeleteTaskDialog';
import type { IProjectTasksProps } from './IProjectTasksProps';
import { TaskPanel } from './TaskPanel';

const SUMMARIES: { key: SummaryKey; label: string }[] = [
  { key: 'all', label: 'All tasks' },
  { key: 'inProgress', label: 'In progress' },
  { key: 'attention', label: 'Needs attention' },
  { key: 'overdue', label: 'Overdue' },
  { key: 'completed', label: 'Completed' }
];

type Editing = { mode: 'new' } | { mode: 'edit'; taskId: number } | undefined;

export function ProjectTasks(props: IProjectTasksProps): React.ReactElement {
  const { service, initialProject, listUrl, dashboardUrl, timeEntryUrl } = props;
  const [data, setData] = React.useState<ITaskList>();
  const [loadError, setLoadError] = React.useState('');
  const [notice, setNotice] = React.useState('');
  const [project, setProject] = React.useState(initialProject);
  const [search, setSearch] = React.useState('');
  const [summary, setSummary] = React.useState<SummaryKey>('all');
  const [editing, setEditing] = React.useState<Editing>();
  const [deleting, setDeleting] = React.useState<ITask>();
  const latestLoad = React.useRef(0);
  const searchId: string = React.useId();

  const load = React.useCallback(async (): Promise<void> => {
    const thisLoad: number = ++latestLoad.current;
    try {
      const loaded: ITaskList = await service.getTasks();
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
  const tasks: ITask[] = data ? data.tasks : [];
  const inProject: ITask[] = tasks.filter(t => matchesProject(t, project));
  const shown: ITask[] = inProject.filter(t => matchesSummary(t, summary, today) && matchesSearch(t, search));
  const groups = groupByProject(shown, today);

  const projectOptions: IDropdownOption[] = [
    { key: '', text: 'All projects' },
    ...Array.from(new Set(tasks.map(t => t.projectCode))).filter(Boolean).sort()
      .map(code => ({ key: code, text: code }))
  ];
  // The URL can hold a different case, an item ID, or a project that has no tasks yet.
  const selectedProject: string = projectOptions.some(o => o.key === project)
    ? project
    : inProject.length ? inProject[0].projectCode : project;
  if (!projectOptions.some(o => o.key === selectedProject)) {
    projectOptions.push({ key: selectedProject, text: selectedProject });
  }

  const showAll = (): void => {
    setProject('');
    setSearch('');
    setSummary('all');
  };

  return (
    <section className={styles.root} aria-label="Project Tasks">
      <header className={styles.header}>
        <div>
          <h2 className={styles.title}>Project Tasks</h2>
          <p className={styles.subtitle}>Track progress and follow up on tasks by Project ID.</p>
        </div>
        <nav className={styles.actions} aria-label="Task actions">
          {dashboardUrl && <a href={dashboardUrl} data-interception="off">Back to Project Dashboard</a>}
          {data && data.permissions.canAdd &&
            <PrimaryButton text="New task" onClick={() => setEditing({ mode: 'new' })} />}
          {timeEntryUrl &&
            <a href={selectedProject ? projectLink(timeEntryUrl, selectedProject) : timeEntryUrl} data-interception="off">Time Entry</a>}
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
          {data ? 'The list below may be out of date. ' : 'The tasks couldn\'t be loaded. '}{loadError}
        </MessageBar>}
      {!data && !loadError && <Spinner label="Loading tasks" className={styles.loading} />}

      {data && <>
        <div className={styles.summaries} role="group" aria-label="Filter by progress">
          {SUMMARIES.map(({ key, label }) =>
            <button
              key={key}
              type="button"
              className={styles.summary}
              aria-pressed={summary === key}
              onClick={() => setSummary(key)}
            >
              <strong>{inProject.filter(t => matchesSummary(t, key, today)).length}</strong>
              <span>{label}</span>
            </button>)}
        </div>

        <div className={styles.filters}>
          <Dropdown
            label="Project ID"
            options={projectOptions}
            selectedKey={selectedProject}
            onChange={(_, option) => setProject(option ? String(option.key) : '')}
          />
          <div>
            <Label htmlFor={searchId}>Search tasks</Label>
            <SearchBox
              id={searchId}
              placeholder="Task name, assignee, or Project ID"
              value={search}
              onChange={(_, value) => setSearch(value || '')}
            />
          </div>
        </div>

        <p className={styles.note} aria-live="polite">
          {shown.length} {shown.length === 1 ? 'task' : 'tasks'}
          {groups.length > 1 && ` across ${groups.length} projects`}
        </p>

        {!shown.length &&
          <div className={styles.empty}>
            <p>{project && !inProject.length ? `No tasks found for project "${project}".` : 'No tasks match these filters.'}</p>
            <DefaultButton text="Show all tasks" onClick={showAll} />
          </div>}

        {groups.map(group =>
          <section key={group.projectCode} className={styles.group}>
            <div className={styles.groupHeader}>
              <h3>{group.projectCode || 'No project'}</h3>
              <span>
                {group.tasks.length} shown · {group.tasks.filter(t => attentionReason(t, today)).length} need attention
              </span>
            </div>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th scope="col">Task</th>
                  <th scope="col">Assigned to</th>
                  <th scope="col">Due date</th>
                  <th scope="col">Status</th>
                  <th scope="col">Priority</th>
                  <th scope="col">Progress</th>
                  {(data.permissions.canEdit || data.permissions.canDelete) && <th scope="col">Actions</th>}
                </tr>
              </thead>
              <tbody>
                {group.tasks.map(task =>
                  <TaskRow
                    key={task.id}
                    task={task}
                    today={today}
                    onEdit={data.permissions.canEdit ? () => setEditing({ mode: 'edit', taskId: task.id }) : undefined}
                    onDelete={data.permissions.canDelete ? () => setDeleting(task) : undefined}
                  />)}
              </tbody>
            </table>
          </section>)}
      </>}

      {editing &&
        <TaskPanel
          service={service}
          tasks={tasks}
          taskId={editing.mode === 'edit' ? editing.taskId : undefined}
          project={project}
          listUrl={listUrl}
          onSaved={onChanged}
          onDismiss={closePanel}
        />}
      {deleting &&
        <DeleteTaskDialog
          service={service}
          task={deleting}
          dependents={tasks.filter(t => t.predecessorId === deleting.id)}
          onDeleted={onChanged}
          onDismiss={closeDialog}
        />}
    </section>
  );
}

interface ITaskRowProps {
  task: ITask;
  today: string;
  onEdit?: () => void;
  onDelete?: () => void;
}

function TaskRow({ task, today, onEdit, onDelete }: ITaskRowProps): React.ReactElement {
  const name: string = task.title || '(No name)';
  const reason: string | undefined = attentionReason(task, today);
  const percent: number = task.percentComplete || 0;
  return (
    <tr>
      <th scope="row" data-label="Task">
        {name}
        {reason && <span className={styles.tag}>{reason}</span>}
      </th>
      <td data-label="Assigned to">{task.assigneeName || 'Unassigned'}</td>
      <td data-label="Due date">{formatDate(task.dueDate) || 'None'}</td>
      <td data-label="Status">{[task.status, task.taskStatus].filter(Boolean).join(' · ')}</td>
      <td data-label="Priority">{task.priority}</td>
      <td data-label="Progress">
        <progress max={100} value={percent} aria-label={`${name}: progress`} />
        <span className={styles.percent}>{percent}%</span>
      </td>
      {(onEdit || onDelete) &&
        <td data-label="Actions" className={styles.rowActions}>
          {onEdit && <button type="button" onClick={onEdit} aria-label={`Edit ${name}`}>Edit</button>}
          {onDelete && <button type="button" onClick={onDelete} aria-label={`Delete ${name}`}>Delete</button>}
        </td>}
    </tr>
  );
}
