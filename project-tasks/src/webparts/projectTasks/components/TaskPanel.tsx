import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { ComboBox, type IComboBoxOption } from '@fluentui/react/lib/ComboBox';
import { Dropdown } from '@fluentui/react/lib/Dropdown';
import { Link } from '@fluentui/react/lib/Link';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Panel, PanelType } from '@fluentui/react/lib/Panel';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { TextField } from '@fluentui/react/lib/TextField';
import {
  changedFields,
  FIELD_LABELS,
  formatDate,
  type ITask,
  type ITaskFields,
  pickFields,
  predecessorCandidates,
  type TaskErrors,
  type TaskField,
  validate
} from '../model/tasks';
import { type IFormOptions, type ITaskService, type ITaskVersion, TaskConflictError } from '../services/ITaskService';
import styles from './ProjectTasks.module.scss';

export interface ITaskPanelProps {
  service: ITaskService;
  tasks: ITask[];
  /** The task to edit. Leave it out to create one. */
  taskId: number | undefined;
  /** Project code or item ID to preselect on a new task. */
  project: string;
  listUrl: string;
  onSaved: (message: string) => void;
  onDismiss: () => void;
}

const EMPTY: ITaskFields = {
  title: '',
  projectId: undefined,
  description: '',
  assigneeId: undefined,
  predecessorId: undefined,
  startDate: '',
  dueDate: '',
  completedDate: '',
  percentComplete: undefined,
  status: '',
  taskStatus: '',
  priority: ''
};

interface IConflict {
  latest: ITaskVersion;
  /** Fields that someone else changed. */
  theirs: TaskField[];
}

export function TaskPanel(props: ITaskPanelProps): React.ReactElement {
  const { service, tasks, taskId, project, listUrl, onSaved, onDismiss } = props;
  const [options, setOptions] = React.useState<IFormOptions>();
  const [original, setOriginal] = React.useState<ITaskFields>(EMPTY);
  const [etag, setEtag] = React.useState('');
  const [fields, setFields] = React.useState<ITaskFields>(EMPTY);
  const [errors, setErrors] = React.useState<TaskErrors>({});
  const [message, setMessage] = React.useState('');
  const [saving, setSaving] = React.useState(false);
  const [conflict, setConflict] = React.useState<IConflict>();
  const [confirmDiscard, setConfirmDiscard] = React.useState(false);
  const isNew: boolean = taskId === undefined;

  // The panel is mounted once per task, so later changes to the page's project filter don't reset it.
  const initialProject = React.useRef(project.trim().toLowerCase());
  React.useEffect(() => {
    let active: boolean = true;
    Promise.all([service.getFormOptions(), taskId === undefined ? undefined : service.getTask(taskId)]).then(
      ([loadedOptions, version]) => {
        if (!active) return;
        const preselected = loadedOptions.projects.find(p =>
          p.code.toLowerCase() === initialProject.current || String(p.id) === initialProject.current);
        const start: ITaskFields = version
          ? version.task
          : { ...EMPTY, ...loadedOptions.defaults, projectId: preselected && preselected.id };
        setOriginal(start);
        setFields(start);
        setEtag(version ? version.etag : '');
        setOptions(loadedOptions);
      },
      reason => { if (active) setMessage(reason.message); }
    );
    return () => { active = false; };
  }, [service, taskId]);

  const set = <K extends TaskField>(field: K, value: ITaskFields[K]): void => {
    setFields(current => ({
      ...current,
      [field]: value,
      // A predecessor belongs to the same project.
      ...(field === 'projectId' && value !== current.projectId ? { predecessorId: undefined } : {})
    }));
    setErrors(current => ({ ...current, [field]: undefined }));
    setMessage('');
  };

  const changes: TaskField[] = changedFields(original, fields);

  const requestDismiss = (): void => {
    if (saving) return;
    if (options && changes.length) setConfirmDiscard(true);
    else onDismiss();
  };

  const onSave = async (): Promise<void> => {
    if (!options) return;
    setConfirmDiscard(false);
    setMessage('');
    const found: TaskErrors = validate(fields, options.required);
    setErrors(found);
    if (Object.keys(found).length) {
      setMessage('Fix the highlighted fields, then save again.');
      return;
    }
    const name: string = fields.title.trim() || '(No name)';
    if (!isNew && !changes.length) {
      onDismiss();
      return;
    }
    setSaving(true);
    try {
      if (taskId === undefined) await service.createTask(fields);
      else await service.updateTask(taskId, etag, pickFields(fields, changes));
      onSaved(isNew ? `"${name}" was created.` : `"${name}" was saved.`);
    } catch (reason) {
      if (reason instanceof TaskConflictError && taskId !== undefined) {
        try {
          const latest: ITaskVersion = await service.getTask(taskId);
          setConflict({ latest, theirs: changedFields(original, latest.task) });
        } catch (reloadReason) {
          setMessage((reloadReason as Error).message);
        }
      } else {
        setMessage((reason as Error).message);
      }
      setSaving(false);
    }
  };

  /** Continues from the latest version, with or without this user's changes on top. */
  const resolveConflict = (keepMine: boolean): void => {
    if (!conflict) return;
    const { latest } = conflict;
    setOriginal(latest.task);
    setEtag(latest.etag);
    setFields(keepMine ? { ...latest.task, ...pickFields(fields, changes) } : latest.task);
    setErrors({});
    setConflict(undefined);
  };

  const describe = (field: TaskField, source: ITaskFields): string => {
    const value: string | number | undefined = source[field];
    if (value === undefined || value === '') return 'empty';
    switch (field) {
      case 'projectId': return options?.projects.find(p => p.id === value)?.code || String(value);
      case 'assigneeId': return options?.employees.find(e => e.id === value)?.text || String(value);
      case 'predecessorId': return tasks.find(t => t.id === value)?.title || `Task ${value}`;
      case 'startDate':
      case 'dueDate':
      case 'completedDate': return formatDate(String(value));
      case 'percentComplete': return `${value}%`;
      default: return String(value);
    }
  };

  const isRequired = (field: TaskField): boolean => !!options && options.required.includes(field);

  const lookup = (field: 'projectId' | 'assigneeId' | 'predecessorId', choices: IComboBoxOption[]): React.ReactElement =>
    <ComboBox
      label={FIELD_LABELS[field]}
      required={isRequired(field)}
      options={isRequired(field) ? choices : [{ key: '', text: 'None' }, ...choices]}
      selectedKey={fields[field] ?? (isRequired(field) ? null : '')}
      onChange={(_, option) => { if (option) set(field, option.key === '' ? undefined : Number(option.key)); }}
      errorMessage={errors[field]}
      autoComplete="on"
      allowFreeInput
      useComboBoxAsMenuWidth
      calloutProps={{ calloutMaxHeight: 320 }}
    />;

  const choice = (field: 'status' | 'taskStatus' | 'priority', values: string[]): React.ReactElement =>
    <Dropdown
      label={FIELD_LABELS[field]}
      required={isRequired(field)}
      options={(isRequired(field) || values.includes('') ? values : ['', ...values]).map(v => ({ key: v, text: v || 'None' }))}
      selectedKey={fields[field]}
      onChange={(_, option) => { if (option) set(field, String(option.key)); }}
      errorMessage={errors[field]}
    />;

  const date = (field: 'startDate' | 'dueDate' | 'completedDate'): React.ReactElement =>
    <TextField
      type="date"
      label={FIELD_LABELS[field]}
      required={isRequired(field)}
      value={fields[field]}
      onChange={(_, value) => set(field, value || '')}
      errorMessage={errors[field]}
    />;

  const locked: boolean = saving || !!conflict;

  const renderForm = (formOptions: IFormOptions): React.ReactElement => {
    const predecessors: IComboBoxOption[] = predecessorCandidates(tasks, fields.projectId, taskId)
      .map(t => ({ key: t.id, text: t.title || `Task ${t.id}` }));
    if (fields.predecessorId !== undefined && !predecessors.some(p => p.key === fields.predecessorId)) {
      const known: ITask | undefined = tasks.find(t => t.id === fields.predecessorId);
      predecessors.push({ key: fields.predecessorId, text: known ? known.title : `Deleted task (${fields.predecessorId})` });
    }
    return (
      // A disabled fieldset doesn't stop Fluent's custom controls, so inert covers those too.
      <div className={styles.form} ref={node => { if (node) node.toggleAttribute('inert', locked); }}>
        {lookup('projectId', formOptions.projects.map(p => ({ key: p.id, text: p.text })))}
        <TextField
          label={FIELD_LABELS.title}
          required={isRequired('title')}
          value={fields.title}
          onChange={(_, value) => set('title', value || '')}
          errorMessage={errors.title}
        />
        <TextField
          label={FIELD_LABELS.description}
          required={isRequired('description')}
          multiline
          rows={4}
          value={fields.description}
          onChange={(_, value) => set('description', value || '')}
          errorMessage={errors.description}
        />
        {lookup('assigneeId', formOptions.employees
          .filter(e => e.active || e.id === original.assigneeId)
          .map(e => ({ key: e.id, text: e.active ? e.text : `${e.text} (inactive)` })))}
        <div className={styles.pair}>
          {choice('status', formOptions.statuses)}
          {choice('taskStatus', formOptions.taskStatuses)}
          {choice('priority', formOptions.priorities)}
          <TextField
            type="number"
            min={0}
            max={100}
            label={FIELD_LABELS.percentComplete}
            required={isRequired('percentComplete')}
            value={fields.percentComplete === undefined ? '' : String(fields.percentComplete)}
            onChange={(_, value) => set('percentComplete', value ? Number(value) : undefined)}
            errorMessage={errors.percentComplete}
          />
          {date('startDate')}
          {date('dueDate')}
          {date('completedDate')}
        </div>
        {lookup('predecessorId', predecessors)}
        {taskId !== undefined &&
          <Link href={`${listUrl}/DispForm.aspx?ID=${taskId}`} target="_blank" rel="noreferrer" data-interception="off">
            Open in SharePoint for attachments and version history
          </Link>}
      </div>
    );
  };

  return (
    <Panel
      isOpen
      type={PanelType.medium}
      headerText={isNew ? 'New task' : 'Edit task'}
      closeButtonAriaLabel="Close"
      onDismiss={requestDismiss}
      isFooterAtBottom
      onRenderFooterContent={() =>
        <div className={styles.footer}>
          <PrimaryButton text={saving ? 'Saving' : 'Save'} disabled={!options || locked} onClick={onSave} />
          <DefaultButton text="Cancel" disabled={saving} onClick={requestDismiss} />
        </div>}
    >
      <div role="alert">
        {message && <MessageBar messageBarType={MessageBarType.error} isMultiline>{message}</MessageBar>}
        {confirmDiscard &&
          <MessageBar
            messageBarType={MessageBarType.warning}
            isMultiline
            actions={
              <div>
                <DefaultButton text="Discard" onClick={onDismiss} />
                <DefaultButton text="Keep editing" onClick={() => setConfirmDiscard(false)} />
              </div>
            }
          >
            Discard your changes?
          </MessageBar>}
        {conflict &&
          <MessageBar
            messageBarType={MessageBarType.warning}
            isMultiline
            actions={
              <div>
                <DefaultButton text="Keep my changes" onClick={() => resolveConflict(true)} />
                <DefaultButton text="Use their version" onClick={() => resolveConflict(false)} />
              </div>
            }
          >
            Someone else changed this task while you were editing, so nothing was saved.
            {conflict.theirs.length > 0 && <>
              {' '}Their changes:
              <ul className={styles.conflicts}>
                {conflict.theirs.map(field =>
                  <li key={field}>
                    {FIELD_LABELS[field]}: {describe(field, conflict.latest.task)}
                    {changes.includes(field) && ` (yours: ${describe(field, fields)})`}
                  </li>)}
              </ul>
            </>}
          </MessageBar>}
      </div>
      {options ? renderForm(options) : !message && <Spinner label="Loading" className={styles.loading} />}
    </Panel>
  );
}
