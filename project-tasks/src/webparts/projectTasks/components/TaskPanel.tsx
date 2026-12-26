import * as React from 'react';
import type { IComboBoxOption } from '@fluentui/react/lib/ComboBox';
import type { IVersion } from '../../../shared/records';
import { employeeChoices, type IRecordForm, RecordPanel } from '../../../shared/RecordPanel';
import styles from '../../../shared/Records.module.scss';
import {
  FIELD_LABELS,
  type ITask,
  type ITaskFields,
  predecessorCandidates,
  type TaskField,
  validate
} from '../model/tasks';
import type { IFormOptions, ITaskService } from '../services/ITaskService';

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

export function TaskPanel(props: ITaskPanelProps): React.ReactElement {
  const { service, tasks, taskId, project, listUrl, onSaved, onDismiss } = props;

  const loadOptions = React.useCallback(() => service.getFormOptions(), [service]);
  const load = React.useCallback(async (id: number): Promise<IVersion<ITaskFields>> => {
    const { task, etag } = await service.getTask(id);
    return { fields: task, etag };
  }, [service]);

  const startNew = (options: IFormOptions): ITaskFields => {
    const wanted: string = project.trim().toLowerCase();
    const preselected = options.projects.find(p => p.code.toLowerCase() === wanted || String(p.id) === wanted);
    return { ...EMPTY, ...options.defaults, projectId: preselected && preselected.id };
  };

  const describe = (field: TaskField, value: string | number, options: IFormOptions): string | undefined => {
    switch (field) {
      case 'projectId': return options.projects.find(p => p.id === value)?.code;
      case 'assigneeId': return options.employees.find(e => e.id === value)?.text;
      case 'predecessorId': return tasks.find(t => t.id === value)?.title || `Task ${value}`;
      case 'percentComplete': return `${value}%`;
      default: return undefined;
    }
  };

  const renderForm = (form: IRecordForm<ITaskFields, IFormOptions>): React.ReactNode => {
    const { fields, original, options } = form;
    const predecessors: IComboBoxOption[] = predecessorCandidates(tasks, fields.projectId, taskId)
      .map(t => ({ key: t.id, text: t.title || `Task ${t.id}` }));
    if (fields.predecessorId !== undefined && !predecessors.some(p => p.key === fields.predecessorId)) {
      const known: ITask | undefined = tasks.find(t => t.id === fields.predecessorId);
      predecessors.push({ key: fields.predecessorId, text: known ? known.title : `Deleted task (${fields.predecessorId})` });
    }
    return <>
      {form.lookup('projectId', options.projects.map(p => ({ key: p.id, text: p.text })))}
      {form.text('title')}
      {form.text('description', true)}
      {form.lookup('assigneeId', employeeChoices(options.employees, original.assigneeId))}
      <div className={styles.pair}>
        {form.choice('status', options.statuses)}
        {form.choice('taskStatus', options.taskStatuses)}
        {form.choice('priority', options.priorities)}
        {form.number('percentComplete', { min: 0, max: 100 })}
        {form.date('startDate')}
        {form.date('dueDate')}
        {form.date('completedDate')}
      </div>
      {form.lookup('predecessorId', predecessors)}
    </>;
  };

  return (
    <RecordPanel<ITaskFields, IFormOptions>
      noun="task"
      labels={FIELD_LABELS}
      itemId={taskId}
      listUrl={listUrl}
      loadOptions={loadOptions}
      load={load}
      startNew={startNew}
      validate={(fields, options) => validate(fields, options.required)}
      create={fields => service.createTask(fields)}
      update={(id, etag, changes) => service.updateTask(id, etag, changes)}
      nameOf={fields => fields.title.trim() || '(No name)'}
      describe={describe}
      // A predecessor belongs to the same project.
      adjust={(fields, changed) => changed === 'projectId' ? { ...fields, predecessorId: undefined } : fields}
      renderForm={renderForm}
      onSaved={onSaved}
      onDismiss={onDismiss}
    />
  );
}
