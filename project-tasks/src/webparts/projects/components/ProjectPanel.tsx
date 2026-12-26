import * as React from 'react';
import { todayIso } from '../../../shared/records';
import { employeeChoices, type IRecordForm, RecordPanel } from '../../../shared/RecordPanel';
import styles from '../../../shared/Records.module.scss';
import { FIELD_LABELS, type IProject, type IProjectFields, nextCode, type ProjectField, validate } from '../model/projects';
import type { IProjectOptions, IProjectService } from '../services/IProjectService';

export interface IProjectPanelProps {
  service: IProjectService;
  projects: IProject[];
  /** The project to edit. Leave it out to create one. */
  projectId: number | undefined;
  listUrl: string;
  onSaved: (message: string) => void;
  onDismiss: () => void;
}

export function ProjectPanel(props: IProjectPanelProps): React.ReactElement {
  const { service, projects, projectId, listUrl, onSaved, onDismiss } = props;

  const loadOptions = React.useCallback(() => service.getOptions(), [service]);
  const load = React.useCallback((id: number) => service.getProject(id), [service]);

  const startNew = (options: IProjectOptions): IProjectFields => ({
    code: nextCode(projects, todayIso()),
    name: '',
    type: '',
    contractType: '',
    customerId: undefined,
    managerId: undefined,
    estimatorId: undefined,
    startDate: '',
    endDate: '',
    status: '',
    budgetRevenue: undefined,
    budgetCost: undefined,
    ...options.defaults
  });

  const describe = (field: ProjectField, value: string | number, options: IProjectOptions): string | undefined => {
    switch (field) {
      case 'customerId': return options.customers.find(c => c.id === value)?.text;
      case 'managerId':
      case 'estimatorId': return options.employees.find(e => e.id === value)?.text;
      default: return undefined;
    }
  };

  const renderForm = ({ original, options, ...form }: IRecordForm<IProjectFields, IProjectOptions>): React.ReactNode => <>
    <div className={styles.pair}>
      {form.text('code')}
      {form.choice('status', options.statuses)}
    </div>
    {form.text('name')}
    {form.lookup('customerId', employeeChoices(options.customers, original.customerId))}
    <div className={styles.pair}>
      {form.choice('type', options.types)}
      {form.choice('contractType', options.contractTypes)}
      {form.lookup('managerId', employeeChoices(options.employees, original.managerId))}
      {form.lookup('estimatorId', employeeChoices(options.employees, original.estimatorId))}
      {form.date('startDate')}
      {form.date('endDate')}
      {form.number('budgetRevenue', { min: 0, prefix: '$' })}
      {form.number('budgetCost', { min: 0, prefix: '$' })}
    </div>
  </>;

  return (
    <RecordPanel<IProjectFields, IProjectOptions>
      noun="project"
      labels={FIELD_LABELS}
      itemId={projectId}
      listUrl={listUrl}
      loadOptions={loadOptions}
      load={load}
      startNew={startNew}
      validate={(fields, options) => validate(fields, options.required, projects.filter(p => p.id !== projectId))}
      create={fields => service.createProject(fields)}
      update={(id, etag, changes) => service.updateProject(id, etag, changes)}
      nameOf={fields => fields.code.trim()}
      describe={describe}
      renderForm={renderForm}
      onSaved={onSaved}
      onDismiss={onDismiss}
    />
  );
}
