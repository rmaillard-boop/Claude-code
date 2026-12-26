import * as React from 'react';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { formatDate, todayIso } from '../../../shared/records';
import { employeeChoices, type IRecordForm, RecordPanel } from '../../../shared/RecordPanel';
import styles from '../../../shared/Records.module.scss';
import { isClosedStatus } from '../../projects/model/projects';
import {
  dayLimitError,
  FIELD_LABELS,
  type ITimeFields,
  type TimeErrors,
  type TimeField,
  validate
} from '../model/timeEntries';
import type { IProjectOption, ITimeOptions, ITimeService } from '../services/ITimeService';

export interface ITimePanelProps {
  service: ITimeService;
  /** The entry to edit. Leave it out to create one. */
  entryId: number | undefined;
  /** Preselected on a new entry. */
  projectId: number | undefined;
  employeeId: number | undefined;
  listUrl: string;
  onSaved: (message: string) => void;
  /** An entry was added and the panel stays open. */
  onAdded: () => void;
  onDismiss: () => void;
}

const NO_HOURS: Pick<ITimeFields, 'regular' | 'overtime' | 'travel' | 'billable' | 'laborCost'> = {
  regular: undefined,
  overtime: 0,
  travel: 0,
  billable: undefined,
  laborCost: undefined
};

export function TimePanel(props: ITimePanelProps): React.ReactElement {
  const { service, entryId, projectId, employeeId, listUrl, onSaved, onAdded, onDismiss } = props;

  const loadOptions = React.useCallback(() => service.getOptions(), [service]);
  const load = React.useCallback((id: number) => service.getEntry(id), [service]);

  const check = async (fields: ITimeFields, options: ITimeOptions, original: ITimeFields | undefined): Promise<TimeErrors> => {
    const errors: TimeErrors = validate(fields, options.required);
    if (Object.keys(errors).length || !fields.date || fields.employeeId === undefined) return errors;
    const otherHours: number = await service.getDayHours(fields.employeeId, fields.date, entryId);
    const overLimit: string | undefined = dayLimitError(fields, original, otherHours);
    return overLimit ? { regular: overLimit } : {};
  };

  const describe = (field: TimeField, value: string | number, options: ITimeOptions): string | undefined => {
    switch (field) {
      case 'projectId': return options.projects.find(p => p.id === value)?.code;
      case 'employeeId': return options.employees.find(e => e.id === value)?.text;
      default: return undefined;
    }
  };

  const nameOf = (fields: ITimeFields, options: ITimeOptions): string =>
    [describe('employeeId', fields.employeeId || 0, options), describe('projectId', fields.projectId || 0, options), formatDate(fields.date)]
      .filter(Boolean).join(', ');

  const renderForm = ({ fields, original, options, ...form }: IRecordForm<ITimeFields, ITimeOptions>): React.ReactNode => {
    const project: IProjectOption | undefined = options.projects.find(p => p.id === fields.projectId);
    return <>
      {form.date('date')}
      {form.lookup('employeeId', employeeChoices(options.employees, original.employeeId))}
      {form.lookup('projectId', options.projects.map(p => ({ key: p.id, text: p.text })))}
      {project && isClosedStatus(project.status) &&
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {project.code} is {project.status.toLowerCase()}. Check that this is the right project.
        </MessageBar>}
      <div className={styles.pair}>
        {form.number('regular', { min: 0, max: 24, step: 0.25 })}
        {form.number('overtime', { min: 0, max: 24, step: 0.25 })}
        {form.number('travel', { min: 0, max: 24, step: 0.25 })}
        {form.number('billable', { min: 0, max: 24, step: 0.25 })}
        {form.number('laborCost', { min: 0, step: 0.01, prefix: '$' })}
      </div>
    </>;
  };

  return (
    <RecordPanel<ITimeFields, ITimeOptions>
      noun="time entry"
      labels={FIELD_LABELS}
      itemId={entryId}
      listUrl={listUrl}
      loadOptions={loadOptions}
      load={load}
      startNew={() => ({ date: todayIso(), projectId, employeeId, ...NO_HOURS })}
      validate={check}
      create={fields => service.createEntry(fields)}
      update={(id, etag, changes) => service.updateEntry(id, etag, changes)}
      nameOf={nameOf}
      describe={describe}
      renderForm={renderForm}
      onSaved={onSaved}
      onDismiss={onDismiss}
      another={{ next: saved => ({ ...saved, ...NO_HOURS }), onAdded }}
    />
  );
}
