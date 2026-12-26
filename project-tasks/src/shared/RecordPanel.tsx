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
  changedKeys,
  ConflictError,
  type Errors,
  type FieldValue,
  formatDate,
  type IEmployeeOption,
  type IVersion,
  pickKeys
} from './records';
import styles from './Records.module.scss';

/** The form's state and ready-made controls, for `renderForm`. */
export interface IRecordForm<F, O> {
  fields: F;
  /** The record as it was read. */
  original: F;
  options: O;
  text(field: keyof F, multiline?: boolean): React.ReactElement;
  number(field: keyof F, props?: { min?: number; max?: number; step?: number; prefix?: string }): React.ReactElement;
  date(field: keyof F): React.ReactElement;
  choice(field: keyof F, values: string[]): React.ReactElement;
  lookup(field: keyof F, choices: IComboBoxOption[]): React.ReactElement;
}

export interface IRecordPanelProps<F, O extends { required: (keyof F)[] }> {
  /** What is being edited, such as "task". */
  noun: string;
  labels: Record<keyof F, string>;
  /** The record to edit. Leave it out to create one. */
  itemId: number | undefined;
  listUrl: string;
  /** Must be stable between renders, like `load`. */
  loadOptions: () => Promise<O>;
  load: (id: number) => Promise<IVersion<F>>;
  startNew: (options: O) => F;
  validate: (fields: F, options: O, original: F | undefined) => Errors<F> | Promise<Errors<F>>;
  create: (fields: F) => Promise<unknown>;
  update: (id: number, etag: string, changes: Partial<F>) => Promise<void>;
  nameOf: (fields: F, options: O) => string;
  /** Text for a value in the conflict message, when the value itself isn't readable. */
  describe?: (field: keyof F, value: string | number, options: O) => string | undefined;
  /** Adjusts other fields after one changes. */
  adjust?: (fields: F, changed: keyof F) => F;
  renderForm: (form: IRecordForm<F, O>) => React.ReactNode;
  onSaved: (message: string) => void;
  onDismiss: () => void;
  /** Offers "Save and add another", which starts the next record from these fields. */
  another?: { next: (saved: F, options: O) => F; onAdded: () => void };
}

interface IConflict<F> {
  latest: IVersion<F>;
  /** Fields that someone else changed. */
  theirs: (keyof F)[];
}

/** Active employees, plus the ones the record already uses. */
export function employeeChoices(employees: IEmployeeOption[], ...current: (number | undefined)[]): IComboBoxOption[] {
  return employees
    .filter(e => e.active || current.includes(e.id))
    .map(e => ({ key: e.id, text: e.active ? e.text : `${e.text} (inactive)` }));
}

export function RecordPanel<F extends object, O extends { required: (keyof F)[] }>(props: IRecordPanelProps<F, O>): React.ReactElement {
  const { noun, labels, itemId, listUrl, loadOptions, load, onSaved, onDismiss, another } = props;
  const keys = Object.keys(labels) as (keyof F)[];
  const [options, setOptions] = React.useState<O>();
  const [original, setOriginal] = React.useState<F>({} as F);
  const [etag, setEtag] = React.useState('');
  const [fields, setFields] = React.useState<F>({} as F);
  const [errors, setErrors] = React.useState<Errors<F>>({});
  const [message, setMessage] = React.useState('');
  const [added, setAdded] = React.useState('');
  const [saving, setSaving] = React.useState(false);
  const [conflict, setConflict] = React.useState<IConflict<F>>();
  const [confirmDiscard, setConfirmDiscard] = React.useState(false);
  const isNew: boolean = itemId === undefined;

  // The panel is mounted once per record, so later changes to the page's filters don't reset it.
  const startNew = React.useRef(props.startNew);
  React.useEffect(() => {
    let active: boolean = true;
    Promise.all([loadOptions(), itemId === undefined ? undefined : load(itemId)]).then(
      ([loadedOptions, version]) => {
        if (!active) return;
        const start: F = version ? version.fields : startNew.current(loadedOptions);
        setOriginal(start);
        setFields(start);
        setEtag(version ? version.etag : '');
        setOptions(loadedOptions);
      },
      reason => { if (active) setMessage(reason.message); }
    );
    return () => { active = false; };
  }, [loadOptions, load, itemId]);

  const set = (field: keyof F, value: FieldValue): void => {
    setFields(current => {
      if (current[field] === value) return current;
      const next: F = { ...current, [field]: value };
      return props.adjust ? props.adjust(next, field) : next;
    });
    setErrors(current => ({ ...current, [field]: undefined }));
    setMessage('');
    setAdded('');
  };

  const changes: (keyof F)[] = changedKeys(keys, original, fields);

  const requestDismiss = (): void => {
    if (saving) return;
    if (options && changes.length) setConfirmDiscard(true);
    else onDismiss();
  };

  const save = async (addAnother: boolean): Promise<void> => {
    if (!options) return;
    setConfirmDiscard(false);
    setMessage('');
    setAdded('');
    setSaving(true);
    try {
      const found: Errors<F> = await props.validate(fields, options, isNew ? undefined : original);
      setErrors(found);
      if (Object.keys(found).length) {
        setMessage('Fix the highlighted fields, then save again.');
        setSaving(false);
        return;
      }
      if (itemId !== undefined && !changes.length) {
        onDismiss();
        return;
      }
      if (itemId === undefined) await props.create(fields);
      else await props.update(itemId, etag, pickKeys(fields, changes));
      const result: string = `"${props.nameOf(fields, options)}" was ${isNew ? 'created' : 'saved'}.`;
      if (addAnother && another) {
        const next: F = another.next(fields, options);
        setOriginal(next);
        setFields(next);
        setAdded(result);
        setSaving(false);
        another.onAdded();
      } else {
        onSaved(result);
      }
    } catch (reason) {
      if (reason instanceof ConflictError && itemId !== undefined) {
        try {
          const latest: IVersion<F> = await load(itemId);
          setConflict({ latest, theirs: changedKeys(keys, original, latest.fields) });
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
    setOriginal(latest.fields);
    setEtag(latest.etag);
    setFields(keepMine ? { ...latest.fields, ...pickKeys(fields, changes) } : latest.fields);
    setErrors({});
    setConflict(undefined);
  };

  const describe = (field: keyof F, source: F): string => {
    const value: FieldValue = source[field] as FieldValue;
    if (value === undefined || value === '') return 'empty';
    const text: string | undefined = options && props.describe && props.describe(field, value, options);
    if (text !== undefined) return text;
    return typeof value === 'string' && /^\d{4}-\d\d-\d\d$/.test(value) ? formatDate(value) : String(value);
  };

  const renderForm = (loadedOptions: O): React.ReactNode => {
    const common = (field: keyof F): { label: string; required: boolean; errorMessage: string | undefined } => ({
      label: labels[field],
      required: loadedOptions.required.includes(field),
      errorMessage: errors[field]
    });
    const textValue = (field: keyof F): string => {
      const value: FieldValue = fields[field] as FieldValue;
      return value === undefined ? '' : String(value);
    };
    return props.renderForm({
      fields,
      original,
      options: loadedOptions,
      text: (field, multiline) =>
        <TextField
          {...common(field)}
          multiline={multiline}
          rows={multiline ? 4 : undefined}
          value={textValue(field)}
          onChange={(_, value) => set(field, value || '')}
        />,
      number: (field, numberProps) =>
        <TextField
          {...common(field)}
          {...numberProps}
          type="number"
          value={textValue(field)}
          onChange={(_, value) => set(field, value ? Number(value) : undefined)}
        />,
      date: field =>
        <TextField
          {...common(field)}
          type="date"
          value={textValue(field)}
          onChange={(_, value) => set(field, value || '')}
        />,
      choice: (field, values) => {
        const required: boolean = common(field).required;
        return (
          <Dropdown
            {...common(field)}
            options={(required || values.includes('') ? values : ['', ...values]).map(v => ({ key: v, text: v || 'None' }))}
            selectedKey={textValue(field)}
            onChange={(_, option) => { if (option) set(field, String(option.key)); }}
          />
        );
      },
      lookup: (field, choices) => {
        const required: boolean = common(field).required;
        return (
          <ComboBox
            {...common(field)}
            options={required ? choices : [{ key: '', text: 'None' }, ...choices]}
            selectedKey={(fields[field] as number | undefined) ?? (required ? null : '')}
            onChange={(_, option) => { if (option) set(field, option.key === '' ? undefined : Number(option.key)); }}
            autoComplete="on"
            allowFreeInput
            useComboBoxAsMenuWidth
            calloutProps={{ calloutMaxHeight: 320 }}
          />
        );
      }
    });
  };

  const locked: boolean = saving || !!conflict;

  return (
    <Panel
      isOpen
      type={PanelType.medium}
      headerText={`${isNew ? 'New' : 'Edit'} ${noun}`}
      closeButtonAriaLabel="Close"
      onDismiss={requestDismiss}
      isFooterAtBottom
      onRenderFooterContent={() =>
        <div className={styles.footer}>
          <PrimaryButton text={saving ? 'Saving' : 'Save'} disabled={!options || locked} onClick={() => save(false)} />
          {isNew && another &&
            <DefaultButton text="Save and add another" disabled={!options || locked} onClick={() => save(true)} />}
          <DefaultButton text="Cancel" disabled={saving} onClick={requestDismiss} />
        </div>}
    >
      <div role="status">
        {added && <MessageBar messageBarType={MessageBarType.success}>{added}</MessageBar>}
      </div>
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
            Someone else changed this {noun} while you were editing, so nothing was saved.
            {conflict.theirs.length > 0 && <>
              {' '}Their changes:
              <ul className={styles.conflicts}>
                {conflict.theirs.map(field =>
                  <li key={String(field)}>
                    {labels[field]}: {describe(field, conflict.latest.fields)}
                    {changes.includes(field) && ` (yours: ${describe(field, fields)})`}
                  </li>)}
              </ul>
            </>}
          </MessageBar>}
      </div>
      {options
        // A disabled fieldset doesn't stop Fluent's custom controls, so inert covers those too.
        ? <div className={styles.form} ref={node => { if (node) node.toggleAttribute('inert', locked); }}>
          {renderForm(options)}
          {itemId !== undefined &&
            <Link href={`${listUrl}/DispForm.aspx?ID=${itemId}`} target="_blank" rel="noreferrer" data-interception="off">
              Open in SharePoint for attachments and version history
            </Link>}
        </div>
        : !message && <Spinner label="Loading" className={styles.loading} />}
    </Panel>
  );
}
