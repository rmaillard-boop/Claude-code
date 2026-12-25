import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import type { ITask } from '../model/tasks';
import { type ITaskService, type ITaskVersion, TaskConflictError } from '../services/ITaskService';

export interface IDeleteTaskDialogProps {
  service: ITaskService;
  task: ITask;
  /** Tasks that name this one as their predecessor. */
  dependents: ITask[];
  onDeleted: (message: string) => void;
  onDismiss: () => void;
}

export function DeleteTaskDialog(props: IDeleteTaskDialogProps): React.ReactElement {
  const { service, task, dependents, onDeleted, onDismiss } = props;
  const [version, setVersion] = React.useState<ITaskVersion>();
  const [deleting, setDeleting] = React.useState(false);
  const [error, setError] = React.useState('');

  React.useEffect(() => {
    let active: boolean = true;
    service.getTask(task.id).then(
      loaded => { if (active) setVersion(loaded); },
      reason => { if (active) setError(reason.message); }
    );
    return () => { active = false; };
  }, [service, task.id]);

  const name: string = (version ? version.task.title : task.title) || '(No name)';

  const onConfirm = async (): Promise<void> => {
    if (!version) return;
    setDeleting(true);
    setError('');
    try {
      await service.recycleTask(task.id, version.etag);
      onDeleted(`"${name}" was moved to the recycle bin.`);
    } catch (reason) {
      if (reason instanceof TaskConflictError) {
        try {
          setVersion(await service.getTask(task.id));
          setError('Someone else just changed this task, so it wasn\'t deleted. Select Delete again if you still want to delete it.');
        } catch (reloadReason) {
          setError((reloadReason as Error).message);
        }
      } else {
        setError((reason as Error).message);
      }
      setDeleting(false);
    }
  };

  return (
    <Dialog
      hidden={false}
      onDismiss={deleting ? undefined : onDismiss}
      dialogContentProps={{
        type: DialogType.normal,
        title: 'Delete this task?',
        subText: `"${name}" will move to the site recycle bin, where it can be restored.`
      }}
      modalProps={{ isBlocking: true }}
    >
      {dependents.length > 0 &&
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          This task is the predecessor of{' '}
          {dependents.map(t => `"${t.title || '(No name)'}"`).join(', ')}.
        </MessageBar>}
      {error && <MessageBar messageBarType={MessageBarType.error} isMultiline>{error}</MessageBar>}
      <DialogFooter>
        <PrimaryButton text={deleting ? 'Deleting' : 'Delete'} disabled={!version || deleting} onClick={onConfirm} />
        <DefaultButton text="Cancel" disabled={deleting} onClick={onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}
