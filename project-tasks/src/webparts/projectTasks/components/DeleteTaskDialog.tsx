import * as React from 'react';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { DeleteDialog } from '../../../shared/DeleteDialog';
import type { ITask } from '../model/tasks';
import type { ITaskService } from '../services/ITaskService';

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
  const loadEtag = React.useCallback(async () => (await service.getTask(task.id)).etag, [service, task.id]);
  return (
    <DeleteDialog
      noun="task"
      name={task.title || '(No name)'}
      loadEtag={loadEtag}
      recycle={etag => service.recycleTask(task.id, etag)}
      onDeleted={onDeleted}
      onDismiss={onDismiss}
    >
      {dependents.length > 0 &&
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          This task is the predecessor of{' '}
          {dependents.map(t => `"${t.title || '(No name)'}"`).join(', ')}.
        </MessageBar>}
    </DeleteDialog>
  );
}
