import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { DeleteDialog } from '../../../shared/DeleteDialog';
import { CANCELLED, type IProject } from '../model/projects';
import type { IProjectService } from '../services/IProjectService';

export interface IDeleteProjectDialogProps {
  service: IProjectService;
  project: IProject;
  canEdit: boolean;
  onChanged: (message: string) => void;
  onDismiss: () => void;
}

/** Deletes a project that nothing refers to. Otherwise it offers to cancel the project instead. */
export function DeleteProjectDialog(props: IDeleteProjectDialogProps): React.ReactElement {
  const { service, project, canEdit, onChanged, onDismiss } = props;
  const [usage, setUsage] = React.useState<string[]>();
  const [error, setError] = React.useState('');
  const [saving, setSaving] = React.useState(false);

  React.useEffect(() => {
    let active: boolean = true;
    service.getUsage(project.id).then(
      found => { if (active) setUsage(found); },
      reason => { if (active) setError(reason.message); }
    );
    return () => { active = false; };
  }, [service, project.id]);

  const loadEtag = React.useCallback(async () => (await service.getProject(project.id)).etag, [service, project.id]);

  if (usage && !usage.length) {
    return (
      <DeleteDialog
        noun="project"
        name={project.code}
        loadEtag={loadEtag}
        recycle={etag => service.recycleProject(project.id, etag)}
        onDeleted={onChanged}
        onDismiss={onDismiss}
      />
    );
  }

  const canCancel: boolean = !!usage && canEdit && project.status !== CANCELLED;

  const cancelProject = async (): Promise<void> => {
    setSaving(true);
    setError('');
    try {
      await service.updateProject(project.id, await loadEtag(), { status: CANCELLED });
      onChanged(`"${project.code}" was set to ${CANCELLED}.`);
    } catch (reason) {
      setError((reason as Error).message);
      setSaving(false);
    }
  };

  return (
    <Dialog
      hidden={false}
      onDismiss={saving ? undefined : onDismiss}
      dialogContentProps={{
        type: DialogType.normal,
        title: usage ? 'This project can\'t be deleted' : 'Delete this project?',
        subText: usage && `"${project.code}" has ${usage.join(', ')}.`
          + (canCancel ? ` Set it to ${CANCELLED} to close it and keep those records.` : '')
      }}
      modalProps={{ isBlocking: true }}
    >
      {!usage && !error && <Spinner label="Checking for time, tasks, invoices and financials" />}
      {error && <MessageBar messageBarType={MessageBarType.error} isMultiline>{error}</MessageBar>}
      <DialogFooter>
        {canCancel && <PrimaryButton text={`Set to ${CANCELLED}`} disabled={saving} onClick={cancelProject} />}
        <DefaultButton text="Close" disabled={saving} onClick={onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}
