import * as React from 'react';
import { DefaultButton, PrimaryButton } from '@fluentui/react/lib/Button';
import { Dialog, DialogFooter, DialogType } from '@fluentui/react/lib/Dialog';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { ConflictError } from './records';

export interface IDeleteDialogProps {
  /** What is being deleted, such as "task". */
  noun: string;
  name: string;
  /** Reads the current version's ETag. Must be stable between renders. */
  loadEtag: () => Promise<string>;
  recycle: (etag: string) => Promise<void>;
  onDeleted: (message: string) => void;
  onDismiss: () => void;
  /** Extra warnings. */
  children?: React.ReactNode;
}

export function DeleteDialog(props: IDeleteDialogProps): React.ReactElement {
  const { noun, name, loadEtag, recycle, onDeleted, onDismiss, children } = props;
  const [etag, setEtag] = React.useState('');
  const [deleting, setDeleting] = React.useState(false);
  const [error, setError] = React.useState('');

  React.useEffect(() => {
    let active: boolean = true;
    loadEtag().then(
      loaded => { if (active) setEtag(loaded); },
      reason => { if (active) setError(reason.message); }
    );
    return () => { active = false; };
  }, [loadEtag]);

  const onConfirm = async (): Promise<void> => {
    setDeleting(true);
    setError('');
    try {
      await recycle(etag);
      onDeleted(`"${name}" was moved to the recycle bin.`);
    } catch (reason) {
      if (reason instanceof ConflictError) {
        try {
          setEtag(await loadEtag());
          setError(`Someone else just changed this ${noun}, so it wasn't deleted. Select Delete again if you still want to delete it.`);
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
        title: `Delete this ${noun}?`,
        subText: `"${name}" will move to the site recycle bin, where it can be restored.`
      }}
      modalProps={{ isBlocking: true }}
    >
      {children}
      {error && <MessageBar messageBarType={MessageBarType.error} isMultiline>{error}</MessageBar>}
      <DialogFooter>
        <PrimaryButton text={deleting ? 'Deleting' : 'Delete'} disabled={!etag || deleting} onClick={onConfirm} />
        <DefaultButton text="Cancel" disabled={deleting} onClick={onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}
