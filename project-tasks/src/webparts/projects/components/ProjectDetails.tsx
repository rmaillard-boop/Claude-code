import * as React from 'react';
import { DefaultButton } from '@fluentui/react/lib/Button';
import { MessageBar, MessageBarType } from '@fluentui/react/lib/MessageBar';
import { Spinner } from '@fluentui/react/lib/Spinner';
import { formatDate, formatMoney } from '../../../shared/records';
import styles from '../../../shared/Records.module.scss';
import { FIELD_LABELS, type IProject, matchesProject, type ProjectField } from '../model/projects';
import type { IProjectService } from '../services/IProjectService';

export interface IProjectDetailsProps {
  service: IProjectService;
  /** Project code or Projects item ID. */
  project: string;
}

/** Shows every field of one project, read-only. */
export function ProjectDetails({ service, project }: IProjectDetailsProps): React.ReactElement {
  const [projects, setProjects] = React.useState<IProject[]>();
  const [loadError, setLoadError] = React.useState('');
  const latestLoad = React.useRef(0);
  const headingId: string = React.useId();

  const load = React.useCallback(async (): Promise<void> => {
    const thisLoad: number = ++latestLoad.current;
    setLoadError('');
    try {
      const loaded = await service.getProjects();
      if (thisLoad === latestLoad.current) setProjects(loaded.projects);
    } catch (error) {
      if (thisLoad === latestLoad.current) setLoadError((error as Error).message);
    }
  }, [service]);

  React.useEffect(() => {
    load().catch(() => undefined);
    return () => { latestLoad.current++; };
  }, [load]);

  if (loadError) {
    return (
      <MessageBar
        messageBarType={MessageBarType.error}
        isMultiline={false}
        actions={<DefaultButton text="Try again" onClick={load} />}
      >
        The project details couldn&apos;t be loaded. {loadError}
      </MessageBar>
    );
  }
  if (!projects) return <Spinner label="Loading project details" className={styles.loading} />;

  const found: IProject | undefined = projects.find(p => matchesProject(p, project));
  return (
    <section className={styles.group} aria-labelledby={headingId}>
      <div className={styles.groupHeader}>
        <h3 id={headingId}>Project details</h3>
      </div>
      {found
        ? <dl className={styles.details}>
          {(Object.keys(FIELD_LABELS) as ProjectField[]).map(field =>
            <div key={field}>
              <dt>{FIELD_LABELS[field]}</dt>
              <dd>{display(found, field) || 'Not set'}</dd>
            </div>)}
        </dl>
        : <p className={styles.missing}>&quot;{project}&quot; isn&apos;t in the Projects list.</p>}
    </section>
  );
}

function display(project: IProject, field: ProjectField): string {
  switch (field) {
    case 'customerId': return project.customerName;
    case 'managerId': return project.managerName;
    case 'estimatorId': return project.estimatorName;
    case 'startDate':
    case 'endDate': return formatDate(project[field]);
    case 'budgetRevenue':
    case 'budgetCost': return formatMoney(project[field]);
    default: return project[field];
  }
}
