import * as React from 'react';
import type { IPageContext } from '../../../shared/ListWebPart';
import { ProjectTasks } from '../../projectTasks/components/ProjectTasks';
import type { ITaskService } from '../../projectTasks/services/ITaskService';
import { TimeEntries } from '../../timeEntry/components/TimeEntries';
import type { ITimeService } from '../../timeEntry/services/ITimeService';
import { type IProjectFilter, NO_FILTER } from '../model/projects';
import { DASHBOARD_HREF, parseRoute, type Route, timeHref } from '../model/routes';
import type { IProjectService } from '../services/IProjectService';
import { Dashboard } from './Dashboard';

/** One list's service, and the list's address. */
export interface IScreenSource<S> {
  service: S;
  listUrl: string;
}

export interface IProjectsAppProps extends IPageContext {
  projects: IProjectService;
  /** Undefined when the list couldn't be opened. */
  tasks: IScreenSource<ITaskService> | undefined;
  time: IScreenSource<ITimeService> | undefined;
}

/** Shows the dashboard first, and the tasks or time of a project in its place. */
export function ProjectsApp(props: IProjectsAppProps): React.ReactElement {
  const { projects, tasks, time, listUrl, initialProject } = props;
  const [hash, setHash] = React.useState(window.location.hash);
  // The filters are kept here so that they are still set on the way back from another screen.
  const [filter, setFilter] = React.useState<IProjectFilter>({ ...NO_FILTER, search: initialProject });
  const container = React.useRef<HTMLDivElement>(null);
  const shownHash = React.useRef(hash);

  React.useEffect(() => {
    const onHashChange = (): void => setHash(window.location.hash);
    window.addEventListener('hashchange', onHashChange);
    return () => window.removeEventListener('hashchange', onHashChange);
  }, []);

  React.useEffect(() => {
    if (shownHash.current === hash) return;
    shownHash.current = hash;
    // The link that was used is gone, so keyboard and screen reader users start at the new screen.
    container.current?.focus({ preventScroll: true });
    container.current?.scrollIntoView({ block: 'start' });
  }, [hash]);

  const route: Route = parseRoute(hash);
  return (
    <div ref={container} tabIndex={-1} style={{ outline: 'none' }}>
      {route.screen === 'dashboard' &&
        <Dashboard service={projects} listUrl={listUrl} initialProject={initialProject} filter={filter} onFilter={setFilter} />}
      {route.screen === 'tasks' && (tasks
        ? <ProjectTasks
          key={route.project}
          {...tasks}
          initialProject={route.project}
          dashboardUrl={DASHBOARD_HREF}
          timeEntryHref={timeHref}
        />
        : <Unavailable name="project tasks" />)}
      {route.screen === 'time' && (time
        ? <TimeEntries key={route.project} {...time} initialProject={route.project} dashboardUrl={DASHBOARD_HREF} />
        : <Unavailable name="time entry" />)}
    </div>
  );
}

function Unavailable({ name }: { name: string }): React.ReactElement {
  return (
    <section aria-label="List not found">
      <p>The {name} list couldn&apos;t be opened. You may not have access to it, or its setting in this web part may be wrong.</p>
      <a href={DASHBOARD_HREF} data-interception="off">Back to Project Dashboard</a>
    </section>
  );
}
