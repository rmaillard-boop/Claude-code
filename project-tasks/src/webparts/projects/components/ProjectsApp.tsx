import * as React from 'react';
import { createTheme, type ITheme, ThemeProvider } from '@fluentui/react/lib/Theme';
import type { IPageContext } from '../../../shared/ListWebPart';
import styles from '../../../shared/Records.module.scss';
import { ProjectTasks } from '../../projectTasks/components/ProjectTasks';
import type { ITaskService } from '../../projectTasks/services/ITaskService';
import { TimeEntries } from '../../timeEntry/components/TimeEntries';
import type { ITimeService } from '../../timeEntry/services/ITimeService';
import { type IProjectFilter, NO_FILTER } from '../model/projects';
import { DASHBOARD_HREF, parseRoute, type Route, activitiesHref } from '../model/routes';
import type { IProjectService } from '../services/IProjectService';
import { Dashboard } from './Dashboard';
import { ProjectDetails } from './ProjectDetails';

export interface IProjectsAppProps extends IPageContext {
  projects: IProjectService;
  /** Undefined when the list couldn't be opened. */
  tasks: ITaskService | undefined;
  time: ITimeService | undefined;
}

/** Gives Fluent's buttons, fields and side panels the dashboard's colors, whatever the site theme is. */
const THEME: ITheme = createTheme({
  palette: {
    themeDarker: '#0a1e2f',
    themeDark: '#0d263b',
    themeDarkAlt: '#1a4263',
    themePrimary: '#102e47',
    themeSecondary: '#1478be',
    themeTertiary: '#879bb0',
    themeLight: '#c3dcee',
    themeLighter: '#e3f3ff',
    themeLighterAlt: '#f2f6fa',
    neutralPrimary: '#17283c'
  },
  effects: { roundedCorner2: '8px' }
});

/** Shows the dashboard first, and the tasks or time of a project in its place. */
export function ProjectsApp(props: IProjectsAppProps): React.ReactElement {
  const { projects, tasks, time, initialProject } = props;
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
  const renderProject = (project: string): React.ReactNode => <ProjectDetails service={projects} project={project} />;
  return (
    <ThemeProvider theme={THEME} applyTo="none" ref={container} tabIndex={-1} className={styles.navy}>
      {route.screen === 'dashboard' &&
        <Dashboard service={projects} initialProject={initialProject} filter={filter} onFilter={setFilter} />}
      {route.screen === 'tasks' && (tasks
        ? <ProjectTasks
          key={route.project}
          service={tasks}
          initialProject={route.project}
          dashboardUrl={DASHBOARD_HREF}
          renderProject={renderProject}
          timeEntryHref={activitiesHref}
        />
        : <Unavailable name="project tasks" />)}
      {route.screen === 'activities' && (time
        ? <TimeEntries
          key={route.project}
          service={time}
          initialProject={route.project}
          dashboardUrl={DASHBOARD_HREF}
          renderProject={renderProject}
        />
        : <Unavailable name="time entry" />)}
    </ThemeProvider>
  );
}

function Unavailable({ name }: { name: string }): React.ReactElement {
  return (
    <section className={styles.root} aria-label="List not found">
      <p>The {name} list couldn&apos;t be opened. You may not have access to it, or its setting in this web part may be wrong.</p>
      <a href={DASHBOARD_HREF} data-interception="off">Back to Project Dashboard</a>
    </section>
  );
}
