import type * as React from 'react';
import type { IPageContext } from '../../../shared/ListWebPart';
import type { ITaskService } from '../services/ITaskService';

export interface IProjectTasksProps extends IPageContext {
  service: ITaskService;
  dashboardUrl?: string;
  /** What to show above the summary cards while the tasks are filtered to one project, given its code or item ID. */
  renderProject?: (project: string) => React.ReactNode;
  /** The address of the time for a project, or for all projects when the code is empty. */
  timeEntryHref?: (projectCode: string) => string;
}
