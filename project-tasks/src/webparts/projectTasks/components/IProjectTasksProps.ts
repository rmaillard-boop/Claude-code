import type { IPageContext } from '../../../shared/ListWebPart';
import type { ITaskService } from '../services/ITaskService';

export interface IProjectTasksProps extends IPageContext {
  service: ITaskService;
  dashboardUrl?: string;
  /** The address of the time for a project, or for all projects when the code is empty. */
  timeEntryHref?: (projectCode: string) => string;
}
