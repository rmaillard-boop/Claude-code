import type { IPageContext } from '../../../shared/ListWebPart';
import type { ITaskService } from '../services/ITaskService';

export interface IProjectTasksProps extends IPageContext {
  service: ITaskService;
  dashboardUrl?: string;
  timeEntryUrl?: string;
}
