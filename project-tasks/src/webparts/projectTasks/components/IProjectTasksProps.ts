import type { ITaskService } from '../services/ITaskService';

export interface IProjectTasksProps {
  service: ITaskService;
  /** Project code or Projects item ID from the page URL. */
  initialProject: string;
  /** Absolute URL of the list folder, without a trailing slash. */
  listUrl: string;
  dashboardUrl?: string;
  timeEntryUrl?: string;
}
