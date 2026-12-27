import * as React from 'react';
import * as strings from 'ProjectTasksWebPartStrings';
import { type IListWebPartProps, type IListWebPartText, type IPageContext, ListWebPart } from '../../shared/ListWebPart';
import { projectHref, safeUrl } from '../../shared/records';
import { ProjectTasks } from './components/ProjectTasks';
import { SharePointTaskService } from './services/SharePointTaskService';

export interface IProjectTasksWebPartProps extends IListWebPartProps {
  dashboardUrl?: string;
  timeEntryUrl?: string;
}

export default class ProjectTasksWebPart extends ListWebPart<IProjectTasksWebPartProps> {
  protected readonly defaultListPath: string = '/Lists/Project Task';
  protected readonly text: IListWebPartText = {
    description: strings.PropertyPaneDescription,
    listLabel: strings.ListLabel,
    defaultList: strings.DefaultList,
    listNotFound: strings.ListNotFound,
    links: { dashboardUrl: strings.DashboardUrlLabel, timeEntryUrl: strings.TimeEntryUrlLabel }
  };

  protected connect(webUrl: string, listId: string): (page: IPageContext) => React.ReactElement {
    const service: SharePointTaskService = new SharePointTaskService(this.context.spHttpClient, webUrl, listId);
    return page => React.createElement(ProjectTasks, {
      ...page,
      service,
      dashboardUrl: safeUrl(this.properties.dashboardUrl),
      timeEntryHref: projectHref(this.properties.timeEntryUrl)
    });
  }
}
