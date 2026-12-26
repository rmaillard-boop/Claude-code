import * as React from 'react';
import * as strings from 'ProjectsWebPartStrings';
import { type IListWebPartProps, type IListWebPartText, type IPageContext, ListWebPart } from '../../shared/ListWebPart';
import { safeUrl } from '../../shared/records';
import { Projects } from './components/Projects';
import { SharePointProjectService } from './services/SharePointProjectService';

export interface IProjectsWebPartProps extends IListWebPartProps {
  tasksUrl?: string;
  timeEntryUrl?: string;
}

export default class ProjectsWebPart extends ListWebPart<IProjectsWebPartProps> {
  protected readonly defaultListPath: string = '/Lists/Projects';
  protected readonly text: IListWebPartText = {
    description: strings.PropertyPaneDescription,
    listLabel: strings.ListLabel,
    defaultList: strings.DefaultList,
    listNotFound: strings.ListNotFound,
    links: { tasksUrl: strings.TasksUrlLabel, timeEntryUrl: strings.TimeEntryUrlLabel }
  };

  protected connect(webUrl: string, listId: string): (page: IPageContext) => React.ReactElement {
    const service: SharePointProjectService = new SharePointProjectService(this.context.spHttpClient, webUrl, listId);
    return page => React.createElement(Projects, {
      ...page,
      service,
      tasksUrl: safeUrl(this.properties.tasksUrl),
      timeEntryUrl: safeUrl(this.properties.timeEntryUrl)
    });
  }
}
