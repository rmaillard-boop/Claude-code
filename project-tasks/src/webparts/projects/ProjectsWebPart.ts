import * as React from 'react';
import * as strings from 'ProjectsWebPartStrings';
import {
  type IListWebPartProps,
  type IListWebPartText,
  type IOtherList,
  type IPageContext,
  ListWebPart
} from '../../shared/ListWebPart';
import { SharePointTaskService } from '../projectTasks/services/SharePointTaskService';
import { SharePointTimeService } from '../timeEntry/services/SharePointTimeService';
import { ProjectsApp } from './components/ProjectsApp';
import { SharePointProjectService } from './services/SharePointProjectService';

export interface IProjectsWebPartProps extends IListWebPartProps {
  tasksListId?: string;
  timeListId?: string;
}

export default class ProjectsWebPart extends ListWebPart<IProjectsWebPartProps> {
  protected readonly defaultListPath: string = '/Lists/Projects';
  protected readonly text: IListWebPartText = {
    description: strings.PropertyPaneDescription,
    listLabel: strings.ListLabel,
    defaultList: strings.DefaultList,
    listNotFound: strings.ListNotFound,
    links: {}
  };
  protected readonly otherLists: IOtherList[] = [
    { property: 'tasksListId', defaultPath: '/Lists/Project Task', label: strings.TasksListLabel, defaultText: strings.DefaultTasksList },
    { property: 'timeListId', defaultPath: '/Lists/TimeEntry', label: strings.TimeListLabel, defaultText: strings.DefaultTimeList }
  ];

  protected connect(
    webUrl: string, listId: string, [tasksListId, timeListId]: (string | undefined)[]
  ): (page: IPageContext) => React.ReactElement {
    const client = this.context.spHttpClient;
    const projects: SharePointProjectService = new SharePointProjectService(client, webUrl, listId);
    const tasks = tasksListId ? new SharePointTaskService(client, webUrl, tasksListId) : undefined;
    const time = timeListId ? new SharePointTimeService(client, webUrl, timeListId) : undefined;
    return page => React.createElement(ProjectsApp, { ...page, projects, tasks, time });
  }
}
