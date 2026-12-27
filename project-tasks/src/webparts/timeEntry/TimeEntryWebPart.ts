import * as React from 'react';
import * as strings from 'TimeEntryWebPartStrings';
import { type IListWebPartProps, type IListWebPartText, type IPageContext, ListWebPart } from '../../shared/ListWebPart';
import { projectHref } from '../../shared/records';
import { TimeEntries } from './components/TimeEntries';
import { SharePointTimeService } from './services/SharePointTimeService';

export interface ITimeEntryWebPartProps extends IListWebPartProps {
  projectsUrl?: string;
}

export default class TimeEntryWebPart extends ListWebPart<ITimeEntryWebPartProps> {
  protected readonly defaultListPath: string = '/Lists/TimeEntry';
  protected readonly text: IListWebPartText = {
    description: strings.PropertyPaneDescription,
    listLabel: strings.ListLabel,
    defaultList: strings.DefaultList,
    listNotFound: strings.ListNotFound,
    links: { projectsUrl: strings.ProjectsUrlLabel }
  };

  protected connect(webUrl: string, listId: string): (page: IPageContext) => React.ReactElement {
    const service: SharePointTimeService = new SharePointTimeService(this.context.spHttpClient, webUrl, listId);
    return page => React.createElement(TimeEntries, { ...page, service, projectsHref: projectHref(this.properties.projectsUrl) });
  }
}
