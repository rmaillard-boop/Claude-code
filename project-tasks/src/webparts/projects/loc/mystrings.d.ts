declare interface IProjectsWebPartStrings {
  PropertyPaneDescription: string;
  ListLabel: string;
  DefaultList: string;
  TasksListLabel: string;
  DefaultTasksList: string;
  TimeListLabel: string;
  DefaultTimeList: string;
  ListNotFound: string;
}

declare module 'ProjectsWebPartStrings' {
  const strings: IProjectsWebPartStrings;
  export = strings;
}
