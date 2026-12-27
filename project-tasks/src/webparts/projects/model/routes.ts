/** Screens live in the page's #fragment, so moving between them keeps the tab and the Back button works. */
export type Route = { screen: 'dashboard' } | { screen: 'tasks' | 'activities'; project: string };

export const DASHBOARD_HREF: string = '#/';

export function tasksHref(projectCode: string): string {
  return hrefFor('tasks', projectCode);
}

export function activitiesHref(projectCode: string): string {
  return hrefFor('activities', projectCode);
}

/** Any fragment that isn't one of ours, such as a heading anchor, shows the dashboard. */
export function parseRoute(hash: string): Route {
  const match: RegExpExecArray | null = /^#\/(tasks|activities)(?:\/([^/]*))?$/.exec(hash);
  if (!match) return { screen: 'dashboard' };
  return { screen: match[1] as 'tasks' | 'activities', project: decode(match[2] || '') };
}

function hrefFor(screen: string, projectCode: string): string {
  return `#/${screen}${projectCode ? `/${encodeURIComponent(projectCode)}` : ''}`;
}

function decode(value: string): string {
  try {
    return decodeURIComponent(value);
  } catch {
    return value;
  }
}
