# Projects web part

A SharePoint Framework 1.24.2 web part that creates, edits and deletes projects, project tasks and time entries.
**Projects** opens on a dashboard, and shows a project's tasks and time in the same browser tab.
The tasks screen only lists the tasks of one project at a time.
The tasks and activities screens show all fields of the selected project, read-only.
**Project Tasks** and **Time Entry** are also in the package as separate web parts, for pages that already use them.
They call the SharePoint REST API as the signed-in user, so list permissions apply and no API approval is needed.

## Build

Needs Node.js 22.14 or later, 24 or 26.

```console
npm ci
npm test
npm run build
```

`npm run build` runs the tests and writes `sharepoint/solution/project-tasks.sppkg`.

## Deploy

1. Upload `project-tasks.sppkg` to the tenant app catalog and enable it. To limit it to one site, don't add it to all sites. Add the app from that site's contents instead.
2. Add **Projects** to a page. Use a one-column section.
3. Link to one project with `?ProjectID=PRJ-1001` (project code) or `?ProjectID=21` (Projects item ID). To open its tasks or time directly, end the page address with `#/tasks/PRJ-1001` or `#/activities/PRJ-1001`.

For an update, raise `version` in `config/package-solution.json` before building.

## Settings

| Web part | Lists used by default | Links |
| --- | --- | --- |
| Projects | `/Lists/Projects`, `/Lists/Project Task`, `/Lists/TimeEntry` | None. It has its own screens |
| Project Tasks | `/Lists/Project Task` | Project dashboard, Time Entry page |
| Time Entry | `/Lists/TimeEntry` | Projects page |

A chosen list is saved by ID, so renaming it is safe. An empty link is hidden. Links take a site-relative or HTTPS address.

Internal column names are at the top of each `SharePoint*Service.ts`. On Time Entry, keep the date, project and employee columns indexed.

## Behavior to know about

- **Dashboard totals** count within the search and manager filters. The chart, flags and register follow all four filters.
- **A tasks or time list that can't be opened** only affects its own screen.
- **Edits** send only changed columns, with the ETag that was read. If someone else saved first, nothing is overwritten and the panel shows their changes.
- **Deletes** go to the site recycle bin. SharePoint's `recycle()` ignores ETags, so the version is checked just before the call.
- **Required columns** are checked in the web part, because SharePoint's REST API accepts an update that empties one.
- **A project in use can't be deleted here.** The web part looks for it in Time Entry, Project Task, Invoices, Budget and JobFinancials, and refuses if any of them can't be read. SharePoint's own list page has no such check for Time Entry, Budget or JobFinancials.
- **Time Entry filters on the server**, date first, because SharePoint throttles a query whose first indexed filter matches over 5,000 items. All dates needs a project or an employee.
- **The 24-hour limit** counts all of an employee's entries for the date. Two people saving at the same moment can still pass it.
- **Projects and Project Tasks load whole lists** and filter in the browser. Filter on the server, on an indexed column, if either grows to tens of thousands of items.
- **Filters and hidden buttons aren't security.** Use list permissions to keep data private.
