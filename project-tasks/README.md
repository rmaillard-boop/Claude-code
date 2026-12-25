# Project Tasks web part

A SharePoint Framework 1.24.2 web part that lists Project Task items by project, with create, edit and delete.
It calls the SharePoint REST API as the signed-in user, so list permissions apply and no API approval is needed.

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
2. Add the **Project Tasks** web part to a page. Use a full-width or one-column section.
3. Link to one project with `?ProjectID=PRJ-1001` (project code) or `?ProjectID=21` (Projects item ID).

For an update, raise `version` in `config/package-solution.json` before building.

## Settings

| Setting | Default |
| --- | --- |
| Task list | The list at `/Lists/Project Task` on the current site. A chosen list is saved by ID, so renaming it is safe. |
| Project dashboard link, Time Entry link | Empty, which hides the link. Takes a site-relative or HTTPS address. |

The list needs the Project Task columns. Their internal names are in `src/webparts/projectTasks/services/SharePointTaskService.ts`.

## Behavior to know about

- **Edits** send only changed columns, with the ETag that was read. If someone else saved first, nothing is overwritten and the panel shows their changes.
- **Deletes** go to the site recycle bin. SharePoint's `recycle()` ignores ETags, so the version is checked just before the call.
- **Required columns** are checked in the web part, because SharePoint's REST API accepts an update that empties one.
- **All tasks are loaded** in pages of 2,000 and filtered in the browser. Filter on the server, on an indexed column, if the list grows to tens of thousands of items.
- **The project filter isn't security.** Use list permissions to keep projects private.
