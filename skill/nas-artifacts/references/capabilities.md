# Page capabilities: shared data and uploads

Start from `templates/checklist/`, the pattern for any live shared page. A page that declares capabilities cannot be public.

Declare what the page uses with `--cap` (republishing without `--cap` keeps the previous set). Inside the page, `window.artifact` is available from the first script:

```js
await artifact.info()                         // { id, version, latestVersion, title, capabilities, viewer: { name } }
// db: per-artifact shared database, every viewer sees the same data
await artifact.db.set('tasks', 't1', { title: 'x', done: false })
await artifact.db.update('tasks', 't1', { done: true })   // shallow merge
await artifact.db.delete('tasks', 't1')
await artifact.db.get('tasks', 't1')          // { id, data, createdAt, updatedAt } | null
await artifact.db.list('tasks', { limit, after })          // { docs, next }
await artifact.db.query('tasks', { done: true })           // top-level field equality
await artifact.db.batch([{ op: 'set', collection, id, data }, { op: 'delete', collection, id }])  // all or nothing
artifact.db.subscribe(({ collection, id, deleted }) => rerender())  // live, from any viewer
// uploads: files people add
const { url } = await artifact.uploads.put(fileFromInput)
await artifact.uploads.list()
```

- Collection and doc ids: 1-128 chars of `A-Za-z0-9_.:-`. Documents up to 256 KB.
- Render from `db` on load and on every `subscribe` event, not from a value cached in the page.
- After the viewer reconnects (network drop, phone sleep) listeners get `{ type: 'db', resync: true }` with no `collection`: re-read everything. The checklist template handles this by re-reading everything on any event. Do the same.
- From the shell, `node "$A" db list|get|set|update|delete|query` reads and writes the same data with the token (no capability needed), for seeding or reading back what people entered.
