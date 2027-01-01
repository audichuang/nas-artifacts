import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { execFile, spawn } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { after, before, describe, test } from 'node:test'
import { serve, type ServerType } from '@hono/node-server'
import { createAppServer } from '../src/app-server.ts'
import { ArtifactStore } from '../src/artifact-store.ts'
import { OwnerAuth } from '../src/owner-auth.ts'

const CLI = new URL('../skill/nas-artifacts/scripts/artifact.mjs', import.meta.url).pathname
const TOKEN = 'cli-test-token-0123456789'
let dir: string
let store: ArtifactStore
let auth: OwnerAuth
let server: ServerType
let url: string
let dropCreateResponse = false

type Run = { code: number; stdout: string; stderr: string }

function cli(args: string[], env: Record<string, string> = {}): Promise<Run> {
  return new Promise((resolve) => {
    execFile(
      process.execPath,
      [CLI, ...args],
      { env: { ...process.env, ARTIFACTS_URL: url, ARTIFACTS_TOKEN: TOKEN, ARTIFACTS_CONFIG_DIR: join(dir, 'config'), ...env }, cwd: dir },
      (error, stdout, stderr) => resolve({ code: error ? Number(error.code ?? 1) : 0, stdout, stderr })
    )
  })
}

function page(html = '<!doctype html><title>x</title><p>x</p>') {
  return store.publish({ title: 'T', files: { 'index.html': { content: Buffer.from(html) } } })
}

before(async () => {
  dir = mkdtempSync(join(tmpdir(), 'artifacts-cli-'))
  store = new ArtifactStore(join(dir, 'data'))
  auth = new OwnerAuth(join(dir, 'data'), 'https://pub.test')
  const app = createAppServer(store, {
    dataDir: dir,
    appPort: 0,
    contentPort: 0,
    appOrigin: 'http://app.test',
    contentOrigin: 'http://content.test',
    tokens: [TOKEN],
    public: { appPort: 0, contentPort: 0, appOrigin: 'https://pub.test', contentOrigin: 'https://pub-content.test' }
  }, { auth })
  await new Promise<void>((resolve) => {
    server = serve({ fetch: async (request) => {
      const response = await app.fetch(request)
      if (dropCreateResponse && request.method === 'POST' && new URL(request.url).pathname === '/api/artifacts') {
        dropCreateResponse = false
        return new Response(null, { status: 502 })
      }
      return response
    }, port: 0, hostname: '127.0.0.1' }, (info) => {
      url = `http://127.0.0.1:${info.port}`
      resolve()
    })
  })
})

after(() => {
  server.close()
  store.close()
  auth.close()
  rmSync(dir, { recursive: true, force: true })
})

describe('login-link', () => {
  test('prints a one-time enrolment link on the public address; needs the token', async () => {
    const run = await cli(['login-link'])
    assert.equal(run.code, 0, run.stderr)
    const code = /^https:\/\/pub\.test\/enroll#([A-Za-z0-9_-]+)$/m.exec(run.stdout)?.[1]
    assert.ok(code && auth.isLoginLink(code), run.stdout)
    const refused = await cli(['login-link'], { ARTIFACTS_TOKEN: '' })
    assert.notEqual(refused.code, 0)
  })
})

test('publish from a temporary folder warns that it cannot be continued, and still publishes', async () => {
  const folder = mkdtempSync(join(dir, 'tmp-warn-'))
  writeFileSync(join(folder, 'index.md'), '# Temp')
  const warned = await cli(['publish', folder], { TMPDIR: dir })
  assert.equal(warned.code, 0, warned.stderr)
  assert.match(warned.stderr, /temporary folder.*\.agent-work/)
  const quiet = await cli(['publish', folder], { TMPDIR: join(dir, 'config') })
  assert.equal(quiet.code, 0, quiet.stderr)
  assert.doesNotMatch(quiet.stderr, /temporary folder/)
})

test('CLI persists the create key before a lost response and replays without making another artifact', async () => {
  const folder = mkdtempSync(join(dir, 'retry-'))
  writeFileSync(join(folder, 'index.md'), '# Retry')
  const total = store.list().total
  dropCreateResponse = true
  assert.notEqual((await cli(['publish', folder])).code, 0)
  assert.equal(store.list().total, total + 1)
  const before = JSON.parse(readFileSync(join(dir, 'config', 'state.json'), 'utf8'))[folder]
  assert.ok(before.pendingCreate.key)
  const replay = await cli(['publish', folder, '--json'])
  assert.equal(replay.code, 0, replay.stderr)
  assert.equal(JSON.parse(replay.stdout).currentVersion, 1)
  const after = JSON.parse(readFileSync(join(dir, 'config', 'state.json'), 'utf8'))[folder]
  assert.equal(after.pendingCreate, undefined)
  assert.equal(after.id, JSON.parse(replay.stdout).id)
  assert.equal(store.list().total, total + 1)
})

test('CLI recovers the created id when content changes after a lost create response', async () => {
  const folder = mkdtempSync(join(dir, 'retry-changed-'))
  const file = join(folder, 'index.md')
  writeFileSync(file, '# First attempt')
  const existing = new Set(store.list().artifacts.map((a) => a.id))
  dropCreateResponse = true
  assert.notEqual((await cli(['publish', folder])).code, 0)
  const created = store.list().artifacts.find((a) => !existing.has(a.id))!
  assert.ok(created)
  writeFileSync(file, '# Changed after lost response')
  const retry = await cli(['publish', folder, '--json'])
  assert.equal(retry.code, 0, retry.stderr)
  assert.equal(JSON.parse(retry.stdout).id, created.id)
  assert.equal(JSON.parse(retry.stdout).currentVersion, 2)
  assert.equal(store.list().total, existing.size + 1)
  assert.equal(store.blobs.read(store.requireVersion(created.id, 1).files['index.md'].sha256).toString(), '# First attempt')
  assert.equal(store.blobs.read(store.requireVersion(created.id, 2).files['index.md'].sha256).toString(), '# Changed after lost response')
  const state = JSON.parse(readFileSync(join(dir, 'config', 'state.json'), 'utf8'))[folder]
  assert.equal(state.id, created.id)
  assert.equal(state.version, 2)
  assert.equal(state.pendingCreate, undefined)
})

test('CLI explicit --id takes precedence over pending create state', async () => {
  const folder = mkdtempSync(join(dir, 'retry-explicit-'))
  writeFileSync(join(folder, 'index.html'), '<p>pending</p>')
  dropCreateResponse = true
  assert.notEqual((await cli(['publish', folder])).code, 0)
  const target = page()
  const total = store.list().total
  const result = await cli(['publish', folder, '--id', target.id, '--json'])
  assert.equal(result.code, 0, result.stderr)
  assert.equal(JSON.parse(result.stdout).id, target.id)
  assert.equal(store.requireSummary(target.id).currentVersion, 2)
  assert.equal(store.list().total, total)
  const state = JSON.parse(readFileSync(join(dir, 'config', 'state.json'), 'utf8'))[folder]
  assert.equal(state.id, target.id)
  assert.equal(state.pendingCreate, undefined)
})

test('CLI retries a missing explicit id using only the create intent for that id', async () => {
  const folder = mkdtempSync(join(dir, 'retry-explicit-missing-'))
  writeFileSync(join(folder, 'index.md'), '# Pending')
  dropCreateResponse = true
  assert.notEqual((await cli(['publish', folder])).code, 0)
  const existing = new Set(store.list().artifacts.map((a) => a.id))
  dropCreateResponse = true
  assert.notEqual((await cli(['publish', folder, '--id', 'missing-id'])).code, 0)
  assert.equal(store.list().total, existing.size + 1)
  const retry = await cli(['publish', folder, '--id', 'missing-id', '--json'])
  assert.equal(retry.code, 0, retry.stderr)
  assert.ok(!existing.has(JSON.parse(retry.stdout).id))
  assert.equal(JSON.parse(retry.stdout).currentVersion, 1)
  assert.equal(store.list().total, existing.size + 1)

  const secondFolder = mkdtempSync(join(dir, 'retry-implicit-after-explicit-'))
  writeFileSync(join(secondFolder, 'index.md'), '# Pending explicit')
  dropCreateResponse = true
  assert.notEqual((await cli(['publish', secondFolder, '--id', 'missing-id'])).code, 0)
  const total = store.list().total
  const implicit = await cli(['publish', secondFolder, '--json'])
  assert.equal(implicit.code, 0, implicit.stderr)
  assert.equal(JSON.parse(implicit.stdout).currentVersion, 1)
  assert.equal(store.list().total, total)
})

test('CLI explicit --new creates a fresh artifact even with a pending create', async () => {
  const folder = mkdtempSync(join(dir, 'retry-new-'))
  writeFileSync(join(folder, 'index.md'), '# Pending')
  dropCreateResponse = true
  assert.notEqual((await cli(['publish', folder])).code, 0)
  const existing = new Set(store.list().artifacts.map((a) => a.id))
  const result = await cli(['publish', folder, '--new', '--json'])
  assert.equal(result.code, 0, result.stderr)
  assert.ok(!existing.has(JSON.parse(result.stdout).id))
  assert.equal(store.list().total, existing.size + 1)
})

describe('visibility', () => {
  test('publish --public requests confirmation; visibility flips it; list marks public ones', async () => {
    const folder = mkdtempSync(join(dir, 'pub-'))
    writeFileSync(join(folder, 'index.md'), '# 公開\n')
    const first = await cli(['publish', folder, '--public'])
    assert.equal(first.code, 0, first.stderr)
    const id = /\/a\/([A-Za-z0-9_-]+)/.exec(first.stdout)![1]
    assert.match(first.stdout, /Public sharing is not confirmed/)
    assert.equal(store.requireSummary(id).visibility, 'private')
    const code = /confirm-public\/([A-Za-z0-9]+)/.exec(first.stdout)![1]
    const confirmed = await fetch(`${url}/api/confirm-public/${code}`, { method: 'POST', headers: { origin: 'http://app.test', 'x-artifact-client': 'viewer', 'content-type': 'application/json' }, body: '{}' })
    assert.equal(confirmed.status, 200)
    // A private one names where the owner reads it from anywhere, signed in.
    const hidden = mkdtempSync(join(dir, 'priv-'))
    writeFileSync(join(hidden, 'index.md'), '# 私人\n')
    const own = await cli(['publish', hidden])
    assert.match(own.stdout, /anywhere \(sign in\): https:\/\/pub\.test\/a\/[A-Za-z0-9]+/)
    assert.equal(store.requireSummary(id).visibility, 'public')

    // A later publish without the flag leaves it as it is.
    writeFileSync(join(folder, 'index.md'), '# 公開 v2\n')
    const again = await cli(['publish', folder])
    assert.equal(again.code, 0, again.stderr)
    assert.equal(store.requireSummary(id).visibility, 'public')
    assert.match((await cli(['list'])).stdout, new RegExp(`${id}.*\\[public\\]`))

    const flip = await cli(['visibility', id, 'private'])
    assert.equal(flip.code, 0, flip.stderr)
    assert.match(flip.stdout, /private/)
    assert.equal(store.requireSummary(id).visibility, 'private')
    assert.doesNotMatch((await cli(['list'])).stdout, new RegExp(`${id}.*\\[public\\]`))

    const bad = await cli(['visibility', id, 'everyone'])
    assert.notEqual(bad.code, 0)
    const caps = page()
    store.update(caps.id, { capabilities: ['db'], files: {}, baseVersion: 1 })
    const refused = await cli(['visibility', caps.id, 'public'])
    assert.notEqual(refused.code, 0)
    assert.match(refused.stderr, /capabilities|read-only/)
  })
})

describe('visibility with a publish that cannot be public', () => {
  test('--cap with --public stops before publishing anything', async () => {
    const folder = mkdtempSync(join(dir, 'capub-'))
    writeFileSync(join(folder, 'index.html'), '<p>x</p>')
    const before = store.list().total
    const run = await cli(['publish', folder, '--cap', 'db', '--public'])
    assert.notEqual(run.code, 0)
    assert.match(run.stderr, /--public/)
    assert.equal(store.list().total, before)
  })

  test('a refused visibility change still remembers the version just published', async () => {
    const folder = mkdtempSync(join(dir, 'refused-'))
    writeFileSync(join(folder, 'index.html'), '<p>x</p>')
    const first = await cli(['publish', folder, '--cap', 'db'])
    assert.equal(first.code, 0, first.stderr)
    const id = /\/a\/([A-Za-z0-9_-]+)/.exec(first.stdout)![1]
    writeFileSync(join(folder, 'index.html'), '<p>y</p>')
    const refused = await cli(['publish', folder, '--public'])
    assert.notEqual(refused.code, 0)
    assert.equal(store.requireSummary(id).currentVersion, 2)
    writeFileSync(join(folder, 'index.html'), '<p>z</p>')
    const again = await cli(['publish', folder])
    assert.equal(again.code, 0, again.stderr)
    assert.match(again.stdout, new RegExp(`/a/${id}`))
    assert.equal(store.requireSummary(id).currentVersion, 3)
  })

  test('--private on a public artifact closes it before the new content goes up', async () => {
    const folder = mkdtempSync(join(dir, 'close-'))
    writeFileSync(join(folder, 'index.md'), '# a\n')
    const first = await cli(['publish', folder, '--public'])
    const id = /\/a\/([A-Za-z0-9_-]+)/.exec(first.stdout)![1]
    store.confirmPublic(/confirm-public\/([A-Za-z0-9]+)/.exec(first.stdout)![1], undefined)
    const seen: string[] = []
    const stop = store.subscribe(id, (change) => { if (change.kind === 'version') seen.push(store.requireSummary(id).visibility) })
    writeFileSync(join(folder, 'index.md'), '# b\n')
    const closed = await cli(['publish', folder, '--private'])
    stop()
    assert.equal(closed.code, 0, closed.stderr)
    assert.deepEqual(seen, ['private'])
  })
})

describe('comments', () => {
  test('--open lists only unresolved threads, with their replies', async () => {
    const { id } = page()
    const open = store.addComment(id, { author: 'u', body: 'fix the chart' })
    store.addComment(id, { author: 'u', body: 'which one?', parentId: open.id })
    const done = store.addComment(id, { author: 'u', body: 'typo in title' })
    store.resolveComment(id, done.id, true)
    const run = await cli(['comments', id, '--open'])
    assert.equal(run.code, 0, run.stderr)
    assert.match(run.stdout, /fix the chart/)
    assert.match(run.stdout, /which one\?/)
    assert.doesNotMatch(run.stdout, /typo in title/)
  })

  test('reply answers in the thread and --resolve closes it', async () => {
    const { id } = page()
    const root = store.addComment(id, { author: 'u', body: 'please add totals' })
    const run = await cli(['comment', 'reply', id, root.id, 'Added a totals row in v2.', '--resolve', '--author', 'claude'])
    assert.equal(run.code, 0, run.stderr)
    const comments = store.listComments(id)
    const reply = comments.find((comment) => comment.parentId === root.id)
    assert.equal(reply?.author, 'claude')
    assert.equal(reply?.body, 'Added a totals row in v2.')
    assert.equal(comments.find((comment) => comment.id === root.id)?.resolved, true)
  })

  test('the author falls back to the configured name, then to agent@host', async () => {
    const { id } = page()
    const root = store.addComment(id, { author: 'u', body: 'q' })
    assert.equal((await cli(['comment', 'reply', id, root.id, 'a'])).code, 0)
    assert.match(store.listComments(id).at(-1)?.author ?? '', /^agent@/)
    assert.equal((await cli(['config', '--author', 'codex'])).code, 0)
    assert.equal((await cli(['comment', 'reply', id, root.id, 'b'])).code, 0)
    assert.equal(store.listComments(id).at(-1)?.author, 'codex')
    rmSync(join(dir, 'config'), { recursive: true, force: true })
  })

  test('resolve and reopen work on a thread root and explain a reply id', async () => {
    const { id } = page()
    const root = store.addComment(id, { author: 'u', body: 'q' })
    const reply = store.addComment(id, { author: 'u', body: 'r', parentId: root.id })
    assert.equal((await cli(['comment', 'resolve', id, root.id])).code, 0)
    assert.equal(store.listComments(id)[0].resolved, true)
    assert.equal((await cli(['comment', 'reopen', id, root.id])).code, 0)
    assert.equal(store.listComments(id)[0].resolved, false)
    const wrong = await cli(['comment', 'resolve', id, reply.id])
    assert.equal(wrong.code, 1)
    assert.match(wrong.stderr, /thread root/)
  })

  test('--wait returns the comments that arrive after it starts', async () => {
    const { id } = page()
    store.addComment(id, { author: 'u', body: 'old feedback' })
    const child = spawn(process.execPath, [CLI, 'comments', id, '--wait', '--timeout', '20'], {
      env: { ...process.env, ARTIFACTS_URL: url, ARTIFACTS_CONFIG_DIR: join(dir, 'config') }
    })
    let stdout = ''
    let stderr = ''
    child.stdout.on('data', (chunk) => { stdout += chunk })
    const exited = new Promise<number>((resolve) => child.on('close', (code) => resolve(code ?? 1)))
    await new Promise<void>((resolve) => child.stderr.on('data', (chunk) => {
      stderr += chunk
      if (stderr.includes('waiting')) resolve()
    }))
    store.addComment(id, { author: 'u', body: 'new feedback' })
    assert.equal(await exited, 0, stderr)
    assert.match(stdout, /new feedback/)
    assert.doesNotMatch(stdout, /old feedback/)
  })

  test('--wait gives up after --timeout with exit code 2', async () => {
    const { id } = page()
    const run = await cli(['comments', id, '--wait', '--timeout', '1'])
    assert.equal(run.code, 2)
    assert.match(run.stderr, /no new comments/)
  })
})

describe('page checks', () => {
  const BAD = `<!doctype html><html><head>
<script src="https://evil.example/lib.js"></script>
<script src="https://unpkg.com/react/umd/react.production.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/d3/7.9.0/d3.min.js"></script>
<link rel="stylesheet" href="/site.css">
</head><body>
<img src="img/missing.png"><img src="https://images.example/a.png"><img src="data:image/png;base64,AAAA">
<a href="#top">top</a><a href="https://example.com" target="_blank">out</a>
<script src="data.js"></script>
<pre><code>fetch('/api') is how you would do it elsewhere</code></pre>
<script>fetch('/api/x'); localStorage.setItem('k', 'v')</script>
</body></html>`

  function site(files: Record<string, string>) {
    const root = mkdtempSync(join(dir, 'site-'))
    for (const [name, text] of Object.entries(files)) writeFileSync(join(root, name), text)
    return root
  }

  test('check names what will break in the sandbox and passes what will not', async () => {
    const root = site({ 'index.html': BAD, 'data.js': 'window.DATA = 1' })
    const run = await cli(['check', root])
    assert.equal(run.code, 1)
    const out = run.stdout
    assert.match(out, /evil\.example/)
    assert.match(out, /unpkg\.com\/react\/.*exact version/)
    assert.doesNotMatch(out, /d3\.min\.js/)
    assert.match(out, /\/site\.css/)
    assert.match(out, /img\/missing\.png/)
    assert.match(out, /images\.example/)
    assert.match(out, /_blank/)
    assert.match(out, /fetch/)
    assert.match(out, /localStorage/)
    assert.doesNotMatch(out, /data\.js|data:image|#top/)
    assert.equal(out.match(/fetch/g)?.length, 1)
  })

  test('asset delete removes the asset, keeps a blob a page still uses, and needs the token', async () => {
    const bytes = 'shared bytes for the asset delete test'
    const { id } = page(bytes)
    const file = join(dir, 'to-delete.html')
    writeFileSync(file, bytes)
    const up = await cli(['asset', 'upload', id, file, '--json'])
    assert.equal(up.code, 0, up.stderr)
    const assetId = JSON.parse(up.stdout).id as string

    const noToken = await cli(['asset', 'delete', id, assetId], { ARTIFACTS_TOKEN: '', ARTIFACTS_CONFIG_DIR: join(dir, 'empty-config') })
    assert.equal(noToken.code, 1)
    assert.match(noToken.stderr, /no token/)
    assert.equal(store.listAssets(id).length, 1)

    const run = await cli(['asset', 'delete', id, assetId])
    assert.equal(run.code, 0, run.stderr)
    assert.match(run.stdout, new RegExp(`deleted asset ${assetId}`))
    assert.equal(store.listAssets(id).length, 0)
    assert.throws(() => store.getAsset(id, assetId), /No asset/)
    assert.equal((await cli(['asset', 'list', id])).stdout.trim(), '(no assets)')
    // The published index.html holds the same bytes, so the blob stays.
    assert.equal(store.blobs.read(createHash('sha256').update(bytes).digest('hex')).toString(), bytes)

    const again = await cli(['asset', 'delete', id, assetId])
    assert.equal(again.code, 1)
    assert.match(again.stderr, /asset_not_found/)
    const usage = await cli(['asset', 'delete', id])
    assert.equal(usage.code, 1)
    assert.match(usage.stderr, /asset delete <id> <assetId>/)
  })

  test('asset URLs pass the check only on the content origin and for this artifact', async () => {
    const { id } = page()
    const own = `http://content.test/a/${id}/assets/as1/photo%20one.png`
    const html = `<!doctype html><title>x</title><img src="${own}"><link rel="stylesheet" href="http://content.test/a/${id}/assets/as2/s.css">`
    const alone = await cli(['check', site({ 'index.html': html })])
    assert.equal(alone.code, 0, alone.stdout)

    // The CSP names the content origin with its scheme and port, so the same path anywhere else is blocked.
    for (const origin of ['https://wrong.example', 'https://content.test', 'http://content.test:8080']) {
      const run = await cli(['check', site({ 'index.html': `<img src="${origin}/a/${id}/assets/as1/p.png">` })])
      assert.equal(run.code, 1, origin)
      assert.match(run.stdout, /not on the content origin http:\/\/content\.test/, origin)
    }
    const missing = await cli(['check', site({ 'index.html': '<img src="http://content.test/a/noSuchOne123/assets/as1/p.png">' })])
    assert.match(missing.stdout, /artifact noSuchOne123 does not exist/)

    const other = 'http://content.test/a/someoneElse1/assets/as2/b.png'
    const first = await cli(['publish', site({ 'index.html': `${html}<img src="${other}">` }), '--id', id])
    assert.doesNotMatch(first.stderr, /photo|s\.css/)
    assert.match(first.stderr, /someoneElse1/)

    // check alone judges a published path against the artifact it was published to.
    const elsewhere = page()
    const remembered = site({ 'index.html': '<!doctype html><title>x</title>' })
    await cli(['publish', remembered, '--id', elsewhere.id])
    writeFileSync(join(remembered, 'index.html'), html)
    const recheck = await cli(['check', remembered])
    assert.equal(recheck.code, 1)
    assert.match(recheck.stdout, new RegExp(`asset of artifact ${id}`))

    // A new artifact has no assets yet, so any asset URL in it belongs to another one; so does a recorded id the server no longer has.
    const fresh = await cli(['publish', site({ 'index.html': html }), '--new'])
    assert.match(fresh.stderr, new RegExp(`asset of artifact ${id}`))
    const gone = await cli(['publish', site({ 'index.html': html }), '--id', 'deletedOne12'])
    assert.match(gone.stderr, new RegExp(`asset of artifact ${id}`))
    const framed = await cli(['check', site({ 'index.html': `<iframe src="${own}"></iframe>` })])
    assert.equal(framed.code, 1)
    assert.match(framed.stdout, /<iframe> of an asset is blocked/)
  })

  test('the title of an inline chart is not taken for the title of the page', async () => {
    const chart = '<svg viewBox="0 0 1 1"><title>Chart</title></svg>'
    const titleOf = async (files: Record<string, string>) => {
      const run = await cli(['publish', site(files), '--new', '--json'])
      assert.equal(run.code, 0, run.stderr)
      return store.requireSummary(JSON.parse(run.stdout).id).title
    }
    assert.equal(await titleOf({ 'index.md': `${chart}\n\n# Report\n` }), 'Report')
    assert.equal(await titleOf({ 'index.html': `<!doctype html>${chart}<title>Page</title>` }), 'Page')
  })

  test('the bundled templates pass the check', async () => {
    for (const name of ['report', 'dashboard', 'checklist', 'deck']) {
      const run = await cli(['check', new URL(`../skill/nas-artifacts/templates/${name}`, import.meta.url).pathname])
      assert.equal(run.code, 0, `${name}: ${run.stdout}`)
    }
  })

  test('publish warns about the same problems but still publishes', async () => {
    const root = site({ 'index.html': BAD, 'data.js': 'window.DATA = 1' })
    const run = await cli(['publish', root])
    assert.equal(run.code, 0, run.stderr)
    assert.match(run.stderr, /img\/missing\.png/)
    assert.match(run.stdout, /\/a\//)
  })

  test('publish refuses a link to an unfilled placeholder and uploads nothing; a real file with a capitalised name passes', async () => {
    const before = store.list({ limit: 200 }).total
    const root = site({ 'index.md': '# r\n\n![before](BEFORE_URL)\n\n[todo](TODO)\n\n[license](LICENSE)\n', 'page.html': '<img src="AFTER_URL">', LICENSE: 'MIT' })
    const run = await cli(['publish', root])
    assert.equal(run.code, 1)
    assert.match(run.stderr, /3 link\(s\) still point at a placeholder.*Nothing was uploaded/s)
    assert.match(run.stderr, /BEFORE_URL/)
    assert.match(run.stderr, /page\.html: AFTER_URL/)
    assert.doesNotMatch(run.stderr, /LICENSE/)
    assert.equal(store.list({ limit: 200 }).total, before)
    const fixed = site({ 'index.md': '# r\n\n[license](LICENSE)\n', LICENSE: 'MIT' })
    assert.equal((await cli(['publish', fixed])).code, 0)
  })

  test('errors prints what viewers hit on the current version', async () => {
    const { id } = page()
    store.recordErrors(id, { version: 1, path: 'index.html', errors: [{ kind: 'csp', message: 'connect-src blocked https://x.test/', source: null }] })
    const run = await cli(['errors', id])
    assert.equal(run.code, 0, run.stderr)
    assert.match(run.stdout, /\[csp\] index\.html ×1 {2}connect-src blocked/)
  })
})

describe('source', () => {
  test('publish says which machine and folder it came from, with the home folder as ~', async () => {
    const root = mkdtempSync(join(dir, 'src-'))
    writeFileSync(join(root, 'index.html'), '<!doctype html><title>s</title><p>s</p>')
    const run = await cli(['publish', root, '--json'], { HOME: dir })
    assert.equal(run.code, 0, run.stderr)
    const { id } = JSON.parse(run.stdout) as { id: string }
    const source = store.requireSummary(id).source
    assert.equal(source?.path, `~/${root.slice(dir.length + 1)}`)
    assert.ok(source?.host)
    const list = await cli(['list'])
    assert.match(list.stdout, new RegExp(`${id}.*${source.host}`))
  })
})

describe('prune', () => {
  test('prune keeps the newest versions and reports what it freed', async () => {
    const { id } = page('<!doctype html><title>p</title><p>1</p>')
    for (let v = 1; v <= 3; v++) store.update(id, { files: { 'index.html': { content: Buffer.from(`<!doctype html><title>p</title><p>${v + 1}</p>`) } } })
    assert.equal((await cli(['prune', id])).code, 1)
    const run = await cli(['prune', id, '--keep', '2'])
    assert.equal(run.code, 0, run.stderr)
    assert.match(run.stdout, new RegExp(`${id}: dropped v2, v1, freed`))
    assert.deepEqual(store.detail(id).versions.map((v) => v.version), [4, 3])
  })
})

describe('diff', () => {
  test('diff prints what the current version changed', async () => {
    const { id } = page('<!doctype html><title>d</title>\n<p>old</p>\n')
    store.update(id, { label: 'fix', files: { 'index.html': { content: Buffer.from('<!doctype html><title>d</title>\n<p>new</p>\n') } } })
    const run = await cli(['diff', id])
    assert.equal(run.code, 0, run.stderr)
    assert.match(run.stdout, /^v2 against v1 · fix/)
    assert.match(run.stdout, /modified index\.html\n <!doctype html><title>d<\/title>\n-<p>old<\/p>\n\+<p>new<\/p>/)
  })
})

describe('export', () => {
  test('saves a deck as .pptx, and names what is wrong for a page that is not a deck', async () => {
    const { id } = store.publish({ title: 'D', files: { 'index.slides.md': { content: Buffer.from('# One\n---\n## Two') } } })
    const out = join(dir, 'talk.pptx')
    const run = await cli(['export', id, '--out', out])
    assert.equal(run.code, 0, run.stderr)
    assert.match(run.stdout, /saved .*talk\.pptx \(\d+(\.\d)? KB\)/)
    assert.equal(readFileSync(out).subarray(0, 2).toString(), 'PK')
    const notDeck = await cli(['export', page().id])
    assert.equal(notDeck.code, 1)
    assert.match(notDeck.stderr, /only slide decks/)
  })
})
